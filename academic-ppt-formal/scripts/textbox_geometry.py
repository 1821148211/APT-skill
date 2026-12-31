"""Measure, normalize and verify native auto-growing PPTX text boxes."""
import argparse
from delivery_preflight import is_template_heading
from contextlib import contextmanager
from threading import local
from hashlib import sha256
import json
from math import ceil, isfinite
from pathlib import Path
from zipfile import BadZipFile, ZipFile

from lxml import etree as ET

from delivery_preflight import EMU_PER_PT, NS, object_identity, object_text, relationships

TOLERANCE_PT = 0.25


from file_records import digest as fingerprint


def fixed_text_signatures():
    """Index slide-level fixed objects from the shipped original, independent of deck IDs."""
    from template_guard import donor, donor_path
    from delivery_preflight import presentation_slide_parts

    if not donor_path('cover').is_file():
        return set()
    with donor('cover') as package:
        cover, body = presentation_slide_parts(package)[:2]
        cover_tree = ET.fromstring(package.read(cover))
        header = ET.fromstring(package.read(body)).find('p:cSld/p:spTree/p:sp', NS)
        candidates = [*cover_tree.findall('.//p:sp', NS), header]
        return {fixed_signature(shape) for shape in candidates
                if shape is not None and object_text(shape).strip()}


def fixed_signature(shape):
    transform = shape.find('p:spPr/a:xfrm', NS)
    frame = None
    if transform is not None:
        off, ext = transform.find('a:off', NS), transform.find('a:ext', NS)
        if off is not None and ext is not None:
            frame = (off.get('x'), off.get('y'), ext.get('cx'), ext.get('cy'))
    return object_identity(shape).get('name'), frame


def inventory(package, scope=None, pending=None):
    from template_guard import RULE, donor_path

    protected = fixed_text_signatures()
    cover_fields = set(RULE['cover']['fields'])
    has_donor = donor_path('cover').is_file()
    root = ET.fromstring(package.read('ppt/presentation.xml'))
    slide_links = relationships(package, 'ppt/presentation.xml')
    slides = {}
    for page, link in enumerate(root.findall('p:sldIdLst/p:sldId', NS), 1):
        relation = link.get('{' + NS['r'] + '}id')
        kind, part, external = slide_links[relation]
        if kind != 'slide' or external:
            raise ValueError(f'Invalid slide relationship on page {page}')
        tree = ET.fromstring(package.read(part))
        shapes = tree.findall('.//p:sp', NS)
        if not has_donor and cover_fields <= {object_identity(shape).get('name') for shape in shapes}:
            continue
        boxes = {}
        for shape in shapes:
            # Template placeholders inherit fixed geometry from their layout/master.
            if shape.find('p:nvSpPr/p:nvPr/p:ph', NS) is not None:
                continue
            if (fixed_signature(shape) in protected
                    or is_template_heading(object_identity(shape).get('name'))):
                continue
            ident = object_identity(shape)
            mark = shape.find('p:nvSpPr/p:cNvSpPr', NS)
            body = shape.find('p:txBody/a:bodyPr', NS)
            if mark is None or mark.get('txBox') not in ('1','true') or body is None:
                continue
            if body.find('a:spAutoFit', NS) is None or not object_text(shape).strip():
                continue
            shape_id = int(ident.get('id'))
            name = ident.get('name')
            if scope is not None:
                allowed = scope.get(str(page), {}).get('objects', [])
                if not any(item.get('shape_id') == shape_id or item.get('name') == name for item in allowed):
                    continue
            if shape.getparent().tag != "{" + NS["p"] + "}spTree":
                if pending is not None:
                    pending.append({"kind": "grouped_textbox_needs_native_check", "slide": page,
                                    "shape_id": shape_id, "name": name})
                continue
            transform = shape.find('p:spPr/a:xfrm', NS)
            if transform is None:
                raise ValueError(f'Missing frame geometry on page {page}, shape {shape_id}')
            off = transform.find('a:off', NS)
            ext = transform.find('a:ext', NS)
            if shape_id in boxes or off is None or ext is None:
                raise ValueError(f'Invalid geometry or duplicate shape ID on page {page}, shape {shape_id}')
            bounds_pt = [int(x.get(k))/EMU_PER_PT for x,k in ((off,'x'),(off,'y'),(ext,'cx'),(ext,'cy'))]
            boxes[shape_id] = (shape, name, bounds_pt)
        if boxes:
            slides[page] = (part, tree, boxes)
    return slides


def near(first, second):
    return abs(first-second) <= TOLERANCE_PT


def row(page, shape_id, name, bounds, measured, bottom_anchored=False):
    if len(measured) != 4 or any(not isfinite(x) for x in measured) or min(measured[2:]) <= 0:
        raise ValueError(f'Invalid measurement on page {page}, shape {shape_id}')
    stable = near(bounds[0], measured[0]) and near(bounds[2], measured[2])
    same_top = near(bounds[1], measured[1])
    same_bottom = bottom_anchored and near(bounds[1] + bounds[3], measured[1] + measured[3])
    if not stable or not (same_top or same_bottom):
        raise ValueError(f'Layout changed left/top/width on page {page}, shape {shape_id} ({name})')
    return {'slide':page, 'shape_id':shape_id, 'name':name, 'source_pt':bounds,
            'natural_height_pt':measured[3], 'bottom_anchored':bottom_anchored}


def page_height(package):
    root = ET.fromstring(package.read('ppt/presentation.xml'))
    return int(root.find('p:sldSz', NS).get('cy')) / EMU_PER_PT


def text_layout_environment(package, part):
    from template_guard import signature

    presentation = ET.fromstring(package.read('ppt/presentation.xml'))
    result = [signature(presentation.find(f'p:{name}', NS)) for name in ('sldSz', 'defaultTextStyle', 'embeddedFontLst')]
    source = part
    for role in ('slideLayout', 'slideMaster', 'theme'):
        targets = [target for kind, target, external in relationships(package, source).values()
                   if kind == role and not external]
        if len(targets) != 1:
            raise ValueError(f'Cannot verify inherited text layout: {source}, {role}')
        target = targets[0]
        result.append(signature(ET.fromstring(package.read(target))))
        source = target
    return result


def measure_from_file(original, reflowed, source_package, reflow_package):
    from template_guard import signature

    height = page_height(source_package)
    if set(original) != set(reflowed):
        raise ValueError('Reflowed copy changed the scoped textbox page inventory')
    for page, (source_part, _, boxes) in original.items():
        target_part, _, other = reflowed[page]
        if set(boxes) != set(other):
            raise ValueError(f'Reflowed copy changed the textbox inventory on page {page}')
        if text_layout_environment(source_package, source_part) != text_layout_environment(reflow_package, target_part):
            raise ValueError(f'Reflowed copy changed inherited text styles on page {page}')
        for ident, (element, name, bounds) in boxes.items():
            target, target_name, target_bounds = other[ident]
            if (target_name != name or signature(target.find('p:txBody', NS)) != signature(element.find('p:txBody', NS))
                    or signature(target.find('p:style', NS)) != signature(element.find('p:style', NS))
                    or any(target.find('p:spPr/a:xfrm', NS).get(k) != element.find('p:spPr/a:xfrm', NS).get(k)
                           for k in ('rot', 'flipH', 'flipV'))):
                raise ValueError(f'Reflowed PPTX changed text or text layout on page {page}, shape {ident}')
            yield row(page, ident, name, bounds, target_bounds, near(bounds[1] + bounds[3], height))


def wps_compatibility_server():
    """Read the registered WPS alias without starting a Microsoft Office server."""
    import re
    import winreg

    alias = "PowerPoint.Application"
    for view in (0, winreg.KEY_WOW64_32KEY, winreg.KEY_WOW64_64KEY):
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, alias + r"\CLSID", 0, winreg.KEY_READ | view) as key:
                clsid = winreg.QueryValueEx(key, "")[0]
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, f"CLSID\\{clsid}\\LocalServer32",
                                0, winreg.KEY_READ | view) as key:
                command = winreg.QueryValueEx(key, "")[0]
        except OSError:
            continue
        executable = re.match(r'^\s*"?(.+?\.exe)(?="|\s|$)', command, re.I)
        if executable:
            path = Path(executable[1])
            if path.name.lower() == "wpp.exe" and "kingsoft" in str(path).lower() and path.is_file():
                return path
    return None


_WPS_HELP = ('仍可生成及回读 PPTX。可从目标演示软件导出同版 PDF，'
             '可用 proof.py --engine office 查看实页。WPS 后台实测需 Windows、pywin32 和 WPS 演示。')


def _wps_copy(source, target):
    """Reserve a new copy exclusively. Never open a supplied file for writing."""
    from shutil import copyfileobj
    try:
        with source.open('rb') as src, target.open('xb') as dst:
            copyfileobj(src, dst)
    except OSError as exc:
        raise ValueError(f'无法新建 WPS 副本 {target}，请换用可写的新路径。{exc}') from exc
    digest = fingerprint(source)
    if fingerprint(target) != digest:
        raise ValueError(f'WPS 副本与源件不一致，未打开 {target}')
    return digest


@contextmanager
def _wps_session(timeout_ms=180000):
    """Serialize this skill's calls to the desktop WPS server within one Windows session."""
    import sys
    if sys.platform != 'win32':
        yield
        return
    try:
        from win32event import CreateMutex, WaitForSingleObject, ReleaseMutex
    except ImportError as exc:
        raise ValueError(_WPS_HELP) from exc
    # Use a kernel mutex, not a persistent file. A crashed owner cannot strand the queue.
    handle = CreateMutex(None, False, r'Local\academic-ppt-formal.wps-desktop')
    try:
        state = WaitForSingleObject(handle, 0)
        queued = state == 258
        if queued:
            state = WaitForSingleObject(handle, timeout_ms)
        if state == 258:  # WAIT_TIMEOUT
            raise ValueError('其他制作任务正在使用 WPS，等待超时。本次尚未请求打开文件。稍后从当前输入稿重新实排。')
        if state not in (0,128):  # WAIT_OBJECT_0, WAIT_ABANDONED
            raise ValueError(f'无法确认 WPS 队列状态 {state}，尚未打开文件。')
        try:
            if queued and timeout_ms >= 2000:
                # WPS may finish tearing down the previous process's automation session
                # after Close has returned. Let that settle before creating a new proxy.
                import time
                time.sleep(1.5)
            yield
        finally:
            ReleaseMutex(handle)
    finally:
        handle.Close()


_connection = local()


@contextmanager
def wps_batch():
    """Keep only the application proxy alive in this thread for one production call.

    The document mutex and ownership checks still apply to each separate Open.
    Never retain documents, live shapes, geometry or results across calls.
    """
    if hasattr(_connection, 'app'):
        yield
        return
    _connection.app = None
    try:
        yield
    finally:
        del _connection.app
        if hasattr(_connection, "ready_after"):
            del _connection.ready_after


@contextmanager
def open_wps(path, *, edit_copy=None):
    """Acquire before connecting and release after the private document has closed."""
    # A recently closed last document can still expose a usable Count while
    # the server is tearing down. Never retry Open after an ambiguous result.
    # Count intervening layout work and wait outside the desktop mutex.
    import time
    if getattr(_connection, 'app', None) is not None:
        remaining = getattr(_connection, 'ready_after', 0) - time.monotonic()
        if remaining > 0:
            time.sleep(remaining)
    with _wps_session():
        with _open_wps(path, edit_copy=edit_copy) as opened:
            yield opened


@contextmanager
def _open_wps(path, *, edit_copy=None):
    """Open read-only by default. Only a new, explicit edit_copy is writable."""
    import sys
    import time
    try:
        from pywintypes import com_error
        from win32com.client import DispatchEx
    except ImportError as exc:
        raise ValueError(_WPS_HELP) from exc

    source = Path(path).resolve()
    if not source.is_file():
        raise ValueError(f'找不到 WPS 输入稿 {source}')
    readonly = edit_copy is None
    target = source if readonly else Path(edit_copy).absolute()
    if not readonly and (target.exists() or target.is_symlink()):
        raise ValueError(f'WPS 试改副本路径已存在，请指定新文件。{target}')

    # Retry only reads. Dynamic dispatch can hide a busy lookup as AttributeError.
    busy = {-2147418111, -2147417846, -2147352573, -2147352570}
    detached = {-2147417848, -2147023174, -2147220995, -2147418105}

    def read(getter):
        delays = (0, .15, .3, .55, .9, 1.4)
        for delay in delays:
            if delay:
                time.sleep(delay)
            try:
                value = getter()
                if value is None:
                    raise AttributeError('WPS 返回空属性')
                return value
            except (AttributeError, com_error) as exc:
                if delay == delays[-1] or isinstance(exc, com_error) and exc.hresult not in busy:
                    raise

    def connect():
        try:
            return DispatchEx('KWPP.Application')
        except com_error:
            server = wps_compatibility_server()
            if server is None:
                raise
            alias = DispatchEx('PowerPoint.Application')
            app_path = read(lambda: alias.Path)
            if not isinstance(app_path, str) or Path(app_path).resolve() != server.parent.resolve():
                raise ValueError('兼容接口未指向已登记的 WPS 演示。' + _WPS_HELP)
            return alias

    # A stale application proxy can outlive the last document. Reconnect at
    # most once, strictly BEFORE Open. Never enumerate existing documents.
    for attempt in range(2):
        try:
            app = getattr(_connection, 'app', None)
            if app is None:
                app = connect()
            presentations = read(lambda: app.Presentations)
            count = read(lambda: presentations.Count)
            if type(count) is not int or count < 0:
                raise AttributeError('Presentations.Count 无效')
            if hasattr(_connection, 'app'):
                _connection.app = app
            break
        except (AttributeError, com_error) as exc:
            if hasattr(_connection, 'app'):
                _connection.app = None
            if attempt or (isinstance(exc, com_error) and exc.hresult not in busy | detached):
                raise ValueError(f'WPS Presentations 未就绪，未打开 {target}。{exc}。{_WPS_HELP}') from exc
            app = presentations = None
        time.sleep(.3)

    # A shared server may reuse an existing user document for the same path.
    # A unique sibling preserves relative links without reading any user deck.
    private = readonly and count > 0
    if private:
        from uuid import uuid4
        target = source.with_name(f'wps-{uuid4().hex}{source.suffix}')
    if private or not readonly:
        copy_hash = _wps_copy(source, target)
        target = target.resolve()

    def flag(name):
        value = read(lambda: getattr(deck, name))
        if type(value) not in (int, bool) or value not in (-1, 0, 1):
            raise ValueError(f'WPS {name} 状态无效，未关闭 {target}')
        return bool(value)

    def check_target():
        name = read(lambda: deck.FullName)
        if not isinstance(name, str) or Path(name).resolve() != target or flag('ReadOnly') != readonly:
            raise ValueError(f'WPS 返回的路径或只读状态不符，已停止操作，未关闭该对象。预期 {target}')

    try:
        deck = presentations.Open(str(target), readonly, False, False)
        if deck is None:
            raise AttributeError('Open 未返回文档')
        check_target()
    except (AttributeError, TypeError, com_error) as exc:
        raise ValueError(f'WPS Open 或身份确认失败，未重发或关闭。请核对 {target}。{exc}') from exc

    def release_copy():
        # SaveAs(PPTX) can change FullName and ReadOnly. Never mark a renamed
        # or unexpectedly writable document as saved. A PDF export may already
        # have Saved=True and expose no setter at all.
        try:
            if not flag('Saved'):
                check_target()
                try:
                    deck.Saved = True
                except (AttributeError, com_error) as exc:
                    # A lost response is not evidence that the write failed.
                    if not flag('Saved'):
                        raise
                    print(f'WPS Saved 写入响应异常，已回读确认，未重写 {target}。{exc}', file=sys.stderr)
                else:
                    if not flag('Saved'):
                        raise ValueError(f'WPS Saved 标记未生效，未关闭 {target}')
        except (AttributeError, com_error) as exc:
            raise ValueError(f'WPS 无法确认 Saved，未关闭。请核对本次副本 {target}。{exc}') from exc
        try:
            deck.Close()
            if hasattr(_connection, "app"):
                _connection.ready_after = time.monotonic() + 1.7
        except (AttributeError, TypeError, com_error) as exc:
            raise ValueError(f'WPS Close 结果未确认，未重复关闭。请核对 {target}。{exc}') from exc
        if private:
            if fingerprint(target) != copy_hash:
                raise ValueError(f'只读副本内容变化，已保留 {target}，请复核')
            target.unlink()

    try:
        yield app, deck
    except BaseException as original:
        try:
            release_copy()
        except Exception as cleanup:
            print(f'WPS 收尾也失败，{target}。{cleanup}', file=sys.stderr)
            if hasattr(original, 'add_note'):
                original.add_note(f'WPS 收尾也失败，{cleanup}')
        if isinstance(original, (AttributeError, com_error)):
            raise ValueError(f'WPS 操作失败，{target}。{original}。若涉及 SaveAs，请核对输出，未重发。') from original
        raise
    else:
        release_copy()


def live_shapes(collection):
    for shape in collection:
        yield shape
        if int(shape.Type) == 6:
            yield from live_shapes(shape.GroupItems)


def match_wps_box(shapes, page, ident, name):
    matches = [shape for shape in shapes if int(shape.Id) == ident and str(shape.Name) == name]
    if not matches:
        matches = [shape for shape in shapes if str(shape.Name) == name]
    if len(matches) != 1:
        raise ValueError(f'WPS could not identify one box on page {page}, shape {ident}')
    return matches[0]


def check_declared_textboxes(path, declarations):
    from delivery_preflight import presentation_slide_parts
    from strict_delivery import indexed_nodes, node_kind, validate_role

    if not isinstance(declarations, dict):
        raise ValueError('Textbox declarations require a slides object')
    checked = 0
    with ZipFile(path) as package:
        parts = presentation_slide_parts(package)
        for page, spec in declarations.items():
            entries = [item for item in spec.get('objects', []) if 'native_textbox' in item]
            if not entries:
                continue
            number = int(page)
            if not 1 <= number <= len(parts):
                raise ValueError(f'Textbox declaration refers to missing slide {page}')
            nodes = indexed_nodes(ET.fromstring(package.read(parts[number - 1])))
            seen = set()
            for item in entries:
                validate_role(item, f'slide {page}')
                identity = item.get('shape_id', item.get('name'))
                if 'shape_id' in item:
                    ids = [identity] if identity in nodes else []
                else:
                    ids = [key for key, node in nodes.items()
                           if object_identity(node).get('name') == identity]
                if len(ids) != 1 or ids[0] in seen:
                    raise ValueError(f'Expected a distinct native text box on slide {page}, object {identity}')
                key = ids[0]
                seen.add(key)
                node = nodes[key]
                if node_kind(node, None) != 'textbox':
                    raise ValueError(f'Expected a native text box on slide {page}, object {identity}')
                if 'text' in item and object_text(node).strip() != item['text'].strip():
                    raise ValueError(f'Text box contents do not match the declared editing unit on slide {page}, object {identity}')
                checked += 1
    return checked


def fit_widths(source, target, declarations):
    from strict_delivery import validate_role

    with ZipFile(source) as package:
        slides = inventory(package)
    requested = {}
    for page, spec in declarations.items():
        for item in spec.get('objects', []):
            if 'fit_width' not in item:
                continue
            validate_role(item, f'slide {page}')
            number = int(page)
            _, _, boxes = slides.get(number, (None, None, {}))
            matches = [i for i, (_, name, _) in boxes.items()
                       if i == item.get('shape_id') or name == item.get('name')]
            if len(matches) != 1 or (number, matches[0]) in requested:
                raise ValueError(f'Expected a distinct native box for fit_width on slide {page}')
            key = (number, matches[0])
            shape, _, _ = boxes[matches[0]]
            texts = shape.findall('p:txBody/a:p', NS)
            if (len(texts) != 1 or texts[0].find('a:br', NS) is not None
                    or object_text(shape).strip() != item['text'].strip()):
                raise ValueError(f'Expected the declared single paragraph in native box {key}')
            requested[key] = None
    if not requested:
        raise ValueError('No independent text boxes were declared with fit_width')

    with open_wps(source) as (_, deck):
        for page, ident in requested:
            _, _, boxes = slides[page]
            _, name, bounds = boxes[ident]
            live = list(live_shapes(deck.Slides(page).Shapes))
            frame = match_wps_box(live, page, ident, name).TextFrame2
            tr = frame.TextRange
            if int(tr.ParagraphFormat.Alignment) != 1:
                raise ValueError(f'fit_width requires a left-aligned box on page {page}, object {ident}')
            original_height = float(tr.BoundHeight)
            # Compare with unwrapped text in the application's layout engine.
            frame.AutoSize = 0
            frame.WordWrap = 0
            if original_height <= 0 or not near(original_height, float(tr.BoundHeight)):
                raise ValueError(f'fit_width requires a single displayed line on page {page}, object {ident}')
            content = float(tr.BoundLeft) + float(tr.BoundWidth) - bounds[0] + float(frame.MarginRight)
            if not isfinite(content) or content <= 0:
                raise ValueError(f'Invalid WPS text bounds on page {page}, object {ident}')
            width = min(bounds[2], ceil(content + max(12, min(25, content * .045))))
            requested[page, ident] = (width, original_height)
    by_part = {}
    for (page, ident), (width, _) in requested.items():
        part, tree, boxes = slides[page]
        boxes[ident][0].find('p:spPr/a:xfrm/a:ext', NS).set('cx', str(round(width * EMU_PER_PT)))
        by_part[part] = tree
    with ZipFile(source) as base, ZipFile(target, 'x') as result:
        for item in base.infolist():
            data = (ET.tostring(by_part[item.filename], encoding='UTF-8', xml_declaration=True, standalone=True)
                    if item.filename in by_part else base.read(item))
            result.writestr(item, data)
    try:
        with open_wps(target) as (_, deck):
            for (page, ident), (_, height) in requested.items():
                live = list(live_shapes(deck.Slides(page).Shapes))
                name = slides[page][2][ident][1]
                tr = match_wps_box(live, page, ident, name).TextFrame2.TextRange
                if not near(height, float(tr.BoundHeight)):
                    raise ValueError(f'Width changed wrapping on page {page}, object {ident}')
    except Exception:
        target.unlink()
        raise


def measure_wps(path, slides, height):
    def live_bounds(shape):
        return [float(getattr(shape, k)) for k in ('Left','Top','Width','Height')]

    measured = []
    with open_wps(path) as (app, deck):
        renderer = f'WPS {app.Version}'
        for page, (_, _, boxes) in slides.items():
            if not boxes:
                continue
            exact, named = {}, {}
            for item in live_shapes(deck.Slides(page).Shapes):
                label = str(item.Name)
                exact.setdefault((int(item.Id), label), []).append(item)
                named.setdefault(label, []).append(item)
            for ident, (_, name, bounds) in boxes.items():
                hits = exact.get((ident,name)) or named.get(name,[])
                if len(hits)!=1:
                    raise ValueError(f'WPS could not identify one box on page {page}, shape {ident}')
                shape = hits[0]
                frame = shape.TextFrame2
                frame.AutoSize = 0
                frame.WordWrap = -1
                frame.AutoSize = 1
                measured.append(row(page, ident, name, bounds, live_bounds(shape), near(bounds[1] + bounds[3], height)))
    return renderer, measured


def verify_members(slides, evidence, normalized=False):
    entries = evidence['measurements']
    members = {(x['slide'], x['shape_id']): x for x in entries}
    expected = {(p,i) for p, (_, _, boxes) in slides.items() for i in boxes}
    if len(members) != len(entries) or set(members) != expected:
        raise ValueError('Geometry evidence must cover every in-scope native auto-growing textbox exactly once')
    for page, (_, _, boxes) in slides.items():
        for ident, (_, name, bounds) in boxes.items():
            item = members[(page, ident)]
            source = item['source_pt']
            height = item['natural_height_pt']
            if (item['name'] != name or not isinstance(source, list) or len(source) != 4
                    or any(type(value) not in (int, float) or not isfinite(value) for value in source)
                    or min(source[2:]) <= 0 or type(height) not in (int, float)
                    or not isfinite(height) or height <= 0
                    or type(item.get('bottom_anchored', False)) is not bool):
                raise ValueError(f'Invalid or mismatched evidence on page {page}, shape {ident}')
            expected_y = source[1] + source[3] - height if normalized and item.get('bottom_anchored') else source[1]
            expected_bounds = (source[0], expected_y, source[2], height if normalized else source[3])
            if not all(near(x, y) for x, y in zip(expected_bounds, bounds)):
                raise ValueError(f'Invalid or mismatched evidence on page {page}, shape {ident}')
    return members


def verify(deck, evidence_file):
    """Read a saved measurement record without attributing its claims to this process."""
    evidence = json.loads(Path(evidence_file).read_text(encoding='utf-8-sig'))
    return verify_geometry(deck, evidence)


def verify_geometry(deck, evidence, *, wps_executed=False):
    if evidence.get('schema_version') not in {1, 2} or not evidence.get('renderer'):
        raise ValueError('Unknown or unlabelled textbox geometry evidence')
    if evidence['schema_version'] == 2 and (
            evidence.get('measurement_method') not in {'wps', 'external_reflow'} or not evidence.get('operation')
            or (evidence['measurement_method'] == 'external_reflow' and not evidence.get('reflowed_sha256'))):
        raise ValueError('Missing textbox measurement provenance')
    digest = fingerprint(deck)
    if digest not in {evidence.get('source_sha256'), evidence.get('normalized_sha256')}:
        return {'checked': 0, 'renderer': evidence['renderer'], 'geometry_consistency': 'FAIL',
                'application_reflow': 'NOT_VERIFIED', 'issues': [{'kind': 'textbox_geometry_version_mismatch'}]}
    pending = []
    with ZipFile(deck) as package:
        slides = inventory(package, evidence.get('scope'), pending)
    members = verify_members(slides, evidence, digest == evidence.get('normalized_sha256'))
    issues = []
    for page, (_, _, boxes) in slides.items():
        for ident, (_, name, bounds) in boxes.items():
            natural = members[(page,ident)]['natural_height_pt']
            if not near(bounds[3], natural):
                issues.append({'kind':'textbox_saved_height', 'slide':page, 'shape_id':ident, 'name':name,
                               'saved_pt':round(bounds[3],4),'natural_pt':round(natural,4)})
    method = evidence.get('measurement_method', 'legacy')
    return {'checked':len(members), 'renderer':evidence['renderer'], 'issues':issues,
            'pending': pending,
            'measurement_method': method,
            'geometry_consistency': 'FAIL' if issues else 'PASS' if members and not pending else 'NOT_VERIFIED',
            'application_reflow': 'PASS' if wps_executed and not evidence.get('draft_only') and method == 'wps' and members and not pending else 'NOT_VERIFIED'}


def normalize(source, destination, slides, evidence, scope):
    if source.resolve() == destination.resolve():
        raise ValueError('Normalize to a separate output file')
    if evidence.get('scope') != scope:
        raise ValueError('Revision writeback requires the matching current --contract')
    if fingerprint(source) != evidence['source_sha256']:
        raise ValueError('Normalize only the measured source PPTX')
    with ZipFile(source) as package:
        physical_bottom = page_height(package)
    members = verify_members(slides, evidence)
    replacements = {}
    for page, (part, tree, boxes) in slides.items():
        changed = False
        for ident, (shape, name, bounds) in boxes.items():
            natural = members[(page,ident)]['natural_height_pt']
            desired = round(natural*EMU_PER_PT)
            if round(bounds[3]*EMU_PER_PT) != desired:
                bottom_anchored = near(bounds[1] + bounds[3], physical_bottom)
                if members[(page, ident)].get('bottom_anchored', False) != bottom_anchored:
                    raise ValueError(f'Invalid bottom anchor on page {page}, shape {ident}')
                if scope is not None:
                    declarations = [item for item in scope[str(page)]['objects']
                                    if item.get('shape_id') == ident or item.get('name') == name]
                    required = {"height", "geometry"} if bottom_anchored else {"height"}
                    if (len(declarations) != 1
                            or "name" in declarations[0] and sum(box[1] == name for box in boxes.values()) != 1
                            or not required <= set(declarations[0].get('allowed_changes', []))):
                        raise ValueError(f'Writeback on page {page}, shape {ident} needs authorization: '
                                         + ', '.join(sorted(required)))
                    target_height = declarations[0].get('height_pt')
                    if target_height is not None and not near(target_height, natural):
                        raise ValueError(f'Measured height on page {page}, shape {ident} is outside the approved target')
                transform = shape.find('p:spPr/a:xfrm', NS)
                if bottom_anchored:
                    transform.find('a:off', NS).set('y', str(round((bounds[1] + bounds[3]) * EMU_PER_PT) - desired))
                transform.find('a:ext', NS).set('cy', str(desired))
                changed = True
        if changed:
            replacements[part] = ET.tostring(tree, encoding='UTF-8', xml_declaration=True, standalone=True)
    with ZipFile(source) as original, ZipFile(destination, 'x') as final:
        for item in original.infolist():
            final.writestr(item, replacements[item.filename] if item.filename in replacements else original.read(item))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('pptx', type=Path)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument('--wps', action='store_true', help='Measure with the WPS background document API')
    mode.add_argument('--reflowed', type=Path, help='Measure identical content and widths from a reflowed PPTX')
    mode.add_argument('--check-objects', action='store_true',
                      help='Check native textbox identities and declared text without a layout application')
    parser.add_argument('--renderer', help='Name and version for --reflowed')
    parser.add_argument('--operation', help='Actual native reflow operation performed on the independent copy')
    parser.add_argument('--contract', type=Path, help='Limit revision measurements to declared objects')
    parser.add_argument('--evidence', type=Path, help='Geometry evidence input or output')
    parser.add_argument('--output', type=Path, help='Write a new PPTX with calibrated text box heights')
    parser.add_argument('--width-output', type=Path,
                        help='Size declared fit_width boxes via WPS and save a distinct intermediate copy')
    args = parser.parse_args()
    inputs = {path.resolve() for path in (args.pptx, args.reflowed, args.contract) if path}
    if args.check_objects:
        if not args.contract or args.evidence or args.output or args.width_output:
            parser.error('--check-objects takes a PPTX and --contract only')
        try:
            contract = json.loads(args.contract.read_text(encoding='utf-8-sig'))
            checked = check_declared_textboxes(args.pptx, contract['slides'])
            if not checked:
                raise ValueError('No native text boxes were declared')
        except (BadZipFile, OSError, ValueError, KeyError, TypeError, ET.XMLSyntaxError) as exc:
            parser.exit(2, str(exc)+'\n')
        print(json.dumps({'checked': checked, 'status': 'PASS'}))
        return 0
    if not args.evidence:
        parser.error('--evidence is required for geometry measurement and verification')
    if args.evidence.resolve() in inputs or (args.output and args.evidence.resolve() == args.output.resolve()):
        parser.error('Evidence must be separate from input and output files')
    if args.output and args.output.resolve() in inputs:
        parser.error('Output must be separate from the input files')
    if args.width_output:
        if not args.wps or not args.contract or not args.output:
            parser.error('--width-output requires --wps, --contract and --output')
        if args.width_output.resolve() in inputs | {args.output.resolve(), args.evidence.resolve()}:
            parser.error('Width output must be separate from the input, evidence and final output')
    if args.reflowed and (not (args.renderer or '').strip() or not (args.operation or '').strip()):
        parser.error('--reflowed requires --renderer and --operation')
    try:
        contract = json.loads(args.contract.read_text(encoding='utf-8-sig')) if args.contract else {}
        scope = contract['slides'] if contract.get('mode') == 'revision' else None
        if scope is not None and (not isinstance(scope, dict) or not scope):
            raise ValueError('Revision measurement scope must declare the affected slides')
        if contract.get('mode') in ('full', 'sample'):
            check_declared_textboxes(args.pptx, contract['slides'])
        if args.width_output:
            if contract.get('mode') not in ('full', 'sample'):
                raise ValueError('Width calibration requires a full or sample contract')
            fit_widths(args.pptx, args.width_output, contract['slides'])
            args.pptx = args.width_output
        if args.wps or args.reflowed:
            with ZipFile(args.pptx) as package:
                slides = inventory(package, scope)
                height = page_height(package)
            source_digest = fingerprint(args.pptx)
            if args.wps:
                renderer, rows = measure_wps(args.pptx, slides, height)
                provenance = dict(measurement_method='wps', operation='TextFrame2.AutoSize reset and reflow')
            else:
                reflow_digest = fingerprint(args.reflowed)
                if args.reflowed.resolve() == args.pptx.resolve() or reflow_digest == source_digest:
                    raise ValueError('Reflow measurement requires an independent saved copy')
                with ZipFile(args.pptx) as original, ZipFile(args.reflowed) as ref:
                    rows = list(measure_from_file(slides, inventory(ref, scope), original, ref))
                renderer = args.renderer
                provenance = dict(measurement_method='external_reflow', operation=args.operation.strip(),
                                  reflowed_sha256=reflow_digest)
            evidence = dict(schema_version=2, source_sha256=source_digest, renderer=renderer,
                            scope=scope, measurements=rows, **provenance)
        else:
            evidence = json.loads(args.evidence.read_text(encoding='utf-8-sig'))
            if args.output:
                if evidence.get('schema_version') != 2:
                    raise ValueError('Collect version 2 evidence before writing calibrated geometry')
                with ZipFile(args.pptx) as package:
                    slides = inventory(package, scope)
        if args.contract and evidence.get('scope') != scope:
            raise ValueError('Geometry evidence does not match the supplied contract scope')
        if args.output:
            normalize(args.pptx, args.output, slides, evidence, scope)
            evidence['normalized_sha256'] = fingerprint(args.output)
        if args.wps or args.reflowed or args.output:
            args.evidence.write_text(json.dumps(evidence, ensure_ascii=False, indent=2),encoding='utf8')
        result = verify_geometry(args.output or args.pptx, evidence, wps_executed=args.wps)
        print(json.dumps(result,ensure_ascii=False,indent=2))
        return 1 if result['issues'] else 0
    except (BadZipFile, OSError, ValueError, KeyError, TypeError, ET.XMLSyntaxError) as exc:
        parser.exit(2, str(exc)+'\n')


if __name__ == '__main__':
    raise SystemExit(main())
