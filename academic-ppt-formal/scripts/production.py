"""In-process evidence for native production. Inactive during standalone diagnostics.

A build observes the actual open/save and component calls, then checks the saved
presentation. This prevents accidental mixing of runs. It is not a sandbox or
a signature against a party that controls the interpreter and work directory.
"""
from __future__ import annotations
from contextlib import contextmanager
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile
import json
import sys

_ACTIVE = None
_ROOT = Path(__file__).resolve().parent
_ANCILLARY = {'header','source','heading','header_rule','divider','frame','summary_label',
              'leader','connector','flow_arrow','shape','group','independent_condition'}
_DATA = {'table','chart','picture'}

def digest(path):
    h = sha256()
    with Path(path).open('rb') as src:
        for chunk in iter(lambda: src.read(1048576), b''):
            h.update(chunk)
    return h.hexdigest()

def _members(path):
    with ZipFile(path) as z:
        if len(set(z.namelist())) != len(z.namelist()):
            raise ValueError('演示稿包含同名部件，请重新另存独立副本')
        return {k: sha256(z.read(k)).hexdigest() for k in z.namelist() if not k.endswith('/')}

def _live(presentation):
    buf = BytesIO()
    presentation.save(buf)
    buf.seek(0)
    return _members(buf)

def _visible(slide):
    return slide._element.get('show', '1') not in ('false','0')

def _source(path):
    return {'path': str(Path(path).resolve()), 'sha256': digest(path)}

def opened(deck, path):
    """Record the actual custom template opened by template_guard."""
    if _ACTIVE is not None:
        _ACTIVE.custom.append((deck, _source(path)))
    return deck

def asset(path, role):
    if _ACTIVE is not None:
        _ACTIVE.assets[role] = _source(path)

def native_start(deck, portable):
    if _ACTIVE is not None:
        _ACTIVE.started[deck] = ('portable' if portable else 'blue', dict(_ACTIVE.assets))

def native_saved(deck, path, story):
    if _ACTIVE is not None and Path(path).resolve() == _ACTIVE.output:
        _ACTIVE.saved = (deck, digest(path), Path(story).resolve())

def template_page(page):
    if _ACTIVE is not None:
        _ACTIVE.pages[page.slide.part] = page

def register(page, shape, role):
    if _ACTIVE is None:
        return
    # Capture the actual component used. Calls to reg() in an author file are
    # distinguishable from native drawing functions and from retained objects.
    caller = sys._getframe(2)
    module = Path(caller.f_code.co_filename)
    api = 'reg'
    if module.parent == _ROOT and module.stem in ('rich_deck','evidence_parts','research_layout','composition','visual_data','whole_page'):
        api = module.stem + '.' + caller.f_code.co_name
    _ACTIVE.components.setdefault(page.slide.part, {})[shape.shape_id] = (role,api,shape._element)
    if page.theme:
        page.plan.setdefault('native_roles',{})[str(shape.shape_id)] = role

def reflow(source, deck):
    """Preserve custom object lineage through the supplied note fitter only."""
    if _ACTIVE is None:
        return
    candidate = _members(source)
    for before, src in list(_ACTIVE.custom):
        if candidate != _live(before):
            continue
        _ACTIVE.custom.append((deck,src))
        for a, b in zip(before.slides,deck.slides):
            if a.part in _ACTIVE.pages:
                _ACTIVE.pages[b.part] = _ACTIVE.pages[a.part]
            after = {s.shape_id:s._element for s in b.shapes}
            for sid,(role,api,_) in _ACTIVE.components.get(a.part,{}).items():
                if sid in after:
                    _ACTIVE.components.setdefault(b.part,{})[sid] = role,api,after[sid]
        return

@contextmanager
def observe(output):
    global _ACTIVE
    if _ACTIVE is not None:
        raise ValueError('一次制作只绑定一个正式输出')
    trace = Trace(output)
    _ACTIVE = trace
    try:
        yield trace
    finally:
        _ACTIVE = None

class Trace:
    def __init__(self, output):
        self.output = Path(output).resolve()
        self.started = {}
        self.assets = {}
        self.saved = None
        self.custom = []
        self.pages = {}
        self.components = {}

    def collect(self, mode, template, story, scope=None):
        from finish_blue import page_map, fixed_page
        if not self.output.is_file() or self.output.is_symlink():
            raise ValueError('制作脚本没有生成指定的新 PPTX。核对输出文件名和脚本工作目录')
        files = _members(self.output)
        selected = {}
        if mode == 'custom':
            deck = next((p for p,src in self.custom if src==template and _live(p)==files),None)
            if deck is None:
                raise ValueError('成稿与 open_template 打开的指定原件不符。请在该原件的内存副本上制作并直接另存，勿事后修改 XML')
            selected['custom'] = template
        else:
            if self.saved is None:
                raise ValueError('未见本轮 Deck.save 写入指定演示稿。请从当前 Skill 的 Deck 对象制作，不能事后复制文件')
            owner, output_hash, origin = self.saved
            if output_hash != digest(self.output) or origin != Path(story).resolve():
                raise ValueError('Deck.save 后文件被另改，或使用了另一份提纲。用本轮提纲重新制作')
            family, assets = self.started.get(owner,(None,{}))
            if family != ('portable' if mode=='portable' else 'blue'):
                raise ValueError('实际起稿路径与指定模板不符')
            deck = owner.p
            if family == 'portable':
                selected['portable'] = _source(_ROOT.parent/'references/rich_style_profile.json')
                selected['portable']['created_by'] = 'template_guard.start_blank'
            else:
                required = {'body'}
                if mode in ('research','paper'):required.add('closing')
                if mode=='paper':required.add('paper_opening')
                if not required.issubset(assets):
                    raise ValueError('没有读取所需的配套模板原件')
                selected = {k:assets[k] for k in sorted(required)}
        shown = [n for n,s in enumerate(deck.slides,1) if _visible(s)]
        plan_file = self.output.with_suffix('.plan.json')
        if not plan_file.is_file():
            raise ValueError('缺同名 .plan.json。自带模板用 save_template 保存已登记的实际页纲')
        plan = page_map(json.loads(plan_file.read_text('utf-8-sig')),mode,shown,len(deck.slides),scope)
        rows = {}
        if scope:
            if set(plan)!=set(scope['pages']):
                raise ValueError('小修页纲应逐页覆盖用户指定的实体页，不能混入其他页面')
            return dict(assets=selected,visible=shown,components={},scope=scope,origin='template_guard.open_template')
        for n in shown:
            slide = deck.slides[n-1]
            spec = plan.get(str(n),{})
            if mode == 'custom':
                if fixed_page(spec) and not any(s.has_chart or s.has_table for s in slide.shapes):
                    continue
                if slide.part not in self.pages:
                    raise ValueError(f'第 {n} 页没有从 Page.on_template 构建。固定封面或章节请在页纲中登记真实角色')
                bound = self.pages[slide.part].plan
                for key in ('theme','native_roles','read','source','focus'):
                    if spec.get(key)!=bound.get(key):
                        raise ValueError(f'第 {n} 页的 {key} 与实际构图不符，保存 p.plan 的原始内容')
            elif owner.pages[str(n)].get('page_role')!='body':
                continue
            present = {s.shape_id:s for s in slide.shapes}
            registered = self.components.get(slide.part,{})
            calls = []
            meaningful = False
            for sid,(role,api,element) in sorted(registered.items()):
                s = present.get(sid)
                if s is None or s._element is not element:
                    raise ValueError(f'第 {n} 页对象 {sid} 已被换掉。请在当前原生对象上修改')
                text = s.text.strip() if s.has_text_frame else ''
                if role not in _ANCILLARY and api != 'reg' and (role in _DATA or text):
                    meaningful = True
                calls.append(dict(id=sid,role=role,api=api))
            if not meaningful:
                raise ValueError(f'第 {n} 页缺少实际正文部件。请用原生文字、图表、表格、原图等表达判断，保留旧对象可用 p.retain')
            if mode=='custom':
                for sid,(role,_,_) in registered.items():
                    pic=present[sid]
                    if role=='picture' and pic.width*pic.height>=.88*deck.slide_width*deck.slide_height and not any(
                        v['role'] not in _ANCILLARY|{'picture'} and v['api']!='reg' for v in calls):
                        raise ValueError(f'第 {n} 页几乎只有一张整页图。保持科研原图并恢复可编辑的说明或数据，不能用整页截图冒充原生稿')
            rows[str(n)]=calls
        if not rows:
            raise ValueError('没有找到可核验的正文页。只需审阅或提纲时不要宣称已完成整稿')
        return dict(assets=selected,visible=shown,components=rows,
                    origin='template_guard.open_template' if mode=='custom' else 'rich_deck.Deck.save')
