"""Build or verify the explicitly listed Skill release files."""
import argparse
from hashlib import sha256
import json
from pathlib import Path, PurePosixPath
import re
from urllib.parse import unquote, urlsplit
from zipfile import ZipFile, ZIP_DEFLATED

ROOT = Path(__file__).resolve().parents[1]
MANIFEST = "release_files.json"
LINK = re.compile(r"\]\((<[^>\n]+>|[^)\s]+)\)")
HEADING = re.compile(r"^#{1,6}\s+(.+?)\s*$", re.M)


def manifest(root):
    value = json.loads((root / MANIFEST).read_text("utf-8"))
    names = value["files"]
    if value["schema_version"] != 1 or not isinstance(names, list) or len(names) != len(set(names)):
        raise ValueError("Invalid publication manifest")
    if not {MANIFEST, "SKILL.md"} <= set(names):
        raise ValueError("Missing release manifest or Skill entrypoint")
    for name in names:
        path = PurePosixPath(name)
        if ((path.suffix not in {".md", ".json", ".yaml", ".py"} and name != "requirements.txt")
                or path.parts[0] in {"assets", "examples", "tests"}):
            raise ValueError(f"Publish rules and tools only: {name}")
        if (name != path.as_posix() or path.is_absolute() or ".." in path.parts or "\\" in name
                or "__pycache__" in path.parts or path.suffix in {".pyc", ".pdf", ".log"}
                or not (root / name).is_file() or not (root / name).resolve().is_relative_to(root.resolve())):
            raise ValueError(f"Invalid publication member: {name}")
    return names


def headings(data):
    anchors = set()
    for title in HEADING.findall(data):
        slug = re.sub(r"[^\w -]", "", title.lower().strip()).replace(" ", "-")
        anchors.add(slug)
    return anchors


def check_links(root, names):
    for name in names:
        if not name.endswith(".md"):
            continue
        doc = root / name
        data = re.sub(r"(?ms)^\s*~~~.*?^\s*~~~\s*$|^\s*\x60{3}.*?^\s*\x60{3}\s*$", "", doc.read_text("utf-8"))
        for target in LINK.findall(data):
            link = urlsplit(target.strip("<>"))
            if link.scheme in {"https", "http"}:
                continue
            if link.scheme or link.netloc or link.path.startswith("/"):
                raise ValueError(f"Non-portable link in {name}: {target}")
            path = (doc.parent / unquote(link.path)).resolve() if link.path else doc.resolve()
            if not path.is_relative_to(root.resolve()) or path.relative_to(root.resolve()).as_posix() not in names:
                raise ValueError(f"Missing published target in {name}: {target}")
            if link.fragment and path.suffix == ".md" and unquote(link.fragment) not in headings(path.read_text("utf-8")):
                raise ValueError(f"Missing anchor in {name}: {target}")


def validate(root):
    names = manifest(root)
    check_links(root, names)
    check_review_hashes(root)
    for name in names:
        if name.endswith(".py"):
            compile((root / name).read_bytes(), name, "exec")
    return names


def check_review_hashes(root):
    expected=json.loads((root/MANIFEST).read_text('utf8')).get('review_sha256',{})
    if set(expected)!={'proof.py','deck_review.py','peer.py','package_release.py','plan.py','research.py','reading.py','render_review.py','rich_deck.py','template_guard.py','relation_check.py'}:
        raise ValueError('验收脚本清单不完整')
    for name,value in expected.items():
        if sha256((root/'scripts'/name).read_bytes()).hexdigest()!=value:
            raise ValueError('验收脚本与安装清单不一致 '+name)


def check_review_source(entry):
    """Reject mixed imports even when a wrapper runs the real proof.py."""
    import sys
    scripts=ROOT/'scripts'
    paths={scripts/Path(n).name for n in manifest(ROOT) if n.startswith('scripts/')}
    if Path(entry).resolve() not in paths:
        raise ValueError('验收入口与安装目录不一致')
    for path in paths:
        mod=sys.modules.get(path.stem)
        if mod is not None and Path(getattr(mod,'__file__','') or '').resolve()!=path:
            raise ValueError('验收模块来源不一致 '+path.name)
    check_review_hashes(ROOT)


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("action", choices=("build", "verify"))
    p.add_argument("zip", type=Path)
    args = p.parse_args()
    try:
        names = validate(ROOT)
        expected = {f"academic-ppt-formal/{name}": (ROOT / name).read_bytes() for name in names}
        if args.action == "build":
            with ZipFile(args.zip, "x", ZIP_DEFLATED) as target:
                for name, data in sorted(expected.items()):
                    target.writestr(name, data)
        with ZipFile(args.zip) as target:
            listing = target.namelist()
            if len(listing) != len(expected) or set(listing) != expected.keys():
                raise ValueError("ZIP member list differs from the publication manifest")
            if target.testzip() or any(target.read(n) != data for n, data in expected.items()):
                raise ValueError("ZIP contains inconsistent member data")
    except (OSError, ValueError, KeyError, SyntaxError) as error:
        p.error(str(error))
    print(json.dumps({"members": len(expected), "sha256": sha256(args.zip.read_bytes()).hexdigest(),
                      "status": "PASS"}))


if __name__ == "__main__":
    main()
