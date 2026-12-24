"""Immutable file records shared by production, inspection and delivery."""
from hashlib import sha256
from pathlib import Path
import json

def digest(path):
    h = sha256()
    with Path(path).open('rb') as src:
        for chunk in iter(lambda: src.read(1048576), b''):
            h.update(chunk)
    return h.hexdigest()

def load(path):
    return json.loads(Path(path).read_text('utf-8-sig'))

def record(path, label='文件'):
    p=Path(path).expanduser().resolve()
    if not p.is_file():
        raise ValueError(f'{label}不存在或不可读 {p}')
    return dict(path=str(p),sha256=digest(p))

def checked(item, label='文件'):
    if not isinstance(item,dict) or not item.get('path') or not item.get('sha256'):
        raise ValueError(f'缺少{label}的本次记录')
    p=Path(item['path'])
    if not p.is_file() or digest(p)!=item['sha256']:
        raise ValueError(f'{label}丢失或已变化，不能沿用旧核验 {p}')
    return p

def dump(path, obj):
    if path.exists():
        raise FileExistsError(f'{path} 已存在。请在新目录复验，保留原记录')
    with path.open('x',encoding='utf8') as f:
        json.dump(obj,f,ensure_ascii=False,allow_nan=False,indent=2)


