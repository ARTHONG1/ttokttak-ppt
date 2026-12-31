import json
from pathlib import Path


def folders(root):
    settings = root / 'settings.json'
    if settings.is_file():
        base = Path(json.loads(settings.read_text(encoding='utf-8'))['desktop_folder'])
        return base / 'INPUT', base / 'OUTPUT'
    return root / 'input', root / 'workspace/output'


def require_working(path):
    p = Path(path).resolve()
    work = Path(__file__).resolve().parents[1] / 'workspace/working'
    if p.parent != work.resolve() or not p.name.endswith('.working.pptx') or not p.is_file():
        raise ValueError('먼저 prepare로 작업 사본을 만드세요. 원본은 편집할 수 없습니다.')
    return p
