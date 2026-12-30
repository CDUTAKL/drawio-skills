"""Tie native and print comparisons to the exact files measured, independently of names."""
from hashlib import sha256
from pathlib import Path


def digest(path):
    """大图和多页稿流式读取。清单记录内容指纹，不保存原文、文件路径或图像。"""
    h = sha256()
    with Path(path).open('rb') as stream:
        while chunk := stream.read(65536):
            h.update(chunk)
    return h.hexdigest()


def source_evidence(records):
    # 同名文件不保证是同一版，尤其是多页 draw.io 的各页 PNG 可以分别替换。
    return [dict(source=row['sourceSha256'],reference=digest(row['reference']))
            for row in records]


def verify_sources(evidence,sources):
    """只有 SVG 与同名 PNG 一一对应时可以做这条独立对照。旧报告必须重新生成。"""
    if not evidence or len(evidence)!=len(sources):
        raise ValueError('Missing source fingerprints or different page count. Re-run QA.')
    for index,(entry,path) in enumerate(zip(evidence,sources,strict=True),1):
        if (path.suffix.lower()!='.svg' or entry.get('source')!=digest(path)
                or entry.get('reference')!=digest(path.with_suffix('.png'))):
            raise ValueError(f'Page {index}: SVG or reference PNG differs from QA. Re-run QA.')


def verify_native(folder,step):
    """正式校验后若只替换了 PDF 或 PPTX，也不允许沿用旧记录。"""
    base = folder/f"round{int(step['round'])}"
    for kind in ('pdf','pptx'):
        expected = step.get('exportSha256',{}).get(kind)
        if not expected or expected!=digest(base.with_suffix('.'+kind)):
            raise ValueError(f'Native {kind.upper()} differs from QA or is not bound. Re-run QA.')
