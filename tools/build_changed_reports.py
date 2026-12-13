"""Convert changed Method reports without overwriting hand-edited Word files."""
import argparse
import hashlib
import json
import os
import subprocess
import tempfile
from pathlib import Path
from zipfile import ZipFile
from docx import Document
from md_to_docx import build

LEDGER = Path(".github/method-docx-generated.json")

def report(raw):
    p = Path(raw)
    if (p.is_absolute() or ".." in p.parts or len(p.parts)<2 or p.parts[0]!="outputs"
        or p.suffix.lower()!=".md" or p.name.lower()=="readme.md" or not p.is_file()
        or p.is_symlink() or not p.resolve().is_relative_to(Path("outputs").resolve())):
        return None
    return p

def candidates(before, after, requested):
    if requested:
        p = report(requested)
        if not p:
            raise ValueError("请选择 outputs/ 下的成果正文，README 不转换。")
        return [p]
    if not before or not after:
        raise ValueError("缺少提交范围；手动运行请填写一份正文路径。")
    if set(before) == {"0"}:
        cmd = ["ls-tree","-r","--name-only","-z",after,"--","outputs"]
    else:
        cmd = ["diff","--no-renames","--diff-filter=AM","--name-only","-z",before,after,"--","outputs"]
    raw = subprocess.check_output(["git",*cmd])
    return sorted({p for n in raw.split(b"\0") if n if (p:=report(os.fsdecode(n)))})

def sha(data):
    return hashlib.sha256(data).hexdigest()

def validate(src, out):
    with ZipFile(out) as z:
        if z.testzip() or "word/document.xml" not in z.namelist():
            raise ValueError(f"Word 文件损坏：{out}")
    doc = Document(out)
    fenced = False
    images = 0
    for line in src.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if line.startswith(chr(96)*3):
            fenced = not fenced
        elif not fenced and line.startswith("![") and "](" in line and line.endswith(")"):
            images += 1
    if len(doc.inline_shapes)!=images or not any(p.text.strip() for p in doc.paragraphs):
        raise ValueError(f"Word 正文或嵌入图片不符：{src}")

def run(sources, manifest):
    manifest.write_bytes(b"")
    if not sources:
        print("没有新增或修改的成果正文，跳过转换。")
        return
    entries = json.loads(LEDGER.read_text(encoding="utf-8")) if LEDGER.exists() else {}
    publish, conflicts = [], []
    for p in sources:
        dst = p.with_suffix(".docx")
        if dst.is_symlink() or (dst.exists() and entries.get(dst.as_posix()) != sha(dst.read_bytes())):
            conflicts.append(dst)
            continue
        publish.append((p,dst))
    if conflicts:
        raise ValueError("以下 Word 未登记为自动生成或已人工改动，整批不覆盖："
                         + "；".join(str(p) for p in conflicts))
    with tempfile.TemporaryDirectory(prefix="method-docx-") as td:
        stages = []
        for i,(p,dst) in enumerate(publish):
            out = Path(td)/f"{i}.docx"
            build(p,out)
            validate(p,out)
            stages.append((dst,out))
        for dst,out in stages:
            data = out.read_bytes()
            dst.write_bytes(data)
            entries[dst.as_posix()] = sha(data)
    LEDGER.write_text(json.dumps(entries,ensure_ascii=False,indent=2,sort_keys=True)+"\n",encoding="utf-8")
    manifest.write_bytes(b"".join(os.fsencode(dst)+b"\0" for dst in [*(dst for _,dst in publish),LEDGER]))
    print(f"逐份校验通过：{len(publish)} 份 Word。")

if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("--before")
    p.add_argument("--after")
    p.add_argument("--report",default="")
    p.add_argument("--manifest",type=Path,required=True)
    a = p.parse_args()
    run(candidates(a.before,a.after,a.report),a.manifest)
