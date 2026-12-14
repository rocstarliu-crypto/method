"""Synchronize changed Method Markdown to its downloadable Word counterpart."""
import argparse
import hashlib
import json
import os
import subprocess
import tempfile
from pathlib import Path
from urllib.parse import unquote
from zipfile import ZipFile
from docx import Document
from md_to_docx import build, image_reference
from patch_docx_text import patch_plain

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
        cmd = ["diff","--no-renames","--diff-filter=AMD","--name-only","-z",before,after,"--","outputs"]
    raw = subprocess.check_output(["git",*cmd])
    changed = {Path(os.fsdecode(n)) for n in raw.split(b"\0") if n}
    sources = {p for n in changed if (p := report(str(n)))}
    changed_assets = {}
    for asset in changed:
        if "assets" in asset.parts[1:-1]:
            i = asset.parts.index("assets", 1)
            topic = Path(*asset.parts[:i])
            changed_assets.setdefault(topic, set()).add(asset.relative_to(topic).as_posix())
    for topic, names in changed_assets.items():
        for src in topic.glob("*.md"):
            if not report(str(src)):
                continue
            fenced = False
            for line in src.read_text(encoding="utf-8").splitlines():
                if line.strip().startswith(chr(96)*3):
                    fenced = not fenced
                elif not fenced and (ref := image_reference(line)) and unquote(ref[1]) in names:
                    sources.add(src)
                    break
    return sorted(sources)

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
        elif not fenced and image_reference(line):
            images += 1
    if len(doc.inline_shapes)!=images or not any(p.text.strip() for p in doc.paragraphs):
        raise ValueError(f"Word 正文或嵌入图片不符：{src}")

def run(sources, manifest, revision):
    manifest.write_bytes(b"")
    if not sources:
        print("没有新增或修改的成果正文，跳过转换。")
        return
    entries = json.loads(LEDGER.read_text(encoding="utf-8")) if LEDGER.exists() else {}
    publish, failures = [], []
    with tempfile.TemporaryDirectory(prefix="method-docx-") as td:
        for i, p in enumerate(sources):
            dst = p.with_suffix(".docx")
            out = Path(td) / f"{i}.docx"
            try:
                if dst.is_symlink():
                    raise ValueError("Word 目标是符号链接，不能写入。")
                prior = entries.get(dst.as_posix(), {})
                count = 0
                old_revision = prior.get("source_commit", "") if isinstance(prior, dict) else ""
                if (len(old_revision) == 40 and all(c in "0123456789abcdef" for c in old_revision)
                        and dst.is_file() and prior.get("sha256") == sha(dst.read_bytes())):
                    result = subprocess.run(["git", "show", f"{old_revision}:{p.as_posix()}"],
                                            capture_output=True)
                    assets_unchanged = subprocess.run(
                        ["git", "diff", "--quiet", old_revision, "--", str(p.parent / "assets")]
                    ).returncode == 0
                    if result.returncode == 0 and assets_unchanged:
                        count = patch_plain(result.stdout.decode("utf-8"), p.read_text(encoding="utf-8"), dst, out)
                if count:
                    print(f"保留原版式，替换 {count} 段：{p}")
                else:
                    build(p, out)
                validate(p, out)
                data = out.read_bytes()
                dst.write_bytes(data)
                entries[dst.as_posix()] = {"sha256": sha(data), "source_commit": revision}
                publish.append(dst)
            except Exception as error:
                failures.append(str(p))
                print(f"同步失败，保留原 Word：{p}：{error}", flush=True)
    if publish:
        LEDGER.write_text(json.dumps(entries,ensure_ascii=False,indent=2,sort_keys=True)+"\n",encoding="utf-8")
        manifest.write_bytes(b"".join(os.fsencode(dst)+b"\0" for dst in [*publish,LEDGER]))
    print(f"逐份校验通过：{len(publish)} 份 Word；失败：{len(failures)} 份。")
    return bool(failures)

if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("--before")
    p.add_argument("--after")
    p.add_argument("--report",default="")
    p.add_argument("--manifest",type=Path,required=True)
    a = p.parse_args()
    revision = subprocess.check_output(["git", "rev-parse", "HEAD"], text=True).strip()
    raise SystemExit(int(bool(run(candidates(a.before,a.after,a.report), a.manifest, revision))))
