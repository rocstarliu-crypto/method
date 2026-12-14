import subprocess
from pathlib import Path
from tempfile import TemporaryDirectory
import os
from PIL import Image
from docx import Document
import build_changed_reports as sync

SVG = '<svg xmlns="http://www.w3.org/2000/svg" width="200" height="100"><rect width="200" height="100" fill="blue"/></svg>'
with TemporaryDirectory() as temp:
    old = Path.cwd()
    try:
        os.chdir(temp)
        subprocess.run(["git", "init", "-q"], check=True)
        subprocess.run(["git", "config", "user.name", "test"], check=True)
        subprocess.run(["git", "config", "user.email", "test@example.invalid"], check=True)
        assets = Path("outputs/专题/assets")
        assets.mkdir(parents=True)
        Path(".github").mkdir()
        src = assets.parent / "报告.md"
        docx = src.with_suffix(".docx")
        manifest = Path("manifest")
        for ext in ("png", "jpg", "webp", "gif", "bmp", "tiff"):
            Image.new("RGB", (24, 16), "red").save(assets / ("图." + ext))
        svg = assets / "知识 地图.svg"
        svg.write_text(SVG)
        good = "# 专题\n\n正文\n\n![知识地图](assets/知识%20地图.svg)\n" + "".join(f"![图](assets/图.{ext})\n" for ext in ("png", "jpg", "webp", "gif", "bmp", "tiff"))
        src.write_text(good)
        assert not sync.run([src], manifest, "")
        assert len(Document(docx).inline_shapes) == 7
        before = docx.read_bytes()
        (assets / "broken.png").write_bytes(b"not an image")
        (assets / "external.svg").write_text('<svg xmlns="http://www.w3.org/2000/svg" width="20" height="20"><image href="https://example.invalid/image.png" width="20" height="20"/></svg>')
        for ref in ("assets/missing.png", "assets/broken.png", "assets/external.svg", "assets/../../private.png", "https://example.invalid/map.png"):
            src.write_text(f"# 专题\n\n![图]({ref})\n")
            assert sync.run([src], manifest, "") and docx.read_bytes() == before and not manifest.read_bytes()
        src.write_text(good)
        unrelated = assets.parent / "无关.md"
        unrelated.write_text("# 无关")
        subprocess.run(["git", "add", "outputs"], check=True)
        subprocess.run(["git", "commit", "-qm", "fixture"], check=True)
        initial = subprocess.check_output(["git", "rev-parse", "HEAD"], text=True).strip()
        svg.write_text(SVG.replace("blue", "green"))
        assert sync.candidates(initial, "", str(src)) == [src]
        subprocess.run(["git", "add", str(svg)], check=True)
        subprocess.run(["git", "commit", "-qm", "change SVG only"], check=True)
        assert sync.candidates(initial, "HEAD", "") == [src]
    finally:
        os.chdir(old)
print("图片转换回归通过")
