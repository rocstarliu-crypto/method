from pathlib import Path
import re
import sys
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.image.image import Image
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

def clean(s):
    s = s.replace("**", "")
    s = re.sub(r"`([^`]*)`", r"\1", s)
    return s.strip()

def cjk(obj, font="Microsoft YaHei"):
    rPr = obj._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), font)

def add_inline(paragraph, text, bold=False):
    pattern = re.compile(r"\[([^\]]+)\]\((https?://[^\s)]+)\)|(?<![\w/])(https?://[^\s<>]+)")
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = paragraph.add_run(text[pos:m.start()]); r.bold = bold or None; cjk(r)
        link = m[2] or m[3].rstrip(".,;:!?，。；：！？、）)】]")
        label = m[1] or link
        tail = "" if m[2] else m[3][len(link):]
        h = OxmlElement("w:hyperlink")
        h.set(qn("r:id"), paragraph.part.relate_to(link, RT.HYPERLINK, is_external=True))
        r = OxmlElement("w:r")
        props = OxmlElement("w:rPr")
        color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1"); props.append(color)
        underline = OxmlElement("w:u"); underline.set(qn("w:val"), "single"); props.append(underline)
        r.append(props)
        t = OxmlElement("w:t"); t.text = label; r.append(t)
        h.append(r); paragraph._p.append(h)
        if tail:
            r = paragraph.add_run(tail); r.bold = bold or None; cjk(r)
        pos = m.end()
    if pos < len(text):
        r = paragraph.add_run(text[pos:]); r.bold = bold or None; cjk(r)

def add_image(doc, src, line):
    match = re.fullmatch(r"!\[([^\]]*)\]\(([^)]+)\)", line.strip())
    if not match:
        return False
    alt, relative_path = match.groups()
    assets = (src.parent / "assets").resolve()
    path = (src.parent / relative_path).resolve()
    if not path.is_relative_to(assets):
        raise ValueError(f"Diagram must be inside this report's assets/: {relative_path}")
    if path.suffix.lower() not in (".png", ".jpg", ".jpeg"):
        raise ValueError(f"Diagram must be PNG or JPEG: {relative_path}")
    if not path.is_file():
        raise FileNotFoundError(f"Missing image referenced by {src}: {relative_path}")
    image = Image.from_file(str(path))
    section = doc.sections[-1]
    available_width = section.page_width - section.left_margin - section.right_margin
    available_height = section.page_height - section.top_margin - section.bottom_margin - Cm(2)
    scale = min(available_width / image.width, available_height / image.height, 1)
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    shape = paragraph.add_run().add_picture(str(path), width=int(image.width * scale), height=int(image.height * scale))
    shape._inline.docPr.set("descr", alt)
    return True

def build(src: Path, out: Path):
    lines = src.read_text(encoding="utf-8").splitlines()
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(2.0)
    sec.bottom_margin = Cm(1.8)
    sec.left_margin = Cm(2.3)
    sec.right_margin = Cm(2.1)
    for name,size,bold in [("Normal",10.5,False),("Title",24,True),("Heading 1",16,True),("Heading 2",13,True),("Heading 3",11.5,True)]:
        st=doc.styles[name]
        st.font.size=Pt(size); st.font.bold=bold; cjk(st)
    doc.styles["Normal"].paragraph_format.line_spacing=1.3
    doc.styles["Normal"].paragraph_format.space_after=Pt(5)

    title="Method 学习报告"
    title_fenced=False
    for line in lines:
        if line.strip().startswith("```"):
            title_fenced=not title_fenced
        elif not title_fenced and line.startswith("# "):
            title=clean(line[2:]); break

    p=doc.add_paragraph(style="Title")
    p.alignment=1
    p.paragraph_format.space_before=Pt(85)
    p.add_run(title)
    p=doc.add_paragraph(); p.alignment=1
    p.add_run("Method 学习成果｜Word 正式阅读版")
    doc.add_page_break()

    doc.add_heading("目录", level=1)
    p=doc.add_paragraph(); r=p.add_run()
    for e,t,v in [
        ("w:fldChar","w:fldCharType","begin"),
        ("w:instrText","xml:space","preserve"),
        ("w:fldChar","w:fldCharType","separate"),
        ("w:t",None,None),
        ("w:fldChar","w:fldCharType","end")]:
        el=OxmlElement(e)
        if e=="w:instrText":
            el.text='TOC \\o "1-3" \\h \\z \\u'
        elif e=="w:t":
            el.text="打开 Word 后自动更新目录；如未刷新，请 Ctrl+A 后按 F9。"
        elif t:
            el.set(qn(t),v)
        r._r.append(el)
    upd=OxmlElement("w:updateFields"); upd.set(qn("w:val"),"true"); doc.settings._element.append(upd)
    doc.add_page_break()

    i=0; first_h1=True; in_code=False; code=[]
    while i < len(lines):
        line=lines[i].rstrip()
        if line.strip().startswith("```"):
            if in_code:
                p=doc.add_paragraph(); rr=p.add_run("\n".join(code)); rr.font.name="Consolas"; rr.font.size=Pt(9); cjk(rr)
                code=[]; in_code=False
            else: in_code=True
            i+=1; continue
        if in_code:
            code.append(line); i+=1; continue
        if line.startswith("# "):
            if first_h1: first_h1=False
            else: doc.add_heading(clean(line[2:]),1)
            i+=1; continue
        if line.startswith("## "):
            doc.add_heading(clean(line[3:]),2); i+=1; continue
        if line.startswith("### "):
            doc.add_heading(clean(line[4:]),3); i+=1; continue
        if not line.strip():
            i+=1; continue
        if add_image(doc, src, line):
            i+=1; continue
        if line.strip().startswith("|"):
            rows=[]
            while i < len(lines) and lines[i].strip().startswith("|"):
                rows.append(lines[i].strip()); i+=1
            parsed=[[clean(x.strip()) for x in row.strip("|").split("|")] for row in rows]
            if len(parsed)>=2 and all(re.fullmatch(r":?-{3,}:?", x.replace(" ","")) for x in parsed[1]):
                parsed.pop(1)
            cols=max(len(x) for x in parsed)
            t=doc.add_table(rows=1, cols=cols); t.style="Table Grid"; t.alignment=WD_TABLE_ALIGNMENT.CENTER
            for ci in range(cols):
                t.rows[0].cells[ci].text=parsed[0][ci] if ci<len(parsed[0]) else ""
                for rr in t.rows[0].cells[ci].paragraphs[0].runs: rr.bold=True; rr.font.size=Pt(9); cjk(rr)
            for row in parsed[1:]:
                cells=t.add_row().cells
                for ci in range(cols):
                    add_inline(cells[ci].paragraphs[0], row[ci] if ci<len(row) else "")
                    for rr in cells[ci].paragraphs[0].runs: rr.font.size=Pt(8.8); cjk(rr)
            continue
        if line.lstrip().startswith(">"):
            p=doc.add_paragraph(); rr=p.add_run(clean(line.lstrip()[1:].strip())); rr.bold=True; cjk(rr)
            i+=1; continue
        if re.match(r"^\s*[-*]\s+", line):
            p=doc.add_paragraph(style="List Bullet"); add_inline(p, clean(re.sub(r"^\s*[-*]\s+","",line)))
            i+=1; continue
        if re.match(r"^\s*\d+[.)]\s+", line):
            p=doc.add_paragraph(style="List Number"); add_inline(p, clean(re.sub(r"^\s*\d+[.)]\s+","",line)))
            i+=1; continue
        p=doc.add_paragraph(); add_inline(p, clean(line)); i+=1

    if in_code:
        raise ValueError(f"未闭合的代码块：{src}")

    doc.core_properties.title=title
    doc.core_properties.author="Method"
    doc.save(out)
    if out.stat().st_size < 15000:
        raise RuntimeError(f"DOCX too small: {out.stat().st_size}")
    print(out)

if __name__=="__main__":
    if len(sys.argv)!=2:
        raise SystemExit("usage: md_to_docx.py <report.md>")
    src=Path(sys.argv[1])
    build(src, src.with_suffix(".docx"))
