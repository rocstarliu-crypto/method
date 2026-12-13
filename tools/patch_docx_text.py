"""Update uniquely matched plain Word paragraphs without changing styles or any other part."""
import re
from zipfile import ZipFile
from docx.oxml.ns import qn
from lxml import etree

PART = "word/document.xml"
PLAIN_MD = re.compile(r"^[^#>|\s][^\[\]*`_<>|\\]*$")
LIST_MD = re.compile(r"^(?:[-+]|\d+[.)])\s")

def patch_plain(old_md, new_md, source_docx, output):
    old, new = old_md.splitlines(), new_md.splitlines()
    if len(old) != len(new):
        return 0
    changes = [(a, b) for a, b in zip(old, new) if a != b]
    if not changes or len(changes) > 30 or any(
        not (PLAIN_MD.fullmatch(a) and PLAIN_MD.fullmatch(b))
        or LIST_MD.match(a) or LIST_MD.match(b) or a != a.strip() or b != b.strip()
        for a, b in changes
    ):
        return 0
    # Leave changes inside code blocks to the full renderer.
    in_code = False
    for a, b in zip(old, new):
        if a.lstrip().startswith(("```", "~~~")):
            in_code = not in_code
        if in_code and a != b:
            return 0
    with ZipFile(source_docx) as src:
        root = etree.fromstring(src.read(PART), etree.XMLParser(resolve_entities=False, no_network=True))
        paragraphs = root.findall("./" + qn("w:body") + "/" + qn("w:p"))
        plan = []
        for before, after in changes:
            if old.count(before) != 1:
                return 0
            hits = [p for p in paragraphs if "".join(t.text or "" for t in p.iter(qn("w:t"))) == before]
            if len(hits) != 1:
                return 0
            p = hits[0]
            if any(c.tag not in (qn("w:pPr"), qn("w:r")) for c in p):
                return 0
            runs = p.findall(qn("w:r"))
            nodes = list(p.iter(qn("w:t")))
            if len(runs) != 1 or len(nodes) != 1 or any(
                c.tag not in (qn("w:rPr"), qn("w:t")) for c in runs[0]
            ):
                return 0
            plan.append((nodes[0], after))
            # Mirror the date/version in a Method cover's plain metadata line.
            pattern = r"^(Method V[0-9.]+)｜[^｜]+｜(\d{4}年\d{1,2}月\d{1,2}日)｜"
            old_meta, new_meta = re.match(pattern, before), re.match(pattern, after)
            if old_meta and new_meta:
                a, b = ("｜".join(m.groups()) for m in (old_meta, new_meta))
                for cover in paragraphs[:5]:
                    cover_nodes = list(cover.iter(qn("w:t")))
                    if len(cover_nodes) == 1 and cover_nodes[0].text == a:
                        plan.append((cover_nodes[0], b))
        for node, after in plan:
            node.text = after
        with ZipFile(output, "w") as dst:
            for info in src.infolist():
                data = etree.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True) if info.filename == PART else src.read(info)
                dst.writestr(info, data)
    return len(plan)
