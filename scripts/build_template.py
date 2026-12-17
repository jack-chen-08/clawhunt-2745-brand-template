"""Stage 1: build template_with_layouts.pptx — theme + master + 16 named layouts, no slides.

Takes python-pptx's default package as a skeleton, then swaps theme1.xml, slideMaster1.xml
and the whole slideLayouts/ folder with the 会员空间平台 template.
"""
import io, os, re, sys, zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from pptx import Presentation
from pptx.util import Emu
from deckkit import theme_xml, master_xml, master_rels, layout_rels
from layouts import all_layouts

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "deck", "template_with_layouts.pptx")

CT_LAYOUT = "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"


def main():
    prs = Presentation()
    prs.slide_width = Emu(12192000)
    prs.slide_height = Emu(6858000)
    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    src = zipfile.ZipFile(buf)
    parts = {n: src.read(n) for n in src.namelist()}

    layouts = all_layouts()
    assert len(layouts) == 16

    # --- content types: replace slideLayout overrides ---------------------
    ct = parts["[Content_Types].xml"].decode("utf-8")
    ct = re.sub(r'<Override PartName="/ppt/slideLayouts/[^"]+"[^>]*/>', "", ct)
    overrides = "".join(
        f'<Override PartName="/ppt/slideLayouts/slideLayout{i + 1}.xml" ContentType="{CT_LAYOUT}"/>'
        for i in range(16))
    ct = ct.replace("</Types>", overrides + "</Types>")
    parts["[Content_Types].xml"] = ct.encode("utf-8")

    # --- drop old layouts -------------------------------------------------
    for n in [n for n in list(parts) if n.startswith("ppt/slideLayouts/")]:
        del parts[n]

    # --- new layouts + rels ----------------------------------------------
    for i, (name, xml) in enumerate(layouts):
        parts[f"ppt/slideLayouts/slideLayout{i + 1}.xml"] = xml.encode("utf-8")
        parts[f"ppt/slideLayouts/_rels/slideLayout{i + 1}.xml.rels"] = layout_rels().encode("utf-8")

    # --- master + rels + theme -------------------------------------------
    parts["ppt/slideMasters/slideMaster1.xml"] = master_xml().encode("utf-8")
    parts["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = master_rels(16).encode("utf-8")
    base_theme = parts["ppt/theme/theme1.xml"].decode("utf-8")
    parts["ppt/theme/theme1.xml"] = theme_xml(base_theme).encode("utf-8")

    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as z:
        # [Content_Types].xml first
        z.writestr("[Content_Types].xml", parts.pop("[Content_Types].xml"))
        for n, data in parts.items():
            z.writestr(n, data)

    # sanity: reopen with python-pptx
    p2 = Presentation(OUT)
    names = [l.name for l in p2.slide_layouts]
    print("size:", p2.slide_width, p2.slide_height)
    print("layouts:", len(names))
    for i, n in enumerate(names):
        print(f"  {i + 1:02d} {n}")
    assert names == [n for n, _ in layouts], names
    print("OK ->", OUT)


if __name__ == "__main__":
    main()
