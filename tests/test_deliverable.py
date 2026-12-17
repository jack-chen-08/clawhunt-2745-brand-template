"""pytest checks for the 2745 deliverable (pure-python, no Office needed)."""
import json, os, re, zipfile
from lxml import etree
from pptx import Presentation

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DECK = os.path.join(ROOT, "deck")
PPTX = os.path.join(DECK, "brand_deck.pptx")
POTX = os.path.join(DECK, "brand_deck.potx")
GUIDE = os.path.join(DECK, "guide_5pages.pptx")

NS = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main",
      "a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
LAYOUTS = ["封面", "目录", "章节页", "标题加正文", "两栏", "三栏卡片", "左图右文", "全幅图片",
           "关键数字大字报", "柱状图", "折线图", "环形图", "表格", "时间线", "流程图", "结束页"]
COLORS = {"dk1": "0F172A", "lt1": "FFFFFF", "dk2": "334155", "lt2": "F1F5F9",
          "accent1": "2563EB", "accent2": "0D9488", "accent3": "F59E0B",
          "accent4": "E11D48", "accent5": "7C3AED", "accent6": "64748B",
          "hlink": "1D4ED8", "folHlink": "6D28D9"}


def zread(z, name):
    return etree.fromstring(z.read(name))


def test_files_exist_and_small():
    for f in (PPTX, POTX, GUIDE):
        assert os.path.exists(f) and os.path.getsize(f) < 20 * 1024 * 1024


def test_16_9_and_layout_names():
    prs = Presentation(PPTX)
    assert (prs.slide_width, prs.slide_height) == (12192000, 6858000)
    assert [l.name for l in prs.slide_layouts] == LAYOUTS


def test_theme_12_slots_and_fonts():
    with zipfile.ZipFile(PPTX) as z:
        th = zread(z, "ppt/theme/theme1.xml")
    cs = th.find(".//a:clrScheme", NS)
    got = {}
    for slot in COLORS:
        c = cs.find(f"a:{slot}", NS)[0]
        got[slot] = c.get("val") or c.get("lastClr")
    assert got == COLORS
    fs = th.find(".//a:fontScheme", NS)
    assert fs.find("a:majorFont/a:latin", NS).get("typeface") == "Inter"
    assert fs.find("a:minorFont/a:ea", NS).get("typeface") == "Microsoft YaHei"


def test_all_layout_text_is_placeholder():
    with zipfile.ZipFile(PPTX) as z:
        for n in z.namelist():
            if n.startswith("ppt/slideLayouts/slideLayout") and n.endswith(".xml"):
                L = etree.fromstring(z.read(n))
                for sp in L.findall(".//p:spTree/p:sp", NS):
                    txt = "".join(t.text or "" for t in sp.findall(".//a:t", NS))
                    ph = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
                    assert not (txt and ph is None), f"{n}: text outside placeholder: {txt}"


def test_16_slides_one_per_layout():
    prs = Presentation(PPTX)
    assert len(prs.slides) == 16
    used = [s.slide_layout.name for s in prs.slides]
    assert used == LAYOUTS


def test_native_editable_charts():
    with zipfile.ZipFile(PPTX) as z:
        charts = sorted(n for n in z.namelist() if re.match(r"ppt/charts/chart\d+\.xml$", n))
        assert len(charts) == 3
        kinds = {}
        cn = {**NS, "c": "http://schemas.openxmlformats.org/drawingml/2006/chart"}
        for c in charts:
            C = zread(z, c)
            for k in ("barChart", "lineChart", "doughnutChart"):
                if C.find(f".//c:{k}", cn) is not None:
                    kinds[c] = k
            assert C.find(".//c:externalData", cn) is not None
        assert sorted(kinds.values()) == ["barChart", "doughnutChart", "lineChart"]
        emb = [n for n in z.namelist() if n.startswith("ppt/embeddings/")]
        assert len(emb) == 3


def test_potx_is_template():
    with zipfile.ZipFile(POTX) as z:
        ct = z.read("[Content_Types].xml").decode()
    assert "presentationml.template.main+xml" in ct
    with zipfile.ZipFile(POTX) as z:
        lay = [n for n in z.namelist() if n.startswith("ppt/slideLayouts/slideLayout")]
        assert len(lay) == 16
    try:
        Presentation(POTX)
        raise AssertionError("python-pptx should reject a .potx package")
    except ValueError:
        pass


def test_guide_has_5_pages_and_layout_table():
    prs = Presentation(GUIDE)
    assert len(prs.slides) == 5
    rows = [sh for sh in prs.slides[0].shapes if sh.has_table]
    assert rows and len(rows[0].table.rows) == 17  # header + 16 layouts


def test_verify_report_all_green():
    p = os.path.join(ROOT, "evidence", "verify_report.json")
    rep = json.load(open(p))
    d = rep["brand_deck_pptx"]
    assert d["layouts_ok"] and d["color_scheme_ok"] and d["fonts_ok"]
    assert d["layout_all_text_in_placeholders"] and d["slide_16_9"]
    assert d["slide_ph_stats"] and not any(x.get("non_placeholder_text") for x in d["slide_ph_stats"])
