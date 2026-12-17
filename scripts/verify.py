"""Verify the deliverable against the acceptance criteria; writes evidence/verify_report.{json,txt}."""
import json, os, re, sys, zipfile
from lxml import etree

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from deckkit import COLORS, FONTS, VIZ

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DECK = os.path.join(ROOT, "deck")
NS = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main",
      "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}

EXPECTED = ["封面", "目录", "章节页", "标题加正文", "两栏", "三栏卡片", "左图右文", "全幅图片",
            "关键数字大字报", "柱状图", "折线图", "环形图", "表格", "时间线", "流程图", "结束页"]
SLOT_ORDER = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5",
              "accent6", "hlink", "folHlink"]
SPOT = ["标题加正文", "两栏", "三栏卡片", "时间线", "流程图"]


def xml(z, name):
    return etree.fromstring(z.read(name))


def text_of_sp(sp):
    return "".join(t.text or "" for t in sp.findall(".//a:t", NS))


def check_deck(path, expected_slides, slide_check=True):
    out = {"file": os.path.relpath(path, ROOT), "size_kb": round(os.path.getsize(path) / 1024, 1)}
    with zipfile.ZipFile(path) as z:
        out["zip_test"] = z.testzip() or "ok"
        # all XML parts parse
        bad = []
        for n in z.namelist():
            if n.endswith(".xml") or n.endswith(".rels"):
                try:
                    etree.fromstring(z.read(n))
                except Exception as e:
                    bad.append(f"{n}: {e}")
        out["xml_parse_errors"] = bad

        # --- theme ---
        th = xml(z, "ppt/theme/theme1.xml")
        cs = th.find(".//a:clrScheme", NS)
        got = {}
        for slot in SLOT_ORDER:
            el = cs.find(f"a:{slot}", NS)
            c = el[0]
            got[slot] = c.get("val") if c.tag.endswith("srgbClr") else c.get("lastClr")
        out["theme_name"] = th.get("name")
        out["color_scheme"] = got
        out["color_scheme_ok"] = all(got[s] == COLORS[s][1] for s in SLOT_ORDER)
        fs = th.find(".//a:fontScheme", NS)
        out["fonts"] = {
            "major_latin": fs.find("a:majorFont/a:latin", NS).get("typeface"),
            "major_ea": fs.find("a:majorFont/a:ea", NS).get("typeface"),
            "minor_latin": fs.find("a:minorFont/a:latin", NS).get("typeface"),
            "minor_ea": fs.find("a:minorFont/a:ea", NS).get("typeface"),
        }
        out["fonts_ok"] = (out["fonts"]["major_latin"] == FONTS["major_latin"]
                           and out["fonts"]["major_ea"] == FONTS["major_ea"]
                           and out["fonts"]["minor_latin"] == FONTS["minor_latin"]
                           and out["fonts"]["minor_ea"] == FONTS["minor_ea"])

        # --- slide size ---
        pres = xml(z, "ppt/presentation.xml")
        sz = pres.find("p:sldSz", NS)
        cx, cy = int(sz.get("cx")), int(sz.get("cy"))
        out["slide_emu"] = [cx, cy]
        out["slide_ratio"] = round(cx / cy, 4)
        out["slide_16_9"] = (cx == 12192000 and cy == 6858000)

        # --- layouts ---
        lm = xml(z, "ppt/slideMasters/slideMaster1.xml")
        ids = lm.findall("p:sldLayoutIdLst/p:sldLayoutId", NS)
        rels = xml(z, "ppt/slideMasters/_rels/slideMaster1.xml.rels")
        target = {r.get("Id"): r.get("Target") for r in rels}
        names, layout_report = [], []
        for lid in ids:
            tgt = target[lid.get(f"{{{NS['r']}}}id")].replace("../", "ppt/")
            L = xml(z, tgt)
            csl = L.find("p:cSld", NS)
            name = csl.get("name")
            names.append(name)
            # text shapes must all be placeholders
            text_shapes, non_ph_text = 0, []
            phs = []
            for sp in L.findall(".//p:spTree/p:sp", NS):
                ph_el = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
                txt = text_of_sp(sp)
                if txt:
                    text_shapes += 1
                    if ph_el is None:
                        non_ph_text.append(txt[:40])
                if ph_el is not None:
                    phs.append(f"{ph_el.get('type')}#{ph_el.get('idx')}")
            layout_report.append({"name": name, "placeholders": phs,
                                  "text_shapes": text_shapes,
                                  "non_placeholder_text": non_ph_text})
        out["layouts"] = names
        out["layouts_count"] = len(names)
        out["layouts_ok"] = names == EXPECTED
        out["layout_all_text_in_placeholders"] = all(not r["non_placeholder_text"] for r in layout_report)
        out["layout_details"] = layout_report
        out["spot_check_layouts"] = {r["name"]: {
            "placeholders": r["placeholders"],
            "non_placeholder_text": r["non_placeholder_text"]} for r in layout_report if r["name"] in SPOT}

        # --- slides ---
        if slide_check:
            pres_rels = xml(z, "ppt/_rels/presentation.xml.rels")
            prel = {r.get("Id"): r.get("Target") for r in pres_rels}
            sl = pres.findall("p:sldIdLst/p:sldId", NS)
            out["slides_count"] = len(sl)
            charts, slide_ph_stats = [], []
            for idx, sid in enumerate(sl, 1):
                tgt = "ppt/" + prel[sid.get(f"{{{NS['r']}}}id")]
                S = xml(z, tgt)
                srel_path = tgt.replace("slides/", "slides/_rels/") + ".rels"
                srel = {r.get("Id"): r.get("Target") for r in xml(z, srel_path)}
                # layout used
                lay_rid = None
                for rel in xml(z, srel_path):
                    if rel.get("Type", "").endswith("/slideLayout"):
                        lay_rid = rel.get("Target")
                # chart parts
                for sh in S.findall(".//p:spTree/*", NS):
                    tag = etree.QName(sh).localname
                    if tag == "graphicFrame":
                        ch = sh.find(".//a:graphicData", NS)
                        uri = ch.get("uri", "")
                        if "chart" in uri:
                            chart = sh.find(".//c:chart", {**NS, "c": "http://schemas.openxmlformats.org/drawingml/2006/chart"})
                            rid = chart.get(f"{{{NS['r']}}}id")
                            ctgt = "ppt/" + srel[rid].replace("../", "")
                            charts.append(ctgt)
                        if "table" in uri:
                            rows = len(sh.findall(".//a:tr", NS))
                            slide_ph_stats.append({"slide": idx, "table_rows": rows})
                # non-placeholder text shapes on slide (excluding footer/fld)
                bad = []
                for sp in S.findall(".//p:spTree/p:sp", NS):
                    ph = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
                    txt = text_of_sp(sp)
                    if txt and ph is None:
                        bad.append(txt[:30])
                slide_ph_stats.append({"slide": idx, "non_placeholder_text": bad})
            out["chart_parts"] = charts
            out["chart_types"] = {}
            out["chart_series"] = {}
            for cp in charts:
                C = xml(z, cp)
                cn = {**NS, "c": "http://schemas.openxmlformats.org/drawingml/2006/chart"}
                for kind in ("barChart", "lineChart", "doughnutChart", "pieChart"):
                    el = C.find(f".//c:{kind}", cn)
                    if el is not None:
                        out["chart_types"][cp] = kind
                        out["chart_series"][cp] = len(el.findall("c:ser", cn))
                # series / point colors actually present in the chart XML
                cols = []
                for el in C.findall(".//c:ser//a:srgbClr", {**NS, "c": "http://schemas.openxmlformats.org/drawingml/2006/chart", "a": "http://schemas.openxmlformats.org/drawingml/2006/main"}):
                    cols.append(el.get("val"))
                out.setdefault("chart_srgb_colors", {})[cp] = sorted(set(cols))
                out.setdefault("chart_categories", {})[cp] = [
                    t.text for t in C.findall(".//c:cat//c:pt/c:v", cn)]
                has_ext = C.find(".//c:externalData", {**NS, "c": "http://schemas.openxmlformats.org/drawingml/2006/chart"}) is not None
                out.setdefault("chart_has_external_data", {})[cp] = has_ext
                crels = cp.replace("charts/", "charts/_rels/") + ".rels"
                out.setdefault("chart_embeddings", {})[cp] = [
                    r.get("Target") for r in xml(z, crels)
                    if r.get("Type", "").endswith("/package")]
            out["embeddings_present"] = sorted(n for n in z.namelist() if n.startswith("ppt/embeddings/"))
            out["slide_ph_stats"] = slide_ph_stats

        ct = z.read("[Content_Types].xml").decode()
        out["main_content_type"] = re.search(
            r'PartName="/ppt/presentation.xml" ContentType="([^"]+)"', ct).group(1)
    return out


def main():
    rep = {"brand_deck_pptx": check_deck(os.path.join(DECK, "brand_deck.pptx"), 16),
           "brand_deck_potx": check_deck(os.path.join(DECK, "brand_deck.potx"), 16, slide_check=False),
           "guide_5pages_pptx": check_deck(os.path.join(DECK, "guide_5pages.pptx"), 5)}
    # potx-specific assertions
    rep["brand_deck_potx"]["is_template_content_type"] = ".template.main+xml" in rep["brand_deck_potx"]["main_content_type"]
    rep["brand_deck_pptx"]["is_presentation_content_type"] = ".presentation.main+xml" in rep["brand_deck_pptx"]["main_content_type"]
    rep["size_limit_ok"] = all(v["size_kb"] < 20 * 1024 for v in rep.values() if isinstance(v, dict) and "size_kb" in v)

    os.makedirs(os.path.join(ROOT, "evidence"), exist_ok=True)
    with open(os.path.join(ROOT, "evidence", "verify_report.json"), "w") as f:
        json.dump(rep, f, ensure_ascii=False, indent=1)

    d = rep["brand_deck_pptx"]
    lines = []
    P = lines.append
    P("== 2745 交付物校验报告 ==")
    P(f"brand_deck.pptx  {d['size_kb']} KB  zip={d['zip_test']}  xml_errors={len(d['xml_parse_errors'])}")
    P(f"slide size EMU={d['slide_emu']} ratio={d['slide_ratio']} 16:9={d['slide_16_9']}")
    P(f"theme name: {d['theme_name']}")
    P(f"12 color slots match table: {d['color_scheme_ok']}")
    for s in SLOT_ORDER:
        P(f"   {s:9s} {d['color_scheme'][s]}  (table {COLORS[s][1]}) {COLORS[s][0]}")
    P(f"fonts: {d['fonts']} ok={d['fonts_ok']}")
    P(f"layouts ({d['layouts_count']}): {', '.join(d['layouts'])}")
    P(f"layouts match expected list: {d['layouts_ok']}")
    P(f"ALL layout text lives in placeholders: {d['layout_all_text_in_placeholders']}")
    for r in d["layout_details"]:
        P(f"   - {r['name']}: placeholders={r['placeholders']} text_shapes={r['text_shapes']} "
          f"non_ph_text={r['non_placeholder_text']}")
    P(f"spot-check 5 layouts: {json.dumps(d['spot_check_layouts'], ensure_ascii=False)}")
    P(f"slides: {d['slides_count']}")
    P(f"chart parts ({len(d['chart_parts'])}): {d['chart_parts']}")
    P(f"chart types: {json.dumps(d['chart_types'], ensure_ascii=False)}")
    P(f"chart series counts: {json.dumps(d['chart_series'], ensure_ascii=False)}")
    P(f"chart externalData: {json.dumps(d['chart_has_external_data'], ensure_ascii=False)}")
    P(f"chart embedded workbooks: {json.dumps(d['chart_embeddings'], ensure_ascii=False)}")
    P(f"ppt/embeddings: {d['embeddings_present']}")
    bad_slides = [x for x in d["slide_ph_stats"] if x.get("non_placeholder_text")]
    P(f"slides with non-placeholder text: {bad_slides if bad_slides else 'none'}")
    P(f"deck content type: {d['main_content_type']}")
    p = rep["brand_deck_potx"]
    P(f"brand_deck.potx {p['size_kb']} KB content_type={p['main_content_type']} template={p['is_template_content_type']} layouts={p['layouts_count']}")
    g = rep["guide_5pages_pptx"]
    P(f"guide_5pages.pptx {g['size_kb']} KB slides={g.get('slides_count')} layouts={g['layouts_count']} "
      f"table_rows={[x.get('table_rows') for x in g.get('slide_ph_stats', []) if x.get('table_rows')]}")
    P(f"all files < 20MB: {rep['size_limit_ok']}")
    txt = "\n".join(lines)
    with open(os.path.join(ROOT, "evidence", "verify_report.txt"), "w") as f:
        f.write(txt + "\n")
    print(txt)


if __name__ == "__main__":
    main()
