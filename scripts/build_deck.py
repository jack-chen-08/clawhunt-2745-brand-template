"""Stage 2: build brand_deck.pptx (16 demo slides, one per layout) + brand_deck.potx.

All demo content is fictional (示例数据) — no client names, no real member data.
"""
import os, re, sys, zipfile, uuid, shutil

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION, XL_MARKER_STYLE
from pptx.chart.data import CategoryChartData
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import nsdecls
from pptx.oxml import parse_xml

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DECK = os.path.join(ROOT, "deck")
TPL = os.path.join(DECK, "template_with_layouts.pptx")
OUT_PPTX = os.path.join(DECK, "brand_deck.pptx")
OUT_POTX = os.path.join(DECK, "brand_deck.potx")
IMG_FULL = os.path.join(ROOT, "assets", "img_full.png")
IMG_LEFT = os.path.join(ROOT, "assets", "img_left.png")

ACCENT = ["2563EB", "0D9488", "F59E0B", "E11D48", "7C3AED", "64748B"]

# ---------------------------------------------------------------------------
# demo content (fictional)
# ---------------------------------------------------------------------------
DEMO = {
    "封面": {0: [("会员空间平台 品牌模板", 0)],
              1: [("16:9 母版 · 16 种命名版式 · 12 槽位色彩系统 · V1.0", 0)]},
    "目录": {0: [("目录", 0)],
              1: [("01  平台概览", 0), ("会员结构与年度关键数字", 1),
                  ("02  会员服务", 0), ("三栏卡片与两栏对比用法", 1),
                  ("03  资源对接", 0), ("图表与表格版式用法", 1),
                  ("04  下一步计划", 0), ("时间线与流程图用法", 1)]},
    "章节页": {0: [("01 概览", 0)],
                1: [("会员空间平台 2026 年度回顾（示例）", 0)],
                2: [("本章说明平台的会员结构、服务范围与关键指标，用于演示「章节页」版式。", 0)]},
    "标题加正文": {0: [("会员服务的五个抓手（示例）", 0)],
                    1: [("空间运营：共享办公与活动场地按会员等级分配额度。", 0),
                        ("会员运营：季度回访 + 年度续约提醒，续约率作为核心考核。", 0),
                        ("资源对接：每月一场供需撮合会，按行业分组。", 1),
                        ("招商佣金：成功引荐按合同金额计佣，规则公开可查。", 0),
                        ("数据看板：入驻率、续约率、满意度三项月度更新。", 1)]},
    "两栏": {0: [("2025 与 2026 会员结构对比（示例）", 0)],
              1: [("2025 年", 0), ("基础会员 96 家", 1), ("成长会员 24 家", 1),
                  ("战略会员 8 家", 1), ("合计 128 家", 0)],
              2: [("2026 年（示例）", 0), ("基础会员 152 家", 1), ("成长会员 46 家", 1),
                  ("战略会员 16 家", 1), ("合计 214 家", 0)]},
    "三栏卡片": {0: [("三类会员权益（示例）", 0)],
                  1: [("基础会员", 0), ("每月 8 小时会议空间", 1), ("公共活动优先报名", 1),
                      ("线上资源大厅浏览", 1)],
                  2: [("成长会员", 0), ("每月 24 小时会议空间", 1), ("活动场地 8 折", 1),
                      ("每季 2 次需求对接", 1), ("专属服务群", 1)],
                  3: [("战略会员", 0), ("不限时专属工位", 1), ("活动场地 6 折", 1),
                      ("每月 1 次定制对接", 1), ("专属客户经理", 1)]},
    "左图右文": {0: [("空间运营一图看懂（示意图）", 0)],
                  2: [("左图右文版式用于「一张主图 + 要点说明」的页面。", 0),
                      ("图片建议 4:3 以上，主体居中，避免压在圆角边缘。", 0),
                      ("右侧正文控制在 5 条以内，每条不超过 30 字。", 1),
                      ("替换图片时使用「更改图片」，保持占位符位置不变。", 0)]},
    "全幅图片": {2: [("示意图：抽象背景图（非真实客户素材）｜全幅图片版式 · 图注占位符", 0)]},
    "关键数字大字报": {0: [("2026 年度关键数字（示例）", 0)],
                        1: [("128", 0)], 2: [("42%", 0)], 3: [("4.8", 0)],
                        4: [("入驻会员企业（家）", 0)],
                        5: [("会员年度续约率", 0)],
                        6: [("平均满意度（5 分制）", 0)]},
    "柱状图": {0: [("季度会员增长（示例数据）", 0)]},
    "折线图": {0: [("线索到成交转化趋势（示例数据）", 0)]},
    "环形图": {0: [("收入构成（示例数据）", 0)]},
    "表格": {0: [("三档会员权益对照（示例）", 0)]},
    "时间线": {0: [("平台发展时间线（示例）", 0)],
                1: [("完成场地改造与系统上线", 0)],
                2: [("开放三类会员注册", 0)],
                3: [("上线资源对接撮合服务", 0)],
                4: [("启动年度续约运营", 0)],
                5: [("2023 Q2", 0)], 6: [("2024 Q1", 0)], 7: [("2025 Q3", 0)], 8: [("2026 Q4", 0)]},
    "流程图": {0: [("会员入驻四步流程（示例）", 0)],
                1: [("01 提交申请", 0)], 2: [("02 资质审核", 0)],
                3: [("03 签约缴费", 0)], 4: [("04 开通权益", 0)],
                5: [("申请通过线上表单提交，1 个工作日内响应。", 0),
                    ("审核与签约由运营团队完成，缴费后 24 小时内开通权益。", 1)]},
    "结束页": {0: [("谢谢", 0)], 1: [("会员空间平台 · 品牌模板 V1.0（示例内容）", 0)]},
}

DARK = {"封面", "全幅图片", "结束页"}

TABLE_DATA = [
    ["权益项", "基础会员", "成长会员", "战略会员"],
    ["会议空间额度", "8 小时 / 月", "24 小时 / 月", "不限时专属工位"],
    ["活动场地折扣", "原价", "8 折", "6 折"],
    ["需求对接", "线上浏览", "每季 2 次", "每月 1 次定制"],
    ["客户经理", "—", "共享", "专属"],
    ["年费（示例）", "¥3,800", "¥12,800", "¥38,000"],
]


# ---------------------------------------------------------------------------
def add_footer(slide, dark=False, ftr_x=731520):
    color = "bg2" if dark else "tx2"
    fld_id = "{" + str(uuid.uuid4()).upper() + "}"
    xml = (
        f'<p:sp {nsdecls("p", "a", "r")}>'
        f'<p:nvSpPr><p:cNvPr id="90" name="Footer"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
        f'<p:nvPr><p:ph type="ftr" idx="11"/></p:nvPr></p:nvSpPr>'
        f'<p:spPr><a:xfrm><a:off x="{ftr_x}" y="6383010"/><a:ext cx="4572000" cy="274320"/></a:xfrm></p:spPr>'
        f'<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"><a:noAutofit/></a:bodyPr>'
        f'<a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN" sz="950"><a:solidFill><a:schemeClr val="{color}"/></a:solidFill></a:rPr>'
        f'<a:t>会员空间平台</a:t></a:r><a:endParaRPr lang="zh-CN" sz="950"/></a:p></p:txBody></p:sp>'
    )
    num = (
        f'<p:sp {nsdecls("p", "a", "r")}>'
        f'<p:nvSpPr><p:cNvPr id="91" name="Slide Number"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
        f'<p:nvPr><p:ph type="sldNum" idx="12"/></p:nvPr></p:nvSpPr>'
        f'<p:spPr><a:xfrm><a:off x="10424160" y="6383010"/><a:ext cx="1033272" cy="274320"/></a:xfrm></p:spPr>'
        f'<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"><a:noAutofit/></a:bodyPr>'
        f'<a:lstStyle/><a:p><a:pPr algn="r"/><a:fld id="{fld_id}" type="slidenum">'
        f'<a:rPr lang="zh-CN" sz="950"><a:solidFill><a:schemeClr val="{color}"/></a:solidFill></a:rPr>'
        f'<a:t>‹#›</a:t></a:fld><a:endParaRPr lang="zh-CN" sz="950"/></a:p></p:txBody></p:sp>'
    )
    spTree = slide.shapes._spTree
    spTree.append(parse_xml(xml))
    spTree.append(parse_xml(num))


def set_ph(slide, idx, paras):
    tf = slide.placeholders[idx].text_frame
    tf.word_wrap = True
    first = True
    for text, level in paras:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        p.level = level
        p.text = text
        first = False


def drop_placeholder(slide, idx):
    ph = slide.placeholders[idx]
    el = ph._element
    el.getparent().remove(el)


def cover_crop(pic):
    try:
        iw, ih = pic.image.size
    except Exception:
        return
    box_w, box_h = pic.width, pic.height
    img_r, box_r = iw / ih, box_w / box_h
    if img_r > box_r:
        ex = (1 - box_r / img_r) / 2
        pic.crop_left = ex
        pic.crop_right = ex
    else:
        ex = (1 - img_r / box_r) / 2
        pic.crop_top = ex
        pic.crop_bottom = ex


def style_axis_fonts(chart, has_axes=True):
    chart.font.size = Pt(12)
    try:
        chart.font.name = "Segoe UI"
    except Exception:
        pass
    if not has_axes:
        return
    for axis in (chart.category_axis, chart.value_axis):
        axis.tick_labels.font.size = Pt(11)


def add_chart(slide, layout, kind):
    ph = layout.placeholders[1]
    left, top, width, height = ph.left, ph.top, ph.width, ph.height
    drop_placeholder(slide, 1)

    if kind == "bar":
        cd = CategoryChartData()
        cd.categories = ["Q1", "Q2", "Q3", "Q4"]
        cd.add_series("新签会员", (38, 52, 61, 74))
        cd.add_series("续约会员", (84, 91, 96, 103))
        cd.add_series("累计会员", (128, 160, 190, 224))
        gf = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, left, top, width, height, cd)
    elif kind == "line":
        cd = CategoryChartData()
        cd.categories = ["1月", "2月", "3月", "4月", "5月", "6月"]
        cd.add_series("线索量", (1200, 1380, 1520, 1610, 1740, 1890))
        cd.add_series("有效商机", (420, 470, 540, 560, 620, 690))
        cd.add_series("成交量", (86, 98, 120, 128, 141, 156))
        gf = slide.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, left, top, width, height, cd)
    else:
        cd = CategoryChartData()
        cd.categories = ["场地租赁", "会员服务", "资源对接", "招商佣金"]
        cd.add_series("收入占比（示例）", (38, 27, 21, 14))
        gf = slide.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, left, top, width, height, cd)

    chart = gf.chart
    chart.has_title = False
    style_axis_fonts(chart, has_axes=(kind != "doughnut"))
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.legend.include_in_layout = False
    chart.legend.font.size = Pt(11)

    plot = chart.plots[0]
    if kind in ("bar", "line"):
        for i, s in enumerate(plot.series):
            rgb = RGBColor.from_string(ACCENT[i % 6])
            if kind == "bar":
                s.format.fill.solid()
                s.format.fill.fore_color.rgb = rgb
                s.format.line.fill.background()
            else:
                s.format.line.color.rgb = rgb
                s.format.line.width = Pt(2.75)
                s.smooth = False
                s.marker.style = XL_MARKER_STYLE.CIRCLE
                s.marker.size = 7
                s.marker.format.fill.solid()
                s.marker.format.fill.fore_color.rgb = rgb
                s.marker.format.line.color.rgb = rgb
        plot.gap_width = 90 if kind == "bar" else None
        plot.has_data_labels = True
        dl = plot.data_labels
        dl.number_format = "0"
        dl.number_format_is_linked = False
        dl.font.size = Pt(10)
        if kind == "bar":
            dl.position = XL_LABEL_POSITION.OUTSIDE_END
        try:
            chart.value_axis.has_major_gridlines = True
            gl = chart.value_axis.major_gridlines.format.line
            gl.color.rgb = RGBColor.from_string("E2E8F0")
            gl.width = Pt(0.75)
            chart.value_axis.format.line.fill.background()
            chart.category_axis.format.line.color.rgb = RGBColor.from_string("CBD5E1")
        except Exception:
            pass
    else:
        plot.vary_by_categories = True
        ser = plot.series[0]
        for i, pt in enumerate(ser.points):
            pt.format.fill.solid()
            pt.format.fill.fore_color.rgb = RGBColor.from_string(ACCENT[i % 6])
        try:
            plot.doughnut_hole_size = 56
        except Exception:
            pass
        dl = plot.data_labels
        dl.show_value = True
        dl.number_format = '0"%"'
        dl.number_format_is_linked = False
        dl.font.size = Pt(11)
        dl.font.bold = True
        dl.font.color.rgb = RGBColor(255, 255, 255)
    return gf


DARK_POINT_DLBL = (
    '<c:dLbls>'
    '<c:dLbl><c:idx val="2"/><c:numFmt formatCode=\'0"%"\' sourceLinked="0"/><c:spPr/>'
    '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1100" b="1">'
    '<a:solidFill><a:srgbClr val="0F172A"/></a:solidFill></a:defRPr></a:pPr></a:p></c:txPr>'
    '<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/>'
    '<c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbl>'
)


def _add_point_number_format(path):
    """Amber segment needs dark ink: inject a point-level dLbl (idx 2) into doughnut dLbls.

    Done as raw XML because python-pptx's Point.data_label mutates the chart-level dLbls
    and resets its show* flags (labels disappear on the other segments).
    """
    tmp = path + ".tmp"
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "ppt/charts/chart3.xml":
                t = data.decode("utf-8")
                assert t.count("<c:dLbls>") >= 1, "chart3 has no dLbls"
                t = t.replace("<c:dLbls>", DARK_POINT_DLBL, 1)
                data = t.encode("utf-8")
            zout.writestr(info, data)
    os.replace(tmp, path)

def add_table(slide, layout):
    ph = layout.placeholders[1]
    left, top, width, height = ph.left, ph.top, ph.width, ph.height
    drop_placeholder(slide, 1)
    rows, cols = len(TABLE_DATA), len(TABLE_DATA[0])
    gf = slide.shapes.add_table(rows, cols, left, top, width, height)
    tbl = gf.table
    tbl.columns[0].width = Emu(int(width * 0.28))
    for c in range(1, 4):
        tbl.columns[c].width = Emu(int(width * 0.24))
    tbl.first_row = True
    tbl.horz_banding = False
    for r in range(rows):
        tbl.rows[r].height = Emu(int(height / rows))
        for c in range(cols):
            cell = tbl.cell(r, c)
            cell.margin_left = Inches(0.14)
            cell.margin_right = Inches(0.08)
            cell.margin_top = Inches(0.04)
            cell.margin_bottom = Inches(0.04)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            if r == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor.from_string("2563EB")
                color, bold, size = RGBColor(255, 255, 255), True, 13
            else:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor.from_string(
                    "F1F5F9" if r % 2 == 1 else "FFFFFF")
                color, bold, size = RGBColor.from_string("0F172A" if c else "334155"), (c == 0), 12
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if c else PP_ALIGN.LEFT
            run = p.add_run()
            run.text = TABLE_DATA[r][c]
            run.font.size = Pt(size)
            run.font.bold = bold
            run.font.color.rgb = color
            run.font.name = "Segoe UI"
    return gf


def build():
    prs = Presentation(TPL)
    layouts = list(prs.slide_layouts)
    assert len(layouts) == 16

    for i, layout in enumerate(layouts):
        name = layout.name
        slide = prs.slides.add_slide(layout)
        dark = name in DARK
        content = DEMO.get(name, {})
        # placeholders cloned from layout (latent ftr/sldNum/date are not cloned)
        for idx in sorted(content.keys()):
            set_ph(slide, idx, content[idx])

        if name == "左图右文":
            pic = slide.placeholders[1].insert_picture(IMG_LEFT)
            cover_crop(pic)
        elif name == "全幅图片":
            pic = slide.placeholders[1].insert_picture(IMG_FULL)
            cover_crop(pic)
        elif name == "柱状图":
            add_chart(slide, layout, "bar")
        elif name == "折线图":
            add_chart(slide, layout, "line")
        elif name == "环形图":
            add_chart(slide, layout, "doughnut")
        elif name == "表格":
            add_table(slide, layout)

        add_footer(slide, dark=dark, ftr_x=(4572000 if name == "章节页" else 731520))
        print(f"slide {i + 1:02d} [{name}] built")

    os.makedirs(DECK, exist_ok=True)
    prs.save(OUT_PPTX)
    _add_point_number_format(OUT_PPTX)
    print("saved", OUT_PPTX, os.path.getsize(OUT_PPTX) // 1024, "KB")

    # --- .potx: same package, template main content type -------------------
    with zipfile.ZipFile(OUT_PPTX) as z:
        parts = [(info, z.read(info.filename)) for info in z.infolist()]
    with zipfile.ZipFile(OUT_POTX, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in parts:
            if info.filename == "[Content_Types].xml":
                s = data.decode("utf-8").replace(
                    "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
                    "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml")
                data = s.encode("utf-8")
            z.writestr(info.filename, data)
    print("saved", OUT_POTX, os.path.getsize(OUT_POTX) // 1024, "KB")


if __name__ == "__main__":
    build()
