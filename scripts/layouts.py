"""The 16 named layouts of the 会员空间平台 16:9 template (geometry + placeholder spec)."""
from deckkit import (ph_sp, deco, footer_shapes, layout_xml, SLD_W, SLD_H)

ML, CW = 0.8, 11.733          # left margin / content width
TITLE_Y, TITLE_H = 0.6, 0.85
BODY_Y, BODY_H = 1.82, 4.85

TITLE = [{"sz": 2800, "b": True, "font": "mj", "color": "scheme:tx1", "spcPct": 100000, "spcBef": 0}]
H1 = [{"sz": 4800, "b": True, "font": "mj", "color": "scheme:bg1", "spcPct": 100000, "spcBef": 0}]


def body_lvls(sz=1800, color="scheme:tx1", bullet=True):
    return [
        {"sz": sz, "font": "mn", "color": color, "bullet": bullet, "spcPct": 115000, "spcBef": 700},
        {"sz": int(sz * 0.88), "font": "mn", "color": "scheme:tx2", "bullet": True, "spcPct": 115000, "spcBef": 400},
        {"sz": int(sz * 0.78), "font": "mn", "color": "scheme:tx2", "bullet": True, "spcPct": 115000, "spcBef": 300},
    ]


def title_block(sid=2):
    return (ph_sp(sid, "Title", "title", 0, ML, TITLE_Y, CW, TITLE_H, lvls=TITLE, anchor="b", ins=(0, 0, 0, 0))
            + deco(3, "Accent bar", "rect", ML, 1.52, 0.9, 0.055, "scheme:accent1"))


def L_cover():
    s = [deco(2, "Cover accent", "rect", 0.95, 2.05, 0.14, 1.75, "scheme:accent1"),
         ph_sp(3, "Title", "ctrTitle", 0, 1.3, 1.95, 10.6, 1.25,
               lvls=[{"sz": 4800, "b": True, "font": "mj", "color": "scheme:bg1", "spcPct": 100000, "spcBef": 0}],
               anchor="b", ins=(0, 0, 0, 0)),
         ph_sp(4, "Subtitle", "subTitle", 1, 1.3, 3.35, 10.6, 0.5,
               lvls=[{"sz": 2000, "font": "mn", "color": "scheme:bg2", "spcPct": 100000, "spcBef": 0}],
               anchor="t", ins=(0, 0, 0, 0)),
         deco(5, "Cover rule", "rect", 1.3, 5.55, 3.0, 0.035, "scheme:accent2"),
         footer_shapes(color="scheme:bg2")]
    return layout_xml("封面", "title", "".join(s), bg="0F172A")


def L_toc():
    s = [title_block(),
         ph_sp(4, "TOC", "body", 1, ML, BODY_Y, CW, BODY_H,
               lvls=[{"sz": 2000, "b": True, "font": "mn", "color": "scheme:tx1", "bullet": False,
                      "spcPct": 130000, "spcBef": 900},
                     {"sz": 1400, "font": "mn", "color": "scheme:tx2", "bullet": False,
                      "marL": 502920, "indent": 0, "spcPct": 115000, "spcBef": 300}],
               anchor="t", ins=(0, 0, 0, 0)),
         footer_shapes()]
    return layout_xml("目录", "cust", "".join(s))


def L_section():
    s = [deco(2, "Section panel", "rect", 0, 0, 4.4, SLD_H, "scheme:accent1"),
         ph_sp(3, "Title", "title", 0, 0.5, 2.3, 3.4, 2.6,
               lvls=[{"sz": 3400, "b": True, "font": "mj", "color": "scheme:bg1", "spcPct": 105000, "spcBef": 0}],
               anchor="ctr", ins=(0, 0, 0, 0)),
         ph_sp(4, "Subtitle", "subTitle", 1, 5.0, 2.75, 7.6, 1.0,
               lvls=[{"sz": 2600, "b": True, "font": "mj", "color": "scheme:tx1", "spcPct": 100000, "spcBef": 0}],
               anchor="b", ins=(0, 0, 0, 0)),
         ph_sp(5, "Section lead", "body", 2, 5.0, 3.95, 7.4, 1.8,
               lvls=[{"sz": 1600, "font": "mn", "color": "scheme:tx2", "bullet": False, "spcPct": 120000, "spcBef": 300}],
               anchor="t", ins=(0, 0, 0, 0)),
         deco(6, "Section rule", "rect", 5.0, 3.78, 1.2, 0.05, "scheme:accent2"),
         footer_shapes(ftr_x=5.0)]
    return layout_xml("章节页", "secHead", "".join(s))


def L_title_body():
    s = [title_block(),
         ph_sp(4, "Body", "body", 1, ML, BODY_Y, CW, BODY_H, lvls=body_lvls(1800), anchor="t", ins=(0, 0, 0, 0)),
         footer_shapes()]
    return layout_xml("标题加正文", "tx", "".join(s))


def L_two_col():
    col_lvls = [
        {"sz": 1750, "b": True, "font": "mn", "color": "scheme:tx1", "bullet": False,
         "spcPct": 100000, "spcBef": 0},
        {"sz": 1450, "font": "mn", "color": "scheme:tx1", "bullet": True, "spcPct": 115000, "spcBef": 400},
        {"sz": 1250, "font": "mn", "color": "scheme:tx2", "bullet": True, "spcPct": 115000, "spcBef": 300},
    ]
    s = [title_block(),
         ph_sp(4, "Left body", "body", 1, ML, BODY_Y, 5.72, BODY_H, lvls=col_lvls, anchor="t", ins=(0, 0, 0, 0)),
         ph_sp(5, "Right body", "body", 2, 6.81, BODY_Y, 5.723, BODY_H, lvls=col_lvls, anchor="t", ins=(0, 0, 0, 0)),
         deco(6, "Col divider", "rect", 6.665, 1.95, 0.02, 4.6, "scheme:bg2"),
         footer_shapes()]
    return layout_xml("两栏", "twoColTx", "".join(s))


def L_three_cards():
    s = [title_block()]
    w = (CW - 0.6) / 3
    card_lvls = [
        {"sz": 1450, "b": True, "font": "mn", "color": "scheme:tx1", "bullet": False,
         "spcPct": 100000, "spcBef": 0},
        {"sz": 1200, "font": "mn", "color": "scheme:tx2", "bullet": True, "spcPct": 115000, "spcBef": 400},
        {"sz": 1100, "font": "mn", "color": "scheme:tx2", "bullet": True, "spcPct": 115000, "spcBef": 300},
    ]
    for i in range(3):
        x = ML + i * (w + 0.3)
        s.append(ph_sp(4 + i, f"Card {i + 1}", "body", 1 + i, x, 1.95, w, 4.6,
                       lvls=card_lvls, anchor="ctr", geom="roundRect",
                       fill="scheme:bg2", line="rgb:DCE3EA", ins=(0.24, 0.22, 0.24, 0.22)))
    s.append(footer_shapes())
    return layout_xml("三栏卡片", "cust", "".join(s))


def L_img_left():
    s = [title_block(),
         ph_sp(4, "Picture", "pic", 1, ML, BODY_Y, 5.6, 4.85, geom="roundRect",
               lvls=[{"sz": 1200, "color": "scheme:tx2"}]),
         ph_sp(5, "Body", "body", 2, 6.75, BODY_Y, 5.78, BODY_H, lvls=body_lvls(1600), anchor="t", ins=(0, 0, 0, 0)),
         footer_shapes()]
    return layout_xml("左图右文", "objTx", "".join(s))


def L_full_image():
    s = [ph_sp(2, "Picture", "pic", 1, 0, 0, SLD_W, SLD_H,
               lvls=[{"sz": 1200, "color": "scheme:bg1"}]),
         ph_sp(3, "Caption", "body", 2, 0.8, 6.25, 8.6, 0.6,
               lvls=[{"sz": 1200, "color": "scheme:bg1", "bullet": False, "spcPct": 100000, "spcBef": 0}],
               anchor="b", ins=(0, 0, 0, 0)),
         footer_shapes(color="scheme:bg1")]
    return layout_xml("全幅图片", "picTx", "".join(s))


def L_bignum():
    s = [title_block()]
    w = (CW - 0.6) / 3
    for i in range(3):
        x = ML + i * (w + 0.3)
        col = f"scheme:accent{i + 1}"
        s.append(ph_sp(4 + i, f"Big number {i + 1}", "body", 1 + i, x, 1.95, w, 1.75,
                       lvls=[{"sz": 5400, "b": True, "font": "mj", "color": col, "bullet": False,
                              "spcPct": 100000, "spcBef": 0}], anchor="b", ins=(0, 0, 0, 0)))
        s.append(ph_sp(7 + i, f"Number caption {i + 1}", "body", 4 + i, x, 3.78, w, 1.5,
                       lvls=[{"sz": 1400, "font": "mn", "color": "scheme:tx2", "bullet": False,
                              "spcPct": 115000, "spcBef": 200}], anchor="t", ins=(0, 0, 0, 0)))
    s.append(deco(10, "Big number baseline", "rect", ML, 5.6, CW, 0.02, "scheme:bg2"))
    s.append(footer_shapes())
    return layout_xml("关键数字大字报", "cust", "".join(s))


def L_chart(kind: str, layout_name: str):
    s = [title_block(),
         ph_sp(4, "Chart", "chart", 1, ML, 1.8, CW, 4.95, lvls=[{"sz": 1200, "color": "scheme:tx2"}]),
         footer_shapes()]
    return layout_xml(layout_name, "chart", "".join(s))


def L_table():
    s = [title_block(),
         ph_sp(4, "Table", "tbl", 1, ML, 1.85, CW, 4.6, lvls=[{"sz": 1200, "color": "scheme:tx2"}]),
         footer_shapes()]
    return layout_xml("表格", "tbl", "".join(s))


def L_timeline():
    s = [title_block()]
    w = (CW - 0.75) / 4
    s.append(deco(2, "Timeline rail", "rect", 1.15, 3.62, 11.0, 0.045, "scheme:bg2"))
    for i in range(4):
        x = ML + i * (w + 0.25)
        cx = x + w / 2
        s.append(deco(4 + i, f"Timeline dot {i + 1}", "ellipse", cx - 0.13, 3.5, 0.26, 0.26,
                      f"scheme:accent{i + 1}"))
        s.append(ph_sp(8 + i, f"Date {i + 1}", "body", 5 + i, x, 2.75, w, 0.5,
                       lvls=[{"sz": 1400, "b": True, "font": "mj", "color": f"scheme:accent{i + 1}",
                              "bullet": False, "spcPct": 100000, "spcBef": 0}], align="ctr",
                       anchor="b", ins=(0, 0, 0, 0)))
        s.append(ph_sp(12 + i, f"Event {i + 1}", "body", 1 + i, x, 4.0, w, 2.3,
                       lvls=[{"sz": 1300, "font": "mn", "color": "scheme:tx1", "bullet": False,
                              "spcPct": 115000, "spcBef": 0}], align="ctr",
                       anchor="t", ins=(0, 0, 0, 0)))
    s.append(footer_shapes())
    return layout_xml("时间线", "cust", "".join(s))


def L_flow():
    s = [title_block()]
    w, gap = 2.45, 0.65
    for i in range(4):
        x = ML + i * (w + gap)
        text_color = "scheme:tx1" if i == 2 else "scheme:bg1"   # amber fill needs dark ink
        s.append(ph_sp(4 + i, f"Step {i + 1}", "body", 1 + i, x, 2.45, w, 1.3,
                       lvls=[{"sz": 1500, "b": True, "font": "mn", "color": text_color, "bullet": False,
                              "spcPct": 100000, "spcBef": 0}], anchor="ctr", geom="roundRect",
                       fill=f"scheme:accent{i + 1}", align="ctr", ins=(0.06, 0.05, 0.06, 0.05)))
        if i < 3:
            s.append(deco(8 + i, f"Arrow {i + 1}", "rightArrow", x + w + 0.14, 2.95, 0.38, 0.30, "rgb:94A3B8"))
    s.append(ph_sp(12, "Flow notes", "body", 5, ML, 4.35, CW, 1.9,
                   lvls=[{"sz": 1400, "font": "mn", "color": "scheme:tx2", "bullet": True,
                          "spcPct": 115000, "spcBef": 300}], anchor="t", ins=(0, 0, 0, 0)))
    s.append(footer_shapes())
    return layout_xml("流程图", "cust", "".join(s))


def L_ending():
    s = [ph_sp(2, "Title", "ctrTitle", 0, 0.9, 2.45, 11.53, 1.2,
               lvls=[{"sz": 4400, "b": True, "font": "mj", "color": "scheme:bg1", "spcPct": 100000, "spcBef": 0}],
               align="ctr", anchor="b", ins=(0, 0, 0, 0)),
         deco(3, "End rule", "rect", 5.92, 3.78, 1.5, 0.05, "scheme:accent2"),
         ph_sp(4, "Subtitle", "subTitle", 1, 0.9, 4.0, 11.53, 0.6,
               lvls=[{"sz": 1800, "font": "mn", "color": "scheme:bg2", "spcPct": 100000, "spcBef": 0}],
               align="ctr", anchor="t", ins=(0, 0, 0, 0)),
         footer_shapes(color="scheme:bg2")]
    return layout_xml("结束页", "cust", "".join(s), bg="0F172A")


def all_layouts():
    """Returns [(name, xml)] in template order 1..16."""
    return [
        ("封面", L_cover()),
        ("目录", L_toc()),
        ("章节页", L_section()),
        ("标题加正文", L_title_body()),
        ("两栏", L_two_col()),
        ("三栏卡片", L_three_cards()),
        ("左图右文", L_img_left()),
        ("全幅图片", L_full_image()),
        ("关键数字大字报", L_bignum()),
        ("柱状图", L_chart("bar", "柱状图")),
        ("折线图", L_chart("line", "折线图")),
        ("环形图", L_chart("doughnut", "环形图")),
        ("表格", L_table()),
        ("时间线", L_timeline()),
        ("流程图", L_flow()),
        ("结束页", L_ending()),
    ]
