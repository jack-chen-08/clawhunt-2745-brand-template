"""OOXML helpers for building a 16:9 brand deck template (theme + master + 16 layouts)."""

EMU = 914400
def I(inch: float) -> int:
    return int(round(inch * EMU))

NS = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"')

# ---- brand color system (single source of truth) -------------------------
# XML slot name -> (中文名, HEX, 用途)
COLORS = {
    "dk1":     ("深色 1 墨黑",  "0F172A", "正文主色 / 深底"),
    "lt1":     ("浅色 1 纯白",  "FFFFFF", "页面底色"),
    "dk2":     ("深色 2 石墨",  "334155", "次级文字"),
    "lt2":     ("浅色 2 雾白",  "F1F5F9", "卡片底色"),
    "accent1": ("着色 1 主蓝",  "2563EB", "主强调 / 图表系列 1"),
    "accent2": ("着色 2 青",    "0D9488", "图表系列 2"),
    "accent3": ("着色 3 琥珀",  "F59E0B", "图表系列 3"),
    "accent4": ("着色 4 玫红",  "E11D48", "图表系列 4"),
    "accent5": ("着色 5 紫",    "7C3AED", "图表系列 5"),
    "accent6": ("着色 6 石灰",  "64748B", "图表系列 6"),
    "hlink":   ("超链接",       "1D4ED8", "超链接"),
    "folHlink":("已访问超链接", "6D28D9", "已访问超链接"),
}
VIZ = ["accent1", "accent2", "accent3", "accent4", "accent5", "accent6"]
FONTS = {
    "major_latin": "Inter",
    "major_ea": "Source Han Sans SC",
    "minor_latin": "Segoe UI",
    "minor_ea": "Microsoft YaHei",
}
FALLBACK_NOTE = "缺品牌字体时：Inter → Segoe UI；Source Han Sans SC → 微软雅黑"


def _esc(t: str) -> str:
    return t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _fill(kind, color=None, alpha=None):
    if kind == "none":
        return "<a:noFill/>"
    inner = (f'<a:schemeClr val="{color}"/>' if kind == "scheme"
             else f'<a:srgbClr val="{color}"/>')
    if alpha is not None:
        inner = inner.replace("/>", f"><a:alpha val=\"{int(alpha*100000)}\"/></a:srgbClr>") \
            if kind == "srgb" else inner
    return f"<a:solidFill>{inner}</a:solidFill>"


def _fill_xml(spec):
    """spec: 'scheme:accent1' | 'rgb:2563EB' | 'none'"""
    if spec is None or spec == "none":
        return "<a:noFill/>"
    kind, _, val = spec.partition(":")
    if kind == "scheme":
        return f'<a:solidFill><a:schemeClr val="{val}"/></a:solidFill>'
    return f'<a:solidFill><a:srgbClr val="{val}"/></a:solidFill>'


def _ln_xml(spec, width_pt=None):
    if spec is None:
        return "<a:ln><a:noFill/></a:ln>"
    w = f' w="{int(width_pt*12700)}"' if width_pt else ""
    return f"<a:ln{w}>{_fill_xml(spec)}</a:ln>"


def _lvl_pr(lvls, align="l", marL=0, indent=0, bullet=False):
    """lvls: list of dicts (sz in 1/100 pt, b=bool, color='scheme:tx1', mj=bool)."""
    out = []
    for i, lv in enumerate(lvls):
        ln = i + 1
        sz = lv.get("sz", 1800)
        b = ' b="1"' if lv.get("b") else ' b="0"'
        col = lv.get("color", "scheme:tx1")
        if col.startswith("srgb:"):
            colxml = f'<a:srgbClr val="{col[5:]}"/>'
        else:
            colxml = f'<a:schemeClr val="{col.partition(":")[2]}"/>'
        font = lv.get("font", "mn")
        latin = "+mj-lt" if font == "mj" else "+mn-lt"
        ea = "+mj-ea" if font == "mj" else "+mn-ea"
        spc = f' spc="{lv["spc"]}"' if lv.get("spc") else ""
        marL_ = lv.get("marL", marL)
        ind = lv.get("indent", indent)
        bu = '<a:buNone/>'
        if lv.get("bullet", bullet):
            bu = f'<a:buFont typeface="Arial"/><a:buChar char="{lv.get("buChar","•")}"/>'
            if marL_ == 0:
                marL_ = 228600
                ind = -228600
        out.append(
            f'<a:lvl{ln}pPr marL="{marL_}" indent="{ind}" algn="{lv.get("algn", align)}">'
            f'<a:lnSpc><a:spcPct val="{lv.get("spcPct", 108000)}"/></a:lnSpc>'
            f'<a:spcBef><a:spcPts val="{lv.get("spcBef", 600)}"/></a:spcBef>'
            f'{bu}'
            f'<a:defRPr sz="{sz}"{b}{spc} kern="1200">{_fill_xml(col)}'
            f'<a:latin typeface="{latin}"/><a:ea typeface="{ea}"/></a:defRPr>'
            f'</a:lvl{ln}pPr>'
        )
    return "".join(out)


def ph_sp(sid, name, ptype, idx, x, y, w, h, *,
          lvls=None, align="l", anchor="t", fill=None, line=None, geom=None,
          ins=(0.1, 0.05, 0.1, 0.05), text=None, autofit=False, vert=None,
          no_grp_lock=True):
    """A placeholder shape for a slide layout. Text always lives in a placeholder."""
    geom_xml = f'<a:prstGeom prst="{geom}"><a:avLst/></a:prstGeom>' if geom else '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
    fill_xml = _fill_xml(fill) if fill else "<a:noFill/>"
    ln_xml = _ln_xml(line)
    body = (f'<a:bodyPr wrap="square" lIns="{I(ins[0])}" tIns="{I(ins[1])}" '
            f'rIns="{I(ins[2])}" bIns="{I(ins[3])}" anchor="{anchor}" rtlCol="0">'
            f'{"<a:normAutofit/>" if autofit else "<a:noAutofit/>"}</a:bodyPr>')
    if lvls:
        lst = "<a:lstStyle>" + _lvl_pr(lvls, align=align) + "</a:lstStyle>"
    else:
        lst = "<a:lstStyle/>"
    if text:
        sz = (lvls[0].get("sz", 1800) if lvls else 1800)
        col = (lvls[0].get("color", "scheme:tx1") if lvls else "scheme:tx1")
        colxml = (f'<a:srgbClr val="{col[5:]}"/>' if col.startswith("srgb:")
                  else f'<a:schemeClr val="{col.partition(":")[2]}"/>')
        para = (f'<a:p><a:r><a:rPr lang="zh-CN" sz="{sz}" dirty="0">{colxml}</a:rPr>'
                f'<a:t>{_esc(text)}</a:t></a:r><a:endParaRPr lang="zh-CN" dirty="0"/></a:p>')
    else:
        para = '<a:p><a:endParaRPr lang="zh-CN" dirty="0"/></a:p>'
    lock = '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>' if no_grp_lock else "<p:cNvSpPr/>"
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="{_esc(name)}"/>{lock}'
            f'<p:nvPr><p:ph type="{ptype}" idx="{idx}"/></p:nvPr></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{I(x)}" y="{I(y)}"/><a:ext cx="{I(w)}" cy="{I(h)}"/></a:xfrm>'
            f'{geom_xml}{fill_xml}{ln_xml}</p:spPr>'
            f'<p:txBody>{body}{lst}{para}</p:txBody></p:sp>')


def deco(sid, name, prst, x, y, w, h, fill, line=None, rot=None, adj=None):
    """Non-text decoration shape (no text body → no editable text)."""
    rotxml = f' rot="{int(rot*60000)}"' if rot else ""
    geom_xml = f'<a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>'
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="{_esc(name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm{rotxml}><a:off x="{I(x)}" y="{I(y)}"/><a:ext cx="{I(w)}" cy="{I(h)}"/></a:xfrm>'
            f'{geom_xml}{_fill_xml(fill)}{_ln_xml(line)}</p:spPr></p:sp>')


GRP = ('<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
       '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
       '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>')

SLD_W, SLD_H = 13.333, 7.5
HTML_TEMPLATE = None


def ftx_placeholder(sid, ptype, idx, x, y, w, h, sz=1000, color="scheme:tx2", align="l", text=None):
    lvls = [{"sz": sz, "color": color, "algn": align}]
    return ph_sp(sid, f"{ptype} placeholder", ptype, idx, x, y, w, h, lvls=lvls, align=align,
                 anchor="ctr", ins=(0.0, 0.0, 0.0, 0.0), text=text)


def footer_shapes(color="scheme:tx2", brand="会员空间平台", ftr_x=0.8):
    """ftr (idx 11) + sldNum (idx 12) placeholder shapes, bottom of slide."""
    ftr = ftx_placeholder(90, "ftr", 11, ftr_x, 6.98, 5.0, 0.3, sz=950, color=color, text=brand)
    num = ph_sp(91, "sldNum placeholder", "sldNum", 12, 11.4, 6.98, 1.13, 0.3,
                lvls=[{"sz": 950, "color": color, "algn": "r"}], align="r", anchor="ctr",
                ins=(0, 0, 0, 0), text="‹#›")
    return ftr + num


def layout_xml(name, ltype, shapes, bg=None):
    bgxml = (f'<p:bg><p:bgPr><a:solidFill><a:srgbClr val="{bg}"/></a:solidFill>'
             f'<a:effectLst/></p:bgPr></p:bg>') if bg else ""
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<p:sldLayout {NS} type="{ltype}" preserve="1">'
            f'<p:cSld name="{_esc(name)}">{bgxml}'
            f'<p:spTree>{GRP}{shapes}</p:spTree></p:cSld>'
            '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>')


def theme_xml(base_theme: str, name="会员空间平台 Brand Theme") -> str:
    """Patch an existing theme1.xml: swap clrScheme + fontScheme, keep fmtScheme."""
    import re
    clr = ['<a:clrScheme name="会员空间平台 色彩系统">']
    order = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3",
             "accent4", "accent5", "accent6", "hlink", "folHlink"]
    for k in order:
        clr.append(f'<a:{k}><a:srgbClr val="{COLORS[k][1]}"/></a:{k}>')
    clr.append("</a:clrScheme>")
    clrxml = "".join(clr)

    def font(tag, latin, ea, hans):
        return (f'<a:{tag}><a:latin typeface="{latin}"/><a:ea typeface="{ea}"/>'
                f'<a:cs typeface="Arial"/><a:font script="Hans" typeface="{hans}"/></a:{tag}>')
    fnt = ('<a:fontScheme name="会员空间平台 字体系统">'
           + font("majorFont", FONTS["major_latin"], FONTS["major_ea"], FONTS["major_ea"])
           + font("minorFont", FONTS["minor_latin"], FONTS["minor_ea"], FONTS["minor_ea"])
           + '</a:fontScheme>')

    out = re.sub(r"<a:theme\b([^>]*)>", lambda m: '<a:theme name="%s" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' % name, base_theme, count=1)
    out = re.sub(r"<a:clrScheme\b.*?</a:clrScheme>", clrxml, out, count=1, flags=re.S)
    out = re.sub(r"<a:fontScheme\b.*?</a:fontScheme>", fnt, out, count=1, flags=re.S)
    return out


def master_xml() -> str:
    shapes = footer_shapes(color="scheme:tx2")
    lv_title = [{"sz": 2800, "b": True, "font": "mj", "color": "scheme:tx1", "spcPct": 100000, "spcBef": 0}]
    def lvl(sz, bullet=False, b=False):
        return {"sz": sz, "b": b, "font": "mn", "color": "scheme:tx1", "bullet": bullet,
                "spcPct": 110000, "spcBef": 600}
    body = "".join([
        _lvl_pr([lvl(1800, True)], align="l"),
    ])
    # txStyles: build multi-level manually
    def lvls_body():
        lv = []
        for i, sz in enumerate([1800, 1600, 1400, 1200, 1200]):
            lv.append({"sz": sz, "font": "mn", "color": "scheme:tx1", "bullet": True,
                       "spcPct": 110000, "spcBef": 600})
        return _lvl_pr(lv, align="l")
    tx = ('<p:txStyles>'
          f'<p:titleStyle>{_lvl_pr(lv_title, align="l")}</p:titleStyle>'
          f'<p:bodyStyle>{lvls_body()}</p:bodyStyle>'
          f'<p:otherStyle>{_lvl_pr([{"sz": 1400, "font": "mn", "color": "scheme:tx1"}], align="l")}</p:otherStyle>'
          '</p:txStyles>')
    ids = "".join(f'<p:sldLayoutId id="{2147483649 + i}" r:id="rId{i + 2}"/>' for i in range(16))
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<p:sldMaster {NS}>'
            '<p:cSld name="会员空间平台 母版">'
            '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
            f'<p:spTree>{GRP}{shapes}</p:spTree></p:cSld>'
            '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" '
            'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" '
            'hlink="hlink" folHlink="folHlink"/>'
            f'<p:sldLayoutIdLst>{ids}</p:sldLayoutIdLst>'
            f'{tx}</p:sldMaster>')


def layout_rels(master=True):
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
            '</Relationships>')


def master_rels(n_layouts=16):
    rels = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>']
    for i in range(n_layouts):
        rels.append(f'<Relationship Id="rId{i + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout{i + 1}.xml"/>')
    rels.append('</Relationships>')
    return "".join(rels)
