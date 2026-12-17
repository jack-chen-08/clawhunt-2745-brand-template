"""Build the 5-page usage guide (使用指南.pptx) using the same template."""
import os, sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

import build_deck as bd

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TPL = bd.TPL
OUT = os.path.join(ROOT, "deck", "guide_5pages.pptx")

LAYOUT_TABLE = [
    ["#", "版式", "什么时候用"],
    ["01", "封面", "报告 / 方案首页，主标题 + 副标题"],
    ["02", "目录", "3–6 个章节的导航页，每章一行"],
    ["03", "章节页", "章节开篇，左侧色块写章节号"],
    ["04", "标题加正文", "最常用要点页，5 条以内"],
    ["05", "两栏", "两件事对比：前后 / 方案 A B"],
    ["06", "三栏卡片", "3 个并列对象：权益 / 产品 / 角色"],
    ["07", "左图右文", "一张主图 + 3–5 条要点"],
    ["08", "全幅图片", "整幅大图 + 一行图注"],
    ["09", "关键数字大字报", "3 个核心指标 + 一行说明"],
    ["10", "柱状图", "≤ 4 个分类、≤ 3 组系列对比"],
    ["11", "折线图", "时间趋势，≤ 6 个时间点"],
    ["12", "环形图", "3–5 项占比，合计 100%"],
    ["13", "表格", "≤ 5 列、≤ 6 行权益 / 参数对照"],
    ["14", "时间线", "4 个节点的里程碑"],
    ["15", "流程图", "≤ 4 步线性流程"],
    ["16", "结束页", "致谢 + 联系方式"],
]

PAGES = [
    ("版式选择：16 个版式怎么用", None),
    ("文字量上限：写到多少就拆页", [
        ("标题：一行，≤ 20 字；超长请拆页或用副标题。", 0),
        ("目录：≤ 6 条一级，每条 ≤ 18 字；二级说明 ≤ 12 字。", 0),
        ("章节页：章节号 ≤ 4 字，标题 ≤ 12 字，导语 ≤ 60 字。", 0),
        ("标题加正文：≤ 5 条，每条 ≤ 30 字，二级 ≤ 20 字。", 0),
        ("两栏：每栏 ≤ 5 条、≤ 120 字，左右条数尽量对齐。", 0),
        ("三栏卡片：每卡 ≤ 4 条，每条 ≤ 14 字；首行为卡片名。", 0),
        ("左图右文 / 全幅图片 图注：≤ 40 字，单行。", 0),
        ("关键数字大字报：数字 ≤ 6 字符，说明 ≤ 16 字。", 0),
        ("图表：标题 ≤ 20 字，系列名 ≤ 8 字，类别 ≤ 6 个，图例在底部。", 0),
        ("表格：≤ 5 列、≤ 6 行，单元格 ≤ 12 字。", 0),
        ("时间线 / 流程图：节点 ≤ 4 个，节点文案 ≤ 12 字。", 0),
        ("溢出时：删字或拆页，不要手动缩小字号。", 0),
    ]),
    ("图片裁切与替换：别拉伸，用裁剪填充", [
        ("占位符比例已定：插入图片后自动「裁剪 → 填充」，不要手动拉伸变形。", 0),
        ("左图右文：图片区 5.6 × 4.85 in（约 1.15:1），建议原图 ≥ 1400 × 1200 px。", 0),
        ("全幅图片：整页 13.333 × 7.5 in（16:9），建议原图 ≥ 1920 × 1080 px。", 0),
        ("安全边距：主体距边缘 ≥ 8%，避免被圆角或底部图注遮挡。", 0),
        ("替换方式：右键占位符 →「更改图片」→ 来自文件；不要删除占位符另插图片。", 0),
        ("体积控制：单图建议 ≤ 500 KB；整包交付物 ≤ 20 MB。", 0),
    ]),
    ("图表用色：只按顺序取 6 个着色，不新增颜色", [
        ("系列 1 → 着色1 主蓝 #2563EB；系列 2 → 着色2 青 #0D9488；系列 3 → 着色3 琥珀 #F59E0B。", 0),
        ("系列 4 → 着色4 玫红 #E11D48；系列 5 → 着色5 紫 #7C3AED；系列 6 → 着色6 石灰 #64748B。", 0),
        ("环形图 / 饼图：按分类顺序取色，不循环、不新增颜色。", 0),
        ("文字：墨黑 #0F172A / 石墨 #334155；网格线 #E2E8F0；坐标轴线 #CBD5E1。", 0),
        ("换数据：右键图表 →「编辑数据」在表格里改；不要粘贴成图片。", 0),
        ("改颜色：选中系列或扇区 → 填充 → 其他颜色 → 输入上表 HEX。", 0),
        ("禁止：自选红绿、渐变填充、3D 效果、阴影。", 0),
    ]),
    ("常见错误：交付前对照自查", [
        ("✗ 用文本框代替占位符 → 换版式就错位；请点「单击此处添加…」占位符。", 0),
        ("✗ 手动改字号 / 字体 → 破坏主题一致性；字号由版式预设。", 0),
        ("✗ 删除母版色条或页脚 → 页脚需保留占位名「会员空间平台」与页码。", 0),
        ("✗ 图表粘贴为图片 → 数据不可编辑；必须使用原生图表。", 0),
        ("✗ 品牌字体缺失不管 → Inter→Segoe UI、Source Han Sans SC→微软雅黑，交付前检查。", 0),
        ("✗ 图片不压缩 → 整包超过 20 MB；先压缩图片再保存。", 0),
    ]),
]


def add_table(slide, layout, data, font_size=10):
    ph = layout.placeholders[1]
    left, top, width, height = ph.left, ph.top, ph.width, ph.height
    bd.drop_placeholder(slide, 1)
    rows, cols = len(data), len(data[0])
    gf = slide.shapes.add_table(rows, cols, left, top, width, height)
    tbl = gf.table
    widths = [0.06, 0.22, 0.72]
    for c in range(cols):
        tbl.columns[c].width = Emu(int(width * widths[c]))
    tbl.first_row = True
    tbl.horz_banding = False
    for r in range(rows):
        tbl.rows[r].height = Emu(int(height / rows))
        for c in range(cols):
            cell = tbl.cell(r, c)
            cell.margin_left = Inches(0.1)
            cell.margin_right = Inches(0.06)
            cell.margin_top = Inches(0.01)
            cell.margin_bottom = Inches(0.01)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            if r == 0:
                cell.fill.fore_color.rgb = RGBColor.from_string("2563EB")
                color, bold = RGBColor(255, 255, 255), True
            else:
                cell.fill.fore_color.rgb = RGBColor.from_string("F1F5F9" if r % 2 == 1 else "FFFFFF")
                color, bold = RGBColor.from_string("0F172A" if c else "334155"), (c < 2)
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if c == 0 else PP_ALIGN.LEFT
            run = p.add_run()
            run.text = data[r][c]
            run.font.size = Pt(font_size + (0.5 if r == 0 else 0))
            run.font.bold = bold
            run.font.color.rgb = color
            run.font.name = "Segoe UI"
    return gf


def main():
    prs = Presentation(TPL)
    layouts = {l.name: l for l in prs.slide_layouts}
    for i, (title, bullets) in enumerate(PAGES):
        if i == 0:
            layout = layouts["表格"]
            slide = prs.slides.add_slide(layout)
            bd.set_ph(slide, 0, [(title, 0)])
            add_table(slide, layout, LAYOUT_TABLE)
        else:
            layout = layouts["标题加正文"]
            slide = prs.slides.add_slide(layout)
            bd.set_ph(slide, 0, [(title, 0)])
            bd.set_ph(slide, 1, bullets)
        bd.add_footer(slide)
    prs.save(OUT)
    print("saved", OUT, os.path.getsize(OUT) // 1024, "KB", "pages:", len(prs.slides))


if __name__ == "__main__":
    main()
