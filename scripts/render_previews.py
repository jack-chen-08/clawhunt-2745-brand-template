"""Render screenshots: pptx -> pdf (LibreOffice headless) -> png per page (pdftoppm)."""
import os, shutil, subprocess, sys, glob

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DECK = os.path.join(ROOT, "deck")
SHOTS = os.path.join(ROOT, "screenshots")
TMP = "/tmp/render2745"

LAYOUTS = ["封面", "目录", "章节页", "标题加正文", "两栏", "三栏卡片", "左图右文", "全幅图片",
           "关键数字大字报", "柱状图", "折线图", "环形图", "表格", "时间线", "流程图", "结束页"]


def run(cmd):
    print("$", " ".join(cmd))
    r = subprocess.run(cmd, capture_output=True, text=True, timeout=300)
    if r.returncode != 0:
        print(r.stdout[-800:], r.stderr[-800:])
        raise SystemExit(r.returncode)
    return r.stdout


def render(pptx, prefix, names, dpi=110):
    os.makedirs(TMP, exist_ok=True)
    pdf = os.path.join(TMP, os.path.basename(pptx).replace(".pptx", ".pdf"))
    if os.path.exists(pdf):
        os.remove(pdf)
    run(["soffice", "--headless", "--norestore", "--convert-to", "pdf", "--outdir", TMP, pptx])
    assert os.path.exists(pdf), pdf
    out_prefix = os.path.join(TMP, prefix)
    run(["pdftoppm", "-png", "-r", str(dpi), pdf, out_prefix])
    pngs = sorted(glob.glob(out_prefix + "-*.png"))
    assert len(pngs) == len(names), (len(pngs), len(names))
    out = []
    for i, (png, name) in enumerate(zip(pngs, names), 1):
        dst = os.path.join(SHOTS, f"{prefix}{i:02d}_{name}.png")
        shutil.move(png, dst)
        out.append(dst)
        print("  ->", os.path.relpath(dst, ROOT), os.path.getsize(dst) // 1024, "KB")
    # page count evidence
    info = run(["pdfinfo", pdf])
    pages = [l for l in info.splitlines() if l.startswith("Pages:") or l.startswith("Page size:")]
    return out, pages


def main():
    os.makedirs(SHOTS, exist_ok=True)
    for f in glob.glob(os.path.join(SHOTS, "*.png")):
        os.remove(f)
    shots, pages = render(os.path.join(DECK, "brand_deck.pptx"), "", LAYOUTS)
    guide_names = ["版式选择", "文字量上限", "图片裁切", "图表用色", "常见错误"]
    shots2, pages2 = render(os.path.join(DECK, "guide_5pages.pptx"), "guide_", guide_names)
    with open(os.path.join(ROOT, "evidence", "render_info.txt"), "w") as f:
        f.write("brand_deck.pdf: " + " | ".join(pages) + f"\npages rendered: {len(shots)}\n")
        f.write("guide_5pages.pdf: " + " | ".join(pages2) + f"\npages rendered: {len(shots2)}\n")
    print("done", len(shots) + len(shots2), "screenshots")


if __name__ == "__main__":
    main()
