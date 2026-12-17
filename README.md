# 会员空间平台 · 品牌演示文稿模板（16:9）

ClawHunt 任务 2745 交付物：一套可直接在 PowerPoint 中使用的 **16:9 演示文稿母版 / 模板**，
含 16 个**命名版式**、12 槽位**主题色彩系统**、3 个**原生可编辑图表**、5 页**使用指南**、逐版式截图与可复现脚本。

> 所有演示内容均为「示例数据」，不含任何客户名称、真实会员信息或真实经营数据。
> 两张配图为脚本生成的抽象示意图（`assets/`），非真实素材。

## 一、交付清单

| 文件 | 作用 | 大小 |
|---|---|---|
| `deck/brand_deck.potx` | **模板文件**（PowerPoint 模板格式，含 16 版式 + 背景图 + 默认主题） | 155.8 KB |
| `deck/brand_deck.pptx` | 模板的演示版：16 页，每个版式各示范 1 页（可直接另存为模板） | 155.8 KB |
| `deck/guide_5pages.pptx` | 使用指南，5 页（版式选择 / 文字量上限 / 图片裁切 / 图表用色 / 常见错误） | 43.7 KB |
| `deck/template_with_layouts.pptx` | 纯母版 + 16 版式、无内容页（内部构建中间产物） | 35.4 KB |
| `screenshots/` | 16 张版式截图 + 5 张指南截图（PNG，1280×720） | 21 张 |
| `scripts/` | 生成脚本：模板 / 演示稿 / 指南 / 图片 / 校验 / 截图 | 8 个 |
| `tests/test_deliverable.py` | pytest 结构校验（9 项） | — |
| `evidence/` | 校验报告（结构化）、LibreOffice 渲染日志、pytest 结果 | — |

整包体积：约 2.4 MB（要求 ≤ 20 MB）。

## 二、逐条对照验收要求

| 要求 | 实现 | 证据 |
|---|---|---|
| 16:9 | 幻灯片尺寸 EMU `12192000 × 6858000`（比例 1.7778），精确 16:9，非取整值 | `evidence/verify_report.txt` → `slide size EMU` |
| 16 个**命名**版式 | 16 个 layout 的名称与客户清单逐字一致：封面、目录、章节页、标题加正文、两栏、三栏卡片、左图右文、全幅图片、关键数字大字报、柱状图、折线图、环形图、表格、时间线、流程图、结束页 | `layouts (16)`、`layouts match expected list: True` |
| 版式内文字全部使用**占位符** | 16 个版式中无任何游离文本框（图标/装饰条为图形，不含文字）；页眉页脚/页码均为 `ftr`/`sldNum` 占位符 | `ALL layout text lives in placeholders: True`，逐版式 `non_ph_text=[]` |
| 12 个主题色槽位 | 主题 `会员空间平台 Brand Theme`，`dk1/lt1/dk2/lt2/accent1-6/hlink/folHlink` 12 槽全部按客户色彩系统填写（见下表） | `12 color slots match table: True` |
| 3 个**原生可编辑**图表 | 柱状图 `barChart`（3 系列 × Q1–Q4）、折线图 `lineChart`（3 系列 × 1–6 月）、环形图 `doughnutChart`（4 分类） | `chart parts (3)`、`chart types`、`chart series counts` |
| 图表数据可编辑 | 3 个图表均内嵌 Excel 工作簿（`edit data` 可用），非图片 | `chart embedded workbooks` × 3、`ppt/embeddings` × 3 |
| 5 页使用指南 | 版式选择表（16 版式逐条用途）+ 文字量上限 + 图片裁切与替换 + 图表用色 + 常见错误 | `guide_5pages.pptx 43.7 KB slides=5` |
| 各版式截图 | 16 张版式截图 + 5 张指南截图，均由 LibreOffice 真实渲染（非示意图） | `screenshots/`、`evidence/render_info.txt` |
| 整包 ≤ 20 MB | 实际 2.4 MB | `all files < 20MB: True` |
| 文件可打开、无 XML 错误 | zip 结构完整，解包后 XML 解析 0 错误；python-pptx 可重新打开并读取 16 页 / 16 版式 | `zip=ok xml_errors=0`， pytest `9 passed` |

## 三、主题色彩系统（12 槽）

| 槽位 | HEX | 名称 | 槽位 | HEX | 名称 |
|---|---|---|---|---|---|
| dk1 | `#0F172A` | 深色 1 墨黑 | accent1 | `#2563EB` | 着色 1 主蓝 |
| lt1 | `#FFFFFF` | 浅色 1 纯白 | accent2 | `#0D9488` | 着色 2 青 |
| dk2 | `#334155` | 深色 2 石墨 | accent3 | `#F59E0B` | 着色 3 琥珀 |
| lt2 | `#F1F5F9` | 浅色 2 雾白 | accent4 | `#E11D48` | 着色 4 玫红 |
| hlink | `#1D4ED8` | 超链接 | accent5 | `#7C3AED` | 着色 5 紫 |
| folHlink | `#6D28D9` | 已访问超链接 | accent6 | `#64748B` | 着色 6 石灰 |

配色全部写在 `ppt/theme/theme1.xml` 的 `clrScheme` 中，改主题色即可全局联动；
版式、示例页、图表、表格都引用主题色而非硬编码 RGB（仅图表数据标签按要求使用白/墨黑墨色）。
字体：标题西文 `Inter` / 中文 `Source Han Sans SC`；正文西文 `Segoe UI` / 中文 `Microsoft YaHei`。

## 四、版式与占位符一览

| # | 版式 | 占位符（idx） |
|---|---|---|
| 01 | 封面 | ctrTitle#0, subTitle#1, ftr#11, sldNum#12 |
| 02 | 目录 | title#0, body#1 |
| 03 | 章节页 | title#0, subTitle#1, body#2 |
| 04 | 标题加正文 | title#0, body#1 |
| 05 | 两栏 | title#0, body#1, body#2 |
| 06 | 三栏卡片 | title#0, body#1–#3 |
| 07 | 左图右文 | title#0, pic#1, body#2 |
| 08 | 全幅图片 | pic#1, body#2（图注） |
| 09 | 关键数字大字报 | title#0, body#1–#3（数字）, body#4–#6（说明） |
| 10 | 柱状图 | title#0, chart#1 |
| 11 | 折线图 | title#0, chart#1 |
| 12 | 环形图 | title#0, chart#1 |
| 13 | 表格 | title#0, tbl#1 |
| 14 | 时间线 | title#0, body#1–#4（事件）, body#5–#8（时间） |
| 15 | 流程图 | title#0, body#1–#4（步骤） |
| 16 | 结束页 | ctrTitle#0, subTitle#1 |

每页均带 `ftr#11`（页脚）+ `sldNum#12`（页码）占位符，由母版统一字号与颜色。
改版式或文字只需在「视图 → 幻灯片母版」中操作，页面里的文字不会散架。

## 五、演示稿 16 页内容（均为示例数据）

封面 → 目录 → 章节页 → 标题加正文（5 条抓手）→ 两栏（2025/2026 会员结构）→ 三栏卡片（三档权益）→
左图右文（空间运营示意图）→ 全幅图片（抽象背景 + 图注）→ 关键数字（128 / 42% / 4.8）→
柱状图（季度会员增长）→ 折线图（线索→成交趋势）→ 环形图（收入构成 38/27/21/14%）→
表格（三档权益对照，6 行含表头）→ 时间线（4 节点）→ 流程图（4 步）→ 结束页。

图表数据在示例里是合理且自洽的（柱状 累计 = 新签 + 续约 等），可直接改数换成真实数据。

## 六、复现与验证

环境：Python 3.12+，`python-pptx`、`lxml`、`Pillow`、`pytest`；截图需 LibreOffice + poppler-utils。

```bash
pip install python-pptx lxml pillow pytest

python3 scripts/gen_images.py         # 生成 2 张抽象示意图 -> assets/
python3 scripts/build_template.py     # 母版 + 16 版式 -> deck/template_with_layouts.pptx
python3 scripts/build_deck.py         # 16 页示范 -> deck/brand_deck.pptx + .potx
python3 scripts/build_guide.py        # 5 页指南 -> deck/guide_5pages.pptx
python3 scripts/verify.py             # 结构校验 -> evidence/verify_report.{json,txt}
python3 scripts/render_previews.py    # LibreOffice headless -> screenshots/*.png
python3 -m pytest tests -q            # 9 passed
```

最近一次运行结果（2026-12-17）：

```
zip=ok  xml_errors=0
layouts (16) match expected list: True
ALL layout text lives in placeholders: True
12 color slots match table: True
chart parts (3): barChart / lineChart / doughnutChart，各带内嵌 xlsx
slides: 16    guide slides: 5    21 screenshots rendered
all files < 20MB: True
9 passed in 0.25s
```

## 七、说明与已知取舍

1. **截图字体**：截图由 LibreOffice 7.3 headless 渲染，本机未安装 `Inter` 与 `Source Han Sans SC`，
   由等效字体替换（字形略有差异）；在装有这两款字体的 PowerPoint 中打开，字重与行距即设计值。
   字体未内嵌（避免版权问题），如需统一观感请安装两款开源字体后打开。
2. **设计原则**：所有示例页文字都填在占位符里，图表用「编辑数据」改数，母版改色即全局生效；
   指南第 5 页列了常见错误（删占位符另插文本框、手拉变形图片、粘贴图表为图片、自选红绿配色）。
3. **未做的部分**：不含 `.thmx` 主题包单文件（主题已内嵌在 `.potx` 中，另存为 `.thmx` 即可导出）；
   不含 16:9 之外的 4:3 版本（任务只要 16:9）。
