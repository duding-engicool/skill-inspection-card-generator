---
name: inspection-card-generator
slug: inspection-card-generator
displayName: 检验卡片生成
description: 从工程图纸识别检验项目，生成受控格式的《检验卡片》Excel（封面 + 检验目录 + 每个零件一张卡）。图纸先裁「零件视图」做简图并按需自建气泡（①-⑳），检验项目按基准 10 类枚举确认后填表，读不到的字段留格标 [待补]。支持单张检验卡与成套检验卡，输入可为图纸（PDF/PNG/JPG）、检验清单或已有 Excel。触发词：检验卡片、检验卡、检验卡片生成、做检验卡、编检验卡、零件检验卡、来料检验卡、检验项目识别。
version: 1.0.0
category: quality
author: org-jaxjwo0r
---

# 检验卡片生成（Inspection Card Generator）

生成的是**受控格式的零件检验卡片**：一页卡片把「工序/车间/重要度 + 检验项目 ↔ 技术要求 ↔ 检验手段 ↔ 检验方案 ↔ 检验操作要求 + 左侧零件视图简图 + 签署/更改栏/受控声明」放在一起，用于打印签核与来料检验现场执行。

与相邻技能的边界：**气泡图 + 尺寸表**（balloon-dimension-sheet）产出的是「气泡标注图 + 尺寸明细表」；**检验作业指导书**（inspection-wi-generator）产出的是「检验 WI（怎么检、频次、工具）」；本技能产出的是**受控检验卡片**，带简图、项目-手段-方案-要求的逐项对应与签署栏。

## ① 角色定位

服务「要出一份能打印、能签核、能过审核的零件检验卡」的人：质量工程师、检验/IQC 工程师、工艺工程师、体系工程师。他们手上有图纸（PDF 或图片）和公司既有检验卡样式，但逐张手工抄尺寸、排版、贴简图要花很久。

| 谁负责 | 做什么 |
|---|---|
| **AI** | 读图、识别检验项目、裁简图、自建气泡、把内容按字段填进 `card_data.json` |
| **脚本** | 只管版式：列宽、合并单元格、行高、贴图、打印设置，全部固化执行 |

> 版式不要每次现写。改版式改 `scripts/`，改内容改 `card_data.json`。

## ② 输入形态

**触发短语**：检验卡片 / 做检验卡 / 编检验卡 / 零件检验卡 / 出套检验卡 / 把这份图纸做成检验卡

**可选输入**：
1. 工程图纸：PDF（有文字层优先）、PNG、JPG；可一次多张
2. 检验清单 / 检验要求文本（口述或文档）
3. 已有检验卡 Excel（作内容来源或版式参考）
4. 公司信息：单位名称、文件编号规则、受控声明、签署人（没有就留空）

**必问信息（缺就一次问完）**：产品型号、产品名称、零件图号/名称（成套时逐个）、以及下方「锁 1」。

> **不预设公司信息（通用工具红线）**：单位名称、产品型号、产品名称、图号、文件编号、受控声明、签署人、检验方案口径 —— 本技能**一处都不预置**，模板与示例中出现的 `***` 只是占位符，交付前必须换成用户给的内容；用户没给就留空走 `[待补]`，不许拿任何一家公司的现成内容顶上去。

## ③ 产物规范

默认**只交 Excel**（`.xlsx`）——检验卡的终点是打印签核与复制他用，表单载体就是它；网页预览为可选项，需要时再按同源 `card_data.json` 渲染，默认不出。

| 产物 | 说明 |
|---|---|
| `<型号>_检验卡片.xlsx` | 封面 + 检验目录 + 每个零件一张卡（sheet 名 `序号.零件名`） |
| `card_data.json` | 数据源，含全部内容；改内容重跑脚本即可重出 |
| `sketches/` | 裁剪件（`pN.png`）、气泡图（`pN_ballooned.png`）、裁剪预览图（`pN_preview.png`） |

**版式要点**（详见 `references/card-layout-spec.md`）：A4 横向、`fitToWidth` 缩放一页宽、表头行跨页重复；白底黑线；主体仿宋 11、表头微软雅黑 11、大标题微软雅黑 20；**不做 34 行硬分页**，一卡连续排，放不下按原格式顺排；仅「同一检验项目下多条技术要求」做纵向合并。

**留空规则**：读不到 / 用户没给的必填内容 → 写 `[待补]` 并加淡黄底（`FFF2CC`），**留格不删行**，用户可直接就地改写；交付时必须附「待补清单」。绝不编造标准号、公差、材料牌号、签字人。

## ④ 操作步骤（强制顺序）

### 步骤 1 · 强制锁：单张还是成套（必停）
- 先问用户：**单张**（一张图纸 → 一张卡）还是**成套**（多张图纸 → 封面 + 目录 + 每零件一张卡）。
- 用户没选之前，不读图、不裁图、不建文件。
- 用户一次给了多张图纸 → 建议成套；只给一张 → 建议单张，但仍要他确认。
- 确认后写入 `meta.mode`（`single` / `set`）。话术见 `references/handoff-checklist.md`。

### 步骤 2 · 输入盘点 + 读图能力自检
- 清点图纸（页数、文字层有无、分辨率）、检验清单、已有 Excel。
- 判定可读性：文字层可读 / 需 OCR / 分辨率不足。处理方式见 `references/drawing-crop-guide.md` 第 1 步。
- 读不清就直接说清楚「哪张图、哪一处读不清、需要什么」，请用户补图或直接给尺寸清单。
- 同时读出：标题栏（产品型号、名称、图号、材料、版本）、技术要求文字、图形上的尺寸与公差。

### 步骤 3 · 简图裁剪预览确认（必停）
- 按 `references/drawing-crop-guide.md` 定位零件视图 → 出**预览图（整页 + 红框）**。
- 把预览图给用户看，等确认；不确认不裁。
- 简图**只做零件视图**；材料标准表截图、特性示意图暂不做（根据使用体验再定）。

### 步骤 4 · 合并确认：检验项目 + 检验手段 + 检验方案（必停一次）
- ① **检验项目**：按 `references/inspection-item-catalog.md` 列出**基准 10 类全表**（未识别项也列），第三列写 AI 预判、第四列写出处。
- ②③ **手段 + 方案推荐**：先建数据源骨架并填好技术要求，再跑推荐脚本出确认表：
```bash
python scripts/recommend.py --data out/card_data.json --out out/recommendations.md --json out/recommendations.json
```
  规则见 `references/means-recommendation.md`（按尺寸类型/公差带/特性等级给主推+备选）与 `references/plan-recommendation.md`（只做频次+检验水平，AQL/Ac/Re 用 `【待补】` 占位）。
- **一次把三件事交给用户确认**：项目清单 + 手段推荐表 + 方案建议（话术模板见 `references/handoff-checklist.md` 锁 3）。
- 用户口径优先：用户自己指定的项目/手段/方案/文件号一律照办；**没确认的保持 `[待补]`，不得把推荐值直接写进卡片**。

### 步骤 5 · 生成内容：气泡 + 填数据源 + 出表
1. 裁剪件 + 气泡编号：
```bash
python scripts/crop_drawing.py --src 图纸.pdf --page 1 --bbox 120,340,420,560 \
    --preview out/p1_preview.png --out out/p1.png --dpi 300
python scripts/mark_balloons.py --image out/p1.png --coords out/coordinates.json --out out/p1_ballooned.png
```
   - 气泡默认**全部自建**：按图纸位置（先上下、后左右）排 ①②③…，与技术要求列序号一一对应。
   - 尺寸 ≤ 2 个且图面清爽，可不编号（参考表里的简单垫片件就是无气泡）。
   - 定位读不准 → 不编号若降级，写明「气泡未编号，需人工标注」。
2. 建数据源骨架：
```bash
python scripts/init_card_data.py --mode single --model XX-000 --product-name 产品名称 \
    --items 外观,材质,尺寸 --out out/card_data.json
```
3. 按 `references/field-dictionary.md` 逐字段填内容：
   - 读到就填；读不到留空（输出 `[待补]`）。
   - 检验手段：用户确认过的推荐值（或用户自己的量具名）；词表与搭配见 `references/means-mapping.md`，推荐规则见 `references/means-recommendation.md`。
   - 检验方案：用户确认过的频次/水平/草案；话术原文见 `references/wording-library.md`（用户有自己口径时以用户为准）；方案里残留 `【…】` 待定占位的，交付前必须替换掉。
4. 出表：
```bash
python scripts/build_xlsx.py --data out/card_data.json
```

### 步骤 6 · 自检 + 交付
```bash
python scripts/verify.py --data out/card_data.json --xlsx out/<型号>_检验卡片.xlsx
```
- 任一 FAIL → 不交付，修到通过。
- 汇报：产物路径、零件数、检验项目条数、**待补清单（逐条）**、自检结果、以及「检验方案口径是否适用贵司」这类需要用户拍板的话术。
- 详细汇报模板与人工复核项见 `references/handoff-checklist.md`。

## ⑤ 资源索引

| 文件 | 内容 | 何时读 |
|---|---|---|
| [scripts/init_card_data.py](scripts/init_card_data.py) | 生成 `card_data.json` 骨架（`--mode` / `--model` / `--items` / `--out`） | 步骤 5 |
| [scripts/build_xlsx.py](scripts/build_xlsx.py) | 数据源 → `.xlsx`（封面 + 目录 + 零件卡），版式固化 | 步骤 5 |
| [scripts/verify.py](scripts/verify.py) | 数据 + xlsx 自检，FAIL 即非零退出 | 步骤 6 |
| [scripts/crop_drawing.py](scripts/crop_drawing.py) | 裁零件视图 + 出预览图（PDF/图片） | 步骤 3 |
| [scripts/mark_balloons.py](scripts/mark_balloons.py) | 在裁剪件上画自建气泡 | 步骤 5 |
| [scripts/card_common.py](scripts/card_common.py) | 枚举、别名归一化、文本度量、校验、待补清单 | 被上面脚本引用 |
| [references/card-layout-spec.md](references/card-layout-spec.md) | 列宽 / 行结构 / 合并规则 / 打印设置 / 与参考表的差异 | 步骤 5、6 |
| [references/field-dictionary.md](references/field-dictionary.md) | 每个字段的含义、来源、留空规则 | 步骤 5 |
| [references/inspection-item-catalog.md](references/inspection-item-catalog.md) | 基准 10 类 + 可选项 + 读图识别线索 + 确认表格式 | 步骤 4 |
| [scripts/recommend.py](scripts/recommend.py) | 按尺寸类型/公差带推检验手段与检验方案（只读，不改数据） | 步骤 4 |
| [references/means-mapping.md](references/means-mapping.md) | 检验手段 19 词 + 项目↔手段搭配 + 扩展推荐词表 | 步骤 4、5 |
| [references/means-recommendation.md](references/means-recommendation.md) | 检验手段推荐规则：文本解析、公差门槛分档、类型→量具族、降级与置信度 | 步骤 4、5 |
| [references/plan-recommendation.md](references/plan-recommendation.md) | 检验方案推荐规则：项目→水平/频次、`[A]`/`[B]` 加权、整卡草案与 `【】` 占位 | 步骤 4、5 |
| [references/wording-library.md](references/wording-library.md) | 检验方案 / 检验操作要求原文话术库 | 步骤 5 |
| [references/drawing-crop-guide.md](references/drawing-crop-guide.md) | 读图、定位尺寸、裁剪、气泡编号、降级规则 | 步骤 2、3、5 |
| [references/handoff-checklist.md](references/handoff-checklist.md) | 三处强制锁话术、自检清单、交付汇报模板、常见坑、测试案例 | 全流程 |
| [assets/card_data.template.json](assets/card_data.template.json) | 数据源样例（通用占位，字段示范；公司/型号等一律 ***） | 步骤 5 |

依赖：`pip install pymupdf pillow openpyxl rapidocr-onnxruntime`

## ⑥ 注意事项（红线）

1. **绝不编造**：检验项目、技术要求数值、公差、材料牌号、检验手段、检验方案、签字人 —— 只能来自用户给的文件；没有就 `[待补]`。不许用"行业惯例/常见做法"补数。
2. **三处强制锁不可跳过**：单张/成套 → 裁剪预览 → 检验项目 + 手段 + 方案合并确认表。任一处没等到用户回话就往下走 = 流程失败。
3. **不照抄原表笔误**：参考表里把检验项目写成「卡尺」、「材料/材质」并存、零件名前后写法不一致、页码空格不齐 —— 这些是原表问题，只学正确写法。
4. **不预置任何公司信息**：这是通用工具 —— 公司名称、产品型号、产品名称、图号、文件编号、受控声明、签署人、检验方案口径，全部由用户提供；模板与示例一律用 `***` 或留空占位，**不得把某一家公司的内容写进模板、脚本或示例**，也不得在交付物里替用户填上默认公司名。
5. **不做 34 行硬分页**：一卡连续排；长卡会自然续页，表头靠 `print_title_rows` 重复。
6. **简图只做零件视图**：材料标准表截图、特性示意图暂不做；不把整张图纸贴进简图框；**不改原图像素**，只叠加气泡。
7. **坐标不靠眼睛**：气泡坐标只能来自文本层包围盒 / OCR 包围盒 / 用户给的坐标；估不准就不标号并写明。
8. **不改用户原始文件**：图纸、清单、旧卡一律只读；产物写到独立输出目录。
9. **平台中立**：不写死特定平台术语；产物是标准 `.xlsx` 与 `.json`。
10. **必须用脚本出版式**：禁止每次现写建表/合并/贴图代码；版式问题改 `scripts/` 与 `references/`，让所有产物一起受益。
11. **HTML 预览为可选项**：默认不产出；用户明确要网页预览时，用同一份 `card_data.json` 渲染，不许另起一套内容。
12. **推荐只是草案**：检验手段/检验方案由 `recommend.py` 出的都是「主推 + 备选 + 依据」，必须过合并确认表、经用户拍板才写进 `card_data.json`；拿不准（类型不明、无公差可判）就空着 + 说明缺什么，不许凑。
13. **方案只做频次 + 检验水平**：不内置 GB/T 2828 抽样表、不算样本量 n、不编 AQL / Ac / Re；这些在文案里一律写 `【AQL / Ac=Re 待补】`、`【公司受控文件号】` 占位，由用户替换（`verify.py` 会把残留的 `【】` 报出来）。
