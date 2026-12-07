# 01 · 流程

## 原则

一条流水线，四段，两个闸门。每段有输入、产出、退出条件；没有产出就不进下一段。

```
材料 → 理解 → G1 故事板 → 选材 → 制作 → G2 样张 → 铺全量 → 检查 → 交付
```

## 1. 理解

**输入**：用户给的文档、链接、旧 PPT、聊天记录、口头要求。

**动作**：

1. 抽取受众、场合、时长、语言、交付物、必含、必避。
2. 写 `brief.md`：一句话主线 + 成功标准。
3. 建 `fact-ledger.md`：每个硬数字一条 F-id，写清口径、来源、检查时间。
4. 写 `storyboard.md`：每页一行主张、证据 F-id、视觉锚点、版式、动效。
5. 用 `pptflow plan` 检查页数、claim、F-id 是否存在。

**退出条件（G1）**：

- 页数 6–13，每页只有一个 claim。
- 每个含数字的 claim 都有 F-id。
- 视觉锚点能一句话说清“这页让人看见什么”。
- 用户确认页序和主线，并把确认记到 `run.json.gates.storyboard`。

## 2. 选材

**输入**：G1 故事板、本地素材目录、可公开引用的来源。

**动作**：

1. 把素材放进 `assets/`，命名 `A01-描述.ext`。
2. 跑 `pptflow source` 生成 `asset-ledger.md`。
3. 每条素材写：类型、尺寸、用在哪页、权利/来源、是否采用。
4. 没有合适素材就留白或用几何图示，不拿无关图凑。

**退出条件**：

- 每页需要的视觉锚点都有素材或明确的几何方案。
- 权利不清的素材标“未采用”，不进 deck。
- 不用假 logo、假截图、emoji 图标。

## 3. 制作

**输入**：`brief.md`、`fact-ledger.md`、`storyboard.md`、`asset-ledger.md`。

**动作**：

1. 写 `deck.json`：meta、visual、pages；每页 `content` 放该版式需要的文字/数字。
2. 先 `build --sample` 只出封面 + 一张内容页（G2）。
3. 用户确认字体、留白、层级、色彩后，再 `build --engine native` 铺全量。
4. 需要更强视觉时，按 `03-engines.md` 路由到 `ppt-effect-studio` / `ppt-master`，成品放回 `deck/`。

**退出条件（G2）**：

- 两页样张在 1600×900 下无裁切、标题不压内容。
- 一套视觉、一个主节奏；相邻页版式不重复。
- 用户确认后再铺全量，并把确认记到 `run.json.gates.sample`。

## 4. 检查

**输入**：`deck/<slug>.pptx`、`deck.json`、事实账本。

**动作**：

1. `qa` 跑 `deck_lint`（结构/证据/动效）、`deck_intake`（页数/占位/结构）、`qa_inspect`（文字溢出/空页/图片）。
2. 人眼检查：封面、目录、转折页、数据页、收尾页。
3. 修 error，警告逐条决定“修/接受/记录”。
4. 导出全页 1600×900 PNG，逐页看压字/裁切/孤字；不过就回 `deck.json` / `native_engine` 修。
5. `pack` 生成交付 zip；打包前核对 `run.json.gates`，G1/G2 未签收不要伪装成通过。

**退出条件**：

- `qa` 无 error；警告有处理记录。
- 页数、标题、数字与 `deck.json` 一致。
- 交付物包含 PPTX、QA 报告、事实账本、故事板。
- `run.json.gates` 与实际签收一致；未确认的保持 false。

## 返工规则

- 错在事实：回 `fact-ledger`，不要只改页面。
- 错在结构：回 `storyboard`，不要只改版式。
- 错在视觉：回 `deck.json` 的 `visual` / `layout`，不要逐页手调。
- 用户改了口径：先更新 brief/fact，再重跑，不靠记忆。
