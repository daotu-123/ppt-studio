# PPT Studio

**把 PPT 当项目跑，而不是当一次生成。**

PPT Studio 是一个面向 Agent 的 PPT 生产技能：一条流水线，四段，两个确认闸门。它不假装“一句话出片”，而是把理解、选材、制作、检查串成能留痕、能返工、能交付的过程。

```text
材料 → 理解 → G1 故事板 → 选材 → 制作 → G2 样张 → 铺全量 → 检查 → 交付
```

- **理解**：受众、场合、主线、必含、必避，写成 `brief.md`。
- **选材**：事实进 `fact-ledger.md`，素材进 `asset-ledger.md`，没有来源就留白。
- **制作**：先出封面 + 一张内容页，确认视觉后再铺全量。
- **检查**：结构、证据、页数、占位词、文字溢出、文本框重叠，一项都不省。

它产出可编辑 PPTX，不是图片版，也不是网页版。

## 不是什么

- 不是一键生成器：`deck.json` 的页面内容仍要人/模型来写。
- 不是设计模板库：内置 6 个基线版式，高端视觉交给 `ppt-effect-studio` / `ppt-master`。
- 不是事实机器：没有来源的数字不会被它“补全”，只会被检查出来。

## 安装

把仓库放到 Agent 加载技能的位置，目录名保持 `ppt-studio`：

```bash
git clone https://github.com/daotu-123/ppt-studio.git <skills-root>/ppt-studio
```

运行时依赖：

```bash
python -m pip install python-pptx
```

要求 Python 3.10+。`python-pptx` 是硬依赖；`ppt-director`、`ppt-effect-studio`、`ppt-master` 是可选的同机协作技能。

## 快速开始

```bash
cd ppt-studio

# 1. 建工作区（模板自带 6 页骨架）
python scripts/pptflow.py init \
  --title "PPT Studio 介绍" --slug demo --root ./workspaces

# 2. 先出封面 + 一张内容页，看看视觉基线
python scripts/pptflow.py build \
  --workspace ./workspaces/demo --engine native --sample

# 3. 按 brief → fact-ledger → storyboard → deck.json 改写内容
#    再铺全量、检查、打包
python scripts/pptflow.py build --workspace ./workspaces/demo --engine native
python scripts/pptflow.py qa    --workspace ./workspaces/demo
python scripts/pptflow.py pack  --workspace ./workspaces/demo
```

完整命令：

| 命令 | 作用 |
|---|---|
| `init` | 从模板建工作区与状态机 |
| `ingest` | 复制来源并把文本归一化到 `source.md` |
| `plan` | 检查故事板、事实账本与 `deck.json` 契约 |
| `source` | 扫描 `assets/`，生成素材账本 |
| `build` | 渲染 `deck.json` → 可编辑 PPTX（或写引擎接力单） |
| `qa` | 跑结构/证据/页数/占位词/溢出检查，写 `qa-report.md` |
| `pack` | 只从 `checked` 打包 PPTX、账本、故事板与 QA |
| `status` | 看状态、产物索引与 QA 摘要 |

## 两个闸门

| 闸门 | 看什么 | 没过会怎样 |
|---|---|---|
| **G1 故事板** | 页序、每页一句主张、证据 F-id、视觉锚点 | 不写 `deck.json`，不铺页 |
| **G2 两页样张** | 字体、留白、层级、色彩 | 不铺全量 |

签收只认用户明确确认。内部 QA 通过、模型自己觉得好看、用户说“继续”，都不算签收；`pack` 不会代签。

## 工作区

```text
workspaces/<slug>/
  run.json                 # 状态机、产物索引、G1/G2、QA 摘要
  source.md                # 归一化后的材料
  brief.md                 # 受众、场合、主线、成功标准
  fact-ledger.md           # 每个硬数字一条 F-id
  storyboard.md            # 页序、claim、证据、视觉锚点
  asset-ledger.md          # 素材、来源、权利、采用状态
  deck.json                # 机器可读页面规格
  deck/<slug>.pptx         # 可编辑成品
  preview/                 # 导出的全页 PNG（可选）
  qa-report.md             # 检查结论与警告处理
  deliver/                 # 交付 zip
```

状态只向前走：

```text
initialized → ingested → planned → sourced → built → checked → packed
```

`qa` 失败会退回 `built`；`pack` 只接受 `checked`。所有事件进 `run.json.history`。

## 引擎

| 引擎 | 适合 | 产物 |
|---|---|---|
| `native` | 先跑通、结构清楚、可编辑 | 6 版式可编辑 PPTX |
| `ppt-master` | 复杂版式、模板、原生编辑 | 可编辑 PPTX |
| `ppt-effect-studio` | 高审美页、效果模块、视觉 QA | 图片页或增强页 |
| `html` | 网页版、单文件演示 | HTML |

`native` 是基线，不是高端定制。要更强视觉，按 `references/03-engines.md` 路由，再把成品放回 `deck/`，回来跑 `qa`。

内置版式：`cover-split`、`statement-rows`、`architecture-cols`、`flow-steps`、`compare-two`、`closing`。

## 检查

`qa` 汇总三路：

| 检查 | 来源 | 查什么 |
|---|---|---|
| `deck_lint` | `ppt-director` | 结构、证据、页数、动效节奏 |
| `deck_intake` | `ppt-effect-studio` | 页数、形状、文本、占位词 |
| `qa_inspect` | 本仓库 | 空页、重复标题、近似文字溢出、文本框重叠/出界、显式孤字、重复标签、图片 |

`qa_inspect` 的版式检查是确定性的：能查文本框重叠、越界、显式孤字、重复标签，查不出自动换行造成的孤字、分栏失衡、文字压图。打包前用 `scripts/export_preview.py` 导出 1600×900 全页 PNG，人眼过一遍。

缺少 `deck_lint` / `deck_intake` 时，`qa` 会跳过并记 warning，不会假装通过。

## 路径配置

默认找 `scripts/` 同级的兄弟目录。需要改路径时，优先环境变量：

| 变量 | 作用 | 默认 |
|---|---|---|
| `PPT_STUDIO_HOME` | 工作区根 | `./workspaces` |
| `PPT_DIRECTOR_HOME` | `ppt-director` 目录 | 同级 `../ppt-director` |
| `PPT_EFFECT_STUDIO_HOME` | `ppt-effect-studio` 目录 | 同级 `../ppt-effect-studio` |
| `PPT_MASTER_HOME` | `ppt-master` 目录 | 同级 `../ppt-master` |

也可以在技能目录写 `local_paths.json`（已被 `.gitignore`）：

```json
{
  "workspaces": "/path/to/workspaces",
  "ppt_director_home": "/path/to/ppt-director",
  "ppt_effect_studio_home": "/path/to/ppt-effect-studio",
  "ppt_master_home": "/path/to/ppt-master"
}
```

优先级：环境变量 > `local_paths.json` > 默认。设置 `PPT_STUDIO_NO_LOCAL_PATHS=1` 可完全禁用本地文件。

## 预览导出

Windows + PowerPoint + `pywin32`：

```bash
python scripts/export_preview.py \
  --pptx workspaces/demo/deck/demo.pptx \
  --out  workspaces/demo/preview/full --clean
```

非 Windows 环境不要用这个脚本；用 LibreOffice 或其它渲染器导出后，把 PNG 放进 `preview/full/`，`pack` 会递归收集。

## 文档

- `SKILL.md`：技能入口、硬规则、命令。
- `DESIGN.md`：字体、版式、色彩、动效、文案与压力测试规则。
- `references/01-workflow.md`：四段流程与退出条件。
- `references/02-workspace.md`：工作区、`run.json`、`deck.json` 字段。
- `references/03-engines.md`：引擎路由与接力。
- `references/04-quality-gates.md`：检查、渲染复核、打包。
- `references/05-design-review.md`：G2 与交付前的设计评审。

## 限制

- `native` 只保证结构、层级、可编辑与统一视觉，不保证“高级感”。
- 页面文案由人或模型编写；CLI 不生成内容。
- 不自动下载网络图片；素材必须先进 `assets/` 并记录来源与权利。
- PowerPoint COM 预览仅 Windows。
- `deck_lint` 的 10–14 页是建议，不是硬门槛；短 deck 可在 `qa-report.md` 写明理由。

## 许可

MIT，见 `LICENSE`。
