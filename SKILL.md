---
name: ppt-studio
description: "One-stop PPT: understand, source, build, QA."
version: 0.2.0
author: daotu-123
license: MIT
---

# PPT Studio

把 PPT 当项目跑，而不是当一次生成。

对外只有一条流水线：**理解 → 选材 → 制作 → 检查**。对内分层：`ppt-director` 管质量与路由，`ppt-effect-studio` 管视觉与动效，`ppt-master` 管可编辑 PPTX 引擎，本技能负责把它们串成一条能交付的路。

## 什么时候用

- 用户要从一份材料做一套 PPT，并要求“直接给我成品”。
- 已有 PPTX 要改版、统一视觉、补 QA。
- 需要可编辑 PPTX，而不是图片版或网页版。
- 需要把“事实、素材、页面、检查”留痕，方便复盘。

不适用：只要一个 HTML 页面、只要一张封面图、只要排版建议。那些直接走对应技能。

## 四段与两个闸门

| 阶段 | 产出 | 闸门 |
|---|---|---|
| 理解 | `brief.md`、`fact-ledger.md` | G1：故事板确认 |
| 选材 | `asset-ledger.md`、`assets/` | 与 G1 同时确认 |
| 制作 | `deck.json`、`deck/<slug>.pptx` | G2：两页样张确认 |
| 检查 | `qa-report.md`、`deliver/*.zip` | 交付前必须通过 |

**G1 故事板**：页序、每页一句主张、证据 F-id、视觉锚点。没确认不动手。
**G2 样张**：先做封面 + 一张内容页。看字体、留白、层级、色彩，并做最坏情况压力测试。确认后再铺全量。
**签收留痕**：G1/G2 的确认落到 `run.json.gates`（或 `qa-report.md`）；没有用户明确说「可以」，不得把 gates 改成 true。内部 QA、口头「继续」都不算签收。

## 命令

```bash
# 从仓库根目录运行（或把 scripts/pptflow.py 换成绝对路径）
# 1. 建工作区；--root 省略时读 PPT_STUDIO_HOME，再退到 ./workspaces
python scripts/pptflow.py init \
  --title "PPT Studio 介绍" --slug ppt-studio-intro \
  --root <workspaces-root>

# 2. 放入材料
python scripts/pptflow.py ingest \
  --workspace <ws> --source <file.md>

# 3. 人/模型写 brief、fact-ledger、storyboard 后检查
python scripts/pptflow.py plan --workspace <ws>

# 4. 扫描本地素材
python scripts/pptflow.py source --workspace <ws>

# 5. 写 deck.json；先出两页样张（G2）
python scripts/pptflow.py build --workspace <ws> --engine native --sample

# 6. 用户确认样张后铺全量
python scripts/pptflow.py build --workspace <ws> --engine native

# 7. 检查（结构、证据、溢出、版式设计）
python scripts/pptflow.py qa --workspace <ws>

# 7.5 导出全页预览（打包前；需要 PowerPoint + pywin32）
python scripts/export_preview.py \
  --pptx <ws>/deck/<slug>.pptx --out <ws>/preview/full --clean

# 8. 打包
python scripts/pptflow.py pack --workspace <ws>
```

`pptflow.py` 需要 `python-pptx`。检查 `deck_lint` / `deck_intake` 需要同机安装 `ppt-director` 与 `ppt-effect-studio`，或用环境变量指向它们：

```bash
python scripts/pptflow.py --help
# PPT_DIRECTOR_HOME=/path/to/ppt-director
# PPT_EFFECT_STUDIO_HOME=/path/to/ppt-effect-studio
# PPT_MASTER_HOME=/path/to/ppt-master
# PPT_STUDIO_HOME=/path/to/workspaces
```

默认找 `scripts/` 同级的兄弟目录；找不到对应检查器时，`qa` 会跳过并记 warning。机器本地路径写 `local_paths.json`（已在 `.gitignore`），不要提交。

## 工作区

```
workspaces/<slug>/
  run.json
  source.md
  source/
  brief.md
  fact-ledger.md
  storyboard.md
  asset-ledger.md
  assets/
  deck.json
  deck/<slug>.pptx
  preview/
  qa-report.md
  deliver/
```

详细字段见 `references/02-workspace.md`。

## 引擎

| engine | 用途 | 状态 |
|---|---|---|
| `native` | 内置可编辑基线引擎，6 种版式，先跑通 | 可用 |
| `ppt-master` | 复杂可编辑 PPTX，模板/原生编辑 | 手工接力 |
| `ppt-effect-studio` | 高审美页、效果模块、HTML→截图 | 手工接力 |
| `html` | 网页版/单文件 HTML | 手工接力 |

`native` 只保证结构、文字、可编辑和统一视觉；不冒充高端定制。要更强视觉，按 `references/03-engines.md` 路由到 `ppt-effect-studio` / `ppt-master`，再把成品放回 `deck/` 并跑 `qa`。

## 硬规则

1. **不伪造**：没有官方 logo 就不放，没有截图就不画，没有测过的数字不进页面。
2. **每个硬数字有 F-id**：事实账本里查不到，就删掉或改定性。
3. **可编辑优先**：整页图片只用于照片/复杂插画；文字、图表、流程必须可编辑。
4. **两个闸门**：故事板没确认、样张没确认，不铺全量。
5. **不改已发布版本**：`ppt-director` 0.2.3 是对外契约，不在原地改；新能力进 `ppt-studio`。
6. **检查不过不交付**：`qa` 有 error 就修，别把“看起来还行”当通过。
7. **预览必看**：`qa` 能查文本框重叠、越界、显式孤字、重复标签，但查不出自动换行造成的孤字、分栏视觉不平衡、压住图片；打包前仍要用 `scripts/export_preview.py` 导出 1600×900 全页 PNG，逐页看。
8. **闸门不代签**：打包前核对 `run.json.gates`；`pack` 不会替你确认用户是否签收。没有明确确认，G1/G2 保持 false。

## 设计评审

做样张前读 `DESIGN.md`，按 `references/05-design-review.md` 走：

1. 写清每页“要让读者记住什么、第一视觉是什么、最坏情况是什么”。
2. G2 只看封面 + 一张最难的内容页；用 `Before | After | Why` 记录每次视觉修改。
3. 不改版式，只换数据做压力测试：长标题 ×1.5、0/1、空字段、长英文、大数、少一项。
4. `qa` 的 design warning 逐条处理；它只是确定性检查，不是设计判断。
5. 交付前导出全页 PNG，逐页看；G1/G2 仍未签收的，不要打包冒充完成。

规则只记录用户表达过的偏好；不要把自己的审美写成 `DESIGN.md`。新规则先提议，用户点头后再写。

## 文件

- `DESIGN.md`：视觉规则（字体、版式、色彩、动效、文案、压力测试）。
- `references/01-workflow.md`：四段流程、每段输入输出、验收。
- `references/02-workspace.md`：工作区与 `run.json` 字段。
- `references/03-engines.md`：引擎选择与接力方式。
- `references/04-quality-gates.md`：lint、intake、溢出检查、打包。
- `references/05-design-review.md`：G2 与交付前的设计评审流程。
- `templates/`：brief、fact-ledger、storyboard、deck.json、asset-ledger、qa-report、design-review。
- `scripts/pptflow.py`：CLI。
- `scripts/native_engine.py`：内置渲染器。
- `scripts/qa_inspect.py`：PPTX 结构、文字溢出与版式检查。
- `scripts/export_preview.py`：PowerPoint COM 导出全页 PNG（系统 Python + pywin32）。
