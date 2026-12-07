# 03 · 引擎

## 路由

| 场景 | 引擎 | 产出 |
|---|---|---|
| 先跑通、结构清楚、可编辑 | `native` | 6 版式可编辑 PPTX |
| 复杂版式、模板、原生 PPTX 编辑 | `ppt-master` | 可编辑 PPTX |
| 高审美页、效果模块、视觉 QA | `ppt-effect-studio` | 图片页或效果增强 |
| 网页版、单文件演示 | `html-ppt` / `guizang` / `dashi` | HTML |

## native

内置基线引擎，支持 6 种版式：

### 版式硬规则

- 所有元素落在同一网格：数字、标题、正文、分隔线共用列基线，不要每个元素各写一套 x。
- 底注/页码放固定底部带（约 y=6.9–7.2），不要放在内容行可能到达的 y=6.5；行数多时先让底注移位或删注。
- 标题框高度按实际行数算，不预留 2.7in 空框；否则标题与副标题之间会出现 200px 以上的空洞。
- 文案改短优先于缩字号；一行只剩一个标点是排版错误，不是“留白”。
- 顶部 `doc_label` 不要与 `eyebrow` 重复同一串字；重复会被读成噪点。内部页用 `DECK / SYSTEM`、`DECK / PIPELINE` 等，封面用 `DECK / PPT-STUDIO`。
- `closing` 的 chips 用动态等宽：`w = min(3.6, (11.8 - gap*(n-1))/n)`；只有 3 个就不要按 4 列网格留空位。
- `architecture-cols` 三列同宽、同基线；列宽不足时先缩文案，正文 11pt，别压到下一列。
- 改完必须重渲染看全页；`qa_inspect` 只估算文字溢出，不检查形状压叠。

| layout | 用途 |
|---|---|
| `cover-split` | 封面：左标题，右深色参数面板 |
| `statement-rows` | 转折页：一句主张 + 三行能力 |
| `architecture-cols` | 架构/分层：三列卡片 |
| `flow-steps` | 流程：五步横向 |
| `compare-two` | 对比：左右两栏大数字 |
| `closing` | 收尾：一句结论 + 3–4 个标签 |

`content` 字段：

```json
{
  "eyebrow": "PPT STUDIO / 0.1",
  "title": "两行标题\n用换行",
  "subtitle": "一句副标题",
  "meta": "2026.12 / v0.1",
  "metrics": [{"value": "4", "label": "阶段"}],
  "rows": [{"num": "01", "title": "理解", "body": "..."}],
  "columns": [{"tag": "DIRECTOR", "title": "质量与路由", "body": "..."}],
  "steps": [{"num": "01", "title": "init", "body": "..."}],
  "left": {"value": "1", "label": "次生成"},
  "right": {"value": "4", "label": "段流水线"},
  "note": "底部注",
  "chips": ["可编辑", "有证据", "过检查"]
}
```

## ppt-master 接力

1. 在 `deck.json` 的 `visual.system_id` 写 `external:ppt-master` 或保留 V11。
2. 用 `ppt-master` 的 Plan→Do→Check→Act 生成/编辑 PPTX。
3. 成品覆盖 `deck/<slug>.pptx`。
4. 回来跑 `pptflow qa`，不要绕过检查。
5. 在 `run.json.history` 记 `engine_handoff: ppt-master`。

## ppt-effect-studio 接力

1. 先确认哪些页需要“效果”，不要整册都上动效。
2. 用 `deck_intake.py` 拆现有 PPTX，选效果模块。
3. 产出图片页或增强页，放回 `deck/`。
4. 图片页超过 30% 时，在 QA 报告里标明“可编辑性下降”。

## 禁止

- 不把 `native` 的基线版式冒充高端定制。
- 不在 `ppt-director` 公开仓库里塞生产引擎；它只做导演。
- 不用网络图片代替事实图；下载前先说明来源/大小/用途并等批准。
