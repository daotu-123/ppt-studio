# 02 · 工作区

## 目录

```
workspaces/<slug>/
  run.json                 # 状态机与产物索引
  source.md                # 归一化后的材料（人/模型读）
  source/                  # 原始文件副本 + meta.json
  brief.md                 # 受众、场合、主线、成功标准
  fact-ledger.md           # 硬数字与来源
  storyboard.md            # 页序、claim、证据、视觉锚点
  asset-ledger.md          # 素材清单与权利
  assets/                  # 实际使用的素材
  deck.json                # 机器可读的页面规格
  deck/<slug>.pptx         # 生成物
  preview/                 # 导出的预览图（可选）
  qa-report.md             # 检查报告
  deliver/                 # 交付 zip / 最终文件
```

## run.json

```json
{
  "slug": "ppt-studio-intro",
  "title": "PPT Studio 介绍",
  "version": "0.1.0",
  "created_at": "2026-12-06T23:00:00+08:00",
  "updated_at": "2026-12-06T23:00:00+08:00",
  "status": "initialized",
  "engine": "native",
  "gates": {
    "storyboard": false,
    "sample": false
  },
  "paths": {
    "source": "source.md",
    "brief": "brief.md",
    "facts": "fact-ledger.md",
    "storyboard": "storyboard.md",
    "assets": "asset-ledger.md",
    "deck_spec": "deck.json",
    "pptx": "deck/ppt-studio-intro.pptx",
    "qa": "qa-report.md",
    "deliver": "deliver"
  },
  "history": [
    {"at": "2026-12-06T23:00:00+08:00", "event": "init"}
  ]
}
```

状态顺序：

```
initialized → ingested → planned → sourced → built → checked → packed
```

`qa` 失败时状态回到 `built`，并在 `history` 里记 `qa_failed`。`pack` 只允许从 `checked` 进入。

`gates` 只记录用户签收，不记录自动检查；没有明确确认时保持 false，`pack` 不会代签。

## deck.json

兼容 `ppt-director` 的 lint 契约：

```json
{
  "meta": {
    "title": "",
    "audience": "",
    "occasion": "",
    "language": "zh-CN",
    "deliverable": "editable-pptx",
    "page_count": 6
  },
  "visual": {
    "system_id": "V11",
    "theme": "paper-editorial",
    "motion_rhythm": "waves",
    "transition": "fade 0.5"
  },
  "pages": [
    {
      "id": "P01",
      "role": "cover",
      "claim": "",
      "evidence": ["F01"],
      "anchor": "",
      "layout": "cover-split",
      "motion": "waves",
      "notes": "",
      "content": {}
    }
  ]
}
```

`content` 是本技能扩展，lint 会忽略。每页必须有 `id/role/claim/evidence/anchor/layout/motion`。

## 命名

- 工作区：小写、连字符，如 `qwen4-max-promo`。
- 素材：`A01-cover-bg.jpg`。
- 交付：`<slug>-v<version>.zip`。
- 预览：`preview/P01.png`。
