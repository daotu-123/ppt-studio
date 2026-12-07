# 04 · 质量闸门

## 自动检查

### deck_lint

```bash
python <ppt-director>/scripts/deck_lint.py \
  <ws>/deck.json --facts <ws>/fact-ledger.md \
  --storyboard <ws>/storyboard.md --json <ws>/lint.json
```

查：meta 完整、页数一致、每页 claim/anchor/layout/motion、evidence 是 F-id 且在账本、含数字必须有证据、动效与主节奏不冲突、相邻页版式不重复。

### deck_intake

```bash
python <ppt-effect-studio>/scripts/deck_intake.py \
  <ws>/deck/<slug>.pptx --json <ws>/intake.json --summary
```

查：页数、形状、文本、占位词、动画波次。`--scan-placeholders` 有命中时退出码 1。

### qa_inspect

`pptflow qa` 内置：

- 页数与 `deck.json` 一致。
- 每页至少有文字或图片。
- 文本估算溢出：按字号、框宽、行距估行数，超出框高记 warning。
- 图片无法读取/格式不支持记 warning。
- 版式设计（warning）：文本框互相重叠、文字框越出页面、显式换行后只剩标点、`word_wrap=False` 横向裁切、`eyebrow`/`doc_label`/`kicker` 重复。
- 重复标题记 warning。

版式检查是确定性的，不是渲染：它只能看 PowerPoint 文件里的框和显式换行。自动换行后孤字、图片压字、视觉不平衡仍要导出 PNG 人眼确认。

### qa 汇总

`pptflow qa` 解析 `<ws>/lint.json` 的 `errors` / `warnings`，不要取 `deck_lint` stdout 的最后一行当摘要。正常退出时，stdout 末尾常常只是 `report: .../lint.json`；拿它当 warning 会把「页数不足建议」等真实警告吞掉。退出码 0 不代表 warnings 为空。

## 渲染检查（打包前必须）

`qa_inspect` 能查文本框重叠、越界、显式孤字、重复标签，但仍查不出：

- 自动换行后行末只剩一个标点（PowerPoint 自己换的行，文件里没有记录）；
- 分栏视觉不平衡、卡片内文字压住图片；
- 字体替换、字重不对、颜色对比不够。

用 `scripts/export_preview.py` 导出 1600×900 PNG，逐页看：

```bash
python scripts/export_preview.py \
  --pptx <ws>/deck/<slug>.pptx --out <ws>/preview/full --clean
```

中文路径通常可直接导出；只有 COM 报路径错误时才复制到纯 ASCII 临时目录。全页图放进 `preview/full/`，`pack` 会递归收进 zip。

## 人眼检查

按顺序看五页：

1. 封面：3 秒内知道主题和受众。
2. 目录/转折：知道主线怎么走。
3. 数据页：数字是第一视觉，不是装饰。
4. 架构/流程：不看讲稿也能读懂关系。
5. 收尾：一句话能记住，且不重复封面。

## 判定

- **error**：必须修。结构缺字段、证据缺失、页数不符、图片坏、PPTX 打不开。
- **warning**：逐条决定。溢出、空页、重复版式、图片页比例、占位词。
- **页数建议**：`deck_lint` 的 10–14 页只是建议，不是 error；6–9 页的 pilot 或单点介绍可接受，在 `qa-report.md` 写清理由。
- **pass**：无 error；warning 已在 `qa-report.md` 记录处理方式。

## 闸门签收

`pack` 不会替你确认 G1/G2。打包前核对 `run.json.gates`：

- `storyboard` = 用户确认了页序与主线；
- `sample` = 用户确认了封面 + 一张内容页的视觉。

内部 QA 通过、模型自己觉得好看、用户说「继续」都不等于签收。没有明确确认就保持 false，并在交付说明里写明；不要为了让包看起来完整而改 true。

## 打包

`pptflow pack` 只从 `checked` 状态进入，包含：

```
<slug>-v0.1.zip
  deck/<slug>.pptx
  brief.md
  fact-ledger.md
  storyboard.md
  asset-ledger.md
  deck.json
  qa-report.md
  run.json
  preview/ (可选；全页 PNG 放 preview/full/，pack 递归收集)
```

zip 生成后校验：

```bash
python -c "import zipfile; z=zipfile.ZipFile(r'...'); print(z.testzip()); print(len(z.namelist()))"
```

打包后核对：

- zip 内 `run.json.status == "packed"`，不是 `checked`；
- zip 内 `run.json.gates` 与用户签收一致；
- 外层 `run.json.deliver.sha256` 等于实际 sha256。

`pack` 实现必须在写 zip 之前把 status 写成 packed，并把 `deliver` 从 zip 内副本移除；sha256 只能在 zip 完成后计算并回写外层 `run.json`。否则 zip 里会保留旧状态或旧 hash。
