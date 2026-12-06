# AGENTS.md — gov-doc-reformat

本仓库提供一个把现有 `.docx` 按 GB/T 9704 重排的命令行工具。任何能执行 shell 的代理都可以直接调用，不依赖特定平台。

## 何时使用

用户要求：
- 给现有 Word 文档重排为机关公文格式
- 只改格式、不改内容
- 修错别字（必须由用户给出替换对）

不要用于：从零撰写公文、PDF/扫描件转换、内容改写。

## 调用方式

```bash
pip install -r requirements.txt
python scripts/reformat.py <输入.docx> [-o <输出.docx>] [--fix <fixes.json>] [--roles "4=h1,6=h2"]
```

脚本向 stdout 输出一行 JSON：

```json
{"output":"...","report":"...","text_unchanged":true,"counts":{...}}
```

## 自定义格式

格式规则在 `profiles/*.json`。用户要换一套版式时：

1. 复制 `profiles/gbt9704.json` 为新文件
2. 只改配置字段（字体名、字号、页边距、识别正则），**不要改脚本**
3. 先 `python scripts/reformat.py --check-profile <新配置>`，退出码 0 才继续
4. 用样例跑一遍，确认 `text_unchanged` 为 `true`

完整字段说明与步骤见 `docs/customize-profile.md`。

## 交付前核验

```bash
python scripts/verify.py <输出.docx> --reference <原件.docx> [--profile <同一份配置>]
```

- 退出码 0：通过，可交付
- 退出码 1：有不一致，禁止交付并说明
- 退出码 2：前置条件错误

## 必须遵守

1. **`text_unchanged` 必须为 `true`** 才能把结果交给用户；为 `false` 时停止并说明。
2. **不要覆盖原文件**；始终写新文件（默认 `原名-排版.docx`）。
3. **错别字只能用用户给出的替换表**，不要自行猜测或改写。
4. 交付时把 `.report.md` 一并给用户。
5. 纯白板文档（无「一、（一）」标记）无法自动分层：提示用户补编号，或让用户给出段号后用 `--roles`。

## 能力边界

- 不处理表格、图片、文本框
- 不识别 Word 自动编号
- 不处理文号、签发人、版记、附件说明
- 需要本机安装方正小标宋/黑体/楷体/仿宋 GBK 才能正确显示（仓库不分发字体）
