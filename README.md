# gov-doc-reformat

[![tests](https://github.com/Poy-Coder/gov-doc-reformat/actions/workflows/tests.yml/badge.svg)](https://github.com/Poy-Coder/gov-doc-reformat/actions/workflows/tests.yml) [![license](https://img.shields.io/badge/license-MIT-blue.svg)](./LICENSE)

把**已有**的 `.docx` 按《党政机关公文格式》（GB/T 9704）重排——**只改格式，不改文字**。

不是公文写作工具，也不是 PDF 转换工具。它解决一件事：别人发来的稿子格式乱七八糟，你想快速套成机关公文的样子，又怕内容被改动。

## 它做什么

- 页面：A4，上 37 / 下 35 / 左 28 / 右 26 mm
- 标题：二号方正小标宋，居中
- 正文：三号方正仿宋，首行缩进 2 字，两端对齐
- 层级：一级黑体、二级楷体、三级仿宋加粗、四级仿宋
- 行距：固定 29 磅
- 页码：页脚「— 1 —」
- 自动识别：标题 / 主送机关 / 一至四级标题 / 成文日期 / 署名 / 正文
- 显式错别字替换（可选），逐条记入报告
- 输出排版稿 + 核对报告（文字指纹、分类明细）

## 它不做什么（能力边界）

| 不做 | 说明 |
|---|---|
| 不改内容、不重写、不润色 | 文字指纹必须前后一致，否则脚本会报告不一致 |
| 不自动找错别字 | 只接受显式替换表；识别错字是模型/人的事 |
| 不推断语义层级 | 没有「一、（一）1.」标记的小标题，会被当正文；可用 `--roles` 指定段号 |
| 不重排表格 / 图片 / 文本框 | 只保留原位置，不做格式处理 |
| 不处理 Word 自动编号 | 列表样式里的编号文字识别不到 |
| 不处理文号 / 签发人 / 版记 / 附件说明 | 按正文排版 |
| 不转换 .doc / PDF / 扫描件 | 先把它们转成 .docx |

## 安装

需要 Python 3.9+：

```bash
pip install -r requirements.txt
```

### Claude Code

把整个目录放到 `.claude/skills/gov-doc-reformat/`（保证 `SKILL.md` 在该目录下），重启会话即可被识别。

### Codex CLI / 其他读 AGENTS.md 的代理

仓库根目录已带 `AGENTS.md`，代理会按里面的说明调用脚本。

### Cursor

已带 `.cursor/rules/gov-doc-reformat.mdc`，打开仓库即生效。

### 不用任何代理（纯离线）

Windows：把 docx 拖到 `scripts/reformat.bat` 上。
命令行：

```bash
python scripts/reformat.py 输入.docx
```

## 用法

```bash
python scripts/reformat.py 输入.docx [-o 输出.docx] [--fix fixes.json] [--roles "4=h1,6=h2"]
```

- `-o`：输出路径，默认 `原名-排版.docx`（**不覆盖原件**）
- `--fix`：JSON 替换表，如 `{"该事人":"当事人"}`
- `--roles`：手工指定段号角色，如 `4=h1,6=h1,8=h2`（段号从 1 开始）

输出：

- `*-排版.docx`
- `*-排版.report.md`

## 验收

打开报告，确认：

1. `文字是否一致：是`
2. 分类统计符合预期（标题 1、主送 1…）
3. 抽查标题字体、正文缩进、页脚页码

`文字是否一致：否` 时**不要交付**，先人工核对。

## 纯白板文档怎么用

如果原稿没有任何层级编号：

1. 补上「一、二、三」编号（公文本来就需要），再跑；
2. 或者用 `--roles` 指定段号。

程序不猜语义——「提高思想认识」是人眼里的标题，程序只看到一行字。

## 自定义格式（改配置，不改代码）

格式规则全部在 `profiles/*.json`：

- `profiles/gbt9704.json`：默认参考版
- `profiles/example-org.json`：示例——换成 GB2312 系字体、正文 15pt、页边距 36mm

用法：

```bash
python scripts/reformat.py 输入.docx --profile profiles/example-org.json
python scripts/reformat.py --check-profile profiles/my-unit.json   # 只校验配置
```

**给 Agent 的改配置说明**见 [`docs/customize-profile.md`](docs/customize-profile.md)：复制 → 改字段 → 校验 → 样例试跑 → 自检，全程不需要动脚本。

## 字体说明

脚本只写入字体**名称**，不分发字体文件。要正确显示，请自行安装：

- 方正小标宋 GBK
- 方正黑体 GBK
- 方正楷体 GBK
- 方正仿宋 GBK

未安装时 Word 会替换显示，但文件里记录的字体名仍然正确。**方正字体有版权，请通过正规渠道获取。**

## 设计原则

1. **内容不动**：只改格式；文字指纹核对是硬门槛
2. **原件不动**：永远输出新文件
3. **留痕**：每个段落的分类和改动都写进报告
4. **不猜**：拿不准的层级交给人指定，不自动"猜一个"

## 已知限制（欢迎 PR）

- 表格内文字不重排
- 自动编号列表识别
- 多行标题的逐行处理
- 附件说明、版记的专门排版


## 核验排版结果

排版只改格式，但"有没有改错"要单独验。用 `verify.py` 对照原件：

```bash
python scripts/verify.py 输出-排版.docx --reference 原件.docx [--profile 同一份配置]
```

它会逐项检查：正文文字、段落数量与顺序、表格内容与合并结构、页眉文字、页脚原有文字、页面与页边距、逐段字体字号行距缩进、页脚页码域。

- 通过：退出码 0，输出 `核验状态：passed`
- 不通过：退出码 1，报告里列出哪一项失败
- 前置错误：退出码 2

报告默认写 `<输出>.verify.json`，已存在时需加 `--overwrite`。

## 开发与测试

```bash
python -m unittest discover -s tests -v
```

CI 在 GitHub Actions 上运行，覆盖 Python 3.10 / 3.12。

## 兼容性

| 代理 / 环境 | 接入方式 | 状态 |
|---|---|---|
| Claude Code | 放到 `.claude/skills/gov-doc-reformat/`，读 `SKILL.md` | 已验证 |
| Codex CLI / 任意读 AGENTS.md 的代理 | 仓库根目录 `AGENTS.md` | 已提供 |
| Cursor | `.cursor/rules/gov-doc-reformat.mdc` | 已提供 |
| 任意 shell / 计划任务 | 直接跑 `python scripts/reformat.py` | 已验证 |
| 不装 Python 的场景 | 暂不支持（无独立二进制） | 未覆盖 |

## License

MIT（代码）。字体不随仓库分发。

