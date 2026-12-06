# 给 Agent 的操作说明：自定义排版格式（改配置，不改代码）

本工具的格式规则全部在 `profiles/*.json`。要让一套新格式生效，**只改配置，不改 `scripts/reformat.py`**。

## 0. 先确认

- 目标格式是"公文类"版式（有标题、层级、正文、落款）
- 用户要的是**只改格式**；内容改写不在本工具范围
- 本机已安装配置里用到的字体（只写字体名，不打包字体文件）

## 1. 复制一份配置

```bash
cp profiles/gbt9704.json profiles/<新名字>.json
```

命名用英文小写加连字符，例如 `profiles/my-unit.json`。

## 2. 只改需要的字段

配置结构（所有字段都必填，除非注明可选）：

```jsonc
{
  "schema_version": 1,
  "name": "显示名",
  "page": {
    "width_mm": 210, "height_mm": 297,
    "margin_top_mm": 37, "margin_bottom_mm": 35,
    "margin_left_mm": 28, "margin_right_mm": 26,
    "header_distance_mm": 15, "footer_distance_mm": 30
  },
  "typography": {
    "latin_font": "Times New Roman",   // 数字/英文用什么
    "line_spacing_pt": 29              // 固定行距
  },
  "roles": {
    // 每个角色：font / size_pt / bold / align / first_line_indent_pt / right_indent_pt
    // align 取值：left | center | right | justify | none
    "title":     {"font":"方正小标宋GBK","size_pt":22,"align":"center","first_line_indent_pt":0,"right_indent_pt":0},
    "addressee": {"font":"方正仿宋GBK","size_pt":16,"align":"left","first_line_indent_pt":0,"right_indent_pt":0},
    "h1":        {"font":"方正黑体GBK","size_pt":16,"align":"none","first_line_indent_pt":32,"right_indent_pt":0},
    "h2":        {"font":"方正楷体GBK","size_pt":16,"align":"none","first_line_indent_pt":32,"right_indent_pt":0},
    "h3":        {"font":"方正仿宋GBK","size_pt":16,"bold":true,"align":"none","first_line_indent_pt":32,"right_indent_pt":0},
    "h4":        {"font":"方正仿宋GBK","size_pt":16,"align":"none","first_line_indent_pt":32,"right_indent_pt":0},
    "date":      {"font":"方正仿宋GBK","size_pt":16,"align":"right","first_line_indent_pt":0,"right_indent_pt":64},
    "sign":      {"font":"方正仿宋GBK","size_pt":16,"align":"right","first_line_indent_pt":0,"right_indent_pt":64},
    "body":      {"font":"方正仿宋GBK","size_pt":16,"align":"justify","first_line_indent_pt":32,"right_indent_pt":0}
  },
  "detection": {
    // 识别规则（正则，字符串形式，反斜杠要双写）
    "h1_pattern": "^\\s*[一二三四五六七八九十百]+、",
    "h2_pattern": "^\\s*（[一二三四五六七八九十百]+）",
    "h3_pattern": "^\\s*\\d+[.．、]",
    "h4_pattern": "^\\s*（\\d+）",
    "date_pattern": "^\\s*(?:(?:\\d{4})|(?:[二〇一二三四五六七八九零]{4}))\\s*年...日\\s*$",
    "signature_pattern": "(局|委员会|办公室|公司|政府|中心|学校|学院|医院|街道|支队|大队)\\s*$",
    "title_max_len": 60,              // 标题最长字符数
    "addressee_max_len": 30,          // 主送机关最长字符数
    "addressee_scan_first_n": 6,      // 只在正文前 N 段里找主送
    "tail_scan_last_n": 3             // 只在末尾 N 段里找日期/署名
  },
  "page_number": {
    "text_template": "— {page} —",
    "font": "方正仿宋GBK",
    "size_pt": 14
  }
}
```

## 3. 校验配置

```bash
python scripts/reformat.py --check-profile profiles/my-unit.json
```

成功输出：

```json
{"profile": "profiles/my-unit.json", "valid": true}
```

失败返回退出码 **2**，stderr 会列出缺哪个字段或哪个正则不合法。**校验不过，不要继续跑文档。**

## 4. 用样例试跑

```bash
python scripts/reformat.py examples/input-sample.docx --profile profiles/my-unit.json -o /tmp/test.docx
```

看两样：

1. stdout 里 `text_unchanged` 必须为 `true`
2. 打开 `/tmp/test.report.md`，看 `分类统计` 是否符合预期（标题 1、主送 1……）

## 5. 改完自检（必做）

- 字体名和本机实际安装的一致（Windows 字体名区分全角/半角，如 `仿宋_GB2312` vs `仿宋`）
- 字号是**磅值**，不是"三号"这类中文号数
- `first_line_indent_pt` 是磅值：三号字缩进 2 字 = 32pt；四号字 = 28pt
- 改识别规则前，拿 3 份真实文档验证：不会把正文误判成标题、不会漏掉主送

## 6. 禁止事项

- **不要改 `scripts/reformat.py` 来实现新格式**——格式差异都应在 profile 里
- **不要把字体文件提交进仓库**（方正字体有版权）
- **不要为了让结果"看起来对"而修改原文**
- 不要删 `schema_version`

## 7. 回滚

配置是独立文件，删掉或改回原文件即可；脚本和默认配置不受影响。

## 8. 退出码约定

| 码 | 含义 |
|---|---|
| 0 | 成功（报告里 `text_unchanged` 仍需检查） |
| 1 | 运行时错误（文件损坏、写入失败等） |
| 2 | 配置校验失败 / 输入文件不存在 / 输出文件已存在 |
