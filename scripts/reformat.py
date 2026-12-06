# -*- coding: utf-8 -*-
"""
按格式配置（profile）给现有 .docx 重排。只改格式，不改文字。
用法：
  python reformat.py 输入.docx [--profile profiles/gbt9704.json] [-o 输出.docx]
                     [--fix fixes.json] [--roles "4=h1,6=h2"]
  python reformat.py --check-profile profiles/my.json
"""
import argparse, hashlib, json, re, sys
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    sys.stderr.reconfigure(encoding='utf-8', errors='replace')
except Exception:
    pass

from docx import Document
from docx.shared import Pt, Mm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

HERE = Path(__file__).resolve().parent
DEFAULT_PROFILE = HERE.parent / "profiles" / "gbt9704.json"

ALIGN = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    "none": None,
}

REQUIRED_ROLES = ["title", "addressee", "h1", "h2", "h3", "h4", "date", "sign", "body"]


# ---------------- profile ----------------
def load_profile(path):
    p = Path(path)
    if not p.exists():
        raise ValueError(f"找不到格式配置：{p}")
    try:
        data = json.loads(p.read_text(encoding="utf-8"))
    except json.JSONDecodeError as e:
        raise ValueError(f"格式配置不是合法 JSON：{p}（{e}）")
    validate_profile(data, p)
    return data


def validate_profile(data, path="<profile>"):
    errs = []
    for k in ("page", "typography", "roles", "detection"):
        if k not in data:
            errs.append(f"缺少顶层字段：{k}")
    if errs:
        raise ValueError("配置校验失败：\n- " + "\n- ".join(errs))

    for k in ("margin_top_mm", "margin_bottom_mm", "margin_left_mm", "margin_right_mm"):
        if k not in data["page"]:
            errs.append(f"page 缺少：{k}")
    if "line_spacing_pt" not in data["typography"]:
        errs.append("typography 缺少：line_spacing_pt")
    if "latin_font" not in data["typography"]:
        errs.append("typography 缺少：latin_font")

    for role in REQUIRED_ROLES:
        spec = data["roles"].get(role)
        if not spec:
            errs.append(f"roles 缺少：{role}")
            continue
        for k in ("font", "size_pt"):
            if k not in spec:
                errs.append(f"roles.{role} 缺少：{k}")
        if "align" in spec and spec["align"] not in ALIGN:
            errs.append(f"roles.{role}.align 取值非法：{spec['align']}")

    for k in ("h1_pattern", "h2_pattern", "h3_pattern", "h4_pattern", "date_pattern"):
        if k not in data["detection"]:
            errs.append(f"detection 缺少：{k}")
            continue
        try:
            re.compile(data["detection"][k])
        except re.error as e:
            errs.append(f"detection.{k} 不是合法正则：{e}")

    if errs:
        raise ValueError(f"配置校验失败（{path}）：\n- " + "\n- ".join(errs))
    return True


# ---------------- docx helpers ----------------
def fingerprint(doc):
    texts = [p.text for p in doc.paragraphs]
    joined = "\n".join(texts)
    return hashlib.sha256(joined.encode("utf-8")).hexdigest(), joined


def set_run(run, cn, size, bold=False, latin="Times New Roman"):
    run.font.size = Pt(size)
    run.font.bold = bold
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn('w:eastAsia'), cn)
    rFonts.set(qn('w:ascii'), latin)
    rFonts.set(qn('w:hAnsi'), latin)
    rFonts.set(qn('w:cs'), latin)


def fmt_para(p, spec, line_pt, latin):
    pf = p.paragraph_format
    align = spec.get("align")
    if align and align != "none":
        p.alignment = ALIGN[align]
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(line_pt)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.first_line_indent = Pt(spec.get("first_line_indent_pt", 0))
    pf.right_indent = Pt(spec.get("right_indent_pt", 0))
    for r in p.runs:
        set_run(r, spec["font"], spec["size_pt"], bool(spec.get("bold", False)), latin)


def add_page_number_footer(doc, cfg, line_pt, latin):
    sec = doc.sections[0]
    footer = sec.footer
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for r in list(p.runs):
        r._element.getparent().remove(r._element)

    tpl = cfg.get("text_template", "— {page} —")
    before, _, after = tpl.partition("{page}")
    font, size = cfg.get("font", "方正仿宋GBK"), cfg.get("size_pt", 14)

    def _text(t):
        r = p.add_run(t)
        set_run(r, font, size, latin=latin)

    _text(before)
    r = p.add_run()
    f1 = OxmlElement('w:fldChar'); f1.set(qn('w:fldCharType'), 'begin')
    it = OxmlElement('w:instrText'); it.set(qn('xml:space'), 'preserve'); it.text = ' PAGE '
    f2 = OxmlElement('w:fldChar'); f2.set(qn('w:fldCharType'), 'end')
    r._r.append(f1); r._r.append(it); r._r.append(f2)
    set_run(r, font, size, latin=latin)
    _text(after)


# ---------------- classify ----------------
def classify(paragraphs, det):
    h1 = re.compile(det["h1_pattern"]); h2 = re.compile(det["h2_pattern"])
    h3 = re.compile(det["h3_pattern"]); h4 = re.compile(det["h4_pattern"])
    date = re.compile(det["date_pattern"])
    sign = re.compile(det.get("signature_pattern", r"(局|委员会|办公室|公司|政府|中心|学校|学院|医院|街道|支队|大队)\s*$"))
    title_max = det.get("title_max_len", 60)
    addr_max = det.get("addressee_max_len", 30)
    addr_scan = det.get("addressee_scan_first_n", 6)
    tail_n = det.get("tail_scan_last_n", 3)

    nonempty = [i for i, p in enumerate(paragraphs) if p.text.strip()]
    title_idx = nonempty[0] if nonempty else None
    tail = set(nonempty[-tail_n:]) if nonempty else set()

    roles = []
    for i, p in enumerate(paragraphs):
        t = p.text.strip()
        if not t:
            roles.append((i, "empty")); continue
        if i == title_idx and len(t) <= title_max and not h1.match(t) and not h3.match(t) and not t.endswith("。"):
            roles.append((i, "title")); continue
        if h4.match(t): roles.append((i, "h4")); continue
        if h3.match(t): roles.append((i, "h3")); continue
        if h2.match(t): roles.append((i, "h2")); continue
        if h1.match(t): roles.append((i, "h1")); continue
        if date.match(t): roles.append((i, "date")); continue
        if i in nonempty[:addr_scan] and len(t) <= addr_max and t.endswith("：") and not h1.match(t) and not h2.match(t):
            roles.append((i, "addressee")); continue
        if i in tail and len(t) <= 20 and sign.search(t) and not t.endswith("。"):
            roles.append((i, "sign")); continue
        roles.append((i, "body"))
    return roles


def apply(doc, roles, profile, fix_map=None):
    line_pt = profile["typography"]["line_spacing_pt"]
    latin = profile["typography"]["latin_font"]
    log = []
    for i, role in roles:
        p = doc.paragraphs[i]
        t = p.text
        if role == "empty":
            continue
        if fix_map:
            new = t
            for a, b in fix_map.items():
                new = new.replace(a, b)
            if new != t:
                if len(p.runs) == 1:
                    p.runs[0].text = new
                    log.append((i, role, "typo", f"{t[:20]} → {new[:20]}"))
                    t = new
                else:
                    log.append((i, role, "typo-skipped", f"跨 run，未替换：{a}"))
        fmt_para(p, profile["roles"][role], line_pt, latin)
        log.append((i, role, "styled", t[:24]))
    return log


def main():
    ap = argparse.ArgumentParser(description="按格式配置给现有 .docx 重排（只改格式，不改文字）")
    ap.add_argument("input", nargs="?")
    ap.add_argument("-o", "--output")
    ap.add_argument("--profile", default=str(DEFAULT_PROFILE), help="格式配置 JSON，默认 profiles/gbt9704.json")
    ap.add_argument("--fix", help="JSON 文件：{\"错\":\"对\"}")
    ap.add_argument("--roles", help="手工指定角色，如 4=h1,6=h2（段号从1开始）")
    ap.add_argument("--check-profile", metavar="PROFILE", help="只校验配置，不处理文档")
    args = ap.parse_args()

    if args.check_profile:
        try:
            load_profile(args.check_profile)
            print(json.dumps({"profile": args.check_profile, "valid": True}, ensure_ascii=False))
            return
        except ValueError as e:
            print(str(e), file=sys.stderr)
            sys.exit(2)

    if not args.input:
        ap.error("缺少输入文件")

    src = Path(args.input)
    if not src.exists():
        print(f"找不到输入文件：{src}", file=sys.stderr)
        sys.exit(2)
    try:
        profile = load_profile(args.profile)
    except ValueError as e:
        print(str(e), file=sys.stderr)
        sys.exit(2)

    out = Path(args.output) if args.output else src.with_name(src.stem + "-排版.docx")
    if out.exists():
        print(f"输出文件已存在：{out}。请换一个 -o 或先删除。", file=sys.stderr)
        sys.exit(2)

    fixes = {}
    if args.fix:
        fp = Path(args.fix)
        if not fp.exists():
            sys.exit(f"找不到替换表：{fp}")
        fixes = json.loads(fp.read_text(encoding="utf-8"))

    try:
        doc = Document(str(src))
    except Exception as e:
        sys.exit(f"无法打开文档（可能已损坏或不是 .docx）：{src}（{e}）")

    before_hash, before_text = fingerprint(doc)

    page = profile["page"]
    sec = doc.sections[0]
    sec.top_margin, sec.bottom_margin = Mm(page["margin_top_mm"]), Mm(page["margin_bottom_mm"])
    sec.left_margin, sec.right_margin = Mm(page["margin_left_mm"]), Mm(page["margin_right_mm"])
    if "header_distance_mm" in page: sec.header_distance = Mm(page["header_distance_mm"])
    if "footer_distance_mm" in page: sec.footer_distance = Mm(page["footer_distance_mm"])
    if "width_mm" in page and "height_mm" in page:
        sec.page_width, sec.page_height = Mm(page["width_mm"]), Mm(page["height_mm"])

    roles = classify(doc.paragraphs, profile["detection"])
    if args.roles:
        override = {}
        for item in args.roles.split(","):
            k, v = item.split("=")
            override[int(k) - 1] = v.strip()
        roles = [(i, override.get(i, role)) for i, role in roles]

    log = apply(doc, roles, profile, fixes)
    add_page_number_footer(doc, profile.get("page_number", {}), profile["typography"]["line_spacing_pt"], profile["typography"]["latin_font"])

    after_hash, after_text = fingerprint(doc)
    expected = before_text
    for a, b in fixes.items():
        expected = expected.replace(a, b)
    text_ok = (after_text == expected)

    doc.save(str(out))

    counts = {}
    for _, role, kind, _ in log:
        if kind == "styled":
            counts[role] = counts.get(role, 0) + 1

    rep = out.with_suffix(".report.md")
    lines = [f"# 排版报告：{src.name}", "", f"- 输出：{out.name}",
             f"- 格式配置：{profile.get('name', args.profile)}",
             f"- 文字指纹（前）：{before_hash[:16]}", f"- 文字指纹（后）：{after_hash[:16]}",
             f"- 文字是否一致：{'是' if text_ok else '否（有替换或异常）'}", "",
             "## 分类统计", ""]
    for k, v in sorted(counts.items()):
        lines.append(f"- {k}: {v}")
    lines += ["", "## 明细", ""]
    for i, role, kind, note in log:
        lines.append(f"- 段 {i+1} [{role}/{kind}] {note}")
    if not text_ok:
        lines += ["", "⚠️ 文字内容发生变化，请人工核对！"]
    rep.write_text("\n".join(lines), encoding="utf-8")

    print(json.dumps({"output": str(out), "report": str(rep), "profile": profile.get("name"),
                      "text_unchanged": text_ok, "counts": counts}, ensure_ascii=False))


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as e:
        print(f"错误：{e}", file=sys.stderr)
        sys.exit(1)
