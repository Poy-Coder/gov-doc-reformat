# -*- coding: utf-8 -*-
"""
核验排版结果：文字/表格/页眉页脚是否与原件一致，版式是否符合配置。
用法：
  python verify.py 排版后.docx --reference 原件.docx [--profile profiles/gbt9704.json]
                    [--report 报告.json] [--overwrite] [--fix fixes.json]
退出码：0 通过；1 不通过；2 前置条件错误（文件不存在、报告已存在等）。
"""
import argparse, hashlib, json, os, re, sys, tempfile
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    sys.stderr.reconfigure(encoding='utf-8', errors='replace')
except Exception:
    pass

from docx import Document
from docx.enum.text import WD_LINE_SPACING
from docx.oxml.ns import qn

sys.path.insert(0, str(Path(__file__).resolve().parent))
from reformat import load_profile, classify, ALIGN  # noqa: E402

TOL_MM = 1.0


def text_hash(items):
    return hashlib.sha256("\n".join(items).encode("utf-8")).hexdigest()[:16]


def para_texts(doc):
    return [p.text for p in doc.paragraphs]


def table_signature(tbl):
    sig = []
    for row in tbl.rows:
        cells = []
        for c in row.cells:
            tcPr = c._tc.tcPr
            span = 1
            vmerge = None
            if tcPr is not None:
                gs = tcPr.find(qn('w:gridSpan'))
                if gs is not None:
                    span = int(gs.get(qn('w:val')))
                vm = tcPr.find(qn('w:vMerge'))
                if vm is not None:
                    vmerge = vm.get(qn('w:val')) or 'continue'
            cells.append((c.text, span, vmerge))
        sig.append(tuple(cells))
    return tuple(sig)


def section_texts(doc):
    out = []
    for sec in doc.sections:
        h = "\n".join(p.text for p in sec.header.paragraphs)
        f = "\n".join(p.text for p in sec.footer.paragraphs)
        out.append((h, f))
    return out


def check(name, passed, evidence=""):
    return {"name": name, "passed": bool(passed), "evidence": evidence}


def has_page_field(sec):
    xml = sec.footer._element.xml
    return "PAGE" in xml


def verify(formatted_path, reference_path, profile_path, fix_map=None):
    fmt = Document(str(formatted_path))
    ref = Document(str(reference_path))
    profile = load_profile(profile_path) if profile_path else load_profile(
        Path(__file__).resolve().parent.parent / "profiles" / "gbt9704.json")
    checks = []

    # 1. 正文文字
    ref_paras = para_texts(ref)
    if fix_map:
        ref_paras = [apply_fixes(t, fix_map) for t in ref_paras]
    fmt_paras = para_texts(fmt)
    checks.append(check("正文文字一致", ref_paras == fmt_paras,
                        f"reference={text_hash(ref_paras)}, formatted={text_hash(fmt_paras)}"))
    checks.append(check("段落数量与顺序", len(ref_paras) == len(fmt_paras),
                        f"{len(ref_paras)} vs {len(fmt_paras)}"))

    # 2. 表格结构
    ref_tables = [table_signature(t) for t in ref.tables]
    fmt_tables = [table_signature(t) for t in fmt.tables]
    checks.append(check("表格数量", len(ref_tables) == len(fmt_tables),
                        f"{len(ref_tables)} vs {len(fmt_tables)}"))
    checks.append(check("表格内容与合并结构", ref_tables == fmt_tables,
                        "逐表逐单元格比较"))

    # 3. 页眉页脚（页脚允许追加页码）
    ref_hf = section_texts(ref); fmt_hf = section_texts(fmt)
    header_ok = [h for h, _ in ref_hf] == [h for h, _ in fmt_hf]
    footer_ok = all((rf.strip() == "") or (rf.strip() in ff)
                    for _, rf in ref_hf for _, ff in fmt_hf) if len(ref_hf) == len(fmt_hf) else False
    checks.append(check("页眉文字一致", header_ok, "逐 section 比较"))
    checks.append(check("页脚原有文字保留", footer_ok, "允许追加页码"))

    # 4. 页面
    sec = fmt.sections[0]
    p = profile["page"]
    page_ok = (abs(sec.top_margin.mm - p["margin_top_mm"]) <= TOL_MM and
               abs(sec.bottom_margin.mm - p["margin_bottom_mm"]) <= TOL_MM and
               abs(sec.left_margin.mm - p["margin_left_mm"]) <= TOL_MM and
               abs(sec.right_margin.mm - p["margin_right_mm"]) <= TOL_MM and
               abs(sec.page_width.mm - p.get("width_mm", 210)) <= TOL_MM and
               abs(sec.page_height.mm - p.get("height_mm", 297)) <= TOL_MM)
    checks.append(check("页面与页边距", page_ok,
                        f"{sec.top_margin.mm:.0f}/{sec.bottom_margin.mm:.0f}/"
                        f"{sec.left_margin.mm:.0f}/{sec.right_margin.mm:.0f}mm"))

    # 5. 逐段版式
    roles = classify(fmt.paragraphs, profile["detection"])
    bad = []
    checked = 0
    for i, role in roles:
        if role == "empty":
            continue
        spec = profile["roles"][role]
        para = fmt.paragraphs[i]
        if para.paragraph_format.line_spacing is not None:
            ls = para.paragraph_format.line_spacing
            ls_pt = ls.pt if hasattr(ls, "pt") else ls
            if abs(ls_pt - profile["typography"]["line_spacing_pt"]) > 0.5:
                bad.append(f"段{i+1} 行距={ls_pt}")
        if spec.get("align") and spec["align"] != "none":
            if para.alignment != ALIGN[spec["align"]]:
                bad.append(f"段{i+1} 对齐={para.alignment}")
        ind = para.paragraph_format.first_line_indent
        if ind is not None and abs(ind.pt - spec.get("first_line_indent_pt", 0)) > 0.5:
            bad.append(f"段{i+1} 首行缩进={ind.pt}")
        for r in para.runs:
            if not r.text.strip():
                continue
            checked += 1
            rPr = r._element.rPr
            ea = rPr.rFonts.get(qn('w:eastAsia')) if rPr is not None and rPr.rFonts is not None else None
            if ea != spec["font"]:
                bad.append(f"段{i+1} 字体={ea}")
                break
            if r.font.size is None or abs(r.font.size.pt - spec["size_pt"]) > 0.1:
                bad.append(f"段{i+1} 字号={r.font.size.pt if r.font.size else None}")
                break
    checks.append(check("逐段字体字号行距缩进", len(bad) == 0,
                        "全部通过" if not bad else "；".join(bad[:8])))
    checks.append(check("检查覆盖", checked > 0, f"检查了 {checked} 个 run"))

    # 6. 页码
    checks.append(check("页脚页码域", has_page_field(sec), "footer 含 PAGE 字段"))

    status = "passed" if all(c["passed"] for c in checks) else "failed"
    return {"schema_version": 1, "status": status,
            "formatted": str(formatted_path), "reference": str(reference_path),
            "profile": profile.get("name"), "checks": checks}


def apply_fixes(text, fix_map):
    for a, b in fix_map.items():
        text = text.replace(a, b)
    return text


def atomic_write_json(path, data):
    path = Path(path)
    fd, tmp = tempfile.mkstemp(dir=str(path.parent), prefix=".verify-", suffix=".json")
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)


def main():
    ap = argparse.ArgumentParser(description="核验排版结果")
    ap.add_argument("formatted")
    ap.add_argument("--reference", required=True, help="原始 docx")
    ap.add_argument("--profile", default=None, help="排版时用的同一份配置")
    ap.add_argument("--report", default=None)
    ap.add_argument("--overwrite", action="store_true")
    ap.add_argument("--fix", default=None, help="排版时用过的替换表")
    args = ap.parse_args()

    f = Path(args.formatted); r = Path(args.reference)
    if not f.exists():
        print(f"找不到排版后文件：{f}", file=sys.stderr); sys.exit(2)
    if not r.exists():
        print(f"找不到原始文件：{r}", file=sys.stderr); sys.exit(2)

    report_path = Path(args.report) if args.report else f.with_suffix(f.suffix + ".verify.json")
    if report_path.exists() and not args.overwrite:
        print(f"核验报告已存在：{report_path}（加 --overwrite 覆盖）", file=sys.stderr); sys.exit(2)

    fixes = {}
    if args.fix:
        fp = Path(args.fix)
        if not fp.exists():
            print(f"找不到替换表：{fp}", file=sys.stderr); sys.exit(2)
        fixes = json.loads(fp.read_text(encoding="utf-8"))

    try:
        report = verify(f, r, args.profile, fixes)
    except Exception as e:
        report = {"schema_version": 1, "status": "failed", "error": str(e), "checks": []}

    atomic_write_json(report_path, report)
    print(f"核验状态：{report['status']}")
    for c in report.get("checks", []):
        print(f"{'通过' if c['passed'] else '失败'}：{c['name']}  {c['evidence']}")
    print(f"报告：{report_path}")
    sys.exit(0 if report["status"] == "passed" else 1)


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as e:
        print(f"错误：{e}", file=sys.stderr)
        sys.exit(1)
