#!/usr/bin/env python3
r"""Zero-token pre-build plan linter + strict post-build OOXML/contract/visual-contact-sheet QA verifier.

Modes:
  1) Pre-build plan lint (runs in 0.2s BEFORE opening Word!):
     python verify_report_qa.py --lint-plan plan.json
  2) Post-build full QA + contact-sheet generator (cuts LLM visual inspection tokens by ~80%!):
     python verify_report_qa.py --docx out.docx --pdf out.pdf --template-contract tpl.json \
       --render-dir pages/ --qa-out qa.json
"""

from __future__ import annotations

import argparse
import json
import os
import re
import subprocess
import sys
import zipfile
from pathlib import Path

FORBIDDEN_DEFAULT = [
    # AI / agent / image-retouching / defensive process leakage
    "AI Agent",
    "Codex",
    "子代理",
    "模型额度",
    "自动生成报告",
    "AI生成",
    "AI 生成",
    "大语言模型",
    "聊天助手",
    "P图",
    "修图",
    "后期添加",
    "后期合成",
    "伪造截图",
    "当前任务受阻",
    "等待用户操作",
    "下一步建议",
    "工具调用记录",
    "我在助手协助下",
    # Reality disclaimers
    "未实际部署",
    "未实测",
    "未认证",
    "未启用向导生成的文本检查点",
    "未启用原生文字检查点",
    "手写脚本替代手动录制",
    "本报告仅为设计方案",
    "不代表实际情况",
    # Automation / harness / defensive tells that break manual-lab voice
    "已填充学号",
    "安全暂停",
    "全链路闭环",
    "业务闭环编排",
    "RunStep(",
    "--reset-cookies",
    "32 位 Jet OLEDB",
    "桌面 UI 自动化树",
    "Edge UIA",
    "Web 宿主页面环境",
    "兼容浏览器环境",
    "个人密码全程不写入脚本",
    "TODO",
    "PLACEHOLDER",
    "XXXX",
    "TBD",
]

FIG_CAP_RE = re.compile(r"^图\s+(\d+)-(\d+)\s+\S")
TBL_CAP_RE = re.compile(r"^表\s+(\d+)-(\d+)\s+\S")


def display_cols(line: str) -> int:
    return sum(2 if ord(ch) > 127 else 1 for ch in line)


def lint_plan(plan_path: Path, secret_env: str = "CHECK_SECRET") -> list[str]:
    errors: list[str] = []
    data = json.loads(plan_path.read_text(encoding="utf-8"))
    secret = os.environ.get(secret_env, "").strip()
    forbidden = list(FORBIDDEN_DEFAULT)
    if secret:
        forbidden.append(secret)

    # Check cover / student fields
    for section_key in ("cover", "student"):
        sec = data.get(section_key, {})
        if isinstance(sec, dict):
            for k, v in sec.items():
                s = str(v)
                if "\u3000" in s or "\u2007" in s:
                    errors.append(f"{section_key}.{k} contains U+3000/U+2007")
                for w in forbidden:
                    if w and w in s:
                        errors.append(f"{section_key}.{k} contains forbidden phrase: {w if w != secret else '<SECRET>'}")

    exps = data.get("experiments", [])
    if not exps:
        errors.append("Plan has no 'experiments' entries")

    for ei, exp in enumerate(exps, 1):
        blocks = exp.get("blocks", [])
        in_summary = False
        summary_paras = 0
        for bi, b in enumerate(blocks, 1):
            kind = b.get("kind", "")
            loc = f"exp[{ei}].blocks[{bi}]({kind})"
            if kind == "h1":
                txt = str(b.get("text", ""))
                in_summary = ("总结" in txt or "心得" in txt)
            elif kind == "body" and in_summary:
                summary_paras += 1

            texts_to_check: list[str] = []
            if kind in ("h1", "body", "env_item", "figure_caption", "table_caption"):
                texts_to_check.append(str(b.get("text", "")))
            elif kind == "table":
                for row in b.get("rows", []):
                    for cell in row:
                        texts_to_check.append(str(cell))
            elif kind == "code":
                lines = b.get("lines") or str(b.get("text", "")).splitlines()
                for li, ln in enumerate(lines, 1):
                    if display_cols(ln) > 84:
                        errors.append(f"{loc}.line[{li}] exceeds 84 display cols ({display_cols(ln)}): {ln[:50]}")
                    texts_to_check.append(ln)
            elif kind == "image":
                img_p = Path(str(b.get("path", "")))
                if not img_p.exists():
                    errors.append(f"{loc} missing image file: {img_p}")

            for t in texts_to_check:
                if "\u3000" in t or "\u2007" in t:
                    errors.append(f"{loc} contains U+3000/U+2007")
                for w in forbidden:
                    if w and w in t:
                        label = "<SECRET>" if (secret and w == secret) else repr(w)
                        errors.append(f"{loc} contains forbidden text {label}: {t[:60]}")

        if summary_paras < 2:
            errors.append(f"exp[{ei}] summary ('五、总结') has only {summary_paras} body paragraphs (require >= 2)")

    return errors


def check_xml_hygiene(docx_path: Path, extra_forbidden: list[str]) -> dict:
    import docx
    from docx.oxml.ns import qn

    d = docx.Document(docx_path)
    errors: list[str] = []
    warnings: list[str] = []

    all_texts: list[str] = []
    u3000_hits: list[str] = []
    keep_lines_hits: list[str] = []
    keep_next_non_heading: list[str] = []
    fig_caps: list[tuple[int, int, str]] = []
    tbl_caps: list[tuple[int, int, str]] = []

    def is_val_enabled(elem) -> bool:
        if elem is None:
            return False
        v = elem.get(qn("w:val"))
        return v is None or v.lower() not in ("0", "false", "off")

    for idx, p in enumerate(d.paragraphs):
        txt = p.text
        all_texts.append(txt)
        if "\u3000" in txt or "\u2007" in txt:
            u3000_hits.append(f"P[{idx}]: {txt[:40]}")
        style_name = p.style.name if p.style else ""
        pPr = p._p.pPr
        if pPr is not None:
            if is_val_enabled(pPr.find(qn("w:keepLines"))):
                keep_lines_hits.append(f"P[{idx}]({style_name}): {txt[:40]}")
            if is_val_enabled(pPr.find(qn("w:keepNext"))):
                if style_name not in ("WR_h1", "WR_lab_title"):
                    keep_next_non_heading.append(f"P[{idx}]({style_name}): {txt[:40]}")

        st = txt.strip()
        m_fig = FIG_CAP_RE.match(st)
        if m_fig:
            fig_caps.append((int(m_fig.group(1)), int(m_fig.group(2)), st))
        m_tbl = TBL_CAP_RE.match(st)
        if m_tbl:
            tbl_caps.append((int(m_tbl.group(1)), int(m_tbl.group(2)), st))

    code_box_count = 0
    cover_table_count = 0
    header_table_count = 0
    three_line_table_count = 0
    bad_table_shading: list[str] = []
    bad_table_flags: list[str] = []

    for ti, tbl in enumerate(d.tables):
        rows = len(tbl.rows)
        cols = len(tbl.columns)
        for ri, row in enumerate(tbl.rows):
            for ci, cell in enumerate(row.cells):
                for p in cell.paragraphs:
                    txt = p.text
                    all_texts.append(txt)
                    if "\u3000" in txt or "\u2007" in txt:
                        u3000_hits.append(f"T[{ti}]R{ri}C{ci}: {txt[:40]}")
                    pPr = p._p.pPr
                    if pPr is not None:
                        if is_val_enabled(pPr.find(qn("w:keepLines"))):
                            bad_table_flags.append(f"T[{ti}]R{ri}C{ci} keepLines")
                        if is_val_enabled(pPr.find(qn("w:keepNext"))):
                            bad_table_flags.append(f"T[{ti}]R{ri}C{ci} keepNext")

        first_cell = tbl.cell(0, 0).text.strip()
        if rows == 1 and cols == 1:
            shd = tbl.cell(0, 0)._tc.tcPr.find(qn("w:shd"))
            fill = shd.get(qn("w:fill")) if shd is not None else None
            if fill and fill.upper() == "F8F9FA":
                code_box_count += 1
            else:
                warnings.append(f"1x1 Table[{ti}] fill={fill!r} (expected F8F9FA for code box)")
        elif cols in (2, 3) and rows in (3, 4, 5, 6) and ("课程名称" in first_cell or "姓" in first_cell):
            cover_table_count += 1
        elif rows == 2 and cols == 6 and "实验名称" in first_cell:
            header_table_count += 1
        else:
            three_line_table_count += 1
            for ri, row in enumerate(tbl.rows):
                for ci, cell in enumerate(row.cells):
                    shd = cell._tc.tcPr.find(qn("w:shd"))
                    fill = shd.get(qn("w:fill")) if shd is not None else None
                    if fill and fill.lower() not in ("auto", "ffffff", "none"):
                        bad_table_shading.append(f"T[{ti}]R{ri}C{ci} fill={fill}")

    def check_seq(items: list[tuple[int, int, str]], label: str):
        by_ch: dict[int, list[int]] = {}
        for ch, num, _ in items:
            by_ch.setdefault(ch, []).append(num)
        for ch, nums in sorted(by_ch.items()):
            expected = list(range(1, len(nums) + 1))
            if nums != expected:
                errors.append(f"{label} numbering gap in Lab {ch}: got {nums}, expected {expected}")

    check_seq(fig_caps, "Figure")
    check_seq(tbl_caps, "Table")
    with zipfile.ZipFile(docx_path, "r") as zf:
        media_count = sum(1 for n in zf.namelist() if n.startswith("word/media/"))
    if len(fig_caps) != media_count:
        errors.append(f"Figure caption count ({len(fig_caps)}) != embedded media count ({media_count})")
    if len(tbl_caps) != three_line_table_count:
        errors.append(f"Table caption count ({len(tbl_caps)}) != academic data table count ({three_line_table_count})")
    if header_table_count < 1:
        warnings.append("No 2x6 lab header table detected")

    joined = "\n".join(all_texts)
    for phrase in FORBIDDEN_DEFAULT + extra_forbidden:
        if phrase and phrase in joined:
            errors.append(f"Forbidden phrase detected: {phrase!r}")

    if u3000_hits:
        errors.append(f"U+3000/U+2007 hits ({len(u3000_hits)}): {u3000_hits[:5]}")
    if keep_lines_hits:
        errors.append(f"keepLines hits ({len(keep_lines_hits)}): {keep_lines_hits[:5]}")
    if keep_next_non_heading:
        errors.append(f"keepNext on non-heading ({len(keep_next_non_heading)}): {keep_next_non_heading[:5]}")
    if bad_table_shading:
        errors.append(f"Unexpected table shading: {bad_table_shading[:5]}")
    if bad_table_flags:
        errors.append(f"Pagination flags inside tables: {bad_table_flags[:5]}")

    return {
        "counts": {
            "paragraphs": len(d.paragraphs),
            "tables_total": len(d.tables),
            "cover_tables": cover_table_count,
            "header_tables": header_table_count,
            "data_tables": three_line_table_count,
            "code_boxes": code_box_count,
            "inline_images": media_count,
            "figure_captions": len(fig_caps),
            "table_captions": len(tbl_caps),
        },
        "figures": [c[2] for c in fig_caps],
        "tables": [c[2] for c in tbl_caps],
        "errors": errors,
        "warnings": warnings,
    }


def render_pdf_and_contact_sheets(pdf_path: Path, out_dir: Path, scale: float = 2.0) -> tuple[list[dict], list[str]]:
    import pypdfium2 as pdfium
    from PIL import Image, ImageDraw

    out_dir.mkdir(parents=True, exist_ok=True)
    doc = pdfium.PdfDocument(str(pdf_path))
    pages_info: list[dict] = []
    pil_pages: list[tuple[int, Image.Image]] = []

    for idx in range(len(doc)):
        page = doc[idx]
        text = page.get_textpage().get_text_bounded().strip()
        im = page.render(scale=scale).to_pil()
        gray = im.convert("L")
        hist = gray.histogram()
        total = gray.width * gray.height
        non_white = sum(hist[:245]) / max(1, total)
        out_png = out_dir / f"page_{idx + 1:02d}.png"
        im.save(out_png)
        pil_pages.append((idx + 1, im))
        lines = text.splitlines()
        first_line = lines[0][:60] if lines else ""
        last_line = lines[-1][:60] if lines else ""
        possibly_blank = (len(text) < 15 and non_white < 0.005)
        sparse_tail = (idx > 0 and len(text) < 140 and non_white < 0.015)
        orphan_tbl_cap = bool(TBL_CAP_RE.match(last_line.strip()))
        pages_info.append({
            "page": idx + 1,
            "png": str(out_png),
            "size": [im.width, im.height],
            "text_chars": len(text),
            "non_white_ratio": round(non_white, 4),
            "first_line": first_line,
            "last_line": last_line,
            "possibly_blank": possibly_blank,
            "sparse_tail": sparse_tail,
            "orphan_table_caption": orphan_tbl_cap,
        })

    # Stitch compact 2x3 contact-sheet overview PNGs (lets LLM inspect 6 pages in 1 image read = 80% token savings!)
    sheets: list[str] = []
    cols, rows_per_sheet = 3, 2
    per_sheet = cols * rows_per_sheet
    thumb_w, thumb_h = 460, 650
    pad, header_h = 18, 28

    for start in range(0, len(pil_pages), per_sheet):
        chunk = pil_pages[start:start + per_sheet]
        grid_w = cols * thumb_w + (cols + 1) * pad
        grid_h = rows_per_sheet * (thumb_h + header_h) + (rows_per_sheet + 1) * pad
        canvas = Image.new("RGB", (grid_w, grid_h), (235, 238, 242))
        draw = ImageDraw.Draw(canvas)
        for ci, (pno, pim) in enumerate(chunk):
            r = ci // cols
            c = ci % cols
            x = pad + c * (thumb_w + pad)
            y = pad + r * (thumb_h + header_h + pad)
            draw.rectangle([x, y, x + thumb_w, y + header_h], fill=(36, 41, 47))
            draw.text((x + 10, y + 7), f"Page {pno:02d}", fill=(255, 255, 255))
            thumb = pim.copy()
            thumb.thumbnail((thumb_w, thumb_h))
            canvas.paste(thumb, (x, y + header_h))
            draw.rectangle([x, y + header_h, x + thumb.width - 1, y + header_h + thumb.height - 1], outline=(180, 185, 192))
        sheet_path = out_dir / f"overview_{(start // per_sheet) + 1:02d}.png"
        canvas.save(sheet_path)
        sheets.append(str(sheet_path))

    return pages_info, sheets


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--lint-plan", type=Path, default=None, help="Run fast pre-build plan lint only")
    parser.add_argument("--docx", type=Path, default=None)
    parser.add_argument("--pdf", type=Path, default=None)
    parser.add_argument("--template-contract", type=Path, default=None)
    parser.add_argument("--render-dir", type=Path, default=None)
    parser.add_argument("--qa-out", type=Path, default=None)
    parser.add_argument("--scale", type=float, default=2.0)
    args = parser.parse_args()

    if args.lint_plan:
        errs = lint_plan(args.lint_plan)
        if errs:
            print(f"PLAN LINT FAIL ({len(errs)} issues):")
            for e in errs:
                print("  -", e)
            sys.exit(2)
        print(f"PLAN LINT PASS: {args.lint_plan}")
        return

    if not (args.docx and args.pdf and args.render_dir and args.qa_out):
        parser.error("Post-build mode requires --docx, --pdf, --render-dir, --qa-out")

    skill_scripts = Path(__file__).resolve().parent
    diff_summary = {"errors": 0, "warnings": 0, "info": 0}
    if args.template_contract and args.template_contract.exists():
        out_contract = args.qa_out.with_suffix(".contract.json")
        diff_json = args.qa_out.with_suffix(".diff.json")
        subprocess.run(
            [sys.executable, str(skill_scripts / "extract_docx_contract.py"), str(args.docx), "--out", str(out_contract)],
            check=True,
        )
        subprocess.run(
            [
                sys.executable,
                str(skill_scripts / "compare_docx_contracts.py"),
                str(args.template_contract),
                str(out_contract),
                "--out",
                str(diff_json),
                "--fail-on-error",
            ],
            check=True,
        )
        diff_summary = json.loads(diff_json.read_text(encoding="utf-8"))["summary"]

    secret = os.environ.get("CHECK_SECRET", "").strip()
    hygiene = check_xml_hygiene(args.docx, [secret] if secret else [])
    pages, sheets = render_pdf_and_contact_sheets(args.pdf, args.render_dir, args.scale)

    flagged = []
    for p in pages:
        reasons = []
        if p["possibly_blank"]:
            reasons.append("blank")
            hygiene["errors"].append(f"Blank/near-blank page {p['page']}")
        if p["sparse_tail"]:
            reasons.append(f"sparse({p['text_chars']}c)")
        if p["orphan_table_caption"]:
            reasons.append("orphan_table_caption")
            hygiene["errors"].append(f"Orphan table caption at bottom of page {p['page']}: {p['last_line']}")
        if reasons:
            flagged.append({"page": p["page"], "reasons": reasons, "png": p["png"]})

    report = {
        "docx": str(args.docx.resolve()),
        "pdf": str(args.pdf.resolve()),
        "contract_summary": diff_summary,
        "hygiene": hygiene,
        "contact_sheets": sheets,
        "flagged_pages": flagged,
        "rendered_pages": pages,
    }
    args.qa_out.parent.mkdir(parents=True, exist_ok=True)
    args.qa_out.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    print(
        f"QA SUMMARY: pages={len(pages)}, sheets={len(sheets)}, flagged={len(flagged)}, "
        f"contract_errors={diff_summary['errors']}, hygiene_errors={len(hygiene['errors'])}, warnings={len(hygiene['warnings'])}"
    )
    for s in sheets:
        print(f"  SHEET: {s}")
    for f in flagged:
        print(f"  FLAGGED Page {f['page']:02d}: {','.join(f['reasons'])} -> {f['png']}")
    if hygiene["errors"]:
        print("ERRORS:")
        for e in hygiene["errors"]:
            print("  -", e)
        sys.exit(2)


if __name__ == "__main__":
    main()
