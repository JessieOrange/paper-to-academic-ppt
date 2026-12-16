#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""paper-to-ppt 的确定性辅助脚本。

职责：把论文 PDF 与页级大纲机械处理为可编辑 PPTX，并做证据绑定核验。
- parse-pdf     抽取论文正文（按页）、图表/章节引用 -> paper_text.json
- outline-check 核验大纲：每页有主张+证据、证据引用真实存在、主线要素齐全
- build-pptx    由大纲 + 模板生成可编辑 PPTX（含演讲者备注）
- render        LibreOffice 导出 PDF + PNG 预览
- assemble      组装 result.json

语义判断（主线提取、主张表述、图表归属）由模型完成并写入大纲；
本脚本只做确定性抽取/生成/核验，数字与单位不重写。
"""
import argparse
import json
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path


def _emit(obj):
    print(json.dumps(obj, ensure_ascii=False, indent=2))


def _load(p):
    return json.loads(Path(p).read_text(encoding="utf-8"))


def _run(cmd, **kw):
    return subprocess.run(cmd, capture_output=True, text=True, **kw)


FIG_RE = re.compile(r"\b(?:Fig(?:ure)?\.?)\s*(\d+)", re.IGNORECASE)
TAB_RE = re.compile(r"\bTable\s*(\d+)", re.IGNORECASE)
NUM_RE = re.compile(r"[-+]?\d+(?:\.\d+)?(?:[eE][-+]?\d+)?\s*(?:%|mg/L|μg/L|g/L|mol/L|μM|mM|μmol|nM|±|×|x)\b")
SEC_RE = re.compile(r"^\s*(\d+(?:\.\d+)*)\s+([A-Z][A-Za-z /&-]{2,60})\s*$", re.MULTILINE)


# --------------------------------------------------------------------------- #
def cmd_parse_pdf(args):
    pdf = Path(args.pdf)
    if not pdf.exists():
        _emit({"status": "error", "error": f"PDF 不存在: {pdf}"})
        return 1
    pages, figures, tables = [], {}, {}
    # 用 pdfinfo 取页数；失败则逐页试到 200
    total = 0
    info = _run(["pdfinfo", str(pdf)])
    m = re.search(r"Pages:\s*(\d+)", info.stdout or "")
    if m:
        total = int(m.group(1))
    else:
        total = 200
    for p in range(1, total + 1):
        r = _run(["pdftotext", "-f", str(p), "-l", str(p), str(pdf), "-"])
        if r.returncode != 0:
            break
        text = r.stdout
        pages.append({"page": p, "text": text})
        for mm in FIG_RE.finditer(text):
            figures.setdefault(f"Fig. {mm.group(1)}", p)
        for mm in TAB_RE.finditer(text):
            tables.setdefault(f"Table {mm.group(1)}", p)
    out = {"file": str(pdf), "pages": pages,
           "figures": [{"ref": k, "first_page": v} for k, v in sorted(figures.items(), key=lambda x: int(x[0].split()[-1]))],
           "tables": [{"ref": k, "first_page": v} for k, v in sorted(tables.items(), key=lambda x: int(x[0].split()[-1]))]}
    if args.out:
        Path(args.out).write_text(json.dumps(out, ensure_ascii=False, indent=2), encoding="utf-8")
    _emit({"status": "ok", "pages": len(pages), "figures": len(figures), "tables": len(tables)})
    return 0


def cmd_outline_check(args):
    outline = _load(args.outline)
    paper = _load(args.paper)
    problems, warnings = [], []
    ml = outline.get("main_line") or {}
    for key in ("research_question", "method", "conclusion"):
        if not ml.get(key):
            problems.append(f"主线缺 {key}")
    pages = outline.get("pages") or []
    if not pages:
        problems.append("大纲无页面")
    # 证据引用库
    refs = set()
    for f in paper.get("figures", []):
        refs.add(f["ref"])
    for t in paper.get("tables", []):
        refs.add(t["ref"])
    all_text = "\n".join(p["text"] for p in paper.get("pages", []))
    for pg in pages:
        pid = pg.get("id", "?")
        if not pg.get("claim"):
            problems.append(f"{pid} 缺 claim（页级主张）")
        ev = pg.get("evidence") or []
        if not ev and pg.get("type") != "title":
            problems.append(f"{pid} 无证据（须回溯到图/表/章节/数据）")
        for e in ev:
            if not e.get("ref"):
                problems.append(f"{pid} 证据缺 ref")
            elif e.get("type") in ("figure", "table") and e["ref"] not in refs:
                problems.append(f"{pid} 引用不存在的图表: {e['ref']}（论文中未出现）")
        if not pg.get("speaker_note"):
            warnings.append(f"{pid} 无演讲者备注")
        # 数字一致性：页面里出现的"数字+单位"须出现在论文正文
        body = (pg.get("claim") or "") + " " + " ".join(pg.get("bullets") or [])
        for mm in NUM_RE.finditer(body):
            tok = mm.group(0)
            if tok not in all_text:
                warnings.append(f"{pid} 数字/单位『{tok}』未在论文正文逐字出现（疑似改写，请核对）")
    _emit({"status": "ok", "problems": problems, "warnings": warnings,
           "clean": not problems, "page_count": len(pages)})
    return 0


# --------------------------------------------------------------------------- #
def _build_deck(outline, template, out_path):
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor

    if template and Path(template).exists():
        prs = Presentation(template)
    else:
        prs = Presentation()
    pages = outline.get("pages") or []
    # 首张为标题页（若大纲未含 title 页则插入）
    slide_layouts = prs.slide_layouts
    for pg in pages:
        layout = slide_layouts[1] if len(slide_layouts) > 1 else slide_layouts[0]  # Title and Content
        slide = prs.slides.add_slide(layout)
        title = slide.shapes.title
        if title is not None:
            title.text = pg.get("claim") or pg.get("id", "")
        # 正文要点
        body_ph = None
        for ph in slide.placeholders:
            if ph.placeholder_format.idx == 1:
                body_ph = ph
                break
        bullets = pg.get("bullets") or []
        if body_ph is not None and bullets:
            tf = body_ph.text_frame
            tf.clear()
            for i, b in enumerate(bullets):
                p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                p.text = b
        # 证据标注作为正文末条（可核验性）
        ev = pg.get("evidence") or []
        if body_ph is not None and ev:
            refs_txt = "证据: " + "; ".join(f"{e.get('type')} {e.get('ref')} (p.{e.get('page')})" for e in ev if e.get("ref"))
            p = body_ph.text_frame.add_paragraph()
            p.text = refs_txt
            for r in p.runs:
                r.font.size = Pt(10)
        # 演讲者备注（与页面内容分离，不重复正文）
        note = pg.get("speaker_note") or ""
        if note:
            slide.notes_slide.notes_text_frame.text = note
    prs.save(str(out_path))
    return out_path


def cmd_build_pptx(args):
    outline = _load(args.outline)
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    _build_deck(outline, args.template, out)
    _emit({"status": "ok", "deck": str(out), "pages": len(outline.get("pages") or [])})
    return 0


def cmd_render(args):
    deck = Path(args.deck)
    outdir = Path(args.outdir)
    outdir.mkdir(parents=True, exist_ok=True)
    r = _run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(outdir), str(deck)], timeout=180)
    pdf = outdir / (deck.stem + ".pdf")
    ok = pdf.exists()
    # PNG 预览
    if ok:
        _run(["pdftoppm", "-png", "-r", "110", str(pdf), str(outdir / "slide")], timeout=180)
    _emit({"status": "ok" if ok else "error", "pdf": str(pdf) if ok else None,
           "stderr": (r.stderr or "")[-500:] if not ok else ""})
    return 0 if ok else 1


def cmd_assemble(args):
    outline = _load(args.outline) if Path(args.outline).exists() else {}
    check = _load(args.check) if (args.check and Path(args.check).exists()) else {}
    result = {
        "case_id": args.case_id or "unknown",
        "status": "success" if check.get("clean") else "partial",
        "task_type": "paper_to_academic_ppt",
        "main_result": {"deck": args.deck, "page_count": len(outline.get("pages") or []),
                        "main_line": outline.get("main_line")},
        "evidence": check,
        "uncertainty": check.get("warnings", []),
        "change_records": [],
    }
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    (out / "result.json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    _emit({"status": "ok", "result_path": str(out / "result.json")})
    return 0


def main():
    p = argparse.ArgumentParser(description="paper-to-ppt 辅助脚本")
    sub = p.add_subparsers(dest="cmd", required=True)
    a = sub.add_parser("parse-pdf"); a.add_argument("--pdf", required=True); a.add_argument("--out"); a.set_defaults(func=cmd_parse_pdf)
    b = sub.add_parser("outline-check"); b.add_argument("--outline", required=True); b.add_argument("--paper", required=True); b.set_defaults(func=cmd_outline_check)
    c = sub.add_parser("build-pptx"); c.add_argument("--outline", required=True); c.add_argument("--template"); c.add_argument("--out", required=True); c.set_defaults(func=cmd_build_pptx)
    d = sub.add_parser("render"); d.add_argument("--deck", required=True); d.add_argument("--outdir", required=True); d.set_defaults(func=cmd_render)
    e = sub.add_parser("assemble"); e.add_argument("--case-id", required=True); e.add_argument("--outline"); e.add_argument("--check"); e.add_argument("--deck"); e.add_argument("--out", required=True); e.set_defaults(func=cmd_assemble)
    args = p.parse_args()
    try:
        return args.func(args)
    except Exception as exc:  # noqa: BLE001
        _emit({"status": "error", "error": f"{type(exc).__name__}: {exc}"})
        return 1


if __name__ == "__main__":
    sys.exit(main())
