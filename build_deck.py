#!/usr/bin/env python3
"""
build_deck.py — 템플릿 기반 PPT 생성기
폰트 규칙: Times New Roman (영문) + 맑은 고딕 (한국어)
크기 규칙: 표지 제목 40pt / 본문 제목 32pt / level0=20 / level1=16 / level2+=14
"""

import argparse
import re
import sys
from pathlib import Path
from typing import Optional, Dict

import yaml
from lxml import etree
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn


# ──────────────────────────────────────────────
# 폰트 규칙
# ──────────────────────────────────────────────
FONT_LATIN = "Times New Roman"
FONT_EA = "맑은 고딕"

CONTENT_TITLE_PT = 32
LEVEL_PT = {0: 20, 1: 16, 2: 14, 3: 14, 4: 14}


def _set_fonts(run, size_pt: int):
    """run에 Times New Roman(영문) + 맑은 고딕(한글) + 크기 적용"""
    run.font.size = Pt(size_pt)
    run.font.name = FONT_LATIN
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = etree.SubElement(rPr, qn("a:ea"))
    ea.set("typeface", FONT_EA)


# ──────────────────────────────────────────────
# 유틸
# ──────────────────────────────────────────────

def _next_version_path(prefix: str) -> Path:
    out_dir = Path("outputs")
    out_dir.mkdir(exist_ok=True)
    n = 1
    while True:
        p = out_dir / f"{prefix}_v{n}.pptx"
        if not p.exists():
            return p
        n += 1


def find_layout(prs: Presentation, name: str):
    for master in prs.slide_masters:
        for layout in master.slide_layouts:
            if layout.name == name:
                return layout
    for master in prs.slide_masters:
        for layout in master.slide_layouts:
            if name.lower() in layout.name.lower():
                return layout
    raise ValueError(f"레이아웃 '{name}'을 찾을 수 없음")


def resolve_text(text: str, meta: Dict) -> str:
    for k, v in meta.items():
        text = text.replace("{" + k + "}", str(v))
    return text


# ──────────────────────────────────────────────
# 슬라이드 빌더
# ──────────────────────────────────────────────

def _apply_fonts_to_ph(ph, size_pt: int):
    """placeholder 내 모든 run에 폰트 적용"""
    if ph.has_text_frame:
        for p in ph.text_frame.paragraphs:
            for run in p.runs:
                _set_fonts(run, size_pt)


def build_title_slide(prs: Presentation, spec: Dict, meta: Dict, fig_dir: Path):
    layout = find_layout(prs, "Title Slide")
    slide = prs.slides.add_slide(layout)

    title_size = spec.get("title_size", 40)
    ph_sizes = {0: title_size, 12: 20, 13: 14}

    phs = spec.get("placeholders", {})
    for idx_str, text in phs.items():
        idx = int(idx_str)
        resolved = resolve_text(text, meta)
        try:
            ph = slide.placeholders[idx]
            if not resolved:
                sp = ph._element
                sp.getparent().remove(sp)
                continue
            ph.text = resolved
            _apply_fonts_to_ph(ph, ph_sizes.get(idx, 16))
        except KeyError:
            pass
    return slide


def build_content_slide(prs: Presentation, spec: Dict, meta: Dict, fig_dir: Path):
    layout_name = spec.get("layout", "Title and Content")
    layout = find_layout(prs, layout_name)
    slide = prs.slides.add_slide(layout)

    # ── 중앙 텍스트 슬라이드 (Q&A, 감사합니다) ──
    center_text = spec.get("center_text", None)
    if center_text:
        center_size = spec.get("center_size", 40)
        try:
            slide.placeholders[0].text = ""
        except KeyError:
            pass
        try:
            slide.placeholders[12].text = resolve_text(spec.get("citation", ""), meta)
        except KeyError:
            pass

        body_ph = None
        for idx in [1, 13, 14]:
            try:
                body_ph = slide.placeholders[idx]
                break
            except KeyError:
                continue

        if body_ph and body_ph.has_text_frame:
            tf = body_ph.text_frame
            tf.clear()
            tf.word_wrap = True
            bodyPr = tf._txBody.find(qn("a:bodyPr"))
            if bodyPr is not None:
                bodyPr.set("anchor", "ctr")
            p = tf.paragraphs[0]
            p.text = resolve_text(center_text, meta)
            p.alignment = PP_ALIGN.CENTER
            p.level = 0
            # 글머리 기호 제거
            pPr = p._p.get_or_add_pPr()
            for tag in ("a:buChar", "a:buAutoNum", "a:buFont",
                        "a:buSzPct", "a:buSzPts", "a:buClr"):
                for elem in pPr.findall(qn(tag)):
                    pPr.remove(elem)
            if pPr.find(qn("a:buNone")) is None:
                etree.SubElement(pPr, qn("a:buNone"))
            for run in p.runs:
                _set_fonts(run, center_size)
                run.font.bold = True
        return slide

    # ── 일반 본문 슬라이드 ──

    # 제목
    title_text = resolve_text(spec.get("title", ""), meta)
    try:
        ph0 = slide.placeholders[0]
        ph0.text = title_text
        _apply_fonts_to_ph(ph0, CONTENT_TITLE_PT)
    except KeyError:
        pass

    # 하단 인용바
    citation = resolve_text(spec.get("citation", ""), meta)
    try:
        ph12 = slide.placeholders[12]
        ph12.text = citation
        _apply_fonts_to_ph(ph12, 8)
    except KeyError:
        pass

    # 본문 (bullet 구조)
    body_items = spec.get("body", [])
    if body_items:
        body_ph = None
        for idx in [1, 13, 14]:
            try:
                body_ph = slide.placeholders[idx]
                break
            except KeyError:
                continue

        if body_ph and body_ph.has_text_frame:
            tf = body_ph.text_frame
            tf.clear()
            for i, item in enumerate(body_items):
                level = item.get("level", 0)
                text = resolve_text(item.get("text", ""), meta)
                p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                p.text = text
                p.level = level
                size = LEVEL_PT.get(level, 14)
                for run in p.runs:
                    _set_fonts(run, size)

    # 이미지 삽입
    for img_spec in spec.get("images", []):
        img_path = fig_dir / img_spec["path"]
        if not img_path.exists():
            continue
        left = Inches(img_spec.get("left", 0.5))
        top = Inches(img_spec.get("top", 3.5))
        width = Inches(img_spec.get("width", 5.0))
        height = Inches(img_spec.get("height", 3.0))
        slide.shapes.add_picture(str(img_path), left, top, width, height)

        caption = img_spec.get("caption", "")
        if caption:
            txBox = slide.shapes.add_textbox(
                left, top + height + Inches(0.05), width, Inches(0.3)
            )
            tf = txBox.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.text = caption
            p.alignment = PP_ALIGN.CENTER
            for run in p.runs:
                _set_fonts(run, 10)
                run.font.italic = True

    # 표(table) 삽입
    for tbl_spec in spec.get("tables", []):
        headers = tbl_spec.get("headers", [])
        rows = tbl_spec.get("rows", [])
        if not headers:
            continue

        n_rows = len(rows) + 1
        n_cols = len(headers)
        tbl_left = Inches(0.3)
        tbl_top = Inches(2.5)
        tbl_width = Inches(9.4)
        tbl_height = Inches(0.35 * n_rows)

        tbl_shape = slide.shapes.add_table(
            n_rows, n_cols, tbl_left, tbl_top, tbl_width, tbl_height
        )
        table = tbl_shape.table

        for ci, h in enumerate(headers):
            cell = table.cell(0, ci)
            cell.text = h
            for p in cell.text_frame.paragraphs:
                p.alignment = PP_ALIGN.CENTER
                for run in p.runs:
                    _set_fonts(run, 11)
                    run.font.bold = True

        for ri, row in enumerate(rows):
            is_ours = "LISA" in str(row[0])
            for ci, val in enumerate(row):
                cell = table.cell(ri + 1, ci)
                cell.text = str(val)
                for p in cell.text_frame.paragraphs:
                    p.alignment = PP_ALIGN.CENTER
                    for run in p.runs:
                        _set_fonts(run, 10)
                        if is_ours:
                            run.font.bold = True
                            run.font.color.rgb = RGBColor(0xC8, 0x10, 0x2E)

    return slide


# ──────────────────────────────────────────────
# 메인
# ──────────────────────────────────────────────

def build(spec_path: str, fig_dir: str, output_prefix: Optional[str]) -> Path:
    with open(spec_path, encoding="utf-8") as f:
        doc = yaml.safe_load(f)

    meta = doc.get("meta", {})
    template_path = doc.get("template", "template.pptx")
    slides_spec = doc.get("slides", [])

    if not Path(template_path).exists():
        print(f"[ERROR] 템플릿 파일 없음: {template_path}")
        sys.exit(1)

    prs = Presentation(template_path)
    fig_root = Path(fig_dir)

    for s_spec in slides_spec:
        layout_name = s_spec.get("layout", "Title and Content")
        if layout_name == "Title Slide":
            build_title_slide(prs, s_spec, meta, fig_root)
        else:
            build_content_slide(prs, s_spec, meta, fig_root)

    prefix = output_prefix or "lisa"
    out_path = _next_version_path(prefix)
    prs.save(str(out_path))
    print(f"[OK] 저장: {out_path} ({len(prs.slides)}장)")
    return out_path


def main():
    ap = argparse.ArgumentParser(description="템플릿 기반 PPT 생성기")
    ap.add_argument("--spec", default="deck_spec.yaml")
    ap.add_argument("--fig-dir", default="temp/figures")
    ap.add_argument("--prefix", default=None)
    args = ap.parse_args()
    build(args.spec, args.fig_dir, args.prefix)


if __name__ == "__main__":
    main()
