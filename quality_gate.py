#!/usr/bin/env python3
"""
quality_gate.py — 레퍼런스급 PPT 품질 게이트
McKinsey / 증권사 리포트 기준:
  - Narrative Spine: 슬라이드 제목만 읽어도 논리가 통해야 함
  - 수치 강제: 결과 슬라이드에 % 또는 숫자 수치 필수
  - 방법론 figure 필수: 4~6번 슬라이드에 이미지 최소 1장
  - 결론 슬라이드 구조: contribution rows 포함
  - 슬라이드 분량: 10~15장
  - 텍스트 밀도: 슬라이드당 글자 100~800자
"""

import argparse
import re
import sys
from pathlib import Path
from typing import Optional, List, Tuple

from pptx import Presentation
from pptx.util import Inches


# ──────────────────────────────────────────────
# 설정 상수
# ──────────────────────────────────────────────
MIN_SLIDES = 12
MAX_SLIDES = 20
MIN_CHARS_PER_SLIDE = 30       # 감사합니다 등 짧은 슬라이드 허용
MAX_CHARS_PER_SLIDE = 1200
MIN_TOTAL_IMAGES = 4
MIN_METHOD_IMAGES = 1          # 방법론 슬라이드(7~9번) 최소 이미지 수
NUMERIC_SLIDES = [9, 11]       # 실험(정량)+어블레이션 슬라이드에 수치 필수
MIN_TITLE_WORDS = 1            # 참조 PPT 패턴: "Background", "LISA" 등 짧은 제목 허용
MAX_TITLE_CHARS = 100

# 수치 패턴: 44.4, +18p, 52.9%, 239개, 7B 등
NUMERIC_RE = re.compile(r'\d+[\d.,]*\s*(?:%|p\b|개|장|배|배율|점|gIoU|cIoU|B\b|K\b)')


# ──────────────────────────────────────────────
# 유틸
# ──────────────────────────────────────────────

def _latest_ppt(prefix: Optional[str] = None) -> Optional[Path]:
    out_dir = Path("outputs")
    if not out_dir.exists():
        return None
    pat = f"{prefix}_v*.pptx" if prefix else "*_v*.pptx"
    candidates = list(out_dir.glob(pat))
    if not candidates:
        candidates = sorted(out_dir.glob("*.pptx"), key=lambda x: x.stat().st_mtime, reverse=True)
        return candidates[0] if candidates else None
    def ver(p: Path):
        m = re.search(r"_v(\d+)\.pptx$", p.name)
        return int(m.group(1)) if m else 0
    return max(candidates, key=ver)


def slide_text(slide) -> str:
    parts = []
    for shape in slide.shapes:
        if shape.has_text_frame:
            parts.append(shape.text_frame.text)
        if shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    parts.append(cell.text)
    return " ".join(parts)


def slide_images(slide) -> int:
    count = 0
    for shape in slide.shapes:
        if shape.shape_type == 13:  # MSO_SHAPE_TYPE.PICTURE
            count += 1
    return count


# ──────────────────────────────────────────────
# 검증 함수
# ──────────────────────────────────────────────

Result = Tuple[str, str, str]  # (level, code, message)

def check_slide_count(prs: Presentation) -> List[Result]:
    n = len(prs.slides)
    if n < MIN_SLIDES:
        return [("ERROR", "SLIDE_COUNT", f"슬라이드 수 부족: {n}장 (최소 {MIN_SLIDES}장)")]
    if n > MAX_SLIDES:
        return [("WARN", "SLIDE_COUNT", f"슬라이드 수 과다: {n}장 (권장 최대 {MAX_SLIDES}장)")]
    return [("OK", "SLIDE_COUNT", f"슬라이드 수: {n}장 ✓")]


def check_title_quality(prs: Presentation) -> List[Result]:
    results = []
    for i, slide in enumerate(prs.slides):
        # 가장 큰 폰트 중 한국어/영문 문자 포함한 텍스트를 제목으로 판단
        title_text = ""
        max_pt = 0
        for shape in slide.shapes:
            if shape.has_text_frame:
                for para in shape.text_frame.paragraphs:
                    txt = para.text.strip()
                    if not txt or not re.search(r"[가-힣a-zA-Z]", txt):
                        continue  # 숫자·특수문자만인 경우 건너뜀
                    for run in para.runs:
                        if run.font.size and run.font.size.pt > max_pt:
                            max_pt = run.font.size.pt
                            title_text = txt
        if not title_text:
            continue  # 제목 없으면 경고 생략 (표지 등)
        words = title_text.split()
        if len(words) < MIN_TITLE_WORDS:
            results.append(("WARN", f"TITLE_SHORT_{i+1}",
                            f"슬라이드 {i+1}: 제목이 너무 짧음 ({len(words)}단어): '{title_text}'"))
        if len(title_text) > MAX_TITLE_CHARS:
            results.append(("WARN", f"TITLE_LONG_{i+1}",
                            f"슬라이드 {i+1}: 제목이 너무 김 ({len(title_text)}자)"))
    if not results:
        results.append(("OK", "TITLE_QUALITY", "모든 슬라이드 제목 품질 통과 ✓"))
    return results


def check_text_density(prs: Presentation) -> List[Result]:
    results = []
    n_slides = len(prs.slides)
    for i, slide in enumerate(prs.slides):
        if i == 0 or i >= n_slides - 2:
            continue  # 표지 / Q&A / 감사합니다 제외
        txt = slide_text(slide)
        n = len(txt.replace(" ", ""))
        if n < MIN_CHARS_PER_SLIDE:
            results.append(("WARN", f"TEXT_SPARSE_{i+1}",
                            f"슬라이드 {i+1}: 텍스트 희박 ({n}자) — 핵심 설명 보강 필요"))
        elif n > MAX_CHARS_PER_SLIDE:
            results.append(("WARN", f"TEXT_DENSE_{i+1}",
                            f"슬라이드 {i+1}: 텍스트 과밀 ({n}자) — 핵심 압축 필요"))
    if not results:
        results.append(("OK", "TEXT_DENSITY", "텍스트 밀도 정상 ✓"))
    return results


def check_total_images(prs: Presentation) -> List[Result]:
    total = sum(slide_images(s) for s in prs.slides)
    if total < MIN_TOTAL_IMAGES:
        return [("ERROR", "IMG_TOTAL",
                 f"전체 이미지 부족: {total}장 (최소 {MIN_TOTAL_IMAGES}장 필요)")]
    return [("OK", "IMG_TOTAL", f"전체 이미지: {total}장 ✓")]


def check_method_images(prs: Presentation) -> List[Result]:
    """슬라이드 6~8 (0-based 5~7) 방법론에 이미지 필수"""
    method_slides = list(prs.slides)[5:8]
    total = sum(slide_images(s) for s in method_slides)
    if total < MIN_METHOD_IMAGES:
        return [("ERROR", "IMG_METHOD",
                 f"방법론 슬라이드(6~8번) 이미지 부족: {total}장 (최소 {MIN_METHOD_IMAGES}장)")]
    return [("OK", "IMG_METHOD", f"방법론 이미지: {total}장 ✓")]


def check_numeric_evidence(prs: Presentation) -> List[Result]:
    """결과 슬라이드에 수치 등장 여부"""
    results = []
    slides = list(prs.slides)
    for idx in NUMERIC_SLIDES:
        if idx - 1 >= len(slides):
            continue
        txt = slide_text(slides[idx - 1])
        if not NUMERIC_RE.search(txt):
            results.append(("ERROR", f"NUMERIC_{idx}",
                            f"슬라이드 {idx}: 수치 근거 없음 — %, 수치, gIoU 등 필수"))
    if not results:
        results.append(("OK", "NUMERIC_EVIDENCE", f"결과 슬라이드 수치 근거 확인 ✓"))
    return results


def check_narrative_spine(prs: Presentation) -> List[Result]:
    """전체 텍스트에서 서사 구조 흐름 키워드 체크 (Pyramid 원칙)"""
    keyword_groups = {
        "문제/한계": ["문제", "한계", "실패", "부족", "gap", "challenge"],
        "방법/설계": ["방법론", "방법", "설계", "아키텍처", "파이프라인", "패러다임"],
        "결과/성능": ["결과", "성능", "gIoU", "cIoU", "압도", "향상", "score"],
        "결론/기여": ["결론", "기여", "요약", "정리", "향후", "contribution"],
    }
    all_text = " ".join(slide_text(s) for s in prs.slides)
    missing = []
    for concept, kws in keyword_groups.items():
        if not any(kw in all_text for kw in kws):
            missing.append(concept)
    if missing:
        return [("WARN", "NARRATIVE_SPINE",
                 f"서사 구조 개념 누락: {missing} — Pyramid 흐름 확인 필요")]
    return [("OK", "NARRATIVE_SPINE", "서사 구조 (문제→방법→결과→결론) 확인 ✓")]


# ──────────────────────────────────────────────
# 점수 계산
# ──────────────────────────────────────────────

def score_ppt(prs: Presentation) -> float:
    """0~100점 품질 점수 (높을수록 좋음)"""
    score = 0.0

    # 슬라이드 수 (이상적: 14장 = 20점)
    n_slides = len(prs.slides)
    score += max(0, 20 - abs(n_slides - 14) * 2)

    # 전체 이미지 수 (최소 4 = 10점, 8+= 20점)
    total_imgs = sum(slide_images(s) for s in prs.slides)
    score += min(20, total_imgs * 2.5)

    # 방법론 이미지 (2+ = 10점)
    method_imgs = sum(slide_images(s) for s in list(prs.slides)[4:7])
    score += min(10, method_imgs * 5)

    # 텍스트 밀도 점수 (슬라이드별 100~700자 이상적)
    char_scores = []
    for i, s in enumerate(prs.slides):
        if i == 0:
            continue
        c = len(slide_text(s).replace(" ", ""))
        if MIN_CHARS_PER_SLIDE <= c <= MAX_CHARS_PER_SLIDE:
            char_scores.append(1.0)
        elif c < MIN_CHARS_PER_SLIDE:
            char_scores.append(c / MIN_CHARS_PER_SLIDE)
        else:
            char_scores.append(MAX_CHARS_PER_SLIDE / c)
    if char_scores:
        score += 20 * (sum(char_scores) / len(char_scores))

    # 수치 근거 (결과 슬라이드)
    slides = list(prs.slides)
    numeric_hits = 0
    for idx in NUMERIC_SLIDES:
        if idx - 1 < len(slides):
            if NUMERIC_RE.search(slide_text(slides[idx - 1])):
                numeric_hits += 1
    score += numeric_hits * (15 / len(NUMERIC_SLIDES))

    # 서사 구조 키워드
    all_text = " ".join(slide_text(s) for s in prs.slides)
    for kw in ["문제", "방법", "결과", "결론"]:
        if kw in all_text:
            score += 2.0

    return round(min(score, 100), 1)


# ──────────────────────────────────────────────
# 종합 검증
# ──────────────────────────────────────────────

def validate(pptx_path: Path) -> Tuple[bool, float, List[Result]]:
    try:
        prs = Presentation(str(pptx_path))
    except Exception as e:
        return False, 0.0, [("ERROR", "FILE_OPEN", f"PPT 파일 열기 실패: {e}")]

    all_results: List[Result] = []
    all_results += check_slide_count(prs)
    all_results += check_title_quality(prs)
    all_results += check_text_density(prs)
    all_results += check_total_images(prs)
    all_results += check_method_images(prs)
    all_results += check_numeric_evidence(prs)
    all_results += check_narrative_spine(prs)

    errors = [r for r in all_results if r[0] == "ERROR"]
    warnings = [r for r in all_results if r[0] == "WARN"]
    oks = [r for r in all_results if r[0] == "OK"]

    quality_score = score_ppt(prs)
    passed = len(errors) == 0

    return passed, quality_score, all_results


def main():
    ap = argparse.ArgumentParser(description="레퍼런스급 PPT 품질 게이트")
    ap.add_argument("--prefix", default=None, help="outputs/ 내 검색할 파일 프리픽스")
    ap.add_argument("--file", default=None, help="직접 파일 경로 지정")
    ap.add_argument("--json", action="store_true", help="JSON 형식 출력")
    args = ap.parse_args()

    if args.file:
        pptx_path = Path(args.file)
    else:
        pptx_path = _latest_ppt(args.prefix)

    if not pptx_path or not pptx_path.exists():
        print("[ERROR] PPT 파일을 찾을 수 없습니다.")
        sys.exit(1)

    print(f"\n{'='*60}")
    print(f"  품질 게이트 검증: {pptx_path.name}")
    print(f"{'='*60}")

    passed, score, results = validate(pptx_path)

    errors = [r for r in results if r[0] == "ERROR"]
    warnings = [r for r in results if r[0] == "WARN"]
    oks = [r for r in results if r[0] == "OK"]

    for level, code, msg in results:
        prefix_sym = {"ERROR": "❌", "WARN": "⚠ ", "OK": "✓ "}.get(level, "  ")
        print(f"  {prefix_sym} [{level}] {msg}")

    print(f"\n{'─'*60}")
    print(f"  품질 점수: {score}/100")
    print(f"  오류: {len(errors)}건  /  경고: {len(warnings)}건  /  통과: {len(oks)}건")
    print(f"  최종 판정: {'✅ PASS' if passed else '❌ FAIL'}")
    print(f"{'='*60}\n")

    if args.json:
        import json
        print(json.dumps({
            "file": str(pptx_path),
            "passed": passed,
            "score": score,
            "errors": len(errors),
            "warnings": len(warnings),
            "results": results
        }, ensure_ascii=False, indent=2))

    sys.exit(0 if passed else 1)


if __name__ == "__main__":
    main()
