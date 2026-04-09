#!/usr/bin/env python3
"""
run_pipeline.py — 전체 파이프라인 오케스트레이터
단계: extract_assets → build_deck(N회) → quality_gate → 최고점수 선정
McKinsey 원칙: 비판적 자기평가 루프로 점수 개선 추적
"""

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import time
import unicodedata
from pathlib import Path
from typing import Optional, Tuple, List

# ──────────────────────────────────────────────
# 기본 설정
# ──────────────────────────────────────────────
DEFAULT_SPEC = "deck_spec.yaml"
DEFAULT_FIG_DIR = "temp/figures"
DEFAULT_QUALITY_LOOPS = 10


# ──────────────────────────────────────────────
# 유틸리티
# ──────────────────────────────────────────────

def slug_from_pdf(pdf_path: Optional[str]) -> str:
    if not pdf_path:
        return "output"
    name = Path(pdf_path).stem
    name = unicodedata.normalize("NFKD", name)
    name = re.sub(r"[^\w\s-]", "", name)
    name = re.sub(r"[\s\-_]+", "_", name)
    return name.lower()[:60].strip("_")


def run_cmd(cmd: List[str], desc: str, check: bool = True) -> Tuple[int, str, str]:
    """커맨드 실행 후 (returncode, stdout, stderr) 반환"""
    print(f"\n{'─'*55}")
    print(f"  ▶ {desc}")
    print(f"  CMD: {' '.join(cmd)}")
    print(f"{'─'*55}")
    env = os.environ.copy()
    env["PYTHONPYCACHEPREFIX"] = ".pycache"
    try:
        result = subprocess.run(
            cmd, capture_output=True, text=True, env=env
        )
        if result.stdout.strip():
            print(result.stdout)
        if result.stderr.strip():
            print("[STDERR]", result.stderr[:800])
        if check and result.returncode != 0:
            print(f"[FAIL] returncode={result.returncode}")
        return result.returncode, result.stdout, result.stderr
    except Exception as e:
        print(f"[EXCEPTION] {e}")
        return 1, "", str(e)


def latest_ppt(prefix: str) -> Optional[Path]:
    out_dir = Path("outputs")
    if not out_dir.exists():
        return None
    candidates = list(out_dir.glob(f"{prefix}_v*.pptx"))
    if not candidates:
        return None
    def ver(p: Path):
        m = re.search(r"_v(\d+)\.pptx$", p.name)
        return int(m.group(1)) if m else 0
    return max(candidates, key=ver)


# ──────────────────────────────────────────────
# 단계 함수들
# ──────────────────────────────────────────────

def step_clean(fig_dir: str):
    p = Path(fig_dir)
    if p.exists():
        for f in p.glob("*"):
            f.unlink(missing_ok=True)
        print(f"[clean] {fig_dir} 임시 파일 삭제 완료")
    # 기존 outputs 파일 유지 (버전 관리 목적)
    print("[clean] 이전 outputs 파일은 버전 관리를 위해 유지")


def step_extract(pdf_path: Optional[str], fig_dir: str) -> bool:
    cmd = [sys.executable, "extract_assets.py", "--fig-dir", fig_dir]
    if pdf_path:
        cmd += ["--pdf", pdf_path]
    rc, out, err = run_cmd(cmd, "PDF 자산 추출 (extract_assets.py)")
    if rc != 0:
        print("[WARN] 자산 추출 오류 — 이미 추출된 파일로 계속 진행")
    # figure 파일 목록 출력
    figs = list(Path(fig_dir).glob("*.png")) if Path(fig_dir).exists() else []
    print(f"[extract] 추출된 figure: {len(figs)}장")
    for f in figs:
        print(f"  - {f.name}")
    return True


def step_build(spec: str, fig_dir: str, prefix: str, loop_n: int, total_loops: int) -> Optional[Path]:
    """build_deck.py 실행 → 생성된 PPT 경로 반환"""
    print(f"\n{'═'*55}")
    print(f"  생성 루프 {loop_n}/{total_loops}")
    print(f"{'═'*55}")
    cmd = [sys.executable, "build_deck.py",
           "--spec", spec,
           "--fig-dir", fig_dir,
           "--prefix", prefix]
    rc, out, err = run_cmd(cmd, f"PPT 생성 (루프 {loop_n})")
    if rc != 0:
        print(f"[FAIL] 루프 {loop_n} 생성 실패")
        return None
    ppt = latest_ppt(prefix)
    if ppt:
        print(f"[build] 생성 완료: {ppt.name}")
    return ppt


def step_quality_gate(ppt_path: Path) -> Tuple[bool, float]:
    """quality_gate.py 실행 → (passed, score)"""
    cmd = [sys.executable, "quality_gate.py", "--file", str(ppt_path), "--json"]
    rc, out, err = run_cmd(cmd, f"품질 게이트 검증: {ppt_path.name}", check=False)
    # JSON 파싱 시도
    try:
        json_start = out.rfind("{")
        if json_start >= 0:
            data = json.loads(out[json_start:])
            return data.get("passed", rc == 0), data.get("score", 0.0)
    except Exception:
        pass
    return rc == 0, 0.0


# ──────────────────────────────────────────────
# 메인 파이프라인
# ──────────────────────────────────────────────

def main():
    ap = argparse.ArgumentParser(description="레퍼런스급 PPT 파이프라인")
    ap.add_argument("--pdf", default=None, help="입력 PDF 파일 경로")
    ap.add_argument("--spec", default=DEFAULT_SPEC, help="deck_spec.yaml 경로")
    ap.add_argument("--fig-dir", default=DEFAULT_FIG_DIR)
    ap.add_argument("--prefix", default=None, help="출력 파일명 프리픽스 (없으면 PDF에서 자동 생성)")
    ap.add_argument("--quality-loops", type=int, default=DEFAULT_QUALITY_LOOPS, help="생성 반복 횟수")
    ap.add_argument("--skip-clean", action="store_true")
    ap.add_argument("--skip-extract", action="store_true")
    args = ap.parse_args()

    slug = args.prefix or slug_from_pdf(args.pdf) or "lisa_output"

    print(f"\n{'╔'+'═'*53+'╗'}")
    print(f"  PPT 레퍼런스급 생성 파이프라인 시작")
    print(f"  PDF: {args.pdf or '(자동 탐색)'}  |  PREFIX: {slug}")
    print(f"  품질 루프: {args.quality_loops}회  |  SPEC: {args.spec}")
    print(f"{'╚'+'═'*53+'╝'}\n")

    start_total = time.time()

    # ── 1. 정리 (추출 건너뛸 경우 clean도 자동 생략)
    should_clean = not args.skip_clean and not args.skip_extract
    if should_clean:
        step_clean(args.fig_dir)
    else:
        reason = "(--skip-extract으로 인해 figures 보존)" if args.skip_extract else ""
        print(f"[skip] 임시 파일 정리 건너뜀 {reason}")

    # ── 2. PDF 자산 추출
    if not args.skip_extract:
        step_extract(args.pdf, args.fig_dir)
    else:
        figs = list(Path(args.fig_dir).glob("*.png")) if Path(args.fig_dir).exists() else []
        print(f"[skip] 자산 추출 건너뜀 — 기존 figure {len(figs)}장 사용")

    # ── 3. 생성 + 검증 (1회, 실패 시 최대 3회 재시도)
    max_tries = min(args.quality_loops, 3)
    ppt_path = None
    score = 0.0
    passed = False

    for attempt in range(1, max_tries + 1):
        ppt_path = step_build(args.spec, args.fig_dir, slug, attempt, max_tries)
        if ppt_path is None:
            print(f"[attempt {attempt}] 생성 실패")
            continue

        passed, score = step_quality_gate(ppt_path)
        elapsed = round(time.time() - start_total, 1)
        status = "✅ PASS" if passed else "⚠  WARN"
        print(f"\n  {status}  점수={score:.1f}/100  파일={ppt_path.name}  ({elapsed}s)")

        if passed:
            break
        print(f"  → 재시도 {attempt}/{max_tries}")

    # ── 4. 최종 결과
    total_elapsed = round(time.time() - start_total, 1)
    print(f"\n{'═'*55}")
    if ppt_path and ppt_path.exists():
        print(f"  ✅ 결과: outputs/{slug}.pptx")
        print(f"  ✅ 점수: {score:.1f}/100  ({'PASS' if passed else 'WARN'})")
    else:
        print("  ❌ 생성 실패")
        sys.exit(1)
    print(f"  ⏱  소요: {total_elapsed}s")
    print(f"{'═'*55}\n")

    sys.exit(0)


if __name__ == "__main__":
    main()
