import argparse
import re
import sys
from pathlib import Path
from typing import Optional

import fitz


ROOT = Path(__file__).resolve().parent
TEMP_DIR = ROOT / "temp"
FIG_DIR = TEMP_DIR / "figures"
SUMMARY_PATH = TEMP_DIR / "summary_draft.txt"

FIG_TARGETS = {
    1: "crop_fig1_examples.png",
    3: "crop_fig3_pipeline.png",
    4: "crop_fig4_training.png",
    5: "crop_fig5_qualitative.png",
}
MIN_EXTRACTED_IMAGES = 6  # fig1, fig2-left/right, fig3, fig4, fig5


def log(message: str) -> None:
    print(f"[extract] {message}")


def find_pdf(pdf_arg: Optional[str]) -> Path:
    if pdf_arg:
        path = (ROOT / pdf_arg).resolve() if not Path(pdf_arg).is_absolute() else Path(pdf_arg)
        if path.exists():
            return path
        raise FileNotFoundError(f"PDF를 찾을 수 없습니다: {path}")

    pdfs = sorted(ROOT.glob("*.pdf"))
    if not pdfs:
        raise FileNotFoundError("현재 폴더에서 PDF 파일을 찾을 수 없습니다.")
    return pdfs[0]


def _union_rect(rects: list[fitz.Rect]) -> fitz.Rect:
    rect = fitz.Rect(rects[0])
    for item in rects[1:]:
        rect |= item
    return rect


def _clip_from_caption(page: fitz.Page, figure_no: int) -> Optional[fitz.Rect]:
    caption_rects = page.search_for(f"Figure {figure_no}")
    if not caption_rects:
        caption_rects = page.search_for(f"Fig. {figure_no}")
    if not caption_rects:
        return None

    caption_y = min(r.y0 for r in caption_rects)
    image_rects: list[fitz.Rect] = []
    for img in page.get_images(full=True):
        xref = img[0]
        for r in page.get_image_rects(xref):
            # 캡션 위쪽의 의미 있는 그림 영역만 수집
            if r.y1 <= caption_y + 8 and (r.width * r.height) > 20000:
                image_rects.append(r)

    if image_rects:
        clip = _union_rect(image_rects)
    else:
        # 이미지 rect를 찾지 못한 경우, 캡션 위쪽 영역을 페이지 폭 기준으로 사용
        clip = fitz.Rect(28, 60, page.rect.width - 28, max(caption_y - 8, 120))

    return clip + (-6, -6, 6, 6)


def _save_clip(page: fitz.Page, clip: fitz.Rect, out_path: Path) -> bool:
    clip &= page.rect
    if clip.is_empty or clip.width < 80 or clip.height < 80:
        return False
    pix = page.get_pixmap(clip=clip, matrix=fitz.Matrix(2.1, 2.1), alpha=False)
    pix.save(str(out_path))
    return True


def extract_fig_targets(doc: fitz.Document, work_dir: Path) -> int:
    saved = 0

    # Figure 1,3,4,5는 캡션 기준으로 정확히 잘라 저장
    for page_idx in range(len(doc)):
        page = doc[page_idx]
        for figure_no, file_name in FIG_TARGETS.items():
            out_path = work_dir / file_name
            if out_path.exists():
                continue
            clip = _clip_from_caption(page, figure_no)
            if clip and _save_clip(page, clip, out_path):
                saved += 1

    # Figure 2는 같은 페이지에 예시 이미지가 2개인 경우가 많아 별도 처리
    fig2_saved = 0
    for page_idx in range(len(doc)):
        page = doc[page_idx]
        if not page.search_for("Figure 2"):
            continue

        caption_rects = page.search_for("Figure 2")
        caption_y = min(r.y0 for r in caption_rects)
        candidates: list[fitz.Rect] = []
        for img in page.get_images(full=True):
            for r in page.get_image_rects(img[0]):
                if r.y1 <= caption_y + 8 and (r.width * r.height) > 15000:
                    candidates.append(r)
        candidates.sort(key=lambda r: r.x0)
        if len(candidates) >= 2:
            left = candidates[0] + (-4, -4, 4, 4)
            right = candidates[-1] + (-4, -4, 4, 4)
            if _save_clip(page, left, work_dir / "page3_img0.png"):
                fig2_saved += 1
            if _save_clip(page, right, work_dir / "page3_img2.png"):
                fig2_saved += 1
        break

    # 혹시 Figure 2를 못 찾으면 전체 figure 2 영역을 반으로 나눠 저장
    if fig2_saved < 2:
        for page_idx in range(len(doc)):
            page = doc[page_idx]
            clip = _clip_from_caption(page, 2)
            if not clip:
                continue
            mid = (clip.x0 + clip.x1) / 2
            left = fitz.Rect(clip.x0, clip.y0, mid - 6, clip.y1)
            right = fitz.Rect(mid + 6, clip.y0, clip.x1, clip.y1)
            if _save_clip(page, left, work_dir / "page3_img0.png"):
                fig2_saved += 1
            if _save_clip(page, right, work_dir / "page3_img2.png"):
                fig2_saved += 1
            break

    return saved + min(fig2_saved, 2)


def extract_summary(doc: fitz.Document, summary_path: Path) -> None:
    chunks: list[str] = []
    ref_reached = False

    for page_idx in range(len(doc)):
        text = doc[page_idx].get_text("text")
        if not text.strip():
            continue

        if re.search(r"^\s*references\s*$", text, flags=re.IGNORECASE | re.MULTILINE):
            ref_reached = True

        if ref_reached:
            break

        chunks.append(text.strip())
        if sum(len(c) for c in chunks) > 18000:
            break

    body = "\n\n".join(chunks)
    summary_path.write_text(body, encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description="PDF에서 PPT 생성용 이미지/요약 자산 추출")
    parser.add_argument(
        "--pdf",
        default=None,
        help="입력 PDF 경로 (기본: 현재 폴더 첫 PDF)",
    )
    args = parser.parse_args()

    try:
        pdf_path = find_pdf(args.pdf)
    except FileNotFoundError as exc:
        log(f"오류: {exc}")
        return 2

    TEMP_DIR.mkdir(parents=True, exist_ok=True)
    FIG_DIR.mkdir(parents=True, exist_ok=True)

    log(f"PDF 로드: {pdf_path.name}")
    doc = fitz.open(pdf_path)

    try:
        copied = extract_fig_targets(doc, FIG_DIR)
        extract_summary(doc, SUMMARY_PATH)
    finally:
        doc.close()

    if copied < MIN_EXTRACTED_IMAGES:
        log(f"오류: 추출 이미지가 부족합니다 (현재 {copied}개, 필요 {MIN_EXTRACTED_IMAGES}개)")
        return 1

    log(f"완료: 이미지 {copied}개, 요약 파일 생성({SUMMARY_PATH})")
    return 0


if __name__ == "__main__":
    sys.exit(main())
