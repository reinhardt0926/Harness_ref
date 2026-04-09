# PPTMaker v2 Harness

PDF 논문을 기반으로 figure를 추출하고, `template.pptx` 디자인을 유지한 채
수정 가능한 리뷰용 PPTX를 생성하는 템플릿 기반 파이프라인입니다.

## 핵심 구성

- `extract_assets.py`: PDF에서 figure/요약 자산 추출
- `build_deck.py`: `deck_spec.yaml` 내용을 `template.pptx` 레이아웃에 삽입
- `quality_gate.py`: 생성 PPT 품질 검증
- `run_pipeline.py`: 추출 → 생성 → 검증 오케스트레이션
- `run.txt`: Claude Code/로컬 실행 가이드

## 빠른 실행

README만 보고 바로 실행하려면 아래 3단계를 그대로 사용하면 됩니다.

```bash
# 0) 대상 논문/출력 prefix 설정
PDF="No Need For Real Anomaly_ MLLM Empowered Zero-Shot Video Anomaly Detection.pdf"
PREFIX="lavida"
```

또는 `run.txt`의 `PDF`, `PREFIX`를 먼저 바꾼 뒤 동일하게 실행해도 됩니다.

```bash
python3 extract_assets.py --pdf "$PDF"
python3 build_deck.py --spec deck_spec.yaml --fig-dir temp/figures --prefix $PREFIX
python3 quality_gate.py --prefix $PREFIX
```

생성 결과는 `outputs/${PREFIX}_v*.pptx` 형태로 버전 증가 저장됩니다.

Cursor 자동 루프(선택):

```bash
python3 run_pipeline.py --pdf "$PDF" --prefix $PREFIX --quality-loops 10
```

## 출력 규칙

- 생성물: `outputs/<prefix>_vN.pptx`
- 버전 증가 저장(기존 파일 덮어쓰기 없음)
- 품질 검증은 해당 prefix의 최신 버전 파일을 자동 탐지

## 배포/공유 정책

이 저장소는 코드/설정 중심으로 배포합니다.

- 기본적으로 git에 올리지 않음:
  - `outputs/` (생성 PPT)
  - `temp/` (중간 산출물)
  - `ref/` (참조 자료)
  - `*.pdf` (원문/대용량 자료)
- 반드시 추적 유지:
  - `template.pptx`
  - `deck_spec.yaml`
  - `run.txt`
  - Python 스크립트들

> 주의: `*.pdf`가 ignore되어 있으므로, 새 환경에서는 실행 전에 대상 PDF를 직접 배치해야 합니다.
> 즉, clone 직후에는 `PDF` 변수에 지정한 파일이 실제로 존재해야 `extract_assets.py`가 정상 동작합니다.

## 템플릿 교체

참조 PPT 디자인을 바꾸려면:

```bash
python3 make_template.py "ref/새참조.pptx"
```

## 기술 스택

- PDF 파싱: `PyMuPDF` (`fitz`)
- PPT 생성: `python-pptx`
- 오케스트레이션/검증: Python 3
