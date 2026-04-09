# CLAUDE.md — PPTMaker v2 Harness 운영 정책

> 참조 PPT의 배경·레이아웃을 상속하고, 통일된 폰트·크기 규칙을 적용하는 **템플릿 기반 시스템**

---

## 핵심 원칙

**참조 PPT (`ref/` 폴더)의 디자인을 유지하면서 새 논문 내용만 자동 삽입**

1. `make_template.py`로 참조 PPT에서 마스터/레이아웃만 추출 → `template.pptx`
2. `deck_spec.yaml`에 슬라이드별 내용 정의 (layout, body, 이미지, 표, center_text 등)
3. `build_deck.py`가 template 열어서 같은 layout 슬라이드 생성 + 내용 삽입
4. 결과: 참조 PPT와 동일한 배경/색상 + 통일 폰트 + 새 논문 내용

---

## 폰트 규칙 (절대)

| 항목 | 규칙 |
|------|------|
| 영문 폰트 | **Times New Roman** |
| 한국어 폰트 | **맑은 고딕** |
| 표지 제목 | 40pt |
| 본문 제목 (상단바) | 32pt |
| level 0 (섹션 헤더) | 20pt |
| level 1 (주요 내용) | 16pt |
| level 2+ (세부 내용) | 14pt |
| Q&A / 감사합니다 | 40pt, 중앙 (center_text) |
| 캡션 | 10pt, italic |
| 인용바 | 8pt |
| 표 헤더 | 11pt, bold |
| 표 데이터 | 10pt |

---

## 파일 구조

```
PPTMaker-v2-harness/
├── ref/                       # 참조 자료 (논문 PDF + 참조 PPT)
├── template.pptx              # 참조 PPT에서 추출한 빈 템플릿
├── deck_spec.yaml             # 슬라이드별 내용 명세 (수정 대상)
├── build_deck.py              # 템플릿 → PPT 생성 (유일한 생성기)
├── quality_gate.py            # 품질 검증 (0~100점)
├── run_pipeline.py            # 오케스트레이터 (Cursor용)
├── extract_assets.py          # PDF → figure 추출
├── make_template.py           # 참조 PPT → 빈 템플릿 추출
└── outputs/                   # 생성 결과 (lisa_v1.pptx, lisa_v2.pptx ...)
```

---

## 실행 방법 (Claude Code용 — 토큰 최소화)

```bash
# 1. figure 추출 (최초 1회)
python3 extract_assets.py

# 2. PPT 생성 (매 실행시 새 버전 _v1, _v2... 자동 생성)
python3 build_deck.py --spec deck_spec.yaml --fig-dir temp/figures --prefix lisa

# 3. 품질 검증
python3 quality_gate.py --prefix lisa

# 검증 FAIL 시 → deck_spec.yaml 수정 후 2~3번 반복 (최대 3회)
```

> **10회 루프(`run_pipeline.py`)는 Cursor에서만 사용.**
> 템플릿 기반이므로 동일 spec → 동일 결과. Claude Code에서는 1회면 충분.
> 단, 매 실행마다 새 버전 파일이 생성되므로 기존 결과는 보존됨.

---

## 출력 파일 규칙

- 매 실행마다 `outputs/<prefix>_v1.pptx`, `_v2.pptx` ... 순차 생성
- 기존 파일은 절대 덮어쓰지 않음 (이전 결과 보존)
- `quality_gate.py --prefix`는 가장 높은 버전 번호 파일을 자동 탐지

---

## 새 논문 적용 방법

1. `ref/`에 새 참조 PPT가 있으면 `make_template.py`로 `template.pptx` 갱신
2. `deck_spec.yaml`의 `meta` 섹션 수정 (논문 제목, 저자, 인용 등)
3. `slides` 섹션에서 각 슬라이드의 body 텍스트 수정
4. `temp/figures/`에 논문 figure 배치 (또는 `extract_assets.py` 사용)
5. `build_deck.py` 실행

---

## 절대 규칙

1. **build_deck.py 하나만 생성기로 사용** — 분산 파일 생성 금지
2. **디자인은 template.pptx에 의존** — 코드에서 배경을 하드코딩하지 않음
3. **폰트는 build_deck.py에서 일괄 적용** — Times New Roman + 맑은 고딕
4. **내용은 deck_spec.yaml에 정의** — Python 코드에 슬라이드 텍스트 하드코딩 금지
5. **template.pptx 수정 금지** — 디자인 변경은 참조 PPT 교체 → make_template.py 재실행
6. **출력 파일은 버전별 보존** — 덮어쓰기 금지, 새 버전만 추가

---

## deck_spec.yaml 특수 키

| 키 | 용도 | 예시 |
|----|------|------|
| `center_text` | 중앙 배치 대형 텍스트 | `"Q&A"`, `"감사합니다"` |
| `center_size` | 중앙 텍스트 크기 | `40` |
| `title_size` | 표지 전용 제목 크기 | `40` |
| `tables` | 표 데이터 (headers + rows) | 벤치마크 결과표 |

---

## 품질 기준

| 항목 | 기준 |
|------|------|
| 슬라이드 수 | 12~20장 |
| 이미지 | 전체 4장+, 방법론 1장+ |
| 수치 | 실험 슬라이드에 gIoU/% 등 |
| 품질 점수 | 70+ = PASS |
