# excel_to_sap — PDF(스캔본 포함) → Excel 추출

어떤 PDF든 글자 · 표를 뽑아 Excel 통합 문서로 정리한다. **인터넷이 끊긴 Windows PC나 Linux 서버에서 돌아야 한다**
(소유자 조건, 2026-12-08). 그래서 클라우드 OCR · AI API는 쓰지 않는다. 2026-12-05 `pdf_extract.py`(글자만) 시작,
2026-12-08 Excel 출력 · 표 추출 · Tesseract · PaddleOCR 엔진과 정해진 자리 값만 뽑는 템플릿 모드를 더했다. Claude로 청구서 필드를 뽑는 데모는 `../ocr_invoice/`(별개, 온라인).
사람용 설명은 `README.md`. 이 폴더는 git 저장소이고 GitHub 공개 저장소 `lvuping/excel_to_sap`에 올린다(소유자 요청 2026-12-08, public). README는 ko-writer 검토 2회를 거쳤다. `inbox/` · `outbox/`(실제 청구서 · 그 결과)는 커밋하지 않는다.

## 가장 쉬운 사용: inbox → outbox

`inbox/`에 PDF를 넣고 `./run.sh` → `outbox/<같은 이름>.xlsx`. 기본 엔진은 PaddleOCR, `ENGINE=tesseract ./run.sh`면 Tesseract.
이미 만든 것은 건너뛰고 `./run.sh --force`면 다시 만든다. 두 폴더는 `.gitignore`.
`inbox/`에는 `ocr_invoice/samples` 청구서 7장을 스캔 PDF로 바꿔 넣어 두었다(실제 3장 포함 — 결과물까지 이 Mac 밖으로 내보내지 않는다).

직접 부를 때:
```sh
uv run --python 3.12 --with paddlepaddle --with paddleocr pdf_extract.py 문서.pdf --engine paddle   # 문서.xlsx
uv run pdf_extract.py ./pdfs/ -o 정리.xlsx            # Tesseract, 폴더 안 PDF 전부를 한 통합 문서로 (-r 하위 폴더까지)
uv run pdf_extract.py 문서.pdf --format txt           # txt · md · json
```

## 엔진 (`--engine`)

| 엔진 | 쓰는 것 | 쪽당 시간(이 Mac CPU) | 언제 |
|---|---|---|---|
| `paddle` (run.sh 기본) | PaddleOCR 3.8 · PP-OCRv5 mobile 글줄 찾기 + `korean_PP-OCRv5_mobile_rec` · 방향 `PP-LCNet_x1_0_doc_ori` | 6–22초 | 한글 문서 기본 |
| `tesseract` (스크립트 기본) | Tesseract 5.5 `kor+eng`(tessdata_fast) | 1–4초 | 설치가 가벼워야 할 때, 숫자 위주 |
| `paddle-vl` | PaddleOCR-VL-1.8 (1.8GB, 표를 HTML로) | 110–630초 | GPU 서버에서만 후보. 아래 반복 문제 |
| `vision` | macOS Apple Vision | — | Mac 전용, 대상 환경에서 못 씀 |

- `--paddle-det server`는 CPU에서 쪽당 2분 넘게 걸리고 mobile보다 낫지 않았다. 기본 mobile.
- PaddleOCR에 `text_detection_model_name`을 주면 `lang`이 무시돼 중국어 인식 모델로 바뀐다. 그래서 인식 모델 이름(`PADDLE_REC`)도 직접 준다.
- PaddleOCR은 괘선을 지우지 않고 읽는다(지우면 이웃 칸 글이 한 줄로 붙음). Tesseract는 괘선을 지우고 읽는다.
- paddle-vl은 7장 중 2장(gen-02, real-02)에서 같은 글을 되풀이하다 길이 한도까지 가 10분 넘게 걸리고 표 첫 행만 남겼다. 그 밖의 5장은 셋 중 가장 좋았다. 쓰려면 반복 감지 · paddle 대체가 먼저다.

## 오프라인 설치

- 모델: 인터넷 되는 곳에서 한 번 돌리면 `~/.paddlex/official_models/`에 받아진다(paddle: `PP-OCRv5_mobile_det` · `korean_PP-OCRv5_mobile_rec`(13MB) · `PP-LCNet_x1_0_doc_ori`, 합쳐 100MB 안팎. paddle-vl은 1.8GB 더). 이 폴더를 대상 PC의 같은 자리(Windows `%USERPROFILE%\.paddlex`)로 복사한다. 스크립트가 `PADDLE_PDX_DISABLE_MODEL_SOURCE_CHECK=True`를 넣어 모델 서버 확인을 건너뛴다.
- 파이썬 패키지: 온라인 PC에서 `pip download paddlepaddle paddleocr pymupdf pillow numpy openpyxl pytesseract -d wheels`(대상 OS · 파이썬 3.12용) → 대상에서 `pip install --no-index -f wheels …`. 아직 실제 오프라인 PC에서 해 보지 않았다.
- Tesseract: Windows는 UB-Mannheim 설치본(Korean 선택), Linux는 `apt install tesseract-ocr tesseract-ocr-kor`.

## 처리 순서 (쪽마다)

1. 글자 층이 20자 이상이고 깨지지 않았으면 PyMuPDF로 그대로 읽는다(OCR 안 함). 표는 `page.find_tables()`.
2. 아니면 300dpi 회색조로 렌더 → 90° 단위 방향(paddle: 방향 모델, tesseract: OSD) → 기울기 보정(±5°) → 표 괘선 찾기 → OCR.
   Tesseract는 한국어 음절 조각을 다시 붙인다.
3. 스캔한 쪽의 표: 서로 닿는 괘선끼리 칸 격자를 만들고 글을 칸에 넣는다. 비었는데 잉크가 있거나, 신뢰도 75 미만이거나,
   읽은 글줄이 칸 경계를 넘는 칸은 그 칸만 잘라 다시 읽는다. 괘선 없는 표는 「본문」의 칸 맞춤으로만 남는다.
4. 여러 쪽은 `--jobs`(기본 4)로 나눠 렌더 · OCR한다(PaddleOCR 예측은 잠금으로 하나씩).

## Excel 구성

- `요약`: 쪽마다 방식(text · ocr · empty) · 글자 수 · 표 수 · OCR 평균 신뢰도 · 낮은 신뢰도 단어 수 · 회전 · 기울기, 표 시트 목록(링크).
- `본문`: 모든 줄. 넓게 떨어진 곳을 칸으로 나누고 쪽 안에서 칸 왼쪽 끝을 맞춰 열을 정렬한다(`--gap`).
- `표NNN_<파일>_p<쪽>`: 표마다 시트. `--words`면 `단어` 시트(OCR 단어 · 신뢰도 · 위치).
- `1,234,000` 같은 글은 숫자로 바꾼다(`--no-numbers`로 끔). 0으로 시작하는 코드 · 15자리 넘는 번호 · `1450,000`처럼 모양이 틀린 것은 글로 둔다.
- 노란 칸 = OCR 신뢰도 `--low-conf`(기본 60) 미만.

## 템플릿 모드: 정해진 자리 값만 (`template_extract.py`, 2026-12-08)

같은 양식의 문서(세금계산서 · 송장 · 신청서)에서 필요한 값만 뽑아 **문서 하나 = Excel 한 행**으로 쌓는다.

```sh
./run.sh 세금계산서                       # templates/세금계산서.json 으로 inbox/ 전부 → outbox/세금계산서.xlsx (ENGINE=tesseract 가능)
uv run template_extract.py design 샘플.pdf  # 설계 화면 outbox/샘플.설계.html: 마우스로 영역을 그려 템플릿 JSON 저장(오프라인 HTML 한 파일)
uv run template_extract.py run templates/내양식.json ./pdfs/ -o 결과.xlsx
```

- 템플릿(`templates/*.json`) 필드마다 찾는 법: `box`(쪽 크기 비율 0–1 영역) · `anchor`(기준 글자, `|`로 여러 개) + `direction`
  (`auto` 기본: 오른쪽 값이 종류에 맞거나 `기준:` 꼴이면 오른쪽, 아니면 아래 · `right` · `below`) · `pattern`(정규식).
  `type`: text · number · date · bizno(사업자번호, 검증 숫자 확인). 그 밖에 `nth`(몇 번째 기준 글자, -1 마지막), `pick: last`(오른쪽 맨 끝 값),
  `stop`, `lines`, `required`. 템플릿 전체: `pages`(first | all), `align`, `checks`(`{합계} == {공급가액} + {세액}`, 사칙연산 · 비교만).
- anchor에 box를 같이 주면 그 안에서만 기준 글자를 찾는다(세금계산서 왼쪽 = 공급자, 오른쪽 = 공급받는자).
- 기준 글자 찾기: 같은 길이에서 한 글자 틀린 것(10자 이상은 두 글자)까지(`사업자번보`), 좁은 칸에 위아래로 쪼갠 것(`등록/번호`)도 찾는다.
  뒤에 붙은 `(법인명)` · `:`은 떼고, 아래 값 앞의 `CUSTOMER:` 같은 머리말도 뗀다. 표 격자가 있으면 옆 칸 · 아래 칸을 쓴다.
- box만 쓰는 필드는 스캔이 밀리면 빗나간다. `align`(설계 화면에서 Shift+클릭한 기준점, 2개 이상)이 있으면 기준점 위치로 이동 · 배율을 맞춘다.
  gen-01을 96%로 줄이고 오른쪽 5% · 아래 7% 민 스캔: align 없이 0/5, 있으면 5/5.
- OCR한 쪽에서 box 안 글이 없거나 신뢰도 80 미만이면 그 영역만 잘라 다시 읽는다.
- Excel: `추출`(한 행 = 문서 한 쪽, 날짜 · 숫자 서식, 문제 칸 노랑 · 빈 칸 빨강 + 메모, 검산 맞음 · 틀림, 확인할 곳), `근거`(필드마다 읽은 글 · 신뢰도 ·
  찾은 방법 · 원본에서 잘라낸 그림), `템플릿`.
- 검토 화면: `run`이 `<결과>.검토.html`(오프라인 HTML 한 파일)도 만든다. 쪽 그림 위 필드 상자 · 원본 확대 · 값 고치기 · 검산 다시 계산 ·
  확인 완료 표시 · CSV 내려받기. 소유자 판단(2026-12-08): 「포맷이 일정하면 parsing만으로 충분, 이미지만 paddle, 단 사람이 육안으로 확인」.
- Excel `추출` 시트에 `읽은 방식`(PDF 글자 · OCR(엔진)) 열.
- 시험 `check_templates.py --engines paddle,tesseract` (2026-12-08): 가상 4장은 `samples/digital`(글자 층, 원본 HTML을 기울임 없이 인쇄)과
  `samples/scan`(그림 PDF) 두 벌, 정답 `samples/truth.json`. 실제 사진 3장은 `inbox/real-*` + `../ocr_invoice` 캐시(있을 때만).
  결과는 `outbox/_비교/template/`이고, `outbox/_비교/index.html` 맨 위 「템플릿 방식」 절을 갈아 끼운다(`check_samples.py`도 그 절을 유지).

  | | PDF 파싱 | paddle | tesseract |
  |---|---|---|---|
  | 가상 4장 (33칸) | 33 | 33 | 33 |
  | 실제 3장 (24칸) | — | 20 | 9 |
  | 문서당 | 0.4초 | 9초 | 3초 |

  paddle이 남긴 4칸: 수입세금계산서(세관 발행)의 상호 2개 · 상업송장 공급자는 OCR 글자 오류, 수입세금계산서 `세액`은 기준 글자 자체를 잘못 읽어 못 찾음.
  글자 층 PDF에서 값이 넓은 칸에 오른쪽으로 붙어 있으면 「아래」가 기준 글자 폭 밖이라 못 잡았다 → 그 줄에서 못 찾으면 이웃 기준 글자와의
  가운데까지 넓혀 찾는다(처음엔 이웃 끝까지 넓혀 옆 칸 값이 섞였다).

## 샘플 대조 (`check_samples.py`, 2026-12-08)

`uv run --python 3.12 --with paddlepaddle --with 'paddleocr[doc-parser]' check_samples.py --engines tesseract,paddle,paddle-vl`
→ `outbox/_비교/index.html`(엔진마다 그림 위 단어 상자 · 항목별 정답 대조). 이미 돈 엔진은 다시 쓴다(`--fresh`로 새로).
정답은 같은 사진을 Claude Opus가 읽은 캐시(`../ocr_invoice/app/data/ocr-cache`). 「맞음」= 값이 Excel 어딘가에 있음(칸 위치는 안 봄).

| | tesseract | paddle | paddle-vl |
|---|---|---|---|
| 가상 4장 (60항목) | 58 | 59 | 48 (gen-02 실패) |
| 실제 사진 3장 (55항목) | 41 | 50 | 43 (real-02 실패) |
| 쪽당 평균 | 1.6초 | 9.0초 | 276초 |

- paddle이 남긴 틀림: 실제 세금계산서 1장의 상호 2개, 상업송장 날짜(인쇄 형식이 판정 규칙에 없을 수도), 품목명 2개, `씰`(가상).
- 다음 후보(아직 안 함): Qwen 계열 VL을 Ollama로 오프라인 실행(GPU 필요), PaddleOCR-VL 반복 대책, PP-OCRv6 인식 모델(`PP-OCRv6_medium_rec`가 VL과 함께 받아졌음).
