# excel_to_sap — PDF(스캔본 포함) → Excel 추출

어떤 PDF든 글자 · 표를 뽑아 Excel 통합 문서로 정리한다. **인터넷이 끊긴 Windows PC나 Linux 서버에서 돌아야 한다**
(소유자 조건, 2026-12-08). 그래서 클라우드 OCR · AI API는 쓰지 않는다. 2026-12-05 `pdf_extract.py`(글자만) 시작,
2026-12-08 Excel 출력 · 표 추출 · Tesseract · PaddleOCR 엔진과 정해진 자리 값만 뽑는 템플릿 모드를 더했다. Claude로 청구서 필드를 뽑는 데모는 `../ocr_invoice/`(별개, 온라인).
2026-12-11 폴더 감시(`watch.py`)를 더했다. 사람용 설명은 `README.md`. 이 폴더는 git 저장소이고 GitHub 공개 저장소 `lvuping/excel_to_sap`에 올린다(소유자 요청 2026-12-08, public). README는 ko-writer 검토 2회를 거쳤다. `inbox/` · `outbox/`(실제 청구서 · 그 결과)는 커밋하지 않는다.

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
- 시험 `check_templates.py --engines paddle,tesseract`: 가상 문서는 `samples/digital`(글자 층, 원본 HTML을 기울임 없이 인쇄)과
  `samples/scan`(그림 PDF) 두 벌, 정답 `samples/truth.json`. 실제 사진 3장은 `inbox/real-*` + `../ocr_invoice` 캐시(있을 때만).
  결과는 `outbox/_비교/template/`이고, `outbox/_비교/index.html` 맨 위 「템플릿 방식」 절을 갈아 끼운다(`check_samples.py`도 그 절을 유지).
  표 칸 로직을 바꾸면 이 시험 전체(세 방식)를 다시 돌린다. 2026-12-11에 글자 층 수정이 paddle 2장의 `합계`를 깨뜨린 것을 이 시험으로 잡았다.

  | 2026-12-11 | PDF 파싱 | paddle | tesseract |
  |---|---|---|---|
  | 가상 12장 (91칸) | 91 | 91 | 89 |
  | 실제 3장 (24칸) | — | 20 | 9 |
  | 문서당 | 1초 미만 | 5–15초 | 3–4초 |

  tesseract가 남긴 가상 2칸: gen-08 공급자 상호, gen-11 영수증 공급받는자(`귀하` 줄).

  paddle이 남긴 4칸: 수입세금계산서(세관 발행)의 상호 2개 · 상업송장 공급자는 OCR 글자 오류, 수입세금계산서 `세액`은 기준 글자 자체를 잘못 읽어 못 찾음.
  글자 층 PDF에서 값이 넓은 칸에 오른쪽으로 붙어 있으면 「아래」가 기준 글자 폭 밖이라 못 잡았다 → 그 줄에서 못 찾으면 이웃 기준 글자와의
  가운데까지 넓혀 찾는다(처음엔 이웃 끝까지 넓혀 옆 칸 값이 섞였다).

### 표 칸에서 값 찾기 (2026-12-11에 고친 것)

- 상업송장처럼 한 칸 안에 라벨과 값이 위아래로 있으면(`Invoice No. & Date` / `SV-…` / `18 Nov 2026`) 그 칸 안 아래 줄을 먼저 본다(`_cell_lines_below`).
- 오른쪽 칸은 라벨 높이(위아래 0.4줄 여유) 안의 단어만 쓴다. 안 그러면 다음 줄 글이 섞였다.
- 표 칸 값이 필드 종류(number · date · bizno)로 안 바뀌면 글자 위치(`line_value`)로 다시 찾는다. PyMuPDF `find_tables`가 영수증의 겹친 표를
  엉뚱한 격자로 합치는 경우 때문이다. 방향을 `auto`로 둔 필드는 오른쪽 → 아래 순서를 지킨다(아래를 먼저 받으면 paddle 스캔의 `합계금액` 아래
  `20`(인쇄 날짜 조각)을 잡았다).

## 폴더 감시 (`watch.py`, 2026-12-11)

소유자 요청(2026-12-11): 스크립트를 켜 두면 폴더에 들어온 문서를 OCR · 파싱으로 읽어 다른 폴더로 옮기고, 정해진 양식 Excel 하나에 쌓는다.
영수증 · 인보이스가 섞여도 한 Excel. **OCR 값은 칸에 색, 파싱 값은 색 없음.** 바로 돌릴 수 있는 시연과 모니터 화면.

OCR은 PaddleOCR 하나다(소유자 결정 2026-12-11: 「성능 좋은 거 하나만 남기자」). 근거는 같은 정답 대조: 가상 12장 91칸에서 PaddleOCR 91 · Tesseract 89,
실제 청구서 사진 24칸에서 20 · 9. Tesseract는 빠르지만 실제 사진에 약하다. `watch.py`에는 `--engine`이 없고, `./run.sh watch|demo`는
`ENGINE`을 보지 않는다. 스크립트 머리 의존성에 paddlepaddle · paddleocr가 있어 `uv run --python 3.12 watch.py`로도 돈다. PaddleOCR이 없으면 시연은
시작하지 않고, 감시는 글자 층 PDF만 처리한다. Tesseract는 `pdf_extract.py` · `template_extract.py`에는 그대로 남아 있다.

```sh
./run.sh watch                 # watch/inbox → watch/done · watch/failed, watch/정리.xlsx, watch/모니터.html
./run.sh demo                  # demo/ 를 비우고 가상 문서를 5단계로 넣는다(--gap 초, --once 면 다 넣고 끝냄)
```

- 양식 고르기: 템플릿 `match` 낱말이 첫 쪽 글에 몇 번 나오는지(0.5 이상 · 혼자 1등). 아니면 모든 템플릿으로 읽어 필드를 가장 많이 찾은 것,
  그것도 절반 미만이면 `failed/`(맞는 양식이 없음). 템플릿 `column` = 정리 Excel 열 이름, `fixed` = 늘 같은 값(통화 KRW), `key` = 중복 확인 필드.
- 칸 색(`FILLS`): OCR 노랑 `FFF2CC`, OCR인데 신뢰도 `--low-conf`(80) 미만이거나 형식 문제 주황 `F8CBAD`, 값 없음 · 검증 실패 빨강 `FDE0E0`,
  검산 맞음 초록 `E3F6E8`. 파싱 값은 문제가 없으면 색 없음. 색 칸에는 메모.
- Excel 열은 `양식.xlsx`(저장소 루트, 없으면 기본 17열로 만듦) 첫 시트에서 20행 안의 첫 머리글 행(글 2칸 이상)이 정한다. 머리글 아래에 덧붙이고
  `기록` · `범례` 시트를 더한다. 쓰기는 `.쓰는중` 임시 파일 → `os.replace`.
- 상태 `<root>/_state/state.json`을 원본 옮기기 전에 저장한다 → 다시 켜도 두 번 넣지 않고, Excel에 못 쓴 행은 다음 시작 · 다음 회차에 쓴다.
  Excel이 잠겨 있으면(PermissionError) 원본은 옮기고 Excel만 미룬다.
- 복사 중 판단: 크기 · 수정 시각이 `--settle`(1.5초) 동안 같고 열 수 있으면. `.` · `~$` · `.part` · `.crdownload` · `.tmp`는 건너뜀.
- 모니터: `<root>/모니터.html`이 1초마다 `_state/beat.js` · `data.js`를 `<script>`로 다시 읽는다(서버 없음, file:// 에서 동작).
  `beat.js`가 3초 안에 갱신된 폴더에는 두 번째 감시를 켜지 않는다.
- 시연: `_state/시연폴더` 표식이 있는 폴더만 비운다. PaddleOCR 모델을 먼저 올린 뒤(`warmed`) 넣는다. 5단계 = 전자 세금계산서 → 스캔 → 흐린 사진
  (`samples/photo/`, 승인번호 숫자 하나 빠짐 → 형식 안 맞음 → 주황) → 7장 한꺼번에(세금계산서 · 영수증 · 상업송장 · 합계 오류 · 회의록) → 같은 승인번호 다시.
- 검증(2026-12-11, 이 Mac, paddle): 시연 끝까지 1분 45초~3분, 정리됨 7 · 확인 필요 3 · 못 읽음 1. Excel 값 76칸 중 75칸이 정답(남은 1칸은 일부러 흐린
  사진의 승인번호, 주황). 패턴으로 찾은 값의 신뢰도는 값에 든 단어로만 잰다(`'4'` 같은 짧은 조각을 빼기 전에는 흐린 사진의 사업자번호가 엉뚱한 조각 탓에 신뢰도 69로 나왔다). 모니터는 Ego 브라우저로 시연 중 화면을 보고 고쳤다(범례 줄바꿈 · 검산 열 위치 · 근거 상자). 느린 복사 · 같은 이름 · 다시 켜기 ·
  읽기 전용 폴더(Excel 잠김 흉내) · 제목 행 있는 사용자 양식 · Excel 삭제 · 두 번 켜기는 `--engine`을 없애기 전에 tesseract로 따로 확인했다.
  Windows에서 Excel을 열어 둔 실제 잠금은 아직 확인 못 함(읽기 전용 폴더로만 흉내 냄).

## 가상 문서 (`samples/make_samples.py`, 2026-12-11)

gen-05~12를 만든다: 세금계산서 4(05 세움전기 · 06 누리화학 · 07 하람공구상사 품목 5개 · 08 동해포장), 상업송장 2(09 ORIENT PUMP JPY ·
10 MERIDIAN EUR, 날짜 인쇄 형식이 서로 다름), 영수증 2(11 우리철물 · 12 다온식당, 새 파란 양식). gen-01~04와 같은 HTML · CSS(`../ocr_invoice/samples/src`).
사업자번호는 검증 숫자가 맞게 지어낸다. 헤드리스 Chrome으로 `digital/`(인쇄 PDF) · `scan/`(스크린숏 → 흐림 · JPEG → PDF) · `src/`를 쓰고
`truth.json`에 정답을 더한다. 흐린 사진(`photo/`)은 고정 시드로 만들어 매번 같은 OCR 결과가 나온다.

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
