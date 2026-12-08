# excel_to_sap — 인터넷 없이 PDF 데이터를 추출해 Excel로 정리

PDF(스캔본 · 사진 포함)에서 글자와 표, 또는 **정해진 자리의 값만** 뽑아 Excel로 정리한다.
인터넷 연결 없이 Windows PC나 Linux 서버에서 실행할 수 있도록 클라우드 OCR · AI API를 쓰지 않는다.

## 두 가지 방식

| | 전체 추출 `pdf_extract.py` | 템플릿 `template_extract.py` |
|---|---|---|
| 하는 일 | 쪽의 모든 글 · 표를 Excel 시트로 | 템플릿에 적은 필드(작성일자 · 등록번호 · 합계 …)만 |
| 결과 | 파일마다 `요약` · `본문` · `표…` 시트 | 기본은 **문서 하나 = Excel 한 행**(`pages`가 `all`이면 페이지마다 한 행). 근거 시트와 검토 화면도 만든다 |
| 언제 | 처음 보는 문서, 내용 전체가 필요할 때 | 양식이 일정한 문서를 많이 처리할 때 |

두 방식 모두 각 페이지의 **글자 층(텍스트 레이어, PDF에 포함된 글자 정보)**을 사용할 수 있는지 먼저 확인한다.

- 글자 층을 사용할 수 있으면(전자 발행 PDF) PyMuPDF로 글자와 위치를 그대로 읽는다. OCR을 거치지 않아 빠르고, OCR로 인한 인식 오류가 없다.
- 글자 층이 없거나 글자가 너무 적거나 깨져 있으면(스캔 · 사진) 그때만 OCR한다. 기본 엔진은 **PaddleOCR**(PP-OCRv5 한국어)이며, 더 가벼운 엔진이 필요하면 Tesseract를 쓸 수 있다.

## 시험 결과 (2026-12-08)

Claude Opus가 같은 문서에서 읽은 값을 정답으로 삼았다. 템플릿 방식은 필드별로 추출값이 정답과 일치하는지 확인했다.

| 템플릿 방식 | 가상 청구서 4장 (33칸) | 실제 청구서 사진 3장 (24칸) | 문서당 |
|---|---|---|---|
| PDF 파싱 (글자 층 PDF) | **33 (100%)** | — | 0.4초 |
| PaddleOCR (스캔 PDF) | **33 (100%)** | 20 (83%) | 9초 |
| Tesseract (스캔 PDF) | 33 (100%) | 9 (38%) | 3초 |

- 양식이 일정하고 글자 층을 사용할 수 있으면 파싱만으로 충분하다. 글자 층을 사용할 수 없는 페이지에만 PaddleOCR을 쓴다.
- 실제 사진에서 PaddleOCR이 놓친 4칸 중 3칸은 OCR이 글자를 잘못 읽은 것(상호 2개, 영문 회사명 한 글자)이고, 1칸은 기준 글자 `세액` 자체를 잘못 읽어 못 찾은 것이다.
  실제 청구서 사진에서는 PaddleOCR도 24칸 중 20칸(83%)만 정답과 일치했다. 그래서 **사람이 검토 화면에서 값을 확인**한다.
- 합계를 일부러 틀리게 만든 샘플(gen-04)은 검산에서 「틀림」으로 잡힌다.
- 자세한 대조(그림 위 필드 상자, 필드별 정답과 추출값): `check_templates.py` 실행 뒤 `outbox/_비교/index.html`.

## 빠른 시작

```sh
# 1) inbox/ 에 PDF를 넣는다
./run.sh                 # 전체 추출: inbox/*.pdf → outbox/<이름>.xlsx
./run.sh 세금계산서        # 템플릿: templates/세금계산서.json 으로 inbox/ 전부 → outbox/세금계산서.xlsx + 세금계산서.검토.html
ENGINE=tesseract ./run.sh 상업송장   # Tesseract로
```

`run.sh`는 [uv](https://docs.astral.sh/uv/)로 필요한 패키지를 받아 실행한다(PaddleOCR은 파이썬 3.12).
스크립트는 아래 명령으로 직접 실행할 수도 있다.

```sh
uv run --python 3.12 --with paddlepaddle --with paddleocr template_extract.py run templates/세금계산서.json ./pdfs/ -o 결과.xlsx
uv run template_extract.py run templates/세금계산서.json ./pdfs/ --engine tesseract
uv run pdf_extract.py 문서.pdf                     # 전체 추출(Tesseract)
```

## 사람이 확인하는 흐름

1. `./run.sh 세금계산서` → `outbox/세금계산서.xlsx`와 `outbox/세금계산서.검토.html`.
2. 검토 화면(브라우저로 여는 HTML 한 파일, 인터넷 필요 없음)
   - 왼쪽 문서 목록: 초록 = 문제 없음, 노랑 = 확인 필요(신뢰도 낮음 · 형식 안 맞음 · 검산 틀림), 빨강 = 값 없음, 파랑 = 확인 완료.
     「확인 필요한 것만」으로 거를 수 있고 확인 필요한 문서부터 열린다.
   - 가운데: 쪽 그림 위에 필드마다 찾은 자리를 상자로 표시.
   - 오른쪽: 필드마다 값(고칠 수 있음) · 읽은 글 · 신뢰도 · 찾은 방법 · **원본 확대** · 확인 칸. 값을 고치면 다시 검산한다.
   - 키: J/K 다음 · 이전 문서, Enter 이 문서 확인 완료. 고친 값은 브라우저에 저장된다.
3. 「CSV 내려받기」를 누르면 검토 화면의 값을 CSV 파일로 내려받을 수 있다(Excel로 열 수 있다). 열 `검토`(확인 완료 · 문제 없음(안 봄) · 확인 필요)와 `고친 필드`가 붙는다.

Excel 파일(`.xlsx`)의 `추출` 시트에도 `읽은 방식`(PDF 글자 · OCR), 메모, 검산 결과, `확인할 곳`이 표시된다. 문제가 있는 칸은 노란색, 빈칸은 빨간색으로 표시된다.
`근거` 시트에는 필드마다 원본에서 잘라낸 그림이 붙는다.

## 템플릿 만들기

```sh
uv run template_extract.py design 샘플.pdf     # outbox/샘플.설계.html
```

설계 화면에서 그림 위에 마우스로 영역을 그리면 필드가 생긴다. 단어를 Alt(⌥)+클릭하면 기준 글자로 지정되고, Shift+클릭하면 정렬 기준점으로 지정된다. 「JSON 저장」 → `templates/`에 둔다.
JSON을 직접 써도 된다(`templates/세금계산서.json` 참고).

```json
{
  "name": "세금계산서",
  "pages": "first",
  "fields": [
    {"name": "공급자_등록번호", "type": "bizno", "box": [0, 0, 0.5, 1], "anchor": "등록번호|사업자번호", "direction": "right"},
    {"name": "작성일자", "type": "date", "anchor": "작성일자"},
    {"name": "합계", "type": "number", "anchor": "합계금액|합계"}
  ],
  "checks": [{"name": "합계 = 공급가액 + 세액", "expr": "{합계} == {공급가액} + {세액}"}]
}
```

| 키 | 뜻 |
|---|---|
| `anchor` | 기준 글자. 여러 개를 지정할 때는 `\|`로 구분한다. 그 옆(또는 아래)의 값을 쓴다. 표의 칸을 감지하면 옆 칸이나 아래 칸의 값을 쓴다 |
| `direction` | `auto`(기본: 오른쪽 값이 종류에 맞거나 `기준:` 꼴이면 오른쪽, 아니면 아래) · `right` · `below` |
| `box` | 쪽 크기에 대한 비율 `[x0, y0, x1, y1]`. anchor 없으면 이 영역 안 글이 값, 있으면 기준 글자를 찾을 범위 |
| `pattern` | 정규식. 찾은 글에서 정규식과 일치하는 부분만 뽑는다. 일치하는 부분이 없으면 `box`로 지정한 영역에서 다시 찾고, `box`가 없으면 페이지 전체에서 찾는다 |
| `type` | `text` · `number` · `date` · `bizno`(사업자등록번호, 끝자리 검증 숫자 확인) |
| `nth` · `pick` · `stop` · `lines` · `required` | 몇 번째 기준 글자(-1 마지막) · 오른쪽 맨 끝 값(`last`) · 멈출 글자 · 아래 몇 줄 · 값을 필수로 할지 지정 |
| `align` | 템플릿 전체. 기준점 목록 `[{"text": "기준 글자", "at": [x, y]}]`, 2개 이상 지정한다. 스캔이 밀리거나 크기가 달라도 box를 맞춘다 |
| `checks` | 검산식(사칙연산 · 비교만) |

기준 글자는 OCR이 한 글자 틀려도(`사업자번보`), 좁은 칸에 위아래로 쪼개 써도(`등록 / 번호`) 찾는다.

## 설치

온라인 PC에서 기본 방식인 PaddleOCR을 쓰려면 `uv`만 설치하면 된다. Tesseract를 쓰려면 Tesseract 5와 한국어 데이터가 필요하다
(Windows: UB-Mannheim 설치본에서 Korean 선택, Linux: `apt install tesseract-ocr tesseract-ocr-kor`).

인터넷 없는 PC로 옮길 때(아직 실제 오프라인 PC에서 해 보지 않았다):

1. PaddleOCR 모델: 온라인에서 PaddleOCR을 한 번 실행하면 모델이 `~/.paddlex/official_models/`에 다운로드된다(100MB 안팎). 이 폴더를 대상 PC에서도 같은 경로에 둔다
   (Windows에서는 `%USERPROFILE%\.paddlex` 아래에 `official_models` 폴더를 둔다). 스크립트가 모델 서버 확인을 끈다.
2. 파이썬 패키지: 온라인 PC에서 대상 OS · 파이썬 3.12용으로
   `pip download paddlepaddle paddleocr pymupdf pillow numpy openpyxl pytesseract -d wheels`
   → 대상에서 `pip install --no-index -f wheels paddlepaddle paddleocr pymupdf pillow numpy openpyxl pytesseract`.

## 시험

```sh
uv run --python 3.12 --with paddlepaddle --with paddleocr check_templates.py --engines paddle,tesseract   # 템플릿 방식
uv run --python 3.12 --with paddlepaddle --with 'paddleocr[doc-parser]' check_samples.py --engines tesseract,paddle,paddle-vl   # 전체 추출 엔진 비교
```

- `samples/digital/`: 원본 HTML을 인쇄해 글자 층이 있는 PDF로 만든 가상 청구서 4장. `samples/scan/`: 같은 문서를 그림으로 만든 PDF.
  `samples/truth.json`: 정답.
- 실제 청구서 사진(`inbox/real-*.pdf`)은 저장소에 넣지 않는다. `inbox/real-*.pdf`에 대응하는 원본 사진과 Claude가 읽어 둔 정답이 옆 프로젝트 `../ocr_invoice`에 있으면 실제 청구서 사진도 시험에 포함한다.
- 결과는 `outbox/_비교/`(index.html, template/의 Excel · 검토 화면 · 그림).

## 폴더

```text
pdf_extract.py        전체 추출 + OCR 엔진(글자 층 · PaddleOCR · Tesseract · 기울기 · 괘선 · 표 격자)
template_extract.py   템플릿 모드(run · design), 검토 화면
templates/            템플릿 JSON (세금계산서, 상업송장)
run.sh                inbox/ → outbox/
check_templates.py    템플릿 방식 시험
check_samples.py      전체 추출 엔진 비교 → outbox/_비교/index.html
samples/              가상 샘플과 정답
inbox/ outbox/        넣는 곳 · 나오는 곳(저장소 밖, .gitignore)
AGENTS.md             작업 기록 · 규칙(에이전트용)
```

## 한계

- 템플릿은 양식마다 하나다. `./run.sh 세금계산서`는 inbox/의 PDF 전부를 그 템플릿으로 읽으므로 양식이 섞였으면 폴더를 나눈다. 양식 자동 판별은 아직 없다.
- OCR 결과에서 기준 글자를 찾지 못하면 해당 필드의 값이 비어 있을 수 있다. 빈칸은 빨간색으로 표시되며 검토 화면에서 값을 채울 수 있다.
- 실제 오프라인 Windows · Linux 설치는 아직 해 보지 않았다.
