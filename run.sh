#!/bin/sh
# inbox/ 에 PDF를 넣고 ./run.sh 를 실행하면 outbox/ 에 같은 이름의 Excel(.xlsx)이 생긴다.
#   ./run.sh                 PaddleOCR(기본, 한글에 강함)
#   ENGINE=tesseract ./run.sh  Tesseract(가볍고 빠름, 한글 약함)
# 이미 만든 Excel이 PDF보다 새것이면 건너뛴다. 다시 만들려면 ./run.sh --force
#
# 폴더 감시(켜 두면 들어오는 문서를 바로 정리):
#   ./run.sh watch           watch/inbox 에 넣은 문서를 읽어 watch/정리.xlsx 에 한 행씩 쌓고 원본은 watch/done 으로
#   ./run.sh demo            시연: 실시간 화면(http://127.0.0.1:1978)을 열고 가상 문서를 차례로 넣는다
#   ./run.sh watch --inbox 받은문서 --excel 결과/정리.xlsx   (옵션은 uv run watch.py --help)
#   폴더 감시 · 시연은 OCR에 PaddleOCR만 쓴다. 환경 변수 ENGINE 값은 무시한다
#
# 템플릿 모드(정해진 자리 값만, PDF 하나 = Excel 한 행):
#   ./run.sh 세금계산서        templates/세금계산서.json 으로 inbox/ 의 모든 PDF → outbox/세금계산서.xlsx
#   ./run.sh 내양식.json       템플릿 파일 경로도 된다. 템플릿 만들기: uv run template_extract.py design 샘플.pdf
cd "$(dirname "$0")" || exit 1
mkdir -p inbox outbox
force=0; [ "$1" = "--force" ] && force=1
engine="${ENGINE:-paddle}"
case "$engine" in
  paddle|paddle-vl) runner="uv run --quiet --python 3.12 --with paddlepaddle --with paddleocr[doc-parser]" ;;
  *) runner="uv run --quiet" ;;
esac
case "$1" in
  watch|demo) mode="$1"; shift; exec uv run --quiet --python 3.12 watch.py "$mode" "$@" ;;
esac
if [ -n "$1" ] && [ "$1" != "--force" ]; then
  tpl="$1"; [ -f "$tpl" ] || tpl="templates/$1.json"
  if [ ! -f "$tpl" ]; then
    echo "템플릿이 없습니다: $1  (templates/: $(ls templates 2>/dev/null | sed 's/\.json$//' | tr '\n' ' '))"; exit 1
  fi
  name=$(basename "${tpl%.json}")
  exec $runner template_extract.py run "$tpl" inbox --engine "$engine" -o "outbox/${name}.xlsx"
fi
total=0; made=0; skipped=0; failed=0
for f in inbox/*.pdf inbox/*.PDF; do
  [ -e "$f" ] || continue
  total=$((total + 1))
  out="outbox/$(basename "${f%.*}").xlsx"
  if [ $force = 0 ] && [ "$out" -nt "$f" ]; then
    skipped=$((skipped + 1)); continue
  fi
  if $runner pdf_extract.py "$f" --engine "$engine" -o "$out"; then made=$((made + 1)); else failed=$((failed + 1)); fi
done
if [ $total = 0 ]; then
  echo "inbox/ 에 PDF를 넣어 주세요."
else
  echo "PDF ${total}개 (${engine}): 새로 만듦 ${made}, 이미 있어 건너뜀 ${skipped}, 실패 ${failed} → outbox/"
fi
