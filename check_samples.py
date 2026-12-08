#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.10"
# dependencies = ["pymupdf>=1.26", "pytesseract>=0.3.13", "pillow>=10", "numpy>=1.26", "openpyxl>=3.1"]
# ///
"""ocr_invoice 샘플을 정답(같은 사진을 Claude Opus가 읽은 캐시)과 대조해 무엇이 맞고 틀렸는지 HTML로 보여 준다.

  uv run check_samples.py                                   # Tesseract만
  uv run --with paddlepaddle --with paddleocr check_samples.py --engines tesseract,paddle
  →  outbox/_비교/index.html (inbox/의 샘플 PDF를 엔진마다 다시 읽는다)
실제 청구서 내용이 들어가므로 결과는 이 Mac 밖으로 내보내지 않는다.
"""
from __future__ import annotations

import difflib
import hashlib
import html
import json
import re
import sys
import time
from pathlib import Path

import openpyxl
from PIL import Image, ImageDraw

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import pdf_extract as pe  # noqa: E402

SAMPLES = HERE.parent / "ocr_invoice" / "samples"
CACHE = HERE.parent / "ocr_invoice" / "app" / "data" / "ocr-cache"
OUTBOX, INBOX = HERE / "outbox", HERE / "inbox"
DEST = OUTBOX / "_비교"
MON = "JAN FEB MAR APR MAY JUN JUL AUG SEP OCT NOV DEC".split()


def norm(s) -> str:
    return re.sub(r"[^0-9a-z가-힣]", "", str(s).lower())


def partial(a: str, b: str) -> float:
    """a(정답)가 b 안의 어느 부분과 가장 비슷한지 0~1."""
    if not a or not b:
        return 0.0
    if len(b) <= len(a):
        return difflib.SequenceMatcher(None, a, b).ratio()
    return max(difflib.SequenceMatcher(None, a, b[i:i + len(a)]).ratio() for i in range(len(b) - len(a) + 1))


def cells_of(xlsx: Path) -> list[str]:
    wb = openpyxl.load_workbook(xlsx)
    out = []
    for ws in wb.worksheets:
        if ws.title in ("요약", "단어"):
            continue
        for r in ws.iter_rows(values_only=True):
            vals = [v for v in r[(4 if ws.title == "본문" else 0):] if v is not None]
            out += [str(v) for v in vals]
            if len(vals) > 1:
                out.append(" ".join(str(v) for v in vals))  # 칸에 걸쳐 나뉜 값도 찾게 한 줄 전체도
    return out


def judge(kind: str, truth, cells: list[str]) -> tuple[str, str]:
    """('ok' | 'wrong' | 'miss', Tesseract가 읽은 가장 가까운 글)"""
    if kind == "num":
        target = float(truth)
        for c in cells:
            for t in re.findall(r"\d[\d,]*(?:\.\d+)?", c):
                try:
                    if abs(float(t.replace(",", "")) - target) < 0.005 and (t.count(",") == 0 or re.fullmatch(r"\d{1,3}(,\d{3})+(\.\d+)?", t)):
                        return "ok", t
                except ValueError:
                    pass
        key = re.sub(r"\D", "", f"{target:.2f}".rstrip("0").rstrip("."))
        pool = [(t, re.sub(r"\D", "", t)) for c in cells for t in re.findall(r"[\d][\d,.\s]*[\d]|\d", c)]
        best = max(pool, key=lambda p: difflib.SequenceMatcher(None, key, p[1]).ratio(), default=None)
        if best and difflib.SequenceMatcher(None, key, best[1]).ratio() >= 0.6:
            return "wrong", best[0]
        return "miss", ""
    variants = [truth]
    if kind == "date":
        y, m, d = truth.split("-")
        variants = [y + m + d, f"{y}년{int(m)}월{int(d)}일", f"{int(d)}{MON[int(m)-1]}{y}", f"{MON[int(m)-1]}{int(d)}{y}"]
    nv = [norm(v) for v in variants]
    for c in cells:
        if any(v and v in norm(c) for v in nv):
            return "ok", c
    best, score = "", 0.0
    for c in cells:
        s = max(partial(v, norm(c)) for v in nv)
        if s > score:
            best, score = c, s
    return ("wrong", best) if score >= 0.5 else ("miss", "")


def fields(inv: dict) -> list[tuple[str, str, object, str]]:
    """(묶음, 항목, 정답, 종류)"""
    f = [("날짜 · 번호", "작성일자", inv["doc_date"], "date")]
    if inv["doc_no"]:
        f.append(("날짜 · 번호", "문서 번호", inv["doc_no"], "id"))
    for who, ko in (("supplier", "공급자"), ("buyer", "공급받는자")):
        if inv[who]["tax_no"]:
            f.append(("날짜 · 번호", f"{ko} 사업자번호", inv[who]["tax_no"], "id"))
    for who, ko in (("supplier", "공급자"), ("buyer", "공급받는자")):
        f.append(("상호", f"{ko} 상호", inv[who]["name"], "text"))
    for k, ko in (("net_amount", "공급가액"), ("tax_amount", "세액"), ("total_amount", "합계")):
        if inv[k]:
            f.append(("합계 금액", ko, inv[k], "num"))
    for i, it in enumerate(inv["items"], 1):
        f.append(("품목명", f"품목 {i}", it["description"], "text"))
        if it["unit_price"]:
            f.append(("품목 단가 · 금액", f"품목 {i} 단가", it["unit_price"], "num"))
        f.append(("품목 단가 · 금액", f"품목 {i} 금액", it["amount"], "num"))
    return f


def overlay(page: pe.PageResult, dpi: int, png: Path) -> dict:
    """처리한 그림 위에 단어 상자(신뢰도 색)와 찾은 표 괘선을 그린다."""
    k = dpi / 72
    rgb = page.image.convert("RGB")
    d = ImageDraw.Draw(rgb, "RGBA")
    for x0, y0, x1, y1 in page.rules:
        d.line([(x0, y0), (x1, y1)], fill=(40, 90, 255, 200), width=4)
    bands = {"green": 0, "yellow": 0, "red": 0}
    for w in page.words:
        if w.conf is None:  # 신뢰도를 주지 않는 엔진(paddle-vl): 보라
            d.rectangle([w.x0 * k, w.y0 * k, w.x1 * k, w.y1 * k], outline=(140, 60, 200, 255), width=3)
            continue
        c = w.conf
        band, col = ("green", (0, 170, 60)) if c >= 80 else ("yellow", (240, 170, 0)) if c >= 60 else ("red", (230, 30, 30))
        bands[band] += 1
        d.rectangle([w.x0 * k, w.y0 * k, w.x1 * k, w.y1 * k], outline=col + (255,), fill=col + (45,), width=3)
    rgb.thumbnail((1400, 1400 * 3))
    rgb.save(png)
    return bands


def run_engine(engine: str, pdfs: list[Path], fresh: bool) -> dict[str, dict]:
    """한 엔진으로 샘플 PDF를 읽어 xlsx · 겹친 그림을 만들고 쪽마다 걸린 시간을 잰다.
    --fresh가 아니면 이미 만든 결과(_runs.json)는 다시 쓴다."""
    from concurrent.futures import ThreadPoolExecutor

    opt = pe.Options(engine=engine, keep_images=True, ocr="always")
    out_dir = DEST / engine
    out_dir.mkdir(parents=True, exist_ok=True)
    saved_f = out_dir / "_runs.json"
    saved = json.loads(saved_f.read_text()) if saved_f.exists() and not fresh else {}
    res = {}
    for pdf in pdfs:
        if pdf.stem in saved and (out_dir / f"{pdf.stem}.xlsx").exists():
            res[pdf.stem] = {**saved[pdf.stem], "xlsx": out_dir / f"{pdf.stem}.xlsx"}
    pdfs = [p for p in pdfs if p.stem not in res]
    if not pdfs:
        print(f"[{engine}] 이전 결과 사용", file=sys.stderr)
        return res
    with ThreadPoolExecutor(max_workers=1) as pool:
        if engine in ("paddle", "paddle-vl"):  # 모델 올리는 시간은 따로(첫 샘플 시간에 섞이지 않게)
            t = time.time()
            pe.paddle_rotation(Image.new("L", (64, 64), 255))
            if engine == "paddle":
                pe._paddle(opt)
            else:
                pe.ocr_paddle_vl(Image.new("L", (64, 64), 255), opt)
            print(f"[{engine}] 모델 올림 {time.time() - t:.1f}초", file=sys.stderr)
        for pdf in pdfs:
            t = time.time()
            d = pe.extract(pdf, opt, pool)
            sec = time.time() - t
            xlsx = out_dir / f"{pdf.stem}.xlsx"
            pe.write_xlsx([d], xlsx, opt, True, 60, False)
            bands = overlay(d.pages[0], opt.dpi, out_dir / f"{pdf.stem}.png")
            res[pdf.stem] = {"xlsx": xlsx, "sec": sec, "bands": bands}
            saved[pdf.stem] = {"sec": sec, "bands": bands}
            saved_f.write_text(json.dumps(saved, ensure_ascii=False))
            print(f"[{engine}] {pdf.stem}: {sec:.1f}초", file=sys.stderr)
    return res


def main() -> None:
    import argparse

    ap = argparse.ArgumentParser(description="ocr_invoice 샘플로 OCR 엔진 비교")
    ap.add_argument("--engines", default="tesseract", help="쉼표로, 예: tesseract,paddle,paddle-vl")
    ap.add_argument("--fresh", action="store_true", help="이전 결과를 쓰지 않고 다시 읽는다")
    a = ap.parse_args()
    engines = [e.strip() for e in a.engines.split(",") if e.strip()]
    DEST.mkdir(parents=True, exist_ok=True)
    imgs = sorted((SAMPLES / "generated").glob("*.png")) + sorted((SAMPLES / "real").glob("*.jpeg"))
    imgs = [i for i in imgs if (INBOX / f"{i.stem}.pdf").exists()]
    if not imgs:
        raise SystemExit("inbox/에 샘플 PDF가 없습니다.")
    runs = {e: run_engine(e, [INBOX / f"{i.stem}.pdf" for i in imgs], a.fresh) for e in engines}

    mark = {"ok": ("맞음", "ok"), "wrong": ("틀림", "wrong"), "miss": ("못 찾음", "miss")}
    cats = ("날짜 · 번호", "합계 금액", "품목 단가 · 금액", "상호", "품목명")
    sections, report = [], {}
    agg = {e: {"gen": {c: [0, 0] for c in cats}, "real": {c: [0, 0] for c in cats}, "sec": []} for e in engines}
    head_rows = []
    for img in imgs:
        sha = hashlib.sha256(img.read_bytes()).hexdigest()
        inv = json.loads((CACHE / f"{sha}-claude-opus-5-5-v3.json").read_text())["invoice"]
        kind_ = "real" if img.parent.name == "real" else "gen"
        flds = fields(inv)
        per = {}
        for e in engines:
            r = runs[e][img.stem]
            cells = cells_of(r["xlsx"])
            per[e] = [judge(k, t, cells) for _, _, t, k in flds]
            agg[e]["sec"].append(r["sec"])
            for (g, *_), (st, _) in zip(flds, per[e]):
                agg[e][kind_][g][0] += st == "ok"
                agg[e][kind_][g][1] += 1
        report[img.stem] = {"real": kind_ == "real", "fields": [
            {"group": g, "label": l, "truth": t, **{e: {"status": per[e][i][0], "got": per[e][i][1]} for e in engines}}
            for i, (g, l, t, _) in enumerate(flds)],
            "sec": {e: round(runs[e][img.stem]["sec"], 1) for e in engines},
            "bands": {e: runs[e][img.stem]["bands"] for e in engines}}
        head_rows.append(f"<tr><td><a href='#{img.stem}'>{img.stem}</a></td>" + "".join(
            f"<td>{sum(s == 'ok' for s, _ in per[e])}/{len(flds)} · {runs[e][img.stem]['sec']:.1f}초</td>" for e in engines) + "</tr>")
        trs = ""
        for i, (g, l, t, k) in enumerate(flds):
            truth = f"{t:,.2f}".rstrip("0").rstrip(".") if k == "num" else str(t)
            trs += f"<tr><td>{html.escape(g)}</td><td>{html.escape(l)}</td><td>{html.escape(truth)}</td>"
            for e in engines:
                st, got = per[e][i]
                trs += f"<td class={mark[st][1]}>{html.escape(got[:70]) or '—'}<br><small>{mark[st][0]}</small></td>"
            trs += "</tr>"
        figs = "".join(f"<figure><figcaption>{e} · {runs[e][img.stem]['sec']:.1f}초</figcaption>"
                       f"<a href='{e}/{img.stem}.png'><img src='{e}/{img.stem}.png'></a></figure>" for e in engines)
        sections.append(f"<section id='{img.stem}'><h2>{img.stem}</h2><div class=figs>{figs}</div>"
                        f"<table><tr><th>묶음</th><th>항목</th><th>정답 (Claude)</th>"
                        + "".join(f"<th>{e}</th>" for e in engines) + f"</tr>{trs}</table></section>")

    cat_rows = ""
    for kind_, ko in (("gen", "가상 4장"), ("real", "실제 사진 3장")):
        for c in cats:
            cat_rows += f"<tr><td>{ko}</td><td>{c}</td>" + "".join(
                f"<td>{agg[e][kind_][c][0]}/{agg[e][kind_][c][1]}</td>" for e in engines) + "</tr>"
    sec_row = "<tr><td colspan=2>쪽당 평균 시간</td>" + "".join(
        f"<td>{sum(agg[e]['sec']) / len(agg[e]['sec']):.1f}초</td>" for e in engines) + "</tr>"
    eh = "".join(f"<th>{e}</th>" for e in engines)
    frag = DEST / "template" / "section.html"  # check_templates.py가 만든 템플릿 방식 절
    template_part = frag.read_text(encoding="utf-8") if frag.exists() else ""
    page = f"""<!doctype html><html lang=ko><meta charset=utf-8><title>OCR 엔진 비교</title><style>
body{{font:14px -apple-system,"Apple SD Gothic Neo","Malgun Gothic",sans-serif;margin:24px;color:#222}}
table{{border-collapse:collapse;margin:8px 0}} td,th{{border:1px solid #ddd;padding:4px 8px;vertical-align:top}} th{{background:#f3f3f3}}
td.ok{{background:#e3f6e8}} td.wrong{{background:#fff1cc}} td.miss{{background:#fde0e0}} small{{color:#777}}
.figs{{display:flex;gap:12px;flex-wrap:wrap}} figure{{margin:0}} figure img{{width:520px;border:1px solid #ccc}} section{{margin:36px 0}} td.miss{{background:#fde0e0}}
</style><h1>PDF → Excel 추출 비교 (정답 = 같은 사진을 Claude Opus가 읽은 값)</h1>
<p>그림: 초록 = 신뢰도 80 이상, 노랑 = 60–80, 빨강 = 60 미만, 보라 = 신뢰도를 주지 않는 엔진의 글 덩어리, 파란 선 = 찾은 표 괘선. 「맞음」은 값이 Excel 어딘가에 정확히 있다는 뜻(칸 위치는 안 봄, 띄어쓰기 · 기호는 무시).</p>
{template_part}<h2>OCR 엔진 비교 — 전체 추출(pdf_extract.py)</h2>
<table><tr><th colspan=2>묶음</th>{eh}</tr>{cat_rows}{sec_row}</table>
<table><tr><th>샘플</th>{eh}</tr>{''.join(head_rows)}</table>{''.join(sections)}</html>"""
    (DEST / "index.html").write_text(page, encoding="utf-8")
    (DEST / "result.json").write_text(json.dumps(report, ensure_ascii=False, indent=1, default=str), encoding="utf-8")
    print(f"-> {DEST / 'index.html'}", file=sys.stderr)


if __name__ == "__main__":
    main()
