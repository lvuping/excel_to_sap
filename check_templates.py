#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.10"
# dependencies = ["pymupdf>=1.26", "pytesseract>=0.3.13", "pillow>=10", "numpy>=1.26", "openpyxl>=3.1"]
# ///
"""템플릿 모드 시험: 청구서 샘플을 templates/ 의 세금계산서 · 상업송장 템플릿으로 뽑아 정답과 칸 단위로 대조한다.

  uv run --python 3.12 --with paddlepaddle --with paddleocr check_templates.py --engines paddle,tesseract
  uv run check_templates.py --engines tesseract

방식 세 가지를 같은 정답으로 잰다.
  PDF 파싱   samples/digital/ (글자 층이 있는 PDF, OCR 없이 PyMuPDF로 글자 · 위치를 그대로 읽음)
  <엔진>     samples/scan/ (같은 문서를 그림으로 만든 PDF)과 inbox/real-*.pdf (실제 청구서 사진, 있으면)
정답: 가상 샘플은 samples/truth.json, 실제 사진은 ../ocr_invoice 의 Claude 캐시(같은 사진을 Claude Opus가 읽은 값).
결과: outbox/_비교/template/ (Excel · 검토 화면 · 그림 · result.json) 그리고 outbox/_비교/index.html 의 템플릿 절.
실제 청구서는 터미널에 값을 찍지 않는다. 결과 파일은 이 Mac 밖으로 내보내지 않는다.
"""
from __future__ import annotations

import argparse
import hashlib
import html
import io
import json
import re
import sys
import time
from pathlib import Path

from PIL import Image, ImageDraw

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import template_extract as te  # noqa: E402

SAMPLES = HERE / "samples"
REAL_SRC = HERE.parent / "ocr_invoice" / "samples" / "real"
CACHE = HERE.parent / "ocr_invoice" / "app" / "data" / "ocr-cache"
DEST = HERE / "outbox" / "_비교" / "template"
INDEX = HERE / "outbox" / "_비교" / "index.html"
MAP = {"TI": ("세금계산서", {"작성일자": "doc_date", "승인번호": "doc_no", "공급자_등록번호": "supplier.tax_no", "공급자_상호": "supplier.name",
                         "공급받는자_등록번호": "buyer.tax_no", "공급받는자_상호": "buyer.name", "공급가액": "net_amount",
                         "세액": "tax_amount", "합계": "total_amount"}),
       "CI": ("상업송장", {"송장번호": "doc_no", "송장일자": "doc_date", "공급자": "supplier.name", "공급받는자": "buyer.name",
                       "통화": "currency", "합계": "total_amount"}),
       "RC": ("영수증", {"작성일자": "doc_date", "공급자_등록번호": "supplier.tax_no", "공급자_상호": "supplier.name",
                      "공급받는자": "buyer.name", "합계": "total_amount"})}
LABEL = {"parse": "PDF 파싱(글자 층)", "paddle": "PaddleOCR", "tesseract": "Tesseract"}
COLOR = {"ok": (42, 157, 75), "part": (232, 164, 0), "wrong": (211, 51, 51), "miss": (211, 51, 51)}
KO = {"ok": "맞음", "part": "일부", "wrong": "틀림", "miss": "못 찾음"}


def get(inv, path):
    for p in path.split("."):
        inv = inv[p]
    return inv


def judge(truth, val) -> str:
    if val is None or val == "":
        return "miss"
    if isinstance(truth, (int, float)) and not isinstance(truth, bool):
        return "ok" if isinstance(val, (int, float)) and abs(val - truth) < 0.005 else "wrong"
    v = val.isoformat() if hasattr(val, "isoformat") else str(val)
    a, b = te.norm(truth), te.norm(v)
    return "ok" if a == b else ("part" if a and b and (a in b or b in a) else "wrong")


def show(v) -> str:
    if v is None:
        return ""
    if hasattr(v, "isoformat"):
        return v.isoformat()
    if isinstance(v, float):
        return f"{v:,.2f}"
    if isinstance(v, int):
        return f"{v:,}"
    return str(v)


def samples() -> list[dict]:
    """[{stem, real, truth, files: {method: pdf}}]"""
    truth = json.loads((SAMPLES / "truth.json").read_text(encoding="utf-8"))
    out = [{"stem": s, "real": False, "truth": t, "digital": SAMPLES / "digital" / f"{s}.pdf", "scan": SAMPLES / "scan" / f"{s}.pdf"}
           for s, t in truth.items()]
    for pdf in sorted((HERE / "inbox").glob("real-*.pdf")):
        src = next((p for p in REAL_SRC.glob(pdf.stem + ".*")), None) if REAL_SRC.is_dir() else None
        if not src:
            continue
        cache = CACHE / f"{hashlib.sha256(src.read_bytes()).hexdigest()}-claude-opus-5-5-v3.json"
        if cache.exists():
            out.append({"stem": pdf.stem, "real": True, "truth": json.loads(cache.read_text())["invoice"], "digital": None, "scan": pdf})
    return out


def overlay(rec, res: dict, dest: Path) -> None:
    img = Image.open(io.BytesIO(rec.preview)).convert("RGB")
    k = img.width / rec.size[0]
    dr = ImageDraw.Draw(img)
    for name, fr in rec.fields.items():
        if fr.box and name in res:
            b = [v * k for v in fr.box]
            dr.rectangle([b[0] - 3, b[1] - 3, b[2] + 3, b[3] + 3], outline=COLOR[res[name]], width=3)
            dr.text((b[0], max(0, b[1] - 14)), name, fill=COLOR[res[name]])
    img.save(dest, "JPEG", quality=80)


def run(method: str, engine: str, items: list[dict], key: str) -> dict:
    out = {}
    groups: dict[str, list] = {}
    for it in items:
        if it[key]:
            groups.setdefault(it["truth"]["doc_type"], []).append(it)
    (DEST / method).mkdir(parents=True, exist_ok=True)
    for dt, its in groups.items():
        tname, mp = MAP[dt]
        tpl = te.load_template(HERE / "templates" / f"{tname}.json")
        t0 = time.time()
        recs = te.extract_records(tpl, [it[key] for it in its], engine)
        sec = (time.time() - t0) / max(len(its), 1)
        te.write_records(tpl, recs, DEST / method / f"{tname}.xlsx")
        te.write_review(tpl, recs, DEST / method / f"{tname}.검토.html")
        for it, rec in zip(its, recs):
            res = {f: judge(get(it["truth"], p), rec.fields[f].value) for f, p in mp.items()}
            overlay(rec, res, DEST / method / f"{it['stem']}.jpg")
            out[it["stem"]] = {"template": tname, "real": it["real"], "sec": round(sec, 1), "how": te.how_read(rec),
                               "checks": rec.checks,
                               "fields": [{"name": f, "truth": show(get(it["truth"], p)), "value": show(rec.fields[f].value),
                                           "status": res[f], "method": rec.fields[f].method, "problems": rec.fields[f].problems}
                                          for f, p in mp.items()]}
            ok = sum(s == "ok" for s in res.values())
            bad = [f"{f}:{KO[s]}" for f, s in res.items() if s != "ok"]
            print(f"[{LABEL.get(method, method)}] {it['stem']} ({tname}) {ok}/{len(res)} {' '.join(bad)}", file=sys.stderr)
    return out


def section(result: dict, order: list[str]) -> str:
    def score(m, real):
        rs = [r for r in result.get(m, {}).values() if r["real"] == real]
        ok = sum(f["status"] == "ok" for r in rs for f in r["fields"])
        n = sum(len(r["fields"]) for r in rs)
        sec = sum(r["sec"] for r in rs) / len(rs) if rs else 0
        return ok, n, sec, len(rs)

    rows, verdict = "", []
    for m in order:
        g, r = score(m, False), score(m, True)
        cell = lambda s: (f"<td class={'ok' if s[0] == s[1] else 'wrong'}>{s[0]}/{s[1]} ({s[0] / s[1]:.0%})</td>" if s[1] else "<td>—</td>")
        secs = [s[2] for s in (g, r) if s[3]]
        rows += f"<tr><td>{LABEL.get(m, m)}</td>{cell(g)}{cell(r)}<td>{sum(secs) / len(secs):.1f}초</td></tr>"
        for name, s in (("가상", g), ("실제", r)):
            if s[1]:
                verdict.append(f"{LABEL.get(m, m)} · {name} {s[0]}/{s[1]}")
    stems = []
    for m in order:
        for s in result.get(m, {}):
            if s not in stems:
                stems.append(s)
    per, details = "", ""
    for s in stems:
        per += f"<tr><td><a href='#t-{s}'>{s}</a></td>"
        for m in order:
            r = result.get(m, {}).get(s)
            per += (f"<td class={'ok' if all(f['status'] == 'ok' for f in r['fields']) else 'wrong'}>"
                    f"{sum(f['status'] == 'ok' for f in r['fields'])}/{len(r['fields'])}</td>") if r else "<td>—</td>"
        per += "</tr>"
        ms = [m for m in order if s in result.get(m, {})]
        any_r = result[ms[0]][s]
        figs = "".join(f"<figure><figcaption>{LABEL.get(m, m)} · {result[m][s]['how']}</figcaption>"
                       f"<a href='template/{m}/{s}.jpg'><img src='template/{m}/{s}.jpg'></a></figure>" for m in ms)
        trs = ""
        for i, f in enumerate(any_r["fields"]):
            trs += f"<tr><td>{html.escape(f['name'])}</td><td>{html.escape(f['truth'])}</td>"
            for m in ms:
                g = result[m][s]["fields"][i]
                why = f"{KO[g['status']]} · {g['method']}" + (f" · {', '.join(g['problems'])}" if g["problems"] else "")
                trs += f"<td class={'ok' if g['status'] == 'ok' else ('wrong' if g['status'] == 'part' else 'miss')}>{html.escape(g['value']) or '—'}<br><small>{html.escape(why)}</small></td>"
            trs += "</tr>"
        chk = "".join(f"<p><small>{LABEL.get(m, m)} 검산: " + ", ".join(f"{html.escape(n)} → {'맞음' if ok else ('틀림' if ok is False else '값 없음')}"
                                                                     for n, ok in result[m][s]["checks"]) + "</small></p>" for m in ms if result[m][s]["checks"])
        details += (f"<section id='t-{s}'><h3>{s} — 템플릿 {any_r['template']}</h3><div class=figs>{figs}</div>"
                    f"<table><tr><th>필드</th><th>정답</th>" + "".join(f"<th>{LABEL.get(m, m)}</th>" for m in ms) + f"</tr>{trs}</table>{chk}</section>")
    mh = "".join(f"<th>{LABEL.get(m, m)}</th>" for m in order)
    return f"""<!--TEMPLATE--><section id=template style='border:2px solid #2a62d3;padding:4px 16px;border-radius:6px'>
<h2>템플릿 방식 — 정해진 자리 값만 뽑기 (template_extract.py)</h2>
<p>필드마다 「이 자리의 값」이 정답과 <b>같은지</b> 칸 단위로 대조한다(아래 OCR 엔진 비교의 「값이 Excel 어딘가에 있음」보다 엄격). 띄어쓰기 · 기호는 무시.
PDF 파싱은 같은 가상 문서를 글자 층이 있는 PDF로 만든 것(OCR 안 함), 엔진 줄은 그림으로 만든 스캔 PDF와 실제 사진.
그림의 상자: 초록 맞음 · 노랑 일부 · 빨강 틀림(상자 없는 필드는 못 찾음).
검토 화면: <a href='template/paddle/세금계산서.검토.html'>세금계산서(PaddleOCR)</a> · <a href='template/paddle/상업송장.검토.html'>상업송장(PaddleOCR)</a> · <a href='template/parse/세금계산서.검토.html'>세금계산서(PDF 파싱)</a></p>
<table><tr><th>방식</th><th>가상 4장</th><th>실제 사진 3장</th><th>문서당 시간</th></tr>{rows}</table>
<p><b>요약:</b> {html.escape(' · '.join(verdict))}</p>
<table><tr><th>샘플</th>{mh}</tr>{per}</table>{details}</section><!--/TEMPLATE-->"""


def main() -> None:
    ap = argparse.ArgumentParser(description="템플릿 모드 시험")
    ap.add_argument("--engines", default="paddle,tesseract")
    a = ap.parse_args()
    items = samples()
    result = {"parse": run("parse", "tesseract", items, "digital")}
    order = ["parse"]
    for e in [x.strip() for x in a.engines.split(",") if x.strip()]:
        result[e] = run(e, e, items, "scan")
        order.append(e)
    DEST.mkdir(parents=True, exist_ok=True)
    (DEST / "result.json").write_text(json.dumps(result, ensure_ascii=False, indent=1, default=str), encoding="utf-8")
    frag = section(result, order)
    (DEST / "section.html").write_text(frag, encoding="utf-8")
    if INDEX.exists():
        page = INDEX.read_text(encoding="utf-8")
        if "<!--TEMPLATE-->" in page:
            page = re.sub(r"<!--TEMPLATE-->.*?<!--/TEMPLATE-->", lambda _: frag, page, flags=re.S)
        else:
            i = page.find("</p>") + 4
            page = page[:i] + frag + page[i:]
        INDEX.write_text(page, encoding="utf-8")
        print(f"-> {INDEX} (템플릿 절)", file=sys.stderr)
    print(f"-> {DEST}", file=sys.stderr)


if __name__ == "__main__":
    main()
