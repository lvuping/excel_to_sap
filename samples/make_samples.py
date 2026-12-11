#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.10"
# dependencies = ["pymupdf>=1.26", "pillow>=10", "numpy>=1.26"]
# ///
"""시연 · 시험용 가상 문서 만들기: samples/src/*.html → samples/digital/*.pdf(글자 층) · samples/scan/*.pdf(그림) · truth.json.

  uv run samples/make_samples.py          # gen-05 이후 가상 문서를 다시 만든다(gen-01~04는 건드리지 않는다)

gen-01~04와 같은 모양의 세금계산서 · 상업송장에, 같은 회사가 받는 간이 영수증을 더한다.
digital은 HTML을 기울임 없이 인쇄한 PDF, scan은 같은 HTML을 조금 기울여 찍은 그림을 넣은 PDF다(헤드리스 Chrome).
photo/에는 흐릿하고 거칠게 찍은 사진 한 장을 만든다(OCR 신뢰도가 낮은 칸을 보이는 시연용, 무작위 씨앗 고정).
회사 · 번호 · 주소는 모두 지어낸 것이다. 사업자등록번호는 검증 숫자만 맞춘 가짜 번호다.
"""
from __future__ import annotations

import html
import io
import json
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import pymupdf
from PIL import Image, ImageChops, ImageFilter

HERE = Path(__file__).resolve().parent
BUYER = {"name": "코웨이엔텍", "tax_no": "2338109371", "addr": "(샘플) 경기도 평택시 데모로 12", "biz": ("제조업", "수처리설비")}


def bizno(head: str) -> str:
    """앞 9자리에 검증 숫자를 붙인다(국세청 사업자등록번호 규칙)."""
    w = [1, 3, 7, 1, 3, 7, 1, 3, 5]
    s = sum(int(head[i]) * w[i] for i in range(9)) + int(head[8]) * 5 // 10
    return head + str((10 - s % 10) % 10)


def dash(n: str) -> str:
    return f"{n[:3]}-{n[3:5]}-{n[5:]}"


def won(v) -> str:
    return f"{v:,.0f}"


# ---------------------------------------------------------------- 문서 내용
TI = [  # 전자세금계산서
    {"stem": "gen-05-tax-invoice-seum-electric", "date": "2026-12-01", "no": "20261201-41000077-71402215", "rot": -0.6,
     "sup": {"name": "세움전기 주식회사", "tax_no": bizno("124815503"), "ceo": "이세움", "addr": "(샘플) 경기도 화성시 전력로 31",
             "biz": ("건설업", "전기공사")},
     "items": [("수배전반 정기 점검", "", "식", 1, 450000), ("배선용 차단기 교체", "3P 100AF", "EA", 6, 58000),
               ("접지 저항 측정", "", "식", 1, 120000)]},
    {"stem": "gen-06-tax-invoice-nuri-chemical", "date": "2026-12-02", "no": "20261202-41000077-38817406", "rot": -1.1,
     "sup": {"name": "누리화학 주식회사", "tax_no": bizno("312866021"), "ceo": "정누리", "addr": "(샘플) 충청남도 아산시 화학단지길 7",
             "biz": ("제조업", "수처리약품")},
     "items": [("응집제 PAC 17%", "20kg", "통", 50, 18500), ("소포제", "18L", "통", 4, 96000)]},
    {"stem": "gen-07-tax-invoice-haram-tools", "date": "2026-12-03", "no": "20261203-41000077-50093318", "rot": -0.4,
     "sup": {"name": "하람공구상사", "tax_no": bizno("125078842"), "ceo": "최하람", "addr": "(샘플) 경기도 평택시 공구상가 2동 14호",
             "biz": ("도소매", "산업용공구")},
     "items": [("토크 렌치", "40~200N·m", "EA", 2, 168000), ("육각 렌치 세트", "9종", "SET", 5, 23000),
               ("전동 드릴 배터리", "18V 5.0Ah", "EA", 4, 89000), ("안전 장갑", "코팅", "타", 20, 9500),
               ("절삭유", "4L", "통", 3, 31000)]},
    {"stem": "gen-08-tax-invoice-donghae-pack", "date": "2026-12-04", "no": "20261204-41000077-66250791", "rot": -0.9,
     "sup": {"name": "동해포장 주식회사", "tax_no": bizno("609814427"), "ceo": "한동해", "addr": "(샘플) 경상남도 김해시 포장로 103",
             "biz": ("제조업", "골판지상자")},
     "items": [("골판지 상자", "600×400×400", "EA", 300, 1850), ("완충재(에어캡)", "1m×50m", "롤", 12, 24000)]},
]
CI = [  # 상업송장
    {"stem": "gen-09-commercial-invoice-orient-pump", "no": "OP-2612-031", "date_text": "05 Dec 2026", "date": "2026-12-05",
     "cur": "JPY", "rot": -0.7, "sup": "ORIENT PUMP INDUSTRIAL CO., LTD.", "sup_addr": "Higashiosaka, Osaka, Japan",
     "sup_line": "3-14-2 Takaida, Higashiosaka-shi, Osaka 577-0066, Japan · TEL +81-6-0000-0000",
     "terms": "CIF Busan · T/T 60 days", "origin": "Japan · Packing: 2 wooden cases · Gross weight 286 kg",
     "sign": "K. Tanaka",
     "items": [("Centrifugal pump, end suction", "OP-65E", 2, "SET", 685000), ("Mechanical seal kit", "MS-65", 6, "SET", 42000),
               ("Impeller, bronze", "IMP-65B", 2, "PCS", 118000)]},
    {"stem": "gen-10-commercial-invoice-meridian", "no": "MF-26-1187", "date_text": "December 7, 2026", "date": "2026-12-07",
     "cur": "EUR", "rot": -0.3, "sup": "MERIDIAN FILTRATION GMBH", "sup_addr": "Stuttgart, Germany",
     "sup_line": "Industriestrasse 21, 70565 Stuttgart, Germany · TEL +49-711-0000-000",
     "terms": "FCA Stuttgart · T/T in advance", "origin": "Germany · Packing: 1 pallet · Gross weight 94 kg",
     "sign": "M. Keller",
     "items": [("Membrane filter cartridge, 0.2 µm", "MFC-20", 24, "PCS", 64.5), ("Filter housing, SS316", "FH-4", 2, "PCS", 812.0)]},
]
RC = [  # 간이 영수증
    {"stem": "gen-11-receipt-woori-hardware", "no": "0042", "date": "2026-12-05", "rot": -1.3,
     "sup": {"name": "우리철물", "tax_no": bizno("125260318"), "ceo": "박우리", "addr": "(샘플) 경기도 평택시 중앙시장길 5",
             "biz": ("도소매", "철물")},
     "items": [("12/5", "앵커 볼트 M12", 40, 1200), ("12/5", "케이블 타이 300mm", 10, 3500), ("12/5", "실리콘(투명)", 6, 5500)]},
    {"stem": "gen-12-receipt-daon-restaurant", "no": "1208", "date": "2026-12-08", "rot": -0.5,
     "sup": {"name": "다온식당", "tax_no": bizno("125371164"), "ceo": "김다온", "addr": "(샘플) 경기도 평택시 데모로 20",
             "biz": ("음식점업", "한식")},
     "items": [("12/8", "점심 정식(설비 점검 지원 인력)", 8, 11000), ("12/8", "음료", 8, 2000)]},
]

# ---------------------------------------------------------------- HTML (gen-01~04와 같은 스타일)
TI_CSS = """
  body{margin:0;background:#e9e6df;font-family:"Apple SD Gothic Neo","Noto Sans KR",sans-serif}
  .paper{width:980px;margin:30px auto;background:#fff;padding:28px 30px;box-shadow:0 6px 24px rgba(0,0,0,.25);transform:rotate(__ROT__deg)}
  h1{text-align:center;color:#c0392b;font-size:28px;letter-spacing:6px;margin:4px 0 14px}
  table{border-collapse:collapse;width:100%;font-size:13px;color:#222}
  td,th{border:1.5px solid #d35454;padding:5px 6px;text-align:center}
  th{background:#fdf0ef;color:#b03a2e;font-weight:600}
  .l{text-align:left}.r{text-align:right}.sup th{background:#fdf0ef}.buy td,.buy th{border-color:#3a6fb0}.buy th{background:#eef3fb;color:#2c5a93}
  .meta{display:flex;justify-content:space-between;font-size:13px;margin-bottom:6px;color:#444}
  """
BTH = 'style="color:#2c5a93;background:#eef3fb;border-color:#3a6fb0"'
BTD = 'style="border-color:#3a6fb0"'


def e(s) -> str:
    return html.escape(str(s))


def ti_html(d: dict) -> tuple[str, dict]:
    s, b = d["sup"], BUYER
    rows, net, tax = [], 0, 0
    m, dd = d["date"][5:7].lstrip("0"), d["date"][8:10].lstrip("0")
    for name, spec, unit, q, price in d["items"]:
        amt = q * price
        t = amt // 10
        net, tax = net + amt, tax + t
        rows.append(f'<tr><td>{m}</td><td>{dd}</td><td class="l">{e(name)}</td><td>{e(spec)}</td><td>{e(unit)}</td>'
                    f'<td class="r">{q:,}</td><td class="r">{won(price)}</td><td class="r">{won(amt)}</td><td class="r">{won(t)}</td><td></td></tr>')
    rows.append("<tr>" + "<td>&nbsp;</td>" + "<td></td>" * 9 + "</tr>")
    total = net + tax
    page = f"""<!doctype html><html><head><meta charset="utf-8"><style>{TI_CSS.replace("__ROT__", str(d["rot"]))}</style></head><body><div class="paper">
  <h1>전자세금계산서</h1>
  <div class="meta"><span>승인번호 {d["no"]}</span><span>(공급받는자 보관용)</span></div>
  <table><tr>
   <th rowspan="4" style="width:22px">공<br>급<br>자</th><th>등록번호</th><td colspan="3">{dash(s["tax_no"])}</td>
   <th rowspan="4" style="width:22px;color:#2c5a93;background:#eef3fb;border-color:#3a6fb0">공<br>급<br>받<br>는<br>자</th><th {BTH}>등록번호</th><td colspan="3" {BTD}>{dash(b["tax_no"])}</td></tr>
  <tr><th>상호</th><td>{e(s["name"])}</td><th>성명</th><td>{e(s["ceo"])}</td>
      <th {BTH}>상호</th><td {BTD}>{e(b["name"])}</td><th {BTH}>성명</th><td {BTD}>(생략)</td></tr>
  <tr><th>사업장</th><td colspan="3" class="l">{e(s["addr"])}</td><th {BTH}>사업장</th><td colspan="3" class="l" {BTD}>{e(b["addr"])}</td></tr>
  <tr><th>업태</th><td>{e(s["biz"][0])}</td><th>종목</th><td>{e(s["biz"][1])}</td>
      <th {BTH}>업태</th><td {BTD}>{e(b["biz"][0])}</td><th {BTH}>종목</th><td {BTD}>{e(b["biz"][1])}</td></tr>
  </table>
  <table style="margin-top:-1.5px"><tr><th>작성일자</th><th>공급가액</th><th>세액</th><th>수정사유</th></tr>
  <tr><td>{d["date"]}</td><td class="r">{won(net)}</td><td class="r">{won(tax)}</td><td></td></tr></table>
  <table style="margin-top:-1.5px"><tr><th>월</th><th>일</th><th>품목</th><th>규격</th><th>단위</th><th>수량</th><th>단가</th><th>공급가액</th><th>세액</th><th>비고</th></tr>{"".join(rows)}</table>
  <table style="margin-top:-1.5px"><tr><th>합계금액</th><th>현금</th><th>수표</th><th>어음</th><th>외상미수금</th><th rowspan="2">이 금액을 (청구) 함</th></tr>
  <tr><td class="r"><b>{won(total)}</b></td><td></td><td></td><td></td><td class="r">{won(total)}</td></tr></table>
  </div></body></html>"""
    truth = {"doc_type": "TI", "doc_date": d["date"], "doc_no": d["no"], "supplier": {"name": s["name"], "tax_no": s["tax_no"]},
             "buyer": {"name": b["name"], "tax_no": b["tax_no"]}, "currency": "KRW", "net_amount": net, "tax_amount": tax,
             "total_amount": total,
             "items": [{"description": n, "quantity": q, "unit": u, "unit_price": p, "amount": q * p} for n, _, u, q, p in d["items"]],
             "warnings": []}
    return page, truth


CI_CSS = """
 body{margin:0;background:#dcdcdc;font-family:Arial,Helvetica,sans-serif}
 .paper{width:900px;margin:30px auto;background:#fff;padding:36px 40px;box-shadow:0 6px 24px rgba(0,0,0,.25);transform:rotate(__ROT__deg);color:#111}
 h1{text-align:center;font-size:30px;letter-spacing:4px;margin:0 0 4px} .co{text-align:center;font-size:13px;color:#333;margin-bottom:18px}
 table{border-collapse:collapse;width:100%;font-size:13px} td,th{border:1px solid #333;padding:6px 8px} th{background:#f1f1f1}
 .r{text-align:right}.c{text-align:center}.box td{vertical-align:top;height:70px}
 """


def money(v: float, cur: str) -> str:
    return f"{v:,.0f}" if cur == "JPY" else f"{v:,.2f}"


def ci_html(d: dict) -> tuple[str, dict]:
    cur, rows, total = d["cur"], [], 0.0
    for i, (desc, model, q, unit, price) in enumerate(d["items"], 1):
        amt = round(q * price, 2)
        total += amt
        rows.append(f'<tr><td class="c">{i}</td><td>{e(desc)}</td><td>{e(model)}</td><td class="r">{q:,}</td><td class="c">{unit}</td>'
                    f'<td class="r">{money(price, cur)}</td><td class="r">{money(amt, cur)}</td></tr>')
    total = round(total, 2)
    inco = d["terms"].split()[0]
    page = f"""<!doctype html><html><head><meta charset="utf-8"><style>{CI_CSS.replace("__ROT__", str(d["rot"]))}</style></head><body><div class="paper">
 <h1>COMMERCIAL INVOICE</h1>
 <div class="co"><b>{e(d["sup"])}</b> (sample)<br>{e(d["sup_line"])}</div>
 <table class="box"><tr><td style="width:50%"><b>Shipper / Exporter</b><br>{e(d["sup"])}<br>{e(d["sup_addr"])}</td><td><b>Invoice No. &amp; Date</b><br>{d["no"]}<br>{d["date_text"]}</td></tr>
 <tr><td><b>For account &amp; risk of Messrs. (Consignee)</b><br>BEREX Tech co., Ltd<br>(sample) Pyeongtaek, Gyeonggi-do, Korea</td><td><b>Terms of delivery and payment</b><br>{e(d["terms"])}<br>Currency: {cur}</td></tr></table>
 <table style="margin-top:14px"><tr><th>No.</th><th>Description of Goods</th><th>Model</th><th>Q'ty</th><th>Unit</th><th>Unit Price ({cur})</th><th>Amount ({cur})</th></tr>
 {"".join(rows)}
 <tr><td colspan="6" class="r"><b>TOTAL ({inco})</b></td><td class="r"><b>{cur} {money(total, cur)}</b></td></tr></table>
 <p style="font-size:12px;margin-top:22px">Country of origin: {e(d["origin"])}</p>
 <p style="text-align:right;margin-top:40px;font-size:13px">{e(d["sup"])}<br><span style="font-family:'Brush Script MT',cursive;font-size:26px">{e(d["sign"])}</span><br>Authorized signature</p>
 </div></body></html>"""
    truth = {"doc_type": "CI", "doc_date": d["date"], "doc_no": d["no"], "supplier": {"name": d["sup"], "tax_no": ""},
             "buyer": {"name": "BEREX Tech co., Ltd", "tax_no": ""}, "currency": cur, "net_amount": total, "tax_amount": 0,
             "total_amount": int(total) if total == int(total) else total,
             "items": [{"description": a, "quantity": q, "unit": u, "unit_price": p, "amount": round(q * p, 2)} for a, _, q, u, p in d["items"]],
             "warnings": []}
    return page, truth


RC_CSS = """
 body{margin:0;background:#e4e1da;font-family:"Apple SD Gothic Neo","Noto Sans KR",sans-serif}
 .paper{width:560px;margin:30px auto;background:#fffdf8;padding:26px 28px 30px;box-shadow:0 6px 24px rgba(0,0,0,.25);transform:rotate(__ROT__deg);color:#1d2b4f}
 h1{text-align:center;font-size:30px;letter-spacing:14px;margin:2px 0 10px;color:#1d3f8f}
 .no{text-align:right;font-size:12px;color:#555}
 .to{font-size:17px;margin:6px 0 12px}.to b{display:inline-block;min-width:200px;border-bottom:1.5px solid #1d3f8f;padding:0 6px}
 table{border-collapse:collapse;width:100%;font-size:13px}
 td,th{border:1.5px solid #2f55a4;padding:6px 6px;text-align:center}
 th{background:#eef2fb;color:#1d3f8f;font-weight:600}
 .l{text-align:left}.r{text-align:right}
 .say{text-align:center;font-size:15px;letter-spacing:3px;margin:12px 0}
 """


def rc_html(d: dict) -> tuple[str, dict]:
    s, rows, total = d["sup"], [], 0
    for md, name, q, price in d["items"]:
        amt = q * price
        total += amt
        rows.append(f'<tr><td>{md}</td><td class="l">{e(name)}</td><td class="r">{q:,}</td><td class="r">{won(price)}</td><td class="r">{won(amt)}</td></tr>')
    page = f"""<!doctype html><html><head><meta charset="utf-8"><style>{RC_CSS.replace("__ROT__", str(d["rot"]))}</style></head><body><div class="paper">
 <div class="no">No. {d["no"]}</div>
 <h1>영수증</h1>
 <div class="to"><b>{e(BUYER["name"])}</b> 귀하</div>
 <table><tr><th rowspan="4" style="width:22px">공<br>급<br>자</th><th style="width:110px">사업자등록번호</th><td colspan="3">{dash(s["tax_no"])}</td></tr>
 <tr><th>상호</th><td>{e(s["name"])}</td><th style="width:52px">성명</th><td>{e(s["ceo"])}</td></tr>
 <tr><th>사업장 소재지</th><td colspan="3" class="l">{e(s["addr"])}</td></tr>
 <tr><th>업태</th><td>{e(s["biz"][0])}</td><th>종목</th><td>{e(s["biz"][1])}</td></tr></table>
 <table style="margin-top:-1.5px"><tr><th>작성년월일</th><th>공급대금총액</th><th>비고</th></tr>
 <tr><td>{d["date"]}</td><td class="r"><b>₩ {won(total)}</b></td><td></td></tr></table>
 <div class="say">위 금액을 영수함</div>
 <table><tr><th style="width:52px">월/일</th><th>품목</th><th style="width:48px">수량</th><th style="width:80px">단가</th><th style="width:96px">금액</th></tr>{"".join(rows)}
 <tr><td>&nbsp;</td><td></td><td></td><td></td><td></td></tr>
 <tr><th colspan="4">합계</th><td class="r"><b>₩ {won(total)}</b></td></tr></table>
 </div></body></html>"""
    truth = {"doc_type": "RC", "doc_date": d["date"], "doc_no": d["no"], "supplier": {"name": s["name"], "tax_no": s["tax_no"]},
             "buyer": {"name": BUYER["name"], "tax_no": ""}, "currency": "KRW", "net_amount": None, "tax_amount": None,
             "total_amount": total,
             "items": [{"description": n, "quantity": q, "unit": "", "unit_price": p, "amount": q * p} for _, n, q, p in d["items"]],
             "warnings": []}
    return page, truth


# ---------------------------------------------------------------- 렌더(헤드리스 Chrome)
def chrome() -> str:
    for c in (os.environ.get("CHROME"), "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
              shutil.which("google-chrome"), shutil.which("chromium"), shutil.which("chromium-browser"), shutil.which("chrome")):
        if c and Path(c).exists():
            return c
    raise SystemExit("Chrome을 찾지 못했습니다. CHROME=<경로> 를 주세요.")


def run_chrome(args: list[str], prof: str) -> None:
    subprocess.run([chrome(), "--headless", "--disable-gpu", "--hide-scrollbars", "--no-first-run", "--no-default-browser-check",
                    f"--user-data-dir={prof}", *args], check=True, capture_output=True, timeout=120)


PRINT_CSS = "<style>@page{size:1040px 1500px;margin:0} body{background:#fff!important} .paper{transform:none!important;box-shadow:none!important}</style>"


def render(stem: str, page: str, tmp: Path, prof: str) -> None:
    src = HERE / "src" / f"{stem}.html"
    src.write_text(page, encoding="utf-8")
    # digital: 기울임 · 그림자 없이 인쇄한 PDF(글자 층이 있다)
    pr = tmp / f"{stem}.print.html"
    pr.write_text(page.replace("</head>", PRINT_CSS + "</head>"), encoding="utf-8")
    run_chrome(["--no-pdf-header-footer", f"--print-to-pdf={HERE / 'digital' / (stem + '.pdf')}", pr.as_uri()], prof)
    # scan: 화면 그대로(조금 기울어진 종이)를 찍어 그림 PDF로
    png = tmp / f"{stem}.png"
    run_chrome(["--force-device-scale-factor=1.5", "--window-size=1040,1700", f"--screenshot={png}", src.as_uri()], prof)
    img = Image.open(png).convert("RGB")
    bg = Image.new("RGB", img.size, img.getpixel((2, 2)))
    diff = ImageChops.difference(img, bg).convert("L").point(lambda v: 255 if v > 12 else 0)
    x0, y0, x1, y1 = diff.getbbox()
    pad = 45  # 30 css px × 1.5
    img = img.crop((max(x0 - pad, 0), max(y0 - pad, 0), min(x1 + pad, img.width), min(y1 + pad, img.height)))
    img = img.filter(ImageFilter.GaussianBlur(0.35))  # 스캐너처럼 아주 조금 흐리게
    buf = io.BytesIO()
    img.save(buf, "JPEG", quality=88)
    out = pymupdf.open()
    w = 595.0
    pg = out.new_page(width=w, height=w * img.height / img.width)
    pg.insert_image(pg.rect, stream=buf.getvalue())
    out.save(HERE / "scan" / f"{stem}.pdf", garbage=3, deflate=True)
    out.close()


BLURRY = ("gen-08-tax-invoice-donghae-pack", 130, 2.2, 0.7, 0.08, 45)  # (원본, dpi, 기울기°, 흐림, 잡음 비율, JPEG 품질)


def blurry_photo() -> Path:
    import numpy as np

    stem, dpi, rot, blur, nz, q = BLURRY
    with pymupdf.open(HERE / "scan" / f"{stem}.pdf") as doc:
        pix = doc[0].get_pixmap(dpi=dpi, colorspace=pymupdf.csRGB, alpha=False)
    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    img = img.rotate(rot, expand=True, fillcolor=(205, 200, 190), resample=Image.Resampling.BICUBIC)
    img = img.filter(ImageFilter.GaussianBlur(blur))
    rng = np.random.default_rng(7)
    noise = np.clip(rng.normal(128, 28, (img.height, img.width, 1)), 0, 255).astype(np.uint8).repeat(3, axis=2)
    img = Image.blend(img, Image.fromarray(noise, "RGB"), nz)
    dest = HERE / "photo" / f"{stem}-blurry.jpg"
    dest.parent.mkdir(exist_ok=True)
    img.save(dest, "JPEG", quality=q)
    return dest


def main() -> None:
    for d in ("src", "digital", "scan"):
        (HERE / d).mkdir(exist_ok=True)
    truth_path = HERE / "truth.json"
    truth = json.loads(truth_path.read_text(encoding="utf-8"))
    with tempfile.TemporaryDirectory() as t:
        tmp, prof = Path(t), str(Path(t) / "chrome")
        for docs, make in ((TI, ti_html), (CI, ci_html), (RC, rc_html)):
            for d in docs:
                page, tr = make(d)
                render(d["stem"], page, tmp, prof)
                truth[d["stem"]] = tr
                print(f"{d['stem']}: 합계 {tr['total_amount']:,} {tr['currency']}", file=sys.stderr)
    truth_path.write_text(json.dumps(truth, ensure_ascii=False, indent=1) + "\n", encoding="utf-8")
    print(f"흐린 사진: {blurry_photo()}", file=sys.stderr)
    print(f"-> {HERE / 'digital'} · {HERE / 'scan'} · {truth_path}", file=sys.stderr)


if __name__ == "__main__":
    main()
