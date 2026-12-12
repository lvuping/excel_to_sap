#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.10"
# dependencies = ["pymupdf>=1.26", "pytesseract>=0.3.13", "pillow>=10", "numpy>=1.26", "openpyxl>=3.1"]
# ///
"""템플릿 모드: PDF의 정해진 자리에 있는 값만 뽑아 Excel 한 행(문서 하나)으로 넣는다.

  uv run template_extract.py design 샘플.pdf                  # 마우스로 영역을 그려 템플릿 JSON 만들기(HTML)
  uv run template_extract.py run templates/세금계산서.json inbox/ -o 결과.xlsx

PaddleOCR로 읽으려면 앞에 uv run --python 3.12 --with paddlepaddle --with paddleocr 를 붙인다(--engine auto가 있으면 쓴다).

템플릿(JSON) 필드마다 값 찾는 방법:
  box      [x0, y0, x1, y1] 쪽 크기에 대한 비율(0~1). anchor가 없으면 이 영역 안 글이 값이고, 있으면 기준 글자를 찾을 범위다.
  anchor   기준 글자(예: "등록번호", 여러 개면 "공급가액|공급 가액"). 그 오른쪽(direction: right) 또는 아래(below) 값을 쓴다.
           표 괘선이 있으면 옆 칸 · 아래 칸을, 없으면 같은 줄 · 다음 줄 글을 쓴다.
  pattern  정규식. 찾은 글에서 맞는 부분만 쓰고, 없으면 영역(없으면 쪽 전체)에서 찾는다.
  type     text | number | date | bizno(사업자등록번호, 검증 숫자 확인)
  nth      기준 글자가 여러 번 나오면 몇 번째(위→아래, 1부터, -1은 마지막)
  stop     right일 때 여기서 멈출 글자(예: "성명|대표자")
  lines    below일 때 몇 줄까지 볼지(기본 1)
템플릿 전체: pages(first | all), align(스캔이 밀렸을 때 맞출 기준점 [{"text", "at": [x, y]}]),
checks([{"name", "expr": "{합계} == {공급가액} + {세액}"}]).
"""
from __future__ import annotations

import argparse
import ast
import base64
import io
import json
import re
import statistics
import sys
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

import pymupdf
from PIL import Image

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import pdf_extract as pe  # noqa: E402

MON = {m: i for i, m in enumerate("jan feb mar apr may jun jul aug sep oct nov dec".split(), 1)}


def norm(s: str) -> str:
    return re.sub(r"[^0-9a-z가-힣]", "", str(s).lower())


def _alts(v) -> list[str]:
    if not v:
        return []
    if isinstance(v, str):
        v = v.split("|")
    return [s.strip() for s in v if s.strip()]


# ---------------------------------------------------------------- 템플릿
@dataclass
class Field:
    name: str
    type: str = "text"
    box: list[float] | None = None
    anchor: list[str] = field(default_factory=list)
    direction: str = "auto"
    pattern: str | None = None
    nth: int = 1
    stop: list[str] = field(default_factory=list)
    lines: int = 1
    required: bool = True
    pick: str = "first"
    column: str | None = None  # 감시 모드(watch.py): 이 값을 넣을 정리 Excel 열 이름. 없으면 필드 이름과 같은 열


@dataclass
class Template:
    name: str
    fields: list[Field]
    pages: str = "first"
    align: list[dict] = field(default_factory=list)
    checks: list[dict] = field(default_factory=list)
    # 아래 셋은 감시 모드(watch.py)가 쓴다
    match: list[str] = field(default_factory=list)  # 이 양식에만 나오는 낱말. 섞여 들어온 문서의 양식을 고를 때 본다
    fixed: dict = field(default_factory=dict)  # 읽지 않고 늘 같은 값을 넣는 열 {"통화": "KRW"}
    key: str | None = None  # 같은 문서가 또 들어왔는지 볼 필드(문서 번호)


def load_template(path: Path) -> Template:
    d = json.loads(Path(path).read_text(encoding="utf-8"))
    fs = []
    for f in d["fields"]:
        fs.append(Field(f["name"], f.get("type", "text"), f.get("box"), _alts(f.get("anchor")),
                        f.get("direction", "auto"), f.get("pattern") or None, int(f.get("nth", 1)),
                        _alts(f.get("stop")), int(f.get("lines", 1)), bool(f.get("required", True)),
                        f.get("pick", "first"), f.get("column") or None))
    names = [f.name for f in fs]
    if len(set(names)) != len(names):
        raise SystemExit(f"{path}: 필드 이름이 겹칩니다")
    return Template(d.get("name") or Path(path).stem, fs, d.get("pages", "first"), d.get("align", []), d.get("checks", []),
                    _alts(d.get("match")), dict(d.get("fixed") or {}), d.get("key") or None)


# ---------------------------------------------------------------- 쪽 문맥
@dataclass
class PageCtx:
    path: Path
    page: pe.PageResult
    opt: pe.Options
    lines: list[list[pe.Word]] = field(default_factory=list)
    tf: tuple = (1.0, 0.0, 1.0, 0.0)  # 정렬: 비율 좌표 x' = sx*x + tx, y' = sy*y + ty

    def __post_init__(self):
        self.lines = pe.group_lines(self.page.words) if self.page.words else []

    @property
    def W(self):
        return self.page.width

    @property
    def H(self):
        return self.page.height

    def box_pt(self, box):
        sx, tx, sy, ty = self.tf
        x0, y0, x1, y1 = box
        return ((sx * x0 + tx) * self.W, (sy * y0 + ty) * self.H, (sx * x1 + tx) * self.W, (sy * y1 + ty) * self.H)

    def words_in(self, b) -> list[pe.Word]:
        return [w for w in self.page.words if b[0] <= (w.x0 + w.x1) / 2 <= b[2] and b[1] <= (w.y0 + w.y1) / 2 <= b[3]]

    def crop(self, b, pad: float = 4.0) -> Image.Image | None:
        x0, y0, x1, y1 = max(b[0] - pad, 0), max(b[1] - pad, 0), min(b[2] + pad, self.W), min(b[3] + pad, self.H)
        if x1 - x0 < 2 or y1 - y0 < 2:
            return None
        if self.page.image is not None:
            k = self.opt.dpi / 72
            return self.page.image.crop((int(x0 * k), int(y0 * k), int(x1 * k), int(y1 * k)))
        with pe.open_doc(self.path, self.opt.password) as doc:
            pix = doc[self.page.page - 1].get_pixmap(dpi=200, clip=pymupdf.Rect(x0, y0, x1, y1), colorspace=pymupdf.csGRAY)
            return Image.frombytes("L", (pix.width, pix.height), pix.samples)


def text_of(words: list[pe.Word]) -> str:
    return "\n".join(" ".join(w.text for w in g) for g in pe.group_lines(words)) if words else ""


def union(words: list[pe.Word]):
    if not words:
        return None
    return (min(w.x0 for w in words), min(w.y0 for w in words), max(w.x1 for w in words), max(w.y1 for w in words))


# ---------------------------------------------------------------- 기준 글자 찾기
@dataclass
class Hit:
    line: list[pe.Word]
    wi_end: int  # 기준 글자가 끝나는 단어
    cut: int  # 그 단어 안에서 기준 글자가 끝난 다음 글자 위치
    box: tuple
    label: str
    score: float
    used: list = field(default_factory=list)  # 기준 글자에 쓰인 단어
    stacked: bool = False  # '등록 / 번호'처럼 두 줄로 쪼개진 기준 글자


def _char_x(w: pe.Word, ci: int) -> float:
    return w.x0 + (w.x1 - w.x0) * ci / max(len(w.text), 1)


def find_anchors(ctx: PageCtx, labels: list[str], region=None) -> list[Hit]:
    hits: list[Hit] = []
    for line in ctx.lines:
        chars = [(n, wi, ci) for wi, w in enumerate(line) for ci, ch in enumerate(w.text) if (n := norm(ch))]
        s = "".join(c[0] for c in chars)
        for label in labels:
            L = norm(label)
            if not L or len(s) < len(L):
                continue
            spans = [(1.0, m.start(), m.end()) for m in re.finditer(re.escape(L), s)]
            if not spans and len(L) >= 4:  # 4글자 이상은 같은 길이에서 한 글자(10글자 이상은 두 글자) 틀려도 찾는다
                k = 1 if len(L) < 10 else 2
                for j in range(len(s) - len(L) + 1):
                    d = sum(x != y for x, y in zip(L, s[j:j + len(L)]))
                    if d <= k and L[0] == s[j]:
                        spans.append((1 - d / len(L), j, j + len(L)))
            for score, a, b in spans:
                _, wa, ca = chars[a]
                _, wb, cb = chars[b - 1]
                box = (_char_x(line[wa], ca), min(w.y0 for w in line[wa:wb + 1]),
                       _char_x(line[wb], cb + 1), max(w.y1 for w in line[wa:wb + 1]))
                cx, cy = (box[0] + box[2]) / 2, (box[1] + box[3]) / 2
                if region is None or (region[0] <= cx <= region[2] and region[1] <= cy <= region[3]):
                    hits.append(Hit(line, wb, cb + 1, box, label, score, line[wa:wb + 1]))
    hits += _stacked(ctx, labels, region, {id(h.used[0]) for h in hits})
    if any(h.score == 1.0 for h in hits):
        hits = [h for h in hits if h.score == 1.0]
    hits.sort(key=lambda h: (round(h.box[1] / 4), h.box[0]))
    return hits


def _stacked(ctx: PageCtx, labels: list[str], region, seen: set) -> list[Hit]:
    """좁은 칸에 '등록 / 번호', '상호 / (법인명)'처럼 위아래로 쪼개 쓴 기준 글자."""
    out = []
    words = ctx.page.words
    for label in labels:
        L = norm(label)
        for li, line in enumerate(ctx.lines):
            for wi, w in enumerate(line):
                n = norm(w.text)
                if not n or len(n) >= len(L) or not L.startswith(n) or id(w) in seen:
                    continue
                h = w.y1 - w.y0
                rest = L[len(n):]
                for v in words:
                    if v.y0 <= w.y0 or v.y0 - w.y1 > 1.2 * h or min(v.x1, w.x1) - max(v.x0, w.x0) < 0.3 * min(v.x1 - v.x0, w.x1 - w.x0):
                        continue
                    if not norm(v.text).startswith(rest):
                        continue
                    box = (min(w.x0, v.x0), w.y0, max(w.x1, v.x1), v.y1)
                    cx, cy = (box[0] + box[2]) / 2, (box[1] + box[3]) / 2
                    if region is None or (region[0] <= cx <= region[2] and region[1] <= cy <= region[3]):
                        out.append(Hit(line, wi, len(w.text), box, label, 1.0, [w, v], True))
                    break
    return out


def after_label(text: str, label: str) -> str:
    """'승인번호 2026…'에서 기준 글자 뒤만."""
    L = norm(label)
    idx = [i for i, ch in enumerate(text) if norm(ch)]
    s = "".join(norm(text[i]) for i in idx)
    j = s.find(L)
    if j < 0 or not L:
        return text
    return strip_head(text[idx[j + len(L) - 1] + 1:])


def strip_head(rest: str) -> str:
    """기준 글자 뒤에 붙은 '(법인명)', ':' 같은 것을 뗀다."""
    rest = re.sub(r"^\s*[(（][^)）]{0,10}[)）]", "", rest)
    return rest.strip(" :：.\n")


LABEL_HEAD = re.compile(r"^\s*[A-Za-z가-힣][A-Za-z가-힣 ./]{1,18}[:：]\s*(?=\S)")


def _cell_at(ctx: PageCtx, x: float, y: float):
    for t in ctx.page.tables:
        for r, row in enumerate(t.boxes):
            for c, b in enumerate(row):
                if b and b[0] <= x <= b[2] and b[1] <= y <= b[3]:
                    return t, r, c
    return None


def _cell_lines_below(ctx: PageCtx, hit: Hit, cell, f: Field):
    """'Invoice No. & Date / SV-2611-087 / 18 Nov 2026'처럼 기준 글자와 값이 한 칸 안에 위아래로 있을 때."""
    h = hit.box[3] - hit.box[1]
    ws = [w for w in ctx.words_in(cell) if (w.y0 + w.y1) / 2 > hit.box[3] + 0.15 * h]
    got: list[list[pe.Word]] = []
    for line in pe.group_lines(ws):
        if got and f.type != "text" and convert(f.type, text_of([w for g in got for w in g]))[1] is None:
            break  # 이미 값이 읽혔으면 다음 줄은 안 붙인다
        got.append(line)
        if len(got) >= f.lines:
            break
    words = [w for g in got for w in g]
    return (text_of(words), union(words), words) if words else None


def grid_value(ctx: PageCtx, hit: Hit, f: Field):
    """기준 글자가 표 칸 안이면 옆 칸 · 아래 칸 값을 쓴다. (글, 칸 위치, 단어들)"""
    cx, cy = (hit.box[0] + hit.box[2]) / 2, (hit.box[1] + hit.box[3]) / 2
    loc = _cell_at(ctx, cx, cy)
    if not loc:
        return None
    t, r, c = loc
    h = hit.box[3] - hit.box[1]
    lo, hi = hit.box[1] - 0.4 * h, hit.box[3] + 0.4 * h
    if f.direction == "right":
        # 기준 글자와 같은 줄의 글만 본다(표 인식이 두 행을 한 칸으로 합쳐도 아래 행 글이 섞이지 않게)
        same = [w for w in ctx.words_in(t.boxes[r][c]) if lo <= (w.y0 + w.y1) / 2 <= hi] if t.boxes[r][c] else []
        rest = after_label(" ".join(w.text for w in same) or t.rows[r][c].split("\n")[0], hit.label)
        if norm(rest):
            return rest.strip(), t.boxes[r][c], same  # 칸 안 '기준: 값'이면 그 줄만
        cands = []
        for cc in range(c + 1, len(t.rows[r])):
            b = t.boxes[r][cc]
            ws = [w for w in ctx.words_in(b) if lo <= (w.y0 + w.y1) / 2 <= hi] if b else []
            if ws:
                cands.append((text_of(ws), (b, ws)))
        got = choose(cands, f)
        return (got[0], got[1][0], got[1][1]) if got else None
    own = _cell_lines_below(ctx, hit, t.boxes[r][c], f) if t.boxes[r][c] else None
    if own:
        return own
    got, box, seen = [], None, 0
    for rr in range(r + 1, len(t.rows)):
        for cc, b in enumerate(t.boxes[rr]):
            if b and b[0] <= cx <= b[2]:
                if t.rows[rr][cc].strip():
                    if got and f.type != "text" and convert(f.type, "\n".join(got))[1] is None:
                        break  # 이미 값이 읽혔으면 다음 칸은 안 붙인다
                    got.append(t.rows[rr][cc])
                    box = b if box is None else (min(box[0], b[0]), min(box[1], b[1]), max(box[2], b[2]), max(box[3], b[3]))
                seen += 1
                break
        if len(got) >= f.lines or seen >= f.lines + 1:
            break
    return ("\n".join(got), box, ctx.words_in(box) if box else []) if got else None


def choose(cands: list, f: Field):
    """오른쪽 후보(글, 위치) 중: pick=last면 끝 것, 아니면 종류에 맞게 읽히는 첫 것."""
    if not cands:
        return None
    if f.pick == "last":
        order = cands[::-1]
    else:
        order = cands
    if f.type != "text":
        for c in order:
            if convert(f.type, c[0])[1] is None:
                return c
    return order[0]


def line_value(ctx: PageCtx, hit: Hit, f: Field, region):
    """표가 아니면: 같은 줄 오른쪽 또는 아래 줄."""
    line = hit.line
    h = statistics.median(w.y1 - w.y0 for w in line)
    if f.direction == "right":
        parts, used = [], []
        last = line[hit.wi_end]
        rest = "" if hit.stacked else last.text[hit.cut:].strip(" :：")
        prev_x = hit.box[2]
        rest = strip_head(rest)
        if rest:
            parts.append(rest)
            used.append(last)
        stops = [norm(s) for s in f.stop]
        # 기준 글자 높이 띠 안에서 오른쪽 단어(값이 두 줄 기준 글자의 가운데 있어도 잡힌다)
        lo, hi = hit.box[1] - 0.3 * h, hit.box[3] + 0.3 * h
        skip = {id(w) for w in hit.used} | {id(last)}
        band = sorted((w for w in ctx.page.words if id(w) not in skip and w.x0 >= hit.box[2] - 0.5 * h
                       and lo <= (w.y0 + w.y1) / 2 <= hi), key=lambda w: (w.x0, w.y0))
        chunks: list[tuple[list[str], list]] = [(parts, used)] if parts else []
        for w in band:
            if region and w.x0 > region[2]:
                break
            if stops and any(norm(w.text).startswith(s) for s in stops):
                break
            if not chunks or w.x0 - prev_x > 4 * h:  # 크게 띄어 있으면 다른 값
                chunks.append(([], []))
            chunks[-1][0].append(w.text)
            chunks[-1][1].append(w)
            prev_x = w.x1
        got = choose([(" ".join(p), u) for p, u in chunks], f)
        if not got:
            return "", []
        return got
    x0, x1 = hit.box[0], hit.box[2]
    pad = (x1 - x0) * 0.6 + h
    # 기준 글자 칸의 폭: 같은 줄 왼쪽 · 오른쪽 이웃 글자 사이(넓은 칸에 오른쪽으로 붙은 값도 잡는다)
    # (이웃과의 가운데까지)
    left = max([(w.x1 + hit.box[0]) / 2 for w in line if w.x1 <= hit.box[0] + 1 and w not in hit.used] + [region[0] if region else 0.0])
    right = min([(w.x0 + hit.box[2]) / 2 for w in line if w.x0 >= hit.box[2] - 1 and w not in hit.used] + [region[2] if region else ctx.W])
    li = ctx.lines.index(line)
    got: list[pe.Word] = []
    taken = 0
    for nxt in ctx.lines[li + 1:]:
        inreg = [region is None or region[1] <= w.y0 <= region[3] for w in nxt]
        idx = [i for i, w in enumerate(nxt) if inreg[i] and w.x1 >= x0 - pad and w.x0 <= x1 + pad]
        if not idx:  # 기준 글자 폭 아래에 없으면 그 칸 폭 전체에서
            idx = [i for i, w in enumerate(nxt) if inreg[i] and left < (w.x0 + w.x1) / 2 < right]
        if idx:  # 기준 글자 폭 밖으로 이어진 단어도(붙어 있으면) 같은 값
            a, b = idx[0], idx[-1]
            while a > 0 and nxt[a].x0 - nxt[a - 1].x1 < 1.5 * h and (region is None or nxt[a - 1].x0 >= region[0]):
                a -= 1
            while b + 1 < len(nxt) and nxt[b + 1].x0 - nxt[b].x1 < 1.5 * h and (region is None or nxt[b + 1].x1 <= region[2]):
                b += 1
            ws = nxt[a:b + 1]
            if got and f.type != "text" and convert(f.type, text_of(got))[1] is None:
                break  # 이미 값이 읽혔으면 다음 줄은 안 붙인다
            got += ws
            taken += 1
            if taken >= f.lines:
                break
    t = text_of(got)
    t = LABEL_HEAD.sub("", t, count=1)  # 'CUSTOMER: 회사' → '회사'
    return t, got


# ---------------------------------------------------------------- 값 바꾸기
def to_number(s: str):
    s = re.sub(r"(?<=\d)[Oo]|[Oo](?=\d)", "0", s)  # 숫자 사이 O만 0으로
    ms = list(re.finditer(r"[-+]?\d[\d.,]*(?: \d{3}(?!\d)[\d.,]*)*", s))
    if not ms:
        return None
    m = max(ms, key=lambda m: (len(re.sub(r"\D", "", m.group(0))), m.start()))  # 자릿수가 가장 많은 수(같으면 뒤의 것)
    g = re.sub(r"\s", "", m.group(0)).rstrip(".,")
    seps = [i for i, ch in enumerate(g) if ch in ".,"]
    if seps and len(g) - seps[-1] - 1 in (1, 2):
        return float(re.sub(r"[.,]", "", g[:seps[-1]]) + "." + g[seps[-1] + 1:])
    digits = re.sub(r"[.,]", "", g)
    return int(digits) if digits.lstrip("+-").isdigit() else None


def to_date(s: str):
    tries = [
        (r"((?:19|20)\d{2})\s*[.\-/년]\s*(\d{1,2})\s*[.\-/월]\s*(\d{1,2})", (1, 2, 3)),
        (r"(?<!\d)((?:19|20)\d{2})(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])(?!\d)", (1, 2, 3)),
        (r"(\d{1,2})(?:st|nd|rd|th)?[\s.\-/]*([A-Za-z]{3})[a-z]*\.?[\s.,\-/]*((?:19|20)\d{2})", (3, 2, 1)),
        (r"([A-Za-z]{3})[a-z]*\.?\s*(\d{1,2})(?:st|nd|rd|th)?,?\s*((?:19|20)\d{2})", (3, 1, 2)),
    ]
    for pat, (yi, mi, di) in tries:
        for m in re.finditer(pat, s):
            y, mo, d = m.group(yi), m.group(mi), m.group(di)
            mo = MON.get(mo.lower()[:3]) if not mo.isdigit() else int(mo)
            try:
                return date(int(y), int(mo), int(d))
            except (TypeError, ValueError):
                continue
    return None


def bizno_ok(d: str) -> bool:
    if len(d) != 10 or not d.isdigit():
        return False
    w = [1, 3, 7, 1, 3, 7, 1, 3, 5]
    s = sum(int(d[i]) * w[i] for i in range(9)) + int(d[8]) * 5 // 10
    return (10 - s % 10) % 10 == int(d[9])


def convert(kind: str, text: str):
    """(값, 문제 또는 None)"""
    t = (text or "").strip()
    if not t:
        return None, "비어 있음"
    if kind == "number":
        v = to_number(t)
        return (v, None) if v is not None else (t, "숫자로 못 읽음")
    if kind == "date":
        v = to_date(t)
        return (v, None) if v else (t, "날짜로 못 읽음")
    if kind == "bizno":
        m = re.search(r"\d{3}\s*-?\s*\d{2}\s*-?\s*\d{5}", t)
        d = re.sub(r"\D", "", m.group(0)) if m else re.sub(r"\D", "", t)
        if len(d) != 10:
            return t, "사업자번호 자릿수가 다름"
        return f"{d[:3]}-{d[3:5]}-{d[5:]}", (None if bizno_ok(d) else "사업자번호 검증 숫자가 안 맞음")
    return re.sub(r"\s*\n\s*", " ", t), None


# ---------------------------------------------------------------- 필드 하나 찾기
@dataclass
class FieldResult:
    name: str
    value: object = None
    raw: str = ""
    conf: float | None = None
    method: str = ""
    problems: list[str] = field(default_factory=list)
    box: tuple | None = None
    crop: Image.Image | None = None


BIZNO_RE = r"(?<!\d)\d{3}\s*-?\s*\d{2}\s*-?\s*\d{5}(?!\d)"


def anchor_value(ctx: PageCtx, hit: Hit, f: Field, region):
    """(글, 단어들, 칸 위치, 찾은 방법). direction auto: 오른쪽 값이 맞으면 오른쪽, 아니면 아래."""
    dirs = [f.direction] if f.direction in ("right", "below") else ["right", "below"]
    tried, gridded = [], []
    for d in dirs:
        fd = Field(**{**f.__dict__, "direction": d})
        g = grid_value(ctx, hit, fd)
        if g:
            text, box, words = g
            r = (text, words, box, f"기준 글자 '{hit.label}' → 표 칸")
            gridded.append(fd)
        else:
            text, words = line_value(ctx, hit, fd, region)
            r = (text, words, None, f"기준 글자 '{hit.label}' → {'오른쪽' if d == 'right' else '아래'}")
        tried.append(r)
        if len(dirs) == 1 and not (gridded and f.type != "text" and convert(f.type, text or "")[1] is not None):
            return r
        if d == "right" and norm(text or ""):
            if f.type != "text" and convert(f.type, text)[1] is None:
                return r
            colon = re.match(r"\s*[:：]", hit.line[hit.wi_end].text[hit.cut:]) if not hit.stacked else None
            if f.type == "text" and colon:
                return r
    below = tried[-1]
    if norm(below[0] or "") and (f.type == "text" or convert(f.type, below[0])[1] is None):
        return below
    if f.type != "text":
        # 표 칸 값이 종류에 안 맞으면(표 인식이 칸을 잘못 나눴을 수 있다) 글자 위치로 다시 찾는다
        for fd in gridded:
            lt, lw = line_value(ctx, hit, fd, region)
            if norm(lt or "") and convert(f.type, lt)[1] is None:
                return lt, lw, None, f"기준 글자 '{hit.label}' → {'오른쪽' if fd.direction == 'right' else '아래'}"
    return next((t for t in tried if norm(t[0] or "")), below)


def resolve(f: Field, ctx: PageCtx) -> FieldResult:
    res = FieldResult(f.name)
    region = ctx.box_pt(f.box) if f.box else None
    text, words, box = None, [], None
    if f.anchor:
        hits = find_anchors(ctx, f.anchor, region)
        idx = f.nth - 1 if f.nth > 0 else len(hits) + f.nth
        if 0 <= idx < len(hits):
            hit = hits[idx]
            text, words, box, res.method = anchor_value(ctx, hit, f, region)
        else:
            res.problems.append("기준 글자를 못 찾음")
    elif region:
        words = ctx.words_in(region)
        text, box, res.method = text_of(words), region, "영역"
        confs = [w.conf for w in words if w.conf is not None]
        img = ctx.page.image
        if img is not None and ctx.page.method == "ocr" and (not words or (confs and min(confs) < 80)):
            k = ctx.opt.dpi / 72
            line_h = statistics.median([w.y1 - w.y0 for w in ctx.page.words]) * k if ctx.page.words else 30
            new = pe._reocr_cell(img, tuple(v * k for v in region), line_h, ctx.opt)
            new = [pe.Word(w.x0 / k, w.y0 / k, w.x1 / k, w.y1 / k, w.text, w.conf) for w in new]
            nc = [w.conf for w in new if w.conf is not None]
            if new and (not confs or statistics.mean(nc or [0]) > statistics.mean(confs)):
                words, text, res.method = new, text_of(new), "영역(다시 읽음)"
    pattern = f.pattern or (BIZNO_RE if f.type == "bizno" and (not text or convert("bizno", text)[1]) else None)
    if pattern:
        m = re.search(pattern, text or "")
        if m:
            text = m.group(1) if m.groups() else m.group(0)
        else:
            pool_words = ctx.words_in(region) if region else ctx.page.words
            m = re.search(pattern, text_of(pool_words))
            if m:
                text = m.group(1) if m.groups() else m.group(0)
                nt = norm(text)
                least = min(len(nt), max(3, len(nt) // 3))  # '4' · '12' 같은 짧은 조각은 근거 위치에서 뺀다
                hit_words = [w for w in pool_words if (nw := norm(w.text)) and nw in nt and len(nw) >= least]
                words = hit_words or words
                res.method = (res.method + " · " if res.method else "") + "패턴(영역에서 찾음)"
                res.problems = [p for p in res.problems if p != "기준 글자를 못 찾음"]
            elif text:
                res.problems.append("패턴과 안 맞음")
    res.raw = (text or "").strip()
    confs = [w.conf for w in words if w.conf is not None]
    res.conf = min(confs) if confs else None
    res.value, prob = convert(f.type, res.raw)
    if prob and not (prob == "비어 있음" and not f.required):
        res.problems.append(prob)
    res.box = union(words) or box or region
    if res.box:
        res.crop = ctx.crop(res.box)
    return res


# ---------------------------------------------------------------- 정렬 · 검산
def fit_align(tpl: Template, ctx: PageCtx) -> tuple:
    pts = []
    for a in tpl.align:
        hits = find_anchors(ctx, _alts(a.get("text")))
        if hits:
            b = hits[0].box
            pts.append((a["at"], ((b[0] + b[2]) / 2 / ctx.W, (b[1] + b[3]) / 2 / ctx.H)))
    if not pts:
        return (1.0, 0.0, 1.0, 0.0)

    def axis(i):
        t = [p[0][i] for p in pts]
        o = [p[1][i] for p in pts]
        mt, mo = statistics.mean(t), statistics.mean(o)
        var = sum((x - mt) ** 2 for x in t)
        if len(pts) >= 2 and var > 1e-3:
            s = sum((x - mt) * (y - mo) for x, y in zip(t, o)) / var
            if 0.7 <= s <= 1.4:
                return s, mo - s * mt
        return 1.0, mo - mt

    sx, tx = axis(0)
    sy, ty = axis(1)
    return (sx, tx, sy, ty)


_OPS = (ast.Expression, ast.BinOp, ast.UnaryOp, ast.Compare, ast.Name, ast.Load, ast.Constant, ast.Add, ast.Sub,
        ast.Mult, ast.Div, ast.USub, ast.Eq, ast.NotEq, ast.Lt, ast.LtE, ast.Gt, ast.GtE)


def run_check(expr: str, values: dict):
    """'{합계} == {공급가액} + {세액}' → True / False / None(값이 없음). 사칙연산과 비교만 허용."""
    names: dict[str, str] = {}

    def sub(m):
        names.setdefault(m.group(1), f"v{len(names)}")
        return names[m.group(1)]

    src = re.sub(r"\{([^}]+)\}", sub, expr)
    tree = ast.parse(src, mode="eval")
    if not all(isinstance(n, _OPS) for n in ast.walk(tree)):
        raise ValueError(f"검산식에 쓸 수 없는 것이 있습니다: {expr}")
    env = {}
    for fname, var in names.items():
        v = values.get(fname)
        if not isinstance(v, (int, float)):
            return None
        env[var] = v

    def ev(n):
        if isinstance(n, ast.Expression):
            return ev(n.body)
        if isinstance(n, ast.Constant):
            return n.value
        if isinstance(n, ast.Name):
            return env[n.id]
        if isinstance(n, ast.UnaryOp):
            return -ev(n.operand)
        if isinstance(n, ast.BinOp):
            a, b = ev(n.left), ev(n.right)
            return {ast.Add: a + b, ast.Sub: a - b, ast.Mult: a * b}.get(type(n.op), a / b if b else float("nan"))
        if isinstance(n, ast.Compare):
            a = ev(n.left)
            for op, rhs in zip(n.ops, n.comparators):
                b = ev(rhs)
                ok = {ast.Eq: abs(a - b) < 0.005, ast.NotEq: abs(a - b) >= 0.005, ast.Lt: a < b, ast.LtE: a <= b,
                      ast.Gt: a > b, ast.GtE: a >= b}[type(op)]
                if not ok:
                    return False
                a = b
            return True
        raise ValueError(expr)

    return bool(ev(tree))


# ---------------------------------------------------------------- 문서 처리
@dataclass
class Record:
    file: str
    page: int
    fields: dict[str, FieldResult]
    checks: list[tuple[str, bool | None]]
    method: str  # text(PDF 글자를 그대로 읽음) | ocr | empty
    error: str | None = None
    engine: str = ""
    size: tuple = (0.0, 0.0)  # 쪽 크기 pt
    preview: bytes | None = None  # 검토 화면용 쪽 그림(JPEG)


def how_read(rec: Record) -> str:
    return {"text": "PDF 글자", "ocr": f"OCR({rec.engine})", "empty": "빈 쪽"}.get(rec.method, rec.method)


def page_preview(path: Path, page: pe.PageResult, opt: pe.Options, width: int = 1100) -> bytes:
    if page.image is not None:
        img = page.image.convert("L")
    else:
        with pe.open_doc(path, opt.password) as doc:
            pg = doc[page.page - 1]
            pix = pg.get_pixmap(dpi=max(72, int(72 * width / max(pg.rect.width, 1))), colorspace=pymupdf.csGRAY)
            img = Image.frombytes("L", (pix.width, pix.height), pix.samples)
    img = img.copy()
    img.thumbnail((width, width * 4))
    buf = io.BytesIO()
    img.save(buf, "JPEG", quality=72)
    return buf.getvalue()


def pick_engine(name: str) -> str:
    if name != "auto":
        return name
    import importlib.util

    return "paddle" if importlib.util.find_spec("paddleocr") else "tesseract"


def page_record(tpl: Template, f: Path, p: pe.PageResult, opt: pe.Options, engine: str, preview: bool = True) -> Record:
    """읽어 둔 쪽 하나에서 템플릿 필드를 찾아 Record 하나로."""
    ctx = PageCtx(f, p, opt)
    if tpl.align:
        ctx.tf = fit_align(tpl, ctx)
    fields = {fd.name: resolve(fd, ctx) for fd in tpl.fields}
    values = {k: v.value for k, v in fields.items()}
    checks = [(c.get("name") or c["expr"], run_check(c["expr"], values)) for c in tpl.checks]
    return Record(f.name, p.page, fields, checks, p.method, engine=engine, size=(p.width, p.height),
                  preview=page_preview(f, p, opt) if preview else None)


def extract_records(tpl: Template, files: list[Path], engine: str, password: str | None = None,
                    previews: bool = True) -> list[Record]:
    opt = pe.Options(engine=engine, keep_images=True, pages="1" if tpl.pages == "first" else None, password=password)
    if engine == "tesseract":
        pe.check_tesseract(opt.langs)
    out: list[Record] = []
    with ThreadPoolExecutor(max_workers=opt.jobs) as pool:
        for f in files:
            d = pe.extract(f, opt, pool)
            if d.error:
                out.append(Record(f.name, 0, {}, [], "", d.error))
                print(f"[경고] {f.name}: {d.error}", file=sys.stderr)
                continue
            for p in d.pages:
                out.append(page_record(tpl, f, p, opt, engine, previews))
                p.image = None  # 메모리
            bad = sum(bool(r.problems) for rec in out[-len(d.pages):] for r in rec.fields.values())
            print(f"{f.name}: {len(d.pages)}쪽, 확인 필요 {bad}칸", file=sys.stderr)
    return out


# ---------------------------------------------------------------- Excel
def write_records(tpl: Template, recs: list[Record], dest: Path, crops: bool = True, low_conf: float = 80) -> None:
    from openpyxl import Workbook
    from openpyxl.comments import Comment
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.styles import Alignment, Font, PatternFill

    YEL, RED, GRN = (PatternFill("solid", fgColor=c) for c in ("FFF2CC", "FDE0E0", "E3F6E8"))
    BOLD, HEAD = Font(bold=True), PatternFill("solid", fgColor="E7E6E6")
    wb = Workbook()
    ws = wb.active
    ws.title = "추출"
    head = ["파일", "쪽", "읽은 방식"] + [f.name for f in tpl.fields] + [c.get("name") or c["expr"] for c in tpl.checks] + ["확인할 곳"]
    for c, h in enumerate(head, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font, cell.fill = BOLD, HEAD
    ws.freeze_panes = "D2"
    for r, rec in enumerate(recs, 2):
        ws.cell(row=r, column=1, value=rec.file)
        ws.cell(row=r, column=2, value=rec.page or None)
        ws.cell(row=r, column=3, value=how_read(rec) if not rec.error else None)
        notes = []
        if rec.error:
            ws.cell(row=r, column=len(head), value=rec.error).fill = RED
            continue
        for c, fd in enumerate(tpl.fields, 4):
            fr = rec.fields[fd.name]
            v = fr.value
            cell = ws.cell(row=r, column=c, value=v if not isinstance(v, str) else v[:32000])
            if isinstance(v, date):
                cell.number_format = "yyyy-mm-dd"
            elif isinstance(v, int):
                cell.number_format = "#,##0"
            elif isinstance(v, float):
                cell.number_format = "#,##0.00"
            low = fr.conf is not None and fr.conf < low_conf
            if fr.problems or low:
                cell.fill = RED if (v is None or v == "") else YEL
                why = fr.problems + ([f"신뢰도 {int(fr.conf)}"] if low else [])
                notes.append(f"{fd.name}: {', '.join(why)}")
                cell.comment = Comment(f"읽은 글: {fr.raw[:200]}\n{', '.join(why)}\n찾은 방법: {fr.method}", "추출")
        for c, (name, ok) in enumerate(rec.checks, 4 + len(tpl.fields)):
            cell = ws.cell(row=r, column=c, value={True: "맞음", False: "틀림", None: "값 없음"}[ok])
            cell.fill = GRN if ok else (RED if ok is False else YEL)
            if ok is False:
                notes.append(f"검산 틀림: {name}")
        ws.cell(row=r, column=len(head), value="\n".join(notes) or None).alignment = Alignment(wrap_text=True, vertical="top")
    for c in range(1, len(head) + 1):
        w = max((len(str(ws.cell(row=r, column=c).value or "")) for r in range(1, len(recs) + 2)), default=8)
        ws.column_dimensions[ws.cell(row=1, column=c).column_letter].width = min(48, max(10, w * 1.3 + 2))

    ev = wb.create_sheet("근거")
    eh = ["파일", "쪽", "필드", "값", "읽은 글", "신뢰도", "찾은 방법", "문제", "원본에서 잘라낸 곳"]
    for c, h in enumerate(eh, 1):
        cell = ev.cell(row=1, column=c, value=h)
        cell.font, cell.fill = BOLD, HEAD
    ev.freeze_panes = "D2"
    r = 2
    for rec in recs:
        for fd in tpl.fields:
            fr = rec.fields.get(fd.name)
            if fr is None:
                continue
            v = fr.value.isoformat() if isinstance(fr.value, date) else fr.value
            vals = [rec.file, rec.page, fd.name, v, fr.raw[:2000], round(fr.conf, 1) if fr.conf is not None else None,
                    fr.method, ", ".join(fr.problems) or None]
            for c, x in enumerate(vals, 1):
                cell = ev.cell(row=r, column=c, value=x)
                if c == 8 and x:
                    cell.fill = YEL
            if crops and fr.crop is not None:
                im = fr.crop.copy()
                im.thumbnail((420, 60))
                buf = io.BytesIO()
                im.save(buf, "PNG")
                buf.seek(0)
                xl = XLImage(buf)
                ev.add_image(xl, f"I{r}")
                ev.row_dimensions[r].height = max(18, im.height * 0.78)
            r += 1
    for col, w in zip("ABCDEFGHI", (28, 5, 16, 24, 36, 7, 30, 22, 60)):
        ev.column_dimensions[col].width = w

    tw = wb.create_sheet("템플릿")
    tw.cell(row=1, column=1, value=f"템플릿: {tpl.name} · 쪽: {tpl.pages}").font = BOLD
    for i, fd in enumerate(tpl.fields, 3):
        tw.cell(row=i, column=1, value=fd.name)
        tw.cell(row=i, column=2, value=fd.type)
        tw.cell(row=i, column=3, value="|".join(fd.anchor) or None)
        tw.cell(row=i, column=4, value=fd.direction if fd.anchor else None)
        tw.cell(row=i, column=5, value=json.dumps(fd.box) if fd.box else None)
        tw.cell(row=i, column=6, value=fd.pattern)
    for c, h in enumerate(["필드", "종류", "기준 글자", "방향", "영역(비율)", "패턴"], 1):
        tw.cell(row=2, column=c, value=h).font = BOLD
    dest.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dest)


# ---------------------------------------------------------------- 검토 화면
REVIEW_HTML = r"""<!doctype html><html lang=ko><meta charset=utf-8><title>검토 — __NAME__</title><style>
*{box-sizing:border-box} body{margin:0;font:13px -apple-system,"Malgun Gothic","Apple SD Gothic Neo",sans-serif;color:#222;display:flex;flex-direction:column;height:100vh}
header{padding:8px 12px;border-bottom:1px solid #ccc;display:flex;gap:12px;align-items:center;flex-wrap:wrap;background:#fafafa}
header b{font-size:15px} button{font:inherit;padding:4px 10px;cursor:pointer} .muted{color:#777}
main{flex:1;display:flex;min-height:0} #list{width:250px;overflow:auto;border-right:1px solid #ddd}
#list div{padding:6px 8px;border-bottom:1px solid #eee;cursor:pointer;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
#list div.sel{background:#dbe9ff} .dot{display:inline-block;width:9px;height:9px;border-radius:50%;margin-right:6px}
.d-ok{background:#2a9d4b}.d-warn{background:#e8a400}.d-bad{background:#d33}.d-done{background:#2a62d3}
#page{flex:1;overflow:auto;background:#777;padding:10px;position:relative} #pw{position:relative;display:inline-block}
#pw img{display:block;width:100%} #pw .bx{position:absolute;border:2px solid;cursor:pointer} #pw .bx span{position:absolute;left:0;top:-16px;font:bold 11px sans-serif;padding:0 3px;color:#fff;white-space:nowrap}
#side{width:640px;overflow:auto;border-left:1px solid #ddd;padding:10px}
table{border-collapse:collapse;width:100%} td,th{border:1px solid #ddd;padding:4px;vertical-align:top} th{background:#f1f1f1;text-align:left}
tr.f-warn td{background:#fff6d6} tr.f-bad td{background:#fde4e4} tr.f-done td{background:#eaf1ff} tr.hl td{outline:2px solid #2a62d3}
td input[type=text]{width:100%;font:inherit;padding:3px} .zoom{width:260px;height:44px;border:1px solid #bbb;background-repeat:no-repeat;background-color:#fff}
.small{font-size:11px;color:#666} .chk-ok{color:#2a9d4b;font-weight:bold} .chk-bad{color:#d33;font-weight:bold} .chk-na{color:#b80}
</style>
<header><b>검토: __NAME__</b><span id=stat class=muted></span>
<label><input type=checkbox id=onlyBad> 확인 필요한 것만</label>
<label>쪽 크기 <input type=range id=zoom min=40 max=200 value=100></label>
<button id=csv>CSV 내려받기(검토한 값)</button><button id=jsn>JSON 내려받기</button>
<span class=muted>J/K 다음 · 이전 문서, Enter 이 문서 확인 완료</span></header>
<main><div id=list></div><div id=page><div id=pw></div></div><div id=side></div></main>
<script>
var D = __DATA__;
var KEY = "review:" + D.name + ":" + D.made;
var st = {}; try { st = JSON.parse(localStorage.getItem(KEY) || "{}"); } catch (e) {}
function save() { try { localStorage.setItem(KEY, JSON.stringify(st)); } catch (e) {} }
function S(i) { return st[i] || (st[i] = {edit: {}, ok: {}, done: false}); }
var cur = 0, hl = null;
function val(i, n) { var s = S(i); return n in s.edit ? s.edit[n] : D.docs[i].f[n].v; }
function fstate(i, n) {
  var f = D.docs[i].f[n], s = S(i);
  if (s.ok[n] || s.done) return "done";
  if (n in s.edit) return "done";
  if (!f.p.length) return "ok";
  return (f.v === null || f.v === "") ? "bad" : "warn";
}
function evalCheck(i, expr) {
  var bad = false, e = expr.replace(/\{([^}]+)\}/g, function (_, n) {
    var v = val(i, n); var x = typeof v === "number" ? v : parseFloat(String(v == null ? "" : v).replace(/,/g, ""));
    if (isNaN(x)) bad = true; return "(" + x + ")";
  });
  if (bad) return null;
  if (!/^[\d\s.()+\-*\/=<>!]+$/.test(e)) return null;
  e = e.replace(/([^=!<>])==([^=])/g, "$1===$2");
  try {
    var parts = e.split(/(===|!=|<=|>=|<|>)/);
    if (parts.length === 3 && parts[1] === "===") return Math.abs(Function("return " + parts[0])() - Function("return " + parts[2])()) < 0.005;
    return !!Function("return " + e)();
  } catch (x) { return null; }
}
function dstate(i) {
  var d = D.docs[i]; if (d.error) return "bad"; if (S(i).done) return "done";
  var w = "ok";
  D.fields.forEach(function (f) { var s = fstate(i, f.name); if (s === "bad") w = "bad"; else if (s === "warn" && w !== "bad") w = "warn"; });
  D.checks.forEach(function (c) { if (evalCheck(i, c.expr) === false && w === "ok") w = "warn"; });
  return w;
}
function esc(s) { return String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/"/g, "&quot;"); }
function list() {
  var only = document.getElementById("onlyBad").checked, h = "", n = {ok: 0, warn: 0, bad: 0, done: 0};
  D.docs.forEach(function (d, i) {
    var s = dstate(i); n[s]++;
    if (only && (s === "ok" || s === "done") && i !== cur) return;
    h += "<div data-i=" + i + (i === cur ? " class=sel" : "") + "><span class='dot d-" + s + "'></span>" + esc(d.file) + (d.page > 1 ? " · " + d.page + "쪽" : "") + "</div>";
  });
  var L = document.getElementById("list"); L.innerHTML = h;
  L.querySelectorAll("[data-i]").forEach(function (el) { el.onclick = function () { show(+el.dataset.i); }; });
  document.getElementById("stat").textContent = "문서 " + D.docs.length + " · 문제 없음 " + n.ok + " · 확인 필요 " + (n.warn + n.bad) + " · 확인 완료 " + n.done;
}
var COL = {ok: "#2a9d4b", warn: "#e8a400", bad: "#d33", done: "#2a62d3"};
function show(i) {
  cur = i; var d = D.docs[i], pw = document.getElementById("pw");
  pw.style.width = (document.getElementById("zoom").value * 8) + "px";
  if (d.error) { pw.innerHTML = "<div style='color:#fff;padding:20px'>" + esc(d.error) + "</div>"; document.getElementById("side").innerHTML = ""; list(); return; }
  var h = "<img src='" + d.img + "'>";
  D.fields.forEach(function (f) {
    var x = d.f[f.name]; if (!x.box) return; var s = fstate(i, f.name), b = x.box;
    h += "<div class=bx data-n='" + esc(f.name) + "' style='left:" + b[0] * 100 + "%;top:" + b[1] * 100 + "%;width:" + (b[2] - b[0]) * 100 + "%;height:" + (b[3] - b[1]) * 100 + "%;border-color:" + COL[s] + (hl === f.name ? ";background:rgba(42,98,211,.18)" : "") + "'><span style='background:" + COL[s] + "'>" + esc(f.name) + "</span></div>";
  });
  pw.innerHTML = h;
  pw.querySelectorAll(".bx").forEach(function (el) { el.onclick = function () { hl = el.dataset.n; show(cur); var r = document.querySelector("tr[data-n='" + CSS.escape(hl) + "']"); if (r) r.scrollIntoView({block: "center"}); }; });
  var t = "<p><b>" + esc(d.file) + "</b> " + d.page + "쪽 · 읽은 방식 <b>" + esc(d.how) + "</b></p><table><tr><th>필드</th><th>값 (고칠 수 있음)</th><th>원본 확대</th><th>확인</th></tr>";
  D.fields.forEach(function (f) {
    var x = d.f[f.name], s = fstate(i, f.name), v = val(i, f.name);
    var z = "";
    if (x.box) {
      var bw = Math.max(x.box[2] - x.box[0], 0.02), k = 260 / bw;
      var bh = (x.box[3] - x.box[1]) * k * d.H / d.W; var hgt = Math.min(Math.max(bh + 8, 24), 120);
      z = "<div class=zoom style='height:" + hgt + "px;background-image:url(" + d.img + ");background-size:" + k + "px auto;background-position:" + (-x.box[0] * k + 0) + "px " + (-(x.box[1] * k * d.H / d.W) + 4) + "px'></div>";
    }
    t += "<tr class='f-" + s + (hl === f.name ? " hl" : "") + "' data-n='" + esc(f.name) + "'><td><b>" + esc(f.name) + "</b><div class=small>" + esc(f.type) + "</div></td>" +
      "<td><input type=text data-n='" + esc(f.name) + "' value='" + esc(v) + "'><div class=small>읽은 글: " + esc(x.raw) + (x.conf != null ? " · 신뢰도 " + x.conf : "") + "<br>" + esc(x.m) + (x.p.length ? " · <b>" + esc(x.p.join(", ")) + "</b>" : "") + "</div></td>" +
      "<td>" + z + "</td><td><input type=checkbox data-ok='" + esc(f.name) + "'" + (S(i).ok[f.name] || S(i).done ? " checked" : "") + "></td></tr>";
  });
  t += "</table>";
  if (D.checks.length) {
    t += "<p>검산</p><ul>";
    D.checks.forEach(function (c) { var r = evalCheck(i, c.expr); t += "<li class=" + (r === true ? "chk-ok>맞음" : r === false ? "chk-bad>틀림" : "chk-na>값 없음") + " — " + esc(c.name) + "</li>"; });
    t += "</ul>";
  }
  t += "<p><button id=done>" + (S(i).done ? "확인 완료 취소" : "이 문서 확인 완료 (Enter)") + "</button> <button id=reset>고친 값 되돌리기</button></p>";
  var side = document.getElementById("side"); side.innerHTML = t;
  side.querySelectorAll("input[type=text]").forEach(function (el) {
    el.onchange = function () { var n = el.dataset.n, o = D.docs[i].f[n].v; if (String(o == null ? "" : o) === el.value) delete S(i).edit[n]; else S(i).edit[n] = el.value; save(); show(i); };
    el.onfocus = function () { hl = el.dataset.n; show_hl(); };
  });
  side.querySelectorAll("[data-ok]").forEach(function (el) { el.onchange = function () { S(i).ok[el.dataset.ok] = el.checked; save(); show(i); }; });
  document.getElementById("done").onclick = function () { S(i).done = !S(i).done; save(); if (S(i).done) next(1); else show(i); };
  document.getElementById("reset").onclick = function () { st[i] = {edit: {}, ok: {}, done: false}; save(); show(i); };
  list();
}
function show_hl() { document.querySelectorAll("#pw .bx").forEach(function (el) { el.style.background = el.dataset.n === hl ? "rgba(42,98,211,.18)" : ""; }); }
function next(dir) {
  var only = document.getElementById("onlyBad").checked;
  for (var j = cur + dir; j >= 0 && j < D.docs.length; j += dir) { var s = dstate(j); if (!only || s === "warn" || s === "bad") { show(j); return; } }
  show(cur);
}
document.onkeydown = function (e) {
  if (e.target.tagName === "INPUT" && e.target.type === "text") { if (e.key === "Enter") e.target.blur(); return; }
  if (e.key === "j" || e.key === "J") next(1); else if (e.key === "k" || e.key === "K") next(-1);
  else if (e.key === "Enter") { S(cur).done = true; save(); next(1); }
};
document.getElementById("onlyBad").onchange = function () { list(); };
document.getElementById("zoom").oninput = function () { show(cur); };
function rows() {
  var head = ["파일", "쪽", "읽은 방식"].concat(D.fields.map(function (f) { return f.name; }), D.checks.map(function (c) { return c.name; }), ["검토", "고친 필드"]);
  var out = [head];
  D.docs.forEach(function (d, i) {
    if (d.error) { out.push([d.file, d.page, "", "오류: " + d.error]); return; }
    var r = [d.file, d.page, d.how];
    D.fields.forEach(function (f) { r.push(val(i, f.name)); });
    D.checks.forEach(function (c) { var x = evalCheck(i, c.expr); r.push(x === true ? "맞음" : x === false ? "틀림" : "값 없음"); });
    var s = dstate(i); r.push(s === "done" ? "확인 완료" : s === "ok" ? "문제 없음(안 봄)" : "확인 필요");
    r.push(Object.keys(S(i).edit).join(", ")); out.push(r);
  });
  return out;
}
function dl(name, text, type) { var a = document.createElement("a"); a.href = URL.createObjectURL(new Blob([text], {type: type})); a.download = name; a.click(); }
document.getElementById("csv").onclick = function () {
  var csv = rows().map(function (r) { return r.map(function (v) { v = v == null ? "" : String(v); return /[",\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; }).join(","); }).join("\r\n");
  dl(D.name + "_검토.csv", "\ufeff" + csv, "text/csv");
};
document.getElementById("jsn").onclick = function () { dl(D.name + "_검토.json", JSON.stringify({name: D.name, made: D.made, rows: rows()}, null, 1), "application/json"); };
var first = D.docs.findIndex(function (d, i) { var s = dstate(i); return s === "warn" || s === "bad"; });
show(first >= 0 ? first : 0);
if (location.hash === "#selftest") {
  var a = D.fields[0].name; S(cur).edit[a] = "수정값"; var r = rows(); document.title = "SELFTEST " + JSON.stringify({n: D.docs.length, head: r[0], row: r[cur + 1].slice(0, 5), state: dstate(cur)});
  delete S(cur).edit[a];
}
</script></html>"""


def write_review(tpl: Template, recs: list[Record], dest: Path) -> None:
    """사람이 눈으로 확인하는 화면(HTML 한 파일, 인터넷 필요 없음): 쪽 그림 위 필드 상자 · 원본 확대 · 값 고치기 · CSV."""
    import time as _t

    docs = []
    for rec in recs:
        if rec.error:
            docs.append({"file": rec.file, "page": rec.page, "error": rec.error})
            continue
        W, H = rec.size
        fs = {}
        for fd in tpl.fields:
            fr = rec.fields[fd.name]
            v = fr.value.isoformat() if isinstance(fr.value, date) else fr.value
            box = None
            if fr.box and W and H:
                b = fr.box
                pad = 3
                box = [round(max(b[0] - pad, 0) / W, 4), round(max(b[1] - pad, 0) / H, 4),
                       round(min(b[2] + pad, W) / W, 4), round(min(b[3] + pad, H) / H, 4)]
            fs[fd.name] = {"v": v, "raw": fr.raw[:300], "conf": None if fr.conf is None else round(fr.conf),
                           "m": fr.method, "p": fr.problems, "box": box}
        docs.append({"file": rec.file, "page": rec.page, "how": how_read(rec), "W": W, "H": H, "f": fs,
                     "img": "data:image/jpeg;base64," + base64.b64encode(rec.preview).decode() if rec.preview else ""})
    data = {"name": tpl.name, "made": _t.strftime("%Y%m%d%H%M%S"), "fields": [{"name": f.name, "type": f.type} for f in tpl.fields],
            "checks": [{"name": c.get("name") or c["expr"], "expr": c["expr"]} for c in tpl.checks], "docs": docs}
    js = json.dumps(data, ensure_ascii=False, default=str).replace("</", "<\\/")
    dest.write_text(REVIEW_HTML.replace("__DATA__", js).replace("__NAME__", tpl.name), encoding="utf-8")


# ---------------------------------------------------------------- 설계 화면
DESIGN_HTML = r"""<!doctype html><html lang=ko><meta charset=utf-8><title>템플릿 설계 — __NAME__</title><style>
body{margin:0;font:13px -apple-system,"Malgun Gothic","Apple SD Gothic Neo",sans-serif;display:flex;height:100vh;color:#222}
#left{flex:1;overflow:auto;background:#666;padding:12px} #wrap{position:relative;display:inline-block}
#pg{display:block;max-width:none;width:__WIDTH__px} #cv{position:absolute;left:0;top:0;cursor:crosshair}
#right{width:560px;overflow:auto;padding:12px;border-left:1px solid #ccc;background:#fafafa}
table{border-collapse:collapse;width:100%} td,th{border:1px solid #ddd;padding:3px;vertical-align:top} th{background:#eee}
input,select,textarea{font:inherit;width:100%;box-sizing:border-box} tr.sel{background:#ffe9e6}
#tip{position:fixed;left:12px;bottom:8px;background:#000c;color:#fff;padding:2px 6px;border-radius:3px}
.hint{color:#555;line-height:1.6} button{font:inherit;padding:4px 10px;margin:2px}
</style>
<div id=left><div id=wrap><img id=pg src="data:image/png;base64,__IMG__"><canvas id=cv></canvas></div></div>
<div id=right>
<h3 style="margin:4px 0">템플릿 설계 <small style="color:#888">__SOURCE__</small></h3>
<div class=hint>· 그림 위를 끌어 <b>영역</b>을 그리면 필드가 생깁니다(기준 글자 없이 쓰면 영역 안 글이 값).<br>
· 필드를 고른 뒤 <b>Alt(⌥)+클릭</b>으로 단어를 누르면 그 단어가 <b>기준 글자</b>가 됩니다(영역은 기준 글자를 찾을 범위).<br>
· <b>Shift+클릭</b>한 단어는 <b>정렬 기준점</b>(파란 점)입니다. 스캔이 조금 밀려도 영역을 맞춥니다. 2개 이상 권장.<br>
· 회색 상자는 읽힌 단어입니다. 마우스를 올리면 아래에 글이 보입니다.</div>
<p>이름 <input id=tname style="width:200px"> 쪽 <select id=tpages style="width:auto"><option value=first>첫 쪽만</option><option value=all>모든 쪽(쪽마다 한 행)</option></select></p>
<table id=ft><tr><th>필드</th><th>종류</th><th>기준 글자</th><th>방향</th><th>패턴</th><th title="감시 모드(watch.py)에서 이 값을 넣을 정리 Excel 열. 비우면 필드 이름과 같은 열">정리 열</th><th>영역 안 글</th><th></th></tr></table>
<p>검산(한 줄에 하나, 「이름: 식」) <textarea id=checks rows=3 placeholder="합계 검산: {합계} == {공급가액} + {세액}"></textarea></p>
<p>정렬 기준점: <span id=al>없음</span></p>
<button id=save>JSON 저장</button> <label><button onclick="document.getElementById('load').click()">JSON 불러오기</button></label>
<input id=load type=file accept=".json" style="display:none">
<textarea id=out rows=12 style="margin-top:8px;font-family:monospace;font-size:11px"></textarea>
</div><div id=tip></div>
<script>
var D = __DATA__;
var tpl = {name: D.name, pages: "first", fields: [], align: []};
var sel = -1, drag = null;
var img = document.getElementById("pg"), cv = document.getElementById("cv"), g = cv.getContext("2d");
function size() { cv.width = img.clientWidth; cv.height = img.clientHeight; draw(); }
img.onload = size; window.onresize = size;
function rel(e) { var r = cv.getBoundingClientRect(); return [(e.clientX - r.left) / r.width, (e.clientY - r.top) / r.height]; }
function px(b) { return [b[0] * cv.width, b[1] * cv.height, (b[2] - b[0]) * cv.width, (b[3] - b[1]) * cv.height]; }
function inside(p, b) { return p[0] >= b[0] && p[0] <= b[2] && p[1] >= b[1] && p[1] <= b[3]; }
function wordAt(p) { for (var i = 0; i < D.words.length; i++) if (inside(p, D.words[i].b)) return D.words[i]; return null; }
function boxText(b) {
  var ws = D.words.filter(function (w) { return inside([(w.b[0] + w.b[2]) / 2, (w.b[1] + w.b[3]) / 2], b); });
  ws.sort(function (a, c) { return Math.abs(a.b[1] - c.b[1]) > 0.006 ? a.b[1] - c.b[1] : a.b[0] - c.b[0]; });
  return ws.map(function (w) { return w.t; }).join(" ");
}
function draw() {
  g.clearRect(0, 0, cv.width, cv.height);
  g.lineWidth = 1; g.strokeStyle = "rgba(0,0,0,.25)";
  D.words.forEach(function (w) { var r = px(w.b); g.strokeRect(r[0], r[1], r[2], r[3]); });
  tpl.fields.forEach(function (f, i) {
    if (!f.box) return;
    var r = px(f.box);
    g.lineWidth = i === sel ? 3 : 2; g.strokeStyle = i === sel ? "#e33" : "#f80";
    g.fillStyle = i === sel ? "rgba(230,50,50,.12)" : "rgba(255,140,0,.10)";
    g.fillRect(r[0], r[1], r[2], r[3]); g.strokeRect(r[0], r[1], r[2], r[3]);
    g.fillStyle = "#c30"; g.font = "bold 13px sans-serif"; g.fillText(f.name, r[0] + 3, Math.max(12, r[1] - 4));
  });
  tpl.align.forEach(function (a) { g.fillStyle = "rgba(0,90,255,.9)"; g.beginPath(); g.arc(a.at[0] * cv.width, a.at[1] * cv.height, 6, 0, 7); g.fill(); });
  if (drag && drag.cur) {
    var b = nbox(drag.start, drag.cur), r = px(b);
    g.setLineDash([5, 4]); g.strokeStyle = "#e33"; g.lineWidth = 2; g.strokeRect(r[0], r[1], r[2], r[3]); g.setLineDash([]);
  }
}
function nbox(a, b) { return [Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[0], b[0]), Math.max(a[1], b[1])].map(function (v) { return Math.round(Math.min(1, Math.max(0, v)) * 10000) / 10000; }); }
cv.onmousedown = function (e) { drag = {start: rel(e), cur: null, shift: e.shiftKey, alt: e.altKey}; };
cv.onmousemove = function (e) {
  var p = rel(e); if (drag) { drag.cur = p; draw(); }
  var w = wordAt(p); document.getElementById("tip").textContent = w ? w.t + (w.c != null ? "  (신뢰도 " + Math.round(w.c) + ")" : "") : "";
};
cv.onmouseup = function (e) {
  var p = rel(e), d = drag; drag = null; if (!d) return;
  var moved = Math.abs(p[0] - d.start[0]) > 0.004 || Math.abs(p[1] - d.start[1]) > 0.004;
  if (moved) {
    tpl.fields.push({name: "필드" + (tpl.fields.length + 1), type: "text", box: nbox(d.start, p), anchor: "", direction: "auto", pattern: ""});
    sel = tpl.fields.length - 1; render(); return;
  }
  var w = wordAt(p);
  if (d.shift && w) {
    var at = [Math.round((w.b[0] + w.b[2]) / 2 * 10000) / 10000, Math.round((w.b[1] + w.b[3]) / 2 * 10000) / 10000];
    var i = tpl.align.findIndex(function (a) { return a.text === w.t; });
    if (i >= 0) tpl.align.splice(i, 1); else tpl.align.push({text: w.t, at: at});
  } else if (d.alt && w && sel >= 0) {
    tpl.fields[sel].anchor = w.t;
  } else {
    sel = tpl.fields.findIndex(function (f) { return f.box && inside(p, f.box); });
  }
  render();
};
function opt(v, list) { return list.map(function (o) { return "<option value='" + o[0] + "'" + (o[0] === v ? " selected" : "") + ">" + o[1] + "</option>"; }).join(""); }
function esc(s) { return String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/'/g, "&#39;"); }
function render() {
  var t = document.getElementById("ft");
  while (t.rows.length > 1) t.deleteRow(1);
  tpl.fields.forEach(function (f, i) {
    var r = t.insertRow(); if (i === sel) r.className = "sel";
    r.innerHTML = "<td><input data-k=name value='" + esc(f.name) + "'></td>" +
      "<td><select data-k=type>" + opt(f.type, [["text", "글"], ["number", "숫자"], ["date", "날짜"], ["bizno", "사업자번호"]]) + "</select></td>" +
      "<td><input data-k=anchor value='" + esc(f.anchor) + "' placeholder='없으면 영역 글'></td>" +
      "<td><select data-k=direction>" + opt(f.direction, [["auto", "자동"], ["right", "오른쪽"], ["below", "아래"]]) + "</select></td>" +
      "<td><input data-k=pattern value='" + esc(f.pattern) + "'></td>" +
      "<td><input data-k=column value='" + esc(f.column || "") + "' placeholder='필드 이름'></td>" +
      "<td style='max-width:120px;font-size:11px;color:#555'>" + esc(f.box ? boxText(f.box) : "") + "</td>" +
      "<td><button data-del=1>×</button></td>";
    r.onclick = function (ev) { if (ev.target.tagName === "TD") { sel = i; render(); } };
    r.querySelectorAll("[data-k]").forEach(function (el) {
      el.onchange = function () { f[el.dataset.k] = el.value; sel = i; draw(); dump(); };
      el.onfocus = function () { if (sel !== i) { sel = i; draw(); } };
    });
    r.querySelector("[data-del]").onclick = function () { tpl.fields.splice(i, 1); sel = -1; render(); };
  });
  document.getElementById("al").textContent = tpl.align.length ? tpl.align.map(function (a) { return a.text; }).join(", ") : "없음";
  draw(); dump();
}
function checks() {
  return document.getElementById("checks").value.split("\n").map(function (l) { return l.trim(); }).filter(Boolean).map(function (l) {
    var i = l.indexOf(":"); return i > 0 && l.indexOf("{") > i ? {name: l.slice(0, i).trim(), expr: l.slice(i + 1).trim()} : {name: l, expr: l};
  });
}
function result() {
  var o = {name: document.getElementById("tname").value || tpl.name, pages: document.getElementById("tpages").value, source: D.source};
  if (tpl.align.length) o.align = tpl.align;
  o.fields = tpl.fields.map(function (f) {
    var x = {name: f.name, type: f.type}; if (f.box) x.box = f.box;
    if (f.anchor) { x.anchor = f.anchor; if (f.direction !== "auto") x.direction = f.direction; }
    if (f.pattern) x.pattern = f.pattern; if (f.column) x.column = f.column;
    for (var k in (f.more || {})) x[k] = f.more[k];
    return x;
  });
  var c = checks(); if (c.length) o.checks = c;
  for (var k in (tpl.more || {})) o[k] = tpl.more[k];
  return o;
}
function dump() { document.getElementById("out").value = JSON.stringify(result(), null, 2); }
document.getElementById("save").onclick = function () {
  var o = result(), a = document.createElement("a");
  a.href = URL.createObjectURL(new Blob([JSON.stringify(o, null, 2)], {type: "application/json"}));
  a.download = (o.name || "template") + ".json"; a.click();
};
document.getElementById("load").onchange = function (e) {
  var fr = new FileReader();
  fr.onload = function () {
    var o = JSON.parse(fr.result);
    var known = {name: 1, type: 1, box: 1, anchor: 1, direction: 1, pattern: 1, column: 1};
    tpl = {name: o.name, pages: o.pages || "first", align: o.align || [], more: {}, fields: (o.fields || []).map(function (f) {
      var more = {}; for (var k in f) if (!known[k]) more[k] = f[k];  // nth · stop · lines · pick · required 는 그대로 둔다
      return {name: f.name, type: f.type || "text", box: f.box || null, anchor: Array.isArray(f.anchor) ? f.anchor.join("|") : (f.anchor || ""), direction: f.direction || "auto", pattern: f.pattern || "", column: f.column || "", more: more};
    })};
    ["match", "fixed", "key"].forEach(function (k) { if (o[k] !== undefined) tpl.more[k] = o[k]; });  // 감시 모드 설정
    document.getElementById("tname").value = o.name || ""; document.getElementById("tpages").value = tpl.pages;
    document.getElementById("checks").value = (o.checks || []).map(function (c) { return (c.name ? c.name + ": " : "") + c.expr; }).join("\n");
    sel = -1; render();
  };
  fr.readAsText(e.target.files[0]);
};
["tname", "tpages", "checks"].forEach(function (id) { document.getElementById(id).oninput = dump; });
document.getElementById("tname").value = tpl.name;
if (img.complete) size();
render();
if (location.hash === "#selftest") {  // 자동 점검: 영역 하나 · 기준 글자 · 정렬점을 넣고 결과 JSON을 제목에 남긴다
  var w = D.words[0];
  tpl.fields.push({name: "시험", type: "text", box: [0.05, 0.05, 0.6, 0.3], anchor: w ? w.t : "", direction: "auto", pattern: ""});
  if (w) tpl.align.push({text: w.t, at: [Math.round((w.b[0] + w.b[2]) / 2 * 10000) / 10000, Math.round((w.b[1] + w.b[3]) / 2 * 10000) / 10000]});
  render(); document.title = "SELFTEST " + JSON.stringify(result());
}
</script></html>"""


def design(pdf: Path, page_no: int, dest: Path, engine: str) -> None:
    opt = pe.Options(engine=engine, keep_images=True, pages=str(page_no))
    with ThreadPoolExecutor(max_workers=1) as pool:
        d = pe.extract(pdf, opt, pool)
    if d.error or not d.pages:
        raise SystemExit(f"{pdf}: {d.error or '쪽이 없습니다'}")
    p = d.pages[0]
    if p.image is not None:
        img = p.image.convert("RGB")
    else:
        with pe.open_doc(pdf, None) as doc:
            pix = doc[page_no - 1].get_pixmap(dpi=150)
            img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples) if pix.n == 3 else Image.open(io.BytesIO(pix.tobytes("png"))).convert("RGB")
    img.thumbnail((1600, 1600 * 4))
    buf = io.BytesIO()
    img.save(buf, "PNG")
    words = [{"t": w.text, "c": None if w.conf is None else round(w.conf), "b": [round(w.x0 / p.width, 4), round(w.y0 / p.height, 4),
              round(w.x1 / p.width, 4), round(w.y1 / p.height, 4)]} for w in p.words]
    data = {"name": pdf.stem, "source": f"{pdf.name} {page_no}쪽 ({p.method}, {engine})", "words": words}
    html_ = (DESIGN_HTML.replace("__DATA__", json.dumps(data, ensure_ascii=False))
             .replace("__IMG__", base64.b64encode(buf.getvalue()).decode())
             .replace("__WIDTH__", str(min(img.width, 1100)))
             .replace("__NAME__", pdf.stem).replace("__SOURCE__", data["source"]))
    dest.parent.mkdir(parents=True, exist_ok=True)
    dest.write_text(html_, encoding="utf-8")
    print(f"-> {dest}  (브라우저로 열어 영역을 그리고 「JSON 저장」)", file=sys.stderr)


# ---------------------------------------------------------------- 실행
def main() -> None:
    ap = argparse.ArgumentParser(description="템플릿 모드: PDF의 정해진 자리 값만 뽑아 Excel로")
    sub = ap.add_subparsers(dest="cmd", required=True)
    r = sub.add_parser("run", help="템플릿으로 추출")
    r.add_argument("template", type=Path)
    r.add_argument("input", type=Path, nargs="+", help="PDF 파일 · 폴더")
    r.add_argument("-o", "--output", type=Path)
    r.add_argument("-r", "--recursive", action="store_true")
    r.add_argument("--engine", default="auto", choices=["auto", "paddle", "tesseract", "paddle-vl", "vision"])
    r.add_argument("--no-crops", action="store_true", help="근거 시트에 잘라낸 그림을 넣지 않는다")
    r.add_argument("--low-conf", type=float, default=80, help="이 신뢰도 미만 값을 노랗게 (기본 80)")
    r.add_argument("--password")
    r.add_argument("--no-review", action="store_true", help="검토 화면(<결과>.검토.html)을 만들지 않는다")
    d = sub.add_parser("design", help="템플릿 설계 화면(HTML) 만들기")
    d.add_argument("pdf", type=Path)
    d.add_argument("--page", type=int, default=1)
    d.add_argument("-o", "--output", type=Path)
    d.add_argument("--engine", default="auto", choices=["auto", "paddle", "tesseract", "vision"])
    a = ap.parse_args()

    if a.cmd == "design":
        default_dir = HERE / "outbox" if (HERE / "outbox").is_dir() else Path.cwd()
        design(a.pdf, a.page, a.output or default_dir / f"{a.pdf.stem}.설계.html", pick_engine(a.engine))
        return
    tpl = load_template(a.template)
    files = pe.collect(a.input, a.recursive)
    engine = pick_engine(a.engine)
    recs = extract_records(tpl, files, engine, a.password, previews=not a.no_review)
    dest = a.output or Path.cwd() / f"{tpl.name}.xlsx"
    write_records(tpl, recs, dest, not a.no_crops, a.low_conf)
    if not a.no_review:
        review = dest.with_name(dest.stem + ".검토.html")
        write_review(tpl, recs, review)
        print(f"-> {review}  (브라우저로 열어 눈으로 확인 · 고친 값은 CSV로)", file=sys.stderr)
    bad = sum(1 for rec in recs if rec.error or any(fr.problems for fr in rec.fields.values()) or any(ok is False for _, ok in rec.checks))
    print(f"-> {dest}  (문서 {len(recs)}건, 확인할 것 있는 문서 {bad}건, 엔진 {engine})", file=sys.stderr)


if __name__ == "__main__":
    main()
