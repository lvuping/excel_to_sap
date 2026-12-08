#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.10"
# dependencies = [
#   "pymupdf>=1.26",
#   "pytesseract>=0.3.13",
#   "pillow>=10",
#   "numpy>=1.26",
#   "openpyxl>=3.1",
#   "ocrmac>=1.0; sys_platform == 'darwin'",
# ]
# ///
"""PDF(스캔본 포함)에서 글자 · 표를 뽑아 Excel로 정리한다.

글자 층이 있는 쪽은 PyMuPDF로 그대로 읽고, 스캔본처럼 글자가 없는(또는 깨진) 쪽만 Tesseract로 OCR한다.
표: 글자 층이 있는 쪽은 PyMuPDF find_tables, 스캔한 쪽은 사진에서 찾은 괘선으로 칸 격자를 만들고
비었거나 신뢰도가 낮은 칸만 잘라 다시 OCR한다. 기울어지거나 옆으로 누운 스캔은 먼저 바로 세운다.

  uv run pdf_extract.py 문서.pdf                       # 문서.xlsx (요약 · 본문 · 표마다 시트)
  uv run pdf_extract.py ./pdfs/ -o 정리.xlsx            # 폴더 안 PDF 전부를 한 통합 문서로
  uv run pdf_extract.py 스캔.pdf --ocr always --pages 1-3,5 --words
  uv run pdf_extract.py 문서.pdf --format txt            # 글자만 화면에 (txt · md · json)

필요한 것: Tesseract와 한국어 데이터 (macOS: brew install tesseract tesseract-lang).
"""
from __future__ import annotations

import argparse
import bisect
import json
import os
import re
import statistics
import sys
import threading
from collections import deque
from concurrent.futures import Future, ThreadPoolExecutor
from dataclasses import asdict, dataclass, field
from pathlib import Path

import numpy as np
import pymupdf
from PIL import Image

INPUT_SUFFIXES = {".pdf", ".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp"}
# Apple Vision 이름 -> Tesseract 이름
TESS_LANG = {"ko-KR": "kor", "en-US": "eng", "ja-JP": "jpn", "zh-Hans": "chi_sim", "zh-Hant": "chi_tra"}
VISION_LANG = {v: k for k, v in TESS_LANG.items()}


def warn(msg: str) -> None:
    print(f"[경고] {msg}", file=sys.stderr)


# ---------------------------------------------------------------- 자료 구조
@dataclass
class Word:
    x0: float
    y0: float
    x1: float
    y1: float
    text: str
    conf: float | None = None  # OCR 신뢰도 0~100. 글자 층에서 읽었으면 None


@dataclass
class Cell:
    col: int  # 0부터, 쪽 안에서 줄끼리 맞춘 열 번호
    text: str
    conf: float | None  # 칸 안 단어 중 가장 낮은 신뢰도


@dataclass
class Table:
    index: int  # 쪽 안 순번, 1부터
    rows: list[list[str]]
    confs: list[list[float | None]]
    boxes: list[list[tuple | None]] = field(default_factory=list)  # 칸마다 (x0, y0, x1, y1) pt, 합친 칸 뒤쪽은 None


@dataclass
class PageResult:
    page: int  # 1부터
    method: str  # text | ocr | empty
    chars: int
    text: str
    lines: list[list[Cell]] = field(default_factory=list)
    tables: list[Table] = field(default_factory=list)
    words: list[Word] = field(default_factory=list)
    rotated: int = 0  # OCR 전에 돌린 각도(90 단위)
    skew: float = 0.0  # 기울기 보정 각도
    width: float = 0.0  # 쪽 크기(pt). OCR한 쪽은 회전 · 기울기 보정한 그림 기준
    height: float = 0.0
    image: object = None  # keep_images일 때 처리한 그림(픽셀 좌표 = pt × dpi/72)
    rules: list = field(default_factory=list)  # keep_images일 때 찾은 괘선(픽셀)

    def ocr_confs(self) -> list[float]:
        return [w.conf for w in self.words if w.conf is not None]


@dataclass
class DocResult:
    path: Path
    pages: list[PageResult]
    error: str | None = None


@dataclass
class Options:
    ocr: str = "auto"  # auto | always | never
    engine: str = "tesseract"  # tesseract | vision
    langs: list[str] = field(default_factory=lambda: ["kor", "eng"])
    dpi: int = 300
    psm: int = 3
    min_chars: int = 20
    pages: str | None = None
    password: str | None = None
    gap: float = 1.0
    tables: bool = True
    rotate: bool = True
    jobs: int = 4
    paddle_det: str = "mobile"  # PaddleOCR 글줄 찾기 모델: mobile(기본, 쪽당 수 초) | server(CPU에서 쪽당 2분 넘게 걸림)
    keep_images: bool = False  # 검증용: 처리한 그림 · 괘선을 PageResult에 남긴다


# ---------------------------------------------------------------- 쪽 범위
def parse_pages(spec: str | None, total: int) -> list[int]:
    """'1-3,5' -> [0,1,2,4] (0부터). None이면 전체."""
    if not spec:
        return list(range(total))
    out: list[int] = []
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            start, end = int(a or 1), int(b or total)
        else:
            start = end = int(part)
        for n in range(max(start, 1), min(end, total) + 1):
            if n - 1 not in out:
                out.append(n - 1)
    return out


def _nows(s: str) -> str:
    return re.sub(r"\s", "", s)


def text_layer_ok(text: str, min_chars: int) -> bool:
    """글자 층을 믿어도 되는가. 너무 적거나, 글꼴 인코딩이 깨져 □ · 사용자 영역 문자가 많으면 OCR한다."""
    s = _nows(text)
    if len(s) < min_chars:
        return False
    bad = sum(1 for ch in s if ch == "�" or 0xE000 <= ord(ch) <= 0xF8FF)
    return bad / len(s) < 0.3


# ---------------------------------------------------------------- OCR (작업 스레드에서 돈다)
def render_gray(page: pymupdf.Page, dpi: int) -> Image.Image:
    pix = page.get_pixmap(dpi=dpi, colorspace=pymupdf.csGRAY, alpha=False)
    return Image.frombytes("L", (pix.width, pix.height), pix.samples)


def osd_rotation(img: Image.Image) -> int:
    """Tesseract OSD가 알려 주는, 바로 세우려면 시계 방향으로 돌릴 각도(0 · 90 · 180 · 270)."""
    import pytesseract

    try:
        osd = pytesseract.image_to_osd(img, config="--psm 0", output_type=pytesseract.Output.DICT)
    except Exception:  # 글자가 너무 적으면 OSD가 실패한다
        return 0
    rot = int(osd.get("rotate", 0)) % 360
    return rot if rot and float(osd.get("orientation_conf", 0)) >= 2.0 else 0


def ocr_tesseract(img: Image.Image, langs: list[str], psm: int) -> list[Word]:
    import pytesseract

    d = pytesseract.image_to_data(img, lang="+".join(langs), config=f"--psm {psm}",
                                  output_type=pytesseract.Output.DICT)
    words = []
    for i, t in enumerate(d["text"]):
        t = (t or "").strip()
        conf = float(d["conf"][i])
        if not t or conf < 0:
            continue
        x, y, w, h = d["left"][i], d["top"][i], d["width"][i], d["height"][i]
        words.append(Word(x, y, x + w, y + h, t, conf))
    return words


def ocr_vision(img: Image.Image, langs: list[str]) -> list[Word]:
    from ocrmac import ocrmac

    W, H = img.size
    prefs = [VISION_LANG.get(l, l) for l in langs]
    anns = ocrmac.OCR(img, recognition_level="accurate", language_preference=prefs).recognize()
    # (text, confidence, (x, y, w, h)), 좌표는 0~1, 원점은 왼쪽 아래
    return [Word(x * W, (1 - y - h) * H, (x + w) * W, (1 - y) * H, t.strip(), c * 100)
            for t, c, (x, y, w, h) in anns if t.strip()]


# 글자 인식 모델. 한국어 모델은 영문 · 숫자도 읽는다. 모델 이름을 직접 줘야 lang 기본값(중국어)으로 바뀌지 않는다.
PADDLE_REC = {"kor": "korean_PP-OCRv5_mobile_rec", "eng": "en_PP-OCRv5_mobile_rec",
              "chi_sim": "PP-OCRv5_server_rec", "jpn": "PP-OCRv5_server_rec"}
_PADDLE: dict = {}
_PADDLE_LOCK = threading.Lock()  # PaddleOCR 예측기는 스레드 안전하지 않다


def _paddle(opt: Options):
    if "ocr" not in _PADDLE:
        os.environ.setdefault("PADDLE_PDX_DISABLE_MODEL_SOURCE_CHECK", "True")  # 오프라인: 모델 서버 확인 생략
        from paddleocr import PaddleOCR

        rec = next((PADDLE_REC[l] for l in opt.langs if l in PADDLE_REC and l != "eng"), PADDLE_REC["eng"])
        _PADDLE["ocr"] = PaddleOCR(text_detection_model_name=f"PP-OCRv5_{opt.paddle_det}_det",
                                   text_recognition_model_name=rec,
                                   use_doc_orientation_classify=False, use_doc_unwarping=False,
                                   use_textline_orientation=False)
    return _PADDLE["ocr"]


def ocr_paddle(img: Image.Image, opt: Options) -> list[Word]:
    """PaddleOCR PP-OCRv5. 한 글줄(구절)이 한 Word가 된다. 한국어 모델은 영문 · 숫자도 읽는다."""
    arr = np.asarray(img.convert("RGB"))
    with _PADDLE_LOCK:
        r = _paddle(opt).predict(arr)[0]
    return [Word(float(b[0]), float(b[1]), float(b[2]), float(b[3]), t.strip(), float(s) * 100)
            for t, s, b in zip(r["rec_texts"], r["rec_scores"], r["rec_boxes"]) if t.strip()]


def paddle_rotation(img: Image.Image) -> int:
    """PaddleOCR 문서 방향 모델: 바로 세우려면 시계 방향으로 돌릴 각도."""
    from paddleocr import DocImgOrientationClassification

    with _PADDLE_LOCK:
        if "ori" not in _PADDLE:
            os.environ.setdefault("PADDLE_PDX_DISABLE_MODEL_SOURCE_CHECK", "True")
            _PADDLE["ori"] = DocImgOrientationClassification(model_name="PP-LCNet_x1_0_doc_ori")
        out = _PADDLE["ori"].predict(np.asarray(img.convert("RGB")))[0]
    angle, score = int(out["label_names"][0]), float(out["scores"][0])
    return (360 - angle) % 360 if angle and score >= 0.8 else 0


class _HtmlTable:
    """PaddleOCR-VL이 돌려준 <table> HTML을 칸 격자로. 합친 칸은 첫 칸에만 글을 둔다."""

    @staticmethod
    def parse(src: str) -> list[list[str]]:
        from html.parser import HTMLParser

        rows: list[list[tuple[str, int, int]]] = []

        class P(HTMLParser):
            cell: list[str] | None = None
            span = (1, 1)

            def handle_starttag(self, tag, attrs):
                a = dict(attrs)
                if tag == "tr":
                    rows.append([])
                elif tag in ("td", "th"):
                    self.cell = []
                    self.span = (int(a.get("rowspan") or 1), int(a.get("colspan") or 1))
                elif tag == "br" and self.cell is not None:
                    self.cell.append("\n")

            def handle_endtag(self, tag):
                if tag in ("td", "th") and self.cell is not None:
                    if not rows:
                        rows.append([])
                    rows[-1].append(("".join(self.cell).strip(), *self.span))
                    self.cell = None

            def handle_data(self, data):
                if self.cell is not None:
                    self.cell.append(data)

        P().feed(src)
        grid: dict[tuple[int, int], str] = {}
        taken: set[tuple[int, int]] = set()
        for r, row in enumerate(rows):
            c = 0
            for text, rs, cs in row:
                while (r, c) in taken:
                    c += 1
                grid[(r, c)] = text
                for dr in range(rs):
                    for dc in range(cs):
                        taken.add((r + dr, c + dc))
                c += cs
        if not taken:
            return []
        nr, nc = max(r for r, _ in taken) + 1, max(c for _, c in taken) + 1
        return [[grid.get((r, c), "") for c in range(nc)] for r in range(nr)]


def ocr_paddle_vl(img: Image.Image, opt: Options):
    """PaddleOCR-VL: 쪽 전체를 글 덩어리 · 표(HTML)로 읽는다. 신뢰도는 주지 않는다.
    돌려주는 것: (덩어리 Word 목록, 표 목록, 읽는 순서대로 만든 본문 줄)"""
    with _PADDLE_LOCK:
        if "vl" not in _PADDLE:
            os.environ.setdefault("PADDLE_PDX_DISABLE_MODEL_SOURCE_CHECK", "True")
            from paddleocr import PaddleOCRVL

            _PADDLE["vl"] = PaddleOCRVL()
        out = _PADDLE["vl"].predict(np.asarray(img.convert("RGB")))[0]
    res = out.json["res"] if hasattr(out, "json") else out
    words: list[Word] = []
    tables: list[Table] = []
    body: list[list[Cell]] = []
    for b in res.get("parsing_res_list", []):
        content = str(b.get("block_content") or "").strip()
        if not content:
            continue
        x0, y0, x1, y1 = (float(v) for v in b.get("block_bbox", (0, 0, 0, 0)))
        if b.get("block_label") == "table" and "<t" in content:
            rows = _HtmlTable.parse(content)
            if rows:
                tables.append(Table(len(tables) + 1, rows, [[None] * len(r) for r in rows]))
                body += [[Cell(i, t, None) for i, t in enumerate(r) if t] for r in rows]
                words.append(Word(x0, y0, x1, y1, " ".join(" ".join(r) for r in rows), None))
                continue
        words.append(Word(x0, y0, x1, y1, content, None))
        body += [[Cell(0, line.strip(), None)] for line in content.splitlines() if line.strip()]
    return words, tables, body


def ocr_words(img: Image.Image, opt: Options) -> list[Word]:
    if opt.engine == "paddle":
        return ocr_paddle(img, opt)
    if opt.engine == "vision":
        return ocr_vision(img, opt.langs)
    return merge_syllables(ocr_tesseract(img, opt.langs, opt.psm))


def _merge_runs(rows, starts, ends, max_gap: int = 2) -> list[list[int]]:
    """줄마다 찾은 긴 검은 구간을 이웃 줄끼리 묶어 두꺼운 선 하나로 만든다. [첫 줄, 끝 줄, 시작, 끝]"""
    done: list[list[int]] = []
    active: list[list[int]] = []
    for r, a, b in zip(rows.tolist(), starts.tolist(), ends.tolist()):
        keep, hit = [], None
        for seg in active:
            if seg[1] < r - max_gap:
                done.append(seg)
                continue
            keep.append(seg)
            if hit is None and min(b, seg[3]) - max(a, seg[2]) > 0.5 * min(b - a, seg[3] - seg[2]):
                hit = seg
        active = keep
        if hit:
            hit[1], hit[2], hit[3] = r, min(hit[2], a), max(hit[3], b)
        else:
            active.append([r, r, a, b])
    return done + active


def ruled_lines(gray: np.ndarray, dpi: int, min_frac: float = 0.03, thresh: int = 150):
    """스캔 사진에서 표 괘선(가로 · 세로로 긴 검은 선)을 찾는다. 좌표는 픽셀.
    돌려주는 것: (선 목록, OCR 전에 하얗게 지울 얇은 선의 상자 목록)"""
    dark = gray < thresh
    max_thick = max(3, round(dpi / 72 * 3))  # 3pt보다 두꺼우면 칠한 칸으로 보고 위 · 아래 가장자리를 선으로 쓴다
    out: list[tuple[float, float, float, float]] = []
    erase: list[tuple[int, int, int, int]] = []  # x0, y0, x1, y1 (끝 포함 안 함)
    for horiz in (True, False):
        m = dark if horiz else dark.T
        m = m | (np.roll(m, 1, axis=1) & np.roll(m, -1, axis=1))  # 1px 끊긴 곳 메우기
        min_len = max(25, int(m.shape[1] * min_frac))
        pad = np.zeros((m.shape[0], 1), np.int8)
        d = np.diff(np.hstack([pad, m.astype(np.int8), pad]), axis=1)
        rs, cs = np.nonzero(d == 1)
        _, ce = np.nonzero(d == -1)
        keep = (ce - cs) >= min_len
        for r0, r1, a, b in _merge_runs(rs[keep], cs[keep], ce[keep]):
            thin = r1 - r0 <= max_thick
            for y in ([(r0 + r1) / 2] if thin else [r0, r1]):
                out.append((a, y, b, y) if horiz else (y, a, y, b))
            if thin:
                box = (a, r0 - 1, b, r1 + 2)
                erase.append(box if horiz else (box[1], box[0], box[3], box[2]))
    return out, erase


def deskew_angle(img: Image.Image, limit: float = 5.0, step: float = 0.25) -> float:
    """기울어진 스캔: 글줄이 가장 또렷한 수평 띠가 되는 각도(도, PIL rotate에 그대로 넣는 값)를 찾는다."""
    small = img.copy()
    small.thumbnail((1000, 1000))
    base = (np.asarray(small) < 150)
    if base.mean() < 0.002:
        return 0.0
    mask = Image.fromarray((base * 255).astype(np.uint8))

    def score(a: float) -> float:
        prof = (np.asarray(mask.rotate(a, expand=False, fillcolor=0)) > 127).sum(axis=1).astype(float)
        return float(np.square(np.diff(prof)).sum())

    best = max(np.arange(-limit, limit + step / 2, step), key=score)
    fine = max(np.arange(best - step, best + step + 0.01, 0.05), key=score)
    return round(float(fine), 2) if abs(fine) >= 0.1 else 0.0


@dataclass
class OcrOut:
    words: list[Word]  # 픽셀 좌표
    tables: list[Table]
    size: tuple[int, int]
    rotated: int
    skew: float = 0.0
    image: Image.Image | None = None
    rules: list = field(default_factory=list)
    body: list | None = None  # 엔진이 본문 줄을 직접 만들어 준 경우(paddle-vl)


def ocr_image(img: Image.Image, opt: Options) -> OcrOut:
    rot = 0
    if opt.rotate and opt.engine in ("paddle", "paddle-vl"):
        rot = paddle_rotation(img)
    elif opt.rotate and opt.engine == "tesseract":
        rot = osd_rotation(img)
    if rot:
        img = img.rotate(-rot, expand=True)  # PIL은 반시계 방향이 +
    skew = deskew_angle(img) if opt.rotate else 0.0
    if skew:
        img = img.rotate(skew, expand=True, fillcolor=255, resample=Image.Resampling.BICUBIC)
    if opt.engine == "paddle-vl":  # 표 구조까지 모델이 읽으므로 괘선 · 칸 다시 읽기는 쓰지 않는다
        words, tables, body = ocr_paddle_vl(img, opt)
        return OcrOut(words, tables if opt.tables else [], img.size, rot, skew,
                      img if opt.keep_images else None, [], body)
    arr = np.asarray(img)
    lines, erase = ruled_lines(arr, opt.dpi)
    src = img
    # 괘선이 있으면 Tesseract가 표 안 글자를 그림으로 보고 빠뜨리므로 지우고 읽는다.
    # PaddleOCR은 괘선이 칸을 갈라 주는 편이 낫다(지우면 이웃 칸 글이 한 줄로 붙는다).
    if erase and opt.engine != "paddle":
        arr = arr.copy()
        for x0, y0, x1, y1 in erase:
            arr[max(y0, 0):y1, max(x0, 0):x1] = 255
        src = Image.fromarray(arr)
    words = ocr_words(src, opt)
    tables: list[Table] = []
    if opt.tables:
        tables, words = grid_tables(lines, words, src, opt)
    return OcrOut(words, tables, img.size, rot, skew,
                  img if opt.keep_images else None, lines if opt.keep_images else [])


# ---------------------------------------------------------------- 스캔한 쪽의 표: 괘선 격자
def _cluster(values: list[float], tol: float) -> list[float]:
    groups: list[list[float]] = []
    for v in sorted(values):
        if groups and v - groups[-1][-1] <= tol:
            groups[-1].append(v)
        else:
            groups.append([v])
    return [sum(g) / len(g) for g in groups]


def _inside(w: Word, box) -> bool:
    cx, cy = (w.x0 + w.x1) / 2, (w.y0 + w.y1) / 2
    return box[0] <= cx <= box[2] and box[1] <= cy <= box[3]


def cell_text(words: list[Word]) -> str:
    return "\n".join(" ".join(w.text for w in g) for g in group_lines(words))


def _reocr_cell(img: Image.Image, box, line_h: float, opt: Options) -> list[Word]:
    """칸 하나만 잘라 다시 읽는다. 한 줄 높이면 psm 7(한 줄), 아니면 psm 6(글 덩어리)."""
    from PIL import ImageOps

    x0, y0, x1, y1 = (int(round(v)) for v in box)
    inset = max(2, round(opt.dpi / 72))  # 칸 테두리 괘선은 빼고 자른다
    crop = img.crop((x0 + inset, y0 + inset, x1 - inset + 1, y1 - inset + 1))
    if crop.width < 4 or crop.height < 4:
        return []
    pad = 12
    crop = ImageOps.expand(crop, border=pad, fill=255)
    if opt.engine == "paddle":
        words = ocr_paddle(crop, opt)
    else:
        psm = 7 if (y1 - y0) < 2.2 * line_h else 6
        words = merge_syllables(ocr_tesseract(crop, opt.langs, psm))
    dx, dy = x0 + inset - pad, y0 + inset - pad
    return [Word(w.x0 + dx, w.y0 + dy, w.x1 + dx, w.y1 + dy, w.text, w.conf) for w in words]


def grid_tables(lines, words: list[Word], img: Image.Image, opt: Options) -> tuple[list[Table], list[Word]]:
    """찾은 괘선을 서로 닿는 것끼리 묶어 표 하나로 보고, 가로선 · 세로선으로 칸 격자를 만든다.
    가로로 합친 칸(세로선이 없는 자리)은 첫 열에 글을 둔다. 비었는데 잉크가 있거나, 신뢰도가 낮거나,
    읽은 글줄 하나가 칸 경계를 넘어 이웃 칸 글까지 붙은 칸은 그 칸만 다시 읽는다."""
    tol = 3 * opt.dpi / 72
    H = [l for l in lines if l[1] == l[3]]
    V = [l for l in lines if l[0] == l[2]]
    if len(H) < 2 or len(V) < 2:
        return [], words
    parent = list(range(len(H) + len(V)))

    def find(i: int) -> int:
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    for i, (hx0, hy, hx1, _) in enumerate(H):
        for j, (vx, vy0, _, vy1) in enumerate(V):
            if hx0 - tol <= vx <= hx1 + tol and vy0 - tol <= hy <= vy1 + tol:
                parent[find(i)] = find(len(H) + j)
    comps: dict[int, list[int]] = {}
    for i in range(len(parent)):
        comps.setdefault(find(i), []).append(i)

    arr = np.asarray(img)
    line_h = statistics.median([w.y1 - w.y0 for w in words]) if words else 30.0
    removed: set[int] = set()
    added: list[Word] = []
    tables: list[Table] = []
    for idxs in sorted(comps.values(), key=lambda ix: min((H + V)[i][1] for i in ix)):
        hs = [H[i] for i in idxs if i < len(H)]
        vs = [V[i - len(H)] for i in idxs if i >= len(H)]
        if len(hs) < 2 or len(vs) < 2:
            continue
        ys, xs = _cluster([h[1] for h in hs], tol), _cluster([v[0] for v in vs], tol)
        ncol = len(xs) - 1
        rows_t: list[list[str]] = []
        rows_c: list[list[float | None]] = []
        rows_b: list[list[tuple | None]] = []
        for y0, y1 in zip(ys, ys[1:]):
            if y1 - y0 < tol:
                continue
            mid = (y0 + y1) / 2
            bounds = [x for x in xs if any(abs(v[0] - x) <= tol and v[1] - tol <= mid <= v[3] + tol for v in vs)]
            if len(bounds) < 2:
                continue
            rt: list[str] = [""] * ncol
            rc: list[float | None] = [None] * ncol
            rb: list[tuple | None] = [None] * ncol
            for left, right in zip(bounds, bounds[1:]):
                box = (left, y0, right, y1)
                inside = [w for w in words if id(w) not in removed and _inside(w, box)]
                confs = [w.conf for w in inside if w.conf is not None]
                if opt.engine != "vision":
                    m = max(4, round(opt.dpi / 72) + 2)
                    ink = arr[int(y0) + m:int(y1) - m, int(left) + m:int(right) - m]
                    has_ink = ink.size > 0 and (ink < 150).mean() > 0.003
                    spans = [w for w in inside if w.x0 < left - tol or w.x1 > right + tol]
                    if (not inside and has_ink) or (confs and min(confs) < 75) or spans:
                        new = _reocr_cell(img, box, line_h, opt)
                        new_conf = statistics.mean(w.conf for w in new) if new else -1
                        if new and (spans or not confs or new_conf > statistics.mean(confs)):
                            removed.update(id(w) for w in inside)
                            added.extend(new)
                            inside = new
                            confs = [w.conf for w in new if w.conf is not None]
                col = xs.index(left)
                rt[col] = cell_text(inside)
                rc[col] = min(confs) if confs else None
                rb[col] = box
            rows_t.append(rt)
            rows_c.append(rc)
            rows_b.append(rb)
        if len(rows_t) >= 2 and ncol >= 2 and any(c for r in rows_t for c in r):
            tables.append(Table(len(tables) + 1, rows_t, rows_c, rows_b))
    return tables, [w for w in words if id(w) not in removed] + added


# ---------------------------------------------------------------- 줄 · 칸 짜기
def group_lines(words: list[Word]) -> list[list[Word]]:
    """세로 가운데가 앞 줄 높이 안에 들면 같은 줄. 줄 안은 왼→오른쪽."""
    groups: list[list[Word]] = []
    top = bot = 0.0
    for w in sorted(words, key=lambda w: (w.y0, w.x0)):
        cy = (w.y0 + w.y1) / 2
        if groups and top <= cy <= bot:
            groups[-1].append(w)
            top, bot = min(top, w.y0), max(bot, w.y1)
        else:
            groups.append([w])
            top, bot = w.y0, w.y1
    for g in groups:
        g.sort(key=lambda w: w.x0)
    return groups


def merge_syllables(words: list[Word], factor: float = 0.25) -> list[Word]:
    """Tesseract 한국어는 한 낱말을 음절마다 끊어 내는 일이 많다('가 온 모터스').
    같은 줄에서 글자 높이의 factor배보다 가깝게 붙은 조각은 띄어쓰기 없이 한 단어로 합친다."""
    out: list[Word] = []
    for g in group_lines(words):
        h = statistics.median(w.y1 - w.y0 for w in g)
        cur = g[0]
        for w in g[1:]:
            if w.x0 - cur.x1 < factor * h:
                confs = [c for c in (cur.conf, w.conf) if c is not None]
                cur = Word(cur.x0, min(cur.y0, w.y0), max(cur.x1, w.x1), max(cur.y1, w.y1),
                           cur.text + w.text, min(confs) if confs else None)
            else:
                out.append(cur)
                cur = w
        out.append(cur)
    return out


def build_lines(words: list[Word], page_width: float, gap: float) -> list[list[Cell]]:
    """단어를 위→아래 줄로 묶고, 줄 안에서 넓게 떨어진 곳을 칸으로 나눈 뒤, 쪽 전체에서 칸의 왼쪽 끝을 맞춰 열 번호를 준다."""
    if not words:
        return []
    raw: list[list[list[Word]]] = []
    for g in group_lines(words):
        h = statistics.median(w.y1 - w.y0 for w in g)
        cells, cur = [], [g[0]]
        for prev, w in zip(g, g[1:]):
            if w.x0 - prev.x1 > gap * h:
                cells.append(cur)
                cur = [w]
            else:
                cur.append(w)
        cells.append(cur)
        raw.append(cells)

    tol = page_width * 0.015
    xs = sorted(c[0].x0 for cells in raw for c in cells)
    clusters: list[list[float]] = []
    for x in xs:
        if clusters and x - clusters[-1][-1] <= tol:
            clusters[-1].append(x)
        else:
            clusters.append([x])
    anchors = [c[0] for c in clusters if len(c) >= 2] or [xs[0]]

    out: list[list[Cell]] = []
    for cells in raw:
        row, prev = [], -1
        for c in cells:
            idx = max(bisect.bisect_right(anchors, c[0].x0 + tol) - 1, 0, prev + 1)
            confs = [w.conf for w in c if w.conf is not None]
            row.append(Cell(idx, " ".join(w.text for w in c), min(confs) if confs else None))
            prev = idx
        out.append(row)
    return out


def lines_text(lines: list[list[Cell]]) -> str:
    return "\n".join("  ".join(c.text for c in row) for row in lines)


# ---------------------------------------------------------------- 표
def _cell_conf(bbox, words: list[Word]) -> float | None:
    x0, y0, x1, y1 = bbox
    cs = [w.conf for w in words if w.conf is not None
          and x0 <= (w.x0 + w.x1) / 2 <= x1 and y0 <= (w.y0 + w.y1) / 2 <= y1]
    return min(cs) if cs else None


def tables_on(page: pymupdf.Page, words: list[Word], add_lines=None) -> list[Table]:
    try:
        found = page.find_tables(add_lines=add_lines) if add_lines else page.find_tables()
    except Exception as e:
        warn(f"표 찾기 실패: {e}")
        return []
    out: list[Table] = []
    for t in found.tables:
        rows = [[(c or "").strip() for c in r] for r in t.extract()]
        if len(rows) < 2 or max(len(r) for r in rows) < 2:
            continue  # 쪽 테두리 같은 칸 하나짜리 상자는 표가 아니다
        if not any(c for r in rows for c in r):
            continue
        confs = [[_cell_conf(cb, words) if cb else None for cb in row.cells] for row in t.rows]
        boxes = [[tuple(cb) if cb else None for cb in row.cells] for row in t.rows]
        out.append(Table(len(out) + 1, rows, confs, boxes))
    return out


# ---------------------------------------------------------------- 쪽 처리
def _layer_words(page: pymupdf.Page) -> list[Word]:
    mat = page.rotation_matrix if page.rotation else None
    out = []
    for x0, y0, x1, y1, t, *_ in page.get_text("words"):
        if not t.strip():
            continue
        if mat is not None:  # 돌려 놓은 쪽은 보이는 방향 좌표로
            r = pymupdf.Rect(x0, y0, x1, y1) * mat
            x0, y0, x1, y1 = r
        out.append(Word(x0, y0, x1, y1, t))
    return out


def text_page(page: pymupdf.Page, text: str, opt: Options) -> PageResult:
    words = _layer_words(page)
    return PageResult(page.number + 1, "text" if text else "empty", len(_nows(text)), text,
                      build_lines(words, page.rect.width, opt.gap),
                      tables_on(page, words) if opt.tables and words else [], words,
                      width=page.rect.width, height=page.rect.height)


def ocr_page_result(page_no: int, o: OcrOut, opt: Options) -> PageResult:
    k = 72 / opt.dpi  # 픽셀 -> pt
    words = [Word(w.x0 * k, w.y0 * k, w.x1 * k, w.y1 * k, w.text, w.conf) for w in o.words]
    rows = o.body if o.body is not None else build_lines(words, o.size[0] * k, opt.gap)
    text = lines_text(rows)
    for t in o.tables:  # 칸 위치도 pt로
        t.boxes = [[tuple(v * k for v in b) if b else None for b in row] for row in t.boxes]
    return PageResult(page_no, "ocr" if text else "empty", len(_nows(text)), text, rows, o.tables, words,
                      o.rotated, o.skew, o.size[0] * k, o.size[1] * k, o.image, o.rules)


def open_doc(path: Path, password: str | None) -> pymupdf.Document:
    doc = pymupdf.open(path)
    if not doc.is_pdf:  # 사진 파일은 PDF로 바꿔 같은 길로 보낸다
        pdf = pymupdf.open("pdf", doc.convert_to_pdf())
        doc.close()
        doc = pdf
    if doc.needs_pass and not doc.authenticate(password or ""):
        doc.close()
        raise ValueError("암호가 걸린 PDF입니다. --password 를 주세요.")
    return doc


def extract(path: Path, opt: Options, pool: ThreadPoolExecutor) -> DocResult:
    try:
        doc = open_doc(path, opt.password)
    except Exception as e:
        return DocResult(path, [], str(e))
    results: dict[int, PageResult] = {}
    pending: deque[tuple[int, str, Future]] = deque()

    def finish_one() -> None:
        i, text, fut = pending.popleft()
        page = doc[i]
        try:
            res = ocr_page_result(i + 1, fut.result(), opt)
        except Exception as e:  # OCR 엔진이 없거나 실패하면 글자 층이라도 남긴다
            warn(f"{path.name} {i + 1}쪽 OCR 실패: {e}")
            res = text_page(page, text, opt)
        if res.method == "empty" and _nows(text):
            res = text_page(page, text, opt)
        results[i] = res

    with doc:
        for i in parse_pages(opt.pages, doc.page_count):
            page = doc[i]
            text = re.sub(r"\n\s*\n", "\n", page.get_text("text", sort=True)).strip()
            need = opt.ocr == "always" or (opt.ocr == "auto" and not text_layer_ok(text, opt.min_chars))
            if need:
                pending.append((i, text, pool.submit(ocr_image, render_gray(page, opt.dpi), opt)))
                while len(pending) > opt.jobs * 2:  # 렌더한 사진이 메모리에 너무 쌓이지 않게
                    finish_one()
            else:
                results[i] = text_page(page, text, opt)
        while pending:
            finish_one()
    return DocResult(path, [results[i] for i in sorted(results)])


# ---------------------------------------------------------------- 출력: 글자
def render_text(doc: DocResult, fmt: str) -> str:
    if fmt == "json":
        d = {"file": str(doc.path), "error": doc.error,
             "pages": [{"page": p.page, "method": p.method, "chars": p.chars, "rotated": p.rotated,
                        "text": p.text, "tables": [t.rows for t in p.tables],
                        "lines": [[asdict(c) for c in row] for row in p.lines]} for p in doc.pages]}
        return json.dumps(d, ensure_ascii=False, indent=2)
    if fmt == "md":
        return "\n\n".join(f"## {p.page}쪽 ({p.method})\n\n{p.text}" for p in doc.pages)
    return "\n\n".join(f"===== {p.page}쪽 ({p.method}) =====\n{p.text}" for p in doc.pages)


# ---------------------------------------------------------------- 출력: Excel
NUM_RE = re.compile(r"^[-+]?(\d{1,3}(,\d{3})+|\d+)(\.\d+)?$")


def cell_value(s: str, numbers: bool):
    """'1,234,000' 같은 글은 숫자로 바꿔 Excel에서 계산되게 한다. 0으로 시작하는 코드 · 15자리 넘는 번호는 글로 둔다."""
    from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

    s = ILLEGAL_CHARACTERS_RE.sub("", s)
    t = s.strip()
    if not numbers or not NUM_RE.match(t):
        return s, None
    body = t.lstrip("+-")
    if (len(body) > 1 and body[0] == "0" and not body.startswith("0.")) or len(re.sub(r"\D", "", t)) > 15:
        return s, None
    dec = len(t.split(".")[1]) if "." in t else 0
    v = float(t.replace(",", ""))
    if "," in t:
        fmt = "#,##0" + ("." + "0" * dec if dec else "")
    else:
        fmt = "0." + "0" * dec if dec else None
    return (int(v) if dec == 0 else v), fmt


def _width(v) -> float:
    s = str(v) if v is not None else ""
    longest = max((sum(2 if ord(ch) > 0x2E80 else 1 for ch in line) for line in s.split("\n")), default=0)
    return longest


def write_xlsx(docs: list[DocResult], dest: Path, opt: Options, numbers: bool, low_conf: float,
               with_words: bool) -> dict:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    LOW = PatternFill("solid", fgColor="FFF2CC")
    HEAD_FILL = PatternFill("solid", fgColor="E7E6E6")
    BOLD = Font(bold=True)
    WRAP = Alignment(wrap_text=True, vertical="top")

    wb = Workbook()
    ws_sum = wb.active
    ws_sum.title = "요약"
    ws_body = wb.create_sheet("본문")

    def put(ws, r, c, raw, conf=None, bold=False):
        v, fmt = cell_value(raw, numbers) if isinstance(raw, str) else (raw, None)
        cell = ws.cell(row=r, column=c, value=v)
        if fmt:
            cell.number_format = fmt
        if isinstance(v, str) and "\n" in v:
            cell.alignment = WRAP
        if conf is not None and conf < low_conf:
            cell.fill = LOW
        if bold:
            cell.font = BOLD
        return cell

    def header(ws, names):
        for c, n in enumerate(names, 1):
            cell = ws.cell(row=1, column=c, value=n)
            cell.font, cell.fill = BOLD, HEAD_FILL
        ws.freeze_panes = "A2"

    def fit(ws, cap=60, floor=6):
        widths: dict[int, float] = {}
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is not None:
                    widths[cell.column] = max(widths.get(cell.column, 0), _width(cell.value))
        for col, w in widths.items():
            ws.column_dimensions[ws.cell(row=1, column=col).column_letter].width = min(cap, max(floor, w * 1.1 + 2))

    # 본문
    max_col = max((c.col for d in docs for p in d.pages for row in p.lines for c in row), default=-1) + 1
    header(ws_body, ["파일", "쪽", "줄", "방식"] + [f"칸{i + 1}" for i in range(max_col)])
    r = 2
    for d in docs:
        for p in d.pages:
            for n, row in enumerate(p.lines, 1):
                ws_body.cell(row=r, column=1, value=d.path.name)
                ws_body.cell(row=r, column=2, value=p.page)
                ws_body.cell(row=r, column=3, value=n)
                ws_body.cell(row=r, column=4, value=p.method)
                for c in row:
                    put(ws_body, r, 5 + c.col, c.text, c.conf)
                r += 1
    ws_body.auto_filter.ref = f"A1:{ws_body.cell(row=max(r - 1, 1), column=max(4, 4 + max_col)).coordinate}"
    fit(ws_body, cap=40)

    # 표마다 시트
    table_index = []
    used = {"요약", "본문", "단어"}
    n_tab = 0
    for d in docs:
        for p in d.pages:
            for t in p.tables:
                n_tab += 1
                stem = re.sub(r"[\[\]:*?/\\']", "_", d.path.stem)[:14]
                name = f"표{n_tab:03d}_{stem}_p{p.page}"[:31]
                while name in used:
                    name = name[:28] + f"_{n_tab % 100:02d}"
                used.add(name)
                ws = wb.create_sheet(name)
                ws.cell(row=1, column=1, value=f"{d.path.name} · {p.page}쪽 · 표{t.index} ({p.method})").font = BOLD
                for ri, row in enumerate(t.rows):
                    for ci, txt in enumerate(row):
                        conf = t.confs[ri][ci] if ri < len(t.confs) and ci < len(t.confs[ri]) else None
                        put(ws, 3 + ri, 1 + ci, txt, conf, bold=(ri == 0))
                ws.freeze_panes = "A4"
                fit(ws)
                table_index.append((name, d.path.name, p.page, len(t.rows), max(len(x) for x in t.rows)))

    # 단어 (OCR한 쪽만)
    if with_words:
        ws_w = wb.create_sheet("단어")
        header(ws_w, ["파일", "쪽", "단어", "신뢰도", "x0", "y0", "x1", "y1"])
        r = 2
        for d in docs:
            for p in d.pages:
                for w in p.words:
                    if w.conf is None:
                        continue
                    vals = [d.path.name, p.page, w.text, round(w.conf, 1)] + [round(v, 1) for v in (w.x0, w.y0, w.x1, w.y1)]
                    for c, v in enumerate(vals, 1):
                        cell = ws_w.cell(row=r, column=c, value=v)
                    if w.conf < low_conf:
                        ws_w.cell(row=r, column=3).fill = LOW
                    r += 1
        ws_w.auto_filter.ref = f"A1:H{max(r - 1, 1)}"
        fit(ws_w)

    # 요약
    header(ws_sum, ["파일", "쪽", "방식", "글자 수", "줄 수", "표 수", "OCR 평균 신뢰도", f"신뢰도 {low_conf:g} 미만 단어", "돌린 각도", "기울기 보정", "오류"])
    r = 2
    totals = {"files": len(docs), "pages": 0, "ocr_pages": 0, "tables": n_tab, "errors": 0}
    for d in docs:
        if d.error:
            totals["errors"] += 1
            for c, v in enumerate([d.path.name] + [None] * 9 + [d.error], 1):
                ws_sum.cell(row=r, column=c, value=v)
            r += 1
            continue
        for p in d.pages:
            totals["pages"] += 1
            totals["ocr_pages"] += p.method == "ocr"
            confs = p.ocr_confs()
            vals = [d.path.name, p.page, p.method, p.chars, len(p.lines), len(p.tables),
                    round(statistics.mean(confs), 1) if confs else None,
                    sum(c < low_conf for c in confs) if confs else None, p.rotated or None, p.skew or None, None]
            for c, v in enumerate(vals, 1):
                ws_sum.cell(row=r, column=c, value=v)
            r += 1
    ws_sum.auto_filter.ref = f"A1:K{max(r - 1, 1)}"
    r += 1
    if table_index:
        for c, v in enumerate(["표 시트", "파일", "쪽", "행", "열"], 1):
            cell = ws_sum.cell(row=r, column=c, value=v)
            cell.font, cell.fill = BOLD, HEAD_FILL
        r += 1
        for name, fname, page, nr, nc in table_index:
            cell = ws_sum.cell(row=r, column=1, value=name)
            cell.hyperlink = f"#'{name}'!A1"
            cell.style = "Hyperlink"
            for c, v in enumerate([fname, page, nr, nc], 2):
                ws_sum.cell(row=r, column=c, value=v)
            r += 1
        r += 1
    note = (f"OCR: {opt.engine} {'+'.join(opt.langs)} · {opt.dpi}dpi · psm {opt.psm} · 모드 {opt.ocr}. "
            f"노란 칸은 OCR 신뢰도 {low_conf:g} 미만이라 원본과 대조가 필요한 곳.")
    ws_sum.cell(row=r, column=1, value=note)
    fit(ws_sum, cap=40)
    ws_sum.column_dimensions["A"].width = max(ws_sum.column_dimensions["A"].width or 0, 24)

    dest.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dest)
    return totals


# ---------------------------------------------------------------- 실행
def collect(inputs: list[Path], recursive: bool) -> list[Path]:
    files: list[Path] = []
    for p in inputs:
        if p.is_dir():
            it = p.rglob("*") if recursive else p.iterdir()
            files += sorted(f for f in it if f.is_file() and f.suffix.lower() in INPUT_SUFFIXES
                            and not f.name.startswith("."))
        elif p.exists():
            files.append(p)
        else:
            raise SystemExit(f"파일이 없습니다: {p}")
    if not files:
        raise SystemExit("읽을 PDF가 없습니다.")
    return files


def check_tesseract(langs: list[str]) -> None:
    import pytesseract

    try:
        have = set(pytesseract.get_languages(config=""))
    except Exception:
        raise SystemExit("tesseract가 없습니다. macOS: brew install tesseract tesseract-lang")
    missing = [l for l in langs if l not in have]
    if missing:
        raise SystemExit(f"Tesseract 언어 데이터가 없습니다: {', '.join(missing)} (macOS: brew install tesseract-lang)")


def main() -> None:
    ap = argparse.ArgumentParser(description="PDF 글자 · 표를 뽑아 Excel로 정리(글자 층 우선, 없으면 Tesseract OCR)")
    ap.add_argument("input", type=Path, nargs="+", help="PDF(또는 사진) 파일 · 폴더, 여러 개 가능")
    ap.add_argument("-o", "--output", type=Path, help="저장할 파일. xlsx면 모든 입력을 한 통합 문서로")
    ap.add_argument("--format", choices=["xlsx", "txt", "json", "md"], help="기본: -o 확장자, 없으면 xlsx")
    ap.add_argument("-r", "--recursive", action="store_true", help="폴더 아래 폴더까지")
    ap.add_argument("--ocr", choices=["auto", "always", "never"], default="auto",
                    help="auto: 글자 층이 없거나 깨진 쪽만 OCR (기본)")
    ap.add_argument("--engine", choices=["tesseract", "paddle", "paddle-vl", "vision"], default="tesseract",
                    help="OCR 엔진 (paddle: PaddleOCR PP-OCRv5, 한글에 강함 / paddle-vl: PaddleOCR-VL, 표 구조까지 · GPU 권장 / vision: macOS)")
    ap.add_argument("--paddle-det", choices=["mobile", "server"], default="mobile",
                    help="PaddleOCR 글줄 찾기 모델 (기본 mobile. server는 CPU에서 매우 느림)")
    ap.add_argument("--lang", default="kor+eng", help="OCR 언어, 예: kor+eng, jpn (기본 kor+eng)")
    ap.add_argument("--dpi", type=int, default=300, help="OCR용 렌더 해상도 (기본 300)")
    ap.add_argument("--psm", type=int, default=3, help="Tesseract 쪽 분할 방식 (기본 3 자동, 표가 많으면 6 · 11도 시험)")
    ap.add_argument("--min-chars", type=int, default=20, help="auto에서 글자 층이 이보다 적으면 OCR (기본 20)")
    ap.add_argument("--pages", help="쪽 범위, 예: 1-3,5")
    ap.add_argument("--password", help="암호 걸린 PDF의 암호")
    ap.add_argument("--gap", type=float, default=1.0, help="줄 안에서 글자 높이의 몇 배 넘게 떨어지면 다른 칸으로 (기본 1.0)")
    ap.add_argument("--no-tables", action="store_true", help="표 찾기를 끈다")
    ap.add_argument("--no-rotate", action="store_true", help="스캔 방향 자동 바로잡기를 끈다")
    ap.add_argument("--no-numbers", action="store_true", help="'1,234' 같은 글을 숫자로 바꾸지 않는다")
    ap.add_argument("--words", action="store_true", help="OCR 단어 · 신뢰도 · 위치 시트를 더한다")
    ap.add_argument("--low-conf", type=float, default=60, help="이 신뢰도 미만 칸을 노랗게 (기본 60)")
    ap.add_argument("--jobs", type=int, default=min(4, os.cpu_count() or 1), help="동시에 OCR할 쪽 수")
    a = ap.parse_args()

    langs = [TESS_LANG.get(s.strip(), s.strip()) for s in re.split(r"[+,]", a.lang) if s.strip()]
    opt = Options(ocr=a.ocr, engine=a.engine, langs=langs, dpi=a.dpi, psm=a.psm, min_chars=a.min_chars,
                  pages=a.pages, password=a.password, gap=a.gap, tables=not a.no_tables,
                  rotate=not a.no_rotate, jobs=max(1, a.jobs), paddle_det=a.paddle_det)
    fmt = a.format or (a.output.suffix.lower().lstrip(".") if a.output and a.output.suffix.lower()
                       in {".xlsx", ".txt", ".json", ".md"} else "xlsx")
    files = collect(a.input, a.recursive)
    if opt.engine == "tesseract" and opt.ocr != "never":
        check_tesseract(langs)
    if opt.engine in ("paddle", "paddle-vl"):
        try:
            import paddleocr  # noqa: F401
        except ImportError:
            raise SystemExit("PaddleOCR이 없습니다: uv run --with paddlepaddle --with 'paddleocr[doc-parser]' pdf_extract.py --engine paddle …")
    if opt.jobs > 1 and opt.engine == "tesseract":
        os.environ.setdefault("OMP_THREAD_LIMIT", "1")  # 쪽을 나눠 돌릴 때 Tesseract 안 스레드는 하나로

    docs: list[DocResult] = []
    with ThreadPoolExecutor(max_workers=opt.jobs) as pool:
        for f in files:
            d = extract(f, opt, pool)
            docs.append(d)
            if d.error:
                warn(f"{f.name}: {d.error}")
            else:
                n_ocr = sum(p.method == "ocr" for p in d.pages)
                n_tab = sum(len(p.tables) for p in d.pages)
                print(f"{f.name}: {len(d.pages)}쪽 (OCR {n_ocr}), 표 {n_tab}", file=sys.stderr)

    if fmt == "xlsx":
        if a.output:
            dest = a.output
        elif len(a.input) == 1 and a.input[0].is_file():
            dest = a.input[0].with_suffix(".xlsx")
        else:
            base = a.input[0] if a.input[0].is_dir() else a.input[0].parent
            dest = base / f"{base.resolve().name}-추출.xlsx"
        t = write_xlsx(docs, dest, opt, not a.no_numbers, a.low_conf, a.words)
        print(f"-> {dest}  (파일 {t['files']}, 쪽 {t['pages']}, OCR {t['ocr_pages']}, 표 {t['tables']}, 오류 {t['errors']})",
              file=sys.stderr)
        return

    ext = "." + fmt
    if len(docs) == 1 and not (a.output and a.output.is_dir()):
        out = render_text(docs[0], fmt)
        if a.output:
            a.output.write_text(out, encoding="utf-8")
            print(f"-> {a.output}", file=sys.stderr)
        else:
            print(out)
        return
    for d in docs:
        dest = (a.output or d.path.parent) / (d.path.stem + ext)
        dest.parent.mkdir(parents=True, exist_ok=True)
        dest.write_text(render_text(d, fmt), encoding="utf-8")
        print(f"{d.path.name} -> {dest}", file=sys.stderr)


if __name__ == "__main__":
    main()
