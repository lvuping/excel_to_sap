#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.10,<3.13"
# dependencies = ["pymupdf>=1.26", "pillow>=10", "numpy>=1.26", "openpyxl>=3.1", "paddlepaddle>=3", "paddleocr>=3"]
# ///
"""폴더 감시: 넣는 폴더에 문서가 들어오면 읽어서 Excel 한 파일에 쌓고, 원본은 다른 폴더로 옮긴다.

  ./run.sh watch          # watch/inbox 를 지켜본다. 끝내려면 Ctrl+C
  ./run.sh demo           # 시연: demo/ 에 샘플을 차례로 넣어 보이고 모니터 화면을 연다
  uv run watch.py --inbox 받은문서 --done 처리완료 --failed 확인필요 --excel 결과/정리.xlsx

문서 하나가 들어오면
  1. 다 복사될 때까지 기다렸다가(크기가 --settle 초 동안 그대로면) 읽는다.
     글자 층이 있으면 PDF 글자를 그대로 읽고, 스캔 · 사진이면 OCR한다(pdf_extract.py).
  2. templates/*.json 가운데 맞는 양식을 고른다(match 낱말, 그것으로 못 가리면 필드가 가장 많이 읽히는 양식).
  3. 필드 값을 정리 Excel의 정해진 열에 한 행으로 넣는다. 열은 양식.xlsx 첫 시트의 머리글이 정한다.
     OCR로 읽은 값은 노랑(신뢰도가 낮거나 형식이 안 맞으면 주황), PDF 글자로 읽은 값은 색 없음, 못 찾은 값은 빨강.
  4. 원본을 done/ 으로(못 읽었으면 failed/ 로) 옮긴다.
진행은 터미널과 <root>/모니터.html(1초마다 스스로 갱신, 서버 없이 파일로 열린다)에서 본다.
"""
from __future__ import annotations

import argparse
import json
import os
import shutil
import signal
import sys
import threading
import time
from collections import deque
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, replace
from datetime import date
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import pdf_extract as pe  # noqa: E402
import template_extract as te  # noqa: E402

# 머리글이 이 이름이면 읽은 값이 아니라 처리 정보를 넣는다. 그 밖의 머리글은 템플릿 필드(column 또는 이름)와 맞춘다.
SYS_COLS = ("처리 시각", "파일", "쪽", "문서 종류", "읽은 방식", "검산", "확인할 곳", "옮긴 곳")
DEFAULT_FORMAT = [("처리 시각", 19), ("파일", 36), ("문서 종류", 11), ("읽은 방식", 13), ("일자", 12), ("문서번호", 30),
                  ("공급자", 24), ("공급자 등록번호", 16), ("공급받는자", 24), ("공급받는자 등록번호", 18), ("통화", 6),
                  ("공급가액", 14), ("세액", 12), ("합계", 14), ("검산", 9), ("확인할 곳", 44), ("옮긴 곳", 40)]
FILLS = {"ocr": "FFF2CC", "low": "F8CBAD", "bad": "FDE0E0", "good": "E3F6E8"}
LEGEND = [("", "색 없음", "PDF 글자를 그대로 읽은 값", "PDF 글자"),
          ("ocr", "노랑", "OCR로 읽은 값. 틀릴 수 있으니 원본과 견주어 봅니다", "OCR"),
          ("low", "주황", "OCR로 읽은 값 가운데 신뢰도가 낮거나 형식이 맞지 않는 값. 꼭 확인합니다", "OCR · 확인 필요"),
          ("bad", "빨강", "값을 찾지 못했거나 검증에 실패한 칸", "값 없음 · 검증 실패"),
          ("good", "초록", "검산이 맞는 칸(검산 열)", "검산 맞음")]
RESULT = {"ok": "정리됨", "check": "확인 필요", "fail": "못 읽음"}
LOG_HEAD = ["처리 시각", "파일", "결과", "문서 종류", "읽은 방식", "걸린 시간(초)", "옮긴 곳", "메모"]
KEEP = 300  # 모니터 · 기록 파일에 남겨 두는 최근 문서 수(Excel에는 모두 남는다)
IGNORE_NAMES = {"thumbs.db", "desktop.ini"}
IGNORE_TAILS = (".tmp", ".part", ".partial", ".crdownload", ".download")
COLORS = {"in": "36", "ok": "32", "warn": "33", "err": "31", "demo": "1;35"}


class Fail(Exception):
    """이 문서는 정리할 수 없다(원본을 failed/ 로 보낸다)."""


def write_atomic(path: Path, text: str) -> None:
    tmp = path.with_name(path.name + ".tmp")
    tmp.write_text(text, encoding="utf-8")
    os.replace(tmp, path)


def ignorable(name: str) -> bool:
    n = name.lower()
    return n.startswith((".", "~$")) or n in IGNORE_NAMES or n.endswith(IGNORE_TAILS)


def can_open(path: Path) -> bool:
    try:
        with open(path, "rb") as fh:
            fh.read(1)
        return True
    except OSError:  # 아직 복사 중(Windows는 잠겨 있다)
        return False


def shown(path: Path, root: Path) -> str:
    """모니터 · Excel에 적는 경로: root 안이면 root 기준 상대 경로."""
    try:
        return path.resolve().relative_to(root.resolve()).as_posix()
    except ValueError:
        return str(path)


# ---------------------------------------------------------------- 정리 Excel
def make_format(dest: Path) -> None:
    """기본 양식. 머리글 행을 Excel에서 고치면(순서 · 이름 · 지우기) 그 뒤에 새로 만드는 정리 Excel의 열이 그렇게 바뀐다.
    이미 있는 정리 Excel은 자기 머리글을 따른다."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "정리"
    for c, (name, width) in enumerate(DEFAULT_FORMAT, 1):
        cell = ws.cell(row=1, column=c, value=name)
        cell.font, cell.fill = Font(bold=True), PatternFill("solid", fgColor="E7E6E6")
        cell.alignment = Alignment(vertical="center")
        ws.column_dimensions[get_column_letter(c)].width = width
    ws.freeze_panes = "C2"
    dest.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dest)


def header_of(ws) -> tuple[int, dict[str, int]]:
    """첫 20행 안에서 서로 다른 글이 든 칸이 2개 이상인 첫 행이 머리글이다(그 위에 제목 행이 있어도 된다)."""
    for r in range(1, min(ws.max_row, 20) + 1):
        cols: dict[str, int] = {}
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=r, column=c).value
            if isinstance(v, str) and v.strip():
                cols.setdefault(v.strip(), c)
        if len(cols) >= 2:
            return r, cols
    return 0, {}


def last_row(ws, head: int) -> int:
    r = ws.max_row
    while r > head and all(ws.cell(row=r, column=c).value in (None, "") for c in range(1, ws.max_column + 1)):
        r -= 1
    return max(r, head)


class Book:
    """정리 Excel 한 파일. 양식(xlsx) 첫 시트의 머리글 아래에 문서(여러 쪽을 읽는 양식이면 쪽)마다 한 행을 쌓는다."""

    def __init__(self, path: Path, fmt: Path):
        self.path, self.fmt = path, fmt

    def _open(self):
        from openpyxl import load_workbook

        src = self.path if self.path.exists() else self.fmt
        wb = load_workbook(src)
        ws = wb.worksheets[0]
        head, cols = header_of(ws)
        if not cols:
            raise ValueError(f"{src.name}: 첫 시트에서 머리글 행을 찾지 못했습니다")
        return wb, ws, head, cols

    def columns(self) -> list[str]:
        wb, _, _, cols = self._open()
        wb.close()
        return sorted(cols, key=cols.get)

    def append(self, entries: list[dict]) -> dict[int, int]:
        """entries를 쓰고 {문서 id: 정리 시트 행 번호}를 돌려준다. 파일이 Excel에 열려 있으면 PermissionError(Windows)."""
        from openpyxl.styles import Alignment, PatternFill

        wb, ws, head, cols = self._open()
        fills = {k: PatternFill("solid", fgColor=v) for k, v in FILLS.items()}
        log = self._log_sheet(wb)
        self._legend_sheet(wb, fills)
        r, rows = last_row(ws, head), {}
        for e in entries:
            if e["status"] != "fail":
                r += 1
                self._row(ws, r, cols, e, fills)
                rows[e["id"]] = r
            log.append([e["at"], e["file"], RESULT[e["status"]], e.get("kind"), e.get("how"), e.get("secs"),
                        e.get("moved"), "\n".join(e["notes"]) or None])
            lr = log.max_row
            log.cell(row=lr, column=8).alignment = Alignment(wrap_text=True, vertical="top")
            if e["status"] != "ok":
                log.cell(row=lr, column=3).fill = fills["bad" if e["status"] == "fail" else "low"]
        self.path.parent.mkdir(parents=True, exist_ok=True)
        tmp = self.path.with_name(self.path.stem + ".쓰는중" + self.path.suffix)
        try:
            wb.save(tmp)
            os.replace(tmp, self.path)
        finally:
            if tmp.exists():
                tmp.unlink()
        return rows

    def _row(self, ws, r: int, cols: dict[str, int], e: dict, fills: dict) -> None:
        from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
        from openpyxl.comments import Comment
        from openpyxl.styles import Alignment

        info = {"처리 시각": e["at"], "파일": e["file"], "쪽": e["page"], "문서 종류": e["kind"], "읽은 방식": e["how"],
                "검산": e["check_text"], "확인할 곳": "\n".join(e["notes"]) or None, "옮긴 곳": e["moved"]}
        for name, c in cols.items():
            cell = ws.cell(row=r, column=c)
            if name in info:
                cell.value = info[name]
                if name == "읽은 방식" and e["method"] == "ocr":
                    cell.fill = fills["ocr"]
                elif name == "검산" and e["check"] in ("good", "bad"):
                    cell.fill = fills[e["check"]]
                elif name == "확인할 곳":
                    cell.alignment = Alignment(wrap_text=True, vertical="top")
                continue
            d = e["cells"].get(name)
            if not d:
                continue
            v = d["v"]
            if d["t"] == "date":
                v, cell.number_format = date.fromisoformat(v), "yyyy-mm-dd"
            elif isinstance(v, int) and not isinstance(v, bool):
                cell.number_format = "#,##0"
            elif isinstance(v, float):
                cell.number_format = "#,##0.00"
            elif isinstance(v, str):
                v = ILLEGAL_CHARACTERS_RE.sub("", v)[:32000]
            cell.value = v
            if d["fill"]:
                cell.fill = fills[d["fill"]]
            if d["why"]:
                note = Comment(f"읽은 글: {d['raw']}\n{', '.join(d['why'])}\n찾은 방법: {d['how']}", "감시")
                note.width, note.height = 340, 90
                cell.comment = note

    def _log_sheet(self, wb):
        from openpyxl.styles import Font, PatternFill

        if "기록" in wb.sheetnames:
            return wb["기록"]
        ws = wb.create_sheet("기록")
        for c, (h, w) in enumerate(zip(LOG_HEAD, (19, 36, 10, 11, 13, 12, 40, 60)), 1):
            cell = ws.cell(row=1, column=c, value=h)
            cell.font, cell.fill = Font(bold=True), PatternFill("solid", fgColor="E7E6E6")
            ws.column_dimensions[cell.column_letter].width = w
        ws.freeze_panes = "A2"
        return ws

    def _legend_sheet(self, wb, fills: dict) -> None:
        from openpyxl.styles import Font

        if "범례" in wb.sheetnames:
            return
        ws = wb.create_sheet("범례")
        ws.cell(row=1, column=1, value="칸 색의 뜻").font = Font(bold=True)
        for i, (key, name, meaning, _) in enumerate(LEGEND, 2):
            if key:
                ws.cell(row=i, column=1).fill = fills[key]
            ws.cell(row=i, column=2, value=name)
            ws.cell(row=i, column=3, value=meaning)
        ws.cell(row=len(LEGEND) + 3, column=2, value="기록").font = Font(bold=True)
        ws.cell(row=len(LEGEND) + 3, column=3, value="처리한 문서마다 한 줄. 못 읽은 파일도 기록 시트에는 남습니다")
        for col, w in zip("ABC", (8, 10, 70)):
            ws.column_dimensions[col].width = w


# ---------------------------------------------------------------- 기록(다시 켜도 이어 가기)
class State:
    """처리한 문서 기록. 원본을 옮기기 전에 먼저 적어 두어, 중간에 꺼져도 같은 문서를 두 번 넣지 않는다."""

    def __init__(self, path: Path):
        self.path = path
        self.seq, self.entries, self.keys, self.counts = 0, [], {}, {}
        if path.exists():
            try:
                d = json.loads(path.read_text(encoding="utf-8"))
                self.seq, self.entries, self.keys, self.counts = d["seq"], d["entries"], d["keys"], d["counts"]
            except (ValueError, KeyError):
                path.replace(path.with_suffix(".깨짐.json"))

    def save(self) -> None:
        write_atomic(self.path, json.dumps({"seq": self.seq, "entries": self.entries, "keys": self.keys,
                                            "counts": self.counts}, ensure_ascii=False))

    def count(self, key: str, by: float = 1) -> None:
        self.counts[key] = round(self.counts.get(key, 0) + by, 2)


# ---------------------------------------------------------------- 감시
@dataclass
class Config:
    root: Path
    inbox: Path
    done: Path
    failed: Path
    excel: Path
    fmt: Path
    templates: Path
    interval: float = 1.0
    settle: float = 1.5
    low_conf: float = 80
    once: bool = False
    warm: bool = False

    @property
    def state_dir(self) -> Path:
        return self.root / "_state"


ENGINE = "paddle"  # 폴더 감시 · 시연은 PaddleOCR만 쓴다(정답 대조에서 Tesseract보다 정확했다, AGENTS.md)


def paddle_ready() -> bool:
    import importlib.util

    return importlib.util.find_spec("paddleocr") is not None


class Watcher:
    def __init__(self, cfg: Config):
        self.cfg = cfg
        self.lock = threading.RLock()
        self.log = deque(maxlen=150)
        self.log_n = 0
        self.rev = 0
        self.current: dict | None = None
        self.seen: dict[str, tuple] = {}
        self.demo: dict | None = None
        self.xl_blocked = False
        self.stopped = threading.Event()
        self.feeding = threading.Event()  # 시연이 문서를 넣는 동안은 비어 있어도 --once로 끝내지 않는다
        self.feeding.set()
        self.warmed = threading.Event()  # OCR 모델을 다 올렸는지(시연은 이것을 기다렸다가 문서를 넣는다)
        self.started = time.time()
        self.tty = sys.stdout.isatty() and os.name != "nt"

    # ---- 준비
    def setup(self) -> None:
        c = self.cfg
        for d in (c.inbox, c.done, c.failed, c.state_dir / "pages"):
            d.mkdir(parents=True, exist_ok=True)
        beat = c.state_dir / "beat.js"
        if beat.exists() and time.time() - beat.stat().st_mtime < 3 and '"stopped": false' in beat.read_text(encoding="utf-8"):
            raise SystemExit(f"이 폴더는 이미 감시 중입니다: {c.root}")
        self.templates = [te.load_template(p) for p in sorted(c.templates.glob("*.json"))]
        if not self.templates:
            raise SystemExit(f"템플릿이 없습니다: {c.templates}/*.json")
        if not c.fmt.exists():
            make_format(c.fmt)
            self.say(f"양식 파일이 없어 기본 양식을 만들었습니다: {c.fmt}")
        self.book = Book(c.excel, c.fmt)
        try:
            self.columns = self.book.columns()
        except ValueError as e:
            raise SystemExit(str(e))
        self.engine = ENGINE
        self.ocr_ready = paddle_ready()
        self.state = State(c.state_dir / "state.json")
        if not c.excel.exists() and any(e.get("xl") for e in self.state.entries):
            self.state.entries = [e for e in self.state.entries if not e.get("xl")]  # Excel을 지웠으면 새로 시작
            self.state.keys, self.state.counts = {}, {}
        self.pool = ThreadPoolExecutor(max_workers=4)
        write_atomic(c.root / "모니터.html", MONITOR_HTML)
        self.say(f"넣는 곳 {shown(c.inbox, HERE)}  →  정리 {shown(c.excel, HERE)}  ·  읽은 원본 {shown(c.done, HERE)}  ·  못 읽은 원본 {shown(c.failed, HERE)}")
        self.say(f"OCR 엔진 PaddleOCR{'' if self.ocr_ready else ' (설치되지 않음. 스캔 문서나 사진을 읽으려면 ./run.sh watch로 다시 실행하세요.)'}  ·  양식 {', '.join(t.name for t in self.templates)}"
                 f"  ·  모니터 {shown(c.root / '모니터.html', HERE)}")
        for t in self.templates:
            lost = [f.name for f in t.fields if (f.column or f.name) not in self.columns]
            if lost:
                self.say(f"{t.name}: 양식에 열이 없어 Excel에 안 들어가는 필드 {', '.join(lost)}", "warn")

    def warm_up(self) -> None:
        """OCR 모델을 미리 올려 첫 스캔 문서가 늦지 않게 한다."""
        if not self.ocr_ready:
            self.warmed.set()
            return
        self.say("OCR 모델을 불러오는 중입니다")

        def work():
            from PIL import Image

            try:
                pe.ocr_image(Image.new("L", (800, 500), 255), pe.Options(engine=self.engine))
                self.say("OCR 모델 준비 끝")
            except Exception as e:  # noqa: BLE001 — 준비에 실패해도 감시는 계속한다
                self.say(f"OCR 모델 준비 실패: {e}", "warn")
            finally:
                self.warmed.set()

        threading.Thread(target=work, daemon=True).start()

    def say(self, msg: str, level: str = "info") -> None:
        t = time.strftime("%H:%M:%S")
        with self.lock:
            self.log_n += 1
            self.log.append({"n": self.log_n, "t": t, "lv": level, "msg": msg})
        code = COLORS.get(level) if self.tty else None
        print(f"[{t}] " + (f"\033[{code}m{msg}\033[0m" if code else msg), flush=True)

    # ---- 넣는 곳 살피기
    def candidates(self) -> list[Path]:
        try:
            files = [f for f in self.cfg.inbox.iterdir() if f.is_file() and not ignorable(f.name)]
        except OSError:
            return []
        return files

    def scan(self) -> list[Path]:
        """다 복사된(크기 · 시각이 settle 초 동안 그대로인) 파일을 들어온 순서로."""
        now, ready, names = time.time(), [], set()
        held = {e["file"] for e in self.state.entries if e.get("moved") is None}
        for f in self.candidates():
            try:
                st = f.stat()
            except OSError:
                continue
            names.add(f.name)
            if f.name in held:  # 이미 읽었는데 옮기지 못한 원본: 다시 읽지 않는다
                continue
            sig = (st.st_size, st.st_mtime_ns)
            prev = self.seen.get(f.name)
            if not prev or prev[0] != sig:
                self.seen[f.name] = (sig, now, prev[2] if prev else now)
                continue
            waited = now - prev[1] >= self.cfg.settle
            if waited and ((st.st_size > 0 and can_open(f)) or now - prev[2] > 30):
                ready.append((st.st_mtime_ns, f.name, f))
        for gone in set(self.seen) - names:
            del self.seen[gone]
        return [f for _, _, f in sorted(ready)]

    # ---- 읽기
    def classify(self, f: Path, page: pe.PageResult, opt: pe.Options):
        """(양식, 이미 만든 Record 또는 None). match 낱말 가운데 찾은 비율이 가장 높은 양식, 그것으로 못 가리면
        문제없이 값을 찾은 필드 비율이 가장 높은 양식."""
        ctx = te.PageCtx(f, page, opt)
        scored = []
        for t in self.templates:
            hits = sum(1 for kw in t.match if te.find_anchors(ctx, [kw]))
            scored.append((hits / len(t.match) if t.match else 0.0, t))
        top = max(s for s, _ in scored)
        best = [t for s, t in scored if s == top]
        if top >= 0.5 and len(best) == 1:
            return best[0], None
        pool = best if top >= 0.5 else self.templates
        tried = []
        for t in pool:
            rec = te.page_record(t, f, page, opt, self.engine, preview=False)
            good = sum(1 for fr in rec.fields.values() if not fr.problems and fr.value not in (None, ""))
            tried.append((good / max(len(t.fields), 1), t, rec))
        ratio, t, rec = max(tried, key=lambda x: x[0])
        if ratio < 0.5 and top < 0.5:
            return None, None
        return t, rec

    def read(self, f: Path):
        if f.suffix.lower() not in pe.INPUT_SUFFIXES:
            raise Fail(f"읽을 수 없는 파일 형식({f.suffix or '확장자 없음'})")
        opt = pe.Options(engine=self.engine, keep_images=True, pages="1")
        d = pe.extract(f, opt, self.pool)
        if d.error:
            raise Fail(f"파일을 열 수 없음: {d.error}")
        if not d.pages or d.pages[0].method == "empty":
            raise Fail("글자를 읽지 못함" + ("" if self.ocr_ready else "(스캔 문서인데 OCR 엔진이 없음)"))
        first = d.pages[0]
        tpl, rec = self.classify(f, first, opt)
        if tpl is None:
            raise Fail("맞는 양식이 없음(templates/의 어느 양식과도 맞지 않습니다)")
        pages = [first]
        if tpl.pages == "all":
            more = pe.extract(f, replace(opt, pages="2-"), self.pool)
            pages += more.pages
        recs = []
        for p in pages:
            r = rec if (p is first and rec is not None) else te.page_record(tpl, f, p, opt, self.engine, preview=False)
            r.preview = te.page_preview(f, p, opt)
            p.image = None  # 메모리
            recs.append(r)
        return tpl, recs

    def entry(self, tpl: te.Template, rec: te.Record) -> dict:
        W, H = rec.size
        cells, notes = {}, []
        for fd in tpl.fields:
            fr = rec.fields[fd.name]
            col = fd.column or fd.name
            v = fr.value
            low = fr.conf is not None and fr.conf < self.cfg.low_conf
            why = list(fr.problems) + ([f"신뢰도 {int(fr.conf)}"] if low else [])
            if v is None or v == "":
                fill = "bad" if fr.problems else ""
            elif rec.method == "ocr":
                fill = "low" if why else "ocr"
            else:
                fill = "bad" if fr.problems else ""
            if why:
                notes.append(f"{col}: {', '.join(why)}")
            box = None
            if fr.box and W and H:
                b = fr.box
                box = [round(max(b[0] - 3, 0) / W, 4), round(max(b[1] - 3, 0) / H, 4),
                       round(min(b[2] + 3, W) / W, 4), round(min(b[3] + 3, H) / H, 4)]
            kind = "date" if isinstance(v, date) else "num" if isinstance(v, (int, float)) else "text"
            cells[col] = {"v": v.isoformat() if isinstance(v, date) else v, "t": kind, "fill": fill, "why": why,
                          "raw": fr.raw[:200], "conf": None if fr.conf is None else int(fr.conf), "how": fr.method,
                          "box": box, "field": fd.name}
        for col, v in tpl.fixed.items():
            cells.setdefault(col, {"v": v, "t": "text", "fill": "", "why": [], "raw": "", "conf": None,
                                   "how": "늘 같은 값", "box": None, "field": col})
        oks = [ok for _, ok in rec.checks]
        check = None if not oks else "bad" if False in oks else "na" if None in oks else "good"
        notes += [f"검산 틀림: {name}" for name, ok in rec.checks if ok is False]
        e = {"file": rec.file, "page": rec.page, "kind": tpl.name, "method": rec.method, "how": te.how_read(rec),
             "cells": cells, "check": check, "check_text": {"good": "맞음", "bad": "틀림", "na": "값 없음"}.get(check),
             "notes": notes, "status": "ok", "moved": None, "xl": False, "row": None, "size": [W, H]}
        key = rec.fields.get(tpl.key) if tpl.key else None
        if key is not None and key.value not in (None, ""):
            e["key"] = f"{tpl.name}|{te.norm(str(key.value))}"
        return e

    def handle(self, f: Path) -> None:
        t0 = time.time()
        with self.lock:
            self.current = {"file": f.name, "since": t0}
        self.say(f"▶ {f.name} 들어옴", "in")
        try:
            size = f.stat().st_size
            tpl, recs = self.read(f)
            entries = [(self.entry(tpl, r), r.preview) for r in recs]
        except Exception as ex:  # noqa: BLE001 — 한 문서가 잘못돼도 감시는 계속한다
            why = str(ex) if isinstance(ex, Fail) else f"처리 중 오류: {ex}"
            entries = [({"file": f.name, "page": None, "kind": None, "method": None, "how": None, "cells": {},
                         "check": None, "check_text": None, "notes": [why], "status": "fail", "moved": None,
                         "xl": False, "row": None}, None)]
            size = f.stat().st_size if f.exists() else 0
        secs = round(time.time() - t0, 1)
        failed = entries[0][0]["status"] == "fail"
        with self.lock:
            for e, preview in entries:
                self.state.seq += 1
                e.update(id=self.state.seq, at=time.strftime("%Y-%m-%d %H:%M:%S"), secs=secs, bytes=size)
                if e.get("key"):
                    before = self.state.keys.get(e["key"])
                    if before:
                        e["notes"].append(f"같은 문서번호가 이미 있음: {before}")
                    else:
                        self.state.keys[e["key"]] = e["file"]
                if e["status"] != "fail" and e["notes"]:
                    e["status"] = "check"
                if preview:
                    (self.cfg.state_dir / "pages" / f"{e['id']}.jpg").write_bytes(preview)
                    e["img"] = f"_state/pages/{e['id']}.jpg"
                self.state.entries.append(e)
                self.state.count(e["status"])
                if e["method"]:
                    self.state.count(e["method"])
                    self.state.count("secs_" + e["method"], secs / len(entries))
            self.state.save()  # 원본을 옮기기 전에 먼저 적는다
            self.rev += 1
        self.settle_moves()
        self.flush_excel()
        with self.lock:
            self.current = None
        e = entries[0][0]
        where = e["moved"] or "옮기지 못함(넣는 곳에 남음)"
        if failed:
            self.say(f"✖ {f.name} → 못 읽음: {e['notes'][0]} · 원본 {where}", "err")
            return
        ocr_cells = sum(1 for en, _ in entries for c in en["cells"].values() if c["fill"] in ("ocr", "low"))
        color = f"OCR로 읽은 칸 {ocr_cells}개에 색" if e["method"] == "ocr" else "색 없음"
        row = f"{self.cfg.excel.name} {e['row']}행" if e["row"] else "Excel에는 아직 못 씀(파일이 열려 있거나 쓸 수 없음)"
        notes = [n for en, _ in entries for n in en["notes"]]
        if notes:
            self.say(f"! {f.name} → {e['kind']} · {e['how']} · {secs}초 · {color} · {row} · 원본 {where}\n"
                     f"           확인할 곳: {' / '.join(notes)}", "warn")
        else:
            self.say(f"✔ {f.name} → {e['kind']} · {e['how']} · {secs}초 · {color} · {row} · 원본 {where}", "ok")

    # ---- 원본 옮기기 · Excel 쓰기(실패하면 다음 바퀴에 다시)
    def settle_moves(self) -> None:
        with self.lock:
            todo: dict[str, list[dict]] = {}
            for e in self.state.entries:
                if e.get("moved") is None:
                    todo.setdefault(e["file"], []).append(e)
            for name, es in todo.items():
                src = self.cfg.inbox / name
                if not src.exists():
                    moved = "(원본이 넣는 곳에서 사라짐)"
                else:
                    folder = self.cfg.failed if es[0]["status"] == "fail" else self.cfg.done
                    dest, n = folder / name, 1
                    while dest.exists():
                        n += 1
                        dest = folder / f"{src.stem} ({n}){src.suffix}"
                    try:
                        shutil.move(str(src), str(dest))
                    except OSError as ex:
                        if not es[0].get("stuck"):
                            self.say(f"{name}: 원본을 옮기지 못했습니다({ex}). 다시 해 봅니다", "warn")
                        es[0]["stuck"] = True
                        continue
                    moved = shown(dest, self.cfg.root)
                for e in es:
                    e["moved"] = moved
                    e.pop("stuck", None)
                self.seen.pop(name, None)
                self.rev += 1
            if todo:
                self.state.save()

    def flush_excel(self) -> None:
        with self.lock:
            pend = [e for e in self.state.entries if not e.get("xl") and e.get("moved") is not None]
            if not pend:
                return
            try:
                rows = self.book.append(pend)
            except PermissionError:
                if not self.xl_blocked:
                    self.say(f"{self.cfg.excel.name}에 쓰지 못했습니다(다른 프로그램에 열려 있거나 쓰기 권한이 없음). 풀리면 이어서 씁니다", "warn")
                    self.rev += 1
                self.xl_blocked = True
                return
            except Exception as ex:  # noqa: BLE001 — Excel이 깨져도 원본 정리 · 기록은 계속한다
                if not self.xl_blocked:
                    self.say(f"Excel에 쓰지 못했습니다: {ex}", "err")
                    self.rev += 1
                self.xl_blocked = True
                return
            if self.xl_blocked:
                self.say(f"밀린 {len(pend)}건을 {self.cfg.excel.name}에 썼습니다", "ok")
            self.xl_blocked = False
            for e in pend:
                e["xl"], e["row"] = True, rows.get(e["id"])
            self._prune()
            self.state.save()
            self.rev += 1

    def _prune(self) -> None:
        old = self.state.entries[:-KEEP]
        keep = [e for e in old if not e.get("xl") or e.get("moved") is None]
        for e in old:
            if e not in keep and e.get("img"):
                (self.cfg.root / e["img"]).unlink(missing_ok=True)
        self.state.entries = keep + self.state.entries[-KEEP:]

    # ---- 모니터 자료
    def publish(self, stopped: bool = False) -> None:
        c = self.cfg
        with self.lock:
            cur = dict(self.current) if self.current else None
            waiting = [f.name for f in self.candidates() if not cur or f.name != cur["file"]]
            cnt = self.state.counts
            beat = {"now": time.time(), "stopped": stopped, "rev": self.rev, "log_n": self.log_n, "current": cur,
                    "warming": not self.warmed.is_set(),
                    "waiting": sorted(waiting)[:30], "waiting_n": len(waiting), "demo": self.demo}
            data = None
            if self.rev != getattr(self, "_pub_rev", None) or self.log_n != getattr(self, "_pub_log", None):
                rows_xl = sum(1 for e in self.state.entries if e.get("row"))
                data = {"rev": self.rev, "started": self.started, "engine": "PaddleOCR", "ocr_ready": self.ocr_ready,
                        "paths": {k: shown(p, c.root) for k, p in (("inbox", c.inbox), ("done", c.done), ("failed", c.failed), ("excel", c.excel))},
                        "root": str(c.root), "columns": self.columns, "templates": [t.name for t in self.templates],
                        "counts": {k: cnt.get(k, 0) for k in ("ok", "check", "fail", "text", "ocr", "secs_text", "secs_ocr")},
                        "rows": self.state.entries[-KEEP:][::-1], "log": list(self.log), "log_n": self.log_n, "legend": LEGEND,
                        "excel": {"blocked": self.xl_blocked, "last_row": max((e["row"] or 0 for e in self.state.entries), default=0),
                                  "rows": rows_xl, "pending": sum(1 for e in self.state.entries if not e.get("xl"))}}
                self._pub_rev, self._pub_log = self.rev, self.log_n
            try:
                if data is not None:
                    js = json.dumps(data, ensure_ascii=False).replace("</", "<\\/")
                    write_atomic(c.state_dir / "data.js", f"__data({js});")
                write_atomic(c.state_dir / "beat.js", f"__beat({json.dumps(beat, ensure_ascii=False)});")
            except OSError:  # 브라우저가 읽는 순간과 겹치면(Windows) 다음 바퀴에 다시 쓴다
                self._pub_rev = None

    def _beat_loop(self) -> None:
        while not self.stopped.wait(1.0):
            self.publish()

    # ---- 돌리기
    def idle(self) -> bool:
        return self.current is None and not self.candidates()

    def run(self) -> None:
        self.settle_moves()
        left = sum(1 for e in self.state.entries if not e.get("xl") and e.get("moved") is not None)
        self.flush_excel()
        if left and not self.xl_blocked:
            self.say(f"지난번에 쓰지 못한 {left}건을 {self.cfg.excel.name}에 썼습니다", "ok")
        self.publish()
        threading.Thread(target=self._beat_loop, daemon=True).start()
        if self.cfg.warm:
            self.warm_up()
        else:
            self.warmed.set()
        self.say("지켜보는 중입니다. 끝내려면 Ctrl+C")
        try:
            quiet = 0.0
            while True:
                ready = self.scan()
                for f in ready:
                    self.handle(f)
                self.settle_moves()
                self.flush_excel()
                if self.cfg.once:
                    quiet = 0.0 if (ready or self.candidates()) else quiet + self.cfg.interval
                    if quiet > self.cfg.settle + self.cfg.interval and self.feeding.is_set():
                        break
                time.sleep(self.cfg.interval)
        except KeyboardInterrupt:
            pass
        finally:
            self.stopped.set()
            c = self.state.counts
            self.say(f"끝냅니다. 정리됨 {c.get('ok', 0)} · 확인 필요 {c.get('check', 0)} · 못 읽음 {c.get('fail', 0)} → {shown(self.cfg.excel, HERE)}")
            self.publish(stopped=True)


# ---------------------------------------------------------------- 시연
DEMO_STEPS = [  # (설명, [(종류, samples/ 아래 원본, 넣을 이름)])
    ("전자 세금계산서 한 장. 글자 층이 있는 PDF라 OCR 없이 글자를 그대로 읽습니다(색 없음)",
     [("digital", "gen-05-tax-invoice-seum-electric.pdf", "세금계산서_세움전기_전자.pdf")]),
    ("스캔한 세금계산서 한 장. 그림이라 OCR로 읽고, 그 칸은 노랗게 칠합니다",
     [("scan", "gen-06-tax-invoice-nuri-chemical.pdf", "세금계산서_누리화학_스캔.pdf")]),
    ("흐릿하게 찍은 세금계산서 사진. OCR이 잘못 읽었을 수 있는 칸(신뢰도가 낮거나 형식이 안 맞는 값)은 주황으로 칠합니다",
     [("file", "photo/gen-08-tax-invoice-donghae-pack-blurry.jpg", "세금계산서_동해포장_흐린사진.jpg")]),
    ("일곱 장을 한꺼번에: 전자 PDF · 스캔 · 사진이 섞인 세금계산서 · 영수증 · 상업송장, 합계가 틀린 세금계산서, 청구서가 아닌 문서",
     [("digital", "gen-07-tax-invoice-haram-tools.pdf", "세금계산서_하람공구_전자.pdf"),
      ("scan", "gen-11-receipt-woori-hardware.pdf", "영수증_우리철물_스캔.pdf"),
      ("digital", "gen-09-commercial-invoice-orient-pump.pdf", "상업송장_ORIENT-PUMP_전자.pdf"),
      ("photo", "gen-10-commercial-invoice-meridian.pdf", "상업송장_MERIDIAN_사진.jpg"),
      ("scan", "gen-04-tax-invoice-hanbit-total-error.pdf", "세금계산서_한빛정밀_합계오류_스캔.pdf"),
      ("digital", "gen-12-receipt-daon-restaurant.pdf", "영수증_다온식당_전자.pdf"),
      ("other", "", "주간회의록.pdf")]),
    ("앞에서 넣은 세움전기 세금계산서를 스캔본으로 다시 넣습니다. 같은 승인번호가 이미 있다고 알려 줍니다",
     [("scan", "gen-05-tax-invoice-seum-electric.pdf", "세금계산서_세움전기_스캔(다시 넣음).pdf")]),
]


def demo_file(kind: str, src_name: str, dest: Path) -> None:
    import pymupdf

    samples = HERE / "samples"
    if kind in ("digital", "scan"):
        shutil.copyfile(samples / kind / src_name, dest)
    elif kind == "photo":  # 스캔 PDF 첫 쪽을 사진 파일로
        from PIL import Image

        with pymupdf.open(samples / "scan" / src_name) as doc:
            pix = doc[0].get_pixmap(dpi=200, colorspace=pymupdf.csRGB, alpha=False)
        Image.frombytes("RGB", (pix.width, pix.height), pix.samples).save(dest, "JPEG", quality=90, dpi=(200, 200))
    elif kind == "file":  # samples/ 아래 파일 그대로(흐린 사진 등)
        shutil.copyfile(samples / src_name, dest)
    else:  # 청구서가 아닌 문서(맞는 양식이 없어 failed/ 로 가는 것을 보인다)
        doc = pymupdf.open()
        page = doc.new_page()
        lines = ["주간 회의록", "", "일시  2026년 12월 11일 10시", "참석  생산팀 · 구매팀 · 품질팀", "",
                 "1. 설비 점검을 다음 주 화요일로 옮긴다.", "2. 포장재 납기 지연은 구매팀이 금요일까지 확인한다.",
                 "3. 다음 회의는 12월 18일이다."]
        for i, line in enumerate(lines):
            if line:
                page.insert_text((72, 96 + i * 30), line, fontname="korea", fontsize=22 if i == 0 else 13)
        doc.save(dest)
        doc.close()


def demo_feed(w: Watcher, gap: float) -> None:
    def wait_idle():
        time.sleep(w.cfg.interval + 0.3)
        while not w.idle():
            time.sleep(0.3)

    time.sleep(2)
    w.warmed.wait(180)  # 첫 스캔 문서가 모델 적재를 기다리지 않게
    time.sleep(max(gap, 1))
    stage = w.cfg.state_dir / "넣을것"
    stage.mkdir(exist_ok=True)
    for i, (text, files) in enumerate(DEMO_STEPS, 1):
        with w.lock:
            w.demo = {"step": i, "total": len(DEMO_STEPS), "text": text}
        w.say(f"[시연 {i}/{len(DEMO_STEPS)}] {text}", "demo")
        for kind, src, name in files:
            demo_file(kind, src, stage / name)
        for _, _, name in files:  # 만들어 둔 뒤 한꺼번에 넣는다
            shutil.copyfile(stage / name, w.cfg.inbox / name)
        wait_idle()
        time.sleep(gap)
    with w.lock:
        w.demo = {"step": len(DEMO_STEPS), "total": len(DEMO_STEPS), "done": True,
                  "text": f"준비한 문서를 모두 넣었습니다. {shown(w.cfg.inbox, HERE)}에 직접 넣어 보세요"}
    w.say(f"[시연 끝] 준비한 문서를 모두 넣었습니다. {shown(w.cfg.inbox, HERE)}에 직접 넣어 볼 수 있습니다. 끝내려면 Ctrl+C", "demo")
    w.feeding.set()


def reset_demo(root: Path) -> None:
    """시연 폴더의 내용을 비운다. 이 스크립트가 만든 시연 폴더(표시 파일이 있는 곳)만 비운다."""
    mark = root / "_state" / "시연폴더"
    if root.exists() and any(root.iterdir()) and not mark.exists():
        raise SystemExit(f"{root}는 시연이 만든 폴더가 아니어서 비우지 않습니다. --root로 다른 폴더를 지정하세요.")
    for name in ("inbox", "done", "failed", "_state"):
        shutil.rmtree(root / name, ignore_errors=True)
    for f in list(root.glob("*.xlsx")) + list(root.glob("*.html")) if root.exists() else []:
        f.unlink()
    mark.parent.mkdir(parents=True, exist_ok=True)
    mark.write_text("watch.py demo로 만든 폴더. 시연을 다시 시작하면 비워진다.\n", encoding="utf-8")


# ---------------------------------------------------------------- 모니터 화면
MONITOR_HTML = r"""<!doctype html><html lang=ko><meta charset=utf-8><title>문서 감시 모니터</title>
<meta name=viewport content="width=device-width,initial-scale=1">
<style>
:root{--ink:#1f2328;--mute:#6b7280;--line:#e5e7eb;--bg:#f6f7f9;--card:#fff;--ok:#1a7f37;--warn:#b26a00;--bad:#c62828;--blue:#2457c5;
 --f-ocr:#FFF2CC;--f-low:#F8CBAD;--f-bad:#FDE0E0;--f-good:#E3F6E8}
*{box-sizing:border-box} html,body{height:100%}
body{margin:0;font:13px/1.45 -apple-system,"Apple SD Gothic Neo","Malgun Gothic","Noto Sans KR",sans-serif;color:var(--ink);background:var(--bg);display:flex;flex-direction:column}
header{display:flex;align-items:center;gap:14px;padding:10px 16px;background:var(--card);border-bottom:1px solid var(--line);flex-wrap:wrap}
header h1{font-size:16px;margin:0}
.pill{display:inline-flex;align-items:center;gap:6px;padding:3px 10px;border-radius:999px;font-weight:600;font-size:12px}
.pill i{width:8px;height:8px;border-radius:50%;background:currentColor}
.live{color:var(--ok);background:#e8f5ec}.live i{animation:pulse 1.4s infinite}
.off{color:var(--bad);background:#fdecec}
@keyframes pulse{0%{box-shadow:0 0 0 0 rgba(26,127,55,.5)}70%{box-shadow:0 0 0 7px rgba(26,127,55,0)}100%{box-shadow:0 0 0 0 rgba(26,127,55,0)}}
.paths{color:var(--mute);font-size:12px}.paths b{color:var(--ink);font-weight:600}
#demo{display:none;padding:10px 16px;background:#24292f;color:#fff;align-items:center;gap:14px}
#demo .step{font-weight:700;white-space:nowrap}#demo .bar{flex:0 0 160px;height:6px;background:#57606a;border-radius:3px;overflow:hidden}
#demo .bar div{height:100%;background:#7ee2a8;transition:width .4s}
.flow{display:grid;grid-template-columns:1fr 24px 1.25fr 24px 1fr 24px 1fr;align-items:stretch;gap:0;padding:12px 16px 4px}
.arrow{display:flex;align-items:center;justify-content:center;color:#9ca3af;font-size:18px}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:10px 12px;min-height:92px}
.card h3{margin:0 0 6px;font-size:12px;color:var(--mute);font-weight:600;letter-spacing:.02em}
.big{font-size:26px;font-weight:700;line-height:1.1}
.sub{color:var(--mute);font-size:12px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.busy{border-color:#9db7f0;box-shadow:0 0 0 3px #e3ebfc}
.spin{display:inline-block;width:12px;height:12px;border:2px solid #c7d4f4;border-top-color:var(--blue);border-radius:50%;animation:sp .8s linear infinite;vertical-align:-1px;margin-right:6px}
@keyframes sp{to{transform:rotate(360deg)}}
.counts{display:flex;gap:14px;align-items:baseline;flex-wrap:wrap}.counts span{white-space:nowrap}
.c-ok{color:var(--ok)}.c-warn{color:var(--warn)}.c-bad{color:var(--bad)}
.xlwarn{color:var(--bad);font-weight:600}
main{flex:1;display:grid;grid-template-columns:minmax(0,1.45fr) minmax(360px,1fr);gap:12px;padding:8px 16px 12px;min-height:0}
.panel{background:var(--card);border:1px solid var(--line);border-radius:10px;display:flex;flex-direction:column;min-height:0;overflow:hidden}
.panel>h2{font-size:13px;margin:0;padding:9px 12px;border-bottom:1px solid var(--line);display:flex;align-items:center;gap:10px;white-space:nowrap}
.panel>h2 .legend{margin-left:auto;font-weight:400;color:var(--mute);font-size:11.5px;display:flex;gap:4px 12px;flex-wrap:wrap;justify-content:flex-end;white-space:normal}
.sw{display:inline-block;width:12px;height:12px;border:1px solid #d0d7de;vertical-align:-2px;margin-right:4px;border-radius:2px}
.scroll{overflow:auto;flex:1;min-height:0}
table{border-collapse:collapse;width:100%}
th,td{padding:5px 8px;border-bottom:1px solid var(--line);text-align:left;white-space:nowrap;vertical-align:top}
th{position:sticky;top:0;background:#f3f4f6;font-weight:600;font-size:12px;color:#374151;z-index:1}
td.num{text-align:right;font-variant-numeric:tabular-nums}
td.f-ocr{background:var(--f-ocr)}td.f-low{background:var(--f-low)}td.f-bad{background:var(--f-bad)}td.f-good{background:var(--f-good)}
tbody tr{cursor:pointer} tbody tr:hover td{filter:brightness(.97)} tr.sel td{box-shadow:inset 0 2px 0 var(--blue),inset 0 -2px 0 var(--blue)}
tr.new td{animation:flash 2.2s ease-out}
@keyframes flash{0%{background-color:#cfe3ff}}
.badge{display:inline-block;padding:1px 7px;border-radius:999px;font-size:11.5px;font-weight:600}
.b-ok{background:#e8f5ec;color:var(--ok)}.b-check{background:#fff4d6;color:var(--warn)}.b-fail{background:#fdecec;color:var(--bad)}
.how-ocr{background:var(--f-ocr)}
.file{max-width:230px;overflow:hidden;text-overflow:ellipsis}
#detail .scroll{padding:10px 12px}
.pv{position:relative;border:1px solid var(--line);border-radius:6px;overflow:hidden;background:#fafafa}
.pv img{display:block;width:100%}
.pv .bx{position:absolute;border:2px solid;border-radius:2px}
.pv .bx.f-ocr{border-color:#d4a106;background:rgba(255,214,79,.18)}.pv .bx.f-low{border-color:#e0661b;background:rgba(240,130,60,.2)}
.pv .bx.f-bad{border-color:var(--bad);background:rgba(220,60,60,.15)}.pv .bx.f-{border-color:#2e9b57;background:rgba(46,155,87,.1)}
.pv .bx.hl{box-shadow:0 0 0 3px rgba(36,87,197,.6)}
.kv{width:100%;margin-top:10px}.kv td{white-space:normal;font-size:12.5px}.kv td:first-child{color:var(--mute);width:118px}
.kv tr{cursor:default}
.notes{margin:8px 0 0;padding:8px 10px;border-radius:6px;background:#fff4d6;color:#7a4a00;font-size:12.5px;white-space:pre-line}
.notes.fail{background:#fdecec;color:#8f1d1d}
.meta{color:var(--mute);font-size:12px;margin-bottom:8px}
.empty{color:var(--mute);padding:28px;text-align:center}
#log{height:150px;flex:none}
#log .scroll{font:12px/1.5 ui-monospace,SFMono-Regular,Menlo,Consolas,monospace;padding:6px 12px;background:#0d1117;color:#c9d1d9}
.lv-ok{color:#7ee2a8}.lv-warn{color:#f2cc60}.lv-err{color:#ff7b72}.lv-in{color:#79c0ff}.lv-demo{color:#d2a8ff;font-weight:700}
.wait{font-size:12px;color:var(--mute);margin-top:4px;max-height:44px;overflow:hidden}
.right{display:flex;flex-direction:column;gap:12px;min-height:0}
</style>
<header>
 <h1>문서 감시 모니터</h1>
 <span id=state class="pill off"><i></i>연결 대기</span>
 <span class=paths id=paths></span>
 <span class=paths id=engine style="margin-left:auto"></span>
</header>
<div id=demo><span class=step id=dstep></span><div class=bar><div id=dbar></div></div><span id=dtext></span></div>
<section class=flow>
 <div class=card id=c-in><h3>넣는 곳</h3><div class=big id=n-wait>0</div><div class=sub id=p-in></div><div class=wait id=waitlist></div></div>
 <div class=arrow>→</div>
 <div class=card id=c-now><h3>읽는 중</h3><div id=now class=sub style="font-size:14px;color:var(--ink)">새 문서 기다리는 중</div><div class=sub id=now2></div></div>
 <div class=arrow>→</div>
 <div class=card><h3>처리 결과</h3><div class=counts><span><span class="big c-ok" id=n-ok>0</span> 정리됨</span><span><span class="big c-warn" id=n-check>0</span> 확인 필요</span><span><span class="big c-bad" id=n-fail>0</span> 못 읽음</span></div><div class=sub id=speed></div></div>
 <div class=arrow>→</div>
 <div class=card><h3>정리 Excel</h3><div class=big id=n-rows>0</div><div class=sub id=p-xl></div><div class=sub id=xlstate></div></div>
</section>
<main>
 <div class=panel>
  <h2>처리한 문서 <span class=legend id=legend></span></h2>
  <div class=scroll><table><thead id=thead></thead><tbody id=tbody></tbody></table><div class=empty id=empty>아직 처리한 문서가 없습니다. 넣는 곳에 PDF나 사진을 넣으면 여기에 나타납니다.</div></div>
 </div>
 <div class=right>
  <div class=panel id=detail style="flex:1"><h2 id=dtitle>문서 보기</h2><div class=scroll id=dbody><div class=empty>표에서 문서를 누르면 원본과 읽은 값을 보여 줍니다.</div></div></div>
  <div class=panel id=log><h2>기록</h2><div class=scroll id=logbody></div></div>
 </div>
</main>
<script>
var SYS = {"처리 시각":1,"파일":1,"쪽":1,"문서 종류":1,"읽은 방식":1,"검산":1,"확인할 곳":1,"옮긴 곳":1};
var D = null, B = null, rev = -1, logN = -1, sel = null, pinned = false, seenMax = 0, first = true, lastBeat = 0;
function E(s){return String(s==null?"":s).replace(/[&<>"]/g,function(c){return {"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c];});}
function load(src){var s=document.createElement("script");s.src=src+"?t="+Date.now();s.onload=s.onerror=function(){s.remove();};document.head.appendChild(s);}
window.__beat=function(b){B=b;lastBeat=Date.now();if(b.rev!==rev||b.log_n!==logN)load("_state/data.js");paintBeat();};
window.__data=function(d){var grew=D&&d.rows.length&&D.rows.length&&d.rows[0].id!==D.rows[0].id;D=d;rev=d.rev;logN=d.log_n;paint(grew);};
setInterval(function(){load("_state/beat.js");paintBeat();},1000);load("_state/beat.js");
function fmt(c){if(!c||c.v==null||c.v==="")return "";if(c.t==="num"&&typeof c.v==="number")return c.v.toLocaleString("ko-KR",{maximumFractionDigits:2});return c.v;}
function secs(n){return n<10?n.toFixed(1):Math.round(n);}
function paintBeat(){
 var st=document.getElementById("state");
 var alive=B&&!B.stopped&&Date.now()-lastBeat<4000&&Math.abs(Date.now()/1000-B.now)<6;
 st.className="pill "+(alive?"live":"off");st.innerHTML="<i></i>"+(alive?"지켜보는 중":(B&&B.stopped?"감시 꺼짐":"감시 응답 없음"));
 if(!B)return;
 document.getElementById("n-wait").textContent=B.waiting_n;
 document.getElementById("waitlist").textContent=B.waiting.join(" · ");
 var now=document.getElementById("now"),now2=document.getElementById("now2"),card=document.getElementById("c-now");
 if(B.current&&alive){card.className="card busy";now.innerHTML='<span class=spin></span>'+E(B.current.file);now2.textContent=Math.max(0,Math.round(B.now-B.current.since))+"초째";}
 else{card.className="card";now.textContent=!alive?"—":B.warming?"OCR 모델을 불러오는 중":B.waiting_n?"파일이 다 복사되기를 기다리는 중":"새 문서 기다리는 중";now2.textContent="";}
 var dm=document.getElementById("demo");
 if(B.demo){dm.style.display="flex";document.getElementById("dstep").textContent=B.demo.done?"시연 끝":"시연 "+B.demo.step+" / "+B.demo.total;
  document.getElementById("dbar").style.width=(100*B.demo.step/B.demo.total)+"%";document.getElementById("dtext").textContent=B.demo.text;}
 else dm.style.display="none";
}
function dataCols(){return D.columns.filter(function(c){return !SYS[c];});}
function paint(grew){
 var c=D.counts;
 document.getElementById("paths").innerHTML="넣는 곳 <b>"+E(D.paths.inbox)+"</b> → 정리 <b>"+E(D.paths.excel)+"</b> · 정리한 원본은 <b>"+E(D.paths.done)+"</b> · 못 읽은 원본은 <b>"+E(D.paths.failed)+"</b>";
 document.getElementById("engine").textContent="OCR 엔진 "+D.engine+(D.ocr_ready?"":" (설치되지 않음)")+" · 양식 "+D.templates.join(", ");
 document.getElementById("p-in").textContent=D.paths.inbox;
 document.getElementById("n-ok").textContent=c.ok;document.getElementById("n-check").textContent=c.check;document.getElementById("n-fail").textContent=c.fail;
 var sp=[];if(c.text)sp.push("PDF 글자 "+c.text+"건, 평균 "+secs(c.secs_text/c.text)+"초");if(c.ocr)sp.push("OCR "+c.ocr+"건, 평균 "+secs(c.secs_ocr/c.ocr)+"초");
 document.getElementById("speed").textContent=sp.join(" · ");
 document.getElementById("n-rows").textContent=D.excel.rows+"행";
 document.getElementById("p-xl").textContent=D.paths.excel+(D.excel.last_row?" · 마지막 "+D.excel.last_row+"행":"");
 document.getElementById("xlstate").innerHTML=D.excel.blocked?'<span class=xlwarn>Excel에 쓸 수 없어 '+D.excel.pending+'건 대기 중</span>':(D.excel.pending?D.excel.pending+"건 쓰는 중":"");
 document.getElementById("legend").innerHTML=D.legend.map(function(l){return '<span title="'+E(l[2])+'"><span class=sw style="background:'+(l[0]?"var(--f-"+l[0]+")":"#fff")+'"></span>'+E(l[1])+" "+E(l[3]||"")+"</span>";}).join("");
 var cols=dataCols();
 document.getElementById("thead").innerHTML="<tr><th>결과</th><th>시각</th><th>파일</th><th>종류</th><th>읽은 방식</th><th>검산</th>"+cols.map(function(c){return "<th>"+E(c)+"</th>";}).join("")+"<th>Excel</th></tr>";
 var tb=document.getElementById("tbody"),max=seenMax;
 tb.innerHTML=D.rows.map(function(e){
  var isNew=!first&&e.id>seenMax;if(e.id>max)max=e.id;
  var r='<tr data-id="'+e.id+'" class="'+(isNew?"new":"")+(sel===e.id?" sel":"")+'">';
  r+='<td><span class="badge b-'+e.status+'">'+({ok:"정리됨",check:"확인 필요",fail:"못 읽음"}[e.status])+'</span></td>';
  r+="<td>"+E((e.at||"").slice(11))+'</td><td class=file title="'+E(e.file)+'">'+E(e.file)+(e.page>1?" ("+e.page+"쪽)":"")+"</td><td>"+E(e.kind||"")+"</td>";
  r+='<td class="'+(e.method==="ocr"?"f-ocr":"")+'">'+E(e.how||"")+"</td>";
  r+='<td class="'+(e.check==="good"?"f-good":e.check==="bad"?"f-bad":"")+'">'+E(e.check_text||"")+"</td>";
  cols.forEach(function(c){var x=e.cells[c];r+='<td class="'+(x&&x.fill?"f-"+x.fill:"")+(x&&x.t==="num"?" num":"")+'" title="'+E(x&&x.why.length?x.why.join(", "):"")+'">'+E(fmt(x))+"</td>";});
  r+="<td>"+(e.row?e.row+"행":e.status==="fail"?"—":"대기")+"</td></tr>";return r;}).join("");
 document.getElementById("empty").style.display=D.rows.length?"none":"block";
 seenMax=max;
 tb.querySelectorAll("tr").forEach(function(tr){tr.onclick=function(){sel=+tr.dataset.id;pinned=true;paint(false);};});
 if((!pinned||sel==null)&&D.rows.length&&(grew||first||sel==null))sel=D.rows[0].id;
 tb.querySelectorAll("tr").forEach(function(tr){tr.classList.toggle("sel",+tr.dataset.id===sel);});
 detail();
 var lb=document.getElementById("logbody"),atEnd=lb.scrollTop+lb.clientHeight>=lb.scrollHeight-8;
 lb.innerHTML=D.log.map(function(l){return '<div class="lv-'+l.lv+'">['+l.t+"] "+E(l.msg).replace(/\n/g,"<br>")+"</div>";}).join("");
 if(atEnd||first)lb.scrollTop=lb.scrollHeight;
 first=false;
}
function detail(){
 var e=null;D.rows.forEach(function(x){if(x.id===sel)e=x;});
 var t=document.getElementById("dtitle"),b=document.getElementById("dbody");
 if(!e){t.textContent="문서 보기";b.innerHTML='<div class=empty>표에서 문서를 누르면 원본과 읽은 값을 보여 줍니다.</div>';return;}
 t.innerHTML=E(e.file)+' <span class="badge b-'+e.status+'">'+({ok:"정리됨",check:"확인 필요",fail:"못 읽음"}[e.status])+"</span>"+(pinned?' <button id=follow style="margin-left:auto;font:inherit;font-size:11.5px">새 문서 따라가기</button>':"");
 var h='<div class=meta>'+E(e.at)+" · "+E(e.kind||"양식 미확인")+(e.how?" · "+E(e.how):"")+(e.secs!=null?" · "+e.secs+"초":"")+(e.row?" · Excel "+e.row+"행":"")+"<br>원본: "+E(e.moved||"옮기는 중")+"</div>";
 if(e.notes.length)h+='<div class="notes'+(e.status==="fail"?" fail":"")+'">'+E(e.notes.join("\n"))+"</div>";
 if(e.img){h+='<div class=pv id=pv style="margin-top:10px"><img src="'+E(e.img)+'">';
  Object.keys(e.cells).forEach(function(k){var c=e.cells[k];if(!c.box)return;var bx=c.box;
   h+='<div class="bx f-'+c.fill+'" data-k="'+E(k)+'" title="'+E(k)+'" style="left:'+bx[0]*100+'%;top:'+bx[1]*100+'%;width:'+(bx[2]-bx[0])*100+'%;height:'+(bx[3]-bx[1])*100+'%"></div>';});
  h+="</div>";}
 var ks=Object.keys(e.cells);
 if(ks.length){h+='<table class=kv><tbody>';ks.forEach(function(k){var c=e.cells[k];
  h+='<tr data-k="'+E(k)+'"><td>'+E(k)+'</td><td class="'+(c.fill?"f-"+c.fill:"")+'"><b>'+E(fmt(c))+"</b>"+(c.conf!=null?' <span style="color:var(--mute)">신뢰도 '+c.conf+"</span>":"")+
   (c.why.length?'<br><span class=c-bad>'+E(c.why.join(", "))+"</span>":"")+'<br><span style="color:var(--mute);font-size:11.5px">'+E(c.how)+(c.raw&&c.raw!==String(c.v)?" · 읽은 글: "+E(c.raw):"")+"</span></td></tr>";});
  h+="</tbody></table>";}
 b.innerHTML=h;
 var fb=document.getElementById("follow");if(fb)fb.onclick=function(){pinned=false;if(D.rows.length)sel=D.rows[0].id;paint(false);};
 b.querySelectorAll(".kv tr").forEach(function(tr){tr.onmouseenter=function(){b.querySelectorAll(".bx").forEach(function(x){x.classList.toggle("hl",x.dataset.k===tr.dataset.k);});};});
}
</script></html>"""


# ---------------------------------------------------------------- 실행
def main() -> None:
    ap = argparse.ArgumentParser(description="폴더 감시: 들어온 문서를 읽어 Excel 한 파일에 쌓고 원본을 옮긴다")
    ap.add_argument("mode", nargs="?", default="watch", choices=["watch", "demo"], help="watch(기본) | demo(샘플을 차례로 넣는 시연)")
    ap.add_argument("--root", type=Path, help="작업 폴더(기본: watch/, 시연은 demo/). 넣는 곳 · 옮길 곳 · 정리 Excel이 기본으로 이 안에 생긴다")
    ap.add_argument("--inbox", type=Path, help="넣는 곳 (기본 <root>/inbox)")
    ap.add_argument("--done", type=Path, help="읽은 원본을 옮길 곳 (기본 <root>/done)")
    ap.add_argument("--failed", type=Path, help="못 읽은 원본을 옮길 곳 (기본 <root>/failed)")
    ap.add_argument("--excel", type=Path, help="정리 Excel (기본 <root>/정리.xlsx)")
    ap.add_argument("--format", type=Path, default=HERE / "양식.xlsx", help="정리 Excel의 열을 정하는 양식 파일: 첫 시트 머리글을 쓴다(파일이 없으면 기본 양식을 만든다)")
    ap.add_argument("--templates", type=Path, default=HERE / "templates", help="템플릿 폴더")
    ap.add_argument("--interval", type=float, default=1.0, help="넣는 곳을 살피는 간격(초)")
    ap.add_argument("--settle", type=float, default=1.5, help="파일 크기 · 수정 시각이 이 시간(초) 동안 그대로면 다 복사된 것으로 본다")
    ap.add_argument("--low-conf", type=float, default=80, help="OCR 신뢰도가 이보다 낮으면 주황 (기본 80)")
    ap.add_argument("--once", action="store_true", help="넣는 곳에 처리할 파일이 잠시 없으면 끝낸다")
    ap.add_argument("--warm", action="store_true", help="시작할 때 OCR 모델을 미리 불러온다(시연은 늘 불러온다)")
    ap.add_argument("--open", action="store_true", help="모니터 화면을 브라우저로 연다(시연은 기본으로 연다)")
    ap.add_argument("--no-open", action="store_true", help="시연에서도 모니터 화면을 열지 않는다")
    ap.add_argument("--gap", type=float, default=4.0, help="시연: 다음 문서를 넣기 전에 쉬는 시간(초)")
    a = ap.parse_args()

    demo = a.mode == "demo"
    root = (a.root or HERE / ("demo" if demo else "watch")).resolve()
    if demo and not paddle_ready():
        raise SystemExit("시연에는 PaddleOCR이 필요합니다. ./run.sh demo로 실행하세요. 패키지와 모델을 처음 내려받을 때는 인터넷 연결이 필요합니다.")
    if demo:
        reset_demo(root)
    cfg = Config(root, (a.inbox or root / "inbox").resolve(), (a.done or root / "done").resolve(),
                 (a.failed or root / "failed").resolve(), (a.excel or root / "정리.xlsx").resolve(), a.format.resolve(),
                 a.templates.resolve(), a.interval, a.settle, a.low_conf, a.once, a.warm or demo)
    signal.signal(signal.SIGTERM, lambda *_: (_ for _ in ()).throw(KeyboardInterrupt()))
    w = Watcher(cfg)
    w.setup()
    if (a.open or demo) and not a.no_open:
        import webbrowser

        webbrowser.open((root / "모니터.html").as_uri())
    if demo:
        w.feeding.clear()
        threading.Thread(target=demo_feed, args=(w, a.gap), daemon=True).start()
    w.run()


if __name__ == "__main__":
    main()
