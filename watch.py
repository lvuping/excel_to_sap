#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.10,<3.13"
# dependencies = ["pymupdf>=1.26", "pillow>=10", "numpy>=1.26", "openpyxl>=3.1", "paddlepaddle>=3", "paddleocr>=3"]
# ///
"""폴더 감시: 넣는 폴더에 문서가 들어오면 읽어서 Excel 한 파일에 쌓고, 원본은 다른 폴더로 옮긴다.

  ./run.sh watch          # watch/inbox 를 지켜본다. 끝내려면 Ctrl+C
  ./run.sh demo           # 시연: 실시간 화면을 열고 demo/ 에 샘플을 차례로 넣는다
  uv run watch.py --inbox 받은문서 --done 처리완료 --failed 확인필요 --excel 결과/정리.xlsx

문서 하나가 들어오면
  1. 다 복사될 때까지 기다렸다가(크기가 --settle 초 동안 그대로면) 읽는다.
     글자 층이 있으면 PDF 글자를 그대로 읽고, 스캔 · 사진이면 OCR한다(pdf_extract.py).
  2. templates/*.json 가운데 맞는 양식을 고른다(match 낱말, 그것으로 못 가리면 필드가 가장 많이 읽히는 양식).
  3. 필드 값을 정리 Excel의 정해진 열에 한 행으로 넣는다. 열은 양식.xlsx 첫 시트의 머리글이 정한다.
     OCR로 읽은 값은 노랑(신뢰도가 낮거나 형식이 안 맞으면 주황), PDF 글자로 읽은 값은 색 없음, 못 찾은 값은 빨강.
  4. 원본을 done/ 으로(못 읽었으면 failed/ 로) 옮긴다.
진행은 터미널과 실시간 화면(http://127.0.0.1:1977, 시연은 1978)에서 본다. 화면은 왼쪽에 읽은 파일, 오른쪽에 정리 Excel을
보여 주고, 파일이 들어올 때마다 바로 바뀐다(파이썬 표준 HTTP 서버, 127.0.0.1에만 연다).
"""
from __future__ import annotations

import argparse
import io
import json
import os
import shutil
import signal
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, replace
from datetime import date, datetime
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
KEEP = 300  # 화면 · 기록 파일에 남겨 두는 최근 문서 수(Excel에는 모두 남는다)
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
    """화면 · Excel에 적는 경로: root 안이면 root 기준 상대 경로."""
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


def stop_signal(*_) -> None:
    """SIGTERM도 Ctrl+C처럼 끝낸다(마지막 기록을 남기고 끝낸다)."""
    raise KeyboardInterrupt


def paddle_ready() -> bool:
    import importlib.util

    return importlib.util.find_spec("paddleocr") is not None


class Watcher:
    def __init__(self, cfg: Config):
        self.cfg = cfg
        self.lock = threading.RLock()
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
        beat = c.state_dir / "beat.json"
        if beat.exists() and time.time() - beat.stat().st_mtime < 3 and '"stopped": false' in beat.read_text(encoding="utf-8"):
            raise SystemExit(f"이 폴더는 이미 감시 중입니다: {c.root}")
        old = c.root / "모니터.html"  # 예전 판의 파일 모니터(이제는 실시간 화면)
        if old.exists() and "문서 감시 모니터" in old.read_text(encoding="utf-8", errors="ignore"):
            old.unlink()
        for name in ("beat.js", "data.js"):
            (c.state_dir / name).unlink(missing_ok=True)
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
        self.say(f"넣는 곳 {shown(c.inbox, HERE)}  →  정리 {shown(c.excel, HERE)}  ·  읽은 원본 {shown(c.done, HERE)}  ·  못 읽은 원본 {shown(c.failed, HERE)}")
        self.say(f"OCR 엔진 PaddleOCR{'' if self.ocr_ready else ' (설치되지 않음. 스캔 문서나 사진을 읽으려면 ./run.sh watch로 다시 실행하세요.)'}  ·  양식 {', '.join(t.name for t in self.templates)}")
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

    # ---- 살아 있음 표시
    def heartbeat(self, stopped: bool = False) -> None:
        """같은 폴더에 감시를 하나 더 켜지 않도록 1초마다 남기는 표시."""
        try:
            write_atomic(self.cfg.state_dir / "beat.json", json.dumps({"now": time.time(), "pid": os.getpid(), "stopped": stopped}))
        except OSError:  # 다음 바퀴에 다시 쓴다
            pass

    def _beat_loop(self) -> None:
        while not self.stopped.wait(1.0):
            self.heartbeat()

    # ---- 돌리기
    def idle(self) -> bool:
        return self.current is None and not self.candidates()

    def run(self) -> None:
        self.settle_moves()
        left = sum(1 for e in self.state.entries if not e.get("xl") and e.get("moved") is not None)
        self.flush_excel()
        if left and not self.xl_blocked:
            self.say(f"지난번에 쓰지 못한 {left}건을 {self.cfg.excel.name}에 썼습니다", "ok")
        self.heartbeat()
        threading.Thread(target=self._beat_loop, daemon=True).start()
        if self.cfg.warm:
            self.warm_up()
        else:
            self.warmed.set()
        self.say("지켜보는 중입니다. 끝내려면 Ctrl+C")
        try:
            quiet, resig = 0.0, False
            while True:
                if not resig and "paddle" in sys.modules and self.warmed.is_set():
                    signal.signal(signal.SIGTERM, stop_signal)  # PaddlePaddle이 불러올 때 SIGTERM 처리를 바꿔 놓는다
                    resig = True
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
            self.heartbeat(stopped=True)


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


# ---------------------------------------------------------------- 실시간 화면(웹 앱)
PORTS = {"watch": 1977, "demo": 1978}  # tools/ports/README.md에 등록한 번호. 127.0.0.1에만 연다
VIEW_ROWS = 2000  # 시트마다 화면에 보내는 행 수(머리글 아래로는 마지막 행부터). Excel 파일에는 모두 남는다


def show_value(v, fmt: str) -> tuple[str, bool]:
    """Excel이 칸에 보여 주는 글과, 오른쪽에 붙는 값(숫자 · 날짜)인지."""
    if isinstance(v, bool):
        return ("TRUE" if v else "FALSE"), False
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d %H:%M" if "h" in fmt.lower() else "%Y-%m-%d"), True
    if isinstance(v, date):
        return v.isoformat(), True
    if isinstance(v, (int, float)):
        if "#,##0.00" in fmt:
            return f"{v:,.2f}", True
        if "#,##0" in fmt:
            return f"{v:,.0f}", True
        if isinstance(v, float):
            return (str(int(v)) if v.is_integer() else f"{v:.10g}"), True
        return str(v), True
    return str(v), False


def cell_view(cell) -> dict | None:
    """칸 하나: t 보이는 글, n 숫자(오른쪽 정렬), a 정렬, f 채우기 색, b 굵게, m 메모."""
    from openpyxl.styles.colors import COLOR_INDEX

    d: dict = {}
    fill = getattr(cell, "fill", None)
    if fill is not None and fill.fill_type == "solid" and fill.fgColor is not None:
        fg, rgb = fill.fgColor, None
        if fg.type == "rgb" and isinstance(fg.rgb, str):
            rgb = fg.rgb[-6:]
        elif fg.type == "indexed" and isinstance(fg.indexed, int) and fg.indexed < len(COLOR_INDEX):
            rgb = COLOR_INDEX[fg.indexed][-6:]
        elif fg.type == "theme":
            rgb = "E8E8E8"  # 테마 색은 테마 파일을 풀어야 알 수 있어 옅은 회색으로 보인다
        if rgb and rgb.upper() != "FFFFFF":
            d["f"] = "#" + rgb.upper()
    font = getattr(cell, "font", None)
    if font is not None and font.b:
        d["b"] = 1
    note = getattr(cell, "comment", None)
    if note is not None:
        d["m"] = note.text
    if cell.value is not None:
        d["t"], num = show_value(cell.value, cell.number_format or "")
        if num:
            d["n"] = 1
        al = cell.alignment
        if al is not None and al.horizontal in ("left", "center", "right"):
            d["a"] = al.horizontal[0]
    return d or None


def book_view(data: bytes) -> list[dict]:
    """Excel 파일을 화면용으로: 시트마다 열 너비 · 고정 행과 열 · 병합 · 칸."""
    from openpyxl import load_workbook
    from openpyxl.utils import range_boundaries
    from openpyxl.utils.cell import column_index_from_string, coordinate_from_string

    wb = load_workbook(io.BytesIO(data))
    out = []
    for i, ws in enumerate(wb.worksheets):
        if ws.sheet_state != "visible":
            continue
        max_r, max_c = ws.max_row, min(ws.max_column, 80)
        head, names = header_of(ws) if i == 0 else (0, {})
        fr = fc = 0
        if ws.freeze_panes:
            col, row = coordinate_from_string(ws.freeze_panes)
            fr, fc = row - 1, column_index_from_string(col) - 1
        top = max(fr, head)
        start = max(top + 1, max_r - VIEW_ROWS + 1)
        rows = []
        for r, cells in enumerate(ws.iter_rows(min_row=1, max_row=max_r, max_col=max_c), 1):
            if top < r < start:
                continue
            row = [cell_view(c) for c in cells]
            while row and row[-1] is None:
                row.pop()
            rows.append([r, row])
        widths = [8.43] * max_c
        for dim in ws.column_dimensions.values():
            if not dim.width:
                continue
            lo = dim.min or column_index_from_string(dim.index)
            for c in range(lo, min(dim.max or lo, max_c) + 1):
                widths[c - 1] = round(dim.width, 2)
        out.append({"name": ws.title, "widths": widths, "rows": rows, "fr": fr, "fc": fc, "head": head,
                    "names": {c: n for n, c in names.items()}, "skipped": max(0, start - top - 1),
                    "merges": [list(range_boundaries(str(m))) for m in ws.merged_cells.ranges]})
    wb.close()
    return out


def open_path(p: Path) -> None:
    """파일 탐색기(Finder)나 연결된 프로그램으로 연다."""
    import subprocess

    if os.name == "nt":
        os.startfile(p)  # 화면에서 누른 넣는 곳 · 정리 Excel만 연다
    else:
        subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", str(p)])


def arrival(f: Path) -> tuple:
    """넣는 곳 파일을 읽을 차례대로(감시도 수정 시각 순서로 읽는다)."""
    try:
        return f.stat().st_mtime_ns, f.name
    except OSError:
        return 0, f.name


def jdump(o) -> bytes:
    return json.dumps(o, ensure_ascii=False, default=str).encode()


class View:
    """실시간 화면: 127.0.0.1의 작은 HTTP 서버(파이썬 표준 라이브러리). 왼쪽에 읽은 파일, 오른쪽에 정리 Excel을 보여 준다.
    Excel은 실제 파일을 다시 읽어 칸 글 · 색 · 메모를 그대로 그린다. 바뀌면 SSE(/api/events)로 알리고, 화면은 바뀐 것만 다시 받는다."""

    def __init__(self, w: Watcher, port: int):
        self.w, self.port = w, port
        self.url = f"http://127.0.0.1:{port}/"
        self._cache: tuple = (None, b"")
        self._cache_lock = threading.Lock()

    def start(self) -> None:
        from http.server import ThreadingHTTPServer

        class Server(ThreadingHTTPServer):
            daemon_threads = True
            allow_reuse_address = os.name != "nt"  # Windows에서는 켜 두면 이미 쓰는 번호도 열려 버린다

            def handle_error(self, request, client_address):  # 브라우저가 연결을 끊는 일은 흔하다
                pass

        try:
            self.httpd = Server(("127.0.0.1", self.port), make_handler(self))
        except OSError as e:
            raise SystemExit(f"화면을 열 수 없습니다(포트 {self.port}: {e.strerror or e}). 이 포트가 사용 중이면 "
                             f"--port로 다른 포트를 지정하거나 --port 0으로 화면 없이 실행할 수 있습니다.") from None
        threading.Thread(target=self.httpd.serve_forever, daemon=True).start()

    def excel_key(self):
        """화면에 그릴 파일(정리 Excel, 아직 없으면 양식)과 그 수정 시각 · 크기."""
        c = self.w.cfg
        for p in (c.excel, c.fmt):
            try:
                st = p.stat()
            except OSError:
                continue
            return str(p), st.st_mtime_ns, st.st_size
        return None

    def signature(self) -> tuple:
        w = self.w
        with w.lock:
            cur = w.current["file"] if w.current else None
            demo = json.dumps(w.demo, ensure_ascii=False)
            return (w.rev, cur, tuple(sorted(f.name for f in w.candidates())), demo, w.warmed.is_set(), w.xl_blocked,
                    w.stopped.is_set(), self.excel_key())

    def state(self) -> dict:
        w, c = self.w, self.w.cfg
        key = self.excel_key()
        with w.lock:
            cur = dict(w.current) if w.current else None
            waiting = [f.name for f in sorted(w.candidates(), key=arrival) if not cur or f.name != cur["file"]]
            files = [{k: e.get(k) for k in ("id", "file", "page", "status", "kind", "method", "secs", "row", "notes",
                                            "moved", "at", "check")} | {"img": bool(e.get("img"))}
                     for e in w.state.entries[-KEEP:][::-1]]
            return {"now": time.time(), "stopped": w.stopped.is_set(), "warming": not w.warmed.is_set(), "current": cur,
                    "waiting": waiting, "demo": w.demo, "ocr_ready": w.ocr_ready, "files": files,
                    "counts": {k: w.state.counts.get(k, 0) for k in ("ok", "check", "fail")},
                    "paths": {"inbox": shown(c.inbox, HERE), "excel": shown(c.excel, HERE)},
                    "xl": {"blocked": w.xl_blocked, "pending": sum(1 for e in w.state.entries if not e.get("xl"))},
                    "sheet": "-".join(map(str, key[1:])) if key else "", "fills": FILLS, "legend": LEGEND}

    def sheet(self) -> bytes:
        key = self.excel_key()
        with self._cache_lock:
            if key is not None and key == self._cache[0]:
                return self._cache[1]
            c, err, sheets = self.w.cfg, None, []
            if key is not None:
                try:
                    with self.w.lock:  # 감시가 Excel을 쓰는 동안에는 읽지 않는다(Windows에서 쓰기가 막히지 않게)
                        data = Path(key[0]).read_bytes()
                    sheets = book_view(data)
                except Exception as e:  # noqa: BLE001 — 화면을 못 그려도 감시는 계속한다
                    err = str(e)
            saved = time.strftime("%H:%M:%S", time.localtime(key[1] / 1e9)) if key else None
            body = jdump({"rev": "-".join(map(str, key[1:])) if key else "", "file": c.excel.name, "format": c.fmt.name,
                          "exists": c.excel.exists(), "saved": saved, "sheets": sheets, "error": err})
            self._cache = (key, body)
            return body

    def entry(self, i: int) -> dict | None:
        with self.w.lock:
            for e in reversed(self.w.state.entries):
                if e["id"] == i:
                    return dict(e)
        return None


def make_handler(view: View):
    from http.server import BaseHTTPRequestHandler
    from urllib.parse import urlsplit

    hosts = {f"127.0.0.1:{view.port}", f"localhost:{view.port}"}
    origins = {f"http://{h}" for h in hosts}

    class Handler(BaseHTTPRequestHandler):
        server_version = "watch"

        def log_message(self, *args):  # 요청마다 터미널에 줄을 찍지 않는다
            pass

        def reply(self, code: int, body: bytes, ctype: str = "application/json; charset=utf-8") -> None:
            self.send_response(code)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(body)

        def host_ok(self) -> bool:  # 다른 웹사이트가 이 주소를 빌려 읽지 못하게(DNS 리바인딩)
            return self.headers.get("Host", "") in hosts

        def do_GET(self):
            if not self.host_ok():
                return self.reply(403, b"forbidden", "text/plain")
            path = urlsplit(self.path).path
            try:
                if path == "/":
                    return self.reply(200, APP_HTML.encode(), "text/html; charset=utf-8")
                if path == "/api/events":
                    return self.events()
                if path == "/api/state":
                    return self.reply(200, jdump(view.state()))
                if path == "/api/sheet":
                    return self.reply(200, view.sheet())
                if path.startswith("/api/entry/"):
                    e = view.entry(int(path.rsplit("/", 1)[1]))
                    if e:
                        return self.reply(200, jdump(e))
                if path.startswith("/page/") and path.endswith(".jpg"):
                    f = view.w.cfg.state_dir / "pages" / f"{int(path[6:-4])}.jpg"
                    if f.is_file():
                        return self.reply(200, f.read_bytes(), "image/jpeg")
            except ValueError:
                pass
            self.reply(404, b"not found", "text/plain")

        def do_POST(self):
            if not self.host_ok() or self.headers.get("Origin", "") not in origins:
                return self.reply(403, b"forbidden", "text/plain")
            if urlsplit(self.path).path != "/api/open":
                return self.reply(404, b"not found", "text/plain")
            try:
                n = min(int(self.headers.get("Content-Length") or 0), 1000)
                what = json.loads(self.rfile.read(n) or b"{}").get("what")
            except (ValueError, AttributeError):
                what = None
            c = view.w.cfg
            target = {"inbox": c.inbox, "excel": c.excel}.get(what)
            if target is None or not target.exists():
                return self.reply(404, jdump({"ok": False}))
            open_path(target)
            self.reply(200, jdump({"ok": True}))

        def events(self) -> None:
            self.send_response(200)
            self.send_header("Content-Type", "text/event-stream; charset=utf-8")
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            last, beat = None, 0.0
            try:
                while True:
                    sig, now = view.signature(), time.time()
                    if sig != last:
                        self.wfile.write(b"event: state\ndata: " + jdump(view.state()) + b"\n\n")
                        last, beat = sig, now
                    elif now - beat >= 1:
                        self.wfile.write(b"event: beat\ndata: " + jdump({"now": now}) + b"\n\n")
                        beat = now
                    self.wfile.flush()
                    time.sleep(0.25)
            except OSError:  # 브라우저 탭을 닫음
                pass

    return Handler


APP_HTML = r"""<!doctype html><html lang=ko><meta charset=utf-8><title>문서 → Excel 실시간 정리</title>
<meta name=viewport content="width=device-width,initial-scale=1">
<style>
:root{--ink:#1f2328;--mute:#6b7280;--line:#e3e5e8;--bg:#f3f4f6;--xl:#217346;--xl2:#e9f4ed;--ok:#1a7f37;--warn:#a65400;--bad:#c62828;--blue:#2457c5;--grid:#e1e1e1;--hd:#f3f3f3}
*{box-sizing:border-box}html,body{height:100%}
body{margin:0;font:13px/1.45 -apple-system,BlinkMacSystemFont,"Apple SD Gothic Neo","Malgun Gothic","Noto Sans KR",sans-serif;color:var(--ink);background:var(--bg);display:flex;flex-direction:column;overflow:hidden}
button{font:inherit;cursor:pointer;color:inherit}
header{display:flex;align-items:center;gap:18px;padding:10px 18px;background:#fff;border-bottom:1px solid var(--line);white-space:nowrap}
header h1{margin:0;font-size:15px;font-weight:700}
.pill{display:inline-flex;align-items:center;gap:6px;padding:3px 10px;border-radius:999px;font-weight:600;font-size:12px}
.pill i{width:8px;height:8px;border-radius:50%;background:currentColor}
.p-live{color:var(--ok);background:#e6f4ea}.p-live i{animation:pulse 1.6s infinite}
.p-busy{color:var(--blue);background:#e8effc}.p-busy i{animation:blink .9s infinite}
.p-off{color:var(--bad);background:#fdecec}
@keyframes pulse{0%{box-shadow:0 0 0 0 rgba(26,127,55,.45)}70%{box-shadow:0 0 0 7px rgba(26,127,55,0)}100%{box-shadow:0 0 0 0 rgba(26,127,55,0)}}
@keyframes blink{50%{opacity:.35}}
.where{display:flex;align-items:center;gap:7px;color:var(--mute);font-size:12px;min-width:0}
.where b{color:var(--ink);font-weight:600;overflow:hidden;text-overflow:ellipsis;max-width:260px}
.sp{flex:1}
.btn{border:1px solid #d0d4d9;background:#fff;border-radius:6px;padding:2px 9px;font-size:12px}
.btn:hover{background:#f3f4f6}
#demo{display:none;align-items:center;gap:14px;padding:8px 18px;background:#1f2937;color:#fff;font-size:13px}
#demo b{white-space:nowrap}#demo .bar{flex:0 0 150px;height:6px;background:#4b5563;border-radius:3px;overflow:hidden}
#demo .bar div{height:100%;background:#6ee7a0;transition:width .4s}
main{flex:1;display:flex;gap:12px;padding:12px 14px 14px;min-height:0}
aside{width:340px;flex:none;background:#fff;border:1px solid var(--line);border-radius:10px;display:flex;flex-direction:column;min-height:0}
.ah{padding:11px 14px 9px;border-bottom:1px solid var(--line)}
.ah h2{margin:0;font-size:14px;display:flex;align-items:center;gap:8px}
.ah h2 .n{color:var(--mute);font-weight:500}
.ah h2 .btn{margin-left:auto;font-weight:400}
.counts{display:flex;gap:6px;margin-top:7px;flex-wrap:wrap}
.cnt{font-size:12px;padding:1px 8px;border-radius:999px;font-weight:600}
.c-ok{background:#e6f4ea;color:var(--ok)}.c-check{background:#fff1d6;color:var(--warn)}.c-fail{background:#fdecec;color:var(--bad)}
#list{flex:1;overflow:auto;padding:6px}
.item{display:flex;gap:10px;padding:9px 10px;border-radius:8px;cursor:pointer;border:1px solid transparent;margin-bottom:2px}
.item:hover{background:#f6f7f9}
.item.sel{background:var(--xl2);border-color:#b6d9c3}
.item.busy{background:#f2f6ff;border-color:#c9d8f6;cursor:default}
.item.wait{cursor:default;color:var(--mute)}
.item.new{animation:slidein .45s ease-out}
@keyframes slidein{from{opacity:0;transform:translateY(-8px)}}
.ic{flex:none;width:28px;height:34px;border-radius:3px 9px 3px 3px;display:flex;align-items:flex-end;justify-content:center;padding-bottom:4px;font-size:9px;font-weight:800;color:#fff;letter-spacing:.02em}
.ic-pdf{background:#d1453b}.ic-img{background:#2f7bc0}.ic-etc{background:#8a94a3}
.wait .ic{opacity:.55}
.body{min-width:0;flex:1}
.top{display:flex;align-items:center;gap:6px}
.name{font-weight:600;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;flex:1;min-width:0}
.badge{flex:none;font-size:11px;padding:1px 7px;border-radius:999px;font-weight:700}
.b-ok{background:#e6f4ea;color:var(--ok)}.b-check{background:#fff1d6;color:var(--warn)}.b-fail{background:#fdecec;color:var(--bad)}
.b-busy{background:#e8effc;color:var(--blue)}.b-wait{background:#eef0f3;color:var(--mute)}
.sub{color:var(--mute);font-size:12px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;margin-top:1px}
.note{font-size:12px;margin-top:3px;color:#8a4500;line-height:1.35}
.fail .note{color:var(--bad)}
.spin{display:inline-block;width:11px;height:11px;border:2px solid #c7d4f4;border-top-color:var(--blue);border-radius:50%;animation:sp .8s linear infinite;vertical-align:-1px}
@keyframes sp{to{transform:rotate(360deg)}}
.empty{color:var(--mute);padding:28px 18px;text-align:center;line-height:1.6}
.empty b{color:var(--ink)}
section{flex:1;min-width:0;background:#fff;border:1px solid var(--line);border-radius:10px;display:flex;flex-direction:column;min-height:0;overflow:hidden}
.xlbar{display:flex;align-items:center;gap:10px;padding:7px 12px;background:var(--xl);color:#fff;white-space:nowrap}
.xlbar .logo{width:20px;height:20px;border-radius:3px;background:#fff;color:var(--xl);font-weight:800;font-size:13px;display:flex;align-items:center;justify-content:center}
.xlbar .fn{font-weight:700}
.xlbar .meta{opacity:.85;font-size:12px}
.xlbar .warn{background:#fff1d6;color:#7a3f00;border-radius:4px;padding:1px 8px;font-size:12px;font-weight:600;overflow:hidden;text-overflow:ellipsis}
.xlbar .btn{background:transparent;border-color:rgba(255,255,255,.55);color:#fff}
.xlbar .btn:hover{background:rgba(255,255,255,.12)}
.fx{display:flex;align-items:center;border-bottom:1px solid #d4d4d4;height:31px;font-size:12.5px;gap:0;white-space:nowrap}
.fx .nm{width:74px;flex:none;text-align:center;border-right:1px solid #d4d4d4;height:100%;display:flex;align-items:center;justify-content:center;color:#333}
.fx .fxi{padding:0 10px;color:#9aa0a6;font-style:italic;font-family:Georgia,serif}
.fx .val{flex:1;min-width:60px;overflow:hidden;text-overflow:ellipsis}
.fx .chips{display:flex;gap:5px;padding:0 8px;overflow:hidden}
.chip{font-size:11.5px;padding:1px 7px;border-radius:4px;border:1px solid #d9dce1;color:#374151;background:#fff;white-space:nowrap}
.chip .sw{display:inline-block;width:10px;height:10px;border:1px solid #c9cdd2;border-radius:2px;margin-right:4px;vertical-align:-1px}
.chip.why{border-color:#f0c18a;background:#fff6ea;color:#7a3f00}
.fx .btn{margin-right:8px}
#grid{flex:1;overflow:auto;position:relative;background:#fff}
table.xl{border-collapse:separate;border-spacing:0;table-layout:fixed;width:max-content}
.xl td,.xl th{height:var(--rh);padding:0 5px;border-right:1px solid var(--grid);border-bottom:1px solid var(--grid);white-space:nowrap;overflow:hidden;text-overflow:ellipsis;font-weight:400;text-align:left}
.xl thead{position:sticky;top:0;z-index:3}
.xl thead td{background:#fff}
.xl th{background:var(--hd);color:#555;text-align:center;border-color:#d4d4d4;font-size:.92em}
.xl th.rh{position:sticky;left:0;z-index:2}
.xl th.fzh{position:sticky;z-index:2}
.xl thead th.rh{z-index:4}
.xl th.on{background:#d3e9da;color:#0b5a2e;font-weight:600}
.xl thead tr:first-child th.on{box-shadow:inset 0 -2px 0 var(--xl)}
.xl th.rh.on{box-shadow:inset -2px 0 0 var(--xl)}
.xl td.fz{position:sticky;background:#fff;z-index:1}
.xl td.fzl{box-shadow:1px 0 0 #b9b9b9}
.xl td.n{text-align:right;font-variant-numeric:tabular-nums}
.xl td.a-c{text-align:center}.xl td.a-r{text-align:right}.xl td.a-l{text-align:left}
.xl td.b{font-weight:700}
.xl td.cm{position:relative}
.xl td.fz.cm{position:sticky}
.xl td.cm::after{content:"";position:absolute;top:0;right:0;border-style:solid;border-width:0 6px 6px 0;border-color:transparent #d13438 transparent transparent}
.xl tr.rs td{box-shadow:inset 0 0 0 999px rgba(33,115,70,.07)}
.xl td.sel{outline:2px solid var(--xl);outline-offset:-2px}
.xl tr.new td{animation:nr 2.8s ease-out}
@keyframes nr{0%,35%{box-shadow:inset 0 0 0 999px rgba(33,115,70,.22)}100%{box-shadow:inset 0 0 0 999px rgba(33,115,70,0)}}
.xl td.gap{color:var(--mute);font-style:italic;text-align:center}
#hint{position:absolute;left:50%;top:46%;transform:translate(-50%,-50%);color:var(--mute);background:#fff;border:1px dashed #cfd4da;border-radius:10px;padding:14px 20px;text-align:center;line-height:1.6;display:none;pointer-events:none}
.tabs{display:flex;align-items:stretch;border-top:1px solid #d4d4d4;background:var(--hd);height:31px;font-size:12.5px;white-space:nowrap}
.tab{padding:0 16px;display:flex;align-items:center;border-right:1px solid #d4d4d4;color:#444;cursor:pointer;background:none;border-top:0;border-left:0;border-bottom:0}
.tab.on{background:#fff;color:var(--xl);font-weight:700;box-shadow:inset 0 -3px 0 var(--xl)}
.legend{margin-left:auto;display:flex;align-items:center;gap:12px;padding:0 10px;color:#4b5563;font-size:12px;overflow:hidden}
.legend .sw{display:inline-block;width:11px;height:11px;border:1px solid #c9cdd2;border-radius:2px;margin-right:4px;vertical-align:-1px}
.zoom{border:0;border-left:1px solid #d4d4d4;background:none;padding:0 8px;font-size:12px;color:#444}
#note{position:fixed;display:none;max-width:340px;background:#fffbe6;border:1px solid #c9b458;box-shadow:0 4px 14px rgba(0,0,0,.15);padding:6px 9px;font-size:12px;white-space:pre-wrap;z-index:50;pointer-events:none}
#modal{position:fixed;inset:0;background:rgba(15,23,42,.55);display:none;align-items:center;justify-content:center;z-index:60}
.mbox{background:#fff;border-radius:12px;width:min(1240px,95vw);height:min(880px,92vh);display:flex;flex-direction:column;overflow:hidden;box-shadow:0 20px 60px rgba(0,0,0,.3)}
.mh{display:flex;align-items:center;gap:10px;padding:10px 14px;border-bottom:1px solid var(--line)}
.mh b{font-size:14px}.mh .sub{margin:0}
.mh .btn{margin-left:auto}
.mb{flex:1;display:flex;min-height:0}
.mimg{flex:1;overflow:auto;background:#eef0f3;padding:14px}
.pv{position:relative;margin:0 auto;max-width:900px;box-shadow:0 2px 10px rgba(0,0,0,.12)}
.pv img{display:block;width:100%}
.pv .bx{position:absolute;border:2px solid;border-radius:2px}
.bx.f-ocr{border-color:#d4a106;background:rgba(255,214,79,.18)}.bx.f-low{border-color:#e0661b;background:rgba(240,130,60,.22)}
.bx.f-bad{border-color:var(--bad);background:rgba(220,60,60,.15)}.bx.f-{border-color:#2e9b57;background:rgba(46,155,87,.1)}
.bx.hl{box-shadow:0 0 0 3px rgba(36,87,197,.75)}
.mf{width:330px;flex:none;overflow:auto;border-left:1px solid var(--line);padding:8px 10px}
.fd{padding:7px 8px;border-radius:6px;border:1px solid transparent;margin-bottom:3px;cursor:default}
.fd.hl{border-color:#9db7f0;background:#f3f7ff}
.fd .k{font-size:11.5px;color:var(--mute)}
.fd .v{font-weight:700;display:flex;align-items:center;gap:6px}
.fd .v .sw{flex:none;width:11px;height:11px;border:1px solid #c9cdd2;border-radius:2px}
.fd .x{font-size:11.5px;color:var(--mute);margin-top:2px}
.fd .w{font-size:11.5px;color:var(--bad);margin-top:2px}
.mnotes{margin:0 0 8px;padding:8px 10px;border-radius:6px;background:#fff1d6;color:#7a3f00;font-size:12.5px;white-space:pre-line}
@media (max-width:900px){main{flex-direction:column}aside{width:auto;height:38%}header{flex-wrap:wrap}}
</style>
<header>
 <h1>문서 → Excel 실시간 정리</h1>
 <span id=pill class="pill p-off"><i></i>연결 중</span>
 <span class=sp></span>
 <span class=where>넣는 곳 <b id=p-in>—</b><button class=btn data-open=inbox>폴더 열기</button></span>
 <span class=where>정리 Excel <b id=p-xl>—</b><button class=btn data-open=excel>Excel로 열기</button></span>
</header>
<div id=demo><b id=dstep></b><div class=bar><div id=dbar></div></div><span id=dtext></span></div>
<main>
 <aside>
  <div class=ah><h2>읽은 파일 <span class=n id=nfiles></span><button class=btn id=follow style="display:none">새 파일 자동 선택</button></h2>
   <div class=counts id=counts></div></div>
  <div id=list></div>
 </aside>
 <section>
  <div class=xlbar><span class=logo>X</span><span class=fn id=xfn>정리.xlsx</span><span class=meta id=xmeta></span><span class=warn id=xwarn style="display:none"></span></div>
  <div class=fx><span class=nm id=fxn></span><span class=fxi>fx</span><span class=val id=fxv></span><span class=chips id=fxc></span><button class=btn id=fxo style="display:none">원본 보기</button></div>
  <div id=grid><div id=hint></div></div>
  <div class=tabs><span id=tabs style="display:flex"></span><span class=legend id=legend></span>
   <select class=zoom id=zoom title="확대 · 축소"><option value=0.7>70%</option><option value=0.85>85%</option><option value=1>100%</option><option value=1.2>120%</option></select></div>
 </section>
</main>
<div id=note></div>
<div id=modal><div class=mbox><div class=mh><b id=mt></b><span class=sub id=ms></span><button class=btn id=mc>닫기 (Esc)</button></div>
 <div class=mb><div class=mimg><div class=pv id=pv></div></div><div class=mf id=mf></div></div></div></div>
<script>
var SYS={"처리 시각":1,"파일":1,"쪽":1,"문서 종류":1,"읽은 방식":1,"검산":1,"확인할 곳":1,"옮긴 곳":1};
var GEO=null,S=null,X=null,tab=0,sel=null,selId=null,pinned=false,seen={},firstList=true,maxId=0,offset=0,lastMsg=0,loading=0,wanted="",cache={};
var zoom=parseFloat(localStorage.getItem("xlzoom")||"0.85");
function $(id){return document.getElementById(id);}
function E(s){return String(s==null?"":s).replace(/[&<>"]/g,function(c){return {"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c];});}
function letter(c){var s="";while(c>0){var m=(c-1)%26;s=String.fromCharCode(65+m)+s;c=Math.floor((c-1)/26);}return s;}
function getJSON(p){return fetch(p,{cache:"no-store"}).then(function(r){if(!r.ok)throw new Error(r.status);return r.json();});}
function ext(n){var x=(n.split(".").pop()||"").toLowerCase();return x==="pdf"?["pdf","PDF"]:/^(jpe?g|png|tiff?|bmp|webp)$/.test(x)?["img",x.slice(0,4).toUpperCase()]:["etc",(x||"?").slice(0,4).toUpperCase()];}
function icon(n){var e=ext(n);return '<span class="ic ic-'+e[0]+'">'+E(e[1])+"</span>";}
var STATUS={ok:"정리됨",check:"확인 필요",fail:"못 읽음"};

// ---- 실시간 연결
function connect(){
 var es=new EventSource("/api/events");
 es.addEventListener("state",function(ev){lastMsg=Date.now();var s=JSON.parse(ev.data);offset=s.now*1000-Date.now();onState(s);});
 es.addEventListener("beat",function(ev){lastMsg=Date.now();offset=JSON.parse(ev.data).now*1000-Date.now();tick();});
 es.onerror=function(){tick();};
}
function alive(){return S&&!S.stopped&&Date.now()-lastMsg<4000;}
function tick(){
 var p=$("pill"),a=alive();
 if(!a){p.className="pill p-off";p.innerHTML="<i></i>"+(S&&S.stopped?"감시 꺼짐":"연결 끊김");}
 else if(S.current){p.className="pill p-busy";p.innerHTML="<i></i>읽는 중";}
 else if(S.warming){p.className="pill p-busy";p.innerHTML="<i></i>OCR 준비 중";}
 else{p.className="pill p-live";p.innerHTML="<i></i>지켜보는 중";}
 var el=$("elapsed");if(el&&S&&S.current)el.textContent=Math.max(0,Math.round((Date.now()+offset)/1000-S.current.since))+"초째";
}
setInterval(tick,1000);

function onState(s){
 S=s;
 $("p-in").textContent=s.paths.inbox;$("p-in").title=s.paths.inbox;$("p-xl").textContent=s.paths.excel;$("p-xl").title=s.paths.excel;
 var d=$("demo");
 if(s.demo){d.style.display="flex";$("dstep").textContent=s.demo.done?"시연 끝":"시연 "+s.demo.step+" / "+s.demo.total;
  $("dbar").style.width=(100*s.demo.step/s.demo.total)+"%";$("dtext").textContent=s.demo.text;}
 else d.style.display="none";
 var c=s.counts;
 $("counts").innerHTML='<span class="cnt c-ok">정리됨 '+c.ok+'</span><span class="cnt c-check">확인 필요 '+c.check+'</span><span class="cnt c-fail">못 읽음 '+c.fail+"</span>";
 $("nfiles").textContent=s.files.length?s.files.length+"개":"";
 var w=$("xwarn");
 if(s.xl.blocked){w.style.display="";w.textContent="저장 대기 "+s.xl.pending+"건 · Excel 파일을 닫으면 저장합니다";}
 else w.style.display="none";
 $("legend").innerHTML=s.legend.map(function(l){return '<span title="'+E(l[2])+'"><span class=sw style="background:'+(l[0]?"#"+s.fills[l[0]]:"#fff")+'"></span>'+E(l[3])+"</span>";}).join("");
 var newest=null;s.files.forEach(function(f){if(f.id>maxId&&(!newest||f.id>newest.id))newest=f;});
 renderList();
 if(newest){maxId=Math.max(maxId,newest.id);if(!pinned)pick(newest,false);}
 if(!X||X.rev!==s.sheet)loadSheet(s.sheet);
 else if(!pinned&&selId!=null){var f=fileById(selId);if(f&&f.row&&(!sel||sel.r!==f.row||tab!==0)&&rowCells(f.row))pick(f,false);}
 tick();
}

// ---- 왼쪽: 읽은 파일
function renderList(){
 var s=S,h="";
 var cur=s.current;if(cur&&s.files.length&&s.files[0].file===cur.file&&Date.parse(String(s.files[0].at).replace(" ","T"))/1000>=cur.since-1)cur=null;
 if(cur)h+='<div class="item busy">'+icon(cur.file)+'<div class=body><div class=top><span class=name title="'+E(cur.file)+'">'+E(cur.file)+'</span><span class="badge b-busy"><span class=spin></span> 읽는 중</span></div><div class=sub><span id=elapsed></span></div></div></div>';
 s.waiting.forEach(function(n){h+='<div class="item wait">'+icon(n)+'<div class=body><div class=top><span class=name title="'+E(n)+'">'+E(n)+'</span><span class="badge b-wait">대기</span></div><div class=sub>'+(s.warming?"OCR 준비가 끝나면 읽습니다":"차례를 기다리는 중")+"</div></div></div>";});
 s.files.forEach(function(f){
  var isNew=!firstList&&!seen[f.id];seen[f.id]=1;
  var sub=[f.kind||"양식 미확인"];
  if(f.method)sub.push(f.method==="ocr"?"OCR":"PDF 글자");
  if(f.secs)sub.push(f.secs+"초");
  if(f.row)sub.push(f.row+"행");else if(f.status!=="fail")sub.push("Excel 저장 대기");
  var note=f.notes&&f.notes.length?f.notes[0]+(f.notes.length>1?" 외 "+(f.notes.length-1)+"건":""):"";
  h+='<div class="item '+f.status+(isNew?" new":"")+(f.id===selId?" sel":"")+'" data-id="'+f.id+'">'+icon(f.file)+'<div class=body><div class=top><span class=name title="'+E(f.file)+'">'+E(f.file)+(f.page>1?" ("+f.page+"쪽)":"")+'</span><span class="badge b-'+f.status+'">'+STATUS[f.status]+"</span></div>"+
   "<div class=sub>"+E(sub.join(" · "))+"</div>"+(note?"<div class=note>"+E(note)+"</div>":"")+"</div></div>";
 });
 if(!h)h='<div class=empty>아직 읽은 파일이 없습니다.<br>PDF나 사진을 넣으면 읽기 시작합니다.<br>넣는 곳 <b>'+E(s.paths.inbox)+"</b></div>";
 firstList=false;
 var L=$("list");L.innerHTML=h;
 L.querySelectorAll(".item[data-id]").forEach(function(it){it.onclick=function(){var id=+it.dataset.id;S.files.forEach(function(f){if(f.id===id)pick(f,true);});};});
}
function fileById(id){var r=null;if(S)S.files.forEach(function(f){if(f.id===id)r=f;});return r;}
function fileByRow(row){var r=null;if(S)S.files.forEach(function(f){if(f.row===row&&!r)r=f;});return r;}
function pick(f,user){
 if(user){pinned=true;$("follow").style.display="";}
 selId=f.id;
 document.querySelectorAll("#list .item").forEach(function(it){it.classList.toggle("sel",+it.dataset.id===f.id);});
 var it=document.querySelector('#list .item[data-id="'+f.id+'"]');if(it)it.scrollIntoView({block:"nearest"});
 if(f.row&&X){if(tab!==0){tab=0;renderSheet(null);}selectRow(f.row,!user);}
 else if(!f.row)clearSel(f);
}
$("follow").onclick=function(){pinned=false;this.style.display="none";var top=null;S.files.forEach(function(f){if(!top||f.id>top.id)top=f;});if(top)pick(top,false);};

// ---- 오른쪽: Excel
function loadSheet(rev){
 if(wanted===rev&&loading)return;wanted=rev;var my=++loading;
 getJSON("/api/sheet").then(function(x){if(my!==loading)return;loading=0;var prev=X&&X.sheets[0]?lastRow(X.sheets[0]):null;X=x;renderSheet(prev);
  var f=selId!=null?fileById(selId):null;if(f&&f.row&&tab===0)selectRow(f.row,!pinned);}).catch(function(){loading=0;});
}
function lastRow(sh){return sh.rows.length?sh.rows[sh.rows.length-1][0]:0;}
function renderSheet(prevLast){
 var tabs=$("tabs");
 if(!X||!X.sheets.length){$("grid").innerHTML='<div id=hint style="display:block">'+(X&&X.error?"Excel을 읽지 못했습니다: "+E(X.error):"정리 Excel 불러오는 중")+"</div>";tabs.innerHTML="";return;}
 if(tab>=X.sheets.length)tab=0;
 tabs.innerHTML=X.sheets.map(function(s,i){return '<button class="tab'+(i===tab?" on":"")+'" data-i="'+i+'">'+E(s.name)+"</button>";}).join("");
 tabs.querySelectorAll(".tab").forEach(function(b){b.onclick=function(){tab=+b.dataset.i;sel=null;renderSheet(null);showFx();var f=tab===0&&selId!=null?fileById(selId):null;if(f&&f.row)selectRow(f.row);};});
 $("xfn").textContent=X.file;
 var sh=X.sheets[tab],z=zoom,rh=Math.round(44*z),body=sh.rows.filter(function(r){return r[0]>Math.max(sh.fr,sh.head);}).length;
 $("xmeta").textContent=X.exists?(tab===0&&sh.head?"데이터 "+(body+sh.skipped)+"행 · ":"")+"마지막 저장 "+X.saved:"아직 없음 · 첫 문서를 정리할 때 만듭니다("+X.format+"의 머리글 사용)";
 var ncol=sh.widths.length;sh.rows.forEach(function(r){ncol=Math.max(ncol,r[1].length);});
 var W=[];for(var c=1;c<=ncol;c++){var w=sh.widths[c-1]||8.43;W.push(Math.round((w*7+5)*z));}
 var room=$("grid").clientWidth,extra=0;while(extra<3||room>0){W.push(Math.round(64*z));room-=Math.round(64*z);extra++;ncol++;}
 var left=[rh];for(c=1;c<=ncol;c++)left.push(left[c-1]+W[c-1]);
 GEO={left:left,fc:sh.fc};
 var span={},hide={};
 sh.merges.forEach(function(m){span[m[1]+","+m[0]]=[m[2]-m[0]+1,m[3]-m[1]+1];for(var r=m[1];r<=m[3];r++)for(var cc=m[0];cc<=m[2];cc++)if(r!==m[1]||cc!==m[0])hide[r+","+cc]=1;});
 function row(r,cells,cls){
  var h='<tr data-r="'+r+'"'+(cls?' class="'+cls+'"':"")+'><th class=rh>'+r+"</th>";
  for(var c=1;c<=ncol;c++){
   if(hide[r+","+c])continue;
   var d=cells[c-1],k=[],st="",at="",sp=span[r+","+c];
   if(sp){if(sp[0]>1)at+=' colspan="'+sp[0]+'"';if(sp[1]>1)at+=' rowspan="'+sp[1]+'"';}
   if(c<=sh.fc){k.push("fz");if(c===sh.fc)k.push("fzl");st+="left:"+left[c-1]+"px;";}
   if(d){if(d.n)k.push("n");if(d.a)k.push("a-"+d.a);if(d.b)k.push("b");if(d.m)k.push("cm");if(d.f)st+="background:"+d.f+";";}
   h+='<td data-c="'+c+'"'+(k.length?' class="'+k.join(" ")+'"':"")+(st?' style="'+st+'"':"")+at+">"+(d&&d.t!=null?E(d.t):"")+"</td>";
  }
  return h+"</tr>";
 }
 var head='<tr><th class=rh></th>';for(c=1;c<=ncol;c++)head+='<th data-c="'+c+'"'+(c<=sh.fc?' class=fzh style="left:'+left[c-1]+'px"':"")+">"+letter(c)+"</th>";head+="</tr>";
 var bodyH="",last=0,top=Math.max(sh.fr,sh.head),gapDone=false;
 sh.rows.forEach(function(rw){
  var r=rw[0];
  if(r<=sh.fr){head+=row(r,rw[1],"");last=r;return;}
  if(sh.skipped&&!gapDone&&r>top){gapDone=true;bodyH+='<tr><th class=rh>⋯</th><td class=gap colspan="'+ncol+'">이전 '+sh.skipped+"행은 Excel 파일에 있습니다</td></tr>";}
  bodyH+=row(r,rw[1],prevLast!=null&&tab===0&&r>prevLast&&r>top?"new":"");last=r;
 });
 var blank=Math.max(12,30-last);for(var i=1;i<=blank;i++)bodyH+=row(last+i,[],"");
 var g=$("grid"),keepTop=g.scrollTop,keepLeft=g.scrollLeft;
 g.style.setProperty("--rh",Math.round(22*z)+"px");g.style.fontSize=(12.5*z)+"px";
 var cg='<colgroup><col style="width:'+rh+'px">'+W.map(function(w){return '<col style="width:'+w+'px">';}).join("")+"</colgroup>";
 g.innerHTML='<table class=xl>'+cg+"<thead>"+head+"</thead><tbody>"+bodyH+'</tbody></table><div id=hint></div>';
 g.scrollTop=keepTop;g.scrollLeft=keepLeft;
 var hint=$("hint");
 if(tab===0&&sh.head&&!body){hint.style.display="block";hint.innerHTML="넣는 곳에 문서가 들어오면<br>읽은 값이 여기에 한 행씩 쌓입니다";}
 g.querySelector("table").addEventListener("click",function(ev){var td=ev.target.closest("td[data-c]");if(!td)return;var r=+td.parentNode.dataset.r,c=+td.dataset.c;
  select(r,c);if(tab===0){var f=fileByRow(r);if(f){pinned=true;$("follow").style.display="";selId=f.id;document.querySelectorAll("#list .item").forEach(function(it){it.classList.toggle("sel",+it.dataset.id===f.id);});var it=document.querySelector('#list .item[data-id="'+f.id+'"]');if(it)it.scrollIntoView({block:"nearest"});}}});
 g.querySelector("table").addEventListener("dblclick",function(ev){var td=ev.target.closest("td[data-c]");if(td&&tab===0)openOrig();});
 g.querySelector("table").addEventListener("mouseover",function(ev){var td=ev.target.closest("td.cm");var n=$("note");if(!td){n.style.display="none";return;}
  var d=cellAt(+td.parentNode.dataset.r,+td.dataset.c);if(!d||!d.m){n.style.display="none";return;}var b=td.getBoundingClientRect();n.textContent=d.m;n.style.display="block";
  n.style.left=Math.min(b.right+6,innerWidth-350)+"px";n.style.top=Math.min(b.top,innerHeight-120)+"px";});
 g.querySelector("table").addEventListener("mouseleave",function(){$("note").style.display="none";});
 if(sel)paintSel(false);
}
function cellAt(r,c){if(!X)return null;var sh=X.sheets[tab],d=null;sh.rows.forEach(function(rw){if(rw[0]===r)d=rw[1][c-1]||null;});return d;}
function rowCells(r){if(!X||!X.sheets.length)return null;var sh=X.sheets[0],d=null;sh.rows.forEach(function(rw){if(rw[0]===r)d=rw[1];});return d;}
function selectRow(r,follow){
 var sh=X.sheets[0],cells=rowCells(r);if(!cells)return;
 var c=0,bad=["#F8CBAD","#FDE0E0"];
 cells.forEach(function(d,i){if(!c&&d&&d.f&&bad.indexOf(d.f)>=0&&!SYS[sh.names[i+1]])c=i+1;});
 if(!c)cells.forEach(function(d,i){if(!c&&d&&bad.indexOf(d.f)>=0)c=i+1;});
 if(!c)for(var i=1;i<=cells.length;i++){if(sh.names[i]&&!SYS[sh.names[i]]){c=i;break;}}
 select(r,c||1,true);
}
function select(r,c,scroll){sel={r:r,c:c};paintSel(scroll);showFx();}
function clearSel(f){sel=null;paintSel(false);showFx(f);}
function paintSel(scroll){
 var g=$("grid");g.querySelectorAll(".sel,.on,.rs").forEach(function(x){x.classList.remove("sel","on","rs");});
 if(!sel)return;
 var tr=g.querySelector('tr[data-r="'+sel.r+'"]');if(!tr)return;
 tr.classList.add("rs");var th=tr.querySelector("th.rh");if(th)th.classList.add("on");
 var td=tr.querySelector('td[data-c="'+sel.c+'"]');if(td)td.classList.add("sel");
 var ch=g.querySelector('thead tr:first-child th[data-c="'+sel.c+'"]');if(ch)ch.classList.add("on");
 if(scroll&&td){var gb=g.getBoundingClientRect(),b=td.getBoundingClientRect(),hd=g.querySelector("thead").getBoundingClientRect().height;
  if(b.top<gb.top+hd||b.bottom>gb.bottom)g.scrollTop+=b.top-gb.top-hd-Math.max(0,(gb.height-hd)/2-40);
  var L=GEO.left,fc=GEO.fc,fw=L[fc],view=g.clientWidth;
  if(sel.c>fc&&(L[sel.c-1]<g.scrollLeft+fw||L[sel.c]>g.scrollLeft+view)){
   var c0=Math.max(fc+1,sel.c-2);while(c0<sel.c&&L[sel.c]-L[c0-1]>view-fw)c0++;
   g.scrollLeft=L[c0-1]-fw;}}
}
function showFx(f){
 var n=$("fxn"),v=$("fxv"),ch=$("fxc"),o=$("fxo");ch.innerHTML="";o.style.display="none";
 if(!sel){n.textContent="";v.textContent=f&&f.status==="fail"?f.file+" — "+(f.notes[0]||"못 읽음")+" (Excel의 기록 시트에만 남습니다)":"";return;}
 n.textContent=letter(sel.c)+sel.r;var d=cellAt(sel.r,sel.c);v.textContent=d&&d.t!=null?d.t:"";v.title=v.textContent;
 if(tab!==0)return;
 var file=fileByRow(sel.r);if(!file)return;
 if(file.img)o.style.display="";
 var col=X.sheets[0].names[sel.c];
 entry(file.id).then(function(e){if(!sel||fileByRow(sel.r)!==file)return;var c=e.cells[col],h="";
  if(d&&d.f){S.legend.forEach(function(l){if(l[0]&&"#"+S.fills[l[0]]===d.f)h+='<span class=chip><span class=sw style="background:'+d.f+'"></span>'+E(l[3])+"</span>";});}
  else if(c)h+='<span class=chip><span class=sw></span>'+(e.method==="ocr"?"OCR":"PDF 글자")+"</span>";
  if(c){if(c.conf!=null&&e.method==="ocr")h+='<span class=chip>신뢰도 '+c.conf+"</span>";
   c.why.forEach(function(x){h+='<span class="chip why">'+E(x)+"</span>";});
   if(differs(c))h+='<span class=chip>읽은 글 '+E(c.raw)+"</span>";
   if(c.how)h+='<span class=chip title="값을 찾은 방법">'+E(c.how)+"</span>";}
  ch.innerHTML=h;});
}
function differs(c){var n=function(s){return String(s==null?"":s).replace(/[\s,]/g,"");};return !!c.raw&&n(c.raw)!==n(c.v);}
function entry(id){if(!cache[id])cache[id]=getJSON("/api/entry/"+id);return cache[id];}
var FILLCLS={ocr:"f-ocr",low:"f-low",bad:"f-bad","":"f-"};
function openOrig(){
 if(!sel||tab!==0)return;var file=fileByRow(sel.r);if(!file||!file.img)return;var col=X.sheets[0].names[sel.c];
 entry(file.id).then(function(e){
  $("mt").textContent=e.file+(e.page>1?" ("+e.page+"쪽)":"");$("ms").textContent=" "+(e.kind||"")+" · "+(e.method==="ocr"?"OCR":"PDF 글자")+" · Excel "+(e.row||"—")+"행";
  var h='<img src="/page/'+e.id+'.jpg" alt="">',f="";
  if(e.notes.length)f+='<div class=mnotes>'+E(e.notes.join("\n"))+"</div>";
  Object.keys(e.cells).forEach(function(k){var c=e.cells[k];
   if(c.box)h+='<div class="bx '+FILLCLS[c.fill]+(k===col?" hl":"")+'" data-k="'+E(k)+'" title="'+E(k)+'" style="left:'+c.box[0]*100+"%;top:"+c.box[1]*100+"%;width:"+(c.box[2]-c.box[0])*100+"%;height:"+(c.box[3]-c.box[1])*100+'%"></div>';
   var val=c.v==null||c.v===""?"(못 찾음)":c.t==="num"&&typeof c.v==="number"?c.v.toLocaleString("ko-KR",{maximumFractionDigits:2}):c.v;
   f+='<div class="fd'+(k===col?" hl":"")+'" data-k="'+E(k)+'"><div class=k>'+E(k)+'</div><div class=v><span class=sw style="background:'+(c.fill?"#"+S.fills[c.fill]:"#fff")+'"></span>'+E(val)+"</div>"+
    (c.why.length?"<div class=w>"+E(c.why.join(", "))+"</div>":"")+'<div class=x>'+E(c.how)+(c.conf!=null&&e.method==="ocr"?" · 신뢰도 "+c.conf:"")+(differs(c)?" · 읽은 글 "+E(c.raw):"")+"</div></div>";});
  $("pv").innerHTML=h;$("mf").innerHTML=f;$("modal").style.display="flex";
  $("mf").querySelectorAll(".fd").forEach(function(x){x.onmouseenter=function(){$("pv").querySelectorAll(".bx").forEach(function(b){b.classList.toggle("hl",b.dataset.k===x.dataset.k);});
   $("mf").querySelectorAll(".fd").forEach(function(y){y.classList.toggle("hl",y===x);});};});
  var hl=$("mf").querySelector(".fd.hl");if(hl)hl.scrollIntoView({block:"center"});
 });
}
function closeModal(){$("modal").style.display="none";}
$("fxo").onclick=openOrig;$("mc").onclick=closeModal;
$("modal").onclick=function(ev){if(ev.target===this)closeModal();};
document.addEventListener("keydown",function(ev){if(ev.key==="Escape")closeModal();});
document.querySelectorAll("[data-open]").forEach(function(b){var t=b.textContent;b.onclick=function(){fetch("/api/open",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({what:b.dataset.open})})
  .then(function(r){if(!r.ok){b.textContent="아직 없음";setTimeout(function(){b.textContent=t;},1800);}});};});
var zs=$("zoom");zs.value=String(zoom);if(zs.selectedIndex<0){zs.value="0.85";zoom=0.85;}
zs.onchange=function(){zoom=parseFloat(zs.value);localStorage.setItem("xlzoom",zs.value);renderSheet(null);};
connect();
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
    ap.add_argument("--port", type=int, help="실시간 화면 포트(기본: 감시 1977, 시연 1978). 0이면 화면 없이 감시만 한다")
    ap.add_argument("--open", action="store_true", help="실시간 화면을 브라우저로 연다(시연은 기본으로 연다)")
    ap.add_argument("--no-open", action="store_true", help="시연에서도 브라우저를 자동으로 열지 않는다")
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
    signal.signal(signal.SIGTERM, stop_signal)
    w = Watcher(cfg)
    w.setup()
    port = PORTS[a.mode] if a.port is None else a.port
    if port:
        view = View(w, port)
        view.start()
        w.say(f"실시간 화면 {view.url}  (브라우저로 엽니다)" if (a.open or demo) and not a.no_open else f"실시간 화면 {view.url}")
        if (a.open or demo) and not a.no_open:
            import webbrowser

            webbrowser.open(view.url)
    if demo:
        w.feeding.clear()
        threading.Thread(target=demo_feed, args=(w, a.gap), daemon=True).start()
    w.run()
    if port:
        time.sleep(0.6)  # 화면이 '감시 꺼짐'을 받아 갈 틈


if __name__ == "__main__":
    main()
