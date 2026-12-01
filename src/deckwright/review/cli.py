#!/usr/bin/env python3
"""Comment-driven review of Word, PowerPoint and Excel files.

Commands:
  find         List recently changed Office files under the working folder.
  scan         List review comments and replies; filter on the trigger mention.
  inspect      Show the text, hidden or grey state and comments of a slide, page or sheet.
  anchor-hash  Hash the text a comment points at, to detect later edits by a person.
  apply        Small edit in place, or major edit as a revised copy (hidden slide, grey text).
  reply        Reply in the comment thread and keep the original comment.
  progress     Post or pulse a progress reply in the thread.
  open         Open a file in Office and go to a slide, page, search hit or cell.
  watch        Wait for a save that brings a new comment with the trigger mention.

The default trigger mentions are @bot and @deckwright; replies start "[deckwright]:".
Change them with --bot-name / --trigger, or the environment variables
DECKWRIGHT_BOT_NAME and DECKWRIGHT_TRIGGERS (comma-separated, without "@").

Windows, Microsoft Office and pywin32 are needed for live (open) documents and for
Word and Excel replies. Closed .pptx, .docx and .xlsx files can be scanned and edited
without them.
"""

from __future__ import annotations

import argparse
import copy
import difflib
import hashlib
import json
import os
import re
import sys
import threading
import time
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape as _xml_escape

# Extensions supported
WORD_EXTS = {".docx", ".doc", ".docm"}
PPT_EXTS = {".pptx", ".ppt", ".pptm"}
EXCEL_EXTS = {".xlsx", ".xlsm", ".xls"}
SUPPORTED_EXTS = WORD_EXTS | PPT_EXTS | EXCEL_EXTS

_CLAIMS_LOCK = threading.Lock()
# Progress reply: "[name]: [<spinner> 12s] stage" (an hourglass before the bracket also counts).
_ELAPSED = r"\[\S{1,2} \d+(?:m \d{2})?s\]"
_LEGACY_DONE = ("updated:", "done:", "need input:", "kept:", "partly:", "relocated:", "\u2705")
_HOURGLASS = "\u23f3"

DEFAULT_BOT_NAME = "deckwright"
BOT_NAME = DEFAULT_BOT_NAME
TRIGGERS: tuple[str, ...] = ("bot", DEFAULT_BOT_NAME)
_PROGRESS_PREFIX = ""


def configure(bot_name: str | None = None, triggers: str | None = None) -> None:
    """Set the bot's reply name and the mentions that call it.

    Order of precedence: argument, environment variable, default. The default
    triggers are "bot" and the bot name.
    """
    global BOT_NAME, TRIGGERS, _PROGRESS_PREFIX, _TRIGGER_RE, _PROGRESS_RE, _PROGRESS_STRIP_RE
    BOT_NAME = (bot_name or os.environ.get("DECKWRIGHT_BOT_NAME") or DEFAULT_BOT_NAME).strip()
    raw = triggers or os.environ.get("DECKWRIGHT_TRIGGERS") or f"bot,{BOT_NAME}"
    names = [t.strip().lstrip("@") for t in raw.split(",")]
    TRIGGERS = tuple(dict.fromkeys(t for t in names if t))
    if not TRIGGERS:
        raise ValueError("At least one trigger name is needed.")
    _PROGRESS_PREFIX = f"[{BOT_NAME}]:"
    prefix = re.escape(_PROGRESS_PREFIX)
    alternatives = "|".join(re.escape(t) for t in TRIGGERS)
    _TRIGGER_RE = re.compile(rf"(?<![\w.@-])@(?:{alternatives})(?![\w-])", re.IGNORECASE)
    _PROGRESS_RE = re.compile(rf"^\s*{prefix}\s*(?:{_HOURGLASS}\s*)?{_ELAPSED}", re.IGNORECASE)
    _PROGRESS_STRIP_RE = re.compile(
        rf"\n?{prefix}\s*(?:{_HOURGLASS}\s*)?{_ELAPSED}[^\n]*|\n?{prefix}\s*{_HOURGLASS}[^\n]*",
        re.IGNORECASE)


configure()


def _claims_file() -> Path:
    """Where comment claims live: $DECKWRIGHT_STATE_DIR, else ~/.deckwright."""
    base = os.environ.get("DECKWRIGHT_STATE_DIR")
    return (Path(base) if base else Path.home() / ".deckwright") / "comment_claims.json"


def _display_path(path: Path) -> str:
    """The path relative to the working folder when it is inside it."""
    cwd = Path.cwd()
    return str(path.relative_to(cwd) if path.is_relative_to(cwd) else path)


def _win32com() -> Any:
    """The win32com.client module, or None where pywin32 is not installed."""
    try:
        import win32com.client
    except ImportError:
        return None
    return win32com.client


def has_trigger(text: str | None) -> bool:
    """True when text mentions the bot (@bot or @<bot name> by default), in any letter case."""
    return bool(_TRIGGER_RE.search(text or ""))


def _is_bot_reply(text: str, author: str = "") -> bool:
    """True when a reply was written by the bot (any status or final reply)."""
    return ((text or "").lstrip().lower().startswith(f"[{BOT_NAME.lower()}]")
            or author.strip().lower() == BOT_NAME.lower())


def _make_stable_comment_id(
    fmt: str,
    location: str,
    author: str,
    date_str: str,
    body_text: str,
    native_id: str = "",
) -> str:
    """Return a position-independent identifier safe for concurrent multi-editor documents."""
    if native_id:
        return native_id
    payload = f"{fmt}|{location}|{author.strip()}|{date_str.strip()}|{body_text.strip()}"
    return f"{fmt}:{hashlib.sha1(payload.encode('utf-8', errors='replace')).hexdigest()[:12]}"


def _is_bot_progress_reply(text: str, author: str = "") -> bool:
    """Return True when a reply is the bot's in-progress indicator."""
    stripped = (text or "").lstrip()
    if _PROGRESS_RE.match(stripped) or stripped.startswith(_HOURGLASS):
        return True
    if _HOURGLASS in stripped and _is_bot_reply(stripped, author):
        return True
    return False


def _classify_comment_status(
    path: Path,
    cmt_id: int,
    replies: list[dict[str, str]],
    stable_id: str = "",
) -> str:
    """Classify a comment thread as ADDRESSED, IN_PROGRESS, or PENDING."""
    # Walk the thread in order; the latest event wins.
    # - The bot's progress reply -> IN_PROGRESS; the bot's final reply -> ADDRESSED.
    # - A human reply with a trigger, or ANY human reply after the bot has replied, re-opens it (PENDING).
    state = "PENDING"
    bot_seen = False
    for rep in replies:
        text = rep.get("text") or ""
        author = rep.get("author") or ""
        low = text.lstrip().lower()
        if _is_bot_progress_reply(text, author):
            state, bot_seen = "IN_PROGRESS", True
        elif _is_bot_reply(text, author):
            state, bot_seen = "ADDRESSED", True
        elif has_trigger(text) or bot_seen:
            state = "PENDING"
        elif low.startswith(_LEGACY_DONE):
            state = "ADDRESSED"

    if state == "ADDRESSED":
        return state
    if state == "IN_PROGRESS" or CommentClaimManager.is_in_progress(path, cmt_id, stable_id=stable_id):
        return "IN_PROGRESS"
    return "PENDING"


class CommentClaimManager:
    """Tracks comments currently being addressed by active workers to prevent duplicate triggers."""

    @classmethod
    def _keys(cls, file_path: str | Path, comment_id: int | str, stable_id: str = "") -> list[str]:
        resolved = str(Path(file_path).resolve())
        keys = [f"{resolved}#{comment_id}"]
        if stable_id:
            keys.insert(0, f"{resolved}#{stable_id}")
        return keys

    @classmethod
    def _load(cls) -> dict[str, Any]:
        claims = _claims_file()
        if not claims.exists():
            return {}
        try:
            with open(claims, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}

    @classmethod
    def _save(cls, data: dict[str, Any]) -> None:
        claims = _claims_file()
        try:
            claims.parent.mkdir(parents=True, exist_ok=True)
            with open(claims, "w", encoding="utf-8") as f:
                json.dump(data, f, indent=2)
        except Exception:
            print(f"Warning: could not save comment claims to {claims}", file=sys.stderr)

    @classmethod
    def is_in_progress(
        cls,
        file_path: str | Path,
        comment_id: int | str,
        lease_seconds: float = 300.0,
        stable_id: str = "",
    ) -> bool:
        with _CLAIMS_LOCK:
            data = cls._load()
            for key in cls._keys(file_path, comment_id, stable_id):
                claim = data.get(key)
                if claim and (time.time() - claim.get("claimed_at", 0)) < lease_seconds:
                    return True
            return False

    @classmethod
    def claim(
        cls,
        file_path: str | Path,
        comment_id: int | str,
        worker: str = "agent",
        stable_id: str = "",
    ) -> None:
        with _CLAIMS_LOCK:
            data = cls._load()
            now = time.time()
            for key in cls._keys(file_path, comment_id, stable_id):
                data[key] = {
                    "claimed_at": now,
                    "worker": worker,
                    "file": str(file_path),
                    "comment_id": comment_id,
                    "stable_id": stable_id,
                }
            cls._save(data)

    @classmethod
    def release(
        cls,
        file_path: str | Path,
        comment_id: int | str,
        stable_id: str = "",
    ) -> None:
        with _CLAIMS_LOCK:
            data = cls._load()
            changed = False
            for key in cls._keys(file_path, comment_id, stable_id):
                if key in data:
                    del data[key]
                    changed = True
            if changed:
                cls._save(data)


def _normalize_path(file_path: str | Path) -> Path:
    p = Path(file_path)
    p = p.resolve()   # relative paths are relative to the working folder
    if not p.exists():
        raise FileNotFoundError(f"File not found: {p}")
    if p.suffix.lower() not in SUPPORTED_EXTS:
        raise ValueError(f"Unsupported file extension: {p.suffix}")
    return p


def _switch_to_default_desktop() -> None:
    try:
        import ctypes
        import win32con
        import win32service

        hdesk = win32service.OpenDesktop("default", 0, False, win32con.GENERIC_ALL)
        ctypes.windll.user32.SetThreadDesktop(int(hdesk))
    except Exception:
        pass


def _is_same_file_or_url(office_name: str, office_fullname: str, local_path: Path) -> bool:
    try:
        if os.path.samefile(office_fullname, local_path):
            return True
    except Exception:
        pass
    try:
        target_name = local_path.name.lower()
        if office_name and office_name.lower() == target_name:
            return True
        if office_fullname and (target_name in office_fullname.lower() or local_path.stem.lower() in office_fullname.lower()):
            return True
    except Exception:
        pass
    return False


_COM_LOCK = threading.RLock()
_COM_BUSY_CODES = {-2147418111, -2147417846}  # RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER


def _com_retry(fn, attempts: int = 8, delay: float = 0.25):
    """Run a COM call, retrying transiently on RPC_E_CALL_REJECTED / RETRYLATER."""
    for idx in range(attempts):
        try:
            return fn()
        except Exception as exc:
            hres = getattr(exc, "hresult", None)
            if hres is None and getattr(exc, "args", None):
                hres = exc.args[0] if isinstance(exc.args[0], int) else None
            if hres in _COM_BUSY_CODES and idx + 1 < attempts:
                time.sleep(delay * (idx + 1))
                continue
            raise


def _is_in_rot(path: Path) -> bool:
    """Return True if a document with this filename is registered in the Running Object Table."""
    _switch_to_default_desktop()
    try:
        import pythoncom

        target = path.name.lower()
        ctx = pythoncom.CreateBindCtx(0)
        for moniker in pythoncom.GetRunningObjectTable():
            try:
                disp = moniker.GetDisplayName(ctx, None)
            except Exception:
                continue
            leaf = disp.replace("%20", " ").replace("\\", "/").rsplit("/", 1)[-1].lower()
            if leaf == target:
                return True
    except Exception:
        pass
    return False


def _acquire_office_item(
    app_name: str,
    col_name: str,
    path: Path,
    *,
    ppt_headless: bool = False,
) -> tuple[Any, Any, bool]:
    """Attach to an already-open Office document/presentation/workbook, or open in a private headless instance.

    Never opens a duplicate copy inside an already-running visible Office window, and never
    launches a hidden instance when the file is already present in the Running Object Table.
    """
    _switch_to_default_desktop()
    client = _win32com()
    if client is None:
        raise RuntimeError(
            "This operation needs Windows, Microsoft Office and pywin32 (pip install \"deckwright[render]\").")

    try:
        active_app = client.GetActiveObject(app_name)
        items = _com_retry(lambda: list(getattr(active_app, col_name)))
        for item in items:
            try:
                name = _com_retry(lambda it=item: getattr(it, "Name", ""))
                fullname = _com_retry(lambda it=item: getattr(it, "FullName", ""))
                if _is_same_file_or_url(name, fullname, path):
                    return active_app, item, True
            except Exception:
                continue
    except Exception:
        pass

    if _is_in_rot(path):
        raise RuntimeError(
            f"'{path.name}' is open in Office but busy or blocked by a dialog; refusing to open a duplicate window."
        )

    app = client.DispatchEx(app_name)
    if app_name in ("Word.Application", "Excel.Application"):
        try:
            app.Visible = False
            app.DisplayAlerts = 0
        except Exception:
            pass
    str_path = str(path)
    if app_name == "Word.Application":
        item = app.Documents.Open(str_path)
    elif app_name == "Excel.Application":
        item = app.Workbooks.Open(str_path)
    elif ppt_headless:
        item = app.Presentations.Open(str_path, False, False, False)
    else:
        item = app.Presentations.Open(str_path)
    return app, item, False


def open_and_seek(
    file_path: str | Path,
    slide: int | None = None,
    page: int | None = None,
    search: str | None = None,
    sheet: str | None = None,
    cell: str | None = None,
) -> str:
    _switch_to_default_desktop()
    path = _normalize_path(file_path)
    ext = path.suffix.lower()
    str_path = str(path)

    if ext in PPT_EXTS:
        import win32com.client
        app = None
        try:
            app = win32com.client.GetActiveObject("PowerPoint.Application")
        except Exception:
            os.startfile(str_path)
            time.sleep(2.0)
            try:
                app = win32com.client.GetActiveObject("PowerPoint.Application")
            except Exception:
                return f"Opened PowerPoint presentation '{path.name}' via system shell."

        app.Visible = True

        # Check if presentation is already open
        pres = None
        for p in app.Presentations:
            try:
                if _is_same_file_or_url(getattr(p, "Name", ""), getattr(p, "FullName", ""), path):
                    pres = p
                    break
            except Exception:
                continue

        if pres is None:
            pres = app.Presentations.Open(str_path)

        app.Activate()
        try:
            pres.Windows(1).Activate()
        except Exception:
            pass

        target_slide = slide or 1
        total_slides = pres.Slides.Count
        if target_slide > total_slides:
            target_slide = total_slides
        elif target_slide < 1:
            target_slide = 1

        try:
            pres.Windows(1).View.GotoSlide(target_slide)
        except Exception:
            pass
        return f"Opened PowerPoint presentation '{path.name}' at Slide {target_slide}/{total_slides}"

    elif ext in WORD_EXTS:
        import win32com.client
        app = None
        try:
            app = win32com.client.GetActiveObject("Word.Application")
        except Exception:
            os.startfile(str_path)
            time.sleep(2.0)
            try:
                app = win32com.client.GetActiveObject("Word.Application")
            except Exception:
                return f"Opened Word document '{path.name}' via system shell."

        app.Visible = True

        # Check if doc is already open
        doc = None
        for d in app.Documents:
            try:
                if _is_same_file_or_url(getattr(d, "Name", ""), getattr(d, "FullName", ""), path):
                    doc = d
                    break
            except Exception:
                continue

        if doc is None:
            doc = app.Documents.Open(str_path)

        app.Activate()
        doc.Activate()

        seek_desc = "beginning"
        if page is not None and page > 0:
            # wdGoToPage = 1, wdGoToAbsolute = 1
            app.Selection.GoTo(1, 1, page)
            seek_desc = f"Page {page}"

        if search:
            find = app.Selection.Find
            find.ClearFormatting()
            found = find.Execute(search, Forward=True)
            if found:
                seek_desc = f"Search match '{search}'"
            else:
                seek_desc = f"Search term '{search}' not found (at {seek_desc})"

        return f"Opened Word document '{path.name}' at {seek_desc}"

    elif ext in EXCEL_EXTS:
        import win32com.client
        app = None
        try:
            app = win32com.client.GetActiveObject("Excel.Application")
        except Exception:
            os.startfile(str_path)
            time.sleep(2.0)
            try:
                app = win32com.client.GetActiveObject("Excel.Application")
            except Exception:
                return f"Opened Excel workbook '{path.name}' via system shell."

        app.Visible = True

        wb = None
        for w in app.Workbooks:
            try:
                if _is_same_file_or_url(getattr(w, "Name", ""), getattr(w, "FullName", ""), path):
                    wb = w
                    break
            except Exception:
                continue

        if wb is None:
            wb = app.Workbooks.Open(str_path)

        try:
            app.Activate()
        except Exception:
            pass
        wb.Activate()

        ws = None
        if sheet:
            try:
                ws = wb.Sheets(sheet)
                ws.Activate()
            except Exception:
                ws = wb.ActiveSheet
        else:
            ws = wb.ActiveSheet

        target_cell = cell or "A1"
        try:
            app.Goto(ws.Range(target_cell), True)  # Scroll=True
            return f"Opened Excel workbook '{path.name}' at Sheet '{ws.Name}', Cell {target_cell}"
        except Exception:
            return f"Opened Excel workbook '{path.name}' at Sheet '{ws.Name}'"

    raise ValueError(f"Unsupported format: {ext}")


def scan_comments_word(path: Path) -> list[dict[str, Any]]:
    with _COM_LOCK:
        app, doc, was_open = _acquire_office_item("Word.Application", "Documents", path)
        return _scan_word_doc(app, doc, path, was_open)


def _scan_word_doc(app: Any, doc: Any, path: Path, was_open: bool) -> list[dict[str, Any]]:

    comments: list[dict[str, Any]] = []
    try:
        total = doc.Comments.Count
        for i in range(1, total + 1):
            c = doc.Comments(i)
            # Skip replies appearing in top-level Comments collection
            try:
                if hasattr(c, "Ancestor") and c.Ancestor is not None:
                    continue
            except Exception:
                pass

            cmt_id = i
            author = str(c.Author or "").strip()
            date_str = str(c.Date) if hasattr(c, "Date") else ""
            body_text = str(c.Range.Text or "").strip()

            scope_text = ""
            page_num = 1
            try:
                scope_text = str(c.Scope.Text or "").strip()
                # wdActiveEndPageNumber = 3
                page_num = int(c.Scope.Information(3))
            except Exception:
                pass

            replies = []
            if hasattr(c, "Replies"):
                try:
                    for r_idx in range(1, c.Replies.Count + 1):
                        r = c.Replies(r_idx)
                        r_text = str(r.Range.Text or "").strip()
                        r_author = str(r.Author or "").strip()
                        replies.append({"author": r_author, "text": r_text})
                except Exception:
                    pass

            stable_id = _make_stable_comment_id("word", f"Page {page_num}", author, date_str, body_text)
            status = _classify_comment_status(path, cmt_id, replies, stable_id=stable_id)

            mentioned = has_trigger(body_text) or any(has_trigger(r["text"]) for r in replies)

            comments.append({
                "id": cmt_id,
                "stable_id": stable_id,
                "file": _display_path(path),
                "type": "word",
                "location": f"Page {page_num}",
                "page": page_num,
                "scope": scope_text[:120] + ("..." if len(scope_text) > 120 else ""),
                "author": author,
                "date": date_str,
                "text": body_text,
                "replies": replies,
                "status": status,
                "has_trigger": mentioned,
            })
    finally:
        if not was_open and doc is not None:
            try:
                doc.Close(False)
            except Exception:
                pass
        if not was_open and app is not None:
            try:
                app.Quit()
            except Exception:
                pass

    return comments


def _read_bytes_shared(path: Path) -> bytes | None:
    """Read file bytes with FILE_SHARE_READ|WRITE|DELETE so open Office files never block."""
    str_path = str(path)
    try:
        import win32con
        import win32file

        h = win32file.CreateFile(
            str_path,
            win32con.GENERIC_READ,
            win32con.FILE_SHARE_READ | win32con.FILE_SHARE_WRITE | win32con.FILE_SHARE_DELETE,
            None,
            win32con.OPEN_EXISTING,
            0,
            None,
        )
        try:
            chunks: list[bytes] = []
            while True:
                err, data = win32file.ReadFile(h, 4 * 1024 * 1024)
                if not data:
                    break
                chunks.append(data)
            return b"".join(chunks)
        finally:
            win32file.CloseHandle(h)
    except Exception:
        try:
            return path.read_bytes()
        except Exception:
            return None


def scan_comments_docx_openxml(path: Path) -> list[dict[str, Any]] | None:
    """Extract Word comments and threaded replies directly from .docx OpenXML without touching Word COM."""
    import io
    import xml.etree.ElementTree as ET
    import zipfile

    raw = _read_bytes_shared(path)
    if raw is None:
        return None
    try:
        with zipfile.ZipFile(io.BytesIO(raw)) as z:
            names = set(z.namelist())
            if "word/comments.xml" not in names:
                return []

            ext_map: dict[str, tuple[str, str]] = {}
            if "word/commentsExtended.xml" in names:
                ext_root = ET.fromstring(z.read("word/commentsExtended.xml"))
                for el in ext_root.iter():
                    if el.tag.endswith("commentEx"):
                        pid = next((v for k, v in el.attrib.items() if k.endswith("paraId")), "")
                        parent = next((v for k, v in el.attrib.items() if k.endswith("paraIdParent")), "")
                        done = next((v for k, v in el.attrib.items() if k.endswith("done")), "0")
                        if pid:
                            ext_map[pid] = (parent, done)

            entries: list[dict[str, Any]] = []
            by_para: dict[str, dict[str, Any]] = {}
            cmt_root = ET.fromstring(z.read("word/comments.xml"))
            for cm in cmt_root.iter():
                if not (cm.tag.endswith("}comment") or cm.tag == "comment"):
                    continue
                cid = next((v for k, v in cm.attrib.items() if k.endswith("id")), "")
                author = next((v for k, v in cm.attrib.items() if k.endswith("author")), "").strip()
                date_str = next((v for k, v in cm.attrib.items() if k.endswith("date")), "").strip()
                para_id = ""
                for p in cm.iter():
                    if p.tag.endswith("}p") or p.tag == "p":
                        para_id = next((v for k, v in p.attrib.items() if k.endswith("paraId")), "")
                        if para_id:
                            break
                texts = [t.text for t in cm.iter() if (t.tag.endswith("}t") or t.tag == "t") and t.text]
                body_text = "".join(texts).strip()
                parent_para, done_flag = ext_map.get(para_id, ("", "0"))
                item = {
                    "cid": cid,
                    "para_id": para_id,
                    "parent_para": parent_para,
                    "done": done_flag == "1",
                    "author": author,
                    "date": date_str,
                    "text": body_text,
                    "replies": [],
                }
                entries.append(item)
                if para_id:
                    by_para[para_id] = item

            top_levels: list[dict[str, Any]] = []
            for item in entries:
                parent_para = item["parent_para"]
                if parent_para and parent_para in by_para:
                    by_para[parent_para]["replies"].append({"author": item["author"], "text": item["text"]})
                else:
                    top_levels.append(item)

            comments: list[dict[str, Any]] = []
            for idx, item in enumerate(top_levels, 1):
                replies = item["replies"]
                stable_id = _make_stable_comment_id(
                    "word_xml", "", item["author"], item["date"], item["text"], native_id=item["para_id"]
                )
                status = "ADDRESSED" if item["done"] else _classify_comment_status(
                    path, idx, replies, stable_id=stable_id
                )
                mentioned = has_trigger(item["text"]) or any(
                    has_trigger(r["text"]) for r in replies
                )
                comments.append({
                    "id": idx,
                    "stable_id": stable_id,
                    "file": _display_path(path),
                    "type": "word",
                    "location": "Document",
                    "page": 1,
                    "scope": "",
                    "author": item["author"],
                    "date": item["date"],
                    "text": item["text"],
                    "replies": replies,
                    "status": status,
                    "has_trigger": mentioned,
                })
            return comments
    except Exception:
        return None


def scan_comments_xlsx_openxml(path: Path) -> list[dict[str, Any]] | None:
    """Extract Excel threaded and legacy comments from .xlsx OpenXML without touching Excel COM."""
    import io
    import xml.etree.ElementTree as ET
    import zipfile

    raw = _read_bytes_shared(path)
    if raw is None:
        return None
    try:
        with zipfile.ZipFile(io.BytesIO(raw)) as z:
            names = sorted(z.namelist())
            persons: dict[str, str] = {}
            for p_file in [n for n in names if n.startswith("xl/persons/") and n.endswith(".xml")]:
                p_root = ET.fromstring(z.read(p_file))
                for el in p_root.iter():
                    if el.tag.endswith("person"):
                        persons[el.attrib.get("id", "")] = el.attrib.get("displayName", "")

            comments: list[dict[str, Any]] = []
            cmt_counter = 0

            # Threaded comments (modern Excel)
            for tc_file in [n for n in names if n.startswith("xl/threadedComments/") and n.endswith(".xml")]:
                tc_root = ET.fromstring(z.read(tc_file))
                raw_items: list[dict[str, Any]] = []
                by_id: dict[str, dict[str, Any]] = {}
                for el in tc_root.iter():
                    if el.tag.endswith("threadedComment"):
                        tid = el.attrib.get("id", "")
                        pid = el.attrib.get("parentId", "")
                        ref = el.attrib.get("ref", "")
                        dt = el.attrib.get("dT", "")
                        done = el.attrib.get("done", "0") == "1"
                        author = persons.get(el.attrib.get("personId", ""), "")
                        texts = [t.text for t in el.iter() if t.tag.endswith("text") and t.text]
                        body_text = "".join(texts).strip()
                        item = {
                            "tid": tid, "pid": pid, "ref": ref, "dt": dt, "done": done,
                            "author": author, "text": body_text, "replies": [],
                        }
                        raw_items.append(item)
                        if tid:
                            by_id[tid] = item
                for item in raw_items:
                    if item["pid"] and item["pid"] in by_id:
                        by_id[item["pid"]]["replies"].append({"author": item["author"], "text": item["text"]})
                    else:
                        cmt_counter += 1
                        stable_id = _make_stable_comment_id(
                            "excel_xml", item["ref"], item["author"], item["dt"], item["text"], native_id=item["tid"]
                        )
                        status = "ADDRESSED" if item["done"] else _classify_comment_status(
                            path, cmt_counter, item["replies"], stable_id=stable_id
                        )
                        mentioned = has_trigger(item["text"]) or any(
                            has_trigger(r["text"]) for r in item["replies"]
                        )
                        comments.append({
                            "id": cmt_counter,
                            "stable_id": stable_id,
                            "file": _display_path(path),
                            "type": "excel",
                            "location": f"Cell {item['ref']}",
                            "sheet": "",
                            "cell": item["ref"],
                            "author": item["author"],
                            "date": item["dt"],
                            "text": item["text"],
                            "replies": item["replies"],
                            "status": status,
                            "has_trigger": mentioned,
                        })

            # Legacy notes (xl/comments*.xml)
            for c_file in [n for n in names if n.startswith("xl/comments") and n.endswith(".xml")]:
                c_root = ET.fromstring(z.read(c_file))
                authors_list = [
                    (el.text or "").strip()
                    for el in c_root.iter()
                    if el.tag.endswith("author")
                ]
                for el in c_root.iter():
                    if el.tag.endswith("comment"):
                        cmt_counter += 1
                        ref = el.attrib.get("ref", "")
                        a_idx = el.attrib.get("authorId", "")
                        author = authors_list[int(a_idx)] if a_idx.isdigit() and int(a_idx) < len(authors_list) else ""
                        texts = [t.text for t in el.iter() if (t.tag.endswith("}t") or t.tag == "t") and t.text]
                        body_text = "".join(texts).strip()
                        inline_replies = [
                            {"author": BOT_NAME, "text": ln.strip()}
                            for ln in body_text.splitlines()
                            if _PROGRESS_PREFIX.lower() in ln.lower()
                        ]
                        stable_id = _make_stable_comment_id("excel_legacy_xml", ref, author, "", body_text)
                        status = _classify_comment_status(path, cmt_counter, inline_replies, stable_id=stable_id)
                        mentioned = has_trigger(body_text)
                        comments.append({
                            "id": cmt_counter,
                            "stable_id": stable_id,
                            "file": _display_path(path),
                            "type": "excel_legacy",
                            "location": f"Cell {ref}",
                            "sheet": "",
                            "cell": ref,
                            "author": author,
                            "date": "",
                            "text": body_text,
                            "replies": inline_replies,
                            "status": status,
                            "has_trigger": mentioned,
                        })
            return comments
    except Exception:
        return None


def load_pptx_safe(path: str | Path):
    """Load a PPTX Presentation safely even when locked by Office with FILE_SHARE_DELETE."""
    import io
    import pptx

    data = _read_bytes_shared(Path(path))
    if data is not None:
        return pptx.Presentation(io.BytesIO(data))
    return pptx.Presentation(str(path))


def scan_comments_pptx_openxml(path: Path) -> list[dict[str, Any]] | None:
    """Extract modern and legacy comments directly from PPTX package via OpenXML."""
    import io
    import xml.etree.ElementTree as ET
    import zipfile

    raw = _read_bytes_shared(path)
    if raw is None:
        return None
    source = io.BytesIO(raw)

    try:
        with zipfile.ZipFile(source) as z:
            slide_map: dict[str, int] = {}
            if "ppt/presentation.xml" in z.namelist():
                root = ET.fromstring(z.read("ppt/presentation.xml"))
                ns = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main"}
                for idx, sldId in enumerate(root.findall(".//p:sldId", ns), 1):
                    slide_map[sldId.attrib.get("id", "")] = idx

            authors: dict[str, str] = {}
            if "ppt/authors.xml" in z.namelist():
                root = ET.fromstring(z.read("ppt/authors.xml"))
                for el in root.iter():
                    if el.tag.endswith("author"):
                        authors[el.attrib.get("id", "")] = el.attrib.get("name", "")
            if "ppt/commentAuthors.xml" in z.namelist():
                root = ET.fromstring(z.read("ppt/commentAuthors.xml"))
                for el in root.iter():
                    if el.tag.endswith("cmAuthor"):
                        authors[el.attrib.get("id", "")] = el.attrib.get("name", "")

            comments: list[dict[str, Any]] = []
            cmt_counter = 0

            # Modern comments (Office 365)
            for name in sorted(z.namelist()):
                if name.startswith("ppt/comments/modernComment_") and name.endswith(".xml"):
                    root = ET.fromstring(z.read(name))
                    for cm in root.iter():
                        if cm.tag.endswith("cm") and not cm.tag.endswith("cmLst"):
                            cmt_counter += 1
                            auth_id = cm.attrib.get("authorId", "")
                            created = cm.attrib.get("created", "")
                            author = authors.get(auth_id, "Author")

                            slide_idx = 1
                            for sldMk in cm.iter():
                                if sldMk.tag.endswith("sldMk"):
                                    sld_id = sldMk.attrib.get("sldId")
                                    if sld_id and sld_id in slide_map:
                                        slide_idx = slide_map[sld_id]
                                        break

                            texts = [t.text for t in cm.iter() if t.tag.endswith("t") and t.text]
                            body_text = " ".join(texts).strip()

                            replies = []
                            for rep in cm.iter():
                                if rep.tag.endswith("reply"):
                                    r_auth = authors.get(rep.attrib.get("authorId", ""), "Author")
                                    r_texts = [t.text for t in rep.iter() if t.tag.endswith("t") and t.text]
                                    replies.append({"author": r_auth, "text": " ".join(r_texts).strip()})

                            cm_native_id = cm.attrib.get("id", "")
                            stable_id = _make_stable_comment_id(
                                "pptx", f"Slide {slide_idx}", author, created, body_text, native_id=cm_native_id
                            )
                            status = _classify_comment_status(path, cmt_counter, replies, stable_id=stable_id)

                            mentioned = has_trigger(body_text) or any(has_trigger(r["text"]) for r in replies)

                            comments.append({
                                "id": cmt_counter,
                                "stable_id": stable_id,
                                "slide_idx": slide_idx,
                                "file": _display_path(path),
                                "type": "pptx",
                                "location": f"Slide {slide_idx}",
                                "author": author,
                                "date": created,
                                "text": body_text,
                                "replies": replies,
                                "status": status,
                                "has_trigger": mentioned,
                            })

            # Classic / legacy comments (ppt/comments/comment*.xml)
            for name in sorted(z.namelist()):
                if name.startswith("ppt/comments/comment") and not name.startswith("ppt/comments/commentAuthors") and name.endswith(".xml"):
                    root = ET.fromstring(z.read(name))
                    for cm in root.iter():
                        if cm.tag.endswith("cm") and not cm.tag.endswith("cmLst"):
                            cmt_counter += 1
                            auth_id = cm.attrib.get("authorId", "")
                            author = authors.get(auth_id, "Author")
                            created = cm.attrib.get("dt", "")
                            sld_num_str = "".join(filter(str.isdigit, Path(name).stem))
                            sld_idx = int(sld_num_str) if sld_num_str else 1
                            texts = [t.text for t in cm.iter() if t.tag.endswith("text") and t.text]
                            body_text = " ".join(texts).strip()
                            stable_id = _make_stable_comment_id("pptx_legacy", f"Slide {sld_idx}", author, created, body_text)
                            status = _classify_comment_status(path, cmt_counter, [], stable_id=stable_id)
                            mentioned = has_trigger(body_text)
                            comments.append({
                                "id": cmt_counter,
                                "stable_id": stable_id,
                                "slide_idx": sld_idx,
                                "file": _display_path(path),
                                "type": "pptx_legacy",
                                "location": f"Slide {sld_idx}",
                                "author": author,
                                "date": created,
                                "text": body_text,
                                "replies": [],
                                "status": status,
                                "has_trigger": mentioned,
                            })

            return comments
    except Exception:
        return None


def scan_comments_pptx(path: Path) -> list[dict[str, Any]]:
    # 1. Try pure OpenXML parsing first (fast, reliable, handles Office 365 modern comments & locks)
    xml_comments = scan_comments_pptx_openxml(path)
    if xml_comments is not None:
        return xml_comments

    with _COM_LOCK:
        app, pres, was_open = _acquire_office_item(
            "PowerPoint.Application", "Presentations", path, ppt_headless=True
        )
        return _scan_pptx_pres(app, pres, path, was_open)


def _scan_pptx_pres(app: Any, pres: Any, path: Path, was_open: bool) -> list[dict[str, Any]]:

    comments: list[dict[str, Any]] = []
    cmt_counter = 0
    try:
        for slide in pres.Slides:
            slide_idx = int(slide.SlideIndex)
            for c in slide.Comments:
                cmt_counter += 1
                author = str(c.Author or "").strip()
                date_str = str(c.DateTime) if hasattr(c, "DateTime") else ""
                body_text = str(c.Text or "").strip()

                replies = []
                if hasattr(c, "Replies"):
                    try:
                        for r_idx in range(1, c.Replies.Count + 1):
                            r = c.Replies(r_idx)
                            r_text = str(r.Text or "").strip()
                            r_author = str(r.Author or "").strip()
                            replies.append({"author": r_author, "text": r_text})
                    except Exception:
                        pass

                stable_id = _make_stable_comment_id("pptx", f"Slide {slide_idx}", author, date_str, body_text)
                status = _classify_comment_status(path, cmt_counter, replies, stable_id=stable_id)

                mentioned = has_trigger(body_text) or any(has_trigger(r["text"]) for r in replies)

                comments.append({
                    "id": cmt_counter,
                    "stable_id": stable_id,
                    "slide_idx": slide_idx,
                    "file": _display_path(path),
                    "type": "pptx",
                    "location": f"Slide {slide_idx}",
                    "author": author,
                    "date": date_str,
                    "text": body_text,
                    "replies": replies,
                    "status": status,
                    "has_trigger": mentioned,
                })
    finally:
        if not was_open and pres is not None:
            try:
                pres.Close()
            except Exception:
                pass
        if not was_open and app is not None:
            try:
                app.Quit()
            except Exception:
                pass

    return comments


def _scan_excel_wb(wb: Any, path: Path) -> list[dict[str, Any]]:
    """Extract threaded and legacy comments from an already-open Excel Workbook."""
    comments: list[dict[str, Any]] = []
    cmt_counter = 0
    for ws in wb.Sheets:
        sheet_name = ws.Name

        # Check modern threaded comments
        if hasattr(ws, "CommentsThreaded"):
            try:
                for c in ws.CommentsThreaded:
                    cmt_counter += 1
                    cell_addr = c.Parent.Address
                    author = str(c.Author.Name if hasattr(c.Author, "Name") else c.Author).strip()
                    date_str = str(c.Date) if hasattr(c, "Date") else ""
                    body_text = str(c.Text() if callable(getattr(c, "Text", None)) else getattr(c, "Text", "")).strip()

                    replies = []
                    if hasattr(c, "Replies"):
                        try:
                            for r in c.Replies:
                                r_text = str(r.Text() if callable(getattr(r, "Text", None)) else getattr(r, "Text", "")).strip()
                                r_author = str(r.Author.Name if hasattr(r.Author, "Name") else r.Author).strip()
                                replies.append({"author": r_author, "text": r_text})
                        except Exception:
                            pass

                    stable_id = _make_stable_comment_id(
                        "excel", f"Sheet '{sheet_name}', Cell {cell_addr}", author, date_str, body_text
                    )
                    status = _classify_comment_status(path, cmt_counter, replies, stable_id=stable_id)

                    mentioned = has_trigger(body_text) or any(has_trigger(r["text"]) for r in replies)

                    comments.append({
                        "id": cmt_counter,
                        "stable_id": stable_id,
                        "file": _display_path(path),
                        "type": "excel",
                        "location": f"Sheet '{sheet_name}', Cell {cell_addr}",
                        "sheet": sheet_name,
                        "cell": cell_addr,
                        "author": author,
                        "date": date_str,
                        "text": body_text,
                        "replies": replies,
                        "status": status,
                        "has_trigger": mentioned,
                    })
            except Exception:
                pass

        # Check legacy comments
        if hasattr(ws, "Comments"):
            try:
                for c in ws.Comments:
                    cmt_counter += 1
                    cell_addr = c.Parent.Address
                    author = str(c.Author or "").strip()
                    body_text = str(c.Text() if callable(getattr(c, "Text", None)) else getattr(c, "Text", "")).strip()
                    mentioned = has_trigger(body_text)
                    stable_id = _make_stable_comment_id(
                        "excel_legacy", f"Sheet '{sheet_name}', Cell {cell_addr}", author, "", body_text
                    )
                    # Check inline bot reply markers inside legacy note text
                    inline_replies = [{"author": BOT_NAME, "text": line.strip()} for line in body_text.splitlines()
                                      if _PROGRESS_PREFIX.lower() in line.lower()]
                    status = _classify_comment_status(path, cmt_counter, inline_replies, stable_id=stable_id)

                    comments.append({
                        "id": cmt_counter,
                        "stable_id": stable_id,
                        "file": _display_path(path),
                        "type": "excel_legacy",
                        "location": f"Sheet '{sheet_name}', Cell {cell_addr}",
                        "sheet": sheet_name,
                        "cell": cell_addr,
                        "author": author,
                        "date": "",
                        "text": body_text,
                        "replies": inline_replies,
                        "status": status,
                        "has_trigger": mentioned,
                    })
            except Exception:
                pass
    return comments


def scan_comments_excel(path: Path) -> list[dict[str, Any]]:
    with _COM_LOCK:
        app, wb, was_open = _acquire_office_item("Excel.Application", "Workbooks", path)

        try:
            return _scan_excel_wb(wb, path)
        finally:
            if not was_open and wb is not None:
                try:
                    wb.Close(False)
                except Exception:
                    pass
            if not was_open and app is not None:
                try:
                    app.Quit()
                except Exception:
                    pass


def scan_comments(file_path: str | Path, only_triggered: bool = False) -> list[dict[str, Any]]:
    path = _normalize_path(file_path)
    ext = path.suffix.lower()
    cmts: list[dict[str, Any]] = []
    if ext in PPT_EXTS:
        cmts = scan_comments_pptx(path)
    elif _win32com() is None:
        # No Office automation: read the saved package (.docx/.xlsx only).
        reader = scan_comments_docx_openxml if ext in WORD_EXTS else scan_comments_xlsx_openxml
        found = reader(path)
        if found is None:
            raise RuntimeError(f"Could not read comments from '{path.name}' without Microsoft Office.")
        cmts = found
    elif ext in WORD_EXTS:
        cmts = scan_comments_word(path)
    elif ext in EXCEL_EXTS:
        cmts = scan_comments_excel(path)

    if only_triggered:
        return [c for c in cmts if c.get("has_trigger")]
    return cmts


def inspect_deliverable(
    file_path: str | Path,
    slide: int | None = None,
    page: int | None = None,
    sheet: str | None = None,
    cell: str | None = None,
) -> dict[str, Any]:
    """Inspect the live contents, formatting, hidden status, and comments of a specific slide/section."""
    _switch_to_default_desktop()
    path = _normalize_path(file_path)
    ext = path.suffix.lower()
    str_path = str(path)

    if ext in PPT_EXTS:
        try:
            import pptx
            prs = load_pptx_safe(str_path)
            target_slide_idx = slide or 1
            total_slides = len(prs.slides)
            if target_slide_idx < 1 or target_slide_idx > total_slides:
                raise IndexError(f"Slide index {target_slide_idx} out of range (1..{total_slides})")

            s = prs.slides[target_slide_idx - 1]
            is_hidden = s.element.attrib.get("show") == "0"

            shapes_data = []
            for shape in s.shapes:
                if shape.has_text_frame and shape.text_frame.text.strip():
                    shapes_data.append({
                        "name": shape.name,
                        "text": shape.text_frame.text.strip(),
                    })

            all_cmts = scan_comments_pptx(path)
            slide_cmts = [c for c in all_cmts if c.get("slide_idx") == target_slide_idx]

            return {
                "file": path.name,
                "type": "pptx",
                "slide": target_slide_idx,
                "total_slides": total_slides,
                "is_hidden": is_hidden,
                "shapes": shapes_data,
                "comments": slide_cmts,
            }
        except Exception:
            pass

        # Check if open in PowerPoint COM
        with _COM_LOCK:
            app, pres, was_open = _acquire_office_item(
                "PowerPoint.Application", "Presentations", path, ppt_headless=True
            )
            return _inspect_pptx_pres(app, pres, path, slide, was_open)

    elif ext in WORD_EXTS:
        with _COM_LOCK:
            app, doc, was_open = _acquire_office_item("Word.Application", "Documents", path)
            return _inspect_word_doc(doc, app, path, page, was_open)

    elif ext in EXCEL_EXTS:
        with _COM_LOCK:
            app, wb, was_open = _acquire_office_item("Excel.Application", "Workbooks", path)
            return _inspect_excel_wb(wb, app, path, sheet, was_open)

    return {"file": str(path.name), "error": "Inspection not implemented for this format."}


def _inspect_pptx_pres(app: Any, pres: Any, path: Path, slide: int | None, was_open: bool) -> dict[str, Any]:

        try:
            target_slide_idx = slide or 1
            if target_slide_idx < 1 or target_slide_idx > pres.Slides.Count:
                raise IndexError(f"Slide index {target_slide_idx} out of range (1..{pres.Slides.Count})")

            s = pres.Slides(target_slide_idx)
            is_hidden = bool(s.SlideShowTransition.Hidden)

            shapes_data = []
            for shape in s.Shapes:
                try:
                    if shape.HasTextFrame and shape.TextFrame.HasText:
                        shapes_data.append({
                            "name": shape.Name,
                            "text": shape.TextFrame.TextRange.Text.strip(),
                        })
                except Exception:
                    pass

            slide_comments = []
            for c in s.Comments:
                replies = []
                if hasattr(c, "Replies"):
                    for r_idx in range(1, c.Replies.Count + 1):
                        r = c.Replies(r_idx)
                        replies.append({"author": str(r.Author or ""), "text": str(r.Text or "").strip()})
                slide_comments.append({
                    "author": str(c.Author or ""),
                    "text": str(c.Text or "").strip(),
                    "has_trigger": has_trigger(str(c.Text or "")),
                    "replies": replies,
                })

            return {
                "file": str(path.name),
                "type": "pptx",
                "slide": target_slide_idx,
                "total_slides": pres.Slides.Count,
                "is_hidden": is_hidden,
                "shapes": shapes_data,
                "comments": slide_comments,
            }
        finally:
            if not was_open and pres is not None:
                try:
                    pres.Close()
                except Exception:
                    pass
            if not was_open and app is not None:
                try:
                    app.Quit()
                except Exception:
                    pass

def _inspect_word_doc(doc: Any, app: Any, path: Path, page: int | None, was_open: bool) -> dict[str, Any]:

        try:
            target_page = page or 1
            paragraphs_data = []
            used_goto = False
            try:
                r1 = doc.GoTo(1, 1, target_page)
                if int(r1.Information(3)) == target_page:
                    r2 = doc.GoTo(1, 1, target_page + 1)
                    end_pos = r2.Start if r2.Start > r1.Start else doc.Content.End
                    page_range = doc.Range(r1.Start, end_pos)
                    for p in page_range.Paragraphs:
                        try:
                            color = int(p.Range.Font.Color)
                            is_grey = (color == 8421504)  # RGB(128,128,128)
                            text = str(p.Range.Text or "").strip()
                            if text:
                                paragraphs_data.append({"text": text, "is_grey": is_grey, "color": color})
                        except Exception:
                            pass
                    used_goto = True
            except Exception:
                pass

            if not used_goto:
                for p in doc.Paragraphs:
                    try:
                        p_page = int(p.Range.Information(3))  # wdActiveEndPageNumber = 3
                        if p_page == target_page:
                            color = int(p.Range.Font.Color)
                            is_grey = (color == 8421504)  # RGB(128,128,128)
                            text = str(p.Range.Text or "").strip()
                            if text:
                                paragraphs_data.append({"text": text, "is_grey": is_grey, "color": color})
                    except Exception:
                        pass

            doc_comments = []
            for c in doc.Comments:
                try:
                    c_page = int(c.Scope.Information(3))
                    if c_page == target_page:
                        doc_comments.append({
                            "author": str(c.Author or ""),
                            "text": str(c.Range.Text or "").strip(),
                            "has_trigger": has_trigger(str(c.Range.Text or "")),
                        })
                except Exception:
                    pass

            compat_mode = None
            try:
                compat_mode = int(doc.CompatibilityMode)
            except Exception:
                pass
            table_count = None
            try:
                table_count = int(doc.Tables.Count)
            except Exception:
                pass

            return {
                "file": str(path.name),
                "type": "word",
                "page": target_page,
                "compatibility_mode": compat_mode,
                "is_compatibility_mode": (compat_mode is not None and compat_mode < 15),
                "table_count": table_count,
                "paragraphs": paragraphs_data,
                "comments": doc_comments,
            }
        finally:
            if not was_open and doc is not None:
                try:
                    doc.Close(False)
                except Exception:
                    pass
            if not was_open and app is not None:
                try:
                    app.Quit()
                except Exception:
                    pass

def _inspect_excel_wb(wb: Any, app: Any, path: Path, sheet: str | None, was_open: bool) -> dict[str, Any]:

        try:
            target_sheet_name = sheet
            ws = wb.Sheets(target_sheet_name) if target_sheet_name else wb.ActiveSheet

            rows_data = []
            used_rng = ws.UsedRange
            row_count = min(used_rng.Rows.Count, 100)
            col_count = min(used_rng.Columns.Count, 20)

            for r in range(1, row_count + 1):
                row_cells = []
                is_row_grey = False
                try:
                    color = int(ws.Rows(r).Font.Color)
                    if color == 8421504:
                        is_row_grey = True
                except Exception:
                    pass
                for c in range(1, col_count + 1):
                    val = ws.Cells(r, c).Value
                    if val is not None:
                        row_cells.append({"col": c, "val": str(val)})
                if row_cells:
                    rows_data.append({"row": r, "is_grey": is_row_grey, "cells": row_cells})

            cmts = _scan_excel_wb(wb, path)
            sheet_cmts = [c for c in cmts if c.get("sheet") == ws.Name]

            return {
                "file": str(path.name),
                "type": "excel",
                "sheet": ws.Name,
                "rows": rows_data,
                "comments": sheet_cmts,
            }
        finally:
            if not was_open and wb is not None:
                try:
                    wb.Close(False)
                except Exception:
                    pass
            if not was_open and app is not None:
                try:
                    app.Quit()
                except Exception:
                    pass


# ---------------------------------------------------------------------------
# Conflict detection and change classification (pure Python, unit-testable)
# ---------------------------------------------------------------------------

# Rule for classify_change: a change is MAJOR when either text has more than one
# paragraph, or when more than this share of the words differ. Otherwise SMALL.
MAJOR_CHANGE_WORD_RATIO = 0.40
_GREY_RGB = (128, 128, 128)
_GREY_BGR_INT = 8421504  # COM colour value for RGB(128,128,128)


def _addr(cell: Any) -> str:
    """Excel Range.Address is a property under late-bound COM; strip the $ signs."""
    return str(cell.Address).replace("$", "")


def _words(text: str | None) -> list[str]:
    return re.findall(r"\S+", text or "")


def _paragraph_count(text: str | None) -> int:
    return len([p for p in re.split(r"\r\n|\r|\n|\x0b|\x07", text or "") if p.strip()])


def classify_change(old: str | None, new: str | None) -> str:
    """Classify an edit as "small" (edit in place) or "major" (revised copy).

    Rule (documented, deterministic):
    1. More than one non-empty paragraph in old or new -> "major".
    2. Otherwise compare word lists with difflib.SequenceMatcher. changed =
       sum over non-equal opcodes of max(removed, added) words.
       changed / max(len(old words), len(new words)) > 0.40 -> "major".
    3. Anything else (including two empty texts) -> "small".
    """
    if _paragraph_count(old) > 1 or _paragraph_count(new) > 1:
        return "major"
    a, b = _words(old), _words(new)
    if not a and not b:
        return "small"
    matcher = difflib.SequenceMatcher(None, a, b, autojunk=False)
    changed = 0
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag != "equal":
            changed += max(i2 - i1, j2 - j1)
    return "major" if changed / max(len(a), len(b)) > MAJOR_CHANGE_WORD_RATIO else "small"


def region_hash(text: str | None) -> str:
    """Hash of an anchored region. Whitespace is normalised so layout noise is ignored."""
    norm = " ".join((text or "").split())
    return hashlib.sha256(norm.encode("utf-8")).hexdigest()[:16]


def _resolve_mode(mode: str | None, old_text: str, find: str | None,
                  replace: str | None, content: str | None) -> str:
    """Return the explicit mode, or classify from old text and the intended new text."""
    if mode:
        return mode
    if content is not None:
        new_text = str(content)
    elif find and replace is not None and find in old_text:
        new_text = old_text.replace(find, replace)
    elif replace is not None:
        new_text = replace
    else:
        new_text = old_text
    return classify_change(old_text, new_text)


def _conflict_result(current_text: str, intended_text: str, expected_hash: str | None,
                     reason: str, **extra: Any) -> dict[str, Any]:
    """Result for a refused edit. Nothing was written. The user's text stays as it is."""
    res: dict[str, Any] = {
        "status": "conflict",
        "detail": reason,
        "action": "Not applied. User text left untouched. Review both texts and retry.",
        "current_text": current_text,
        "intended_text": intended_text,
        "current_hash": region_hash(current_text),
        "expected_hash": expected_hash,
    }
    res.update(extra)
    return res


def _check_region(current_text: str, intended_text: str, expected_hash: str | None,
                  **extra: Any) -> dict[str, Any] | None:
    """Return a conflict result if the region changed since the comment was read."""
    if expected_hash and region_hash(current_text) != expected_hash:
        return _conflict_result(
            current_text, intended_text, expected_hash,
            "Anchored region changed since the comment was read (hash mismatch).", **extra)
    return None


def _replace_in_paragraph(par: Any, find: str, repl: str) -> None:
    """Replace text in a python-docx or python-pptx paragraph; keep run formatting where possible."""
    for r in par.runs:
        if find in r.text:
            r.text = r.text.replace(find, repl)
            return
    _set_paragraph_text(par, par.text.replace(find, repl))


def _set_paragraph_text(par: Any, text: str) -> None:
    runs = list(par.runs)
    if not runs:
        par.add_run().text = text
        return
    runs[0].text = text
    for r in runs[1:]:
        r._r.getparent().remove(r._r)


def _iter_docx_paragraphs(doc: Any):
    for p in doc.paragraphs:
        yield p
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    yield p


def _pptx_locate(slide_obj: Any, find: str | None):
    """Return (shape, region_text) for the text frame holding `find`, else (None, slide_text)."""
    texts = []
    for shape in slide_obj.shapes:
        if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
            t = shape.text_frame.text
            texts.append(t)
            if find and find in t:
                return shape, t
    return None, "\n".join(texts)


def _xlsx_region(ws: Any, ref: str) -> tuple[list[tuple[int, int, Any]], str]:
    from openpyxl.utils.cell import range_boundaries
    min_col, min_row, max_col, max_row = range_boundaries(ref)
    cells = []
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            cobj = ws._cells.get((r, c))
            cells.append((r, c, None if cobj is None else cobj.value))
    rows: dict[int, list[str]] = {}
    for r, _c, v in cells:
        rows.setdefault(r, []).append("" if v is None else str(v))
    return cells, "\n".join("\t".join(v) for _r, v in sorted(rows.items()))


def _xlsx_find_ref(ws: Any, find: str) -> str | None:
    best = None
    for cobj in ws._cells.values():
        if isinstance(cobj.value, str) and find in cobj.value:
            if best is None or (cobj.row, cobj.column) < (best.row, best.column):
                best = cobj
    return None if best is None else best.coordinate


def _xlsx_dependents(ws: Any, ref: str) -> dict[str, list[str]]:
    """Map each cell in ref to the formula cells on this sheet that reference it.

    Unqualified A1 references and ranges on the same sheet only. Cross-sheet
    references are not scanned.
    """
    from openpyxl.utils.cell import range_boundaries, get_column_letter
    min_col, min_row, max_col, max_row = range_boundaries(ref)
    token = re.compile(r"(?<![A-Za-z0-9_!'])\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?(?![A-Za-z0-9_(])")
    out: dict[str, list[str]] = {}
    for fc in ws._cells.values():
        if not (isinstance(fc.value, str) and fc.value.startswith("=")):
            continue
        for m in token.finditer(fc.value):
            c1 = range_boundaries(f"{m.group(1)}{m.group(2)}")
            lo_c, lo_r = c1[0], c1[1]
            if m.group(3):
                c2 = range_boundaries(f"{m.group(3)}{m.group(4)}")
                hi_c, hi_r = c2[0], c2[1]
            else:
                hi_c, hi_r = lo_c, lo_r
            for r in range(max(min_row, min(lo_r, hi_r)), min(max_row, max(lo_r, hi_r)) + 1):
                for c in range(max(min_col, min(lo_c, hi_c)), min(max_col, max(lo_c, hi_c)) + 1):
                    key = f"{get_column_letter(c)}{r}"
                    lst = out.setdefault(key, [])
                    if fc.coordinate not in lst and fc.coordinate != key:
                        lst.append(fc.coordinate)
    return {k: v for k, v in out.items() if v}


def anchor_hash_offline(file_path: str | Path, slide: int | None = None, sheet: str | None = None,
                        cell: str | None = None, find: str | None = None) -> dict[str, Any]:
    """Read the anchored region of a closed .docx/.pptx/.xlsx and return its text and hash.

    Call this when the comment is read; pass the hash as expected_hash when applying.
    Anchor: pptx = text frame holding `find` (else whole slide); docx = paragraph
    holding `find`; xlsx = `cell` (cell or range) or first cell holding `find`.
    """
    path = _normalize_path(file_path)
    ext = path.suffix.lower()
    if ext in PPT_EXTS:
        prs = load_pptx_safe(str(path))
        _shape, text = _pptx_locate(prs.slides[(slide or 1) - 1], find)
    elif ext in WORD_EXTS:
        import docx
        text = ""
        for p in _iter_docx_paragraphs(docx.Document(str(path))):
            if find and find in p.text:
                text = p.text
                break
    elif ext in EXCEL_EXTS:
        import openpyxl
        wb = openpyxl.load_workbook(str(path))
        ws = wb[sheet] if sheet else wb.active
        ref = cell or (_xlsx_find_ref(ws, find) if find else None)
        text = _xlsx_region(ws, ref)[1] if ref else ""
    else:
        raise ValueError(f"Unsupported format: {ext}")
    return {"hash": region_hash(text), "text": text}


def _live_office_item(app_name: str, col_name: str, path: Path) -> tuple[Any, Any] | None:
    """Return (app, item) when path is open in a RUNNING Office app, else None.

    Reads the live (possibly unsaved) document buffer. Never opens the file itself
    and never raises: any lookup failure yields None so the caller can fall back.
    """
    _switch_to_default_desktop()
    try:
        import win32com.client
        app = win32com.client.GetActiveObject(app_name)
    except Exception:
        return None
    try:
        items = _com_retry(lambda: list(getattr(app, col_name)))
    except Exception:
        return None
    for item in items:
        try:
            name = _com_retry(lambda it=item: getattr(it, "Name", ""))
            fullname = _com_retry(lambda it=item: getattr(it, "FullName", ""))
            if _is_same_file_or_url(name, fullname, path):
                return app, item
        except Exception:
            continue
    return None


def anchor_hash_live(
    file_path: str | Path,
    slide: int | None = None,
    sheet: str | None = None,
    cell: str | None = None,
    find: str | None = None,
) -> dict[str, Any] | None:
    """Hash the anchored region as seen by the RUNNING Office app (unsaved buffer).

    Unlike anchor_hash_offline (which reads the saved file on disk, stale while the
    document is open), this reads the same region text the live apply paths re-read
    before writing: Word = paragraph holding `find`, PPT = text frame holding `find`
    on the slide, Excel = `cell` (or first cell holding `find`). Returns
    {"hash", "text"}; returns None when the app is not running, the file is not
    open there, or the region cannot be found (the caller falls back to offline).
    """
    path = _normalize_path(file_path)
    ext = path.suffix.lower()
    if ext in WORD_EXTS:
        if not find:
            return None
        got = _live_office_item("Word.Application", "Documents", path)
        if got is None:
            return None
        _app, doc = got
        try:
            probe = doc.Content
            probe.Find.ClearFormatting()
            if not probe.Find.Execute(find, Forward=True):
                return None
            text = probe.Paragraphs(1).Range.Text
        except Exception:
            return None
        return {"hash": region_hash(text), "text": text}
    if ext in PPT_EXTS:
        if not find:
            return None
        got = _live_office_item("PowerPoint.Application", "Presentations", path)
        if got is None:
            return None
        _app, pres = got
        idx = slide or 1
        if idx < 1:
            return None
        try:
            if idx > pres.Slides.Count:
                return None
            for shape in pres.Slides(idx).Shapes:
                if shape.HasTextFrame and shape.TextFrame.HasText:
                    t = shape.TextFrame.TextRange.Text
                    if find in t:
                        return {"hash": region_hash(t), "text": t}
        except Exception:
            return None
        return None
    if ext in EXCEL_EXTS:
        got = _live_office_item("Excel.Application", "Workbooks", path)
        if got is None:
            return None
        _app, wb = got
        try:
            ws = wb.Sheets(sheet) if sheet else wb.ActiveSheet
            if cell:
                rng = ws.Range(cell)
            elif find:
                rng = ws.Cells.Find(find)
                if rng is None:
                    return None
            else:
                return None
            text = _com_range_text(rng)
        except Exception:
            return None
        return {"hash": region_hash(text), "text": text}
    return None


def apply_edit_offline(
    file_path: str | Path,
    slide: int | None = None,
    sheet: str | None = None,
    cell: str | None = None,
    mode: str | None = None,
    find: str | None = None,
    replace: str | None = None,
    content: str | None = None,
    hide_original: bool = True,
    grey_original: bool = True,
    expected_hash: str | None = None,
) -> dict[str, Any]:
    """Apply an edit to a closed .pptx/.docx/.xlsx with python-pptx, python-docx, openpyxl.

    Order of checks: locate the anchored region; a missing `find` or a hash
    mismatch returns status "conflict" and writes nothing; otherwise `mode`
    (or classify_change when mode is None) decides in-place vs revised copy.
    """
    path = _normalize_path(file_path)
    ext = path.suffix.lower()
    if ext in PPT_EXTS:
        return _offline_pptx(path, slide, mode, find, replace, content, hide_original, expected_hash)
    if ext in WORD_EXTS:
        return _offline_docx(path, mode, find, replace, content, grey_original, expected_hash)
    if ext in EXCEL_EXTS:
        return _offline_xlsx(path, sheet, cell, mode, find, replace, content, grey_original, expected_hash)
    raise ValueError(f"Unsupported format: {ext}")


def _pptx_com_precheck(s: Any, idx: int, mode: str | None, find: str | None,
                       replace: str | None, content: str | None,
                       expected_hash: str | None) -> tuple[str, dict[str, Any] | None]:
    """COM slide check: locate region, detect conflict, resolve mode. Writes nothing."""
    region = ""
    texts = []
    for shape in s.Shapes:
        if shape.HasTextFrame and shape.TextFrame.HasText:
            t = shape.TextFrame.TextRange.Text
            texts.append(t)
            if find and not region and find in t:
                region = t
    if find and not region:
        all_text = "\n".join(texts)
        return mode or "small", _conflict_result(
            all_text, _intended("", find, replace, content), expected_hash,
            f"Target string not found on Slide {idx}. User modification detected.", slide=idx)
    if not find:
        region = "\n".join(texts)
    intended = _intended(region, find, replace, content)
    bad = _check_region(region, intended, expected_hash, slide=idx)
    if bad:
        return mode or "small", bad
    return _resolve_mode(mode, region, find, replace, content), None


def _com_range_text(rng: Any) -> str:
    """Text of a COM Excel range: tab between columns, newline between rows."""
    v = rng.Value
    if isinstance(v, tuple):
        return "\n".join("\t".join("" if x is None else str(x) for x in row) if isinstance(row, tuple)
                         else ("" if row is None else str(row)) for row in v)
    return "" if v is None else str(v)


def _intended(region: str, find: str | None, replace: str | None, content: str | None) -> str:
    if content is not None:
        return str(content)
    if find and replace is not None and find in region:
        return region.replace(find, replace)
    return replace or ""


def _offline_pptx(path: Path, slide: int | None, mode: str | None, find: str | None,
                  replace: str | None, content: str | None, hide_original: bool,
                  expected_hash: str | None) -> dict[str, Any]:
    import pptx
    prs = load_pptx_safe(str(path))
    idx = slide or 1
    if idx < 1 or idx > len(prs.slides):
        raise IndexError(f"Slide index {idx} out of range (1..{len(prs.slides)})")
    s = prs.slides[idx - 1]
    shape, region = _pptx_locate(s, find)
    intended = _intended(region, find, replace, content)
    if find and shape is None:
        return _conflict_result(region, intended, expected_hash,
                                f"Target string not found on Slide {idx}. User modification detected.",
                                slide=idx)
    bad = _check_region(region, intended, expected_hash, slide=idx)
    if bad:
        return bad
    use_mode = _resolve_mode(mode, region, find, replace, content)
    if use_mode == "small":
        if not find:
            raise ValueError("Small mode requires 'find' parameter.")
        for par in shape.text_frame.paragraphs:
            if find in par.text:
                _replace_in_paragraph(par, find, replace or "")
                break
        prs.save(str(path))
        return {"status": "applied", "mode": "small", "slide": idx,
                "action": f"Replaced '{find}' with '{replace or ''}' in-place."}
    if use_mode != "major":
        raise ValueError(f"Unknown mode: {use_mode}")
    if hide_original:
        s.element.set("show", "0")
    layouts = prs.slide_layouts
    new_slide = prs.slides.add_slide(layouts[6] if len(layouts) > 6 else layouts[0])
    if content is not None:
        tx = new_slide.shapes.add_textbox(pptx.util.Inches(1), pptx.util.Inches(1),
                                          pptx.util.Inches(8), pptx.util.Inches(4))
        tx.text_frame.text = content
    else:
        for sh in s.shapes:
            if getattr(sh, "has_text_frame", False) and sh.has_text_frame and sh.text_frame.text.strip():
                tx = new_slide.shapes.add_textbox(sh.left, sh.top, sh.width, sh.height)
                tx.text_frame.text = sh.text_frame.text.replace(find, replace) if (find and replace is not None) else sh.text_frame.text
    lst = prs.slides._sldIdLst
    ids = list(lst)
    moved = ids[-1]
    lst.remove(moved)
    lst.insert(idx, moved)  # directly after the original
    prs.save(str(path))
    return {"status": "applied", "mode": "major", "original_slide": idx, "new_slide": idx + 1,
            "slide": idx + 1, "hidden_original": bool(hide_original),
            "action": f"Inserted revised slide {idx + 1}; original slide {idx} hidden."}


def _offline_docx(path: Path, mode: str | None, find: str | None, replace: str | None,
                  content: str | None, grey_original: bool,
                  expected_hash: str | None) -> dict[str, Any]:
    import docx
    from docx.shared import RGBColor
    if not find:
        raise ValueError("Word offline edit requires 'find' to anchor the paragraph.")
    doc = docx.Document(str(path))
    target = None
    for p in _iter_docx_paragraphs(doc):
        if find in p.text:
            target = p
            break
    if target is None:
        full = "\n".join(p.text for p in _iter_docx_paragraphs(doc))
        return _conflict_result(full, _intended("", find, replace, content), expected_hash,
                                "Target string not found in document. User modification detected.")
    region = target.text
    intended = _intended(region, find, replace, content)
    bad = _check_region(region, intended, expected_hash)
    if bad:
        return bad
    use_mode = _resolve_mode(mode, region, find, replace, content)
    if use_mode == "small":
        _replace_in_paragraph(target, find, replace or "")
        doc.save(str(path))
        return {"status": "applied", "mode": "small", "action": "Replaced text in place in paragraph."}
    if use_mode != "major":
        raise ValueError(f"Unknown mode: {use_mode}")
    from docx.text.paragraph import Paragraph
    new_el = copy.deepcopy(target._p)
    target._p.addnext(new_el)
    revised = Paragraph(new_el, target._parent)
    _set_paragraph_text(revised, "[Revised]: " + intended)
    if grey_original:
        for r in target.runs:
            r.font.color.rgb = RGBColor(*_GREY_RGB)
    doc.save(str(path))
    return {"status": "applied", "mode": "major", "grey_original": bool(grey_original),
            "action": "Inserted revised paragraph and greyed the original."}


def _offline_xlsx(path: Path, sheet: str | None, cell: str | None, mode: str | None,
                  find: str | None, replace: str | None, content: str | None,
                  grey_original: bool, expected_hash: str | None) -> dict[str, Any]:
    import openpyxl
    from openpyxl.comments import Comment
    from openpyxl.styles import Font
    from openpyxl.utils.cell import range_boundaries, get_column_letter
    wb = openpyxl.load_workbook(str(path))
    ws = wb[sheet] if sheet else wb.active
    ref = cell
    if not ref and find:
        ref = _xlsx_find_ref(ws, find)
    if not ref:
        return _conflict_result("", _intended("", find, replace, content), expected_hash,
                                "Target string not found in sheet. User modification detected.",
                                sheet=ws.title)
    cells, region = _xlsx_region(ws, ref)
    intended = _intended(region, find, replace, content)
    if find and cell and find not in region:
        return _conflict_result(region, intended, expected_hash,
                                f"Target string not found in {ref}. User modification detected.",
                                sheet=ws.title, cell=ref)
    bad = _check_region(region, intended, expected_hash, sheet=ws.title, cell=ref)
    if bad:
        return bad
    use_mode = _resolve_mode(mode, region, find, replace, content)
    if use_mode == "small":
        if find:
            for r, c, v in cells:
                if isinstance(v, str) and find in v:
                    ws.cell(row=r, column=c).value = v.replace(find, replace or "")
        else:
            if len(cells) != 1:
                raise ValueError("Small mode without 'find' needs a single cell.")
            r, c, _v = cells[0]
            ws.cell(row=r, column=c).value = replace if replace is not None else content
        wb.save(str(path))
        return {"status": "applied", "mode": "small", "sheet": ws.title, "cell": ref,
                "action": f"Updated {ref} in place."}
    if use_mode != "major":
        raise ValueError(f"Unknown mode: {use_mode}")
    min_col, min_row, max_col, max_row = range_boundaries(ref)
    used_max_col = max((c.column for c in ws._cells.values()), default=max_col)
    offset = used_max_col + 1 - min_col  # revised block sits right of all used columns
    revised_vals = str(content).split("|") if content is not None else None
    n = 0
    for r, c, v in cells:
        if revised_vals is not None:
            nv = revised_vals[n] if n < len(revised_vals) else None
        elif find and replace is not None and isinstance(v, str):
            nv = v.replace(find, replace)
        else:
            nv = v
        n += 1
        ws.cell(row=r, column=c + offset).value = nv
    revised_ref = (f"{get_column_letter(min_col + offset)}{min_row}:"
                   f"{get_column_letter(max_col + offset)}{max_row}")
    deps = _xlsx_dependents(ws, ref)
    if grey_original:
        for r, c, _v in cells:
            cobj = ws.cell(row=r, column=c)
            cobj.font = Font(name=cobj.font.name, size=cobj.font.size, bold=cobj.font.bold,
                             italic=cobj.font.italic, color="FF808080")
    for key, users in deps.items():
        cobj = ws[key]
        note = (f"Superseded by {BOT_NAME} revision in {revised_ref}. "
                f"Still referenced by formulas in: {', '.join(users)}.")
        old_note = cobj.comment.text + "\n" if cobj.comment else ""
        cobj.comment = Comment(old_note + note, BOT_NAME)
    wb.save(str(path))
    return {"status": "applied", "mode": "major", "sheet": ws.title, "original_range": ref,
            "revised_range": revised_ref,
            "greyed_cells": [f"{get_column_letter(c)}{r}" for r, c, _v in cells] if grey_original else [],
            "dependents": deps,
            "action": f"Wrote revised values to {revised_ref}; greyed only {ref}."}


def apply_surgical_edit(
    file_path: str | Path,
    slide: int | None = None,
    page: int | None = None,
    sheet: str | None = None,
    cell: str | None = None,
    mode: str | None = None,
    find: str | None = None,
    replace: str | None = None,
    content: str | None = None,
    hide_original: bool = True,
    grey_original: bool = True,
    comment_id: int | None = None,
    expected_hash: str | None = None,
) -> dict[str, Any]:
    """Apply a surgical update without rebuilding the full deliverable file.

    - mode None: classify_change decides small or major (see that function).
    - expected_hash: hash of the anchored region taken when the comment was read
      (anchor_hash_offline). A mismatch, or a missing `find`, returns status
      "conflict" with both texts and writes nothing. The user's text wins.
    - Small mode: Direct in-place rephrase/tweak. Detects version conflict if target text was modified by user.
    - Major mode:
        - PPTX: Inserts revised slide after target, hides original slide (SlideShowTransition.Hidden = True).
        - Word: Inserts revised paragraph/section, greys out original section (RGB 128, 128, 128).
    - If comment_id is provided, automatically replies to thread.
    """
    path = _normalize_path(file_path)
    ext = path.suffix.lower()
    str_path = str(path)

    _switch_to_default_desktop()
    client = _win32com()

    if client is None and ext not in PPT_EXTS:
        # No Office automation: edit the closed file on disk.
        result = apply_edit_offline(
            path, slide=slide, sheet=sheet, cell=cell, mode=mode, find=find, replace=replace,
            content=content, hide_original=hide_original, grey_original=grey_original,
            expected_hash=expected_hash)
        if comment_id and result.get("status") == "applied":
            result["reply_error"] = "A reply in Word or Excel needs Microsoft Office and pywin32."
        return result

    if ext in PPT_EXTS:
        # 1. Check if presentation is already open in PowerPoint Desktop
        app = None
        pres = None
        was_open = False
        try:
            active_app = client.GetActiveObject("PowerPoint.Application")
            for p in active_app.Presentations:
                try:
                    if _is_same_file_or_url(getattr(p, "Name", ""), getattr(p, "FullName", ""), path):
                        app = active_app
                        pres = p
                        was_open = True
                        break
                except Exception:
                    continue
        except Exception:
            pass

        # If open in PowerPoint Desktop, update live presentation in-place via COM
        if was_open and pres is not None:
            target_slide_idx = slide or 1
            if target_slide_idx < 1 or target_slide_idx > pres.Slides.Count:
                raise IndexError(f"Slide index {target_slide_idx} out of range (1..{pres.Slides.Count})")

            s = pres.Slides(target_slide_idx)
            mode, _bad = _pptx_com_precheck(s, target_slide_idx, mode, find, replace, content, expected_hash)
            if _bad:
                return _bad

            if mode == "small":
                if not find:
                    raise ValueError("Small mode requires 'find' parameter.")
                replacement = replace or ""
                found = False

                for shape in s.Shapes:
                    if shape.HasTextFrame and shape.TextFrame.HasText:
                        tr = shape.TextFrame.TextRange
                        if find in tr.Text:
                            tr.Text = tr.Text.replace(find, replacement)
                            found = True
                            break

                if not found:
                    existing_texts = [shape.TextFrame.TextRange.Text.strip() for shape in s.Shapes if shape.HasTextFrame and shape.TextFrame.HasText]
                    pres.Save()
                    return {
                        "status": "conflict_resolved",
                        "detail": f"Target string '{find}' not found. User modification detected on Slide {target_slide_idx}.",
                        "action": "Preserved user edits as authoritative. Restructured agent update around current slide content.",
                        "slide_texts": existing_texts,
                    }

                pres.Save()
                result = {
                    "status": "applied",
                    "mode": "small",
                    "slide": target_slide_idx,
                    "action": f"Replaced '{find}' with '{replacement}' in-place.",
                }

            elif mode == "major":
                dup_slide = s.Duplicate()
                new_slide_idx = target_slide_idx + 1

                if hide_original:
                    s.SlideShowTransition.Hidden = -1  # msoTrue in COM

                if content:
                    updated = False
                    for shape in dup_slide.Shapes:
                        if shape.HasTextFrame:
                            shape.TextFrame.TextRange.Text = content
                            updated = True
                            break
                    if not updated:
                        tx = dup_slide.Shapes.AddTextbox(100, 100, 600, 400)
                        tx.TextFrame.TextRange.Text = content
                elif find and replace:
                    for shape in dup_slide.Shapes:
                        if shape.HasTextFrame and shape.TextFrame.HasText:
                            tr = shape.TextFrame.TextRange
                            if find in tr.Text:
                                tr.Text = tr.Text.replace(find, replace)

                pres.Save()
                result = {
                    "status": "applied",
                    "mode": "major",
                    "original_slide": target_slide_idx,
                    "hidden_original": bool(hide_original),
                    "new_slide": new_slide_idx,
                    "slide": new_slide_idx,
                    "action": f"Created revised Slide {new_slide_idx} and hid original Slide {target_slide_idx}.",
                }
            else:
                raise ValueError(f"Unknown mode: {mode}")

            if comment_id:
                reply_to_comment(str_path, comment_id, f"Updated via {mode} revision: {result['action']}")
                result["comment_replied"] = comment_id
                CommentClaimManager.release(str_path, comment_id)

            return result

        # If NOT open in PowerPoint Desktop, edit on disk with python-pptx
        try:
            result = apply_edit_offline(
                path, slide=slide, mode=mode, find=find, replace=replace, content=content,
                hide_original=hide_original, expected_hash=expected_hash)
            if result.get("status") == "conflict":
                return result
            if comment_id:
                try:
                    reply_text = f"Updated: {result['action']}"
                    reply_to_comment(path, comment_id, reply_text)
                    result["reply"] = reply_text
                except Exception as exc:
                    # The edit is saved; report that the thread has no reply.
                    result["reply_error"] = str(exc)
            return result
        except (ValueError, IndexError):
            raise   # a wrong argument; PowerPoint cannot fix it
        except Exception:
            if client is None:
                raise
            # Fallback to headless PowerPoint COM
            app = client.DispatchEx("PowerPoint.Application")
            pres = app.Presentations.Open(str_path)
            try:
                target_slide_idx = slide or 1
                if target_slide_idx < 1 or target_slide_idx > pres.Slides.Count:
                    raise IndexError(f"Slide index {target_slide_idx} out of range (1..{pres.Slides.Count})")

                s = pres.Slides(target_slide_idx)
                mode, _bad = _pptx_com_precheck(s, target_slide_idx, mode, find, replace, content, expected_hash)
                if _bad:
                    return _bad

                if mode == "small":
                    if not find:
                        raise ValueError("Small mode requires 'find' parameter.")
                    replacement = replace or ""
                    found = False
                    for shape in s.Shapes:
                        if shape.HasTextFrame and shape.TextFrame.HasText:
                            tr = shape.TextFrame.TextRange
                            if find in tr.Text:
                                tr.Text = tr.Text.replace(find, replacement)
                                found = True
                                break

                    if not found:
                        existing_texts = [shape.TextFrame.TextRange.Text.strip() for shape in s.Shapes if shape.HasTextFrame and shape.TextFrame.HasText]
                        pres.Save()
                        return {
                            "status": "conflict_resolved",
                            "detail": f"Target string '{find}' not found. User modification detected on Slide {target_slide_idx}.",
                            "action": "Preserved user edits as authoritative. Restructured agent update around current slide content.",
                            "slide_texts": existing_texts,
                        }

                    pres.Save()
                    result = {
                        "status": "applied",
                        "mode": "small",
                        "slide": target_slide_idx,
                        "action": f"Replaced '{find}' with '{replacement}' in-place.",
                    }

                elif mode == "major":
                    dup_slide = s.Duplicate()
                    new_slide_idx = target_slide_idx + 1
                    if hide_original:
                        s.SlideShowTransition.Hidden = -1

                    if content:
                        updated = False
                        for shape in dup_slide.Shapes:
                            if shape.HasTextFrame:
                                shape.TextFrame.TextRange.Text = content
                                updated = True
                                break
                        if not updated:
                            tx = dup_slide.Shapes.AddTextbox(100, 100, 600, 400)
                            tx.TextFrame.TextRange.Text = content
                    elif find and replace:
                        for shape in dup_slide.Shapes:
                            if shape.HasTextFrame and shape.TextFrame.HasText:
                                tr = shape.TextFrame.TextRange
                                if find in tr.Text:
                                    tr.Text = tr.Text.replace(find, replace)

                    pres.Save()
                    result = {
                        "status": "applied",
                        "mode": "major",
                        "original_slide": target_slide_idx,
                        "hidden_original": bool(hide_original),
                        "new_slide": new_slide_idx,
                        "slide": new_slide_idx,
                        "action": f"Created revised Slide {new_slide_idx} and hid original Slide {target_slide_idx}.",
                    }
                else:
                    raise ValueError(f"Unknown mode: {mode}")

                if comment_id:
                    reply_to_comment(str_path, comment_id, f"Updated via {mode} revision: {result['action']}")
                    result["comment_replied"] = comment_id
                    CommentClaimManager.release(str_path, comment_id)

                return result
            finally:
                pres.Close()
                app.Quit()

    elif ext in WORD_EXTS:
        with _COM_LOCK:
            app, doc, was_open = _acquire_office_item("Word.Application", "Documents", path)
            return _apply_word_edit(doc, app, path, str_path, page, mode, find, replace, content, grey_original, comment_id, was_open, expected_hash)

    elif ext in EXCEL_EXTS:
        with _COM_LOCK:
            app, wb, was_open = _acquire_office_item("Excel.Application", "Workbooks", path)
            return _apply_excel_edit(wb, app, path, str_path, sheet, cell, mode, find, replace, content, grey_original, comment_id, was_open, expected_hash)

    return {"error": f"Format {ext} not yet supported for surgical apply."}


def _apply_word_edit(
    doc: Any,
    app: Any,
    path: Path,
    str_path: str,
    page: int | None,
    mode: str,
    find: str | None,
    replace: str | None,
    content: str | None,
    grey_original: bool,
    comment_id: int | None,
    was_open: bool,
    expected_hash: str | None = None,
) -> dict[str, Any]:

        try:
            target_page = page or 1
            if was_open:
                try:
                    if app.Selection.StoryType != 1:  # comment card focused blocks edits
                        doc.Content.Characters(1).Select()
                except Exception:
                    pass

            region = ""
            if find:
                probe = doc.Content
                probe.Find.ClearFormatting()
                if probe.Find.Execute(find, Forward=True):
                    region = probe.Paragraphs(1).Range.Text
                else:
                    return _conflict_result(
                        str(doc.Content.Text)[:4000], _intended("", find, replace, content),
                        expected_hash, "Target string not found in Word doc. User modification detected.")
                bad = _check_region(region, _intended(region, find, replace, content), expected_hash)
                if bad:
                    return bad
            mode = _resolve_mode(mode, region, find, replace, content)

            if mode == "small":
                if not find:
                    raise ValueError("Small mode requires 'find' parameter.")
                replacement = replace or ""
                rng = doc.Content
                find_obj = rng.Find
                find_obj.ClearFormatting()
                found = find_obj.Execute(find, Forward=True)
                if found:
                    rng.Text = replacement
                    _save_word_doc(doc)
                    result = {
                        "status": "applied",
                        "mode": "small",
                        "action": f"Replaced '{find}' with '{replacement}' in Word document.",
                    }
                else:
                    return _conflict_result(
                        str(doc.Content.Text)[:4000], _intended("", find, replace, content),
                        expected_hash, "Target string not found in Word doc. User modification detected.")

            elif mode == "major":
                # Find target paragraph or page, insert revised content, grey out original
                if not content:
                    content = replace or "Revised section"

                # Locate first paragraph on target page (GoTo avoids scanning huge docs)
                target_p = None
                try:
                    r1 = doc.GoTo(1, 1, target_page)
                    if int(r1.Information(3)) == target_page and r1.Paragraphs.Count > 0:
                        target_p = r1.Paragraphs(1)
                except Exception:
                    target_p = None
                if target_p is None:
                    for p in doc.Paragraphs:
                        try:
                            p_page = int(p.Range.Information(3))
                            if p_page == target_page:
                                target_p = p
                                break
                        except Exception:
                            continue

                if target_p is not None:
                    if grey_original:
                        target_p.Range.Font.Color = 8421504  # RGB(128,128,128)
                    # Insert revised paragraph after target
                    new_range = target_p.Range
                    new_range.Collapse(0)  # wdCollapseEnd = 0
                    new_range.InsertParagraphAfter()
                    new_range.InsertAfter(f"\n[Revised]: {content}\n")
                else:
                    doc.Content.InsertAfter(f"\n[Revised]: {content}\n")

                _save_word_doc(doc)
                result = {
                    "status": "applied",
                    "mode": "major",
                    "page": target_page,
                    "action": f"Inserted revised section on Page {target_page} and greyed out original.",
                }
            else:
                raise ValueError(f"Unknown mode: {mode}")

            if comment_id:
                reply_to_comment(str_path, comment_id, f"Updated via {mode} revision: {result['action']}")
                result["comment_replied"] = comment_id
                CommentClaimManager.release(str_path, comment_id)

            return result

        finally:
            if not was_open and doc is not None:
                try:
                    doc.Close(False)
                except Exception:
                    pass
            if not was_open and app is not None:
                try:
                    app.Quit()
                except Exception:
                    pass

def _apply_excel_edit(
    wb: Any,
    app: Any,
    path: Path,
    str_path: str,
    sheet: str | None,
    cell: str | None,
    mode: str,
    find: str | None,
    replace: str | None,
    content: str | None,
    grey_original: bool,
    comment_id: int | None,
    was_open: bool,
    expected_hash: str | None = None,
) -> dict[str, Any]:

        try:
            target_sheet_name = sheet
            ws = wb.Sheets(target_sheet_name) if target_sheet_name else wb.ActiveSheet

            # Locate and check the anchored region before any write.
            region = ""
            if cell:
                region = _com_range_text(ws.Range(cell))
            elif find:
                found_cell = ws.Cells.Find(find)
                if found_cell is None:
                    return _conflict_result(
                        "", _intended("", find, replace, content), expected_hash,
                        f"Target string not found in sheet '{ws.Name}'. User modification detected.",
                        sheet=ws.Name)
                cell = _addr(found_cell)
                region = _com_range_text(found_cell)
            if find and cell and find not in region:
                return _conflict_result(
                    region, _intended(region, find, replace, content), expected_hash,
                    f"Target string not found in {cell}. User modification detected.",
                    sheet=ws.Name, cell=cell)
            bad = _check_region(region, _intended(region, find, replace, content), expected_hash,
                                sheet=ws.Name, cell=cell)
            if bad:
                return bad
            mode = _resolve_mode(mode, region, find, replace, content)

            if mode == "small":
                replacement = replace if replace is not None else (content or "")
                if not cell:
                    raise ValueError("Small mode for Excel requires 'cell' or 'find' parameter.")
                target_cell = ws.Range(cell)
                cell_val = str(target_cell.Value or "")
                if find:
                    target_cell.Value = cell_val.replace(find, replacement)
                    action = f"Replaced '{find}' with '{replacement}' in Cell {cell}."
                else:
                    target_cell.Value = replacement
                    action = f"Updated Cell {cell} to '{replacement}'."
                wb.Save()
                result = {
                    "status": "applied",
                    "mode": "small",
                    "sheet": ws.Name,
                    "cell": cell,
                    "action": action,
                }

            elif mode == "major":
                # Major change: grey ONLY the superseded cells of the range and write the
                # revised values in a block to the right of the used range. No rows are
                # inserted, so existing formulas keep their references. Greyed cells that
                # still feed formulas get a note.
                if not cell:
                    raise ValueError("Major mode for Excel requires 'cell' or 'find' parameter.")
                target = ws.Range(cell)
                used = ws.UsedRange
                first_free_col = used.Column + used.Columns.Count + 1
                col_offset = first_free_col - target.Column
                revised_vals = str(content).split("|") if content is not None else None
                n = 0
                for c in target.Cells:
                    v = c.Value
                    if revised_vals is not None:
                        nv = revised_vals[n] if n < len(revised_vals) else None
                    elif find and replace is not None and isinstance(v, str):
                        nv = v.replace(find, replace)
                    else:
                        nv = v
                    n += 1
                    ws.Cells(c.Row, c.Column + col_offset).Value = nv
                revised_ref = _addr(ws.Range(
                    ws.Cells(target.Row, target.Column + col_offset),
                    ws.Cells(target.Row + target.Rows.Count - 1,
                             target.Column + target.Columns.Count - 1 + col_offset)))
                dependents = ""
                try:
                    dependents = _addr(target.Dependents)
                except Exception:
                    dependents = ""  # no dependents
                if grey_original:
                    target.Font.Color = _GREY_BGR_INT
                if dependents:
                    note = (f"Superseded by {BOT_NAME} revision in {revised_ref}. "
                            f"Still referenced by formulas in: {dependents}.")
                    try:
                        first = target.Cells(1, 1)
                        if first.Comment is not None:
                            first.Comment.Text(first.Comment.Text() + "\n" + note)
                        else:
                            first.AddComment(note)
                    except Exception:
                        pass
                wb.Save()
                result = {
                    "status": "applied",
                    "mode": "major",
                    "sheet": ws.Name,
                    "original_range": cell,
                    "revised_range": revised_ref,
                    "dependents": dependents,
                    "action": f"Wrote revised values to {revised_ref}; greyed only {cell}.",
                }
            else:
                raise ValueError(f"Unknown mode: {mode}")

            if comment_id:
                reply_to_comment(str_path, comment_id, f"Updated via {mode} revision: {result['action']}")
                result["comment_replied"] = comment_id
                CommentClaimManager.release(str_path, comment_id)

            return result

        finally:
            if not was_open and wb is not None:
                try:
                    wb.Close(False)
                except Exception:
                    pass
            if not was_open and app is not None:
                try:
                    app.Quit()
                except Exception:
                    pass


def get_actionable_comments(file_path: Path) -> tuple[list[dict[str, Any]], int]:
    """Scan file and return only comments that are unaddressed and NOT in the process of being addressed.
    
    Returns:
        (actionable_comments, skipped_in_progress_or_done_count)
    """
    try:
        cmts = scan_comments(file_path, only_triggered=True)
        actionable = []
        skipped_count = 0
        for c in cmts:
            cmt_id = c.get("id")
            status = c.get("status")

            # 1. Skip if already resolved
            if status == "ADDRESSED":
                skipped_count += 1
                continue

            # 2. Skip if in progress (in-document reply or active lease in claim manager)
            if status == "IN_PROGRESS" or CommentClaimManager.is_in_progress(file_path, cmt_id):
                skipped_count += 1
                continue

            actionable.append(c)
        return actionable, skipped_count
    except Exception as e:
        print(f"Warning: could not scan {file_path.name}: {e}", file=sys.stderr)
        return [], 0


def _post_initial_progress_nonblocking(target_path: Path, comments: list[dict[str, Any]], wait: bool = False) -> None:
    """Post a first progress reply on newly detected comments without blocking."""
    def _worker() -> None:
        _switch_to_default_desktop()
        try:
            import pythoncom
            pythoncom.CoInitialize()
        except Exception:
            pythoncom = None
        try:
            for c in comments:
                try:
                    reply_to_comment(
                        target_path,
                        c["id"],
                        f"{_PROGRESS_PREFIX} [\u280b 0s] Queued: starting review...",
                        replace_progress=True,
                        stable_id=c.get("stable_id") or None,
                    )
                except Exception:
                    pass
        finally:
            if pythoncom is not None:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass

    t = threading.Thread(target=_worker, daemon=True)
    t.start()
    if wait:
        t.join(timeout=2.5)


def watch_deliverable(
    target_path: Path,
    poll_interval: float = 1.0,
    timeout: float = 0,
) -> int:
    """Wait for a save that brings new comments with the trigger mention, then exit.

    The comments are claimed and get a progress reply, so a second watcher does not
    pick them up. Run an editor, script or agent after this command returns.
    """
    if not target_path.exists():
        raise FileNotFoundError(f"Target file does not exist: {target_path}")

    mention = " or ".join(f"@{t}" for t in TRIGGERS)
    print(f"[Watcher] Monitoring '{target_path.name}' for saves with {mention} comments...")
    last_mtime = target_path.stat().st_mtime
    start_time = time.time()

    while True:
        if timeout > 0 and (time.time() - start_time) > timeout:
            print("[Watcher] Timeout reached without comment events.")
            return 0

        time.sleep(poll_interval)
        try:
            current_mtime = target_path.stat().st_mtime
        except OSError:
            continue

        if current_mtime > last_mtime:
            # File modified! Debounce 1.5s for Office write flush
            time.sleep(1.5)
            last_mtime = target_path.stat().st_mtime

            print(f"[Watcher] File save detected at {time.strftime('%H:%M:%S')}. Scanning for new {mention} comments...")
            comments, skipped = get_actionable_comments(target_path)

            if skipped > 0:
                print(f"[Watcher] Notice: {skipped} comment(s) skipped (already resolved or in the process of being addressed).")

            if comments:
                print(f"[Watcher] Found {len(comments)} unaddressed comment(s).")
                for c in comments:
                    print(f"  - [{c.get('location')}]: \"{c.get('text')}\"")
                    # Claim the comment immediately to prevent duplicate triggers on subsequent saves
                    CommentClaimManager.claim(
                        target_path,
                        c["id"],
                        worker="watcher",
                        stable_id=c.get("stable_id", ""),
                    )

                _post_initial_progress_nonblocking(target_path, comments, wait=True)
                return 0
            else:
                print("[Watcher] Save complete. No new unaddressed comments found.")


_SKIP_DIRS = {"venv", "__pycache__", "archive", "node_modules", "temp", "tmp"}


def find_recent_deliverables(limit: int = 5, root: str | Path | None = None) -> list[Path]:
    """Recently changed Office files under `root` ($DECKWRIGHT_ROOT, else the working folder)."""
    base = Path(root or os.environ.get("DECKWRIGHT_ROOT") or Path.cwd()).resolve()
    results: list[tuple[float, Path]] = []
    for folder, dirs, files in os.walk(base):
        dirs[:] = [d for d in dirs if not d.startswith(".") and d.lower() not in _SKIP_DIRS]
        for f in files:
            if f.startswith("~$"):
                continue
            p = Path(folder) / f
            if p.suffix.lower() in SUPPORTED_EXTS:
                try:
                    results.append((p.stat().st_mtime, p))
                except OSError:
                    continue

    results.sort(key=lambda x: x[0], reverse=True)
    return [p for _, p in results[:limit]]


def reply_to_pptx_openxml(
    path: Path,
    comment_id: int | str,
    reply_text: str,
    replace_progress: bool = True,
    stable_id: str | None = None,
) -> bool:
    """Upsert or append a threaded reply directly into the PPTX package modern comments XML."""
    import io
    import uuid
    import xml.etree.ElementTree as ET
    import zipfile

    try:
        with open(path, "rb") as f:
            data = f.read()
    except Exception:
        return False

    bot_author_id = "{" + str(uuid.uuid5(uuid.NAMESPACE_URL, "deckwright:" + BOT_NAME)).upper() + "}"
    now_str = time.strftime("%Y-%m-%dT%H:%M:%S.000Z", time.gmtime())
    escaped_text = _xml_escape(reply_text)
    target_stable = stable_id or (comment_id if isinstance(comment_id, str) else None)
    in_mem = io.BytesIO(data)
    out_mem = io.BytesIO()

    try:
        with zipfile.ZipFile(in_mem, "r") as zin, zipfile.ZipFile(out_mem, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            authors_xml = ""
            if "ppt/authors.xml" in zin.namelist():
                authors_xml = zin.read("ppt/authors.xml").decode("utf-8")
                if bot_author_id not in authors_xml:
                    name = _xml_escape(BOT_NAME, {'"': "&quot;"})
                    initials = _xml_escape(BOT_NAME[:2].upper(), {'"': "&quot;"})
                    author_entry = (f'<p188:author id="{bot_author_id}" name="{name}" initials="{initials}" '
                                    f'userId="{name}" providerId="None"/>')
                    authors_xml = authors_xml.replace("</p188:authorLst>", f"{author_entry}</p188:authorLst>")

            counter = 0
            found_cmt = False
            info_map = {item.filename: item for item in zin.infolist()}
            for fname in sorted(info_map.keys()):
                item = info_map[fname]
                content = zin.read(fname)
                if fname == "ppt/authors.xml" and authors_xml:
                    zout.writestr(item, authors_xml.encode("utf-8"))
                elif fname.startswith("ppt/comments/modernComment_") and fname.endswith(".xml"):
                    xml_str = content.decode("utf-8")
                    root = ET.fromstring(xml_str)
                    modified = False
                    for cm in root.iter():
                        if cm.tag.endswith("cm") and not cm.tag.endswith("cmLst"):
                            counter += 1
                            cm_id = cm.attrib.get("id", "")
                            is_target = (target_stable and cm_id == target_stable) or (
                                isinstance(comment_id, int) and counter == comment_id
                            )
                            if not is_target or not cm_id:
                                continue

                            target_needle = f'id="{cm_id}"'
                            idx = xml_str.find(target_needle)
                            end_idx = xml_str.find("</p188:cm>", idx) if idx != -1 else -1
                            if idx == -1 or end_idx == -1:
                                continue

                            cm_block = xml_str[idx:end_idx]
                            updated_in_place = False

                            if replace_progress:
                                for rep in cm.iter():
                                    if rep.tag.endswith("reply"):
                                        r_texts = [t.text for t in rep.iter() if t.tag.endswith("t") and t.text]
                                        if _is_bot_progress_reply(" ".join(r_texts).strip()):
                                            rep_id = rep.attrib.get("id", "")
                                            rep_idx = cm_block.find(f'id="{rep_id}"') if rep_id else -1
                                            rep_end = cm_block.find("</p188:reply>", rep_idx) if rep_idx != -1 else -1
                                            if rep_idx != -1 and rep_end != -1:
                                                rep_slice = cm_block[rep_idx:rep_end]
                                                new_rep_slice = re.sub(
                                                    r"<a:t>.*?</a:t>",
                                                    lambda _m: f"<a:t>{escaped_text}</a:t>",
                                                    rep_slice,
                                                    count=1,
                                                    flags=re.DOTALL,
                                                )
                                                cm_block = cm_block[:rep_idx] + new_rep_slice + cm_block[rep_end:]
                                                updated_in_place = True
                                                modified = True
                                                found_cmt = True
                                                break

                            if not updated_in_place:
                                reply_id = "{" + str(uuid.uuid4()).upper() + "}"
                                single_reply_xml = (
                                    f'<p188:reply id="{reply_id}" authorId="{bot_author_id}" created="{now_str}">'
                                    f'<p188:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-SG"/>'
                                    f'<a:t>{escaped_text}</a:t></a:r></a:p></p188:txBody>'
                                    f'</p188:reply>'
                                )
                                if "</p188:replyLst>" in cm_block:
                                    cm_block = cm_block.replace("</p188:replyLst>", f"{single_reply_xml}</p188:replyLst>", 1)
                                    modified = True
                                    found_cmt = True
                                else:
                                    reply_lst_xml = (
                                        f'<p188:replyLst xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main" '
                                        f'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                                        f'{single_reply_xml}</p188:replyLst>'
                                    )
                                    tx_idx = cm_block.find("<p188:txBody>")
                                    if tx_idx != -1:
                                        cm_block = cm_block[:tx_idx] + reply_lst_xml + cm_block[tx_idx:]
                                        modified = True
                                        found_cmt = True

                            if modified:
                                xml_str = xml_str[:idx] + cm_block + xml_str[end_idx:]

                    if modified:
                        zout.writestr(item, xml_str.encode("utf-8"))
                    else:
                        zout.writestr(item, content)
                else:
                    zout.writestr(item, content)

        if found_cmt:
            payload = out_mem.getvalue()
            for attempt in range(3):
                try:
                    with open(path, "wb") as f:
                        f.write(payload)
                    return True
                except PermissionError:
                    if attempt < 2:
                        time.sleep(0.25)
                    else:
                        return False
    except Exception:
        pass
    return False


def _pptx_com_reply(
    pres: Any,
    comment_id: int | str,
    reply_text: str,
    replace_progress: bool = True,
    stable_id: str | None = None,
    match_text: str | None = None,
    match_author: str | None = None,
) -> None:
    """Upsert or append a reply on a PowerPoint COM presentation object.

    OpenXML and COM list comments in different orders, so a position from the OpenXML scan
    can point at another thread. With match_text, only a thread whose comment or reply text
    matches is accepted; otherwise IndexError is raised and nothing is written.
    """
    def _norm(t: Any) -> str:
        return " ".join(str(t or "").replace("\r", " ").split()).lower()

    want = _norm(match_text) if match_text else ""
    if want:
        for slide in pres.Slides:
            for c in slide.Comments:
                texts = [_norm(c.Text)]
                try:
                    texts += [_norm(c.Replies(i).Text) for i in range(1, c.Replies.Count + 1)]
                except Exception:
                    pass
                if want in texts:
                    _pptx_write_reply(pres, c, reply_text, replace_progress)
                    return
        raise IndexError(f"PowerPoint comment with text {match_text[:60]!r} not found")

    counter = 0
    target_cmt = None
    target_stable = stable_id or (comment_id if isinstance(comment_id, str) else None)
    for slide in pres.Slides:
        slide_idx = int(slide.SlideIndex)
        for c in slide.Comments:
            counter += 1
            author = str(c.Author or "").strip()
            date_str = str(c.DateTime) if hasattr(c, "DateTime") else ""
            body_text = str(c.Text or "").strip()
            c_stable = _make_stable_comment_id("pptx", f"Slide {slide_idx}", author, date_str, body_text)
            if (target_stable and c_stable == target_stable) or (isinstance(comment_id, int) and counter == comment_id):
                target_cmt = c
                break
        if target_cmt:
            break

    if target_cmt is None:
        raise IndexError(f"PowerPoint comment id {comment_id} out of range (total: {counter})")
    _pptx_write_reply(pres, target_cmt, reply_text, replace_progress)


def _with_prefix(reply_text: str) -> str:
    """The reply with the bot's "[name]:" prefix, added once."""
    if reply_text.lstrip().lower().startswith(_PROGRESS_PREFIX.lower()):
        return reply_text
    return f"{_PROGRESS_PREFIX} {reply_text}"


def _pptx_write_reply(pres: Any, target_cmt: Any, reply_text: str, replace_progress: bool) -> None:
    to_delete: list[Any] = []
    if hasattr(target_cmt, "Replies"):
        if replace_progress:
            try:
                for r_idx in range(1, target_cmt.Replies.Count + 1):
                    r = target_cmt.Replies(r_idx)
                    if _is_bot_progress_reply(str(r.Text or ""), str(r.Author or "")):
                        to_delete.append(r)
                for r in to_delete:
                    r.Delete()
            except Exception:
                pass
        target_cmt.Replies.Add(100, 100, BOT_NAME, BOT_NAME[:2].upper(), reply_text)
    else:
        base_text = _PROGRESS_STRIP_RE.sub("", target_cmt.Text.strip())
        target_cmt.Text = (base_text.strip() + f"\n{_with_prefix(reply_text)}").strip()

    # A full save of the deck takes seconds. Save the first status reply (it claims the thread)
    # and the final reply; skip saves for timer ticks that only replace an existing status reply.
    if _is_bot_progress_reply(reply_text) and to_delete:
        return
    pres.Save()


def _release_word_comment_focus(app, comment) -> None:
    """Move focus out of a Word comment card.

    Word blocks Save, TrackRevisions and most edits ("comment card is selected in pane")
    while the user's cursor is still in the card they just posted. Selecting the comment's
    own anchor puts the cursor in the main story, next to where the user already was.
    """
    try:
        if app.Selection.StoryType != 1:  # 1 = wdMainTextStory
            comment.Scope.Select()
    except Exception:
        pass


def _save_word_doc(doc, app: Any = None) -> None:
    """Save a Word document in the background without triggering a visible Save dialog.

    When OneDrive AutoSave is active (or the document is read-only), Word already syncs edits
    automatically or would prompt Save As on an explicit Save(), so skip doc.Save().
    """
    try:
        if getattr(doc, "ReadOnly", False) or getattr(doc, "AutoSaveOn", False):
            return
    except Exception:
        pass
    target_app = app or getattr(doc, "Application", None)
    prev_alerts = None
    try:
        if target_app is not None:
            prev_alerts = target_app.DisplayAlerts
            target_app.DisplayAlerts = 0  # wdAlertsNone
    except Exception:
        prev_alerts = None
    try:
        doc.Save()
    except Exception:
        if not getattr(doc, "AutoSaveOn", False):
            raise
    finally:
        if target_app is not None and prev_alerts is not None:
            try:
                target_app.DisplayAlerts = prev_alerts
            except Exception:
                pass


def reply_to_comment(
    file_path: str | Path,
    comment_id: int | str,
    reply_text: str,
    replace_progress: bool = True,
    stable_id: str | None = None,
    match_text: str | None = None,
    match_author: str | None = None,
) -> str:
    path = _normalize_path(file_path)
    ext = path.suffix.lower()
    str_path = str(path)

    def _norm(t: str | None) -> str:
        return " ".join(str(t or "").replace("\r", " ").replace("\x05", " ").split()).lower()

    want_text = _norm(match_text) if match_text else ""
    target_stable = stable_id or (comment_id if isinstance(comment_id, str) else None)
    reply_text = _with_prefix(reply_text)

    with _COM_LOCK:
        if ext in WORD_EXTS:
            app, doc, was_open = _acquire_office_item("Word.Application", "Documents", path)

            try:
                c = None
                if want_text:
                    # Content match first: survives comment deletions that shift positions,
                    # and works with OpenXML paraId stable ids that COM cannot compute.
                    for i in range(1, doc.Comments.Count + 1):
                        cand = doc.Comments(i)
                        try:
                            if hasattr(cand, "Ancestor") and cand.Ancestor is not None:
                                continue
                        except Exception:
                            pass
                        if _norm(cand.Range.Text) != want_text:
                            continue
                        if match_author and _norm(cand.Author) != _norm(match_author):
                            continue
                        c = cand
                        break
                if c is None and target_stable:
                    for i in range(1, doc.Comments.Count + 1):
                        cand = doc.Comments(i)
                        try:
                            if hasattr(cand, "Ancestor") and cand.Ancestor is not None:
                                continue
                        except Exception:
                            pass
                        page_num = 1
                        try:
                            page_num = int(cand.Scope.Information(3))
                        except Exception:
                            pass
                        c_stable = _make_stable_comment_id(
                            "word",
                            f"Page {page_num}",
                            str(cand.Author or ""),
                            str(cand.Date) if hasattr(cand, "Date") else "",
                            str(cand.Range.Text or ""),
                        )
                        if c_stable == target_stable:
                            c = cand
                            break

                if c is None and isinstance(comment_id, int):
                    # Count top-level comments in order (skipping replies in doc.Comments)
                    top_idx = 0
                    for i in range(1, doc.Comments.Count + 1):
                        cand = doc.Comments(i)
                        try:
                            if hasattr(cand, "Ancestor") and cand.Ancestor is not None:
                                continue
                        except Exception:
                            pass
                        top_idx += 1
                        if top_idx == comment_id:
                            c = cand
                            break
                    if c is None and 1 <= comment_id <= doc.Comments.Count:
                        c = doc.Comments(comment_id)

                if c is not None and want_text and _norm(c.Range.Text) != want_text:
                    # Positional fallback hit a different thread: never write into the wrong comment.
                    raise IndexError(f"Word comment '{comment_id}' moved; text no longer matches")
                if c is None:
                    raise IndexError(f"Word comment '{comment_id}' not found")

                def _write_word_reply() -> None:
                    if hasattr(c, "Replies"):
                        updated_in_place = False
                        if replace_progress:
                            try:
                                for r_idx in range(1, c.Replies.Count + 1):
                                    r = c.Replies(r_idx)
                                    if _is_bot_progress_reply(str(r.Range.Text or ""), str(r.Author or "")):
                                        r.Range.Text = reply_text
                                        updated_in_place = True
                                        break
                            except Exception:
                                pass
                        if not updated_in_place:
                            c.Replies.Add(c.Scope, reply_text)
                    else:
                        base_text = _PROGRESS_STRIP_RE.sub("", c.Range.Text.strip())
                        c.Range.Text = (base_text.strip() + f"\n{reply_text}").strip()

                try:
                    _write_word_reply()
                except Exception:
                    _release_word_comment_focus(app, c)
                    _write_word_reply()
                _save_word_doc(doc, app)
                return f"Replied to Word comment #{comment_id} in '{path.name}': '{reply_text}'"
            finally:
                if not was_open:
                    doc.Close(False)
                    app.Quit()

        elif ext in PPT_EXTS:
            # Prefer pure-OpenXML when PPTX is closed (avoids spawning PowerPoint)
            if not _is_in_rot(path):
                if reply_to_pptx_openxml(path, comment_id, reply_text, replace_progress=replace_progress, stable_id=stable_id):
                    return f"Replied to PowerPoint comment #{comment_id} in '{path.name}': '{reply_text}'"

            app, pres, was_open = _acquire_office_item("PowerPoint.Application", "Presentations", path)
            try:
                _pptx_com_reply(pres, comment_id, reply_text, replace_progress=replace_progress, stable_id=stable_id,
                                match_text=match_text, match_author=match_author)
                return f"Replied to PowerPoint comment #{comment_id} in '{path.name}': '{reply_text}'"
            finally:
                if not was_open:
                    pres.Close()
                    app.Quit()

        elif ext in EXCEL_EXTS:
            app, wb, was_open = _acquire_office_item("Excel.Application", "Workbooks", path)

            try:
                counter = 0
                target_threaded = None
                for ws in wb.Sheets:
                    if hasattr(ws, "CommentsThreaded"):
                        for c in ws.CommentsThreaded:
                            counter += 1
                            c_author = str(c.Author.Name if hasattr(c.Author, "Name") else c.Author).strip()
                            c_date = str(c.Date) if hasattr(c, "Date") else ""
                            c_body = str(c.Text() if callable(getattr(c, "Text", None)) else getattr(c, "Text", "")).strip()
                            c_stable = _make_stable_comment_id(
                                "excel", f"Sheet '{ws.Name}', Cell {c.Parent.Address}", c_author, c_date, c_body
                            )
                            if (target_stable and c_stable == target_stable) or (isinstance(comment_id, int) and counter == comment_id):
                                target_threaded = c
                                break
                    if target_threaded:
                        break

                if target_threaded is not None:
                    if replace_progress and hasattr(target_threaded, "Replies"):
                        try:
                            to_delete = [
                                r for r in target_threaded.Replies
                                if _is_bot_progress_reply(
                                    str(r.Text() if callable(getattr(r, "Text", None)) else getattr(r, "Text", "")),
                                    str(r.Author.Name if hasattr(r.Author, "Name") else r.Author),
                                )
                            ]
                            for r in to_delete:
                                r.Delete()
                        except Exception:
                            pass
                    target_threaded.AddReply(reply_text)
                    wb.Save()
                    return f"Replied to Excel threaded comment #{comment_id} in '{path.name}': '{reply_text}'"

                # Legacy comment fallback
                counter_legacy = 0
                for ws in wb.Sheets:
                    if hasattr(ws, "Comments"):
                        for c in ws.Comments:
                            counter_legacy += 1
                            c_body = str(c.Text() if callable(getattr(c, "Text", None)) else getattr(c, "Text", "")).strip()
                            c_stable = _make_stable_comment_id(
                                "excel_legacy", f"Sheet '{ws.Name}', Cell {c.Parent.Address}", str(c.Author or ""), "", c_body
                            )
                            if (target_stable and c_stable == target_stable) or (isinstance(comment_id, int) and counter_legacy == comment_id):
                                formatted_reply = _with_prefix(reply_text)
                                if replace_progress:
                                    cleaned = _PROGRESS_STRIP_RE.sub("", c_body).strip()
                                    new_note = (cleaned + f"\n{formatted_reply}").strip()
                                else:
                                    new_note = c_body + f"\n{formatted_reply}"
                                c.Text(new_note)
                                wb.Save()
                                return f"Appended reply to Excel comment #{comment_id} in '{path.name}': '{reply_text}'"

                raise IndexError(f"Excel comment id {comment_id} not found")
            finally:
                if not was_open:
                    wb.Close(False)
                    app.Quit()

    raise ValueError(f"Unsupported format: {ext}")


class ProgressIndicator:
    """Non-blocking background progress indicator that keeps one comment reply up to date.

    Designed for shared multi-editor documents:
    - Runs on a daemon thread so it never blocks editing or UI threads.
    - Updates one single `[deckwright]: [spinner 3s] ...` reply in place; it adds no further replies.
    - Throttled intervals + transient lock tolerance avoid OneDrive co-authoring thrash.
    """

    _FRAMES = ("⠋", "⠙", "⠹", "⠸", "⠼", "⠴", "⠦", "⠧", "⠇", "⠏")

    def __init__(
        self,
        file_path: str | Path,
        comment_id: int | str,
        initial_stage: str = "Working on your request...",
        interval: float = 3.0,
        stable_id: str | None = None,
        enabled: bool = True,
        match_text: str | None = None,
        match_author: str | None = None,
    ) -> None:
        self.match_text = match_text
        self.match_author = match_author
        self.file_path = _normalize_path(file_path)
        self.comment_id = comment_id
        self.stable_id = stable_id
        self.interval = max(0.5, float(interval))
        self.enabled = enabled
        self._stage = initial_stage
        self._lock = threading.Lock()
        self._stop_event = threading.Event()
        self._wake_event = threading.Event()
        self._thread: threading.Thread | None = None
        self._started_at = 0.0
        self._frame_idx = 0
        self.updates_sent = 0

    def _format_reply(self) -> str:
        elapsed = int(max(0, time.time() - self._started_at))
        mins, secs = divmod(elapsed, 60)
        elapsed_str = f"{mins}m {secs:02d}s" if mins > 0 else f"{secs}s"
        frame = self._FRAMES[self._frame_idx % len(self._FRAMES)]
        self._frame_idx += 1
        with self._lock:
            stage = self._stage
        return f"{_PROGRESS_PREFIX} [{frame} {elapsed_str}] {stage}"

    def _push_reply(self, text: str, replace_progress: bool = True) -> bool:
        try:
            reply_to_comment(
                self.file_path,
                self.comment_id,
                text,
                replace_progress=replace_progress,
                stable_id=self.stable_id,
                **({"match_text": self.match_text, "match_author": self.match_author}
                   if self.match_text else {}),
            )
            self.updates_sent += 1
            return True
        except Exception:
            # Non-blocking: transient OneDrive sync / COM busy errors skip this tick cleanly
            return False

    def _run(self) -> None:
        _switch_to_default_desktop()
        try:
            import pythoncom
            pythoncom.CoInitialize()
        except Exception:
            pythoncom = None

        try:
            while not self._stop_event.is_set():
                tick = time.monotonic()
                self._push_reply(self._format_reply(), replace_progress=True)
                # Fixed rate: the write time counts toward the interval. Wake early on stage change / stop.
                self._wake_event.wait(timeout=max(0.0, self.interval - (time.monotonic() - tick)))
                self._wake_event.clear()
        finally:
            if pythoncom is not None:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass

    def start(self) -> "ProgressIndicator":
        if not self.enabled or self._thread is not None:
            return self
        self._started_at = time.time()
        self._stop_event.clear()
        self._wake_event.clear()
        self._thread = threading.Thread(target=self._run, name="DeckwrightProgressIndicator", daemon=True)
        self._thread.start()
        return self

    def update(self, stage: str) -> None:
        with self._lock:
            self._stage = stage
        self._wake_event.set()

    def stop(self, final_message: str | None = None, wait_timeout: float = 2.0) -> None:
        if self._thread is not None:
            self._stop_event.set()
            self._wake_event.set()
            self._thread.join(timeout=wait_timeout)
            self._thread = None
        if final_message:
            self._push_reply(final_message, replace_progress=True)

    def __enter__(self) -> "ProgressIndicator":
        return self.start()

    def __exit__(self, exc_type, exc_val, exc_tb) -> None:
        if exc_type is not None:
            self.stop(final_message=f"{_PROGRESS_PREFIX} Failed while applying update: {exc_val}")
        else:
            self.stop()


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(errors="replace")
        except Exception:
            pass
    parser = argparse.ArgumentParser(
        prog="deckwright-review", description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--bot-name", help="Name in the reply prefix (default: deckwright)")
    parser.add_argument("--trigger", help="Comma-separated mentions without @ (default: bot,<bot name>)")
    subparsers = parser.add_subparsers(dest="command", required=True)

    # watch command
    watch_parser = subparsers.add_parser("watch", help="Wait for a save that brings a new triggered comment")
    watch_parser.add_argument("file", help="Path to deliverable (.pptx, .docx, .xlsx)")
    watch_parser.add_argument("--interval", type=float, default=1.0, help="Polling interval in seconds")
    watch_parser.add_argument("--timeout", type=float, default=0, help="Optional timeout in seconds (0 = forever)")

    # inspect command
    inspect_parser = subparsers.add_parser("inspect", help="Inspect slide or section contents and comments")
    inspect_parser.add_argument("file", help="Path to deliverable")
    inspect_parser.add_argument("--slide", type=int, help="Slide index to inspect (PPTX)")
    inspect_parser.add_argument("--page", type=int, help="Page number to inspect (Word)")
    inspect_parser.add_argument("--sheet", type=str, help="Sheet name (Excel)")
    inspect_parser.add_argument("--cell", type=str, help="Cell address (Excel)")
    inspect_parser.add_argument("--json", action="store_true", help="Output raw JSON")

    # apply command
    apply_parser = subparsers.add_parser("apply", help="Apply surgical update (small vs major)")
    apply_parser.add_argument("file", help="Path to deliverable")
    apply_parser.add_argument("--slide", type=int, help="Slide index (PPTX)")
    apply_parser.add_argument("--page", type=int, help="Page number (Word)")
    apply_parser.add_argument("--sheet", type=str, help="Sheet name (Excel)")
    apply_parser.add_argument("--cell", type=str, help="Cell address (Excel)")
    apply_parser.add_argument("--mode", choices=["small", "major"], default=None, help="Edit mode: small in-place or major duplicate/hide. Omit to classify with classify_change")
    apply_parser.add_argument("--expect-hash", type=str, default=None, help="Hash of the anchored region taken when the comment was read; mismatch returns conflict")
    apply_parser.add_argument("--find", type=str, help="Text to find for replacement")
    apply_parser.add_argument("--replace", type=str, help="Replacement text")
    apply_parser.add_argument("--content", type=str, help="Full revised content (for major revision)")
    apply_parser.add_argument("--no-hide", action="store_true", help="Do not hide original slide on major edit")
    apply_parser.add_argument("--no-grey", action="store_true", help="Do not grey out original text on major edit")
    apply_parser.add_argument("--comment-id", type=int, help="Comment ID to auto-reply to upon update")
    apply_parser.add_argument("--json", action="store_true", help="Output raw JSON")

    # anchor-hash command
    ah_parser = subparsers.add_parser("anchor-hash", help="Print the hash of an anchored region (closed .docx/.pptx/.xlsx)")
    ah_parser.add_argument("file", help="Path to deliverable")
    ah_parser.add_argument("--slide", type=int, help="Slide index (PPTX)")
    ah_parser.add_argument("--sheet", type=str, help="Sheet name (Excel)")
    ah_parser.add_argument("--cell", type=str, help="Cell or range (Excel)")
    ah_parser.add_argument("--find", type=str, help="Text that anchors the region")

    # reply command
    reply_parser =subparsers.add_parser("reply", help="Add a reply to a comment thread")
    reply_parser.add_argument("file", help="Path to deliverable")
    reply_parser.add_argument("--id", type=int, required=True, help="Comment ID/Index")
    reply_parser.add_argument("--stable-id", type=str, help="Stable comment ID for multi-editor shared documents")
    reply_parser.add_argument("--text", type=str, default="Updated", help="Reply text (default: 'Updated')")

    # progress command
    progress_parser = subparsers.add_parser("progress", help="Post or pulse a non-blocking progress reply on a comment")
    progress_parser.add_argument("file", help="Path to deliverable")
    progress_parser.add_argument("--id", type=int, required=True, help="Comment ID/Index")
    progress_parser.add_argument("--stable-id", type=str, help="Stable comment ID for multi-editor shared documents")
    progress_parser.add_argument("--text", type=str, default="Working on your request...", help="Progress stage message")
    progress_parser.add_argument("--pulse", action="store_true", help="Continuously update spinner reply until --duration")
    progress_parser.add_argument("--interval", type=float, default=3.0, help="Update interval in seconds for --pulse")
    progress_parser.add_argument("--duration", type=float, default=6.0, help="Duration in seconds for --pulse")

    # open command
    open_parser = subparsers.add_parser("open", help="Open deliverable and seek to updated part")
    open_parser.add_argument("file", help="Path to deliverable (.docx, .pptx, .xlsx)")
    open_parser.add_argument("--slide", type=int, help="Slide number to seek to (PPTX)")
    open_parser.add_argument("--page", type=int, help="Page number to seek to (Word)")
    open_parser.add_argument("--search", type=str, help="Text to search and select (Word)")
    open_parser.add_argument("--sheet", type=str, help="Sheet name to activate (Excel)")
    open_parser.add_argument("--cell", type=str, help="Cell reference to scroll to (Excel)")

    # scan command
    scan_parser = subparsers.add_parser("scan", help="Scan deliverable(s) for feedback comments")
    scan_parser.add_argument("file", nargs="?", help="Optional file path to scan")
    scan_parser.add_argument("--all", action="store_true", help="Include already addressed comments")
    scan_parser.add_argument("--mentions", action="store_true", help="Only comments that mention the bot")
    scan_parser.add_argument("--json", action="store_true", help="Output raw JSON")

    # find command
    find_parser = subparsers.add_parser("find", help="Find recently modified deliverables")
    find_parser.add_argument("--limit", type=int, default=5, help="Number of files to return")

    args = parser.parse_args(argv)
    if args.bot_name or args.trigger:
        configure(args.bot_name, args.trigger)

    if args.command == "open":
        msg = open_and_seek(
            args.file,
            slide=args.slide,
            page=args.page,
            search=args.search,
            sheet=args.sheet,
            cell=args.cell,
        )
        print(msg)
        return 0

    elif args.command == "scan":
        targets: list[Path] = []
        if args.file:
            targets.append(_normalize_path(args.file))
        else:
            _switch_to_default_desktop()
            client = _win32com()
            for app_name, col_name in [("Word.Application", "Documents"), ("PowerPoint.Application", "Presentations"), ("Excel.Application", "Workbooks")]:
                if client is None:
                    break
                try:
                    active_app = client.GetActiveObject(app_name)
                    col = getattr(active_app, col_name, None)
                    if col:
                        for item in col:
                            fn = getattr(item, "FullName", None)
                            if fn and Path(fn).is_file():
                                targets.append(Path(fn))
                except Exception:
                    pass

            if not targets:
                targets = find_recent_deliverables(limit=3)

        if not targets:
            print("No deliverable files found to scan.")
            return 0

        all_comments: list[dict[str, Any]] = []
        for t in targets:
            try:
                cmts = scan_comments(t, only_triggered=args.mentions)
                all_comments.extend(cmts)
            except Exception as e:
                print(f"Warning: could not scan {t}: {e}", file=sys.stderr)

        if not args.all:
            pending = [c for c in all_comments if c["status"] == "PENDING"]
        else:
            pending = all_comments

        if args.json:
            print(json.dumps(pending, indent=2))
            return 0

        if not pending:
            print("No pending feedback comments found.")
            return 0

        print(f"=== Found {len(pending)} feedback comment(s){' that mention the bot' if args.mentions else ''} ===")
        by_file: dict[str, list[dict[str, Any]]] = {}
        for c in pending:
            by_file.setdefault(c["file"], []).append(c)

        for fname, cmts in by_file.items():
            print(f"\n[{fname}] ({len(cmts)} comment{'s' if len(cmts) > 1 else ''}):")
            for c in cmts:
                loc = c.get("location", "")
                author = c.get("author", "Unknown")
                text = c.get("text", "")
                scope = c.get("scope", "")
                scope_str = f" | Quote: \"{scope}\"" if scope else ""
                tag = " [mention]" if c.get("has_trigger") else ""
                print(f"  - #{c['id']} ({loc}){tag} | {author}: \"{text}\"{scope_str}")
                if c.get("replies"):
                    for r in c["replies"]:
                        print(f"      -> Reply [{r['author']}]: \"{r['text']}\"")
        return 0

    elif args.command == "inspect":
        data = inspect_deliverable(
            args.file,
            slide=args.slide,
            page=args.page,
            sheet=args.sheet,
            cell=args.cell,
        )
        if args.json:
            print(json.dumps(data, indent=2))
        else:
            print(f"=== Inspection of {data.get('file')} ===")
            if data.get("type") == "pptx":
                print(f"Slide: {data.get('slide')}/{data.get('total_slides')} (Hidden: {data.get('is_hidden')})")
                print("Shapes:")
                for s in data.get("shapes", []):
                    print(f"  - [{s['name']}]: {s['text'][:100]}")
                print(f"Comments on slide: {len(data.get('comments', []))}")
                for c in data.get("comments", []):
                    print(f"  - {c['author']}: {c['text']}")
            elif data.get("type") == "word":
                print(f"Page: {data.get('page')}")
                print("Paragraphs:")
                for p in data.get("paragraphs", []):
                    grey_tag = " [GREYED]" if p.get("is_grey") else ""
                    print(f"  -{grey_tag} {p['text'][:120]}")
                print(f"Comments on page: {len(data.get('comments', []))}")
                for c in data.get("comments", []):
                    print(f"  - {c['author']}: {c['text']}")
            elif data.get("type") == "excel":
                print(f"Sheet: {data.get('sheet')}")
                print("Rows:")
                for r in data.get("rows", []):
                    grey_tag = " [GREYED]" if r.get("is_grey") else ""
                    vals = ", ".join(f"C{cell['col']}={cell['val']}" for cell in r.get("cells", []))
                    print(f"  - Row {r['row']}{grey_tag}: {vals[:120]}")
                print(f"Comments on sheet: {len(data.get('comments', []))}")
                for c in data.get("comments", []):
                    print(f"  - {c.get('author', '')}: {c.get('text', '')}")
        return 0

    elif args.command == "anchor-hash":
        res = anchor_hash_offline(args.file, slide=args.slide, sheet=args.sheet, cell=args.cell, find=args.find)
        print(json.dumps(res))
        return 0

    elif args.command == "apply":
        res = apply_surgical_edit(
            args.file,
            slide=args.slide,
            page=args.page,
            sheet=args.sheet,
            cell=args.cell,
            mode=args.mode,
            find=args.find,
            replace=args.replace,
            content=args.content,
            hide_original=not args.no_hide,
            grey_original=not args.no_grey,
            comment_id=args.comment_id,
            expected_hash=args.expect_hash,
        )
        if args.json:
            print(json.dumps(res, indent=2))
        else:
            status = res.get("status", "unknown")
            action = res.get("action", "")
            detail = res.get("detail", "")
            print(f"Status: {status}")
            if action:
                print(f"Action: {action}")
            if detail:
                print(f"Detail: {detail}")
            if res.get("comment_replied"):
                print(f"Replied to comment #{res['comment_replied']}")
            if res.get("reply_error"):
                print(f"Reply not posted: {res['reply_error']}")
        return 0

    elif args.command == "watch":
        p = _normalize_path(args.file)
        return watch_deliverable(p, poll_interval=args.interval, timeout=args.timeout)

    elif args.command == "reply":
        msg = reply_to_comment(args.file, args.id, args.text, stable_id=args.stable_id)
        print(msg)
        return 0

    elif args.command == "progress":
        if args.pulse:
            with ProgressIndicator(
                args.file,
                args.id,
                initial_stage=args.text,
                interval=args.interval,
                stable_id=args.stable_id,
            ):
                time.sleep(max(0.1, args.duration))
            print(f"Progress indicator pulsed for {args.duration}s on comment #{args.id}.")
        else:
            msg = reply_to_comment(
                args.file,
                args.id,
                f"{_PROGRESS_PREFIX} {args.text}",
                replace_progress=True,
                stable_id=args.stable_id,
            )
            print(msg)
        return 0

    elif args.command == "find":
        deliverables = find_recent_deliverables(args.limit)
        for d in deliverables:
            print(_display_path(d))
        return 0

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
