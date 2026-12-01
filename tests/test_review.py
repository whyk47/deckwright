"""Tests for deckwright.review.cli.

Tests marked `com` drive Microsoft Office through pywin32. pytest leaves them out by
default; run them with `pytest -m com` on Windows with Office.
"""

from __future__ import annotations

import tempfile
from pathlib import Path

import pytest
import pptx
from pptx.util import Inches

from deckwright.review import cli
from deckwright.review.cli import (
    SUPPORTED_EXTS,
    ProgressIndicator,
    _normalize_path,
    apply_edit_offline,
    apply_surgical_edit,
    classify_change,
    find_recent_deliverables,
    has_trigger,
    inspect_deliverable,
    reply_to_comment,
    scan_comments,
)


def office_client():
    """win32com.client, or skip where pywin32 is not installed."""
    return pytest.importorskip("win32com.client")


def test_supported_extensions():
    assert ".docx" in SUPPORTED_EXTS
    assert ".pptx" in SUPPORTED_EXTS
    assert ".xlsx" in SUPPORTED_EXTS


def test_normalize_path_invalid():
    with pytest.raises(FileNotFoundError):
        _normalize_path("non_existent_file.pptx")


def test_find_recent_deliverables(tmp_path, monkeypatch):
    monkeypatch.delenv("DECKWRIGHT_ROOT", raising=False)
    monkeypatch.chdir(tmp_path)
    for name in ("a.pptx", "b.docx", "c.xlsx", "~$a.pptx", "notes.txt"):
        (tmp_path / name).write_bytes(b"x")
    found = find_recent_deliverables(limit=10)
    assert sorted(p.name for p in found) == ["a.pptx", "b.docx", "c.xlsx"]


def test_pptx_surgical_edit_small_and_conflict():
    with tempfile.TemporaryDirectory() as tmpdir:
        deck_path = Path(tmpdir) / "test_deck.pptx"
        prs = pptx.Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        tx = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(2))
        tx.text_frame.text = "Baseline Proposition Alpha"
        prs.save(str(deck_path))

        # 1. Successful small in-place edit
        res = apply_surgical_edit(
            deck_path,
            slide=1,
            mode="small",
            find="Proposition Alpha",
            replace="Proposition Beta",
        )
        assert res["status"] == "applied"
        assert "Replaced 'Proposition Alpha' with 'Proposition Beta'" in res["action"]

        # 2. Conflict detection: target string not found because user edited it
        conflict_res = apply_surgical_edit(
            deck_path,
            slide=1,
            mode="small",
            find="NonExistentString",
            replace="ShouldNotApply",
        )
        assert conflict_res["status"] == "conflict"
        assert "User text left untouched" in conflict_res["action"]


def test_pptx_surgical_edit_major():
    with tempfile.TemporaryDirectory() as tmpdir:
        deck_path = Path(tmpdir) / "test_major_deck.pptx"
        prs = pptx.Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        tx = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(2))
        tx.text_frame.text = "Original Slide 1 text"
        prs.save(str(deck_path))

        # Major mode: duplicates slide, hides original
        res = apply_surgical_edit(
            deck_path,
            slide=1,
            mode="major",
            content="Completely overhauled Slide 2 text",
            hide_original=True,
        )
        assert res["status"] == "applied"
        assert res["mode"] == "major"
        assert res["original_slide"] == 1
        assert res["hidden_original"] is True
        assert res["new_slide"] == 2

        # Verify inspection
        insp = inspect_deliverable(deck_path, slide=1)
        assert insp["is_hidden"] is True
        assert insp["total_slides"] == 2


@pytest.mark.com
def test_pptx_surgical_edit_while_open():
    win32com = office_client()
    with tempfile.TemporaryDirectory() as tmpdir:
        deck_path = Path(tmpdir) / "test_open_deck.pptx"
        prs = pptx.Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        tx = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(2))
        tx.text_frame.text = "Proposition Alpha Live"
        prs.save(str(deck_path))

        app = win32com.DispatchEx("PowerPoint.Application")
        try:
            pres = app.Presentations.Open(str(deck_path), False, False, False)
            pres.Slides(1).Comments.Add(100, 100, "Reviewer", "R", "@bot please refine proposition")

            # 1. Apply small edit while presentation is held OPEN in PowerPoint COM
            res_small = apply_surgical_edit(
                deck_path,
                slide=1,
                mode="small",
                find="Proposition Alpha",
                replace="Proposition Gamma",
            )
            assert res_small["status"] == "applied"
            # Verify live in-memory presentation canvas updated directly
            live_text = pres.Slides(1).Shapes(1).TextFrame.TextRange.Text
            assert "Proposition Gamma Live" in live_text

            # 2. Apply major edit while open
            res_major = apply_surgical_edit(
                deck_path,
                slide=1,
                mode="major",
                content="Overhauled Proposition Delta",
                hide_original=True,
            )
            assert res_major["status"] == "applied"
            assert pres.Slides.Count == 2
            assert pres.Slides(1).SlideShowTransition.Hidden == -1

            # 3. Reply to comment while open
            reply_res = reply_to_comment(deck_path, 1, "Refined proposition successfully")
            assert "Replied to PowerPoint comment #1" in reply_res
            cmt = pres.Slides(1).Comments(1)
            if hasattr(cmt, "Replies") and cmt.Replies.Count > 0:
                assert "Refined proposition successfully" in cmt.Replies(1).Text
            else:
                assert "Refined proposition successfully" in cmt.Text
        finally:
            try:
                pres.Close()
            except Exception:
                pass
            try:
                app.Quit()
            except Exception:
                pass


@pytest.mark.com
def test_word_surgical_edit_while_open():
    win32com = office_client()
    with tempfile.TemporaryDirectory() as tmpdir:
        doc_path = Path(tmpdir) / "test_open_doc.docx"
        app = win32com.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = False
        try:
            doc = app.Documents.Add()
            doc.Content.Text = "Executive Summary Baseline\rSecond Paragraph Data"
            doc.Comments.Add(doc.Paragraphs(1).Range, "@bot rephrase executive summary")
            doc.SaveAs(str(doc_path))

            # 1. Small edit while document is open
            res_small = apply_surgical_edit(
                doc_path,
                page=1,
                mode="small",
                find="Baseline",
                replace="Advanced",
            )
            assert res_small["status"] == "applied"
            assert "Executive Summary Advanced" in doc.Content.Text

            # 2. Major edit while document is open
            res_major = apply_surgical_edit(
                doc_path,
                page=1,
                mode="major",
                content="Overhauled Section Analysis",
                grey_original=True,
            )
            assert res_major["status"] == "applied"
            # Verify original paragraph is greyed out
            assert int(doc.Paragraphs(1).Range.Font.Color) == 8421504
            assert "Overhauled Section Analysis" in doc.Content.Text

            # 3. Reply while open
            reply_res = reply_to_comment(doc_path, 1, "Addressed executive summary comment")
            assert "Replied to Word comment #1" in reply_res
            c = doc.Comments(1)
            if hasattr(c, "Replies") and c.Replies.Count > 0:
                assert "Addressed executive summary comment" in c.Replies(1).Range.Text
            else:
                assert "Addressed executive summary comment" in c.Range.Text
        finally:
            try:
                doc.Close(False)
            except Exception:
                pass
            try:
                app.Quit()
            except Exception:
                pass


@pytest.mark.com
def test_excel_surgical_edit_while_open():
    win32com = office_client()
    with tempfile.TemporaryDirectory() as tmpdir:
        wb_path = Path(tmpdir) / "test_open_wb.xlsx"
        app = win32com.DispatchEx("Excel.Application")
        app.Visible = False
        app.DisplayAlerts = False
        try:
            wb = app.Workbooks.Add()
            ws = wb.Sheets(1)
            ws.Cells(1, 1).Value = "Metric"
            ws.Cells(1, 2).Value = "Value"
            ws.Cells(2, 1).Value = "Revenue"
            ws.Cells(2, 2).Value = 5000
            # Add legacy comment
            ws.Cells(2, 2).AddComment("@bot verify revenue metric")
            wb.SaveAs(str(wb_path))

            # 1. Small edit while workbook is open
            res_small = apply_surgical_edit(
                wb_path,
                sheet=ws.Name,
                cell="B2",
                mode="small",
                find="5000",
                replace="6500",
            )
            assert res_small["status"] == "applied"
            assert ws.Range("B2").Value == 6500.0

            # 2. Major edit while workbook is open (greys only B2, revised value to the right)
            res_major = apply_surgical_edit(
                wb_path,
                sheet=ws.Name,
                cell="B2",
                mode="major",
                content=7200,
                grey_original=True,
            )
            assert res_major["status"] == "applied"
            assert int(ws.Range("B2").Font.Color) == 8421504
            assert int(ws.Range("A2").Font.Color) != 8421504
            assert ws.Cells(2, 4).Value == 7200.0

            # 3. Reply to comment while open
            reply_res = reply_to_comment(wb_path, 1, "Updated revenue to 7200")
            assert "Excel" in reply_res
        finally:
            try:
                wb.Close(False)
            except Exception:
                pass
            try:
                app.Quit()
            except Exception:
                pass


@pytest.mark.com
def test_inspect_deliverable_excel():
    win32com = office_client()
    with tempfile.TemporaryDirectory() as tmpdir:
        wb_path = Path(tmpdir) / "test_inspect.xlsx"
        app = win32com.DispatchEx("Excel.Application")
        app.Visible = False
        app.DisplayAlerts = False
        try:
            wb = app.Workbooks.Add()
            ws = wb.Sheets(1)
            ws.Cells(1, 1).Value = "Heading"
            ws.Cells(2, 1).Value = "Superseded"
            ws.Rows(2).Font.Color = 8421504
            wb.SaveAs(str(wb_path))
        finally:
            wb.Close(False)
            app.Quit()

        insp = inspect_deliverable(wb_path)
        assert insp["type"] == "excel"
        assert len(insp["rows"]) >= 2
        assert insp["rows"][1]["is_grey"] is True


@pytest.mark.com
def test_progress_indicator_multi_editor_word_and_stable_id():
    import time
    win32com = office_client()

    with tempfile.TemporaryDirectory() as tmpdir:
        doc_path = Path(tmpdir) / "shared_multi_editor.docx"
        app = win32com.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = False
        try:
            doc = app.Documents.Add()
            doc.Content.Text = "First Editor Section\rSecond Editor Section"
            c1 = doc.Comments.Add(doc.Paragraphs(1).Range, "Alice note: check phrasing")
            c1.Author = "Alice"
            c2 = doc.Comments.Add(doc.Paragraphs(2).Range, "@bot tighten second section")
            c2.Author = "Bob"
            doc.SaveAs(str(doc_path))

            cmts = scan_comments(doc_path, only_triggered=True)
            assert len(cmts) == 1
            bob_cmt = cmts[0]
            assert bob_cmt["author"] == "Bob"
            assert bob_cmt["stable_id"].startswith("word:")

            # Start non-blocking progress indicator targeting Bob's comment by stable_id
            t0 = time.time()
            prog = ProgressIndicator(
                doc_path,
                bob_cmt["id"],
                initial_stage="Inspecting Section 2...",
                interval=0.5,
                stable_id=bob_cmt["stable_id"],
            ).start()
            assert (time.time() - t0) < 1.0  # Must return immediately (non-blocking)

            time.sleep(0.7)
            prog.update("Drafting replacement...")
            time.sleep(0.7)

            # While running, scan_comments should see IN_PROGRESS and only 1 bot reply
            mid_cmts = scan_comments(doc_path, only_triggered=True)
            assert mid_cmts[0]["status"] == "IN_PROGRESS"
            if hasattr(c2, "Replies"):
                assert c2.Replies.Count == 1
                assert str(c2.Replies(1).Range.Text).startswith("[deckwright]: [")

            # Simulate another human editor (Alice) deleting Comment #1 concurrently!
            c1.Delete()
            doc.Save()

            # Stop with final message using Bob's original positional id=2 + stable_id;
            # stable_id must still find Bob's comment even though it shifted to index #1.
            prog.stop(final_message="Updated: Tightened second section.")

            after_cmts = scan_comments(doc_path, only_triggered=True)
            assert len(after_cmts) == 1
            assert after_cmts[0]["status"] == "ADDRESSED"
            if hasattr(c2, "Replies"):
                assert c2.Replies.Count == 1
                assert "Updated: Tightened second section." in c2.Replies(1).Range.Text
        finally:
            try:
                doc.Close(False)
            except Exception:
                pass
            try:
                app.Quit()
            except Exception:
                pass


def test_progress_indicator_multi_editor_pptx_openxml():
    import io
    import time
    import zipfile

    with tempfile.TemporaryDirectory() as tmpdir:
        deck_path = Path(tmpdir) / "shared_modern_comments.pptx"
        prs = pptx.Presentation()
        prs.slides.add_slide(prs.slide_layouts[6])
        prs.save(str(deck_path))

        # Inject modern comments XML with two human editors (Alice & Bob)
        # where Alice already has a human reply on Bob's comment
        authors_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p188:authorLst xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main">'
            '<p188:author id="{A-ALICE}" name="Alice" initials="AL" userId="alice" providerId="None"/>'
            '<p188:author id="{A-BOB}" name="Bob" initials="BO" userId="bob" providerId="None"/>'
            '</p188:authorLst>'
        )
        mc_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p188:cmLst xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main" '
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<p188:cm id="{CM-1}" authorId="{A-ALICE}" created="2025-01-15T01:00:00.000Z">'
            '<p188:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Alice human-only note</a:t></a:r></a:p></p188:txBody>'
            '</p188:cm>'
            '<p188:cm id="{CM-2}" authorId="{A-BOB}" created="2025-01-15T01:01:00.000Z">'
            '<p188:replyLst>'
            '<p188:reply id="{REP-ALICE}" authorId="{A-ALICE}" created="2025-01-15T01:02:00.000Z">'
            '<p188:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Agree with Bob</a:t></a:r></a:p></p188:txBody>'
            '</p188:reply>'
            '</p188:replyLst>'
            '<p188:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>@bot &amp; team: polish KPI</a:t></a:r></a:p></p188:txBody>'
            '</p188:cm>'
            '</p188:cmLst>'
        )

        buf = io.BytesIO()
        with zipfile.ZipFile(deck_path, "r") as zin, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                zout.writestr(item, zin.read(item.filename))
            zout.writestr("ppt/authors.xml", authors_xml.encode("utf-8"))
            zout.writestr("ppt/comments/modernComment_1.xml", mc_xml.encode("utf-8"))
        deck_path.write_bytes(buf.getvalue())

        cmts = scan_comments(deck_path, only_triggered=True)
        assert len(cmts) == 1
        assert cmts[0]["stable_id"] == "{CM-2}"

        with ProgressIndicator(
            deck_path,
            cmts[0]["id"],
            initial_stage="Inspecting Slide 1...",
            interval=0.5,
            stable_id="{CM-2}",
        ) as prog:
            time.sleep(0.7)
            prog.update("Refining KPI & layout...")
            time.sleep(0.7)

            mid = scan_comments(deck_path, only_triggered=True)
            assert mid[0]["status"] == "IN_PROGRESS"
            # Alice's reply preserved + exactly 1 bot progress reply
            assert len(mid[0]["replies"]) == 2
            assert mid[0]["replies"][0]["text"] == "Agree with Bob"
            assert mid[0]["replies"][1]["text"].startswith("[deckwright]: [")

        prog.stop(final_message="Updated: KPI & layout polished.")

        done = scan_comments(deck_path, only_triggered=True)
        assert done[0]["status"] == "ADDRESSED"
        assert len(done[0]["replies"]) == 2
        assert done[0]["replies"][0]["text"] == "Agree with Bob"
        assert "Updated: KPI & layout polished." in done[0]["replies"][1]["text"]


@pytest.mark.com
def test_progress_indicator_while_open_pptx_and_excel():
    import time
    win32com = office_client()

    with tempfile.TemporaryDirectory() as tmpdir:
        # 1. Open PPTX COM
        deck_path = Path(tmpdir) / "open_progress.pptx"
        prs = pptx.Presentation()
        prs.slides.add_slide(prs.slide_layouts[6])
        prs.save(str(deck_path))

        ppt_app = win32com.DispatchEx("PowerPoint.Application")
        try:
            pres = ppt_app.Presentations.Open(str(deck_path), False, False, False)
            pres.Slides(1).Comments.Add(100, 100, "Reviewer", "R", "@bot update title")
            pres.Save()

            with ProgressIndicator(deck_path, 1, initial_stage="Reading slide...", interval=0.5) as prog:
                time.sleep(0.7)
                prog.update("Applying title edit...")
                time.sleep(0.7)
            prog.stop(final_message="Updated: Title refreshed.")

            cmt = pres.Slides(1).Comments(1)
            if hasattr(cmt, "Replies"):
                assert cmt.Replies.Count == 1
                assert "Updated: Title refreshed." in cmt.Replies(1).Text
        finally:
            try:
                pres.Close()
            except Exception:
                pass
            try:
                ppt_app.Quit()
            except Exception:
                pass

        # 2. Open Excel COM
        wb_path = Path(tmpdir) / "open_progress.xlsx"
        xl_app = win32com.DispatchEx("Excel.Application")
        xl_app.Visible = False
        xl_app.DisplayAlerts = False
        try:
            wb = xl_app.Workbooks.Add()
            ws = wb.Sheets(1)
            ws.Cells(1, 1).Value = 100
            ws.Cells(1, 1).AddComment("@bot check assumption")
            wb.SaveAs(str(wb_path))

            with ProgressIndicator(wb_path, 1, initial_stage="Checking formula...", interval=0.5) as prog:
                time.sleep(0.7)
            prog.stop(final_message="Updated: Verified assumption.")

            note_text = ws.Cells(1, 1).Comment.Text()
            assert "⏳" not in note_text
            assert "Updated: Verified assumption." in note_text
        finally:
            try:
                wb.Close(False)
            except Exception:
                pass
            try:
                xl_app.Quit()
            except Exception:
                pass


@pytest.mark.com
def test_inspect_word_reports_compatibility_mode_and_tables():
    win32com = office_client()

    with tempfile.TemporaryDirectory() as tmpdir:
        doc_path = Path(tmpdir) / "compat_check.docx"
        app = win32com.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = False
        try:
            doc = app.Documents.Add()
            doc.Content.Text = "Header paragraph\r"
            doc.Tables.Add(doc.Paragraphs(2).Range, 2, 2)
            doc.SaveAs(str(doc_path))
        finally:
            try:
                doc.Close(False)
            except Exception:
                pass
            try:
                app.Quit()
            except Exception:
                pass

        insp = inspect_deliverable(doc_path, page=1)
        assert insp["type"] == "word"
        assert isinstance(insp["compatibility_mode"], int)
        assert isinstance(insp["is_compatibility_mode"], bool)
        assert insp["table_count"] == 1


def test_pptx_write_reply_skips_save_on_progress_tick():
    from unittest import mock
    from deckwright.review.cli import _pptx_write_reply

    pres = mock.MagicMock()
    old_progress = mock.MagicMock()
    old_progress.Text = "[deckwright]: [⠋ 1s] Reading..."
    old_progress.Author = "deckwright"

    replies = mock.MagicMock()
    replies.Count = 1
    replies.side_effect = lambda idx: old_progress

    cmt = mock.MagicMock()
    cmt.Replies = replies

    _pptx_write_reply(pres, cmt, "[deckwright]: [⠙ 2s] Reading...", replace_progress=True)
    old_progress.Delete.assert_called_once()
    replies.Add.assert_called_once()
    pres.Save.assert_not_called()

    _pptx_write_reply(pres, cmt, "[deckwright]: Updated: done.", replace_progress=True)
    pres.Save.assert_called_once()


# ------------------------------------------------------------ closed files, no Office

def test_trigger_mentions():
    assert has_trigger("@bot tighten this")
    assert has_trigger("Please check, @DeckWright")
    assert not has_trigger("mail team@bot.example")
    assert not has_trigger("@bottle")


def test_bot_name_and_triggers_are_configurable(monkeypatch):
    monkeypatch.delenv("DECKWRIGHT_TRIGGERS", raising=False)
    monkeypatch.delenv("DECKWRIGHT_BOT_NAME", raising=False)
    try:
        cli.configure("helper")
        assert has_trigger("@helper please")
        assert not has_trigger("@deckwright please")
        assert cli._with_prefix("Done") == "[helper]: Done"
        assert cli._with_prefix("[helper]: Done") == "[helper]: Done"
        cli.configure(triggers="@fix")
        assert has_trigger("@fix this")
        assert not has_trigger("@bot this")
    finally:
        cli.configure()


def test_classify_change():
    old = "Revenue grew in the north region last year"
    assert classify_change(old, "Revenue grew in the south region last year") == "small"
    assert classify_change(old, "Costs fell everywhere else") == "major"
    assert classify_change(old, old + "\nA second paragraph") == "major"


def test_docx_offline_small_conflict_and_major(tmp_path):
    import docx

    path = tmp_path / "note.docx"
    doc = docx.Document()
    doc.add_paragraph("Revenue grew quickly in the north region")
    doc.save(str(path))

    res = apply_edit_offline(path, find="quickly", replace="slowly")
    assert (res["status"], res["mode"]) == ("applied", "small")

    before = path.read_bytes()
    assert apply_edit_offline(path, find="quickly", replace="fast")["status"] == "conflict"
    assert path.read_bytes() == before

    res = apply_edit_offline(path, mode="major", find="Revenue", content="A new statement")
    assert (res["status"], res["mode"]) == ("applied", "major")
    paragraphs = docx.Document(str(path)).paragraphs
    assert paragraphs[0].text == "Revenue grew slowly in the north region"
    assert str(paragraphs[0].runs[0].font.color.rgb) == "808080"
    assert paragraphs[1].text == "[Revised]: A new statement"


def test_xlsx_offline_major_keeps_the_original_and_reports_dependents(tmp_path):
    import openpyxl

    path = tmp_path / "model.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"], ws["B1"], ws["B2"] = "Revenue", 100, "=B1*2"
    wb.save(str(path))

    res = apply_edit_offline(path, cell="B1", mode="major", content="120")
    assert res["status"] == "applied"
    assert res["greyed_cells"] == ["B1"]
    assert res["dependents"] == {"B1": ["B2"]}
    ws = openpyxl.load_workbook(str(path)).active
    assert ws["B1"].value == 100
    assert ws["C1"].value == "120"
    assert ws["B1"].font.color.rgb == "FF808080"


def test_xlsx_comments_are_read_without_office(tmp_path):
    import openpyxl
    from openpyxl.comments import Comment

    path = tmp_path / "model.xlsx"
    wb = openpyxl.Workbook()
    wb.active["A1"] = 100
    wb.active["A1"].comment = Comment("@bot check this figure", "Reviewer")
    wb.active["A2"] = 200
    wb.active["A2"].comment = Comment("A note for people", "Reviewer")
    wb.save(str(path))

    assert len(scan_comments(path)) == 2
    called = scan_comments(path, only_triggered=True)
    assert [(c["cell"], c["author"], c["status"]) for c in called] == [("A1", "Reviewer", "PENDING")]
