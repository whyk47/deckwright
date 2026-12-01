"""Shared fixtures.

Only tests marked `com` may reach Microsoft Office. For every other test the pywin32
modules are made unimportable, so a headless run never starts Word, PowerPoint or Excel,
also on a machine that has them.
"""

import sys

import pytest

PYWIN32 = ("win32com", "win32com.client", "pythoncom", "win32con", "win32file", "win32service")


@pytest.fixture(autouse=True)
def isolate(request, monkeypatch, tmp_path):
    monkeypatch.setenv("DECKWRIGHT_STATE_DIR", str(tmp_path / "state"))
    if request.node.get_closest_marker("com") is None:
        for name in PYWIN32:
            monkeypatch.setitem(sys.modules, name, None)
