"""
comlock.py - one PowerPoint COM session at a time across processes.

Two processes driving PowerPoint at once can crash it, and parallel builds may render and
verify at the same time. Every COM user takes this lock first; the others wait for it
instead of opening a second session on the shared PowerPoint instance. Windows only.
"""

import msvcrt
import tempfile
import time
from contextlib import contextmanager
from pathlib import Path

LOCK = Path(tempfile.gettempdir()) / "deck-powerpoint-com.lock"


@contextmanager
def powerpoint(timeout=900, poll=0.5):
    """Hold the PowerPoint lock for the block. Raises TimeoutError after `timeout` seconds."""
    LOCK.touch(exist_ok=True)
    fh = open(LOCK, "r+b")
    deadline = time.time() + timeout
    try:
        while True:
            try:
                fh.seek(0)
                msvcrt.locking(fh.fileno(), msvcrt.LK_NBLCK, 1)
                break
            except OSError:
                if time.time() > deadline:
                    raise TimeoutError("PowerPoint is busy in another process (lock %s held for %ds)"
                                       % (LOCK, timeout))
                time.sleep(poll)
        yield
    finally:
        try:
            fh.seek(0)
            msvcrt.locking(fh.fileno(), msvcrt.LK_UNLCK, 1)
        except OSError:
            pass
        fh.close()
