"""File operations that differ between Windows and POSIX, for several processes."""

from __future__ import annotations

import os
import shutil
import time
from collections.abc import Callable, Iterable
from pathlib import Path
from typing import IO, TypeVar

T = TypeVar("T")


def try_lock(stream: IO[bytes]) -> bool:
    """Lock an open file for this process, or say that another one holds it.

    The lock ends when the file is closed, however the process ends.
    """
    try:
        if os.name == "nt":
            import msvcrt

            # Windows locks bytes, not files: the byte must be there.
            if not stream.seek(0, os.SEEK_END):
                stream.write(b"0")
                stream.flush()
            stream.seek(0)
            msvcrt.locking(stream.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl

            fcntl.flock(stream, fcntl.LOCK_EX | fcntl.LOCK_NB)
    except OSError:
        return False
    return True


def once_released(action: Callable[[], T], seconds: float = 2.0) -> T:
    """Do ``action`` on files that something may hold a moment longer.

    Windows reports a job as empty before the handles of its processes are
    closed, and a scanner can open a file that was just written. Reading,
    deleting or replacing it then fails with a sharing violation or a denied
    access that clears by itself. Any other failure, and one that lasts, is raised.
    """
    deadline = time.monotonic() + seconds
    while True:
        try:
            return action()
        except PermissionError as exc:
            # Opening a file, unlike deleting or replacing one, gives no winerror.
            held = os.name == "nt" and getattr(exc, "winerror", None) in {None, 5, 32}
            if not held or time.monotonic() >= deadline:
                raise
            time.sleep(0.02)


def delete_released(paths: Iterable[Path], seconds: float = 2.0) -> None:
    """Delete files and folders, waiting a moment for what still holds them."""
    deadline = time.monotonic() + seconds
    for path in paths:

        def delete(path=path):
            if path.is_dir():
                shutil.rmtree(path)
            else:
                path.unlink(missing_ok=True)

        once_released(delete, deadline - time.monotonic())


def long_path(path: Path) -> Path:
    """The absolute path, usable past the 260 characters of legacy Windows."""
    path = path.resolve()
    raw = str(path)
    if os.name != "nt" or raw.startswith("\\\\?\\"):
        return path
    # The explicit prefix works without registry edits.
    return Path("\\\\?\\UNC\\" + raw[2:] if raw.startswith("\\\\") else "\\\\?\\" + raw)
