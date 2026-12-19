"""One writer at a time in a workspace folder.

With a team on one server, two people can change deals in the same second. Every read-modify-write of deals.json,
team.json or activity.jsonl holds this lock: a lock per folder inside this process (threads) plus an OS file lock on
`<workspace>/.oyu.lock` (several server processes on one folder). No web framework here.
"""

from __future__ import annotations

import os
import threading
from contextlib import contextmanager
from pathlib import Path

_LOCKS: dict[str, threading.RLock] = {}
_GUARD = threading.Lock()
_HELD = threading.local()  # folders this thread already holds, so nested calls don't wait on themselves


def _thread_lock(root: Path) -> threading.RLock:
    key = str(root.resolve())
    with _GUARD:
        return _LOCKS.setdefault(key, threading.RLock())


@contextmanager
def locked(root: str | os.PathLike):
    root = Path(root)
    root.mkdir(parents=True, exist_ok=True)
    key = str(root.resolve())
    held = getattr(_HELD, "keys", None)
    if held is None:
        held = _HELD.keys = {}
    lk = _thread_lock(root)
    with lk:
        if held.get(key):
            held[key] += 1
            try:
                yield
            finally:
                held[key] -= 1
            return
        f = open(root / ".oyu.lock", "a+b")
        try:
            _os_lock(f)
            held[key] = 1
            try:
                yield
            finally:
                held.pop(key, None)
                _os_unlock(f)
        finally:
            f.close()


if os.name == "nt":  # pragma: no cover - Windows
    import msvcrt

    def _os_lock(f) -> None:
        f.seek(0)
        while True:
            try:
                msvcrt.locking(f.fileno(), msvcrt.LK_LOCK, 1)
                return
            except OSError:
                continue

    def _os_unlock(f) -> None:
        f.seek(0)
        msvcrt.locking(f.fileno(), msvcrt.LK_UNLCK, 1)
else:
    import fcntl

    def _os_lock(f) -> None:
        fcntl.flock(f.fileno(), fcntl.LOCK_EX)

    def _os_unlock(f) -> None:
        fcntl.flock(f.fileno(), fcntl.LOCK_UN)
