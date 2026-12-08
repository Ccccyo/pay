"""Keep the demo's file-based state in a private, shared Vercel Blob store.

The existing workflow reads local paths. Each request starts from the shared
snapshot and writes only changed files back before returning to the browser.
"""

import hashlib
import shutil
import threading
from pathlib import Path

from flask import g


PREFIX = "pre-payroll-demo/v1/"
_LOCK = threading.RLock()


def _files(data):
    return {str(path.relative_to(data)): path for path in data.rglob("*") if path.is_file()}


def _fingerprints(data):
    return {name: hashlib.sha256(path.read_bytes()).digest() for name, path in _files(data).items()}


def load(data: Path):
    """Refresh local request state; publish fictional seeds only for an empty store."""
    from vercel.blob import sync as blob

    _LOCK.acquire()
    g.cloud_lock_held = True
    try:
        objects = list(blob.query_blobs(prefix=PREFIX))
        if not objects:
            for name, path in _files(data).items():
                blob.put_blob(PREFIX + name, path.read_bytes(), access="private",
                              allow_overwrite=True)
        else:
            for folder in data.iterdir():
                if folder.is_dir():
                    shutil.rmtree(folder)
                else:
                    folder.unlink()
            for item in objects:
                name = item.pathname.removeprefix(PREFIX)
                path = data / name
                if not name or not path.resolve().is_relative_to(data.resolve()):
                    raise ValueError("Invalid Blob pathname")
                path.parent.mkdir(parents=True, exist_ok=True)
                path.write_bytes(blob.get_blob(item.url + "?cache=0", access="private").body)
        g.cloud_before = _fingerprints(data)
    except Exception:
        release()
        raise


def save(data: Path):
    from vercel.blob import sync as blob

    before = g.get("cloud_before", {})
    files = _files(data)
    changed = [(name, path) for name, path in files.items()
               if hashlib.sha256(path.read_bytes()).digest() != before.get(name)]
    if changed:
        for name, path in changed:
            blob.put_blob(PREFIX + name, path.read_bytes(), access="private",
                          allow_overwrite=True)


def release():
    if g.get("cloud_lock_held"):
        g.cloud_lock_held = False
        _LOCK.release()
