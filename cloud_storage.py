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


def _list_all(client):
    cursor = None
    while True:
        page = client.list_objects(prefix=PREFIX, cursor=cursor, limit=1000)
        yield from page.blobs
        if not page.has_more:
            return
        cursor = page.cursor


def load(data: Path):
    """Refresh local request state; publish fictional seeds only for an empty store."""
    from vercel.blob import BlobClient

    _LOCK.acquire()
    g.cloud_lock_held = True
    try:
        with BlobClient() as client:
            objects = list(_list_all(client))
            if not objects:
                for name, path in _files(data).items():
                    client.put(PREFIX + name, path.read_bytes(), access="private",
                               add_random_suffix=False, overwrite=True)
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
                    result = client.get(item.pathname, access="private", use_cache=False)
                    if result is None:
                        raise RuntimeError("Blob disappeared while loading")
                    path.parent.mkdir(parents=True, exist_ok=True)
                    path.write_bytes(result.content)
        g.cloud_before = _fingerprints(data)
    except Exception:
        release()
        raise


def save(data: Path):
    from vercel.blob import BlobClient

    before = g.get("cloud_before", {})
    files = _files(data)
    changed = [(name, path) for name, path in files.items()
               if hashlib.sha256(path.read_bytes()).digest() != before.get(name)]
    if changed:
        with BlobClient() as client:
            for name, path in changed:
                client.put(PREFIX + name, path.read_bytes(), access="private",
                           add_random_suffix=False, overwrite=True)


def release():
    if g.get("cloud_lock_held"):
        g.cloud_lock_held = False
        _LOCK.release()
