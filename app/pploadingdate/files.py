from __future__ import annotations

from datetime import datetime
from hashlib import sha256
from pathlib import Path


def scan_source_files(source_folder):
    folder = Path(source_folder).expanduser().resolve(strict=True)
    if not folder.is_dir():
        raise ValueError("Source Folder ไม่ใช่โฟลเดอร์")
    files = []
    for path in folder.iterdir():
        if path.name.startswith("~$") or path.suffix.casefold() != ".xlsx" or not path.is_file():
            continue
        resolved = path.resolve(strict=True)
        if resolved.parent != folder:
            continue
        stat = resolved.stat()
        files.append({
            "path": str(resolved),
            "filename": resolved.name,
            "size": stat.st_size,
            "mtime_ns": stat.st_mtime_ns,
            "modified_at": datetime.fromtimestamp(stat.st_mtime).astimezone().isoformat(timespec="seconds"),
        })
    return sorted(files, key=lambda item: (item["mtime_ns"], item["filename"].casefold()))


def fingerprint(path):
    source = Path(path)
    stat = source.stat()
    digest = sha256()
    with source.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return {"size": stat.st_size, "mtime_ns": stat.st_mtime_ns, "sha256": digest.hexdigest()}

