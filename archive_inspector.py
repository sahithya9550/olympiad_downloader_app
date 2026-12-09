"""Inspect uploaded ZIP directories without opening the contained files."""
from hashlib import sha256
from io import BytesIO
from zipfile import ZipFile


def inspect_zip(payload: bytes) -> dict:
    if len(payload) > 5 * 1024 * 1024:
        raise ValueError("Choose a ZIP file of 5 MB or smaller.")

    with ZipFile(BytesIO(payload)) as archive:
        entries = archive.infolist()
        if len(entries) > 1000:
            raise ValueError("Choose an archive with no more than 1,000 entries.")
        files = [
            {"Path": entry.filename, "Bytes": entry.file_size, "Compressed bytes": entry.compress_size}
            for entry in entries if not entry.is_dir()
        ]

    return {"files": files, "sha256": sha256(payload).hexdigest()}
