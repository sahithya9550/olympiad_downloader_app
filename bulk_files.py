"""Bounded, in-memory file collection and ZIP extraction."""
from io import BytesIO
from pathlib import PurePosixPath
import stat
from urllib.parse import unquote, urlsplit
from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile

import requests

MAX_TOTAL = 32 * 1024 * 1024
MAX_FILES = 100
OFFICIAL_HOSTS = {"jeeadv.ac.in", "jeemain.nta.nic.in", "nta.ac.in"}


def valid_path(name: str) -> str:
    parts = name.split("/")
    if any(not part or part in {".", ".."} for part in parts) or any(c in name for c in "\\:\0"):
        raise ValueError("An archive contains an unsafe file path.")
    return "/".join(parts)


def bundle(files: list[tuple[str, bytes]]) -> bytes:
    if len(files) > MAX_FILES or sum(len(data) for _, data in files) > MAX_TOTAL:
        raise ValueError("A batch can contain up to 100 files and 32 MB total.")
    output = BytesIO()
    used = set()
    with ZipFile(output, "w", compression=ZIP_DEFLATED) as archive:
        for filename, data in files:
            safe = valid_path(filename)
            path = PurePosixPath(safe)
            number = 2
            while safe in used:
                safe = str(path.with_name(f"{path.stem}-{number}{path.suffix}"))
                number += 1
            used.add(safe)
            archive.writestr(safe, data)
    return output.getvalue()


def extract(archives: list[tuple[str, bytes]]) -> list[tuple[str, bytes]]:
    result = []
    total = 0
    for index, (filename, payload) in enumerate(archives, start=1):
        prefix = f"{index:02d}-{PurePosixPath(filename).stem}" if len(archives) > 1 else ""
        with ZipFile(BytesIO(payload)) as archive:
            for entry in archive.infolist():
                if entry.is_dir():
                    continue
                path = valid_path(entry.filename)
                if entry.flag_bits & 1 or stat.S_ISLNK(entry.external_attr >> 16):
                    raise ValueError("Encrypted files and symbolic links are unsupported.")
                if len(result) >= MAX_FILES or entry.file_size > MAX_TOTAL - total:
                    raise ValueError("Extracted files exceed the 100-file or 32 MB limit.")
                with archive.open(entry) as item:
                    data = item.read(MAX_TOTAL - total + 1)
                total += len(data)
                if total > MAX_TOTAL:
                    raise ValueError("Extracted files exceed the 32 MB limit.")
                result.append((f"{prefix}/{path}" if prefix else path, data))
    return result


def download_official_pdf(url: str, limit: int) -> tuple[str, bytes]:
    parsed = urlsplit(url)
    if (parsed.scheme != "https" or parsed.netloc.lower() not in OFFICIAL_HOSTS
            or not parsed.path.lower().endswith(".pdf")):
        raise ValueError("Use a direct HTTPS PDF link on an approved exam website.")
    with requests.get(url, stream=True, timeout=(4, 6), allow_redirects=False) as response:
        if response.status_code != 200:
            raise ValueError(f"The source returned HTTP {response.status_code}.")
        data = bytearray()
        for chunk in response.iter_content(65536):
            data.extend(chunk)
            if len(data) > limit:
                raise ValueError("Downloading this PDF would exceed the batch size limit.")
        if not data.startswith(b"%PDF-"):
            raise ValueError("The source did not return a PDF.")
    return PurePosixPath(unquote(parsed.path)).name, bytes(data)
