"""Checked writes for file sessions. Stage beside the target for same-volume rename."""
from hashlib import sha256
from pathlib import Path
from tempfile import NamedTemporaryFile
import os
from .errors import ExcelMCPError, InvalidPathError


def authorize(path: Path) -> Path:
    resolved = path.resolve()
    roots = os.getenv("EXCEL_MCP_ROOTS")
    if roots:
        allowed = [Path(p.strip()).expanduser() for p in roots.split(os.pathsep) if p.strip()]
        if not any(p.is_absolute() and resolved.is_relative_to(p.resolve()) for p in allowed):
            raise InvalidPathError("PATH_DENIED: choose a path inside EXCEL_MCP_ROOTS.")
    if resolved.suffix.lower() != path.suffix.lower():
        raise InvalidPathError("Resolved file extension differs from requested extension.")
    return resolved


def version(path):
    if not path.exists():
        return None
    digest = sha256()
    with path.open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(block)
    return digest.digest()


def check(path, expected):
    if authorize(path) != path or version(path) != expected:
        raise ExcelMCPError("FILE_CONFLICT: workbook changed outside this session. "
                            "Save to a new path or reopen the latest copy.")


def commit(path, expected, writer):
    check(path, expected)
    with NamedTemporaryFile(dir=path.parent, suffix=path.suffix, delete=False) as f:
        temp = Path(f.name)
    try:
        writer(temp)
        with temp.open("rb+") as f:
            os.fsync(f.fileno())
        check(path, expected)
        if expected is None:
            # Never replace a competing first save.
            if os.name == "nt":
                temp.rename(path)
            else:
                os.link(temp, path)
        else:
            temp.replace(path)
        return version(path)
    finally:
        temp.unlink(missing_ok=True)
