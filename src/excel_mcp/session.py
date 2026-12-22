"""Stateful workbook sessions.

A session pins an openpyxl Workbook in memory so an AI client can make many
edits with one load and one save, instead of reopening the file per call.
"""

import uuid
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path

from openpyxl import Workbook, load_workbook

from .errors import InvalidPathError, SessionNotFoundError, UnsavedChangesError
from .storage import authorize, check, commit, version

ALLOWED_SUFFIXES = {".xlsx", ".xlsm"}


def validate_file_path(raw: str, suffixes: set[str], must_exist: bool) -> Path:
    """Validate an absolute file path with one of the given extensions."""
    path = Path(raw).expanduser()
    if not path.is_absolute():
        raise InvalidPathError(
            f"Path '{raw}' must be absolute (e.g. C:\\Users\\me\\book.xlsx)."
        )
    if path.suffix.lower() not in suffixes:
        raise InvalidPathError(
            f"Unsupported file type '{path.suffix}'. Supported: "
            f"{', '.join(sorted(suffixes))}"
        )
    path = authorize(path)
    if must_exist and not path.is_file():
        raise InvalidPathError(f"File not found: {path}")
    if not must_exist and not path.parent.is_dir():
        raise InvalidPathError(f"Directory does not exist: {path.parent}")
    return path


def _validate_path(raw: str, must_exist: bool) -> Path:
    return validate_file_path(raw, ALLOWED_SUFFIXES, must_exist)


@dataclass
class Session:
    session_id: str
    workbook: Workbook
    path: Path
    dirty: bool = False
    baseline: bytes | None = None
    opened_at: datetime = field(default_factory=lambda: datetime.now(timezone.utc))


class SessionManager:
    def __init__(self) -> None:
        self._sessions: dict[str, Session] = {}

    def _new_id(self) -> str:
        return uuid.uuid4().hex[:8]

    def open(self, raw_path: str) -> Session:
        path = _validate_path(raw_path, must_exist=True)
        # keep_vba preserves macros; without it, saving an .xlsm strips them
        baseline = version(path)
        wb = load_workbook(path, keep_vba=path.suffix.lower() == ".xlsm")
        check(path, baseline)
        session = Session(self._new_id(), wb, path, baseline=baseline)
        self._sessions[session.session_id] = session
        return session

    def create(self, raw_path: str, overwrite: bool = False) -> Session:
        path = _validate_path(raw_path, must_exist=False)
        baseline = version(path)
        if baseline is not None and not overwrite:
            raise InvalidPathError(
                f"File already exists: {path}. Pass overwrite=True to replace it, "
                "or use open_workbook to edit it."
            )
        wb = Workbook()
        if path.suffix.lower() == ".xlsm":
            raise InvalidPathError("Create .xlsx files or open an existing macro-enabled .xlsm template.")
        session = Session(self._new_id(), wb, path, dirty=True, baseline=baseline)
        self._sessions[session.session_id] = session
        return session

    def get(self, session_id: str) -> Session:
        session = self._sessions.get(session_id)
        if session is None:
            raise SessionNotFoundError(session_id, list(self._sessions))
        return session

    def save(self, session_id: str, raw_new_path: str | None = None) -> Session:
        session = self.get(session_id)
        target = session.path
        expected = session.baseline
        if raw_new_path is not None:
            target = _validate_path(raw_new_path, must_exist=False)
            if target.suffix.lower() != session.path.suffix.lower():
                raise InvalidPathError("Save As must keep the original workbook extension.")
            expected = None
        if not session.dirty and raw_new_path is None:
            check(target, expected)
            return session
        session.baseline = commit(target, expected, session.workbook.save)
        session.path = target
        session.dirty = False
        return session

    def close(self, session_id: str, discard_changes: bool = False) -> Session:
        session = self.get(session_id)
        if session.dirty and not discard_changes:
            raise UnsavedChangesError(session_id, str(session.path))
        del self._sessions[session_id]
        from .history import history
        history.undo.pop(session_id, None)
        history.redo.pop(session_id, None)
        session.workbook.close()
        return session

    def list(self) -> list[Session]:
        return list(self._sessions.values())


# Single manager shared by all tool modules for the lifetime of the server process.
manager = SessionManager()
