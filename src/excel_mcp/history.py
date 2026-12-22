"""Bounded, per-session workbook history with disk-safe restoration."""

from collections import defaultdict, deque
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
from hashlib import sha256
from .storage import commit

from openpyxl import load_workbook

from .errors import ExcelMCPError
from .session import manager


@dataclass
class Snapshot:
    workbook: bytes
    path: Path
    disk: bytes | None
    dirty: bool
    label: str = ""


@dataclass
class Change:
    before: Snapshot
    after: Snapshot


class History:
    def __init__(self, limit: int = 20):
        self.limit = limit
        self.undo = defaultdict(lambda: deque(maxlen=limit))
        self.redo = defaultdict(lambda: deque(maxlen=limit))

    def capture(self, session_id: str) -> Snapshot:
        session = manager.get(session_id)
        stream = BytesIO()
        session.workbook.save(stream)
        disk = session.path.read_bytes() if session.path.is_file() else None
        return Snapshot(stream.getvalue(), session.path, disk, session.dirty)

    def restore_snapshot(self, session_id: str, snapshot: Snapshot, expected=None) -> None:
        session = manager.get(session_id)
        restored = load_workbook(
            BytesIO(snapshot.workbook), keep_vba=snapshot.path.suffix.lower() == ".xlsm"
        )
        # Failed calls roll back memory only. Never delete a user's file.
        if expected is not None:
            self._check_disk(expected)
            if expected.path != snapshot.path:
                self._check_disk(snapshot)
            elif expected.disk != snapshot.disk and snapshot.disk is not None:
                digest = sha256(expected.disk).digest() if expected.disk is not None else None
                commit(snapshot.path, digest, lambda p: p.write_bytes(snapshot.disk))
            session.baseline = sha256(snapshot.disk).digest() if snapshot.disk is not None else None
        session.workbook = restored
        session.path = snapshot.path
        session.dirty = snapshot.dirty

    def record(self, session_id: str, label: str, snapshot: Snapshot) -> None:
        snapshot.label = label
        self.undo[session_id].append(Change(snapshot, self.capture(session_id)))
        self.redo[session_id].clear()
        stack = self.undo[session_id]
        def cost(change):
            return sum(len(s.workbook) + len(s.disk or b"") for s in (change.before, change.after))
        retained = sum(map(cost, stack))
        while len(stack) > 1 and retained > 64 * 1024 * 1024:
            retained -= cost(stack.popleft())

    @staticmethod
    def _check_disk(expected: Snapshot) -> None:
        current = expected.path.read_bytes() if expected.path.is_file() else None
        if current != expected.disk:
            raise ExcelMCPError(
                "Workbook changed on disk outside this session. Undo stopped to avoid overwriting those changes."
            )

    def step(self, session_id: str, backwards: bool) -> dict:
        source = self.undo if backwards else self.redo
        destination = self.redo if backwards else self.undo
        if not source[session_id]:
            raise ExcelMCPError("No change available to undo." if backwards else "No change available to redo.")
        change = source[session_id][-1]
        expected = change.after if backwards else change.before
        target = change.before if backwards else change.after
        if backwards and target.disk is None and expected.disk is not None and target.path == expected.path:
            # Preserve the first saved copy and allow redo against that baseline.
            self._check_disk(expected)
            target.disk = expected.disk
            for prior in self.undo[session_id]:
                for state in (prior.before, prior.after):
                    if state.path == target.path and state.disk is None:
                        state.disk = expected.disk
        self.restore_snapshot(session_id, target, expected)
        source[session_id].pop()
        destination[session_id].append(change)
        return {"restored": change.before.label, "undo_available": len(self.undo[session_id]),
                "redo_available": len(self.redo[session_id])}


history = History()
