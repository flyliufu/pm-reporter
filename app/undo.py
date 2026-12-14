"""Per-contract in-memory Undo / Redo manager (Ctrl+Z / Ctrl+Y)."""
from __future__ import annotations

from collections import deque
from copy import deepcopy
from dataclasses import dataclass
from typing import Optional

from app.models import Contract


DEFAULT_MAX_UNDO_STEPS = 100


@dataclass
class UndoEntry:
    snapshot: Contract
    description: str


class UndoManager:
    """Stores full contract snapshots per contract_id for instant Undo/Redo."""

    def __init__(self, max_steps: int = DEFAULT_MAX_UNDO_STEPS):
        self.max_steps = max(1, int(max_steps))
        self._undo: dict[int, deque[UndoEntry]] = {}
        self._redo: dict[int, deque[UndoEntry]] = {}

    def push(self, contract_snapshot: Contract, description: str) -> None:
        cid = contract_snapshot.id
        stack = self._undo.setdefault(cid, deque(maxlen=self.max_steps))
        stack.append(UndoEntry(snapshot=deepcopy(contract_snapshot), description=description))
        # Any new mutation invalidates the redo branch for this contract
        self._redo[cid] = deque(maxlen=self.max_steps)

    def can_undo(self, contract_id: Optional[int]) -> bool:
        if contract_id is None:
            return False
        return bool(self._undo.get(contract_id))

    def can_redo(self, contract_id: Optional[int]) -> bool:
        if contract_id is None:
            return False
        return bool(self._redo.get(contract_id))

    def undo_count(self, contract_id: Optional[int]) -> int:
        if contract_id is None:
            return 0
        return len(self._undo.get(contract_id, ()))

    def redo_count(self, contract_id: Optional[int]) -> int:
        if contract_id is None:
            return 0
        return len(self._redo.get(contract_id, ()))

    def peek_undo_desc(self, contract_id: Optional[int]) -> str:
        if not self.can_undo(contract_id):
            return ""
        return self._undo[contract_id][-1].description

    def peek_redo_desc(self, contract_id: Optional[int]) -> str:
        if not self.can_redo(contract_id):
            return ""
        return self._redo[contract_id][-1].description

    def pop_undo(self, current_snapshot: Contract) -> Optional[UndoEntry]:
        cid = current_snapshot.id
        stack = self._undo.get(cid)
        if not stack:
            return None
        entry = stack.pop()
        r_stack = self._redo.setdefault(cid, deque(maxlen=self.max_steps))
        r_stack.append(UndoEntry(snapshot=deepcopy(current_snapshot), description=entry.description))
        return entry

    def pop_redo(self, current_snapshot: Contract) -> Optional[UndoEntry]:
        cid = current_snapshot.id
        r_stack = self._redo.get(cid)
        if not r_stack:
            return None
        entry = r_stack.pop()
        u_stack = self._undo.setdefault(cid, deque(maxlen=self.max_steps))
        u_stack.append(UndoEntry(snapshot=deepcopy(current_snapshot), description=entry.description))
        return entry

    def clear_contract(self, contract_id: int) -> None:
        self._undo.pop(contract_id, None)
        self._redo.pop(contract_id, None)

    def clear_all(self) -> None:
        self._undo.clear()
        self._redo.clear()
