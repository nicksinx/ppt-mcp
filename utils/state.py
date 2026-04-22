# -*- coding: utf-8 -*-
"""Thread-safe presentation state manager with auto-save."""
import threading
import uuid
import os
import tempfile
from typing import Optional, Dict
from pptx import Presentation


class PresentationStore:
    """Thread-safe in-memory store for open presentations.

    Improvements over original:
    - RLock protects all mutations (original had no locking)
    - Auto-saves each presentation to a temp file on every write so
      work survives a tool crash (original lost everything on restart)
    - Centralised ID tracking avoids the dual global-variable pattern
    """

    def __init__(self):
        self._lock = threading.RLock()
        self._presentations: Dict[str, Presentation] = {}
        self._paths: Dict[str, str] = {}        # pres_id -> save path (if known)
        self._autosave: Dict[str, str] = {}     # pres_id -> temp autosave path
        self._current_id: Optional[str] = None
        self._themes: Dict[str, dict] = {}      # pres_id -> partial theme spec

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    def _autosave_one(self, pres_id: str) -> None:
        """Write a safety copy to a temp file (called inside lock)."""
        pres = self._presentations[pres_id]
        tmp = self._autosave.get(pres_id)
        if tmp is None:
            fd, tmp = tempfile.mkstemp(suffix=".pptx", prefix=f"ppt_mcp_{pres_id}_")
            os.close(fd)
            self._autosave[pres_id] = tmp
        pres.save(tmp)

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def create(self) -> str:
        """Create a new blank presentation and return its ID."""
        pres_id = str(uuid.uuid4())[:8]
        pres = Presentation()
        with self._lock:
            self._presentations[pres_id] = pres
            self._current_id = pres_id
            self._autosave_one(pres_id)
        return pres_id

    def open(self, path: str) -> str:
        """Open an existing .pptx file and return its ID."""
        pres = Presentation(path)
        pres_id = str(uuid.uuid4())[:8]
        with self._lock:
            self._presentations[pres_id] = pres
            self._paths[pres_id] = path
            self._current_id = pres_id
            self._autosave_one(pres_id)
        return pres_id

    def save(self, pres_id: str, path: Optional[str] = None) -> str:
        """Save presentation to disk. Returns the path used."""
        with self._lock:
            pres = self._get_or_raise(pres_id)
            target = path or self._paths.get(pres_id)
            if target is None:
                raise ValueError("No save path specified and no original path known.")
            pres.save(target)
            self._paths[pres_id] = target
            self._autosave_one(pres_id)
        return target

    def get(self, pres_id: Optional[str] = None) -> "tuple[str, Presentation]":
        """Return (pres_id, Presentation). Uses current if pres_id is None."""
        with self._lock:
            pid = pres_id or self._current_id
            if pid is None:
                raise KeyError("No presentation is currently loaded.")
            pres = self._presentations.get(pid)
            if pres is None:
                raise KeyError(f"Presentation '{pid}' not found. "
                               f"Available: {list(self._presentations.keys())}")
            return pid, pres

    def mutate(self, pres_id: Optional[str] = None):
        """Context manager for safe mutation with auto-save on exit."""
        return _MutationContext(self, pres_id)

    def close(self, pres_id: str) -> None:
        """Remove presentation from store and clean up temp file."""
        with self._lock:
            self._presentations.pop(pres_id, None)
            self._paths.pop(pres_id, None)
            self._themes.pop(pres_id, None)
            tmp = self._autosave.pop(pres_id, None)
            if tmp and os.path.exists(tmp):
                try:
                    os.unlink(tmp)
                except OSError:
                    pass
            if self._current_id == pres_id:
                self._current_id = (
                    next(iter(self._presentations), None)
                )

    def set_theme(self, pres_id: str, spec: dict) -> None:
        """Merge spec into the existing theme (create if absent)."""
        with self._lock:
            existing = dict(self._themes.get(pres_id, {}))
            existing.update(spec)
            self._themes[pres_id] = existing

    def get_theme(self, pres_id: Optional[str] = None) -> dict:
        """Return a copy of the stored theme spec (empty dict if none)."""
        with self._lock:
            pid = pres_id or self._current_id
            return dict(self._themes.get(pid, {}))

    def clear_theme(self, pres_id: Optional[str] = None) -> None:
        """Remove the stored theme spec for a presentation."""
        with self._lock:
            pid = pres_id or self._current_id
            self._themes.pop(pid, None)

    def list_ids(self) -> list:
        with self._lock:
            return list(self._presentations.keys())

    def current_id(self) -> Optional[str]:
        with self._lock:
            return self._current_id

    def set_current(self, pres_id: str) -> None:
        with self._lock:
            if pres_id not in self._presentations:
                raise KeyError(f"Presentation '{pres_id}' not found.")
            self._current_id = pres_id

    def _get_or_raise(self, pres_id: str) -> Presentation:
        pres = self._presentations.get(pres_id)
        if pres is None:
            raise KeyError(f"Presentation '{pres_id}' not found.")
        return pres


class _MutationContext:
    """Context manager that holds the lock, exposes the presentation,
    and auto-saves on clean exit."""

    def __init__(self, store: PresentationStore, pres_id: Optional[str]):
        self._store = store
        self._pres_id = pres_id

    def __enter__(self) -> "tuple[str, Presentation]":
        self._store._lock.acquire()
        pid = self._pres_id or self._store._current_id
        if pid is None:
            self._store._lock.release()
            raise KeyError("No presentation is currently loaded.")
        pres = self._store._presentations.get(pid)
        if pres is None:
            self._store._lock.release()
            raise KeyError(f"Presentation '{pid}' not found.")
        self._resolved_id = pid
        self._pres = pres
        return pid, pres

    def __exit__(self, exc_type, exc_val, exc_tb):
        try:
            if exc_type is None:
                self._store._autosave_one(self._resolved_id)
        finally:
            self._store._lock.release()
        return False  # do not suppress exceptions
