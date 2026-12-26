"""Local SHA-256 content-addressed cache for opened .msg files."""

from datetime import datetime
import hashlib
import json
import logging
import os
from pathlib import Path
import shutil
import threading

logger = logging.getLogger(__name__)


class MessageCache:
    """Persists opened .msg files locally so they remain accessible even if originals are deleted."""

    def __init__(self, cache_root: Path | None = None):
        if cache_root is not None:
            self.root = Path(cache_root)
        else:
            base_dir = Path(os.environ.get("LOCALAPPDATA") or (Path.home() / ".msg_viewer"))
            self.root = base_dir / "MSGViewer" / "cache"
        self.files_dir = self.root / "files"
        self.index_path = self.root / "index.json"
        self._lock = threading.Lock()
        self.files_dir.mkdir(parents=True, exist_ok=True)

    def _read_index(self) -> dict:
        if not self.index_path.exists():
            return {}
        try:
            with open(self.index_path, "r", encoding="utf-8") as f:
                data = json.load(f)
                return data if isinstance(data, dict) else {}
        except (OSError, json.JSONDecodeError) as exc:
            logger.warning("Failed to read cache index %s: %s", self.index_path, exc)
            return {}

    def _write_index(self, index: dict) -> None:
        tmp_path = self.index_path.with_suffix(".tmp")
        with open(tmp_path, "w", encoding="utf-8") as f:
            json.dump(index, f, indent=2, ensure_ascii=False)
        os.replace(tmp_path, self.index_path)

    @staticmethod
    def compute_hash(filepath: str) -> str:
        hasher = hashlib.sha256()
        with open(filepath, "rb") as f:
            for chunk in iter(lambda: f.read(65536), b""):
                hasher.update(chunk)
        return hasher.hexdigest()

    def store(self, filepath: str) -> dict:
        abs_path = os.path.abspath(filepath)
        file_hash = self.compute_hash(abs_path)
        cached_file = self.files_dir / f"{file_hash}.msg"

        with self._lock:
            if not cached_file.exists():
                shutil.copy2(abs_path, cached_file)

            index = self._read_index()
            existing = index.get(file_hash, {})
            entry = {
                "hash": file_hash,
                "filename": os.path.basename(abs_path),
                "original_path": abs_path,
                "cached_path": str(cached_file),
                "cached_at": existing.get("cached_at") or datetime.now().strftime("%Y-%m-%d %H:%M"),
            }
            index[file_hash] = entry
            self._write_index(index)
            return entry

    def list_entries(self) -> list[dict]:
        with self._lock:
            index = self._read_index()
            valid_entries = []
            dirty = False
            for file_hash, entry in list(index.items()):
                cached_path = entry.get("cached_path") or str(self.files_dir / f"{file_hash}.msg")
                if os.path.exists(cached_path):
                    entry["hash"] = file_hash
                    entry["cached_path"] = cached_path
                    valid_entries.append(entry)
                else:
                    index.pop(file_hash, None)
                    dirty = True
            if dirty:
                self._write_index(index)
            return valid_entries

    def remove(self, file_hash: str) -> None:
        with self._lock:
            index = self._read_index()
            entry = index.pop(file_hash, None)
            self._write_index(index)
            cached_file = (
                Path(entry["cached_path"])
                if entry and entry.get("cached_path")
                else (self.files_dir / f"{file_hash}.msg")
            )
            if cached_file.exists():
                try:
                    cached_file.unlink()
                except OSError as exc:
                    logger.warning("Failed to remove cached file %s: %s", cached_file, exc)

    def clear(self) -> None:
        with self._lock:
            for f in self.files_dir.glob("*.msg"):
                try:
                    f.unlink()
                except OSError as exc:
                    logger.warning("Failed to delete cached file %s: %s", f, exc)
            if self.index_path.exists():
                try:
                    self.index_path.unlink()
                except OSError as exc:
                    logger.warning("Failed to delete cache index %s: %s", self.index_path, exc)
