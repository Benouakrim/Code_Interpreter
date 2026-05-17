import hashlib
import json
import os
import shutil
from pathlib import Path


_TOOL_SOURCE_CACHE = {}


def _get_tool_source_hash(tool_name: str) -> str | None:
    if tool_name in _TOOL_SOURCE_CACHE:
        return _TOOL_SOURCE_CACHE[tool_name]
    try:
        from . import tool_registry
        entry = tool_registry.TOOL_REGISTRY.get(tool_name)
        if entry:
            fn = entry.get("function")
            if fn:
                import inspect
                src = inspect.getsource(fn)
                h = hashlib.sha256(src.encode()).hexdigest()[:12]
                _TOOL_SOURCE_CACHE[tool_name] = h
                return h
    except Exception:
        pass
    return None


class StepCache:
    def __init__(self, cache_dir: str = ".step_cache"):
        self.cache_dir = Path(cache_dir)

    def _ensure_dir(self):
        self.cache_dir.mkdir(parents=True, exist_ok=True)

    def compute_key(self, tool_name: str, params: dict, file_hashes: dict | None = None) -> str:
        data = {
            "tool": tool_name,
            "params": params,
        }
        src_hash = _get_tool_source_hash(tool_name)
        if src_hash:
            data["tool_source"] = src_hash
        if file_hashes:
            data["input_files"] = file_hashes
        raw = json.dumps(data, sort_keys=True, default=str)
        return hashlib.sha256(raw.encode()).hexdigest()[:24]

    def get(self, key: str) -> dict | None:
        result_path = self.cache_dir / key / "result.json"
        if result_path.exists():
            try:
                with open(result_path, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                return None
        return None

    def set(self, key: str, result: dict):
        entry_dir = self.cache_dir / key
        entry_dir.mkdir(parents=True, exist_ok=True)
        result_path = entry_dir / "result.json"
        serializable = self._make_serializable(result)
        with open(result_path, "w", encoding="utf-8") as f:
            json.dump(serializable, f, default=str, ensure_ascii=False)

    def _make_serializable(self, obj):
        if isinstance(obj, dict):
            return {k: self._make_serializable(v) for k, v in obj.items() if not k.startswith("_")}
        if isinstance(obj, (list, tuple)):
            return [self._make_serializable(v) for v in obj]
        if isinstance(obj, bytes):
            return obj.decode("utf-8", errors="replace")
        if hasattr(obj, "isoformat"):
            return obj.isoformat()
        return obj

    def clear(self):
        if self.cache_dir.exists():
            for entry in self.cache_dir.iterdir():
                if entry.is_dir():
                    shutil.rmtree(str(entry))
            print(f"  > Step cache cleared ({self.cache_dir})")
        else:
            print("  > Step cache is empty")

    def get_size_info(self) -> str:
        if not self.cache_dir.exists():
            return "0 entries, 0 bytes"
        entries = [d for d in self.cache_dir.iterdir() if d.is_dir()]
        total = sum(
            sum(f.stat().st_size for f in entry.rglob("*") if f.is_file())
            for entry in entries
        )
        return f"{len(entries)} entries, {_format_bytes(total)}"

    def has(self, key: str) -> bool:
        return (self.cache_dir / key / "result.json").exists()


def _format_bytes(n: int) -> str:
    for unit in ("B", "KB", "MB"):
        if n < 1024: return f"{n:.1f}{unit}"
        n /= 1024
    return f"{n:.1f}GB"
