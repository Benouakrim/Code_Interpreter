import os
import shutil
import zipfile
from pathlib import Path


def _human_size(n: int) -> str:
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024:
            return f"{n:.1f} {unit}"
        n /= 1024
    return f"{n:.1f} TB"


def list_dir(params: dict) -> dict:
    path = params.get("path", ".")
    recursive = params.get("recursive", False)
    pattern = params.get("pattern")
    include_hidden = params.get("include_hidden", False)
    max_depth = params.get("max_depth", -1)

    try:
        p = Path(path)
        if not p.exists():
            return {"success": False, "error": f"Path not found: {path}"}
        if not p.is_dir():
            return {"success": False, "error": f"Not a directory: {path}"}

        entries = []
        glob_method = p.rglob if recursive else p.glob
        pattern = pattern or "*"

        for item in glob_method(pattern):
            if p == item:
                continue
            if not include_hidden and item.name.startswith("."):
                continue
            if max_depth > 0 and len(item.relative_to(p).parts) > max_depth:
                continue

            stat = item.stat()
            entries.append({
                "name": item.name,
                "path": str(item.resolve()),
                "type": "directory" if item.is_dir() else "file",
                "size_bytes": stat.st_size,
                "size_human": _human_size(stat.st_size) if item.is_file() else "-",
                "modified": stat.st_mtime,
                "extension": item.suffix.lower() if item.is_file() else "",
            })

        entries.sort(key=lambda x: (x["type"] != "directory", x["name"].lower()))

        return {
            "success": True,
            "path": str(p.resolve()),
            "entries": entries,
            "total": len(entries),
            "dirs": sum(1 for e in entries if e["type"] == "directory"),
            "files": sum(1 for e in entries if e["type"] == "file"),
        }
    except Exception as e:
        return {"success": False, "error": str(e)}


def copy_file(params: dict) -> dict:
    src = params.get("source")
    dst = params.get("destination")
    if not src or not dst:
        return {"success": False, "error": "Both 'source' and 'destination' are required."}
    try:
        Path(dst).parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, dst)
        stat = os.stat(dst)
        return {"success": True, "source": os.path.abspath(src), "destination": os.path.abspath(dst), "size_bytes": stat.st_size}
    except Exception as e:
        return {"success": False, "error": str(e)}


def move_file(params: dict) -> dict:
    src = params.get("source")
    dst = params.get("destination")
    if not src or not dst:
        return {"success": False, "error": "Both 'source' and 'destination' are required."}
    try:
        Path(dst).parent.mkdir(parents=True, exist_ok=True)
        shutil.move(src, dst)
        return {"success": True, "source": os.path.abspath(src), "destination": os.path.abspath(dst)}
    except Exception as e:
        return {"success": False, "error": str(e)}


def delete_file(params: dict) -> dict:
    path = params.get("path")
    if not path:
        return {"success": False, "error": "'path' is required."}
    try:
        p = Path(path)
        if not p.exists():
            return {"success": False, "error": f"Path not found: {path}"}
        if p.is_dir():
            if params.get("recursive", False):
                shutil.rmtree(p)
            else:
                p.rmdir()
        else:
            p.unlink()
        return {"success": True, "path": os.path.abspath(path), "removed": True}
    except Exception as e:
        return {"success": False, "error": str(e)}


def create_zip(params: dict) -> dict:
    output = params.get("output", "archive.zip")
    sources = params.get("sources", [])
    compression = params.get("compression", zipfile.ZIP_DEFLATED)

    if not sources:
        return {"success": False, "error": "'sources' list is required."}

    try:
        with zipfile.ZipFile(output, "w", compression) as zf:
            for src in sources:
                p = Path(src)
                if not p.exists():
                    continue
                if p.is_dir():
                    for f in p.rglob("*"):
                        if f.is_file():
                            zf.write(f, arcname=str(f.relative_to(p.parent)))
                else:
                    zf.write(p, arcname=p.name)
        stat = os.stat(output)
        return {"success": True, "path": output, "size_bytes": stat.st_size, "size_human": _human_size(stat.st_size), "num_sources": len(sources)}
    except Exception as e:
        return {"success": False, "error": str(e)}


def glob_files(params: dict) -> dict:
    pattern = params.get("pattern", "*")
    root = params.get("root", ".")
    recursive = params.get("recursive", True)
    include_hidden = params.get("include_hidden", False)
    try:
        p = Path(root)
        if not p.exists():
            return {"success": False, "error": f"Root not found: {root}"}
        matcher = p.rglob if recursive else p.glob
        matches = []
        for item in matcher(pattern):
            if not include_hidden and item.name.startswith("."):
                continue
            if item.is_file():
                s = item.stat()
                matches.append({
                    "name": item.name,
                    "path": str(item.resolve()),
                    "size_bytes": s.st_size,
                    "size_human": _human_size(s.st_size),
                    "extension": item.suffix.lower(),
                })
        matches.sort(key=lambda x: x["name"].lower())
        return {"success": True, "pattern": pattern, "root": str(p.resolve()), "matches": matches, "total": len(matches)}
    except Exception as e:
        return {"success": False, "error": str(e)}


def extract_zip(params: dict) -> dict:
    archive = params.get("archive")
    output_dir = params.get("output_dir", ".")
    if not archive:
        return {"success": False, "error": "'archive' path is required."}

    try:
        with zipfile.ZipFile(archive, "r") as zf:
            zf.extractall(output_dir)
        extracted = []
        for item in Path(output_dir).iterdir():
            if item.is_file() or item.is_dir():
                extracted.append(str(item.name))
        return {"success": True, "archive": archive, "output_dir": os.path.abspath(output_dir), "extracted": extracted}
    except Exception as e:
        return {"success": False, "error": str(e)}
