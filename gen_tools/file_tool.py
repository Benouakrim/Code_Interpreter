import os

_COMMON_ENCODINGS = ["utf-8", "utf-8-sig", "utf-16", "cp1252", "latin-1", "gbk", "shift-jis"]


def _detect_encoding(filename: str) -> str:
    import codecs
    with open(filename, "rb") as f:
        raw = f.read(8192)
    if raw.startswith(codecs.BOM_UTF8):
        return "utf-8-sig"
    if raw.startswith(codecs.BOM_UTF16_LE) or raw.startswith(codecs.BOM_UTF16_BE):
        return "utf-16"
    for enc in _COMMON_ENCODINGS:
        try:
            raw.decode(enc)
            return enc
        except (UnicodeDecodeError, LookupError):
            continue
    return "utf-8"


def _read_file_content(filename: str, encoding: str = None, head: int = None, tail: int = None,
                       start_line: int = None, end_line: int = None) -> tuple:
    if encoding is None:
        encoding = _detect_encoding(filename)
    with open(filename, "r", encoding=encoding) as f:
        lines = f.readlines()
    total = len(lines)
    if start_line is not None or end_line is not None:
        s = (start_line or 1) - 1
        e = end_line or total
        lines = lines[s:e]
    elif head is not None:
        lines = lines[:head]
    elif tail is not None:
        lines = lines[-tail:]
    return "".join(lines).rstrip("\n"), encoding, total


def write_text(params: dict) -> dict:
    try:
        filename = params.get('filename', 'output.txt')
        content = params.get('content', '')
        append = params.get('append', False)
        encoding = params.get('encoding', 'utf-8')
        try:
            final_content = content.format(**os.environ)
        except KeyError:
            final_content = content
        mode = 'a' if append else 'w'
        with open(filename, mode, encoding=encoding) as f:
            f.write(final_content)
        return {"success": True, "path": filename}
    except Exception as e:
        return {"success": False, "error": str(e)}


def read_text(params: dict) -> dict:
    try:
        filename = params.get('filename')
        if not filename:
            return {"success": False, "error": "Filename parameter is required."}
        if not os.path.exists(filename):
            return {"success": False, "error": f"File not found: {filename}"}

        encoding = params.get('encoding')
        head = params.get('head')
        tail = params.get('tail')
        start_line = params.get('start_line')
        end_line = params.get('end_line')

        content_text, used_encoding, total_lines = _read_file_content(
            filename, encoding=encoding, head=head, tail=tail,
            start_line=start_line, end_line=end_line
        )

        stat = os.stat(filename)
        line_count = len(content_text.split("\n")) if content_text else 0
        truncated = head is not None or tail is not None or start_line is not None or end_line is not None

        return {
            "success": True,
            "content": content_text,
            "size_bytes": stat.st_size,
            "encoding": used_encoding,
            "total_lines": total_lines,
            "returned_lines": line_count,
            "truncated": truncated,
            "modified_time": stat.st_mtime,
        }
    except FileNotFoundError:
        return {"success": False, "error": f"File not found: {filename}"}
    except Exception as e:
        return {"success": False, "error": str(e)}
