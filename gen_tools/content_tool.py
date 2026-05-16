import os
from pathlib import Path

from .file_tool import read_text
from .csv_tool import read_csv
from .json_tool import read_json
from .yaml_tool import read_yaml
from .xlsx_tool import read_workbook
from .docx_tool import read_document
from .pptx_tool import read_presentation
from .pdf_tool import read_pdf

TEXT_EXTS = {'.txt', '.md', '.py', '.js', '.ts', '.jsx', '.tsx', '.html', '.htm', '.css', '.json', '.xml',
             '.yaml', '.yml', '.csv', '.ini', '.cfg', '.conf', '.log', '.sh', '.bat', '.ps1', '.sql',
             '.r', '.rb', '.go', '.rs', '.java', '.c', '.cpp', '.h', '.hpp', '.php', '.pl', '.lua',
             '.scala', '.kt', '.swift', '.toml', '.gradle', '.env', '.gitignore', '.dockerignore',
             '.vue', '.svelte', '.astro', '.zig', '.tex', '.sty', '.bib', '.rst', '.org'}
IMAGE_EXTS = {'.png', '.jpg', '.jpeg', '.gif', '.bmp', '.tif', '.tiff', '.webp', '.ico', '.avif'}


def _human_size(n: int) -> str:
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024: return f"{n:.1f} {unit}"
        n /= 1024
    return f"{n:.1f} TB"


def _truncate(text: str, max_size: int) -> tuple:
    if not text or len(text) <= max_size: return text, False
    return text[:max_size] + "\n\n... [truncated, full length: {} chars]".format(len(text)), True


def _detect_mime(ext: str) -> str:
    mime_map = {
        '.txt': 'text/plain', '.md': 'text/markdown', '.html': 'text/html', '.css': 'text/css',
        '.csv': 'text/csv', '.json': 'application/json', '.xml': 'application/xml',
        '.yaml': 'application/x-yaml', '.yml': 'application/x-yaml',
        '.py': 'text/x-python', '.js': 'text/javascript', '.ts': 'text/typescript',
        '.pdf': 'application/pdf', '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        '.pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
        '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.gif': 'image/gif',
        '.svg': 'image/svg+xml',
    }
    return mime_map.get(ext, 'application/octet-stream')


def extract_content(params: dict) -> dict:
    filename = params.get('filename')
    if not filename: return {"success": False, "error": "filename is required."}
    if not os.path.exists(filename): return {"success": False, "error": f"File not found: {filename}"}

    max_size = params.get('max_size', 100000)
    include_structure = params.get('include_structure', True)
    return_as_markdown = params.get('return_as_markdown', False)
    ext = Path(filename).suffix.lower()
    stat = os.stat(filename)

    base = {
        "success": True,
        "filename": os.path.abspath(filename),
        "file_type": ext.lstrip('.') or 'unknown',
        "mime_type": _detect_mime(ext),
        "size_bytes": stat.st_size,
        "size_human": _human_size(stat.st_size),
    }

    if ext in TEXT_EXTS:
        result = _extract_text(filename, max_size)
    elif ext == '.pdf':
        result = _extract_pdf(filename, max_size, include_structure, return_as_markdown)
    elif ext == '.docx':
        result = _extract_docx(filename, max_size, include_structure, return_as_markdown)
    elif ext == '.pptx':
        result = _extract_pptx(filename, max_size, include_structure, return_as_markdown)
    elif ext == '.xlsx':
        result = _extract_xlsx(filename, max_size, include_structure, return_as_markdown)
    elif ext in IMAGE_EXTS:
        result = {"content_text": f"[Image: {Path(filename).name} ({_human_size(stat.st_size)})]", "type": "image"}
    elif ext == '.svg':
        result = _extract_text(filename, max_size)
    else:
        result = _extract_text(filename, max_size)
        if not result.get("content_text"):
            return {**base, "success": False, "error": f"Unsupported file type: {ext}"}

    return {**base, **result}


def _extract_text(filename: str, max_size: int) -> dict:
    r = read_text({"filename": filename})
    if not r.get("success"): return {"success": False, "error": r.get("error")}
    content, truncated = _truncate(r["content"], max_size)
    return {
        "content_text": content,
        "truncated": truncated,
        "full_length": len(r.get("content", "")),
        "metadata": {"encoding": r.get("encoding"), "lines": r.get("total_lines")},
        "type": "text",
    }


def _paragraphs_to_markdown(paragraphs: list, tables: list = None) -> str:
    lines = []
    for p in paragraphs:
        text = p.get("text", "")
        style = (p.get("style") or "").lower()
        runs = p.get("runs", [])

        if not text: continue

        if "heading" in style:
            try: level = int(style.replace("heading", "").strip())
            except: level = 1
            lines.append(f"{'#' * min(level, 6)} {text}")
        elif "list bullet" in style:
            lines.append(f"- {text}")
        elif "list number" in style:
            lines.append(f"1. {text}")
        elif "code" in style:
            lines.append(f"`{text}`")
        else:
            plain_text = text
            if runs and any(r.get("bold") or r.get("italic") for r in runs):
                for r in runs:
                    t = r.get("text", "")
                    if r.get("bold"): t = f"**{t}**"
                    if r.get("italic"): t = f"*{t}*"
                    lines.append(t)
            else:
                lines.append(plain_text)
        lines.append("")

    if tables:
        for t in tables:
            headers = t.get("headers", [])
            rows = t.get("rows", [])
            if headers:
                lines.append("| " + " | ".join(headers) + " |")
                lines.append("| " + " | ".join(["---"] * len(headers)) + " |")
                for row in rows:
                    lines.append("| " + " | ".join(str(c) for c in row) + " |")
                lines.append("")

    return "\n".join(lines).strip()


def _extract_pdf(filename: str, max_size: int, include_structure: bool, return_as_md: bool) -> dict:
    r = read_pdf({"filename": filename, "preserve_layout": True})
    if not r.get("success"): return {"success": False, "error": r.get("error")}

    content_text = r.get("content_text", "")
    content_md = content_text  # PDF text is already layout-preserved, use as-is

    content, truncated = _truncate(content_md if return_as_md else content_text, max_size)
    result = {
        "content_text": content,
        "truncated": truncated,
        "full_length": len(content_text),
        "type": "pdf",
        "metadata": {
            "num_pages": r.get("num_pages"),
            "returned_pages": r.get("returned_pages"),
            "author": r.get("metadata", {}).get("author"),
            "title": r.get("metadata", {}).get("title"),
        },
    }
    if return_as_md:
        result["content_markdown"] = content if r.get("success") else content_text

    if include_structure:
        pages_info = []
        for p in r.get("pages", []):
            pi = {"page": p["page_number"], "words": p.get("word_count"), "tables": len(p.get("tables", []))}
            if p.get("tables"):
                pi["table_details"] = [{"headers": t.get("headers", []), "rows": len(t.get("rows", []))} for t in p["tables"]]
            pages_info.append(pi)
        result["pages"] = pages_info
    return result


def _extract_docx(filename: str, max_size: int, include_structure: bool, return_as_md: bool) -> dict:
    r = read_document({"filename": filename})
    if not r.get("success"): return {"success": False, "error": r.get("error")}

    content_text = r.get("content_text", "")
    content_md = _paragraphs_to_markdown(r.get("paragraphs", []), r.get("tables", []))
    final_text = content_md if return_as_md else content_text
    content, truncated = _truncate(final_text, max_size)

    result = {
        "content_text": content,
        "truncated": truncated,
        "full_length": len(content_text),
        "type": "document",
        "word_count": r.get("word_count"),
        "metadata": {
            "author": r.get("metadata", {}).get("author"),
            "title": r.get("metadata", {}).get("title"),
            "num_paragraphs": r.get("metadata", {}).get("num_paragraphs"),
            "num_tables": r.get("metadata", {}).get("num_tables"),
        },
    }
    if return_as_md:
        result["content_markdown"] = content_md

    if include_structure:
        result["paragraphs"] = [{"style": p.get("style"), "text_len": len(p.get("text", ""))} for p in r.get("paragraphs", [])]
        result["tables"] = [{"rows": t["num_rows"], "cols": t["num_cols"]} for t in r.get("tables", [])]
    return result


def _extract_pptx(filename: str, max_size: int, include_structure: bool, return_as_md: bool) -> dict:
    r = read_presentation({"filename": filename})
    if not r.get("success"): return {"success": False, "error": r.get("error")}

    content_text = r.get("content_text", "")
    lines = []
    for s in r.get("slides", []):
        lines.append(f"## Slide {s['slide_number']}: {s.get('title', '')}")
        lines.append("")
        lines.append(s.get("text_content", ""))
        lines.append("")
        for t in s.get("tables", []):
            headers = t.get("headers", [])
            rows = t.get("rows", [])
            if headers:
                lines.append("| " + " | ".join(headers) + " |")
                lines.append("| " + " | ".join(["---"] * len(headers)) + " |")
                for row in rows:
                    lines.append("| " + " | ".join(str(c) for c in row) + " |")
        lines.append("---")
        lines.append("")

    content_md = "\n".join(lines).strip()
    final_text = content_md if return_as_md else content_text
    content, truncated = _truncate(final_text, max_size)

    result = {
        "content_text": content,
        "truncated": truncated,
        "full_length": len(content_text),
        "type": "presentation",
        "metadata": {
            "num_slides": r.get("metadata", {}).get("num_slides"),
            "author": r.get("metadata", {}).get("author"),
            "title": r.get("metadata", {}).get("title"),
        },
    }
    if return_as_md:
        result["content_markdown"] = content_md

    if include_structure:
        result["slides"] = [
            {"number": s["slide_number"], "title": s.get("title", ""), "shapes": len(s.get("shapes", [])), "tables": len(s.get("tables", []))}
            for s in r.get("slides", [])
        ]
    return result


def _extract_xlsx(filename: str, max_size: int, include_structure: bool, return_as_md: bool) -> dict:
    r = read_workbook({"filename": filename, "max_rows": 200, "max_cols": 50})
    if not r.get("success"): return {"success": False, "error": r.get("error")}

    rows_text = []
    md_lines = []
    total_cells = 0
    for s in r.get("sheets", []):
        md_lines.append(f"## Sheet: {s['title']}")
        md_lines.append("")

        headers = s.get("headers", [])
        rows = s.get("rows", [])

        if headers:
            md_lines.append("| " + " | ".join(str(h) for h in headers) + " |")
            md_lines.append("| " + " | ".join(["---"] * len(headers)) + " |")

        for row in rows:
            row_str = " | ".join(str(c) for c in row)
            rows_text.append(row_str)
            md_lines.append("| " + row_str + " |")
            total_cells += len(row)
        md_lines.append("")

    full_text = "\n".join(rows_text)
    content_md = "\n".join(md_lines).strip()
    final_text = content_md if return_as_md else full_text
    content, truncated = _truncate(final_text, max_size)

    result = {
        "content_text": content,
        "truncated": truncated,
        "full_length": len(full_text),
        "type": "spreadsheet",
        "metadata": {
            "sheet_names": r.get("sheet_names"),
            "num_sheets": len(r.get("sheets", [])),
            "total_cells": total_cells,
        },
    }
    if return_as_md:
        result["content_markdown"] = content_md

    if include_structure:
        result["sheets"] = [
            {"name": s["title"], "rows": s.get("max_row"), "cols": s.get("max_column"), "headers": s.get("headers")}
            for s in r.get("sheets", [])
        ]
    return result
