import re
from pathlib import Path

from .csv_tool import read_csv, create_csv
from .json_tool import read_json, create_json
from .yaml_tool import read_yaml, create_yaml
from .xlsx_tool import create_workbook
from .docx_tool import create_document
from .pdf_tool import create_pdf
from .markdown_tool import create_markdown
from .html_tool import create_html


def _fmt(filename: str) -> str:
    return Path(filename).suffix.lower().lstrip(".")


def convert_document(params: dict) -> dict:
    source = params.get("source")
    target = params.get("target")
    source_fmt = (params.get("source_format") or _fmt(source)).replace(".", "").lower()
    target_fmt = (params.get("target_format") or _fmt(target)).replace(".", "").lower()

    if not source or not target:
        return {"success": False, "error": "Both 'source' and 'target' are required."}

    converters = {
        ("csv", "xlsx"): _csv_to_xlsx, ("csv", "json"): _csv_to_json,
        ("csv", "yaml"): _csv_to_yaml, ("csv", "md"): _csv_to_md,
        ("csv", "html"): _csv_to_html, ("csv", "docx"): _csv_to_docx,
        ("csv", "pdf"): _csv_to_pdf,
        ("json", "csv"): _json_to_csv, ("json", "yaml"): _json_to_yaml,
        ("json", "md"): _json_to_md, ("json", "html"): _json_to_html,
        ("json", "xlsx"): _json_to_xlsx,
        ("yaml", "json"): _yaml_to_json, ("yaml", "csv"): _yaml_to_csv,
        ("yaml", "md"): _yaml_to_md, ("yaml", "xlsx"): _json_to_xlsx,
        ("txt", "md"): _wrap_md, ("txt", "html"): _wrap_html,
        ("txt", "docx"): _wrap_docx, ("txt", "pdf"): _wrap_pdf,
        ("md", "html"): _md_to_html, ("md", "docx"): _md_to_docx,
        ("md", "pdf"): _md_to_pdf, ("md", "txt"): _md_to_txt,
        ("html", "md"): _html_to_md, ("html", "txt"): _html_to_txt,
        ("html", "pdf"): _html_to_pdf, ("html", "docx"): _html_to_docx,
        ("xlsx", "csv"): _xlsx_to_csv, ("xlsx", "json"): _xlsx_to_json,
        ("docx", "md"): _docx_to_md, ("docx", "txt"): _docx_to_txt,
        ("docx", "pdf"): _docx_to_pdf,
        ("pdf", "md"): _pdf_to_md, ("pdf", "txt"): _pdf_to_txt,
    }

    key = (source_fmt, target_fmt)
    converter = converters.get(key)
    if not converter:
        return {"success": False, "error": f"No converter: {source_fmt} → {target_fmt}"}

    try:
        return converter(source, target)
    except Exception as e:
        return {"success": False, "error": f"Conversion failed: {e}"}


def _read_text(source: str) -> str:
    with open(source, "r", encoding="utf-8") as f:
        return f.read()


def _write_text(target: str, text: str):
    Path(target).parent.mkdir(parents=True, exist_ok=True)
    with open(target, "w", encoding="utf-8") as f:
        f.write(text)


def _csv_to_xlsx(source: str, target: str) -> dict:
    r = read_csv({"filename": source, "has_headers": True})
    if not r["success"]: return r
    return create_workbook({"filename": target, "sheets": [{"name": "Sheet1", "headers": r["headers"], "data": r["rows"]}]})


def _csv_to_json(source: str, target: str) -> dict:
    r = read_csv({"filename": source, "has_headers": True})
    if not r["success"]: return r
    records = [dict(zip(r["headers"], row)) for row in r["rows"]]
    return create_json({"filename": target, "data": records, "indent": 2})


def _csv_to_yaml(source: str, target: str) -> dict:
    r = read_csv({"filename": source, "has_headers": True})
    if not r["success"]: return r
    records = [dict(zip(r["headers"], row)) for row in r["rows"]]
    return create_yaml({"filename": target, "data": records})


def _csv_to_md(source: str, target: str) -> dict:
    r = read_csv({"filename": source, "has_headers": True})
    if not r["success"]: return r
    return create_markdown({"filename": target, "title": "Data", "content": [{"type": "table", "headers": r["headers"], "rows": r["rows"]}]})


def _csv_to_html(source: str, target: str) -> dict:
    r = read_csv({"filename": source, "has_headers": True})
    if not r["success"]: return r
    return create_html({"filename": target, "title": "Data", "content": [{"type": "table", "headers": r["headers"], "rows": r["rows"]}]})


def _csv_to_docx(source: str, target: str) -> dict:
    r = read_csv({"filename": source, "has_headers": True})
    if not r["success"]: return r
    return create_document({"filename": target, "content": [{"type": "table", "headers": r["headers"], "rows": r["rows"]}]})


def _csv_to_pdf(source: str, target: str) -> dict:
    r = read_csv({"filename": source, "has_headers": True})
    if not r["success"]: return r
    return create_pdf({"filename": target, "title": Path(source).name, "mode": "auto", "content": [{"type": "table", "headers": r["headers"], "rows": r["rows"]}]})


def _json_to_csv(source: str, target: str) -> dict:
    r = read_json({"filename": source})
    if not r["success"]: return r
    data = r["data"]
    if isinstance(data, dict): items = [data]
    elif isinstance(data, list) and data and isinstance(data[0], dict): items = data
    else: return {"success": False, "error": "JSON must be object or array of objects"}
    headers = list(items[0].keys())
    rows = [[item.get(h, "") for h in headers] for item in items]
    return create_csv({"filename": target, "headers": headers, "rows": rows})


def _json_to_yaml(source: str, target: str) -> dict:
    r = read_json({"filename": source})
    if not r["success"]: return r
    return create_yaml({"filename": target, "data": r["data"]})


def _json_to_md(source: str, target: str) -> dict:
    r = read_json({"filename": source})
    if not r["success"]: return r
    return create_markdown({"filename": target, "title": "Data", "content": [{"type": "code", "language": "json", "text": str(r["data"])}]})


def _json_to_html(source: str, target: str) -> dict:
    r = read_json({"filename": source})
    if not r["success"]: return r
    return create_html({"filename": target, "title": "Data", "content": [{"type": "paragraph", "text": str(r["data"])}]})


def _json_to_xlsx(source: str, target: str) -> dict:
    r = read_json({"filename": source})
    if not r["success"]: return r
    data = r["data"]
    if isinstance(data, dict): items = [data]
    elif isinstance(data, list) and data and isinstance(data[0], dict): items = data
    else: return {"success": False, "error": "JSON must be object or array of objects"}
    headers = list(items[0].keys())
    rows = [[item.get(h, "") for h in headers] for item in items]
    return create_workbook({"filename": target, "sheets": [{"name": "Sheet1", "headers": headers, "data": rows}]})


def _yaml_to_json(source: str, target: str) -> dict:
    r = read_yaml({"filename": source})
    if not r["success"]: return r
    return create_json({"filename": target, "data": r["data"], "indent": 2})


def _yaml_to_csv(source: str, target: str) -> dict:
    r = read_yaml({"filename": source})
    if not r["success"]: return r
    data = r["data"]
    if isinstance(data, dict): items = [data]
    elif isinstance(data, list) and data and isinstance(data[0], dict): items = data
    else: return {"success": False, "error": "YAML must be object or array of objects"}
    headers = list(items[0].keys())
    rows = [[item.get(h, "") for h in headers] for item in items]
    return create_csv({"filename": target, "headers": headers, "rows": rows})


def _yaml_to_md(source: str, target: str) -> dict:
    r = read_yaml({"filename": source})
    if not r["success"]: return r
    return create_markdown({"filename": target, "title": "Data", "content": [{"type": "code", "language": "yaml", "text": str(r["data"])}]})


def _wrap_md(source: str, target: str) -> dict:
    text = _read_text(source)
    lines = [l for l in text.strip().split("\n") if l.strip()]
    blocks = [{"type": "paragraph", "text": l} for l in lines]
    return create_markdown({"filename": target, "title": Path(source).name, "content": blocks})


def _wrap_html(source: str, target: str) -> dict:
    text = _read_text(source)
    blocks = [{"type": "paragraph", "text": l} for l in text.strip().split("\n") if l.strip()]
    return create_html({"filename": target, "title": Path(source).name, "content": blocks})


def _wrap_docx(source: str, target: str) -> dict:
    text = _read_text(source)
    blocks = [l for l in text.strip().split("\n") if l.strip()]
    return create_document({"filename": target, "content": [{"type": "paragraph", "text": l} for l in blocks]})


def _wrap_pdf(source: str, target: str) -> dict:
    text = _read_text(source)
    paras = [l for l in text.strip().split("\n") if l.strip()]
    return create_pdf({"filename": target, "title": Path(source).name, "content": [{"type": "paragraph", "text": l} for l in paras]})


def _md_to_html(source: str, target: str) -> dict:
    text = _read_text(source)
    blocks = []
    i = 0
    lines = text.split("\n")

    while i < len(lines):
        line = lines[i]
        stripped = line.strip()

        if not stripped:
            i += 1
            continue

        # Fenced code block
        if stripped.startswith("```"):
            lang = stripped[3:].strip()
            code_lines = []
            i += 1
            while i < len(lines) and not lines[i].strip().startswith("```"):
                code_lines.append(lines[i])
                i += 1
            blocks.append({"type": "code", "language": lang, "text": "\n".join(code_lines)})
            i += 1
            continue

        # Heading
        if stripped.startswith("#"):
            level = len(stripped.split()[0])
            blocks.append({"type": "heading", "level": level, "text": stripped.lstrip("#").strip()})
            i += 1
            continue

        # Blockquote
        if stripped.startswith(">"):
            quote = stripped[1:].strip()
            blocks.append({"type": "blockquote", "text": quote})
            i += 1
            continue

        # HR
        if stripped in ("---", "***", "___"):
            blocks.append({"type": "horizontal_rule"})
            i += 1
            continue

        # Unordered list
        if stripped.startswith("- ") or stripped.startswith("* "):
            items = []
            while i < len(lines) and (lines[i].strip().startswith("- ") or lines[i].strip().startswith("* ")):
                items.append(lines[i].strip()[2:])
                i += 1
            blocks.append({"type": "list", "ordered": False, "items": items})
            continue

        # Ordered list
        if re.match(r"^\d+\.\s", stripped):
            items = []
            while i < len(lines) and re.match(r"^\d+\.\s", lines[i].strip()):
                items.append(re.sub(r"^\d+\.\s", "", lines[i].strip()))
                i += 1
            blocks.append({"type": "list", "ordered": True, "items": items})
            continue

        # Table
        if "|" in stripped and i + 1 < len(lines) and "---" in lines[i + 1]:
            headers = [h.strip() for h in stripped.split("|") if h.strip()]
            rows = []
            i += 2
            while i < len(lines) and "|" in lines[i]:
                cells = [c.strip() for c in lines[i].split("|") if c.strip()]
                if cells: rows.append(cells)
                i += 1
            blocks.append({"type": "table", "headers": headers, "rows": rows})
            continue

        # Image
        img_match = re.match(r"!\[(.*?)\]\((.*?)\)", stripped)
        if img_match:
            blocks.append({"type": "image", "alt": img_match.group(1), "src": img_match.group(2)})
            if len(stripped) > len(img_match.group(0)):
                rest = stripped[len(img_match.group(0)):].strip()
                if rest and not rest.startswith("!"):
                    blocks.append({"type": "paragraph", "text": rest})
            i += 1
            continue

        # Regular paragraph (with inline formatting)
        blocks.append({"type": "paragraph", "text": stripped})
        i += 1

    return create_html({"filename": target, "title": Path(source).stem, "content": blocks})


def _md_to_docx(source: str, target: str) -> dict:
    r = _md_to_html(source, target + ".tmp.html")
    return _html_to_docx(Path(target).with_suffix(".html"), target) if r.get("success") else r


def _md_to_pdf(source: str, target: str) -> dict:
    r = _md_to_html(source, target + ".tmp.html")
    return _html_to_pdf(Path(target).with_suffix(".html"), target) if r.get("success") else r


def _md_to_txt(source: str, target: str) -> dict:
    text = _read_text(source)
    _write_text(target, text)
    return {"success": True, "path": target}


def _html_to_md(source: str, target: str) -> dict:
    text = _read_text(source)
    clean = re.sub(r"<[^>]+>", "", text)
    clean = re.sub(r"\n\s*\n", "\n\n", clean).strip()
    _write_text(target, clean)
    return {"success": True, "path": target}


def _html_to_txt(source: str, target: str) -> dict:
    text = _read_text(source)
    clean = re.sub(r"<[^>]+>", "", text).strip()
    _write_text(target, clean)
    return {"success": True, "path": target}


def _html_to_pdf(source: str, target: str) -> dict:
    content = _read_text(source)
    return create_pdf({"filename": target, "html": content, "mode": "html"})


def _html_to_docx(source: str, target: str) -> dict:
    text = _read_text(source)
    clean = re.sub(r"<[^>]+>", "", text).strip()
    paras = [l for l in clean.split("\n") if l.strip()]
    return create_document({"filename": target, "content": [{"type": "paragraph", "text": l} for l in paras]})


def _xlsx_to_csv(source: str, target: str) -> dict:
    from .xlsx_tool import read_workbook
    r = read_workbook({"filename": source, "include_headers": True, "max_rows": 100000})
    if not r["success"]: return r
    sheets = r.get("sheets", [])
    if not sheets: return {"success": False, "error": "No sheets found"}
    sheet = sheets[0]
    headers = sheet.get("headers", [])
    rows = sheet.get("rows", [])
    return create_csv({"filename": target, "headers": headers, "rows": rows})


def _xlsx_to_json(source: str, target: str) -> dict:
    from .xlsx_tool import read_workbook
    r = read_workbook({"filename": source, "include_headers": True, "max_rows": 100000})
    if not r["success"]: return r
    sheets = r.get("sheets", [])
    result = {}
    for s in sheets:
        headers = s.get("headers", [])
        rows = s.get("rows", [])
        result[s["title"]] = [dict(zip(headers, row)) for row in rows] if headers else rows
    return create_json({"filename": target, "data": result, "indent": 2})


def _docx_to_md(source: str, target: str) -> dict:
    from .docx_tool import read_document
    r = read_document({"filename": source})
    if not r["success"]: return r
    md_lines = []
    for p in r.get("paragraphs", []):
        text = p.get("text", "")
        style = (p.get("style") or "").lower()
        if "heading" in style:
            level = style.replace("heading", "").strip()
            try: level = int(level)
            except: level = 1
            md_lines.append(f"{'#' * level} {text}")
        elif "list bullet" in style:
            md_lines.append(f"- {text}")
        elif "list number" in style:
            md_lines.append(f"1. {text}")
        else:
            md_lines.append(text)
        md_lines.append("")

    for t in r.get("tables", []):
        headers = t.get("headers", [])
        rows = t.get("rows", [])
        if headers:
            md_lines.append("| " + " | ".join(headers) + " |")
            md_lines.append("| " + " | ".join(["---"] * len(headers)) + " |")
            for row in rows:
                md_lines.append("| " + " | ".join(str(c) for c in row) + " |")
            md_lines.append("")

    _write_text(target, "\n".join(md_lines))
    return {"success": True, "path": target}


def _docx_to_txt(source: str, target: str) -> dict:
    from .docx_tool import read_document
    r = read_document({"filename": source})
    if not r["success"]: return r
    text = r.get("content_text", "")
    _write_text(target, text)
    return {"success": True, "path": target}


def _docx_to_pdf(source: str, target: str) -> dict:
    r = _docx_to_md(source, target + ".tmp.md")
    return _md_to_pdf(target + ".tmp.md", target) if r.get("success") else r


def _pdf_to_md(source: str, target: str) -> dict:
    from .pdf_tool import read_pdf
    r = read_pdf({"filename": source, "preserve_layout": True})
    if not r["success"]: return r
    _write_text(target, r.get("content_text", ""))
    return {"success": True, "path": target}


def _pdf_to_txt(source: str, target: str) -> dict:
    r = _pdf_to_md(source, target)
    return r
