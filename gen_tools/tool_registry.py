import os
from . import pptx_tool, docx_tool, xlsx_tool, csv_tool, json_tool, yaml_tool
from . import xml_tool, image_tool, svg_tool, qrcode_tool, plot_tool, pdf_tool
from . import markdown_tool, html_tool, file_tool, content_tool, convert_tool
from . import web_tool, file_ops_tool, template_tool

from .pptx_tool import create_presentation, read_presentation
from .docx_tool import create_document, read_document
from .xlsx_tool import create_workbook, read_workbook
from .csv_tool import create_csv, read_csv
from .json_tool import create_json, read_json
from .yaml_tool import create_yaml, read_yaml
from .file_tool import write_text, read_text
from .xml_tool import create_xml
from .image_tool import create_image
from .svg_tool import create_svg
from .qrcode_tool import create_qrcode
from .plot_tool import create_plot
from .pdf_tool import create_pdf, read_pdf
from .markdown_tool import create_markdown
from .html_tool import create_html
from .content_tool import extract_content
from .convert_tool import convert_document
from .web_tool import fetch_url, fetch_json, web_search, web_extract, web_research
from .file_ops_tool import list_dir, copy_file, move_file, delete_file, create_zip, extract_zip, glob_files
from .template_tool import render_template, render_file_template

TOOL_REGISTRY = {
    "create_presentation": {"function": create_presentation, "package": "python-pptx"},
    "read_presentation": {"function": read_presentation, "package": "python-pptx"},
    "create_document": {"function": create_document, "package": "python-docx"},
    "read_document": {"function": read_document, "package": "python-docx"},
    "create_workbook": {"function": create_workbook, "package": "openpyxl"},
    "read_workbook": {"function": read_workbook, "package": "openpyxl"},
    "create_csv": {"function": create_csv, "package": None},
    "read_csv": {"function": read_csv, "package": None},
    "create_json": {"function": create_json, "package": None},
    "read_json": {"function": read_json, "package": None},
    "create_yaml": {"function": create_yaml, "package": "pyyaml"},
    "read_yaml": {"function": read_yaml, "package": "pyyaml"},
    "create_xml": {"function": create_xml, "package": None},
    "create_image": {"function": create_image, "package": "Pillow"},
    "create_svg": {"function": create_svg, "package": "svgwrite"},
    "create_qrcode": {"function": create_qrcode, "package": "qrcode"},
    "create_plot": {"function": create_plot, "package": "matplotlib"},
    "create_pdf": {"function": create_pdf, "package": "reportlab"},
    "read_pdf": {"function": read_pdf, "package": "pdfplumber"},
    "create_markdown": {"function": create_markdown, "package": None},
    "create_html": {"function": create_html, "package": None},
    "file.write_text": {"function": write_text, "package": None},
    "file.read_text": {"function": read_text, "package": None},
    "extract_content": {"function": extract_content, "package": None},
    "convert_document": {"function": convert_document, "package": None},
    "web.fetch": {"function": fetch_url, "package": None},
    "web.fetch_json": {"function": fetch_json, "package": None},
    "web.search": {"function": web_search, "package": "ddgs"},
    "web.extract": {"function": web_extract, "package": "trafilatura"},
    "web.research": {"function": web_research, "package": "ddgs"},
    "file.list_dir": {"function": list_dir, "package": None},
    "file.copy": {"function": copy_file, "package": None},
    "file.move": {"function": move_file, "package": None},
    "file.delete": {"function": delete_file, "package": None},
    "file.zip": {"function": create_zip, "package": None},
    "file.unzip": {"function": extract_zip, "package": None},
    "file.glob": {"function": glob_files, "package": None},
    "render_template": {"function": render_template, "package": None},
    "render_file_template": {"function": render_file_template, "package": None},
}


TOOL_SCHEMAS = {
    "create_presentation": {
        "filename": {"type": "string", "required": False, "default": "presentation.pptx", "desc": "Output PPTX filename"},
        "title_slide": {"type": "object", "required": False, "desc": "{title, subtitle, image_path, image_url}"},
        "content_slides": {"type": "array", "required": False, "desc": "List of slides with title, bullet_points, table, image_path"},
        "chart_slides": {"type": "array", "required": False, "desc": "List of charts with type, labels, values, title, color"},
        "image_slides": {"type": "array", "required": False, "desc": "List of image slides with title, image_path, caption"},
        "theme": {"type": "object", "required": False, "desc": "{background_color, title_color, body_color, accent_color, font_name}"},
    },
    "read_presentation": {
        "filename": {"type": "string", "required": True, "desc": "Path to PPTX file"},
    },
    "create_document": {
        "filename": {"type": "string", "required": False, "default": "document.docx", "desc": "Output DOCX filename"},
        "mode": {"type": "string", "required": False, "default": "content", "desc": "content or template"},
        "template_path": {"type": "string", "required": False, "desc": "Path to template DOCX (for template mode)"},
        "variables": {"type": "object", "required": False, "desc": "Template variables {key: value}"},
        "default_font": {"type": "object", "required": False, "desc": "{name, size, color} default style"},
        "content": {"type": "array", "required": False, "desc": "Rich content blocks with runs, formatting, tables, lists, images, code, blockquote, hr, sections. Text supports os.environ format()"},
    },
    "read_document": {
        "filename": {"type": "string", "required": True, "desc": "Path to DOCX file"},
    },
    "create_workbook": {
        "filename": {"type": "string", "required": False, "default": "workbook.xlsx", "desc": "Output XLSX filename"},
        "sheets": {"type": "array", "required": True, "desc": "Sheets with data, headers, col_widths, styles, formulas, merges, cell_styles, charts, freeze_panes, auto_filter, tab_color"},
    },
    "read_workbook": {
        "filename": {"type": "string", "required": True, "desc": "Path to XLSX file"},
        "sheet": {"type": "string", "required": False, "desc": "Specific sheet name (optional)"},
        "max_rows": {"type": "integer", "required": False, "default": 50, "desc": "Max rows to return"},
        "max_cols": {"type": "integer", "required": False, "default": 30, "desc": "Max cols to return"},
        "include_headers": {"type": "boolean", "required": False, "default": True, "desc": "Treat first row as headers"},
    },
    "create_csv": {
        "filename": {"type": "string", "required": False, "default": "data.csv", "desc": "Output CSV filename"},
        "headers": {"type": "array", "required": False, "desc": "Column headers"},
        "rows": {"type": "array", "required": False, "desc": "Data rows"},
        "delimiter": {"type": "string", "required": False, "default": ",", "desc": "CSV delimiter"},
    },
    "read_csv": {
        "filename": {"type": "string", "required": True, "desc": "Path to CSV file"},
        "delimiter": {"type": "string", "required": False, "default": ",", "desc": "CSV delimiter"},
        "has_headers": {"type": "boolean", "required": False, "default": True, "desc": "First row is headers"},
        "max_rows": {"type": "integer", "required": False, "default": 0, "desc": "Max rows (0=all)"},
    },
    "create_json": {
        "filename": {"type": "string", "required": False, "default": "data.json", "desc": "Output JSON filename"},
        "data": {"type": ["object", "array"], "required": True, "desc": "Data to serialize"},
        "indent": {"type": "integer", "required": False, "default": 4, "desc": "Pretty-print indent"},
    },
    "read_json": {
        "filename": {"type": "string", "required": True, "desc": "Path to JSON file"},
    },
    "create_yaml": {
        "filename": {"type": "string", "required": False, "default": "data.yaml", "desc": "Output YAML filename"},
        "data": {"type": ["object", "array"], "required": True, "desc": "Data to serialize"},
        "sort_keys": {"type": "boolean", "required": False, "default": False, "desc": "Sort dictionary keys"},
    },
    "read_yaml": {
        "filename": {"type": "string", "required": True, "desc": "Path to YAML file"},
    },
    "create_xml": {
        "filename": {"type": "string", "required": False, "default": "data.xml", "desc": "Output XML filename"},
        "content": {"type": "string", "required": True, "desc": "Raw XML string"},
    },
    "create_image": {
        "filename": {"type": "string", "required": False, "default": "image.png", "desc": "Output image filename"},
        "size": {"type": "array", "required": False, "default": [256, 256], "desc": "Width/height in pixels"},
        "color": {"type": "string", "required": False, "default": "blue", "desc": "Color name or RGB tuple"},
    },
    "create_svg": {
        "filename": {"type": "string", "required": False, "default": "drawing.svg", "desc": "Output SVG filename"},
        "size": {"type": "array", "required": False, "default": ["200px", "200px"], "desc": "Width/height"},
        "elements": {"type": "array", "required": False, "desc": "List of shapes: line, rect, circle"},
    },
    "create_qrcode": {
        "filename": {"type": "string", "required": False, "default": "qrcode.png", "desc": "Output QR code filename"},
        "data": {"type": "string", "required": True, "desc": "Data to encode"},
    },
    "create_plot": {
        "filename": {"type": "string", "required": False, "default": "chart.png", "desc": "Output chart filename"},
        "format": {"type": "string", "required": False, "default": "png", "desc": "png or svg"},
        "type": {"type": "string", "required": False, "default": "bar", "desc": "bar|line|pie|scatter|histogram|horizontal_bar|area"},
        "title": {"type": "string", "required": False, "default": "Chart", "desc": "Chart title"},
        "x_labels": {"type": "array", "required": False, "desc": "X-axis labels"},
        "y_values": {"type": "array", "required": False, "desc": "Y-axis values"},
        "x_label": {"type": "string", "required": False, "desc": "X-axis label"},
        "y_label": {"type": "string", "required": False, "desc": "Y-axis label"},
        "color": {"type": "string", "required": False, "default": "#2E86C1", "desc": "Primary color"},
        "colors": {"type": "array", "required": False, "desc": "Multiple colors"},
        "figure_size": {"type": "array", "required": False, "default": [10, 6], "desc": "(width, height) in inches"},
        "grid": {"type": "boolean", "required": False, "default": False, "desc": "Show grid"},
        "legend": {"type": "boolean", "required": False, "default": False, "desc": "Show legend"},
        "datasets": {"type": "array", "required": False, "desc": "Multiple dataset series"},
        "bins": {"type": "integer", "required": False, "default": 10, "desc": "Histogram bins"},
    },
    "create_pdf": {
        "filename": {"type": "string", "required": False, "default": "document.pdf", "desc": "Output PDF filename"},
        "title": {"type": "string", "required": False, "desc": "Document title"},
        "mode": {"type": "string", "required": False, "default": "auto", "desc": "auto (reportlab), html (weasyprint HTML→PDF)"},
        "html": {"type": "string", "required": False, "desc": "Full HTML string (for mode=html)"},
        "content": {"type": "array", "required": False, "desc": "Content blocks: heading, paragraph (with bold/italic), code, table, image, bullet_list, numbered_list, spacer, page_break, blockquote, raw, hr"},
        "page_size": {"type": "string", "required": False, "default": "A4", "desc": "A4 or LETTER"},
        "orientation": {"type": "string", "required": False, "default": "portrait", "desc": "portrait or landscape"},
        "css": {"type": "string", "required": False, "desc": "Custom CSS (for mode=html)"},
        "lang": {"type": "string", "required": False, "default": "en", "desc": "HTML lang"},
    },
    "read_pdf": {
        "filename": {"type": "string", "required": True, "desc": "Path to PDF file"},
        "max_pages": {"type": "integer", "required": False, "default": 0, "desc": "Max pages (0=all)"},
        "page_numbers": {"type": "array", "required": False, "desc": "Specific page numbers"},
        "extract_tables": {"type": "boolean", "required": False, "default": True, "desc": "Extract tables"},
        "preserve_layout": {"type": "boolean", "required": False, "default": False, "desc": "Layout-preserving text extraction"},
    },
    "create_markdown": {
        "filename": {"type": "string", "required": False, "default": "document.md", "desc": "Output MD filename"},
        "title": {"type": "string", "required": False, "desc": "Document title"},
        "content": {"type": "array", "required": True, "desc": "List of blocks: heading, paragraph, bold, italic, code, blockquote, bullet_list, numbered_list, table, horizontal_rule, image, link, raw"},
    },
    "create_html": {
        "filename": {"type": "string", "required": False, "default": "page.html", "desc": "Output HTML filename"},
        "title": {"type": "string", "required": False, "default": "Document", "desc": "Page title"},
        "content": {"type": "array", "required": True, "desc": "List of HTML blocks"},
        "css": {"type": "string", "required": False, "desc": "Inline CSS"},
        "lang": {"type": "string", "required": False, "default": "en", "desc": "HTML lang attribute"},
    },
    "file.write_text": {
        "filename": {"type": "string", "required": False, "default": "output.txt", "desc": "Output filename"},
        "content": {"type": "string", "required": True, "desc": "Text content"},
        "append": {"type": "boolean", "required": False, "default": False, "desc": "Append to existing file"},
        "encoding": {"type": "string", "required": False, "default": "utf-8", "desc": "File encoding"},
    },
    "file.read_text": {
        "filename": {"type": "string", "required": True, "desc": "Path to file"},
        "encoding": {"type": "string", "required": False, "desc": "File encoding (auto-detected if omitted)"},
        "head": {"type": "integer", "required": False, "desc": "Return first N lines"},
        "tail": {"type": "integer", "required": False, "desc": "Return last N lines"},
        "start_line": {"type": "integer", "required": False, "desc": "Start at line N (1-indexed)"},
        "end_line": {"type": "integer", "required": False, "desc": "End at line N"},
    },
    "extract_content": {
        "filename": {"type": "string", "required": True, "desc": "Path to any file type"},
        "max_size": {"type": "integer", "required": False, "default": 100000, "desc": "Max chars to return"},
        "include_structure": {"type": "boolean", "required": False, "default": True, "desc": "Include structured metadata"},
        "return_as_markdown": {"type": "boolean", "required": False, "default": False, "desc": "Convert content to markdown format"},
    },
    "convert_document": {
        "source": {"type": "string", "required": True, "desc": "Source file path"},
        "target": {"type": "string", "required": True, "desc": "Target file path"},
        "source_format": {"type": "string", "required": False, "desc": "Override source format"},
        "target_format": {"type": "string", "required": False, "desc": "Override target format"},
    },
    "web.fetch": {
        "url": {"type": "string", "required": True, "desc": "URL to fetch"},
        "method": {"type": "string", "required": False, "default": "GET", "desc": "HTTP method"},
        "headers": {"type": "object", "required": False, "desc": "HTTP headers"},
        "body": {"type": ["string", "object"], "required": False, "desc": "Request body"},
        "timeout": {"type": "integer", "required": False, "default": 30, "desc": "Timeout in seconds"},
        "download": {"type": "boolean", "required": False, "default": False, "desc": "Download to file"},
        "filename": {"type": "string", "required": False, "desc": "Output filename for download"},
        "extract": {"type": "boolean", "required": False, "default": False, "desc": "Extract clean content via trafilatura"},
        "use_cache": {"type": "boolean", "required": False, "default": True, "desc": "Use cached results"},
    },
    "web.fetch_json": {
        "url": {"type": "string", "required": True, "desc": "URL to fetch JSON from"},
        "method": {"type": "string", "required": False, "default": "GET", "desc": "HTTP method"},
        "headers": {"type": "object", "required": False, "desc": "HTTP headers"},
        "body": {"type": ["string", "object"], "required": False, "desc": "Request body"},
        "timeout": {"type": "integer", "required": False, "default": 30, "desc": "Timeout in seconds"},
    },
    "web.search": {
        "query": {"type": "string", "required": True, "desc": "Search query"},
        "max_results": {"type": "integer", "required": False, "default": 8, "desc": "Max results (1-20)"},
        "region": {"type": "string", "required": False, "default": "wt-wt", "desc": "Region code (wt-wt=worldwide)"},
        "timelimit": {"type": "string", "required": False, "desc": "Time: d|w|m|y"},
        "safesearch": {"type": "string", "required": False, "default": "moderate", "desc": "off|moderate|on"},
        "use_cache": {"type": "boolean", "required": False, "default": True, "desc": "Use cached results"},
    },
    "web.extract": {
        "url": {"type": "string", "required": True, "desc": "URL to extract clean content from"},
        "output_format": {"type": "string", "required": False, "default": "markdown", "desc": "markdown|txt|xml"},
        "include_tables": {"type": "boolean", "required": False, "default": True, "desc": "Include tables"},
        "include_links": {"type": "boolean", "required": False, "default": True, "desc": "Include links"},
        "include_images": {"type": "boolean", "required": False, "default": False, "desc": "Include image references"},
        "filename": {"type": "string", "required": False, "desc": "Save extracted content to file"},
        "use_cache": {"type": "boolean", "required": False, "default": True, "desc": "Use cached results"},
    },
    "web.research": {
        "queries": {"type": "list", "required": True, "desc": "List of search queries"},
        "max_results": {"type": "integer", "required": False, "default": 5, "desc": "Max results per query"},
        "extract": {"type": "boolean", "required": False, "default": True, "desc": "Extract content from each URL"},
        "output_format": {"type": "string", "required": False, "default": "markdown", "desc": "markdown|txt|xml"},
        "use_cache": {"type": "boolean", "required": False, "default": True, "desc": "Use cached results"},
    },
    "file.list_dir": {
        "path": {"type": "string", "required": False, "default": ".", "desc": "Directory path"},
        "recursive": {"type": "boolean", "required": False, "default": False, "desc": "List recursively"},
        "pattern": {"type": "string", "required": False, "default": "*", "desc": "Glob pattern"},
        "include_hidden": {"type": "boolean", "required": False, "default": False, "desc": "Include hidden files"},
        "max_depth": {"type": "integer", "required": False, "default": -1, "desc": "Max recursion depth"},
    },
    "file.copy": {
        "source": {"type": "string", "required": True, "desc": "Source path"},
        "destination": {"type": "string", "required": True, "desc": "Destination path"},
    },
    "file.move": {
        "source": {"type": "string", "required": True, "desc": "Source path"},
        "destination": {"type": "string", "required": True, "desc": "Destination path"},
    },
    "file.delete": {
        "path": {"type": "string", "required": True, "desc": "Path to delete"},
        "recursive": {"type": "boolean", "required": False, "default": False, "desc": "Delete directories recursively"},
    },
    "file.zip": {
        "output": {"type": "string", "required": False, "default": "archive.zip", "desc": "Output ZIP filename"},
        "sources": {"type": "array", "required": True, "desc": "List of files/dirs to include"},
        "compression": {"type": "integer", "required": False, "default": 8, "desc": "ZIP compression method"},
    },
    "file.unzip": {
        "archive": {"type": "string", "required": True, "desc": "ZIP archive path"},
        "output_dir": {"type": "string", "required": False, "default": ".", "desc": "Extraction directory"},
    },
    "file.glob": {
        "pattern": {"type": "string", "required": True, "desc": "Glob pattern (e.g. **/*.py)"},
        "root": {"type": "string", "required": False, "default": ".", "desc": "Root directory"},
        "recursive": {"type": "boolean", "required": False, "default": True, "desc": "Recursive search"},
        "include_hidden": {"type": "boolean", "required": False, "default": False, "desc": "Include hidden files"},
    },
    "render_template": {
        "template": {"type": "string", "required": True, "desc": "Template string with {{var}} and filters"},
        "variables": {"type": "object", "required": False, "desc": "Variable values"},
    },
    "render_file_template": {
        "filename": {"type": "string", "required": True, "desc": "Template file path"},
        "variables": {"type": "object", "required": False, "desc": "Variable values"},
    },
}


def _var_set(params: dict, context: dict) -> dict:
    key = params.get("key")
    value = params.get("value")
    if key is None:
        return {"success": False, "error": "var.set requires 'key' parameter."}
    context["__vars__"] = context.get("__vars__", {})
    context["__vars__"][key] = value
    return {"success": True, "var_key": key, "var_value": value}


def _var_get(params: dict, context: dict) -> dict:
    key = params.get("key")
    default = params.get("default")
    if key is None:
        return {"success": False, "error": "var.get requires 'key' parameter."}
    vars_dict = context.get("__vars__", {})
    value = vars_dict.get(key, default)
    return {"success": True, "var_key": key, "var_value": value}


def _var_export(params: dict, context: dict) -> dict:
    key = params.get("key")
    if key is None:
        return {"success": False, "error": "var.export requires 'key' parameter."}
    vars_dict = context.get("__vars__", {})
    value = vars_dict.get(key)
    if value is None:
        return {"success": False, "error": f"Variable '{key}' not set."}
    os.environ[key] = str(value)
    return {"success": True, "var_key": key, "var_value": str(value), "action": "exported to os.environ"}


def _var_unset(params: dict, context: dict) -> dict:
    key = params.get("key")
    if key is None:
        return {"success": False, "error": "var.unset requires 'key' parameter."}
    vars_dict = context.get("__vars__", {})
    if key in vars_dict:
        del vars_dict[key]
        return {"success": True, "var_key": key, "action": "removed"}
    return {"success": True, "var_key": key, "action": "not found, no change"}


def _get_tool_info(params: dict) -> dict:
    tool_name = params.get("tool_name")
    if not tool_name:
        names = sorted(set(TOOL_REGISTRY.keys()) | set(BUILTIN_TOOLS.keys()))
        return {"success": True, "total": len(names), "tools": names}
    entry = TOOL_REGISTRY.get(tool_name)
    is_builtin = tool_name in BUILTIN_TOOLS
    if entry is None and not is_builtin:
        return {"success": False, "error": f"Tool '{tool_name}' not found."}
    schema = TOOL_SCHEMAS.get(tool_name) or BUILTIN_SCHEMAS.get(tool_name)
    cat = None
    for c, ts in TOOL_CATEGORIES.items():
        if tool_name in ts: cat = c; break
    info = {
        "tool_name": tool_name,
        "builtin": is_builtin,
        "category": cat or "Uncategorized",
    }
    if schema:
        info["params"] = {k: v for k, v in schema.items()}
        info["required_params"] = [k for k, v in schema.items() if v.get("required")]
    if entry:
        info["package"] = entry.get("package")
    return {"success": True, "tool_info": info}


BUILTIN_TOOLS = {
    "var.set": {"function": _var_set, "package": None},
    "var.get": {"function": _var_get, "package": None},
    "var.export": {"function": _var_export, "package": None},
    "var.unset": {"function": _var_unset, "package": None},
    "get_tool_info": {"function": _get_tool_info, "package": None},
}


BUILTIN_SCHEMAS = {
    "var.set": {
        "key": {"type": "string", "required": True, "desc": "Variable name"},
        "value": {"type": "any", "required": True, "desc": "Variable value"},
    },
    "var.get": {
        "key": {"type": "string", "required": True, "desc": "Variable name"},
        "default": {"type": "any", "required": False, "desc": "Default if not set"},
    },
    "var.export": {
        "key": {"type": "string", "required": True, "desc": "Variable name to export to os.environ"},
    },
    "var.unset": {
        "key": {"type": "string", "required": True, "desc": "Variable name to remove"},
    },
    "get_tool_info": {
        "tool_name": {"type": "string", "required": False, "desc": "Tool name (omit to list all)"},
    },
}


TOOL_CATEGORIES = {
    "Read & Extract": ["read_presentation", "read_document", "read_workbook", "read_csv", "read_json", "read_yaml", "read_pdf", "file.read_text", "extract_content"],
    "Generate & Write": ["create_presentation", "create_document", "create_workbook", "create_csv", "create_json", "create_yaml", "create_xml", "create_image", "create_svg", "create_qrcode", "create_plot", "create_pdf", "create_markdown", "create_html", "file.write_text"],
    "Convert": ["convert_document"],
    "Web": ["web.fetch", "web.fetch_json", "web.search", "web.extract", "web.research"],
    "File Ops": ["file.list_dir", "file.copy", "file.move", "file.delete", "file.zip", "file.unzip", "file.glob"],
    "Template": ["render_template", "render_file_template"],
    "Variables": ["var.set", "var.get", "var.export", "var.unset"],
    "Introspection": ["get_tool_info"],
}
