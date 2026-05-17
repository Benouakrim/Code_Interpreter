"""Export tool schemas as OpenAI function definitions or Anthropic tool blocks."""

import json
from .tool_registry import TOOL_REGISTRY, TOOL_SCHEMAS, BUILTIN_TOOLS, BUILTIN_SCHEMAS, TOOL_CATEGORIES


# Tool-level descriptions derived from category + name
_TOOL_DESCRIPTIONS = {
    "create_presentation": "Create a PowerPoint presentation. TOKEN-EFFICIENT: use 'template' (name from discover_templates) + 'variables' instead of inline content_slides. Use inline content only for one-off decks that no template fits.",
    "read_presentation": "Read and extract text content and structure from a PowerPoint file.",
    "create_document": "Create a Word document. TOKEN-EFFICIENT: use 'template' (name from discover_templates) + 'variables' instead of inline 'content'. Use inline content only for one-off documents that no template fits. Templates exist for: corporate_report, executive_summary, memo, invoice, meeting_minutes.",
    "read_document": "Read and extract text, formatting, tables, and metadata from a Word document.",
    "create_workbook": "Create a styled Excel workbook with multiple sheets, charts, formulas, merged cells, cell styling, freeze panes, auto-filter, and tab colors.",
    "read_workbook": "Read data from an Excel workbook with optional sheet filter, row/col limits, and formula extraction.",
    "create_csv": "Create a CSV file with headers and data rows.",
    "read_csv": "Read and parse a CSV file with configurable delimiter and header handling.",
    "create_json": "Create a JSON file from Python data structures.",
    "read_json": "Read and parse a JSON file.",
    "create_yaml": "Create a YAML file from Python data structures.",
    "read_yaml": "Read and parse a YAML file.",
    "create_xml": "Create an XML file from a raw XML string.",
    "create_image": "Create a simple solid-color image with configurable size and color.",
    "create_svg": "Create an SVG drawing with basic shapes (lines, rectangles, circles).",
    "create_qrcode": "Generate a QR code image from text data.",
    "create_plot": "Create a chart/plot (bar, line, pie, scatter, histogram, horizontal_bar, area) and save as PNG or SVG.",
    "create_pdf": "Create a PDF document. TOKEN-EFFICIENT: use 'template' (report|letter from discover_templates) + 'variables'. Use inline content only for one-off PDFs.",
    "read_pdf": "Read and extract text, tables, and metadata from a PDF file with optional layout-preserving mode.",
    "create_markdown": "Create a Markdown document with headings, paragraphs, lists, tables, code blocks, blockquotes, and links.",
    "create_html": "Create an HTML page from content blocks with optional inline CSS styling.",
    "file.write_text": "Write text content to a file with optional append mode and encoding settings.",
    "file.read_text": "Read text from a file with optional line range extraction (head, tail, start_line, end_line).",
    "extract_content": "Extract text content from any file type (PDF, DOCX, XLSX, CSV, JSON, YAML, HTML, images via OCR). Returns metadata, structure, and optional markdown conversion.",
    "convert_document": "Convert between document formats: csv/docx/pdf, json/html/xlsx, md/html/docx/pdf/txt, html/md/txt/pdf/docx, xlsx/csv/json, docx/md/txt/pdf, pdf/md/txt.",
    "web.fetch": "Fetch a URL with configurable HTTP method, headers, body, timeout, and optional trafilatura content extraction. Supports file downloads.",
    "web.fetch_json": "Fetch a JSON response from a URL with configurable headers and timeout.",
    "web.search": "Search the web using DuckDuckGo with configurable region, timelimit, and safesearch settings. Returns title, URL, and body snippet per result.",
    "web.extract": "Extract clean readable content from a URL using trafilatura. Supports markdown, text, or XML output with optional tables, links, and images.",
    "web.research": "Multi-query web research: searches multiple queries, deduplicates results, and optionally extracts full content from each URL. Returns compiled results with query origin tracking.",
    "file.list_dir": "List directory contents with optional recursive search, glob pattern filtering, and hidden file inclusion.",
    "file.copy": "Copy a file or directory from source to destination.",
    "file.move": "Move or rename a file or directory.",
    "file.delete": "Delete a file or directory with optional recursive deletion.",
    "file.zip": "Create a ZIP archive from a list of files and directories.",
    "file.unzip": "Extract a ZIP archive to a directory.",
    "file.glob": "Search for files matching a glob pattern with optional recursion and hidden file inclusion.",
    "render_template": "Render a template string with {{variable}} substitution and optional filters (upper, lower, title, trim, currency).",
    "render_file_template": "Read a template file, render it with {{variable}} substitution, and write the output.",
    "compile_template": "Compile a list of content blocks into a named, reusable template. Future calls can use just the template name + variables instead of inline content.",
    "discover_templates": "List all available templates (built-in and user-compiled), optionally filtered by format (docx/pptx/pdf).",
    "var.set": "Set a variable in the execution context for reuse across actions.",
    "var.get": "Retrieve a variable value from the execution context with optional default.",
    "var.export": "Export a variable from execution context to the OS environment.",
    "var.unset": "Remove a variable from the execution context.",
    "get_tool_info": "List all available tools or get detailed schema and metadata for a specific tool.",
}

_TYPE_MAP = {
    "string": "string",
    "integer": "integer",
    "boolean": "boolean",
    "array": "array",
    "list": "array",
    "object": "object",
    "dict": "object",
    "any": "string",
}


def _resolve_type(schema_type):
    """Convert internal type notation to JSON Schema type."""
    if isinstance(schema_type, list):
        types = [_resolve_type(t) for t in schema_type]
        # JSON Schema supports arrays of types
        return types if len(types) > 1 else types[0]
    return _TYPE_MAP.get(schema_type, "string")


def _schema_to_json_schema(params_schema: dict) -> dict:
    """Convert internal param schema to JSON Schema properties dict + required list."""
    properties = {}
    required = []
    for name, info in params_schema.items():
        js_type = _resolve_type(info.get("type", "string"))
        prop = {"type": js_type}
        desc = info.get("desc", "")
        default = info.get("default")
        if desc:
            prop["description"] = desc
        if default is not None:
            prop["default"] = default
        properties[name] = prop
        if info.get("required"):
            required.append(name)
    return {
        "type": "object",
        "properties": properties,
        "required": required,
    }


def to_openai_tools() -> list[dict]:
    """Export all tools as OpenAI function-calling format."""
    tools = []
    all_tools = {}
    all_tools.update({k: TOOL_SCHEMAS.get(k, {}) for k in TOOL_REGISTRY})
    all_tools.update({k: BUILTIN_SCHEMAS.get(k, {}) for k in BUILTIN_TOOLS})

    for name in sorted(all_tools):
        schema = all_tools[name]
        desc = _TOOL_DESCRIPTIONS.get(name, f"{name} tool.")
        parameters = _schema_to_json_schema(schema) if schema else {"type": "object", "properties": {}}
        tools.append({
            "type": "function",
            "function": {
                "name": name.replace(".", "__"),
                "description": desc,
                "parameters": parameters,
            },
        })
    return tools


def to_anthropic_tools() -> list[dict]:
    """Export all tools as Anthropic tool block format."""
    tools = []
    all_tools = {}
    all_tools.update({k: TOOL_SCHEMAS.get(k, {}) for k in TOOL_REGISTRY})
    all_tools.update({k: BUILTIN_SCHEMAS.get(k, {}) for k in BUILTIN_TOOLS})

    for name in sorted(all_tools):
        schema = all_tools[name]
        desc = _TOOL_DESCRIPTIONS.get(name, f"{name} tool.")
        input_schema = _schema_to_json_schema(schema) if schema else {"type": "object", "properties": {}}
        tools.append({
            "name": name.replace(".", "__"),
            "description": desc,
            "input_schema": input_schema,
        })
    return tools


def to_openai_tools_json(indent: int = 2) -> str:
    return json.dumps(to_openai_tools(), indent=indent, ensure_ascii=False)


def to_anthropic_tools_json(indent: int = 2) -> str:
    return json.dumps(to_anthropic_tools(), indent=indent, ensure_ascii=False)
