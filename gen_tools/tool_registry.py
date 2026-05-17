import os
from . import pptx_tool, docx_tool, xlsx_tool, csv_tool, json_tool, yaml_tool
from . import xml_tool, image_tool, svg_tool, qrcode_tool, plot_tool, pdf_tool
from . import markdown_tool, html_tool, file_tool, content_tool, convert_tool
from . import web_tool, file_ops_tool, template_tool, data_tool, analyze_tool

from .pptx_tool import create_presentation, read_presentation
from .docx_tool import create_document, read_document, edit_document
from .xlsx_tool import create_workbook, read_workbook, edit_workbook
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
from .template_tool import render_template, render_file_template, compile_template, discover_templates as discover_templates_util
from .data_tool import read_data, inspect_data, filter_data, sort_data, group_data, join_data, transform_data, clean_data, pivot_data, sample_data
from .analyze_tool import describe_data, correlate_data, detect_outliers, freq_table, time_series_stats, audit_data, validate_formula, check_consistency, scan_anomalies, cross_validate

TOOL_REGISTRY = {
    "create_presentation": {"function": create_presentation, "package": "python-pptx"},
    "read_presentation": {"function": read_presentation, "package": "python-pptx"},
    "create_document": {"function": create_document, "package": "python-docx"},
    "read_document": {"function": read_document, "package": "python-docx"},
    "edit_document": {"function": edit_document, "package": "python-docx"},
    "create_workbook": {"function": create_workbook, "package": "openpyxl"},
    "read_workbook": {"function": read_workbook, "package": "openpyxl"},
    "edit_workbook": {"function": edit_workbook, "package": "openpyxl"},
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
    "compile_template": {"function": compile_template, "package": None},
    "discover_templates": {"function": discover_templates_util, "package": None},
    "read_data": {"function": read_data, "package": "pandas"},
    "inspect_data": {"function": inspect_data, "package": "pandas"},
    "filter_data": {"function": filter_data, "package": "pandas"},
    "sort_data": {"function": sort_data, "package": "pandas"},
    "group_data": {"function": group_data, "package": "pandas"},
    "join_data": {"function": join_data, "package": "pandas"},
    "transform_data": {"function": transform_data, "package": "pandas"},
    "clean_data": {"function": clean_data, "package": "pandas"},
    "pivot_data": {"function": pivot_data, "package": "pandas"},
    "sample_data": {"function": sample_data, "package": "pandas"},
    "describe_data": {"function": describe_data, "package": "scipy"},
    "correlate_data": {"function": correlate_data, "package": "scipy"},
    "detect_outliers": {"function": detect_outliers, "package": "scipy"},
    "freq_table": {"function": freq_table, "package": "pandas"},
    "time_series_stats": {"function": time_series_stats, "package": "pandas"},
    "audit_data": {"function": audit_data, "package": "pandas"},
    "validate_formula": {"function": validate_formula, "package": "pandas"},
    "check_consistency": {"function": check_consistency, "package": "pandas"},
    "scan_anomalies": {"function": scan_anomalies, "package": "pandas"},
    "cross_validate": {"function": cross_validate, "package": "pandas"},
}


TOOL_SCHEMAS = {
    "create_presentation": {
        "filename": {"type": "string", "required": False, "default": "presentation.pptx", "desc": "Output PPTX filename"},
        "template": {"type": "string", "required": False, "desc": "PREFERRED: template name (corporate_deck, pitch_deck) or path to .json template. Use discover_templates to find available ones. Far more token-efficient than inline slides."},
        "variables": {"type": "object", "required": False, "desc": "PREFERRED: template variables {key: value}. Most token-efficient way. Provide bullet_points, table data, etc. through variables."},
        "title_slide": {"type": "object", "required": False, "desc": "{title, subtitle, image_path, image_url} — use variables instead when using template."},
        "content_slides": {"type": "array", "required": False, "desc": "FALLBACK: list of slides with title, bullet_points, table. Only for one-off decks."},
        "chart_slides": {"type": "array", "required": False, "desc": "List of charts with type, labels, values, title, color"},
        "image_slides": {"type": "array", "required": False, "desc": "List of image slides with title, image_path, caption"},
        "theme": {"type": ["string", "object"], "required": False, "desc": "Theme preset name or theme dict"},
        "content_file": {"type": "string", "required": False, "desc": "Load slide definitions from JSON file"},
    },
    "read_presentation": {
        "filename": {"type": "string", "required": True, "desc": "Path to PPTX file"},
    },
    "create_document": {
        "filename": {"type": "string", "required": False, "default": "document.docx", "desc": "Output DOCX filename"},
        "template": {"type": "string", "required": False, "desc": "PREFERRED: template name (corporate_report, executive_summary, memo, invoice, meeting_minutes) or path to .json template. Use discover_templates to find available ones. Far more token-efficient than inline content."},
        "variables": {"type": "object", "required": False, "desc": "PREFERRED: template variables {key: value}. Only data, no structure. Use with 'template' name. Most token-efficient path."},
        "cover": {"type": ["object", "boolean"], "required": False, "desc": "Enable cover page with separate header/footer"},
        "header": {"type": "object", "required": False, "desc": "{text, alignment, font_size, font_color, bold} page header"},
        "footer": {"type": "object", "required": False, "desc": "{text, alignment, font_size, font_color, bold, include_page_number} page footer"},
        "theme": {"type": ["string", "object"], "required": False, "desc": "Theme preset name or theme dict"},
        "default_font": {"type": "object", "required": False, "desc": "{name, size, color} default style"},
        "page_size": {"type": "string", "required": False, "default": "A4", "desc": "A4|LETTER|A3|LEGAL"},
        "orientation": {"type": "string", "required": False, "default": "portrait", "desc": "portrait|landscape"},
        "template_path": {"type": "string", "required": False, "desc": "Path to template DOCX (for template mode)"},
        "mode": {"type": "string", "required": False, "default": "content", "desc": "content or template"},
        "content_file": {"type": "string", "required": False, "desc": "Load content from JSON file"},
        "content": {"type": "array", "required": False, "desc": "FALLBACK: inline content blocks (heading, paragraph, table, etc). Only for one-off documents that no template fits. Use template+variables for efficiency."},
    },
    "read_document": {
        "filename": {"type": "string", "required": True, "desc": "Path to DOCX file"},
    },
    "edit_document": {
        "filename": {"type": "string", "required": True, "desc": "Path to existing DOCX file to edit"},
        "operations": {"type": "array", "required": True, "desc": "List of edit operations. Each: {type, ...}. Types: insert_paragraph (position/after_text,text,style,bold,font_size), set_text (position,text), append_text (position,text,bold,italic,font_size), replace_text (old_text,new_text,occurrence), delete_paragraph (position), set_heading (position,text,level), insert_page_break (position), insert_table (position,headers,rows)"},
    },
    "create_workbook": {
        "filename": {"type": "string", "required": False, "default": "workbook.xlsx", "desc": "Output XLSX filename"},
        "theme": {"type": ["string", "object"], "required": False, "desc": "Theme preset name or theme dict. See create_presentation theme for details."},
        "sheets": {"type": "array", "required": True, "desc": "Sheets. Each sheet supports: name, headers, data, col_widths, header_style, row_styles, formulas, merges, cell_styles, charts, freeze_panes, auto_filter, tab_color, data_validations (dropdown lists with type/formula1/range/error), conditional_formatting (type: cell_is/formula/color_scale/data_bar/icon_set/duplicate/unique/top10/above_average with range/format/colors), pivot_tables (row_field/col_field/value_field/aggregation: sum|avg|count|max|min/destination/show_totals)"},
    },
    "read_workbook": {
        "filename": {"type": "string", "required": True, "desc": "Path to XLSX file"},
        "sheet": {"type": "string", "required": False, "desc": "Specific sheet name (optional)"},
        "max_rows": {"type": "integer", "required": False, "default": 50, "desc": "Max rows to return"},
        "max_cols": {"type": "integer", "required": False, "default": 30, "desc": "Max cols to return"},
        "include_headers": {"type": "boolean", "required": False, "default": True, "desc": "Treat first row as headers"},
    },
    "edit_workbook": {
        "filename": {"type": "string", "required": True, "desc": "Path to existing XLSX file to edit"},
        "operations": {"type": "array", "required": True, "desc": "List of edit operations. Each: {type, sheet, ...}. Types: insert_rows (row,count,data), delete_rows (row,count), insert_columns (column,count,headers,data), delete_columns (column,count), set_cell (cell,value), set_range (start_cell,headers,rows), hide_rows (row,count), unhide_rows (row,count), hide_columns (column,count), unhide_columns (column,count), hide_sheet, unhide_sheet, delete_sheet"},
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
        "template": {"type": "string", "required": False, "desc": "PREFERRED: template name (report, letter) or path to .json template"},
        "variables": {"type": "object", "required": False, "desc": "PREFERRED: template variables {key: value}"},
        "title": {"type": "string", "required": False, "desc": "Document title"},
        "mode": {"type": "string", "required": False, "default": "auto", "desc": "auto (reportlab), html (weasyprint)"},
        "content": {"type": "array", "required": False, "desc": "FALLBACK: inline content blocks. Only for one-off PDFs."},
        "html": {"type": "string", "required": False, "desc": "Full HTML string (for mode=html)"},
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
    "compile_template": {
        "name": {"type": "string", "required": True, "desc": "Template name (used as lookup key for future use)"},
        "format": {"type": "string", "required": False, "default": "docx", "desc": "docx|pptx|pdf"},
        "content": {"type": "array", "required": True, "desc": "Content blocks to compile into a reusable template"},
        "theme": {"type": ["string", "object"], "required": False, "desc": "Theme preset or dict"},
        "default_font": {"type": "object", "required": False, "desc": "Default font for DOCX templates"},
        "header": {"type": "object", "required": False, "desc": "Page header config"},
        "footer": {"type": "object", "required": False, "desc": "Page footer config"},
        "page_size": {"type": "string", "required": False, "desc": "A4|LETTER"},
        "orientation": {"type": "string", "required": False, "desc": "portrait|landscape"},
        "description": {"type": "string", "required": False, "desc": "Human-readable template description"},
        "version": {"type": "string", "required": False, "default": "1.0", "desc": "Template version"},
    },
    "discover_templates": {
        "format": {"type": "string", "required": False, "desc": "Filter by format: docx|pptx|pdf (omit for all)"},
    },
    "read_data": {
        "filename": {"type": "string", "required": True, "desc": "Path to CSV/XLSX/JSON/YAML file"},
        "sheet": {"type": "string", "required": False, "desc": "Sheet name (for XLSX)"},
        "delimiter": {"type": "string", "required": False, "default": ",", "desc": "CSV delimiter"},
        "skiprows": {"type": "integer", "required": False, "default": 0, "desc": "Number of rows to skip before header"},
        "max_rows": {"type": "integer", "required": False, "default": 0, "desc": "Max rows to return (0=all)"},
    },
    "inspect_data": {
        "headers": {"type": "array", "required": False, "desc": "Column headers"},
        "rows": {"type": "array", "required": False, "desc": "Data rows"},
        "data": {"type": "string", "required": False, "desc": "Filename to load data from"},
        "filename": {"type": "string", "required": False, "desc": "Path to data file"},
        "columns": {"type": "array", "required": False, "desc": "Columns to inspect (omit for all)"},
    },
    "filter_data": {
        "headers": {"type": "array", "required": False, "desc": "Column headers"},
        "rows": {"type": "array", "required": False, "desc": "Data rows"},
        "data": {"type": "string", "required": False, "desc": "Filename to load data from"},
        "conditions": {"type": "array", "required": True, "desc": "List of {column, operator, value}. Operators: eq, ne, gt, ge, lt, le, in, not_in, contains, between, is_null, not_null"},
    },
    "sort_data": {
        "headers": {"type": "array", "required": False, "desc": "Column headers"},
        "rows": {"type": "array", "required": False, "desc": "Data rows"},
        "sort_by": {"type": ["string", "array"], "required": True, "desc": "Column name(s) to sort by"},
        "ascending": {"type": ["boolean", "array"], "required": False, "default": True, "desc": "Ascending or list per column"},
    },
    "group_data": {
        "headers": {"type": "array", "required": False, "desc": "Column headers"},
        "rows": {"type": "array", "required": False, "desc": "Data rows"},
        "group_by": {"type": "array", "required": True, "desc": "Column(s) to group by"},
        "aggregations": {"type": "array", "required": False, "desc": "[{column, agg, as_name}]. Agg: sum, mean, count, min, max, std, var, first, last, nunique"},
    },
    "join_data": {
        "left": {"type": "object", "required": True, "desc": "Left dataset: {headers, rows} or {data: filename}"},
        "right": {"type": "object", "required": True, "desc": "Right dataset: {headers, rows} or {data: filename}"},
        "how": {"type": "string", "required": False, "default": "left", "desc": "left|right|inner|outer"},
        "on": {"type": "string", "required": False, "desc": "Join key column (same name in both)"},
        "left_on": {"type": "string", "required": False, "desc": "Left join key column"},
        "right_on": {"type": "string", "required": False, "desc": "Right join key column"},
    },
    "transform_data": {
        "headers": {"type": "array", "required": False, "desc": "Column headers"},
        "rows": {"type": "array", "required": False, "desc": "Data rows"},
        "mutations": {"type": "array", "required": True, "desc": "[{column, expression, value, drop, dtype}]. Use expression for computed columns, value for literal, drop=true to remove column"},
        "rename": {"type": "object", "required": False, "desc": "{old_name: new_name, ...}"},
    },
    "clean_data": {
        "headers": {"type": "array", "required": False, "desc": "Column headers"},
        "rows": {"type": "array", "required": False, "desc": "Data rows"},
        "missing": {"type": "object", "required": False, "desc": "{strategy: drop|fill|ffill|bfill|interpolate, fill_value, columns}"},
        "deduplicate": {"type": "boolean", "required": False, "desc": "Remove duplicate rows"},
        "dedup_columns": {"type": "array", "required": False, "desc": "Columns to check for dupes"},
        "parse_dates": {"type": "array", "required": False, "desc": "Column names to parse as dates"},
        "types": {"type": "object", "required": False, "desc": "{column: dtype, ...}"},
    },
    "pivot_data": {
        "headers": {"type": "array", "required": False, "desc": "Column headers"},
        "rows": {"type": "array", "required": False, "desc": "Data rows"},
        "mode": {"type": "string", "required": False, "default": "pivot", "desc": "pivot|melt|pivot_table"},
        "index": {"type": "string", "required": False, "desc": "Index column (pivot modes)"},
        "columns": {"type": "string", "required": False, "desc": "Column to spread (pivot modes)"},
        "values": {"type": "string", "required": False, "desc": "Value column (pivot modes)"},
        "aggfunc": {"type": "string", "required": False, "default": "mean", "desc": "Aggregation for pivot_table"},
        "id_vars": {"type": "array", "required": False, "desc": "ID columns (melt mode)"},
        "value_vars": {"type": "array", "required": False, "desc": "Columns to unpivot (melt mode)"},
    },
    "sample_data": {
        "headers": {"type": "array", "required": False, "desc": "Column headers"},
        "rows": {"type": "array", "required": False, "desc": "Data rows"},
        "n": {"type": "integer", "required": False, "default": 100, "desc": "Number of samples"},
        "frac": {"type": "number", "required": False, "desc": "Fraction of data to sample (overrides n)"},
        "random_state": {"type": "integer", "required": False, "desc": "Random seed for reproducibility"},
    },
    "describe_data": {
        "headers": {"type": "array", "required": False, "desc": "Column headers"},
        "rows": {"type": "array", "required": False, "desc": "Data rows"},
        "data": {"type": "string", "required": False, "desc": "Filename to load data from"},
        "columns": {"type": "array", "required": False, "desc": "Columns to describe (omit for all numeric)"},
    },
    "correlate_data": {
        "headers": {"type": "array", "required": False, "desc": "Column headers"},
        "rows": {"type": "array", "required": False, "desc": "Data rows"},
        "method": {"type": "string", "required": False, "default": "pearson", "desc": "pearson|spearman|kendall"},
        "columns": {"type": "array", "required": False, "desc": "Columns to correlate (omit for all numeric)"},
    },
    "detect_outliers": {
        "headers": {"type": "array", "required": False, "desc": "Column headers"},
        "rows": {"type": "array", "required": False, "desc": "Data rows"},
        "method": {"type": "string", "required": False, "default": "iqr", "desc": "iqr|zscore"},
        "columns": {"type": "array", "required": False, "desc": "Columns to check"},
        "threshold": {"type": "number", "required": False, "default": 1.5, "desc": "IQR multiplier or Z-score threshold"},
    },
    "freq_table": {
        "headers": {"type": "array", "required": False, "desc": "Column headers"},
        "rows": {"type": "array", "required": False, "desc": "Data rows"},
        "column": {"type": "string", "required": True, "desc": "Column to tabulate"},
        "cross_column": {"type": "string", "required": False, "desc": "Optional second column for cross-tabulation"},
        "normalize": {"type": "boolean", "required": False, "default": False, "desc": "Show proportions instead of counts"},
    },
    "time_series_stats": {
        "headers": {"type": "array", "required": False, "desc": "Column headers"},
        "rows": {"type": "array", "required": False, "desc": "Data rows"},
        "date_column": {"type": "string", "required": False, "desc": "Date column for ordering"},
        "value_column": {"type": "string", "required": True, "desc": "Numeric column to analyze"},
        "operations": {"type": "object", "required": False, "desc": "{rolling_window: N, diff, pct_change, cumsum, cumprod}"},
    },
    "audit_data": {
        "headers": {"type": "array", "required": False, "desc": "Column headers"},
        "rows": {"type": "array", "required": False, "desc": "Data rows"},
        "data": {"type": "string", "required": False, "desc": "Filename to load data from"},
        "checks": {"type": "array", "required": True, "desc": "List of audit checks. Each: {label, column, function (sum|count|nunique|mean|min|max|std), expected, tolerance (optional), group_by (optional), group_value (optional)}"},
    },
    "validate_formula": {
        "headers": {"type": "array", "required": False, "desc": "Column headers"},
        "rows": {"type": "array", "required": False, "desc": "Data rows"},
        "data": {"type": "string", "required": False, "desc": "Filename to load data from"},
        "checks": {"type": "array", "required": True, "desc": "List of formula checks. Each: {label, expression (pandas eval string), expected (default 0), tolerance (default 0.01)}"},
    },
    "check_consistency": {
        "headers": {"type": "array", "required": False, "desc": "Column headers"},
        "rows": {"type": "array", "required": False, "desc": "Data rows"},
        "data": {"type": "string", "required": False, "desc": "Filename to load data from"},
        "key_column": {"type": "string", "required": True, "desc": "Grouping key (e.g. Produit)"},
        "check_columns": {"type": "array", "required": True, "desc": "Columns to check for consistency within each group (e.g. Catégorie, Sous-Catégorie)"},
        "aggregate_columns": {"type": "array", "required": False, "desc": "Numeric columns to sum/mean per group"},
    },
    "scan_anomalies": {
        "headers": {"type": "array", "required": False, "desc": "Column headers"},
        "rows": {"type": "array", "required": False, "desc": "Data rows"},
        "data": {"type": "string", "required": False, "desc": "Filename to load data from"},
        "zero_threshold": {"type": "number", "required": False, "default": 0.001, "desc": "Max absolute value to consider 'zero'"},
        "null_threshold": {"type": "number", "required": False, "default": 0.05, "desc": "Max null rate before flagging"},
        "outlier_threshold": {"type": "number", "required": False, "default": 3.0, "desc": "Z-score threshold for outliers"},
        "discount_threshold": {"type": "number", "required": False, "default": 50, "desc": "Max percentage before flagging high discounts"},
    },
    "cross_validate": {
        "source": {"type": "object", "required": True, "desc": "Source dataset spec: {headers, rows} or {data: filename}"},
        "target": {"type": "object", "required": True, "desc": "Target dataset spec (summary/reference): {headers, rows} or {data: filename}"},
        "key_column": {"type": "string", "required": True, "desc": "Common key column to join on (must exist in both)"},
        "cross_checks": {"type": "array", "required": True, "desc": "List of cross-checks. Each: {label, source_column, target_column, function (sum|mean|count|nunique|min|max|std), tolerance (default 0.02)}"},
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
    "Generate & Write": ["create_presentation", "create_document", "create_workbook", "create_csv", "create_json", "create_yaml", "create_xml", "create_image", "create_svg", "create_qrcode", "create_plot", "create_pdf", "create_markdown", "create_html", "file.write_text", "edit_workbook", "edit_document"],
    "Data & Analysis": ["read_data", "inspect_data", "filter_data", "sort_data", "group_data", "join_data", "transform_data", "clean_data", "pivot_data", "sample_data", "describe_data", "correlate_data", "detect_outliers", "freq_table", "time_series_stats", "audit_data", "validate_formula", "check_consistency", "scan_anomalies", "cross_validate"],
    "Convert": ["convert_document"],
    "Web": ["web.fetch", "web.fetch_json", "web.search", "web.extract", "web.research"],
    "File Ops": ["file.list_dir", "file.copy", "file.move", "file.delete", "file.zip", "file.unzip", "file.glob"],
    "Template": ["render_template", "render_file_template", "compile_template", "discover_templates"],
    "Variables": ["var.set", "var.get", "var.export", "var.unset"],
    "Introspection": ["get_tool_info"],
}
