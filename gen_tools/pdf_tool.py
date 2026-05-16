import os
import tempfile
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image, PageBreak, PageTemplate, Frame, BaseDocTemplate
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch, mm
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, letter
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT

cm = 28.3465  # points per cm (72 dpi * cm / inch)


def create_pdf(params: dict) -> dict:
    mode = params.get("mode", "auto")
    if mode == "html":
        return _create_pdf_via_html(params)
    return _create_pdf_via_reportlab(params)


def _create_pdf_via_html(params: dict) -> dict:
    try:
        import weasyprint
    except ImportError:
        return {"success": False, "error": "weasyprint required for html mode. Install: pip install weasyprint"}

    try:
        filename = params.get("filename", "document.pdf")
        html_content = params.get("html", "")

        if not html_content:
            styles = params.get("css", "")
            content = params.get("content", [])
            html_content = _build_html(params.get("title", "Document"), content, styles, params.get("lang", "en"))

        weasyprint.HTML(string=html_content).write_pdf(filename)
        return {"success": True, "path": filename, "mode": "html"}

    except Exception as e:
        return {"success": False, "error": f"HTML→PDF failed: {e}"}


def _build_html(title: str, content: list, css: str = "", lang: str = "en") -> str:
    parts = ["<!DOCTYPE html>", f'<html lang="{lang}">', "<head>", "<meta charset=\"utf-8\">"]
    styles = """
    @page { margin: 2cm; }
    body { font-family: 'DejaVu Serif', serif; font-size: 11pt; line-height: 1.5; color: #1a1a1a; }
    h1 { font-size: 24pt; color: #1a1a1a; border-bottom: 2px solid #2c3e50; padding-bottom: 8px; }
    h2 { font-size: 18pt; color: #2c3e50; }
    h3 { font-size: 14pt; color: #34495e; }
    table { border-collapse: collapse; width: 100%; margin: 12px 0; }
    th { background: #2c3e50; color: white; padding: 8px; text-align: left; }
    td { padding: 6px 8px; border-bottom: 1px solid #ddd; }
    tr:nth-child(even) { background: #f8f9fa; }
    code { background: #f0f0f0; padding: 2px 6px; border-radius: 3px; font-size: 10pt; }
    pre { background: #f8f8f8; padding: 12px; border-left: 3px solid #2c3e50; overflow-x: auto; }
    blockquote { border-left: 3px solid #2c3e50; margin: 12px 0; padding: 8px 16px; color: #555; }
    img { max-width: 100%; height: auto; }
    .page-break { page-break-before: always; }
    """
    parts.append(f"<style>{styles}\n{css}</style>")
    parts.append(f"<title>{title}</title></head><body>")
    _render_html_content(parts, content)
    parts.append("</body></html>")
    return "\n".join(parts)


def _render_html_content(parts: list, content: list):
    for item in content:
        if isinstance(item, str):
            parts.append(f"<p>{item}</p>")
            continue
        t = item.get("type", "paragraph")
        text = item.get("text", "")

        if t == "heading":
            level = min(item.get("level", 1), 6)
            parts.append(f"<h{level}>{text}</h{level}>")
        elif t == "paragraph":
            if item.get("bold") or item.get("italic"):
                inner = text
                if item.get("bold"): inner = f"<strong>{inner}</strong>"
                if item.get("italic"): inner = f"<em>{inner}</em>"
                parts.append(f"<p>{inner}</p>")
            else:
                parts.append(f"<p>{text}</p>")
        elif t == "code":
            lang = item.get("language", "")
            parts.append(f"<pre><code>{text}</code></pre>")
        elif t == "blockquote":
            parts.append(f"<blockquote><p>{text}</p></blockquote>")
        elif t == "bullet_list":
            parts.append("<ul>")
            for li in item.get("items", []): parts.append(f"<li>{li}</li>")
            parts.append("</ul>")
        elif t == "numbered_list":
            parts.append("<ol>")
            for li in item.get("items", []): parts.append(f"<li>{li}</li>")
            parts.append("</ol>")
        elif t == "table":
            parts.append(_build_html_table(item.get("headers", []), item.get("rows", [])))
        elif t == "image":
            src = item.get("src", "") or item.get("path", "")
            alt = item.get("alt", "")
            width = item.get("width", "")
            w = f' width="{width}"' if width else ""
            parts.append(f'<img src="{src}" alt="{alt}"{w}>')
        elif t == "page_break":
            parts.append('<div class="page-break"></div>')
        elif t == "horizontal_rule":
            parts.append("<hr>")
        elif t == "raw":
            parts.append(text)


def _build_html_table(headers: list, rows: list) -> str:
    parts = ["<table>"]
    if headers:
        parts.append("<thead><tr>" + "".join(f"<th>{h}</th>" for h in headers) + "</tr></thead>")
    if rows:
        parts.append("<tbody>")
        for row in rows:
            parts.append("<tr>" + "".join(f"<td>{c}</td>" for c in row) + "</tr>")
        parts.append("</tbody>")
    parts.append("</table>")
    return "\n".join(parts)


def _create_pdf_via_reportlab(params: dict) -> dict:
    try:
        filename = params.get("filename", "document.pdf")
        page_size = params.get("page_size", "A4").upper()
        size = {"A4": A4, "LETTER": letter}.get(page_size, A4)
        orientation = params.get("orientation", "portrait")

        doc = SimpleDocTemplate(filename, pagesize=size, leftMargin=2*cm, rightMargin=2*cm, topMargin=2*cm, bottomMargin=2*cm)
        styles = getSampleStyleSheet()
        story = []

        if "title" in params:
            story.append(Paragraph(params["title"], styles["Title"]))
            story.append(Spacer(1, 0.3 * inch))

        _render_reportlab_content(params.get("content", []), story, styles)

        doc.build(story)
        return {"success": True, "path": filename, "mode": "reportlab"}
    except Exception as e:
        return {"success": False, "error": str(e)}


def _render_reportlab_content(content: list, story: list, styles):
    for item in content:
        if isinstance(item, str):
            story.append(Paragraph(item, styles["Normal"]))
            story.append(Spacer(1, 0.1 * inch))
        elif isinstance(item, dict):
            t = item.get("type", "paragraph")
            if t == "paragraph":
                text = item.get("text", "")
                if item.get("bold") and item.get("italic"):
                    text = f"<b><i>{text}</i></b>"
                elif item.get("bold"):
                    text = f"<b>{text}</b>"
                elif item.get("italic"):
                    text = f"<i>{text}</i>"
                s = styles.get(item.get("style", "Normal"), styles["Normal"])
                story.append(Paragraph(text, s))
                story.append(Spacer(1, 0.1 * inch))
            elif t == "heading":
                level = min(item.get("level", 1), 6)
                s = styles.get(f"Heading{level}", styles["Heading1"])
                story.append(Paragraph(item.get("text", ""), s))
                story.append(Spacer(1, 0.15 * inch))
            elif t == "code":
                s = ParagraphStyle("Code", parent=styles["Code"], fontName="Courier", fontSize=9, leftIndent=12, spaceAfter=12)
                story.append(Paragraph(item.get("text", "").replace("\n", "<br/>"), s))
            elif t == "spacer":
                story.append(Spacer(1, item.get("height", 0.2) * inch))
            elif t == "page_break":
                story.append(PageBreak())
            elif t == "table":
                _add_reportlab_table(item, story)
            elif t == "image":
                path = item.get("path") or item.get("src", "")
                if path and os.path.exists(path):
                    w = item.get("width", 6) * inch
                    h = item.get("height", 4) * inch
                    story.append(Image(path, width=w, height=h))
                    story.append(Spacer(1, 0.1 * inch))
            elif t == "bullet_list":
                for li in item.get("items", []):
                    story.append(Paragraph(f"• {li}", styles["Normal"]))
                story.append(Spacer(1, 0.1 * inch))
            elif t == "numbered_list":
                for i, li in enumerate(item.get("items", []), 1):
                    story.append(Paragraph(f"{i}. {li}", styles["Normal"]))
                story.append(Spacer(1, 0.1 * inch))


def _add_reportlab_table(item: dict, story: list):
    headers = item.get("headers", [])
    rows_data = item.get("rows", [])
    table_data = [headers] + [list(r) for r in rows_data] if headers else [list(r) for r in rows_data]
    if not table_data: return

    t = Table(table_data)
    style_cmds = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2c3e50")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#cccccc")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.HexColor("#f8f9fa"), colors.white]),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]
    t.setStyle(TableStyle(style_cmds))
    story.append(t)
    story.append(Spacer(1, 0.15 * inch))


def read_pdf(params: dict) -> dict:
    try:
        filename = params.get("filename")
        if not filename: return {"success": False, "error": "Filename required."}
        if not os.path.exists(filename): return {"success": False, "error": f"File not found: {filename}"}

        max_pages = params.get("max_pages", 0)
        page_numbers = params.get("page_numbers")
        extract_tables = params.get("extract_tables", True)
        preserve_layout = params.get("preserve_layout", False)

        import pdfplumber

        pages_data = []
        all_text = []
        with pdfplumber.open(filename) as pdf:
            meta = pdf.metadata or {}
            total = len(pdf.pages)
            pages_to_read = []
            if page_numbers: pages_to_read = [p for p in page_numbers if 1 <= p <= total]
            elif max_pages > 0: pages_to_read = list(range(1, min(max_pages + 1, total + 1)))
            else: pages_to_read = list(range(1, total + 1))

            for pn in pages_to_read:
                page = pdf.pages[pn - 1]
                text = page.extract_text() or ""

                # Layout-preserving text extraction
                layout_text = ""
                if preserve_layout:
                    try:
                        words = page.extract_words()
                        lines = {}
                        for w in words:
                            y = round(w["top"], 0)
                            lines.setdefault(y, []).append((w["x0"], w["text"]))
                        sorted_lines = []
                        for y in sorted(lines.keys()):
                            sorted_lines.append(" ".join(t for _, t in sorted(lines[y], key=lambda x: x[0])))
                        layout_text = "\n".join(sorted_lines)
                    except Exception:
                        layout_text = text

                tables = []
                if extract_tables:
                    raw_tables = page.extract_tables() or []
                    for t in raw_tables:
                        if t:
                            tables.append({"headers": t[0] if t else [], "rows": t[1:] if len(t) > 1 else []})

                pages_data.append({
                    "page_number": pn,
                    "text": layout_text if preserve_layout else text,
                    "word_count": len(text.split()),
                    "tables": tables,
                })
                all_text.append(layout_text if preserve_layout else text)

        return {
            "success": True,
            "filename": filename,
            "num_pages": total,
            "returned_pages": len(pages_data),
            "metadata": {"title": meta.get("Title"), "author": meta.get("Author"), "subject": meta.get("Subject"), "producer": meta.get("Producer")},
            "pages": pages_data,
            "content_text": "\n\n".join(all_text),
        }
    except Exception as e:
        return {"success": False, "error": str(e)}
