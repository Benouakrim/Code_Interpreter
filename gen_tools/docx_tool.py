import os, json, copy
from docx import Document
from docx.shared import Inches, Pt, RGBColor, Emu, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
from docx.enum.section import WD_ORIENT


def create_document(params: dict) -> dict:
    try:
        mode = params.get("mode", "content")

        if mode == "template":
            return _create_from_template(params)

        # Load content from file if content_file provided
        content = copy.deepcopy(params.get("content", []))
        content_file = params.get("content_file")
        if content_file and not content:
            if os.path.exists(content_file):
                with open(content_file, "r", encoding="utf-8") as f:
                    content = json.load(f)
            else:
                return {"success": False, "error": f"content_file not found: {content_file}"}

        doc = Document()

        # Default font
        df = params.get("default_font", {})
        if df.get("name"):
            style = doc.styles["Normal"]
            style.font.name = df["name"]
            if df.get("size"): style.font.size = Pt(df["size"])
            if df.get("color"):
                style.font.color.rgb = RGBColor(*_hex_to_rgb(df["color"]))

        # Page setup
        page_size = params.get("page_size")
        orientation = params.get("orientation", "portrait")
        if page_size:
            section = doc.sections[0]
            size_map = {"A4": (21.0, 29.7), "LETTER": (21.59, 27.94), "A3": (29.7, 42.0), "LEGAL": (21.59, 35.56)}
            if page_size.upper() in size_map:
                w, h = size_map[page_size.upper()]
                if orientation == "landscape": w, h = h, w
                section.page_width = Cm(w)
                section.page_height = Cm(h)

        # Header / Footer
        header_conf = params.get("header")
        footer_conf = params.get("footer")
        if header_conf or footer_conf:
            section = doc.sections[0]
            section.different_first_page_header_footer = bool(params.get("cover"))

        if header_conf:
            header = doc.sections[0].header
            hp = header.paragraphs[0]
            if isinstance(header_conf, dict):
                text = header_conf.get("text", "")
                hp.text = text
                if header_conf.get("alignment"):
                    align_map = {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER,
                                 "right": WD_ALIGN_PARAGRAPH.RIGHT}
                    hp.alignment = align_map.get(header_conf["alignment"].lower())
                if header_conf.get("font_size"):
                    for r in hp.runs: r.font.size = Pt(header_conf["font_size"])
                if header_conf.get("font_color"):
                    for r in hp.runs: r.font.color.rgb = RGBColor(*_hex_to_rgb(header_conf["font_color"]))
                if header_conf.get("bold"):
                    for r in hp.runs: r.bold = True
            else:
                hp.text = str(header_conf)

        if footer_conf:
            footer = doc.sections[0].footer
            fp = footer.paragraphs[0]
            if isinstance(footer_conf, dict):
                text = footer_conf.get("text", "")
                fp.text = text
                if footer_conf.get("alignment"):
                    align_map = {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER,
                                 "right": WD_ALIGN_PARAGRAPH.RIGHT}
                    fp.alignment = align_map.get(footer_conf["alignment"].lower())
                if footer_conf.get("font_size"):
                    for r in fp.runs: r.font.size = Pt(footer_conf["font_size"])
                if footer_conf.get("font_color"):
                    for r in fp.runs: r.font.color.rgb = RGBColor(*_hex_to_rgb(footer_conf["font_color"]))
                # Page number field
                if footer_conf.get("include_page_number"):
                    fp.clear()
                    if text:
                        run = fp.add_run(text)
                    # Add page number field
                    fldChar1 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>')
                    instrText = parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> PAGE </w:instrText>')
                    fldChar2 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>')
                    run = fp.add_run()
                    run._r.append(fldChar1)
                    run2 = fp.add_run()
                    run2._r.append(instrText)
                    run3 = fp.add_run()
                    run3._r.append(fldChar2)
            else:
                fp.text = str(footer_conf)

        # Render content
        num_page_breaks = _render_docx_content(doc, content)

        # Cover page (section break before content)
        if params.get("cover"):
            _prepend_cover_page(doc, params["cover"])

        filename = params.get("filename", "document.docx")
        doc.save(filename)

        # Compute stats
        word_count = sum(len(p.text.split()) for p in doc.paragraphs if p.text.strip())
        total_paragraphs = len(doc.paragraphs)
        num_tables = len(doc.tables)
        num_sections = len(doc.sections)
        # Rough page estimate: ~300 words/page (varies by tables, spacing etc)
        est_pages = max(1, word_count // 300 + num_page_breaks + 1)

        return {
            "success": True,
            "path": filename,
            "word_count": word_count,
            "estimated_pages": est_pages,
            "num_paragraphs": total_paragraphs,
            "num_tables": num_tables,
            "num_sections": num_sections,
            "num_page_breaks": num_page_breaks,
        }
    except KeyError as e:
        return {"success": False, "error": f"Missing env var or placeholder: {e}"}
    except Exception as e:
        return {"success": False, "error": str(e)}


def _prepend_cover_page(doc, cover_conf):
    """Insert a cover page as the first section with different header/footer."""
    section = doc.sections[0]
    section.different_first_page_header_footer = True

    # Add empty section break at the start to create first-page section
    # Actually, we use the existing section as the cover and add a new one for body
    new_section = doc.add_section()
    # Copy page setup from original
    new_section.page_width = section.page_width
    new_section.page_height = section.page_height
    new_section.left_margin = section.left_margin
    new_section.right_margin = section.right_margin
    new_section.top_margin = section.top_margin
    new_section.bottom_margin = section.bottom_margin
    # The cover section gets the different_first_page treatment


def _create_from_template(params: dict) -> dict:
    template_path = params.get("template_path")
    if template_path and os.path.exists(template_path):
        doc = Document(template_path)
    else:
        doc = Document()

    variables = params.get("variables", {})
    for p in doc.paragraphs:
        for key, val in variables.items():
            if f"{{{{{key}}}}}" in p.text:
                for run in p.runs:
                    if f"{{{{{key}}}}}" in run.text:
                        run.text = run.text.replace(f"{{{{{key}}}}}", str(val))

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for key, val in variables.items():
                    if f"{{{{{key}}}}}" in cell.text:
                        cell.text = cell.text.replace(f"{{{{{key}}}}}", str(val))

    content = params.get("content", [])
    nb = 0
    if content:
        nb = _render_docx_content(doc, content)

    filename = params.get("filename", "document.docx")
    doc.save(filename)
    word_count = sum(len(p.text.split()) for p in doc.paragraphs if p.text.strip())
    return {
        "success": True, "path": filename, "mode": "template",
        "word_count": word_count, "num_paragraphs": len(doc.paragraphs),
        "num_page_breaks": nb,
    }


def _render_docx_content(doc: Document, content: list) -> int:
    """Returns number of page breaks inserted."""
    page_breaks = 0
    for item in content:
        if isinstance(item, str):
            doc.add_paragraph(item)
            continue

        t = item.get("type", "paragraph")

        if isinstance(item, dict):
            for k, v in item.items():
                if isinstance(v, str):
                    try: item[k] = v.format(**os.environ)
                    except KeyError: pass

        if t == "heading":
            doc.add_heading(item.get("text", ""), level=item.get("level", 1))

        elif t == "paragraph":
            _add_rich_paragraph(doc, item)

        elif t == "bullet_list":
            for entry in item.get("items", []):
                if isinstance(entry, dict):
                    p = doc.add_paragraph(style="List Bullet")
                    runs = entry.get("runs", [{"text": entry.get("text", "")}])
                    _add_runs_to_paragraph(p, runs)
                    # Apply per-item formatting
                    if entry.get("font_size"):
                        for r in p.runs: r.font.size = Pt(entry["font_size"])
                    if entry.get("font_color"):
                        for r in p.runs: r.font.color.rgb = RGBColor(*_hex_to_rgb(entry["font_color"]))
                    if entry.get("bold"):
                        for r in p.runs: r.bold = True
                else:
                    doc.add_paragraph(str(entry), style="List Bullet")
            _add_nested_lists(doc, item, "List Bullet")

        elif t == "numbered_list":
            for entry in item.get("items", []):
                if isinstance(entry, dict):
                    p = doc.add_paragraph(style="List Number")
                    runs = entry.get("runs", [{"text": entry.get("text", "")}])
                    _add_runs_to_paragraph(p, runs)
                    if entry.get("font_size"):
                        for r in p.runs: r.font.size = Pt(entry["font_size"])
                    if entry.get("font_color"):
                        for r in p.runs: r.font.color.rgb = RGBColor(*_hex_to_rgb(entry["font_color"]))
                    if entry.get("bold"):
                        for r in p.runs: r.bold = True
                else:
                    doc.add_paragraph(str(entry), style="List Number")
            _add_nested_lists(doc, item, "List Number")

        elif t == "table":
            _add_formatted_table(doc, item)

        elif t == "image":
            path = item.get("path") or item.get("src", "")
            if path and os.path.exists(path):
                w = item.get("width_inches")
                if w: doc.add_picture(path, width=Inches(w))
                else: doc.add_picture(path)

        elif t == "page_break":
            doc.add_page_break()
            page_breaks += 1

        elif t == "section_break":
            doc.add_section()

        elif t == "code":
            p = doc.add_paragraph()
            run = p.add_run(item.get("text", ""))
            run.font.name = "Courier New"
            run.font.size = Pt(9)
            pf = p.paragraph_format
            pf.left_indent = Inches(0.3)
            pf.space_before = Pt(6)
            pf.space_after = Pt(6)

        elif t == "blockquote":
            p = doc.add_paragraph()
            run = p.add_run(item.get("text", ""))
            run.italic = True
            pf = p.paragraph_format
            pf.left_indent = Inches(0.5)
            pf.right_indent = Inches(0.5)

        elif t == "horizontal_rule":
            p = doc.add_paragraph()
            pPr = p._p.get_or_add_pPr()
            pBdr = pPr.makeelement(qn("w:pBdr"), {})
            bottom = pBdr.makeelement(qn("w:bottom"), {
                qn("w:val"): "single", qn("w:sz"): "6", qn("w:space"): "1", qn("w:color"): "999999",
            })
            pBdr.append(bottom)
            pPr.append(pBdr)

        elif t == "raw":
            try:
                doc.add_paragraph(item.get("text", ""))
            except Exception:
                pass

    return page_breaks


def _add_rich_paragraph(doc: Document, item: dict):
    p = doc.add_paragraph()
    alignment = item.get("alignment")
    if alignment:
        align_map = {
            "left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER,
            "right": WD_ALIGN_PARAGRAPH.RIGHT, "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
        }
        p.alignment = align_map.get(alignment.lower())

    runs = item.get("runs")
    if runs:
        _add_runs_to_paragraph(p, runs)
    else:
        text = item.get("text", "")
        bold = item.get("bold", False)
        italic = item.get("italic", False)
        underline = item.get("underline", False)
        run = p.add_run(text)
        run.bold = bold
        run.italic = italic
        run.underline = underline
        if "font_size" in item: run.font.size = Pt(item["font_size"])
        if "font_name" in item: run.font.name = item["font_name"]
        if "font_color" in item: run.font.color.rgb = RGBColor(*_hex_to_rgb(item["font_color"]))


def _add_runs_to_paragraph(p, runs: list):
    for r in runs:
        run = p.add_run(r.get("text", ""))
        run.bold = r.get("bold", False)
        run.italic = r.get("italic", False)
        run.underline = r.get("underline", False)
        if "font_size" in r: run.font.size = Pt(r["font_size"])
        if "font_name" in r: run.font.name = r["font_name"]
        if "font_color" in r:
            parts = _hex_to_rgb(r["font_color"])
            if len(parts) == 3: run.font.color.rgb = RGBColor(*parts)


def _add_nested_lists(doc: Document, item: dict, base_style: str):
    children = item.get("children", [])
    for child in children:
        style = "List Bullet 2" if base_style == "List Bullet" else "List Number 2"
        for entry in child.get("items", []):
            if isinstance(entry, dict):
                p = doc.add_paragraph(style=style)
                _add_runs_to_paragraph(p, entry.get("runs", [{"text": entry.get("text", "")}]))
            else:
                doc.add_paragraph(str(entry), style=style)


def _add_formatted_table(doc: Document, item: dict):
    headers = item.get("headers", [])
    rows_data = item.get("rows", [])
    col_widths = item.get("col_widths", [])
    styling = item.get("style", {})

    num_cols = max(len(headers), max((len(r) for r in rows_data), default=0))
    if num_cols == 0: return

    table = doc.add_table(rows=1 + len(rows_data), cols=num_cols)
    table.style = styling.get("table_style", "Light Shading Accent 1")
    align = styling.get("alignment", "")
    if align:
        table.alignment = {
            "left": WD_TABLE_ALIGNMENT.LEFT,
            "center": WD_TABLE_ALIGNMENT.CENTER,
            "right": WD_TABLE_ALIGNMENT.RIGHT,
        }.get(align)

    # Headers
    if headers:
        for i, h in enumerate(headers):
            cell = table.rows[0].cells[i]
            _set_cell_content(cell, h)
            if styling.get("header_bold", True):
                for p in cell.paragraphs:
                    for r in p.runs: r.bold = True
            # Header fill color
            hfill = styling.get("header_fill")
            if hfill:
                _set_cell_fill(cell, hfill)
            # Header font color
            hfc = styling.get("header_font_color")
            if hfc:
                for p in cell.paragraphs:
                    for r in p.runs: r.font.color.rgb = RGBColor(*_hex_to_rgb(hfc))

    # Data rows with per-cell dict support
    for ri, row in enumerate(rows_data):
        for ci, val in enumerate(row):
            if ci >= num_cols: break
            cell = table.rows[ri + 1].cells[ci]
            if isinstance(val, dict):
                _set_cell_content(cell, val.get("value", ""))
                if "fill_color" in val:
                    _set_cell_fill(cell, val["fill_color"])
                if "font_color" in val:
                    for p in cell.paragraphs:
                        for r in p.runs: r.font.color.rgb = RGBColor(*_hex_to_rgb(val["font_color"]))
                if "bold" in val:
                    for p in cell.paragraphs:
                        for r in p.runs: r.bold = val["bold"]
                if "font_size" in val:
                    for p in cell.paragraphs:
                        for r in p.runs: r.font.size = Pt(val["font_size"])
            else:
                _set_cell_content(cell, val)

    # Alternating row colors
    alt_fill = styling.get("alt_row_fill")
    if alt_fill:
        for ri, row in enumerate(rows_data):
            if ri % 2 == 0:
                for ci in range(num_cols):
                    _set_cell_fill(table.rows[ri + 1].cells[ci], alt_fill)

    if col_widths:
        for i, w in enumerate(col_widths):
            for row in table.rows:
                if i < len(row.cells):
                    row.cells[i].width = Inches(w)


def _set_cell_content(cell, value):
    cell.text = ""
    p = cell.paragraphs[0]
    run = p.add_run(str(value))


def _set_cell_fill(cell, color_hex):
    color_hex = color_hex.strip().replace("#", "")
    if len(color_hex) != 6: return
    shading = parse_xml(
        f'<w:shd {nsdecls("w")} w:fill="{color_hex}" w:val="clear"/>'
    )
    cell._tc.get_or_add_tcPr().append(shading)


def _hex_to_rgb(color: str):
    color = color.strip().replace("#", "")
    if len(color) == 6:
        try: return (int(color[0:2], 16), int(color[2:4], 16), int(color[4:6], 16))
        except ValueError: return (0, 0, 0)
    return (0, 0, 0)


def read_document(params: dict) -> dict:
    try:
        filename = params.get("filename")
        if not filename: return {"success": False, "error": "Filename required."}
        if not os.path.exists(filename): return {"success": False, "error": f"File not found: {filename}"}

        doc = Document(filename)
        paragraphs = []
        for p in doc.paragraphs:
            runs_info = []
            for r in p.runs:
                runs_info.append({
                    "text": r.text,
                    "bold": r.bold,
                    "italic": r.italic,
                    "underline": r.underline,
                    "font_size": str(r.font.size) if r.font.size else None,
                    "font_name": r.font.name,
                    "font_color": str(r.font.color.rgb) if r.font.color and r.font.color.rgb else None,
                })
            paragraphs.append({
                "text": p.text,
                "style": p.style.name if p.style else None,
                "alignment": str(p.alignment) if p.alignment else None,
                "runs": runs_info,
            })

        tables = []
        for t in doc.tables:
            headers = [cell.text for cell in t.rows[0].cells] if t.rows else []
            rows_data = [[cell.text for cell in row.cells] for row in t.rows[1:]]
            tables.append({"headers": headers, "rows": rows_data, "num_rows": len(t.rows), "num_cols": len(t.columns)})

        core = doc.core_properties
        text_content = "\n".join(p["text"] for p in paragraphs)

        return {
            "success": True,
            "filename": filename,
            "metadata": {
                "author": core.author,
                "created": str(core.created) if core.created else None,
                "modified": str(core.modified) if core.modified else None,
                "title": core.title,
                "num_paragraphs": len(paragraphs),
                "num_tables": len(tables),
                "num_sections": len(doc.sections),
            },
            "paragraphs": paragraphs,
            "tables": tables,
            "content_text": text_content,
            "word_count": len(text_content.split()),
            "estimated_pages": max(1, len(text_content.split()) // 250 + 1),
        }
    except Exception as e:
        return {"success": False, "error": str(e)}
