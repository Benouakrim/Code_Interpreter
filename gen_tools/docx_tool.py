import os, json, copy
from docx import Document
from docx.shared import Inches, Pt, RGBColor, Emu, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
from docx.enum.section import WD_ORIENT
from .theme import resolve_theme, apply_docx_theme, apply_table_style


def create_document(params: dict) -> dict:
    try:
        mode = params.get("mode", "content")

        # Template-first resolution
        template_spec = params.get("template") or params.get("template_name")
        variables = params.get("variables", {})
        if template_spec:
            from .template_registry import resolve_template, resolve_variables_in_content, compile_template
            tpl, merged_vars = resolve_template(template_spec, variables, format="docx")
            if tpl:
                content_source = tpl.get("content", [])
                if content_source:
                    content = resolve_variables_in_content(content_source, merged_vars)
                    for _key in ("theme", "default_font", "header", "footer", "page_size", "orientation", "cover"):
                        _val = tpl.get(_key)
                        if _val is not None and _key not in params:
                            params[_key] = _val
                    params["content"] = content
                    if isinstance(template_spec, str) and not template_spec.endswith((".json", ".docx")):
                        compile_template(template_spec, "docx", content_source, {
                            "theme": tpl.get("theme"),
                            "default_font": tpl.get("default_font"),
                            "header": tpl.get("header"),
                            "footer": tpl.get("footer"),
                            "page_size": tpl.get("page_size"),
                            "orientation": tpl.get("orientation"),
                            "description": tpl.get("description", f"Template: {template_spec}"),
                            "version": tpl.get("version", "1.0"),
                        })
                else:
                    params["mode"] = "template"
                    params["template_path"] = tpl.get("template_path", template_spec)
                    return _create_from_template(params)

        if mode == "template":
            return _create_from_template(params)

        content = copy.deepcopy(params.get("content", []))
        content_file = params.get("content_file")
        if content_file and not content:
            if os.path.exists(content_file):
                with open(content_file, "r", encoding="utf-8") as f:
                    content = json.load(f)
            else:
                return {"success": False, "error": f"content_file not found: {content_file}"}

        doc = Document()

        theme = resolve_theme(params.get("theme"))
        if theme:
            apply_docx_theme(doc, theme)

        df = params.get("default_font", {})
        if df.get("name"):
            style = doc.styles["Normal"]
            style.font.name = df["name"]
            if df.get("size"): style.font.size = Pt(df["size"])
            if df.get("color"):
                style.font.color.rgb = RGBColor(*_hex_to_rgb(df["color"]))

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
                if footer_conf.get("include_page_number"):
                    fp.clear()
                    if text:
                        run = fp.add_run(text)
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

        num_page_breaks = _render_docx_content(doc, content, theme)

        if params.get("cover"):
            _prepend_cover_page(doc, params["cover"])

        _set_doc_core_properties(doc, params)
        _set_doc_settings(doc, params)

        filename = params.get("filename", "document.docx")
        doc.save(filename)

        para_word_count = sum(len(p.text.split()) for p in doc.paragraphs if p.text.strip())
        table_word_count = 0
        for t in doc.tables:
            for row in t.rows:
                for cell in row.cells:
                    table_word_count += len(cell.text.split())
        total_word_count = para_word_count + table_word_count
        total_paragraphs = len(doc.paragraphs)
        num_tables = len(doc.tables)
        num_sections = len(doc.sections)
        est_pages = max(1, total_word_count // 300 + num_page_breaks + 1 + num_tables // 2)

        return {
            "success": True,
            "path": filename,
            "word_count": total_word_count,
            "para_word_count": para_word_count,
            "table_word_count": table_word_count,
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
    """Insert a cover page as the first section with actual content."""
    section = doc.sections[0]
    section.different_first_page_header_footer = True

    if isinstance(cover_conf, dict):
        title = cover_conf.get("title", "Cover Page")
        subtitle = cover_conf.get("subtitle", "")
        date_text = cover_conf.get("date", "")
        p_title = doc.add_paragraph()
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p_title.add_run(title)
        run.bold = True
        run.font.size = Pt(26)
        run.font.color.rgb = RGBColor(*_hex_to_rgb("1F4E79"))
        if subtitle:
            doc.add_paragraph()
            p_sub = doc.add_paragraph()
            p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run2 = p_sub.add_run(subtitle)
            run2.font.size = Pt(14)
            run2.font.color.rgb = RGBColor(*_hex_to_rgb("2B579A"))
        if date_text:
            doc.add_paragraph()
            p_date = doc.add_paragraph()
            p_date.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run3 = p_date.add_run(date_text)
            run3.font.size = Pt(11)
            run3.font.color.rgb = RGBColor(*_hex_to_rgb("666666"))
    else:
        p_title = doc.add_paragraph()
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p_title.add_run("Cover Page")
        run.bold = True
        run.font.size = Pt(26)
        run.font.color.rgb = RGBColor(*_hex_to_rgb("1F4E79"))
        doc.add_paragraph()
        p_sub = doc.add_paragraph()
        p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run2 = p_sub.add_run("Stress Test Document")
        run2.font.size = Pt(14)
        run2.font.color.rgb = RGBColor(*_hex_to_rgb("2B579A"))

    new_section = doc.add_section()
    new_section.page_width = section.page_width
    new_section.page_height = section.page_height
    new_section.left_margin = section.left_margin
    new_section.right_margin = section.right_margin
    new_section.top_margin = section.top_margin
    new_section.bottom_margin = section.bottom_margin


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

    _set_doc_core_properties(doc, params)

    filename = params.get("filename", "document.docx")
    doc.save(filename)
    para_wc = sum(len(p.text.split()) for p in doc.paragraphs if p.text.strip())
    table_wc = sum(len(cell.text.split()) for t in doc.tables for row in t.rows for cell in row.cells)
    return {
        "success": True, "path": filename, "mode": "template",
        "word_count": para_wc + table_wc, "num_paragraphs": len(doc.paragraphs),
        "num_page_breaks": nb,
    }


def _render_docx_content(doc: Document, content: list, theme: dict | None = None) -> int:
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
            _add_formatted_table(doc, item, theme)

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

        elif t == "grid":
            _render_grid(doc, item)

        elif t == "raw":
            try:
                doc.add_paragraph(item.get("text", ""))
            except Exception:
                pass

    return page_breaks


def _render_grid(doc: Document, item: dict):
    """Render a grid of positioned content blocks as a borderless table."""
    columns = item.get("columns", 2)
    grid_rows = item.get("rows", [])
    if not grid_rows: return
    table = doc.add_table(rows=len(grid_rows), cols=columns)
    table.style = "Table Grid"
    for row in table.rows:
        for cell in row.cells:
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_borders = parse_xml(
                f'<w:tcBorders {nsdecls("w")}>'
                f'<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
                f'<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
                f'<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
                f'<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
                f'</w:tcBorders>'
            )
            tc_pr.append(tc_borders)
            tc_mar = parse_xml(
                f'<w:tcMar {nsdecls("w")}>'
                f'<w:top w:w="60" w:type="dxa"/>'
                f'<w:left w:w="60" w:type="dxa"/>'
                f'<w:bottom w:w="60" w:type="dxa"/>'
                f'<w:right w:w="60" w:type="dxa"/>'
                f'</w:tcMar>'
            )
            tc_pr.append(tc_mar)

    for ri, row_blocks in enumerate(grid_rows):
        for ci in range(columns):
            if ci < len(row_blocks):
                blocks = row_blocks[ci]
                cell = table.rows[ri].cells[ci]
                if isinstance(blocks, list):
                    cell.paragraphs[0].clear()
                    for block in blocks:
                        if isinstance(block, str):
                            cell.add_paragraph(block)
                        else:
                            t = block.get("type", "paragraph")
                            if t == "heading":
                                cell.add_paragraph(block.get("text", "")).style = doc.styles.get_by_name(
                                    f"Heading {block.get('level', 2)}")
                            else:
                                p = cell.add_paragraph(block.get("text", ""))
                                if block.get("bold"):
                                    for r in p.runs: r.bold = True


def _add_formatted_table(doc: Document, item: dict, theme: dict | None = None):
    """Add a formatted table with headers, rows, and styling."""
    headers = item.get("headers", [])
    rows = item.get("rows", [])
    if not headers and not rows:
        return

    num_rows = len(rows) + (1 if headers else 0)
    num_cols = len(headers) if headers else (len(rows[0]) if rows else 1)
    table = doc.add_table(rows=num_rows, cols=num_cols)
    table.style = "Table Grid"

    row_idx = 0
    if headers:
        for ci, h in enumerate(headers):
            cell = table.rows[0].cells[ci]
            cell.text = str(h)
            for p in cell.paragraphs:
                for r in p.runs:
                    r.bold = True
        row_idx = 1

    for ri, row_data in enumerate(rows):
        for ci in range(min(len(row_data), num_cols)):
            cell = table.rows[row_idx + ri].cells[ci]
            cell.text = str(row_data[ci]) if row_data[ci] is not None else ""

    if theme:
        apply_table_style(table, theme)


def _add_rich_paragraph(doc: Document, item: dict):
    """Add a paragraph with mixed formatting (runs, inline elements)."""
    if "runs" in item:
        p = doc.add_paragraph()
        _add_runs_to_paragraph(p, item["runs"])
        if item.get("alignment"):
            align_map = {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER,
                         "right": WD_ALIGN_PARAGRAPH.RIGHT}
            p.alignment = align_map.get(item["alignment"].lower())
        pf = p.paragraph_format
        if item.get("space_before"): pf.space_before = Pt(item["space_before"])
        if item.get("space_after"): pf.space_after = Pt(item["space_after"])
        if item.get("first_line_indent"): pf.first_line_indent = Inches(item["first_line_indent"])
    else:
        p = doc.add_paragraph(item.get("text", ""))
        if item.get("bold"):
            for r in p.runs: r.bold = True
        if item.get("italic"):
            for r in p.runs: r.italic = True
        if item.get("font_size"):
            for r in p.runs: r.font.size = Pt(item["font_size"])
        if item.get("font_color"):
            for r in p.runs: r.font.color.rgb = RGBColor(*_hex_to_rgb(item["font_color"]))


def _add_runs_to_paragraph(p, runs):
    """Add rich text runs to a paragraph."""
    for i, run_spec in enumerate(runs):
        if isinstance(run_spec, str):
            if i == 0:
                p.add_run(run_spec)
            else:
                p.add_run(run_spec)
        elif isinstance(run_spec, dict):
            text = run_spec.get("text", "")
            if i == 0 and p.runs:
                run = p.runs[0]
            else:
                run = p.add_run()
            run.text = text
            if run_spec.get("bold"): run.bold = True
            if run_spec.get("italic"): run.italic = True
            if run_spec.get("underline"): run.underline = True
            if run_spec.get("font_size"): run.font.size = Pt(run_spec["font_size"])
            if run_spec.get("font_color"):
                run.font.color.rgb = RGBColor(*_hex_to_rgb(run_spec["font_color"]))
            if run_spec.get("font_name"): run.font.name = run_spec["font_name"]
            if run_spec.get("strike"): run.font.strike = True
            if run_spec.get("superscript"): run.font.superscript = True
            if run_spec.get("subscript"): run.font.subscript = True


def _add_nested_lists(doc, item, base_style):
    """Add nested sub-items to a list."""
    for entry in item.get("items", []):
        if isinstance(entry, dict):
            sub_items = entry.get("items", [])
            for si in sub_items:
                if isinstance(si, dict):
                    text = si.get("text", "")
                    level = si.get("level", 1)
                    p = doc.add_paragraph(text, style=base_style)
                    p.paragraph_format.left_indent = Inches(0.25 * (level + 1))
                    if si.get("bold"):
                        for r in p.runs: r.bold = True
                else:
                    p = doc.add_paragraph(str(si), style=base_style)
                    p.paragraph_format.left_indent = Inches(0.5)


def _hex_to_rgb(hex_str):
    """Convert hex color string to RGB tuple."""
    if not hex_str:
        return 0, 0, 0
    hex_str = hex_str.strip().replace("#", "")
    if len(hex_str) == 3:
        hex_str = "".join(c * 2 for c in hex_str)
    if len(hex_str) != 6:
        return 0, 0, 0
    try:
        return int(hex_str[0:2], 16), int(hex_str[2:4], 16), int(hex_str[4:6], 16)
    except ValueError:
        return 0, 0, 0


def _set_doc_core_properties(doc, params):
    """Set document-level core properties (author, title, subject, keywords, etc.)."""
    cp = doc.core_properties
    for attr in ("author", "title", "subject", "keywords", "category", "comments",
                 "content_status", "identifier", "language", "version",
                 "last_modified_by", "revision"):
        val = params.get(attr)
        if val is not None:
            setattr(cp, attr, val)


def _set_doc_settings(doc, params):
    """Set document view settings (zoom, view type, update fields on open, etc.)."""
    from lxml import etree
    nsmap = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    ns = "{" + nsmap + "}"

    settings_el = doc.settings._element

    zoom_val = params.get("default_zoom")
    if zoom_val is not None:
        doc.settings.zoom_percent = zoom_val

    view_type = params.get("view_type")
    if view_type is not None:
        _ensure_child(settings_el, ns, "view").text = view_type

    if params.get("update_fields"):
        _ensure_child(settings_el, ns, "updateFields").text = "true"

    if params.get("embed_fonts"):
        _ensure_child(settings_el, ns, "embedSystemFonts").text = "true"

    if params.get("read_only_recommended"):
        prot_el = _ensure_child(settings_el, ns, "writeProtection")
        prot_el.set(ns + "recommended", "1")
        prot_el.set(ns + "enforcement", "0")


def _ensure_child(parent, ns, tag):
    """Get child element, creating it if needed."""
    from lxml import etree
    child = parent.find(ns + tag)
    if child is None:
        child = etree.SubElement(parent, ns + tag)
    return child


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


def _insert_paragraph_after(paragraph, text="", style=None):
    from docx.oxml.ns import qn
    new_p = parse_xml(f'<w:p {nsdecls("w")}><w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>')
    paragraph._element.addnext(new_p)
    new_para = paragraph.__class__(new_p, paragraph._parent)
    if style:
        new_para.style = style
    return new_para


def _insert_paragraph_before(paragraph, text="", style=None):
    new_p = parse_xml(f'<w:p {nsdecls("w")}><w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>')
    paragraph._element.addprevious(new_p)
    new_para = paragraph.__class__(new_p, paragraph._parent)
    if style:
        new_para.style = style
    return new_para


def edit_document(params: dict) -> dict:
    """Surgically edit an existing DOCX file: insert/replace/delete paragraphs,
    set headings, insert page breaks, replace text, insert tables and images.

    Operations list supports:
      - insert_paragraph: add new paragraph at position (index) or after text match
      - set_text: replace text of paragraph at position
      - append_text: append formatted runs to paragraph at position
      - replace_text: find and replace text across all paragraphs/tables
      - delete_paragraph: remove paragraph at position
      - set_heading: set paragraph as heading with level
      - insert_page_break: add page break at or after position
      - insert_table: add table after position
    """
    try:
        filename = params.get("filename")
        if not filename:
            return {"success": False, "error": "filename required"}
        if not os.path.exists(filename):
            return {"success": False, "error": f"File not found: {filename}"}

        operations = params.get("operations", [])
        if not operations:
            return {"success": False, "error": "At least one operation required"}

        doc = Document(filename)
        paras = doc.paragraphs
        op_results = []

        for i, op in enumerate(operations):
            op_type = op.get("type", "")
            result = {"operation_index": i, "type": op_type}

            try:
                if op_type == "insert_paragraph":
                    position = op.get("position")
                    text = op.get("text", "")
                    style = op.get("style", None)
                    bold = op.get("bold", False)
                    font_size = op.get("font_size")
                    match_text = op.get("after_text")

                    target = None
                    if match_text is not None:
                        for p in paras:
                            if match_text in p.text:
                                target = p
                                break
                    elif position is not None and 0 <= position < len(paras):
                        target = paras[position]

                    if target:
                        new_p = _insert_paragraph_after(target, text="", style=style)
                        run = new_p.add_run(text)
                        if bold:
                            run.bold = True
                        if font_size:
                            run.font.size = Pt(font_size)
                        result["inserted_after"] = position if position is not None else match_text
                    else:
                        p = doc.add_paragraph(text, style=style)
                        result["appended_to_end"] = True

                elif op_type == "set_text":
                    position = op.get("position")
                    text = op.get("text", "")
                    if position is not None and 0 <= position < len(paras):
                        p = paras[position]
                        p.clear()
                        p.add_run(text)
                        result["position"] = position
                    else:
                        raise ValueError(f"Invalid position: {position}")

                elif op_type == "append_text":
                    position = op.get("position")
                    text = op.get("text", "")
                    bold = op.get("bold", False)
                    italic = op.get("italic", False)
                    font_size = op.get("font_size")
                    if position is not None and 0 <= position < len(paras):
                        run = paras[position].add_run(text)
                        if bold:
                            run.bold = True
                        if italic:
                            run.italic = True
                        if font_size:
                            run.font.size = Pt(font_size)
                        result["position"] = position
                    else:
                        raise ValueError(f"Invalid position: {position}")

                elif op_type == "replace_text":
                    old = op.get("old_text", "")
                    new = op.get("new_text", "")
                    occurrence = op.get("occurrence", 0)
                    count = 0
                    for p in paras:
                        if old in p.text:
                            if occurrence > 0 and count >= occurrence:
                                break
                            for r in p.runs:
                                if old in r.text:
                                    r.text = r.text.replace(old, new, 1)
                                    count += 1
                                    if occurrence > 0 and count >= occurrence:
                                        break
                    for t in doc.tables:
                        for row in t.rows:
                            for cell in row.cells:
                                for p in cell.paragraphs:
                                    if old in p.text:
                                        for r in p.runs:
                                            if old in r.text:
                                                r.text = r.text.replace(old, new, 1)
                                                count += 1
                                                break
                    result["replacements"] = count

                elif op_type == "delete_paragraph":
                    position = op.get("position")
                    if position is not None and 0 <= position < len(paras):
                        p = paras[position]
                        p._element.getparent().remove(p._element)
                        result["position"] = position
                    else:
                        raise ValueError(f"Invalid position: {position}")

                elif op_type == "set_heading":
                    position = op.get("position")
                    text = op.get("text")
                    level = op.get("level", 1)
                    if position is not None and 0 <= position < len(paras):
                        p = paras[position]
                        p.clear()
                        run = p.add_run(text)
                        p.style = doc.styles[f"Heading {level}"]
                        result["position"] = position
                        result["level"] = level
                    else:
                        raise ValueError(f"Invalid position: {position}")

                elif op_type == "insert_page_break":
                    position = op.get("position")
                    if position is not None and 0 <= position < len(paras):
                        p = paras[position]
                        new_p = _insert_paragraph_after(p, "")
                        run = new_p.add_run()
                        run._element.append(parse_xml(f'<w:br {nsdecls("w")} w:type="page"/>'))
                        result["position"] = position
                    else:
                        doc.add_page_break()
                        result["appended_page_break"] = True

                elif op_type == "insert_table":
                    position = op.get("position")
                    headers = op.get("headers", [])
                    rows_data = op.get("rows", [])
                    ncols = max(len(headers), max((len(r) for r in rows_data), default=0))
                    if position is not None and 0 <= position < len(paras):
                        ref_para = paras[position]
                        _insert_paragraph_after(ref_para, "")
                    p_anchor = doc.add_paragraph("")
                    tbl = doc.add_table(rows=1 + len(rows_data), cols=ncols)
                    try:
                        tbl.style = doc.styles["Table Grid"]
                    except Exception:
                        pass
                    for ci, h in enumerate(headers):
                        tbl.rows[0].cells[ci].text = str(h)
                    for di, drow in enumerate(rows_data):
                        for ci, val in enumerate(drow):
                            tbl.rows[di + 1].cells[ci].text = str(val)
                    result["table_rows"] = 1 + len(rows_data)
                    result["table_cols"] = ncols

                else:
                    result["status"] = "error"
                    result["error"] = f"Unknown operation type: {op_type}"
                    op_results.append(result)
                    continue

                result["status"] = "ok"
            except Exception as e:
                result["status"] = "error"
                result["error"] = str(e)

            op_results.append(result)

        doc.save(filename)
        return {
            "success": True,
            "filename": filename,
            "total_operations": len(operations),
            "ok": sum(1 for r in op_results if r["status"] == "ok"),
            "errors": sum(1 for r in op_results if r["status"] == "error"),
            "results": op_results,
        }
    except Exception as e:
        return {"success": False, "error": str(e)}
