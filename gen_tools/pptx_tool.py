from pathlib import Path
from urllib.parse import urlparse
from urllib.request import urlretrieve
import os

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN


def _hex_to_rgb(color: str, default: RGBColor) -> RGBColor:
    if not color:
        return default
    try:
        value = color.strip().replace("#", "")
        if len(value) != 6:
            return default
        r, g, b = int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16)
        if 0 <= r <= 255 and 0 <= g <= 255 and 0 <= b <= 255:
            return RGBColor(r, g, b)
        return default
    except (ValueError, AttributeError):
        return default


def _apply_theme_to_slide(slide, theme: dict) -> None:
    if not theme:
        return

    bg_color = _hex_to_rgb(theme.get("background_color", "#F8F8FB"), RGBColor(248, 248, 251))
    title_color = _hex_to_rgb(theme.get("title_color", "#1F2D3D"), RGBColor(31, 45, 61))
    body_color = _hex_to_rgb(theme.get("body_color", "#334E68"), RGBColor(51, 78, 104))
    accent_color = _hex_to_rgb(theme.get("accent_color", "#C0392B"), RGBColor(192, 57, 43))
    font_name = theme.get("font_name", "Calibri")

    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = bg_color

    if slide.shapes.title is not None:
        tf = slide.shapes.title.text_frame
        for paragraph in tf.paragraphs:
            for run in paragraph.runs:
                run.font.name = font_name
                run.font.color.rgb = title_color
                run.font.bold = True

    try:
        accent = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            Inches(0),
            Inches(0),
            Inches(0.35),
            Inches(7.5),
        )
        accent.fill.solid()
        accent.fill.fore_color.rgb = accent_color
        accent.line.fill.background()
    except Exception:
        pass

    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        if slide.shapes.title is not None and shape == slide.shapes.title:
            continue
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                run.font.name = font_name
                run.font.color.rgb = body_color


def _add_slide_image(slide, image_path: str, left=6.2, top=1.6, width=3.0) -> None:
    if not image_path:
        return
    p = Path(image_path)
    if not p.exists():
        return
    try:
        slide.shapes.add_picture(str(p), Inches(left), Inches(top), width=Inches(width))
    except Exception:
        return


def _download_image(url: str, output_name: str) -> Path | None:
    if not url:
        return None
    try:
        parsed = urlparse(url)
        ext = Path(parsed.path).suffix.lower()
        if ext not in {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff"}:
            ext = ".png"
        out = Path(f"{output_name}{ext}")
        urlretrieve(url, out)
        return out
    except Exception:
        return None


def _resolve_image_path(image_path: str | None = None, image_url: str | None = None, output_name: str = "slide_image") -> Path | None:
    if image_path:
        p = Path(image_path)
        if p.exists():
            return p
    if image_url:
        return _download_image(image_url, output_name)
    return None


def _create_chart_image(chart_spec: dict, index: int) -> Path:
    chart_type = chart_spec.get("type", "bar").lower()
    labels = chart_spec.get("labels", [])
    values = chart_spec.get("values", [])
    title = chart_spec.get("title", f"Chart {index}")
    color = chart_spec.get("color", "#2E86C1")

    if not labels or not values or len(labels) != len(values):
        raise ValueError("Chart slide requires matching non-empty 'labels' and 'values'.")

    output = Path(f"chart_slide_{index}.png")
    plt.figure(figsize=(8, 4.5), dpi=180)

    if chart_type == "line":
        plt.plot(labels, values, marker="o", color=color, linewidth=2)
    elif chart_type == "pie":
        plt.pie(values, labels=labels, autopct="%1.1f%%", startangle=120)
    elif chart_type == "scatter":
        plt.scatter(labels, values, color=color)
    elif chart_type == "area":
        plt.fill_between(range(len(labels)), values, color=color, alpha=0.5)
        plt.xticks(range(len(labels)), labels)
    else:
        plt.bar(labels, values, color=color)

    plt.title(title)
    plt.tight_layout()
    plt.savefig(output)
    plt.close()
    return output


def _resolve_pptx_var_value(v, variables):
    from .template_registry import _resolve_string as _rs
    if isinstance(v, str):
        r = _rs(v, variables)
        if r != v:
            try:
                import ast
                return ast.literal_eval(r)
            except (ValueError, SyntaxError, MemoryError):
                pass
        return r
    return v


def _resolve_pptx_vars(tpl: dict, variables: dict):
    from .template_registry import _resolve_string, _resolve_list

    def _resolve_slide_field(key, slide, variables):
        if isinstance(slide.get(key), str) and "{{" in slide[key]:
            resolved = _resolve_pptx_var_value(slide[key], variables)
            if isinstance(resolved, list):
                slide[key] = resolved
            else:
                slide.pop(key, None)
            return
        val = slide.get(key)
        if key == "bullet_points" and isinstance(val, list):
            slide[key] = [
                {"text": _resolve_string(p["text"], variables), "level": p.get("level", 0)}
                if isinstance(p, dict) else {"text": _resolve_string(str(p), variables), "level": 0}
                for p in val
            ]
        elif key == "table" and isinstance(val, dict):
            tbl = {}
            for tk, tv in val.items():
                if tk in ("headers", "rows"):
                    if isinstance(tv, str) and "{{" in tv:
                        tbl[tk] = _resolve_pptx_var_value(tv, variables)
                    else:
                        tbl[tk] = _resolve_list(tv, variables)
                else:
                    tbl[tk] = tv
            slide[key] = tbl

    def _resolve_block(block, variables):
        if isinstance(block, str):
            resolved = _resolve_pptx_var_value(block, variables)
            return resolved if isinstance(resolved, list) else block
        rs = {}
        for k, v in block.items():
            if k == "title" and isinstance(v, str):
                rs[k] = _resolve_string(v, variables)
            elif k in ("bullet_points", "table"):
                rs[k] = block[k]
            elif isinstance(v, str):
                rs[k] = _resolve_string(v, variables)
            else:
                rs[k] = v
        _resolve_slide_field("bullet_points", rs, variables)
        _resolve_slide_field("table", rs, variables)
        return rs

    slides = tpl.get("content_slides")
    if isinstance(slides, str):
        resolved = _resolve_pptx_var_value(slides, variables)
        tpl["content_slides"] = resolved if isinstance(resolved, list) else []
    elif isinstance(slides, list):
        resolved_slides = []
        for s in slides:
            if isinstance(s, str):
                rs = _resolve_pptx_var_value(s, variables)
                if isinstance(rs, list):
                    resolved_slides.extend(rs)
                else:
                    resolved_slides.append(s)
            else:
                resolved_slides.append(_resolve_block(s, variables))
        tpl["content_slides"] = resolved_slides

    charts = tpl.get("chart_slides")
    if isinstance(charts, str):
        resolved = _resolve_pptx_var_value(charts, variables)
        tpl["chart_slides"] = resolved if isinstance(resolved, list) else []
    elif isinstance(charts, list):
        resolved_charts = []
        for c in charts:
            if isinstance(c, str):
                rc = _resolve_pptx_var_value(c, variables)
                if isinstance(rc, list):
                    resolved_charts.extend(rc)
                else:
                    resolved_charts.append(c)
            else:
                rc = {}
                for k, v in c.items():
                    if isinstance(v, str):
                        rc[k] = _resolve_string(v, variables)
                    else:
                        rc[k] = v
                resolved_charts.append(rc)
        tpl["chart_slides"] = resolved_charts


def create_presentation(params: dict) -> dict:
    try:
        import copy, json
        from .theme import resolve_theme, apply_pptx_theme
        from .template_registry import resolve_template as _resolve_template, _resolve_string as _resolve_pptx_string

        # Template-first resolution
        template_spec = params.get("template") or params.get("template_name")
        variables = params.get("variables", {})
        merged_vars = {}
        if template_spec:
            tpl, merged_vars = _resolve_template(template_spec, variables, format="pptx")
            if tpl and tpl.get("content_slides") is not None:
                _resolve_pptx_vars(tpl, merged_vars)
                for key in ("title_slide", "content_slides", "chart_slides", "image_slides"):
                    if key in tpl and key not in params:
                        params[key] = copy.deepcopy(tpl[key])
                if tpl.get("theme"):
                    params.setdefault("theme", tpl["theme"])

        # Resolve content_file — match DOCX behavior: load slide sections from file,
        # then let inline params override individual sections
        content_file = params.get("content_file")
        if content_file:
            if not os.path.exists(content_file):
                return {"success": False, "error": f"content_file not found: {content_file}"}
            with open(content_file, "r", encoding="utf-8") as f:
                file_params = json.load(f)
            # Merge file keys as defaults, inline keys override
            for key in ("title_slide", "content_slides", "chart_slides", "image_slides"):
                if key not in params and key in file_params:
                    params[key] = copy.deepcopy(file_params[key])

        prs = Presentation()
        # Resolve theme
        raw_theme = params.get("theme", {})
        global_theme = resolve_theme(raw_theme)
        if global_theme and not isinstance(raw_theme, dict):
            theme = apply_pptx_theme(global_theme)
        elif isinstance(raw_theme, dict) and any(k in raw_theme for k in ("background_color", "title_color")):
            theme = raw_theme
        elif global_theme:
            theme = apply_pptx_theme(global_theme)
        else:
            theme = {}

        if 'title_slide' in params:
            slide_layout = prs.slide_layouts[0]
            slide = prs.slides.add_slide(slide_layout)
            title = slide.shapes.title
            subtitle = slide.placeholders[1]
            _title_vars = merged_vars if template_spec else {}
            title.text = _resolve_pptx_string(params['title_slide'].get('title', 'No Title'), _title_vars)
            subtitle.text = _resolve_pptx_string(params['title_slide'].get('subtitle', ''), _title_vars)
            _apply_theme_to_slide(slide, theme)
            title_image = _resolve_image_path(
                image_path=params['title_slide'].get('image_path'),
                image_url=params['title_slide'].get('image_url'),
                output_name="title_image",
            )
            if title_image:
                _add_slide_image(slide, str(title_image), left=7.0, top=1.7, width=2.3)

        if 'content_slides' in params:
            for content in params.get('content_slides', []):
                slide_layout = prs.slide_layouts[1]
                slide = prs.slides.add_slide(slide_layout)
                title = slide.shapes.title
                body = slide.shapes.placeholders[1]
                title.text = content.get('title', '')

                if 'bullet_points' in content:
                    tf = body.text_frame
                    for p in tf.paragraphs:
                        p.clear()
                    tf.paragraphs[0].text = ""
                    for idx, point in enumerate(content['bullet_points']):
                        if isinstance(point, dict):
                            text = point.get("text", "")
                            level = point.get("level", 0)
                        else:
                            text = str(point)
                            level = 0
                        if idx == 0:
                            tf.paragraphs[0].text = text
                            tf.paragraphs[0].level = level
                        else:
                            p = tf.add_paragraph()
                            p.text = text
                            p.level = level

                if 'table' in content:
                    headers = content['table'].get('headers', [])
                    rows_data = content['table'].get('rows', [])
                    table_conf = content['table']
                    num_rows = len(rows_data) + 1
                    num_cols = len(headers)
                    tbl_width = table_conf.get("width_inches", 9.0)
                    tbl_height = table_conf.get("height_inches", 0.35 * num_rows)
                    shape = slide.shapes.add_table(
                        num_rows, num_cols,
                        Inches(table_conf.get("left", 0.5)),
                        Inches(table_conf.get("top", 2.5)),
                        Inches(tbl_width), Inches(max(tbl_height, 0.5))
                    )
                    table = shape.table

                    # Column weights
                    col_weights = table_conf.get("column_weights", [])
                    if col_weights:
                        total_w = sum(col_weights)
                        for i, w in enumerate(col_weights):
                            if i < num_cols:
                                table.columns[i].width = Inches(tbl_width * w / total_w)

                    # Header styling
                    header_fill = table_conf.get("header_fill", "2B579A")
                    header_font_color = table_conf.get("header_font_color", "FFFFFF")
                    for i, h in enumerate(headers):
                        cell = table.cell(0, i)
                        cell.text = h
                        try:
                            from pptx.oxml.ns import qn
                            tc_pr = cell._tc.get_or_add_tcPr()
                            solidFill = cell._tc.makeelement(qn("a:solidFill"), {})
                            srgbClr = solidFill.makeelement(qn("a:srgbClr"), {"val": header_fill.replace("#", "")})
                            solidFill.append(srgbClr)
                            tc_pr.append(solidFill)
                        except Exception: pass
                        for p in cell.text_frame.paragraphs:
                            p.font.size = Pt(table_conf.get("header_font_size", 11))
                            p.font.bold = True
                            try:
                                p.font.color.rgb = RGBColor(
                                    int(header_font_color.replace("#", "")[0:2], 16),
                                    int(header_font_color.replace("#", "")[2:4], 16),
                                    int(header_font_color.replace("#", "")[4:6], 16),
                                )
                            except Exception: pass

                    # Data rows
                    alt_fill = table_conf.get("alt_row_fill", "")
                    for ri, row in enumerate(rows_data, start=1):
                        for ci, val in enumerate(row):
                            cell = table.cell(ri, ci)
                            cell.text = str(val)
                            # Alternating row fill
                            if alt_fill and ri % 2 == 0:
                                try:
                                    from pptx.oxml.ns import qn
                                    tc_pr = cell._tc.get_or_add_tcPr()
                                    solidFill = cell._tc.makeelement(qn("a:solidFill"), {})
                                    srgbClr = solidFill.makeelement(qn("a:srgbClr"), {"val": alt_fill.replace("#", "")})
                                    solidFill.append(srgbClr)
                                    tc_pr.append(solidFill)
                                except Exception: pass

                _apply_theme_to_slide(slide, theme)
                content_image = _resolve_image_path(
                    image_path=content.get("image_path"),
                    image_url=content.get("image_url"),
                    output_name=f"content_image_{len(prs.slides)}",
                )
                if content_image:
                    _add_slide_image(slide, str(content_image), left=6.2, top=1.8, width=3.0)

        if "chart_slides" in params:
            for idx, chart in enumerate(params.get("chart_slides", []), start=1):
                chart_path = _create_chart_image(chart, idx)
                slide_layout = prs.slide_layouts[5]
                slide = prs.slides.add_slide(slide_layout)
                slide.shapes.title.text = chart.get("title", f"Chart {idx}")
                _apply_theme_to_slide(slide, theme)
                slide.shapes.add_picture(str(chart_path), Inches(1.0), Inches(1.4), width=Inches(8.0))

        if "image_slides" in params:
            for idx, image_slide in enumerate(params.get("image_slides", []), start=1):
                slide_layout = prs.slide_layouts[5]
                slide = prs.slides.add_slide(slide_layout)
                slide.shapes.title.text = image_slide.get("title", f"Image Slide {idx}")
                _apply_theme_to_slide(slide, theme)
                resolved = _resolve_image_path(
                    image_path=image_slide.get("image_path"),
                    image_url=image_slide.get("image_url"),
                    output_name=f"image_slide_{idx}",
                )
                if resolved and resolved.exists():
                    slide.shapes.add_picture(str(resolved), Inches(1.0), Inches(1.3), width=Inches(8.0))
                else:
                    text_box = slide.shapes.add_textbox(Inches(1.0), Inches(2.6), Inches(8.0), Inches(1.0))
                    tf = text_box.text_frame
                    tf.text = "Image could not be loaded from source."
                    tf.paragraphs[0].alignment = PP_ALIGN.CENTER
                caption = image_slide.get("caption")
                if caption:
                    caption_box = slide.shapes.add_textbox(Inches(1.0), Inches(6.3), Inches(8.0), Inches(0.6))
                    ctf = caption_box.text_frame
                    ctf.text = caption
                    ctf.paragraphs[0].alignment = PP_ALIGN.CENTER

        filename = params.get('filename', 'presentation.pptx')

        # Core presentation properties
        cp = prs.core_properties
        for attr in ("author", "title", "subject", "keywords", "category", "comments",
                     "content_status", "identifier", "language", "last_modified_by",
                     "revision", "version"):
            val = params.get(attr)
            if val is not None:
                setattr(cp, attr, val)

        # Slide show settings
        show_type = params.get("slide_show_type")
        if show_type is not None:
            _set_pptx_show_settings(prs, show_type, params)

        prs.save(filename)

        return {"success": True, "path": filename}
    except Exception as e:
        return {"success": False, "error": str(e)}


def read_presentation(params: dict) -> dict:
    try:
        filename = params.get('filename')
        if not filename:
            return {"success": False, "error": "Filename parameter is required."}
        if not os.path.exists(filename):
            return {"success": False, "error": f"File not found: {filename}"}

        prs = Presentation(filename)
        slides_data = []
        all_text = []

        for i, slide in enumerate(prs.slides, start=1):
            slide_text = []
            shapes_info = []
            tables_info = []
            slide_title = ""

            for shape in slide.shapes:
                shape_info = {
                    "shape_type": str(shape.shape_type),
                    "name": shape.name,
                    "left": shape.left,
                    "top": shape.top,
                    "width": shape.width,
                    "height": shape.height,
                }

                if shape.has_text_frame:
                    full_text = []
                    for p in shape.text_frame.paragraphs:
                        para_text = p.text
                        if para_text.strip():
                            full_text.append(para_text)
                    combined = "\n".join(full_text)
                    shape_info["text"] = combined
                    slide_text.append(combined)
                    if hasattr(slide, "shapes") and hasattr(slide.shapes, "title") and shape == slide.shapes.title:
                        slide_title = combined

                if shape.has_table:
                    table = shape.table
                    headers = [cell.text for cell in table.rows[0].cells] if table.rows else []
                    rows_data = [[cell.text for cell in row.cells] for row in table.rows[1:]]
                    tables_info.append({
                        "headers": headers,
                        "rows": rows_data,
                        "num_rows": len(table.rows),
                        "num_cols": len(table.columns),
                    })
                    shape_info["has_table"] = True

                shapes_info.append(shape_info)

            slide_text_content = "\n".join(slide_text)
            all_text.append(slide_text_content)

            slides_data.append({
                "slide_number": i,
                "title": slide_title,
                "text_content": slide_text_content,
                "shapes": shapes_info,
                "tables": tables_info,
            })

        core_props = prs.core_properties
        content_text = "\n\n".join(all_text)

        return {
            "success": True,
            "filename": filename,
            "metadata": {
                "author": core_props.author,
                "created": str(core_props.created) if core_props.created else None,
                "modified": str(core_props.modified) if core_props.modified else None,
                "title": core_props.title,
                "num_slides": len(prs.slides),
                "slide_width": prs.slide_width,
                "slide_height": prs.slide_height,
            },
            "slides": slides_data,
            "content_text": content_text,
        }
    except Exception as e:
        return {"success": False, "error": str(e)}


def _set_pptx_show_settings(prs, show_type, params):
    """Set slide show settings via XML manipulation."""
    from lxml import etree
    ns_p = "http://schemas.openxmlformats.org/presentationml/2006/main"
    p_ns = "{" + ns_p + "}"

    pres_el = prs.element
    show_pr = pres_el.find(p_ns + "showPr")
    if show_pr is None:
        show_pr = etree.SubElement(pres_el, p_ns + "showPr")

    type_map = {"presented": "s", "browsed": "b", "kiosk": "k"}
    show_pr.set("showType", type_map.get(show_type, "s"))

    if params.get("loop_until_esc"):
        show_pr.set("loop", "1")
    if params.get("show_media_controls") is False:
        show_pr.set("showMediaControls", "0")
    if params.get("first_slide_number"):
        show_pr.set("firstSlideNum", str(params["first_slide_number"]))
