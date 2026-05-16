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
        return RGBColor(int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16))
    except Exception:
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


def create_presentation(params: dict) -> dict:
    try:
        prs = Presentation()
        theme = params.get("theme", {})

        if 'title_slide' in params:
            slide_layout = prs.slide_layouts[0]
            slide = prs.slides.add_slide(slide_layout)
            title = slide.shapes.title
            subtitle = slide.placeholders[1]
            title.text = params['title_slide'].get('title', 'No Title')
            subtitle.text = params['title_slide'].get('subtitle', '')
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
                    shape = slide.shapes.add_table(
                        len(rows_data) + 1, len(headers),
                        Inches(0.5), Inches(2.5), Inches(9.0), Inches(0.3 * (len(rows_data) + 2))
                    )
                    table = shape.table
                    for i, h in enumerate(headers):
                        table.cell(0, i).text = h
                    for ri, row in enumerate(rows_data, start=1):
                        for ci, val in enumerate(row):
                            table.cell(ri, ci).text = str(val)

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
