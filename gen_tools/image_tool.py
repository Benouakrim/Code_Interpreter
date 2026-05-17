from PIL import Image, ImageDraw, ImageFont, ImageColor
import os


def _parse_color(color):
    if color is None:
        return (200, 200, 200)
    if isinstance(color, (tuple, list)):
        return tuple(color[:3])
    if isinstance(color, str):
        try:
            return ImageColor.getrgb(color)
        except Exception:
            return (200, 200, 200)
    return (200, 200, 200)


def create_image(params: dict) -> dict:
    try:
        filename = params.get("filename", "image.png")
        size = tuple(params.get("size", (512, 512)))
        color = params.get("color", "lightblue")
        gradient = params.get("gradient")
        shapes = params.get("shapes", [])
        text = params.get("text")

        img = Image.new("RGBA" if gradient or shapes else "RGB", size, _parse_color(color))

        # Gradient overlay
        if gradient:
            draw = ImageDraw.Draw(img)
            gtype = gradient.get("type", "linear").lower()
            gcolors = [_parse_color(c) for c in gradient.get("colors", ["#ffffff", "#000000"])]
            if gtype == "linear":
                for y in range(size[1]):
                    ratio = y / max(size[1] - 1, 1)
                    idx = ratio * (len(gcolors) - 1)
                    i = int(idx)
                    frac = idx - i
                    if i + 1 < len(gcolors):
                        c = tuple(int(a + (b - a) * frac) for a, b in zip(gcolors[i], gcolors[i + 1]))
                    else:
                        c = gcolors[-1]
                    draw.line([(0, y), (size[0], y)], fill=c)
            elif gtype == "radial":
                cx, cy = size[0] // 2, size[1] // 2
                max_r = max(cx, cy)
                for x in range(size[0]):
                    for y in range(size[1]):
                        dx, dy = x - cx, y - cy
                        dist = (dx * dx + dy * dy) ** 0.5
                        ratio = min(dist / max_r, 1.0)
                        idx = ratio * (len(gcolors) - 1)
                        i = int(idx)
                        frac = idx - i
                        if i + 1 < len(gcolors):
                            c = tuple(int(a + (b - a) * frac) for a, b in zip(gcolors[i], gcolors[i + 1]))
                        else:
                            c = gcolors[-1]
                        draw.point((x, y), fill=c)

        draw = ImageDraw.Draw(img)

        # Render shapes
        for shape in shapes:
            stype = shape.get("type", "rect").lower()
            fill = _parse_color(shape.get("fill"))
            outline = _parse_color(shape.get("outline"))
            width = shape.get("width", 1)

            if stype == "rect":
                coords = tuple(shape.get("box", (50, 50, 200, 200)))
                draw.rectangle(coords, fill=fill, outline=outline, width=width)
            elif stype == "circle":
                cx, cy = shape.get("center", (size[0] // 2, size[1] // 2))
                r = shape.get("radius", 50)
                draw.ellipse([cx - r, cy - r, cx + r, cy + r], fill=fill, outline=outline, width=width)
            elif stype == "ellipse":
                coords = tuple(shape.get("box", (50, 50, 200, 150)))
                draw.ellipse(coords, fill=fill, outline=outline, width=width)
            elif stype == "line":
                coords = tuple(shape.get("points", (0, 0, size[0], size[1])))
                draw.line(coords, fill=fill or outline, width=width)
            elif stype == "polygon":
                pts = shape.get("points", [(100, 100), (200, 100), (150, 200)])
                draw.polygon(pts, fill=fill, outline=outline)
            elif stype == "rounded_rect":
                coords = tuple(shape.get("box", (50, 50, 250, 200)))
                radius = shape.get("radius", 20)
                draw.rounded_rectangle(coords, radius=radius, fill=fill, outline=outline, width=width)

        # Text overlay
        if text:
            text_str = text.get("text", "")
            if text_str:
                pos = tuple(text.get("position", (20, 20)))
                tcolor = _parse_color(text.get("color", "#000000"))
                tsize = text.get("size", 24)
                try:
                    font_path = text.get("font_path", "")
                    if font_path and os.path.exists(font_path):
                        font = ImageFont.truetype(font_path, tsize)
                    else:
                        font = ImageFont.load_default()
                except Exception:
                    font = ImageFont.load_default()
                align = text.get("align", "left")
                draw.text(pos, text_str, fill=tcolor, font=font, align=align)

        # Convert to RGB if no alpha was used
        if img.mode == "RGBA":
            bg = Image.new("RGB", img.size, (255, 255, 255))
            bg.paste(img, mask=img.split()[3])
            img = bg

        img.save(filename)
        return {"success": True, "path": filename}
    except Exception as e:
        return {"success": False, "error": str(e)}
