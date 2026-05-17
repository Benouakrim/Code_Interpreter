import svgwrite


def _rgb_percent(color_str, default="10%"):
    """Convert hex color to svgwrite rgb percent string."""
    if not color_str:
        return svgwrite.rgb(*_hex_to_tuple(default))
    if color_str.startswith("#"):
        r, g, b = _hex_to_tuple(color_str)
        return svgwrite.rgb(r, g, b)
    return color_str


def _hex_to_tuple(hex_str):
    h = hex_str.strip().replace("#", "")
    if len(h) != 6:
        return (10, 10, 16)
    try:
        return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))
    except ValueError:
        return (10, 10, 16)


def create_svg(params: dict) -> dict:
    try:
        filename = params.get("filename", "drawing.svg")
        size = tuple(params.get("size", ("400px", "400px")))
        viewbox = params.get("viewbox", f"0 0 {size[0].replace('px', '')} {size[1].replace('px', '')}")
        dwg = svgwrite.Drawing(filename, size=size, profile="full", viewBox=viewbox)

        # Defs (gradients)
        defs_elements = params.get("defs", [])
        for d in defs_elements:
            dtype = d.get("type", "linearGradient")
            gid = d.get("id", f"grad{defs_elements.index(d)}")
            if dtype == "linearGradient":
                grad = dwg.defs.add(dwg.linearGradient(
                    id=gid,
                    x1=d.get("x1", "0%"), y1=d.get("y1", "0%"),
                    x2=d.get("x2", "100%"), y2=d.get("y2", "0%"),
                ))
                for stop in d.get("stops", []):
                    grad.add_stop_color(
                        offset=stop.get("offset", "0%"),
                        color=stop.get("color", "black"),
                        opacity=stop.get("opacity", 1),
                    )
            elif dtype == "radialGradient":
                grad = dwg.defs.add(dwg.radialGradient(
                    id=gid,
                    cx=d.get("cx", "50%"), cy=d.get("cy", "50%"),
                    r=d.get("r", "50%"),
                ))
                for stop in d.get("stops", []):
                    grad.add_stop_color(
                        offset=stop.get("offset", "0%"),
                        color=stop.get("color", "black"),
                        opacity=stop.get("opacity", 1),
                    )

        # Render elements
        for element in params.get("elements", []):
            stype = element.get("type", "rect").lower()
            fill = element.get("fill", "blue")
            stroke = element.get("stroke")
            stroke_width = element.get("stroke_width", 1)
            opacity = element.get("opacity", 1.0)
            transform = element.get("transform", "")

            common = {"opacity": opacity}
            if transform:
                common["transform"] = transform

            if stype == "line":
                dwg.add(dwg.line(
                    start=tuple(element.get("start", (0, 0))),
                    end=tuple(element.get("end", (100, 100))),
                    stroke=stroke or fill,
                    stroke_width=stroke_width,
                    **common,
                ))
            elif stype == "rect":
                dwg.add(dwg.rect(
                    insert=tuple(element.get("insert", (10, 10))),
                    size=tuple(element.get("size", (100, 100))),
                    fill=fill,
                    stroke=stroke,
                    stroke_width=stroke_width,
                    rx=element.get("rx"),
                    ry=element.get("ry"),
                    **common,
                ))
            elif stype == "circle":
                dwg.add(dwg.circle(
                    center=tuple(element.get("center", (200, 200))),
                    r=element.get("r", 50),
                    fill=fill,
                    stroke=stroke,
                    stroke_width=stroke_width,
                    **common,
                ))
            elif stype == "ellipse":
                dwg.add(dwg.ellipse(
                    center=tuple(element.get("center", (200, 200))),
                    rx=element.get("rx", 60),
                    ry=element.get("ry", 40),
                    fill=fill,
                    stroke=stroke,
                    stroke_width=stroke_width,
                    **common,
                ))
            elif stype == "polygon":
                dwg.add(dwg.polygon(
                    points=element.get("points", [(100, 100), (200, 100), (150, 200)]),
                    fill=fill,
                    stroke=stroke,
                    stroke_width=stroke_width,
                    **common,
                ))
            elif stype == "polyline":
                dwg.add(dwg.polyline(
                    points=element.get("points", [(0, 0), (100, 100), (200, 50)]),
                    fill="none",
                    stroke=stroke or fill,
                    stroke_width=stroke_width,
                    **common,
                ))
            elif stype == "path":
                dwg.add(dwg.path(
                    d=element.get("d", "M10,10 L100,100 L200,50 Z"),
                    fill=fill,
                    stroke=stroke,
                    stroke_width=stroke_width,
                    **common,
                ))
            elif stype == "text":
                dwg.add(dwg.text(
                    element.get("text", ""),
                    insert=tuple(element.get("insert", (10, 30))),
                    fill=fill,
                    font_size=element.get("font_size", "16px"),
                    font_family=element.get("font_family", "Arial"),
                    text_anchor=element.get("text_anchor", "start"),
                    **common,
                ))
            elif stype == "group":
                group = dwg.g(**common)
                for sub in element.get("elements", []):
                    sub_type = sub.get("type", "rect")
                    if sub_type == "rect":
                        group.add(dwg.rect(
                            insert=tuple(sub.get("insert", (0, 0))),
                            size=tuple(sub.get("size", (50, 50))),
                            fill=sub.get("fill", "red"),
                            stroke=sub.get("stroke"),
                            stroke_width=sub.get("stroke_width", 1),
                        ))
                    elif sub_type == "circle":
                        group.add(dwg.circle(
                            center=tuple(sub.get("center", (100, 100))),
                            r=sub.get("r", 25),
                            fill=sub.get("fill", "blue"),
                        ))
                    elif sub_type == "text":
                        group.add(dwg.text(
                            sub.get("text", ""),
                            insert=tuple(sub.get("insert", (0, 20))),
                            fill=sub.get("fill", "black"),
                            font_size=sub.get("font_size", "12px"),
                        ))
                dwg.add(group)

        dwg.save()
        return {"success": True, "path": filename}
    except Exception as e:
        return {"success": False, "error": str(e)}
