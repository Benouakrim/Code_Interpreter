import copy


PRESETS = {
    "corporate_blue": {
        "primary": "#1F4E79", "secondary": "#D6E4F0", "accent": "#2B579A",
        "success": "#27AE60", "warning": "#F39C12", "danger": "#E74C3C",
        "background": "#FFFFFF", "text": "#333333",
        "font": {"family": "Calibri", "heading": "Calibri Light", "mono": "Consolas",
                 "size": 11, "heading_size": 16, "color": "#333333", "heading_color": "#1F4E79"},
        "table": {"header_fill": "#1F4E79", "header_font_color": "#FFFFFF", "header_bold": True,
                  "alt_row_fill": "#F2F7FB", "border_color": "#D6E4F0"},
        "heading_styles": {
            "h1": {"size": 22, "color": "#1F4E79", "bold": True},
            "h2": {"size": 18, "color": "#2B579A", "bold": True},
            "h3": {"size": 14, "color": "#333333", "bold": True},
            "h4": {"size": 12, "color": "#555555", "bold": True},
            "h5": {"size": 11, "color": "#666666", "bold": False},
            "h6": {"size": 10, "color": "#777777", "bold": False},
        },
        "spacing": {"before": 6, "after": 6, "line": 1.15},
    },
    "modern_dark": {
        "primary": "#2D2D2D", "secondary": "#3D3D3D", "accent": "#E74C3C",
        "success": "#27AE60", "warning": "#F39C12", "danger": "#E74C3C",
        "background": "#FFFFFF", "text": "#333333",
        "font": {"family": "Segoe UI", "heading": "Segoe UI Light", "mono": "Consolas",
                 "size": 11, "heading_size": 15, "color": "#333333", "heading_color": "#2D2D2D"},
        "table": {"header_fill": "#2D2D2D", "header_font_color": "#FFFFFF", "header_bold": True,
                  "alt_row_fill": "#F5F5F5", "border_color": "#CCCCCC"},
        "heading_styles": {
            "h1": {"size": 24, "color": "#2D2D2D", "bold": True},
            "h2": {"size": 18, "color": "#E74C3C", "bold": True},
            "h3": {"size": 14, "color": "#555555", "bold": True},
            "h4": {"size": 12, "color": "#666666", "bold": True},
            "h5": {"size": 11, "color": "#777777", "bold": False},
            "h6": {"size": 10, "color": "#888888", "bold": False},
        },
        "spacing": {"before": 8, "after": 4, "line": 1.2},
    },
    "minimal": {
        "primary": "#2C3E50", "secondary": "#ECF0F1", "accent": "#3498DB",
        "success": "#27AE60", "warning": "#F39C12", "danger": "#E74C3C",
        "background": "#FFFFFF", "text": "#444444",
        "font": {"family": "Arial", "heading": "Arial", "mono": "Courier New",
                 "size": 10, "heading_size": 14, "color": "#444444", "heading_color": "#2C3E50"},
        "table": {"header_fill": "#ECF0F1", "header_font_color": "#2C3E50", "header_bold": False,
                  "alt_row_fill": "#F9F9F9", "border_color": "#DDDDDD"},
        "heading_styles": {
            "h1": {"size": 18, "color": "#2C3E50", "bold": False},
            "h2": {"size": 14, "color": "#34495E", "bold": False},
            "h3": {"size": 12, "color": "#555555", "bold": True},
            "h4": {"size": 11, "color": "#666666", "bold": False},
            "h5": {"size": 10, "color": "#777777", "bold": False},
            "h6": {"size": 9, "color": "#888888", "bold": False},
        },
        "spacing": {"before": 3, "after": 3, "line": 1.1},
    },
    "elegant": {
        "primary": "#8B4513", "secondary": "#F5E6D3", "accent": "#DAA520",
        "success": "#2E7D32", "warning": "#F57F17", "danger": "#C62828",
        "background": "#FFFAF5", "text": "#3E2723",
        "font": {"family": "Georgia", "heading": "Palatino Linotype", "mono": "Consolas",
                 "size": 12, "heading_size": 18, "color": "#3E2723", "heading_color": "#8B4513"},
        "table": {"header_fill": "#8B4513", "header_font_color": "#FFF8E1", "header_bold": True,
                  "alt_row_fill": "#FFF8E1", "border_color": "#D2B48C"},
        "heading_styles": {
            "h1": {"size": 24, "color": "#8B4513", "bold": False},
            "h2": {"size": 18, "color": "#A0522D", "bold": False},
            "h3": {"size": 14, "color": "#6D4C41", "bold": True},
            "h4": {"size": 12, "color": "#8D6E63", "bold": True},
            "h5": {"size": 11, "color": "#A1887F", "bold": False},
            "h6": {"size": 10, "color": "#BCAAA4", "bold": False},
        },
        "spacing": {"before": 10, "after": 6, "line": 1.3},
    },
    "green_growth": {
        "primary": "#1B6B3A", "secondary": "#E8F5E9", "accent": "#2E7D32",
        "success": "#2E7D32", "warning": "#F9A825", "danger": "#C62828",
        "background": "#FFFFFF", "text": "#1B5E20",
        "font": {"family": "Calibri", "heading": "Calibri Light", "mono": "Consolas",
                 "size": 11, "heading_size": 16, "color": "#1B5E20", "heading_color": "#1B6B3A"},
        "table": {"header_fill": "#1B6B3A", "header_font_color": "#FFFFFF", "header_bold": True,
                  "alt_row_fill": "#E8F5E9", "border_color": "#A5D6A7"},
        "heading_styles": {
            "h1": {"size": 22, "color": "#1B6B3A", "bold": True},
            "h2": {"size": 17, "color": "#2E7D32", "bold": True},
            "h3": {"size": 13, "color": "#388E3C", "bold": True},
            "h4": {"size": 12, "color": "#43A047", "bold": True},
            "h5": {"size": 11, "color": "#66BB6A", "bold": False},
            "h6": {"size": 10, "color": "#81C784", "bold": False},
        },
        "spacing": {"before": 6, "after": 6, "line": 1.15},
    },
    "sunset": {
        "primary": "#C0392B", "secondary": "#FDEDEC", "accent": "#E74C3C",
        "success": "#27AE60", "warning": "#F39C12", "danger": "#C0392B",
        "background": "#FFFDF5", "text": "#4A235A",
        "font": {"family": "Tahoma", "heading": "Tahoma", "mono": "Consolas",
                 "size": 11, "heading_size": 16, "color": "#4A235A", "heading_color": "#C0392B"},
        "table": {"header_fill": "#C0392B", "header_font_color": "#FFFFFF", "header_bold": True,
                  "alt_row_fill": "#FDEDEC", "border_color": "#F5B7B1"},
        "heading_styles": {
            "h1": {"size": 22, "color": "#C0392B", "bold": True},
            "h2": {"size": 16, "color": "#E74C3C", "bold": True},
            "h3": {"size": 13, "color": "#76448A", "bold": True},
            "h4": {"size": 12, "color": "#8E44AD", "bold": True},
            "h5": {"size": 11, "color": "#A569BD", "bold": False},
            "h6": {"size": 10, "color": "#BB8FCE", "bold": False},
        },
        "spacing": {"before": 6, "after": 6, "line": 1.15},
    },
}

_FONT_CACHE = {}


def resolve_color(c):
    if not c:
        return None
    c = c.strip().replace("#", "")
    return c if len(c) == 6 else None


def resolve_theme(theme_spec: str | dict | None) -> dict:
    if not theme_spec:
        return {}
    if isinstance(theme_spec, str):
        return copy.deepcopy(PRESETS.get(theme_spec.lower(), {}))
    if isinstance(theme_spec, dict):
        result = copy.deepcopy(theme_spec)
        inherit = theme_spec.get("inherit")
        if inherit and isinstance(inherit, str):
            base = copy.deepcopy(PRESETS.get(inherit.lower(), {}))
            _deep_merge(base, theme_spec)
            result = base
        return result
    return {}


def _deep_merge(base, override):
    for k, v in override.items():
        if k == "inherit":
            continue
        if k in base and isinstance(base[k], dict) and isinstance(v, dict):
            _deep_merge(base[k], v)
        else:
            base[k] = copy.deepcopy(v)


def get_theme_property(theme: dict, *path, default=None):
    current = theme
    for key in path:
        if isinstance(current, dict):
            current = current.get(key)
            if current is None:
                return default
        else:
            return default
    return current if current is not None else default


def apply_docx_theme(doc, theme: dict):
    """Apply theme to a python-docx Document object, including table defaults."""
    if not theme:
        return
    from docx.shared import Pt, RGBColor

    font = theme.get("font", {})
    heading_styles = theme.get("heading_styles", {})
    spacing = theme.get("spacing", {})

    # Default paragraph font
    style = doc.styles["Normal"]
    if font.get("family"):
        style.font.name = font["family"]
    if font.get("size"):
        style.font.size = Pt(font["size"])
    if font.get("color"):
        c = resolve_color(font["color"])
        if c:
            style.font.color.rgb = RGBColor(int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16))
    if spacing.get("line"):
        style.paragraph_format.line_spacing = spacing["line"]
    if spacing.get("before"):
        style.paragraph_format.space_before = Pt(spacing["before"])
    if spacing.get("after"):
        style.paragraph_format.space_after = Pt(spacing["after"])

    # Heading styles (h1-h9)
    for level_name, hs in heading_styles.items():
        level_num = level_name.replace("h", "")
        if not level_num.isdigit():
            continue
        try:
            heading_style = doc.styles[f"Heading {level_num}"]
        except KeyError:
            continue
        if hs.get("size"):
            heading_style.font.size = Pt(hs["size"])
        if hs.get("color"):
            c = resolve_color(hs["color"])
            if c:
                heading_style.font.color.rgb = RGBColor(int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16))
        if hs.get("bold") is not None:
            heading_style.font.bold = hs["bold"]
        if font.get("heading"):
            heading_style.font.name = font["heading"]

    # Table style defaults — set on the Normal Table style
    tbl = theme.get("table", {})
    try:
        tbl_style = doc.styles["Table Grid"]
        if tbl.get("header_fill"):
            tbl_style.font.color.rgb = RGBColor(255, 255, 255)
            tbl_style.font.bold = True
    except KeyError:
        pass


def apply_table_style(table_styling: dict, table_data: dict | None = None) -> dict:
    """Apply theme-based defaults to table styling dict."""
    result = copy.deepcopy(table_styling) if table_styling else {}
    theme = (table_data or {}).get("_theme", {})
    tbl = theme.get("table", {})
    result.setdefault("header_fill", tbl.get("header_fill", "2B579A"))
    result.setdefault("header_font_color", tbl.get("header_font_color", "FFFFFF"))
    result.setdefault("header_bold", tbl.get("header_bold", True))
    result.setdefault("alt_row_fill", tbl.get("alt_row_fill", ""))
    return result


def apply_xlsx_theme(sheet_params: dict, theme: dict) -> dict:
    """Apply theme defaults to a sheet's style config."""
    if not theme:
        return sheet_params
    result = copy.deepcopy(sheet_params)
    tbl = theme.get("table", {})
    font = theme.get("font", {})
    hs = result.setdefault("header_style", {})
    hs.setdefault("fill", tbl.get("header_fill", "2c3e50"))
    hs.setdefault("color", tbl.get("header_font_color", "FFFFFF"))
    hs.setdefault("bold", tbl.get("header_bold", True))
    if font.get("family") and "font_name" not in result.get("header_style", {}):
        hs.setdefault("font_name", font["family"])
    result.setdefault("alt_row_fill", tbl.get("alt_row_fill", ""))
    return result


def apply_pptx_theme(theme: dict) -> dict:
    """Convert global theme to PPTX tool's native theme format."""
    if not theme:
        return {}
    t = copy.deepcopy(theme)
    font = t.get("font", {})
    return {
        "background_color": t.get("background", "#F8F8FB"),
        "title_color": t.get("font", {}).get("heading_color", "#1F2D3D"),
        "body_color": t.get("text", "#334E68"),
        "accent_color": t.get("accent", "#C0392B"),
        "font_name": font.get("heading") or font.get("family", "Calibri"),
    }
