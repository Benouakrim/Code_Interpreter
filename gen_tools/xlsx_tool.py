from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.utils import get_column_letter


def _resolve_color(c):
    if not c: return None
    c = c.strip().replace("#", "")
    if len(c) == 6: return c
    return None


def create_workbook(params: dict) -> dict:
    try:
        wb = Workbook()
        if "Sheet" in wb.sheetnames:
            wb.remove(wb["Sheet"])

        for sd in params.get("sheets", []):
            ws = wb.create_sheet(title=sd.get("name", "Sheet"))

            col_widths = sd.get("col_widths", {})
            for col, width in col_widths.items():
                if isinstance(col, int) or (isinstance(col, str) and col.isdigit()):
                    col_letter = get_column_letter(int(col))
                else:
                    col_letter = col if isinstance(col, str) else get_column_letter(col)
                ws.column_dimensions[col_letter].width = width

            headers_conf = sd.get("headers", [])
            if headers_conf:
                ws.append([h if isinstance(h, str) else h.get("text", "") for h in headers_conf])
                header_fill = sd.get("header_style", {}).get("fill", "2c3e50")
                header_color = sd.get("header_style", {}).get("color", "FFFFFF")
                header_bold = sd.get("header_style", {}).get("bold", True)
                h_fill_color = _resolve_color(header_fill)
                for ci, _ in enumerate(headers_conf, 1):
                    cell = ws.cell(row=1, column=ci)
                    if h_fill_color:
                        cell.fill = PatternFill(start_color=h_fill_color, end_color=h_fill_color, fill_type="solid")
                    cell.font = Font(bold=header_bold, color=_resolve_color(header_color) or "FFFFFF")
                    cell.alignment = Alignment(horizontal="center", vertical="center")

            for ri, row in enumerate(sd.get("data", []), start=2 if headers_conf else 1):
                processed = []
                for ci, cell_data in enumerate(row):
                    if isinstance(cell_data, dict):
                        processed.append(cell_data.get("value", ""))
                    else:
                        processed.append(cell_data)
                ws.append(processed)

                row_style = sd.get("row_styles", {}).get(ri)
                if row_style:
                    for ci, _ in enumerate(processed, 1):
                        cell = ws.cell(row=ri, column=ci)
                        if "bold" in row_style: cell.font = Font(bold=row_style["bold"])
                        if "fill" in row_style:
                            c = _resolve_color(row_style["fill"])
                            if c: cell.fill = PatternFill(start_color=c, end_color=c, fill_type="solid")

            formulas = sd.get("formulas", [])
            for f in formulas:
                cell_ref = f.get("cell")
                formula = f.get("formula")
                if cell_ref and formula:
                    ws[cell_ref] = formula

            merges = sd.get("merges", [])
            for m in merges:
                ws.merge_cells(m)

            cell_styles = sd.get("cell_styles", [])
            for cs in cell_styles:
                cell_ref = cs.get("cell")
                if not cell_ref: continue
                cell = ws[cell_ref]
                font_kw = {}
                if cs.get("bold"): font_kw["bold"] = True
                if cs.get("italic"): font_kw["italic"] = True
                if cs.get("font_size"): font_kw["size"] = cs["font_size"]
                if cs.get("font_color"): font_kw["color"] = _resolve_color(cs["font_color"])
                if cs.get("font_name"): font_kw["name"] = cs["font_name"]
                if font_kw: cell.font = Font(**font_kw)
                if cs.get("fill"):
                    c = _resolve_color(cs["fill"])
                    if c: cell.fill = PatternFill(start_color=c, end_color=c, fill_type="solid")
                if cs.get("align"):
                    cell.alignment = Alignment(horizontal=cs["align"])
                if cs.get("number_format"):
                    cell.number_format = cs["number_format"]

            charts = sd.get("charts", [])
            for ci, ch in enumerate(charts):
                ch_type = ch.get("type", "bar")
                data_start = 2 if headers_conf else 1
                data_end = data_start + len(sd.get("data", [])) - 1
                cats = Reference(ws, min_col=1, min_row=data_start, max_row=data_end)

                if ch_type == "bar": chart = BarChart()
                elif ch_type == "line": chart = LineChart()
                elif ch_type == "pie": chart = PieChart()
                else: chart = BarChart()

                chart.title = ch.get("title", f"Chart {ci+1}")
                chart.x_axis.title = ch.get("x_label", "")
                chart.y_axis.title = ch.get("y_label", "")

                value_col = ch.get("value_column", len(ch.get("categories", headers_conf)) if not headers_conf else len(headers_conf))
                data = Reference(ws, min_col=value_col, min_row=data_start, max_row=data_end)
                chart.add_data(data, titles_from_data=False)
                if cats: chart.set_categories(cats)

                anchor = ch.get("anchor", f"H{ri + 3 if 'ri' in dir() else 2}")
                ws.add_chart(chart, anchor)

            freeze = sd.get("freeze_panes")
            if freeze:
                ws.freeze_panes = freeze

            auto_filter = sd.get("auto_filter")
            if auto_filter:
                ws.auto_filter.ref = auto_filter

            tab_color = sd.get("tab_color")
            if tab_color:
                ws.sheet_properties.tabColor = tab_color

        filename = params.get("filename", "workbook.xlsx")
        wb.save(filename)
        return {"success": True, "path": filename}

    except Exception as e:
        return {"success": False, "error": str(e)}


def read_workbook(params: dict) -> dict:
    try:
        filename = params.get("filename")
        if not filename: return {"success": False, "error": "Filename required."}

        sheet_filter = params.get("sheet")
        max_rows = int(params.get("max_rows", 200))
        max_cols = int(params.get("max_cols", 0)) or None
        include_headers = bool(params.get("include_headers", True))
        extract_formulas = bool(params.get("extract_formulas", False))
        include_charts = bool(params.get("include_charts", False))

        wb = load_workbook(filename=filename, data_only=not extract_formulas, read_only=True)

        def _preview(ws):
            rows = []
            limit = max_rows or None
            climit = max_cols or None
            for row in ws.iter_rows(min_row=1, max_row=limit, max_col=climit, values_only=True):
                rows.append(["" if v is None else v for v in row])
            headers = []
            data_rows = rows
            if include_headers and rows:
                headers = ["" if v is None else v for v in rows[0]]
                data_rows = rows[1:]
            info = {"title": ws.title, "max_row": ws.max_row, "max_column": ws.max_column, "headers": headers, "rows": data_rows}
            if include_charts:
                info["charts"] = [{"title": ch.title, "type": type(ch).__name__} for ch in ws._charts] if hasattr(ws, "_charts") else []
            return info

        sheets_data = []
        if sheet_filter:
            if sheet_filter not in wb.sheetnames: return {"success": False, "error": f"Sheet not found: {sheet_filter}"}
            sheets_data.append(_preview(wb[sheet_filter]))
        else:
            for name in wb.sheetnames:
                sheets_data.append(_preview(wb[name]))

        return {"success": True, "filename": filename, "sheet_names": wb.sheetnames, "sheets": sheets_data}
    except FileNotFoundError:
        return {"success": False, "error": f"File not found: {filename}"}
    except Exception as e:
        return {"success": False, "error": str(e)}
