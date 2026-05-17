from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule, FormulaRule, ColorScaleRule, DataBarRule, IconSetRule
from openpyxl.worksheet.datavalidation import DataValidation
import os, json


def _make_font(font_dict: dict):
    if not font_dict: return None
    kw = {}
    if font_dict.get("bold"): kw["bold"] = True
    if font_dict.get("italic"): kw["italic"] = True
    if font_dict.get("size"): kw["size"] = font_dict["size"]
    if font_dict.get("color"): kw["color"] = _resolve_color(font_dict["color"])
    if font_dict.get("name"): kw["name"] = font_dict["name"]
    return Font(**kw) if kw else None


def _make_fill(fill_dict):
    if not fill_dict: return None
    c = _resolve_color(fill_dict.get("color") or fill_dict.get("fill"))
    if c: return PatternFill(start_color=c, end_color=c, fill_type=fill_dict.get("pattern", "solid"))
    return None


_OP_MAP = {
    "equal": "equal", "not_equal": "notEqual", "greater_than": "greaterThan",
    "less_than": "lessThan", "greater_than_or_equal": "greaterThanOrEqual",
    "less_than_or_equal": "lessThanOrEqual", "between": "between",
    "not_between": "notBetween", "contains_text": "containsText",
    "not_contains": "notContains", "begins_with": "beginsWith",
    "ends_with": "endsWith",
}


def _resolve_color(c):
    if not c: return None
    c = c.strip().replace("#", "")
    if len(c) == 6: return c
    return None


def create_workbook(params: dict) -> dict:
    try:
        from .theme import resolve_theme, apply_xlsx_theme
        theme = resolve_theme(params.get("theme"))

        wb = Workbook()
        if "Sheet" in wb.sheetnames:
            wb.remove(wb["Sheet"])

        for sd in params.get("sheets", []):
            # Apply theme defaults to sheet config
            if theme:
                sd = apply_xlsx_theme(sd, theme)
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
                alt_fill = sd.get("alt_row_fill")
                if row_style:
                    for ci, _ in enumerate(processed, 1):
                        cell = ws.cell(row=ri, column=ci)
                        if "bold" in row_style: cell.font = Font(bold=row_style["bold"])
                        if "fill" in row_style:
                            c = _resolve_color(row_style["fill"])
                            if c: cell.fill = PatternFill(start_color=c, end_color=c, fill_type="solid")
                elif alt_fill and ri % 2 == 0:
                    c = _resolve_color(alt_fill)
                    if c:
                        for ci, _ in enumerate(processed, 1):
                            ws.cell(row=ri, column=ci).fill = PatternFill(start_color=c, end_color=c, fill_type="solid")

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

            # Data validations (dropdown lists, etc.)
            dv_list = sd.get("data_validations", [])
            for dv in dv_list:
                dvo = DataValidation(
                    type=dv.get("type", "list"),
                    formula1=dv.get("formula1", ""),
                    formula2=dv.get("formula2"),
                    allow_blank=dv.get("allow_blank", True),
                    showErrorMessage=dv.get("show_error_message", True),
                    showInputMessage=dv.get("show_input_message", False),
                    errorTitle=dv.get("error_title"),
                    error=dv.get("error"),
                    promptTitle=dv.get("prompt_title"),
                    prompt=dv.get("prompt"),
                )
                dvo.sqref = dv.get("range", ws.dimensions)
                ws.add_data_validation(dvo)

            # Conditional formatting
            cf_list = sd.get("conditional_formatting", [])
            for cf in cf_list:
                cf_range = cf.get("range", ws.dimensions)
                cf_type = cf.get("type", "cell_is")
                fmt = cf.get("format", {})

                font_st = _make_font(fmt.get("font", {}))
                fill_st = _make_fill(fmt.get("fill", {}))
                border_st = None
                if fmt.get("border"):
                    side = Side(style=fmt["border"].get("style", "thin"), color=_resolve_color(fmt["border"].get("color", "000000")) or "000000")
                    border_st = Border(left=side, right=side, top=side, bottom=side)

                if cf_type == "cell_is":
                    rule = CellIsRule(
                        operator=_OP_MAP.get(cf.get("operator", "equal"), "equal"),
                        formula=[cf.get("formula", "")],
                        font=font_st, fill=fill_st, border=border_st,
                    )
                elif cf_type == "formula":
                    rule = FormulaRule(
                        formula=[cf.get("formula", "")],
                        font=font_st, fill=fill_st, border=border_st,
                    )
                elif cf_type in ("color_scale", "color_scale_2"):
                    vals = cf.get("values", [0, 100])
                    colors = cf.get("colors", ["F8696B", "FCFCFF", "63BE7B"])
                    if len(colors) >= 3:
                        rule = ColorScaleRule(
                            start_type=cf.get("min_type", "min"), start_value=cf.get("min_value"),
                            start_color=colors[0],
                            mid_type=cf.get("mid_type", "percentile"), mid_value=cf.get("mid_value", 50),
                            mid_color=colors[1],
                            end_type=cf.get("max_type", "max"), end_value=cf.get("max_value"),
                            end_color=colors[2],
                        )
                    elif len(colors) == 2:
                        rule = ColorScaleRule(
                            start_type=cf.get("min_type", "min"), start_value=cf.get("min_value"),
                            start_color=colors[0],
                            end_type=cf.get("max_type", "max"), end_value=cf.get("max_value"),
                            end_color=colors[1],
                        )
                    else:
                        continue
                elif cf_type == "data_bar":
                    bar_color = _resolve_color(cf.get("color", "63BE7B")) or "63BE7B"
                    rule = DataBarRule(
                        start_type=cf.get("min_type", "min"), start_value=cf.get("min_value"),
                        end_type=cf.get("max_type", "max"), end_value=cf.get("max_value"),
                        color=bar_color,
                        showValue=cf.get("show_value", True),
                    )
                elif cf_type == "icon_set":
                    rule = IconSetRule(
                        icon_style=cf.get("icon_style", "3TrafficLights1"),
                        type=cf.get("type_attr", "percent"),
                        values=cf.get("values", [0, 33, 67]),
                        showValue=cf.get("show_value", True),
                        reverse=cf.get("reverse", False),
                    )
                elif cf_type == "top10":
                    rank_val = cf.get("value", 10)
                    top = cf.get("top", True)
                    rule = FormulaRule(
                        formula=[f"RANK({cf_range.split(':')[0]},${cf_range.split(':')[0]}$:${cf_range.split(':')[1]}$){'<=' if top else '>='}{rank_val}"],
                        font=font_st, fill=fill_st, border=border_st,
                    )
                elif cf_type == "above_average":
                    rule = FormulaRule(
                        formula=[f"{cf_range.split(':')[0]}>AVERAGE(${cf_range.split(':')[0]}$:${cf_range.split(':')[1]}$)"],
                        font=font_st, fill=fill_st, border=border_st,
                    )
                elif cf_type == "unique":
                    rule = FormulaRule(formula=["COUNTIF($A1:${}$1,A1)=1".format(get_column_letter(cf.get("max_col", 26)))], font=Font(color="006100"), fill=PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"))
                elif cf_type == "duplicate":
                    rule = FormulaRule(formula=["COUNTIF($A1:${}$1,A1)>1".format(get_column_letter(cf.get("max_col", 26)))], font=Font(color="9C0006"), fill=PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid"))
                else:
                    continue
                ws.conditional_formatting.add(cf_range, rule)

            # Pivot tables (computed in Python, written as styled summary tables)
            pt_list = sd.get("pivot_tables", [])
            if pt_list:
                source_data = sd.get("data", [])
                source_headers = [h if isinstance(h, str) else (h.get("text", "") if isinstance(h, dict) else str(h)) for h in sd.get("headers", [])]

            for pti, pt_spec in enumerate(pt_list):
                row_idx = pt_spec.get("row_field", 0)
                col_idx = pt_spec.get("col_field")
                val_idx = pt_spec.get("value_field", 2)
                agg_fn = pt_spec.get("aggregation", "sum")
                dest_start = pt_spec.get("destination", f"A{len(source_data) + 3}")
                show_totals = pt_spec.get("show_totals", True)

                from collections import defaultdict
                agg = defaultdict(lambda: defaultdict(list))
                row_label = source_headers[row_idx] if row_idx < len(source_headers) else f"Field{row_idx}"
                col_label = source_headers[col_idx] if col_idx is not None and col_idx < len(source_headers) else "Value"
                val_label = source_headers[val_idx] if val_idx < len(source_headers) else "Value"

                # Collect values
                all_rows = set()
                all_cols = set()
                for row in source_data:
                    r_key = str(row[row_idx]) if row_idx < len(row) else ""
                    v = row[val_idx] if val_idx < len(row) else 0
                    all_rows.add(r_key)
                    if col_idx is not None:
                        c_key = str(row[col_idx]) if col_idx < len(row) else ""
                        all_cols.add(c_key)
                        agg[r_key][c_key].append(v)
                    else:
                        agg[r_key]["__total__"].append(v)

                all_rows_sorted = sorted(all_rows, key=lambda x: (isinstance(x, str), str(x)))
                all_cols_sorted = sorted(all_cols, key=lambda x: (isinstance(x, str), str(x))) if col_idx is not None else ["Total"]

                # Parse destination
                import re as _re
                dm = _re.match(r"([A-Z]+)(\d+)", dest_start)
                if dm:
                    dest_col_letter = dm.group(1)
                    dest_row_num = int(dm.group(2))
                else:
                    dest_col_letter = "A"
                    dest_row_num = len(source_data) + 3
                dest_col_base = 0
                for c in dest_col_letter:
                    dest_col_base = dest_col_base * 26 + (ord(c) - ord("A") + 1)

                def _agg_val(vals):
                    nums = [v for v in vals if isinstance(v, (int, float))]
                    if not nums: return 0
                    if agg_fn == "sum": return sum(nums)
                    if agg_fn == "avg" or agg_fn == "average": return sum(nums) / len(nums)
                    if agg_fn == "count": return len(nums)
                    if agg_fn == "max": return max(nums)
                    if agg_fn == "min": return min(nums)
                    return sum(nums)

                col_offset = dest_col_base - 1  # 0-based

                # Write header row
                header_cell = ws.cell(row=dest_row_num, column=col_offset + 1)
                header_cell.value = row_label
                header_cell.font = Font(bold=True)
                for ci, col_name in enumerate(all_cols_sorted):
                    cell = ws.cell(row=dest_row_num, column=col_offset + 2 + ci)
                    cell.value = col_name
                    cell.font = Font(bold=True)

                if show_totals:
                    total_cell = ws.cell(row=dest_row_num, column=col_offset + 2 + len(all_cols_sorted))
                    total_cell.value = "Grand Total"
                    total_cell.font = Font(bold=True)

                # Write data rows
                for ri, r_key in enumerate(all_rows_sorted):
                    row_cell = ws.cell(row=dest_row_num + 1 + ri, column=col_offset + 1)
                    row_cell.value = r_key
                    row_cell.font = Font(bold=True)
                    row_total = 0
                    for ci, col_name in enumerate(all_cols_sorted):
                        vals = agg.get(r_key, {}).get(col_name, [])
                        av = _agg_val(vals)
                        row_total += av if isinstance(av, (int, float)) else 0
                        ws.cell(row=dest_row_num + 1 + ri, column=col_offset + 2 + ci).value = av

                    if show_totals:
                        ws.cell(row=dest_row_num + 1 + ri, column=col_offset + 2 + len(all_cols_sorted)).value = row_total

                # Column totals row
                if show_totals:
                    total_row = dest_row_num + 1 + len(all_rows_sorted)
                    ws.cell(row=total_row, column=col_offset + 1).value = "Total"
                    ws.cell(row=total_row, column=col_offset + 1).font = Font(bold=True)
                    grand_total = 0
                    for ci, col_name in enumerate(all_cols_sorted):
                        col_total = sum(
                            _agg_val(agg.get(rk, {}).get(col_name, []))
                            for rk in all_rows_sorted
                        )
                        grand_total += col_total if isinstance(col_total, (int, float)) else 0
                        ws.cell(row=total_row, column=col_offset + 2 + ci).value = col_total
                    ws.cell(row=total_row, column=col_offset + 2 + len(all_cols_sorted)).value = grand_total

        filename = params.get("filename", "workbook.xlsx")

        # Workbook-level settings
        active_sheet = params.get("active_sheet")
        if active_sheet is not None:
            if isinstance(active_sheet, int) and 0 <= active_sheet < len(wb.sheetnames):
                wb.active = active_sheet
            elif isinstance(active_sheet, str) and active_sheet in wb.sheetnames:
                wb.active = wb.sheetnames.index(active_sheet)

        zoom_val = params.get("zoom")
        if zoom_val is not None:
            for ws in wb.worksheets:
                ws.sheet_view.zoomScale = zoom_val

        if params.get("show_gridlines") is not None:
            for ws in wb.worksheets:
                ws.sheet_view.showGridLines = params["show_gridlines"]

        wb.save(filename)
        return {"success": True, "path": filename}

    except Exception as e:
        return {"success": False, "error": str(e)}


def read_workbook(params: dict) -> dict:
    try:
        filename = params.get("filename")
        if not filename: return {"success": False, "error": "Filename required."}

        sheet_filter = params.get("sheet")
        max_rows = int(params.get("max_rows", 0)) or None  # 0 = all rows
        max_cols = int(params.get("max_cols", 0)) or None
        include_headers = bool(params.get("include_headers", True))
        extract_formulas = bool(params.get("extract_formulas", False))
        include_charts = bool(params.get("include_charts", False))
        detect_tables = bool(params.get("detect_tables", False))
        include_layout = bool(params.get("include_layout", False))
        include_images = bool(params.get("include_images", False))

        # Load with full layout if we need merged cells/charts/images/table detection
        need_layout = detect_tables or include_charts or include_images or include_layout
        wb = load_workbook(filename=filename, data_only=not extract_formulas, read_only=not need_layout)

        def _find_tables(ws):
            """Detect multiple tables within a worksheet.
            Returns list of {min_row, max_row, min_col, max_col} for each table.
            Uses a simple contiguous-data-region heuristic."""
            cells = {}
            for row in ws.iter_rows(min_row=1, max_row=ws.max_row,
                                     min_col=1, max_col=ws.max_column if ws.max_column else 50,
                                     values_only=False):
                for cell in row:
                    if cell.value is not None and str(cell.value).strip():
                        cells[cell.row] = cells.get(cell.row, set())
                        cells[cell.row].add(cell.column)

            if not cells:
                return []

            all_rows = sorted(cells.keys())
            # Find row gaps > 2 empty rows = table boundary
            tables = []
            current_start = all_rows[0]
            prev = all_rows[0]
            for r in all_rows[1:]:
                if r - prev > 2:
                    tables.append((current_start, prev))
                    current_start = r
                prev = r
            tables.append((current_start, all_rows[-1]))

            # Within each row range, find column boundaries similarly
            result = []
            for r_start, r_end in tables:
                cols_in_range = set()
                for r in range(r_start, r_end + 1):
                    if r in cells:
                        cols_in_range |= cells[r]
                if not cols_in_range:
                    continue
                sorted_cols = sorted(cols_in_range)
                c_start = sorted_cols[0]
                c_end = sorted_cols[-1]
                result.append({
                    "min_row": r_start, "max_row": r_end + 1,
                    "min_col": c_start, "max_col": c_end,
                    "num_rows": r_end - r_start + 1,
                    "num_cols": c_end - c_start + 1,
                })
            return result

        def _extract_chart_data(ws):
            """Extract chart series data from worksheet charts."""
            charts = []
            if hasattr(ws, "_charts"):
                for ch in ws._charts:
                    chart_info = {"title": ch.title, "type": type(ch).__name__}
                    try:
                        series_data = []
                        for series in ch.series:
                            vals = list(series.values) if hasattr(series, "values") else []
                            cats = list(series.categories) if hasattr(series, "categories") else []
                            series_data.append({
                                "title": series.title,
                                "values": [v for v in vals],
                                "categories": [str(c) for c in cats],
                            })
                        chart_info["series"] = series_data
                    except Exception:
                        pass
                    charts.append(chart_info)
            return charts

        def _read_sheet(ws, table_bounds=None):
            """Read data from a sheet or a specific region."""
            r_start = table_bounds["min_row"] if table_bounds else 1
            r_end = table_bounds["max_row"] if table_bounds else ws.max_row
            c_start = table_bounds["min_col"] if table_bounds else 1
            c_end = table_bounds["max_col"] if table_bounds else ws.max_column

            # Cap by max_rows/max_cols for non-table-detection mode
            if max_rows and not table_bounds:
                r_end = min(r_end, r_start + max_rows - 1)
            if max_cols and not table_bounds:
                c_end = min(c_end, c_start + max_cols - 1)

            # Use iter_rows (works in both read_only and read_write modes)
            has_merged = hasattr(ws, "merged_cells") and ws.merged_cells
            rows_data = []
            for row in ws.iter_rows(min_row=r_start, max_row=r_end,
                                     min_col=c_start, max_col=c_end,
                                     values_only=True):
                row_vals = []
                for v in row:
                    row_vals.append("" if v is None else v)
                rows_data.append(row_vals)

            headers = []
            data_rows = rows_data
            if include_headers and rows_data:
                headers = rows_data[0]
                data_rows = rows_data[1:]

            info = {
                "title": ws.title,
                "headers": headers,
                "rows": data_rows,
                "num_rows": len(data_rows),
                "num_cols": len(headers),
            }
            if table_bounds:
                info["table_position"] = table_bounds
            if include_charts:
                info["charts"] = _extract_chart_data(ws)
            if include_layout and table_bounds and has_merged:
                info["merged_cells"] = [
                    str(m) for m in ws.merged_cells.ranges
                    if m.min_row >= table_bounds["min_row"] and m.max_row <= table_bounds["max_row"]
                ]
            return info

        sheets_data = []
        if sheet_filter:
            if sheet_filter not in wb.sheetnames:
                return {"success": False, "error": f"Sheet not found: {sheet_filter}"}
            ws = wb[sheet_filter]
            if detect_tables:
                tables = _find_tables(ws)
                if tables:
                    for tb in tables:
                        sheets_data.append(_read_sheet(ws, tb))
                    # Also return raw full-sheet view
                    sheets_data.append({**_read_sheet(ws), "_raw_full_sheet": True,
                                        "tables_detected": len(tables)})
                else:
                    sheets_data.append(_read_sheet(ws))
            else:
                sheets_data.append(_read_sheet(ws))
        else:
            for name in wb.sheetnames:
                ws = wb[name]
                if detect_tables:
                    tables = _find_tables(ws)
                    if tables:
                        for tb in tables:
                            info = _read_sheet(ws, tb)
                            info["_sheet"] = name
                            sheets_data.append(info)
                        # Full raw view
                        raw = _read_sheet(ws)
                        raw["_sheet"] = name
                        raw["_raw_full_sheet"] = True
                        raw["tables_detected"] = len(tables)
                        sheets_data.append(raw)
                    else:
                        info = _read_sheet(ws)
                        info["_sheet"] = name
                        sheets_data.append(info)
                else:
                    info = _read_sheet(ws)
                    info["_sheet"] = name
                    sheets_data.append(info)

        return {"success": True, "filename": filename, "sheet_names": wb.sheetnames,
                "sheets": sheets_data, "num_sheets": len(sheets_data)}
    except FileNotFoundError:
        return {"success": False, "error": f"File not found: {filename}"}
    except Exception as e:
        return {"success": False, "error": str(e)}


def edit_workbook(params: dict) -> dict:
    """Surgically edit an existing XLSX file: insert/delete/hide rows,
    set cells, insert data at specific positions, manage sheets."""
    try:
        filename = params.get("filename")
        if not filename:
            return {"success": False, "error": "filename required"}
        if not os.path.exists(filename):
            return {"success": False, "error": f"File not found: {filename}"}

        operations = params.get("operations", [])
        if not operations:
            return {"success": False, "error": "At least one operation required"}

        wb = load_workbook(filename)
        op_results = []

        for i, op in enumerate(operations):
            op_type = op.get("type", "")
            sheet_name = op.get("sheet", wb.sheetnames[0] if wb.sheetnames else None)
            if sheet_name and sheet_name not in wb.sheetnames:
                wb.create_sheet(sheet_name)
            ws = wb[sheet_name] if sheet_name else wb.active
            result = {"operation_index": i, "type": op_type, "sheet": sheet_name}

            try:
                if op_type == "insert_rows":
                    row = op.get("row", 1)
                    count = op.get("count", 1)
                    ws.insert_rows(row, count)
                    data = op.get("data", [])
                    for di, drow in enumerate(data):
                        for ci, val in enumerate(drow):
                            ws.cell(row=row + di, column=ci + 1, value=val)
                    result.update({"row": row, "count": count, "data_rows_written": len(data)})

                elif op_type == "delete_rows":
                    row = op.get("row", 1)
                    count = op.get("count", 1)
                    ws.delete_rows(row, count)
                    result.update({"row": row, "count": count})

                elif op_type == "insert_columns":
                    col = op.get("column", 1)
                    count = op.get("count", 1)
                    ws.insert_cols(col, count)
                    headers = op.get("headers", [])
                    for ci, h in enumerate(headers):
                        ws.cell(row=1, column=col + ci, value=h)
                    data = op.get("data", [])
                    for di, drow in enumerate(data):
                        for ci, val in enumerate(drow):
                            ws.cell(row=2 + di, column=col + ci, value=val)
                    result.update({"column": col, "count": count})

                elif op_type == "delete_columns":
                    col = op.get("column", 1)
                    count = op.get("count", 1)
                    ws.delete_cols(col, count)
                    result.update({"column": col, "count": count})

                elif op_type == "set_cell":
                    cell_ref = op.get("cell", "A1")
                    value = op.get("value")
                    ws[cell_ref] = value
                    result.update({"cell": cell_ref, "value": value})

                elif op_type == "set_range":
                    start = op.get("start_cell", "A1")
                    from openpyxl.utils import range_boundaries
                    mc, mr = range_boundaries(start + ":" + start)[:2]
                    headers = op.get("headers", [])
                    rows_data = op.get("rows", [])
                    row_offset = mr
                    for ci, h in enumerate(headers):
                        ws.cell(row=row_offset, column=mc + ci, value=h)
                    row_offset += 1 if headers else 0
                    for di, drow in enumerate(rows_data):
                        for ci, val in enumerate(drow):
                            ws.cell(row=row_offset + di, column=mc + ci, value=val)
                    result.update({"start_cell": start, "rows_written": len(rows_data)})

                elif op_type == "hide_rows":
                    row = op.get("row", 1)
                    count = op.get("count", 1)
                    for r in range(row, row + count):
                        ws.row_dimensions[r].hidden = True
                    result.update({"row": row, "count": count})

                elif op_type == "unhide_rows":
                    row = op.get("row", 1)
                    count = op.get("count", 1)
                    for r in range(row, row + count):
                        ws.row_dimensions[r].hidden = False
                    result.update({"row": row, "count": count})

                elif op_type == "hide_columns":
                    col = op.get("column", 1)
                    count = op.get("count", 1)
                    for c in range(col, col + count):
                        letter = get_column_letter(c)
                        ws.column_dimensions[letter].hidden = True
                    result.update({"column": col, "count": count})

                elif op_type == "unhide_columns":
                    col = op.get("column", 1)
                    count = op.get("count", 1)
                    for c in range(col, col + count):
                        letter = get_column_letter(c)
                        ws.column_dimensions[letter].hidden = False
                    result.update({"column": col, "count": count})

                elif op_type == "hide_sheet":
                    ws.sheet_state = "hidden"
                    result["sheet_state"] = "hidden"

                elif op_type == "unhide_sheet":
                    ws.sheet_state = "visible"
                    result["sheet_state"] = "visible"

                elif op_type == "delete_sheet":
                    wb.remove(ws)
                    result["deleted"] = True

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

        wb.save(filename)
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
