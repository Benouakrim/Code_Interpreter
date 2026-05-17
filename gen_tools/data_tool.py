import os, json
import pandas as pd
import numpy as np


def _to_data(params):
    """Convert {headers, rows, ...} or file path to pandas DataFrame."""
    headers = params.get("headers")
    rows = params.get("rows")
    if headers is not None and rows is not None:
        return pd.DataFrame(rows, columns=headers)
    filename = params.get("data") or params.get("filename")
    if filename:
        ext = os.path.splitext(filename)[1].lower()
        if ext in (".csv",):
            return pd.read_csv(filename)
        elif ext in (".xlsx", ".xls"):
            return pd.read_excel(filename, sheet_name=params.get("sheet"))
        elif ext in (".json",):
            return pd.read_json(filename)
        elif ext in (".yaml", ".yml"):
            import yaml
            with open(filename) as f:
                return pd.DataFrame(yaml.safe_load(f))
    return None


def _from_data(df):
    """Convert pandas DataFrame to {headers, rows, num_rows, num_cols}."""
    rows = df.values.tolist()
    headers = df.columns.tolist()
    return {
        "success": True,
        "headers": headers,
        "rows": rows,
        "num_rows": len(df),
        "num_cols": len(headers),
    }


def read_data(params: dict) -> dict:
    """Read CSV/XLSX/JSON/YAML into structured data with schema inference."""
    try:
        filename = params.get("filename")
        if not filename:
            return {"success": False, "error": "Filename required."}
        if not os.path.exists(filename):
            return {"success": False, "error": f"File not found: {filename}"}

        ext = os.path.splitext(filename)[1].lower()
        kwargs = {}
        skiprows = params.get("skiprows", 0)
        if skiprows:
            kwargs["skiprows"] = skiprows
        if ext in (".csv",):
            kwargs["delimiter"] = params.get("delimiter", ",")
            if params.get("encoding"):
                kwargs["encoding"] = params["encoding"]
            df = pd.read_csv(filename, **kwargs)
        elif ext in (".xlsx", ".xls"):
            df = pd.read_excel(filename, sheet_name=params.get("sheet", 0),
                               engine="openpyxl")
        elif ext in (".json",):
            df = pd.read_json(filename)
        elif ext in (".yaml", ".yml"):
            import yaml
            with open(filename) as f:
                data = yaml.safe_load(f)
            df = pd.DataFrame(data) if isinstance(data, list) else pd.DataFrame([data])
        else:
            return {"success": False, "error": f"Unsupported format: {ext}"}

        max_rows = params.get("max_rows", 0)
        if max_rows > 0 and len(df) > max_rows:
            df = df.head(max_rows)

        result = _from_data(df)
        result["filename"] = filename
        result["dtypes"] = {str(k): str(v) for k, v in df.dtypes.items()}
        result["total_rows"] = len(df)
        return result
    except Exception as e:
        return {"success": False, "error": str(e)}


def inspect_data(params: dict) -> dict:
    """Profile columns: type, nulls, uniques, min, max, mean, std, top freq."""
    try:
        df = _to_data(params)
        if df is None:
            return {"success": False, "error": "Provide headers+rows, data, or filename"}

        profile = []
        for col in df.columns:
            s = df[col]
            info = {"column": str(col), "dtype": str(s.dtype), "count": int(s.count()),
                    "nulls": int(s.isna().sum()), "null_pct": round(float(s.isna().mean()), 4),
                    "uniques": int(s.nunique())}
            if np.issubdtype(s.dtype, np.number):
                info["min"] = float(s.min()) if pd.notna(s.min()) else None
                info["max"] = float(s.max()) if pd.notna(s.max()) else None
                info["mean"] = round(float(s.mean()), 4) if pd.notna(s.mean()) else None
                info["std"] = round(float(s.std()), 4) if pd.notna(s.std()) else None
                info["q25"] = float(s.quantile(0.25)) if pd.notna(s.quantile(0.25)) else None
                info["q50"] = float(s.median()) if pd.notna(s.median()) else None
                info["q75"] = float(s.quantile(0.75)) if pd.notna(s.quantile(0.75)) else None
            if s.dtype == "object" or str(s.dtype) == "category":
                vc = s.value_counts()
                if len(vc) > 0:
                    info["top"] = str(vc.index[0])
                    info["top_freq"] = int(vc.iloc[0])
                    info["top_pct"] = round(float(vc.iloc[0] / len(s.dropna())), 4)
            profile.append(info)

        return {"success": True, "columns": profile, "num_columns": len(profile),
                "total_rows": len(df)}
    except Exception as e:
        return {"success": False, "error": str(e)}


def filter_data(params: dict) -> dict:
    """Filter rows by column conditions. conditions: [{column, op, value}, ...]."""
    try:
        df = _to_data(params)
        if df is None:
            return {"success": False, "error": "Provide headers+rows, data, or filename"}

        conditions = params.get("conditions", [])
        if not conditions:
            return _from_data(df)

        op_map = {
            "eq": lambda s, v: s == v,
            "ne": lambda s, v: s != v,
            "gt": lambda s, v: s > v,
            "ge": lambda s, v: s >= v,
            "lt": lambda s, v: s < v,
            "le": lambda s, v: s <= v,
            "in": lambda s, v: s.isin(v if isinstance(v, list) else [v]),
            "not_in": lambda s, v: ~s.isin(v if isinstance(v, list) else [v]),
            "contains": lambda s, v: s.astype(str).str.contains(str(v), case=False, na=False),
            "between": lambda s, v: s.between(v[0], v[1]) if isinstance(v, (list, tuple)) else (s >= v[0]) & (s <= v[1]),
            "is_null": lambda s, v: s.isna(),
            "not_null": lambda s, v: s.notna(),
        }

        for c in conditions:
            col = c.get("column")
            op = c.get("operator", "eq")
            val = c.get("value")
            if col not in df.columns:
                continue
            fn = op_map.get(op)
            if fn:
                df = df[fn(df[col], val)]

        return _from_data(df)
    except Exception as e:
        return {"success": False, "error": str(e)}


def sort_data(params: dict) -> dict:
    """Sort by columns. sort_by: [{column, ascending}, ...] or column name(s)."""
    try:
        df = _to_data(params)
        if df is None:
            return {"success": False, "error": "Provide headers+rows, data, or filename"}

        by = params.get("sort_by", [])
        if isinstance(by, str):
            by = [by]
        if not by:
            return _from_data(df)

        ascending = params.get("ascending", True)
        if isinstance(ascending, bool):
            ascending = [ascending] * len(by)

        cols = [c for c in by if c in df.columns]
        if not cols:
            return _from_data(df)

        df = df.sort_values(by=cols, ascending=ascending[:len(cols)]).reset_index(drop=True)
        return _from_data(df)
    except Exception as e:
        return {"success": False, "error": str(e)}


def group_data(params: dict) -> dict:
    """Group by columns and aggregate. group_by: [column, ...]; aggregations: [{column, agg, as_name}]."""
    try:
        df = _to_data(params)
        if df is None:
            return {"success": False, "error": "Provide headers+rows, data, or filename"}

        group_cols = params.get("group_by", [])
        if not group_cols:
            return _from_data(df)

        agg_specs = params.get("aggregations", [])
        if not agg_specs:
            agg_specs = [{"column": c, "agg": "count"} for c in df.columns if c not in group_cols]

        agg_map = {}
        for a in agg_specs:
            col = a.get("column")
            fn = a.get("agg", "count")
            name = a.get("as_name", f"{col}_{fn}")
            if col in df.columns:
                agg_map[name] = (col, fn)

        if not agg_map:
            return _from_data(df.groupby(group_cols).size().reset_index(name="count"))

        result = df.groupby(group_cols).agg(**{k: (v[0], v[1]) for k, v in agg_map.items()}).reset_index()
        return _from_data(result)
    except Exception as e:
        return {"success": False, "error": str(e)}


def join_data(params: dict) -> dict:
    """Left/right/inner/outer merge of two datasets on key columns."""
    try:
        left_spec = params.get("left")
        right_spec = params.get("right")
        if not left_spec or not right_spec:
            return {"success": False, "error": "Requires left and right dataset specs"}

        # Accept inline {headers, rows} or {data: filename} references
        def _resolve(spec):
            if isinstance(spec, dict) and ("headers" in spec or "rows" in spec):
                return pd.DataFrame(spec.get("rows", []), columns=spec.get("headers", []))
            if isinstance(spec, dict) and spec.get("data"):
                return _to_data(spec)
            return None

        left = _resolve(left_spec)
        right = _resolve(right_spec)
        if left is None or right is None:
            return {"success": False, "error": "Could not resolve left or right dataset"}

        how = params.get("how", "left")
        on = params.get("on")
        left_on = params.get("left_on")
        right_on = params.get("right_on")

        if on:
            result = left.merge(right, on=on, how=how)
        else:
            result = left.merge(right, left_on=left_on, right_on=right_on, how=how)

        return _from_data(result)
    except Exception as e:
        return {"success": False, "error": str(e)}


def transform_data(params: dict) -> dict:
    """Add/mutate columns via simple expressions or explicit values."""
    try:
        df = _to_data(params)
        if df is None:
            return {"success": False, "error": "Provide headers+rows, data, or filename"}

        mutations = params.get("mutations", [])
        for m in mutations:
            col = m.get("column")
            if not col:
                continue
            expr = m.get("expression")
            value = m.get("value")
            drop = m.get("drop", False)
            if drop and col in df.columns:
                df = df.drop(columns=[col])
                continue
            if expr:
                try:
                    if m.get("engine") == "eval" and col in df.columns:
                        df[col] = df.eval(expr)
                    else:
                        df[col] = df[col].astype(str).str.replace(r"\{\{.*?\}\}", "", regex=True) if "{{" in str(expr) else df.eval(expr)
                except Exception:
                    try:
                        df[col] = expr
                    except Exception:
                        pass
            elif value is not None:
                if isinstance(value, list):
                    df[col] = value[:len(df)] + [None] * (len(df) - len(value))
                else:
                    df[col] = value
            if m.get("dtype"):
                try:
                    df[col] = df[col].astype(m["dtype"])
                except Exception:
                    pass

        rename = params.get("rename", {})
        if rename:
            df = df.rename(columns=rename)

        return _from_data(df)
    except Exception as e:
        return {"success": False, "error": str(e)}


def clean_data(params: dict) -> dict:
    """Handle missing values, normalize dates/numbers, deduplicate."""
    try:
        df = _to_data(params)
        if df is None:
            return {"success": False, "error": "Provide headers+rows, data, or filename"}

        # Handle missing values
        missing = params.get("missing", {})
        strategy = missing.get("strategy", "drop")
        columns = missing.get("columns")
        fill_value = missing.get("fill_value")
        if strategy == "drop":
            subset = columns if columns else None
            df = df.dropna(subset=subset)
        elif strategy == "fill":
            if fill_value is not None:
                cols = columns if columns else df.columns
                for c in cols:
                    if c in df.columns:
                        df[c] = df[c].fillna(fill_value)
        elif strategy == "ffill":
            df = df.fillna(method="ffill")
        elif strategy == "bfill":
            df = df.fillna(method="bfill")
        elif strategy == "interpolate":
            df = df.interpolate()

        # Deduplicate
        if params.get("deduplicate"):
            subset = params.get("dedup_columns")
            keep = params.get("dedup_keep", "first")
            df = df.drop_duplicates(subset=subset, keep=keep)

        # Type normalization
        types = params.get("types", {})
        for col, dtype in types.items():
            if col in df.columns:
                try:
                    df[col] = df[col].astype(dtype)
                except Exception:
                    pass

        # Date parsing
        date_cols = params.get("parse_dates", [])
        for col in date_cols:
            if col in df.columns:
                try:
                    df[col] = pd.to_datetime(df[col], errors="coerce")
                    df[col] = df[col].dt.strftime("%Y-%m-%d")
                except Exception:
                    pass

        return _from_data(df)
    except Exception as e:
        return {"success": False, "error": str(e)}


def pivot_data(params: dict) -> dict:
    """Reshape: pivot (wide) or melt (long)."""
    try:
        df = _to_data(params)
        if df is None:
            return {"success": False, "error": "Provide headers+rows, data, or filename"}

        mode = params.get("mode", "pivot")

        if mode == "pivot":
            index = params.get("index")
            columns = params.get("columns")
            values = params.get("values")
            if not all([index, columns, values]):
                return {"success": False, "error": "pivot mode requires index, columns, values"}
            result = df.pivot(index=index, columns=columns, values=values).reset_index()
            result.columns = [str(c) if not isinstance(c, tuple) else "_".join(str(x) for x in c) for c in result.columns]

        elif mode == "melt":
            id_vars = params.get("id_vars", [])
            value_vars = params.get("value_vars")
            var_name = params.get("var_name", "variable")
            value_name = params.get("value_name", "value")
            result = df.melt(id_vars=id_vars, value_vars=value_vars,
                             var_name=var_name, value_name=value_name)

        elif mode == "pivot_table":
            index = params.get("index")
            columns = params.get("columns")
            values = params.get("values")
            agg = params.get("aggfunc", "mean")
            if not all([index, values]):
                return {"success": False, "error": "pivot_table mode requires index and values"}
            result = df.pivot_table(index=index, columns=columns, values=values,
                                    aggfunc=agg).reset_index()
            result.columns = [str(c) if not isinstance(c, tuple) else "_".join(str(x) for x in c) for c in result.columns]
        else:
            return {"success": False, "error": f"Unknown mode: {mode}"}

        return _from_data(result)
    except Exception as e:
        return {"success": False, "error": str(e)}


def sample_data(params: dict) -> dict:
    """Random/stratified sampling."""
    try:
        df = _to_data(params)
        if df is None:
            return {"success": False, "error": "Provide headers+rows, data, or filename"}

        n = params.get("n", min(100, len(df)))
        frac = params.get("frac")
        random_state = params.get("random_state")

        if frac is not None:
            df = df.sample(frac=frac, random_state=random_state)
        else:
            df = df.sample(n=min(n, len(df)), random_state=random_state)

        return _from_data(df)
    except Exception as e:
        return {"success": False, "error": str(e)}
