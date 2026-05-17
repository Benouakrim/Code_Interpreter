import pandas as pd
import numpy as np
from scipy import stats as scipy_stats


def _to_data(params):
    """Convert {headers, rows, ...} or file path to pandas DataFrame."""
    headers = params.get("headers")
    rows = params.get("rows")
    if headers is not None and rows is not None:
        return pd.DataFrame(rows, columns=headers)
    filename = params.get("data") or params.get("filename")
    if filename:
        ext = filename.rsplit(".", 1)[-1].lower()
        if ext == "csv":
            return pd.read_csv(filename)
        elif ext in ("xlsx", "xls"):
            return pd.read_excel(filename, sheet_name=params.get("sheet", 0))
        elif ext == "json":
            return pd.read_json(filename)
    return None


def _from_data(df):
    return {
        "success": True,
        "headers": df.columns.tolist(),
        "rows": df.values.tolist(),
        "num_rows": len(df),
        "num_cols": len(df.columns),
    }


def describe_data(params: dict) -> dict:
    """Descriptive statistics for numerical columns."""
    try:
        df = _to_data(params)
        if df is None:
            return {"success": False, "error": "Provide headers+rows, data, or filename"}

        columns = params.get("columns")
        if columns:
            df = df[[c for c in columns if c in df.columns]]

        num_df = df.select_dtypes(include=[np.number])
        if num_df.empty:
            return {"success": False, "error": "No numeric columns found"}

        stats_list = []
        for col in num_df.columns:
            s = num_df[col].dropna()
            if len(s) == 0:
                continue
            q25, q50, q75 = s.quantile([0.25, 0.50, 0.75])
            stats_list.append({
                "column": str(col),
                "count": int(len(s)),
                "missing": int(num_df[col].isna().sum()),
                "mean": round(float(s.mean()), 6),
                "std": round(float(s.std()), 6),
                "min": float(s.min()),
                "q25": float(q25),
                "q50": float(q50),
                "q75": float(q75),
                "max": float(s.max()),
                "skew": round(float(s.skew()), 6),
                "kurtosis": round(float(s.kurtosis()), 6),
                "range": float(s.max() - s.min()),
                "iqr": float(q75 - q25),
            })

        return {"success": True, "statistics": stats_list, "num_columns": len(stats_list)}
    except Exception as e:
        return {"success": False, "error": str(e)}


def correlate_data(params: dict) -> dict:
    """Pearson/Spearman/Kendall correlation matrix."""
    try:
        df = _to_data(params)
        if df is None:
            return {"success": False, "error": "Provide headers+rows, data, or filename"}

        method = params.get("method", "pearson")
        columns = params.get("columns")
        if columns:
            df = df[[c for c in columns if c in df.columns]]

        num_df = df.select_dtypes(include=[np.number])
        if num_df.empty:
            return {"success": False, "error": "No numeric columns found"}

        corr = num_df.corr(method=method)
        headers = ["column"] + corr.columns.tolist()
        rows = [[str(idx)] + [round(v, 6) if pd.notna(v) else None for v in row]
                for idx, row in zip(corr.index, corr.values)]

        return {"success": True, "method": method, "headers": headers, "rows": rows,
                "num_rows": len(rows), "num_cols": len(headers)}
    except Exception as e:
        return {"success": False, "error": str(e)}


def audit_data(params: dict) -> dict:
    """Validate data aggregations against expected values.

    Each check in the `checks` list specifies:
      - label: description (appears in report)
      - column: column name to aggregate
      - function: sum|count|nunique|mean|min|max|std
      - expected: expected numeric value
      - tolerance: optional absolute tolerance (default 0 for count/nunique, 0.02 for others)
      - group_by: optional column to group by
      - group_value: optional specific group value to filter to
    """
    try:
        df = _to_data(params)
        if df is None:
            return {"success": False, "error": "Provide headers+rows, data, or filename"}

        checks = params.get("checks", [])
        if not checks:
            return {"success": False, "error": "At least one check required in 'checks' list"}

        fn_map = {
            "sum": lambda s: s.sum(),
            "count": lambda s: s.count(),
            "nunique": lambda s: s.nunique(),
            "mean": lambda s: s.mean(),
            "min": lambda s: s.min(),
            "max": lambda s: s.max(),
            "std": lambda s: s.std(),
        }

        int_fns = {"count", "nunique"}
        results = []
        all_passed = True

        for check in checks:
            label = check.get("label", "Unnamed check")
            column = check.get("column")
            fn_name = check.get("function", "sum")
            expected = check.get("expected")
            tolerance = check.get("tolerance")
            group_by = check.get("group_by")
            group_value = check.get("group_value")

            if not column or column not in df.columns:
                results.append({
                    "label": label, "status": "error",
                    "error": f"Column '{column}' not found",
                })
                all_passed = False
                continue

            agg_fn = fn_map.get(fn_name)
            if agg_fn is None:
                results.append({
                    "label": label, "status": "error",
                    "error": f"Unknown function '{fn_name}'",
                })
                all_passed = False
                continue

            # Determine default tolerance
            if tolerance is None:
                tolerance = 0 if fn_name in int_fns else 0.02

            try:
                s = df[column]
                if group_by and group_value is not None:
                    # Filter to specific group
                    if group_by not in df.columns:
                        results.append({
                            "label": label, "status": "error",
                            "error": f"Group column '{group_by}' not found",
                        })
                        all_passed = False
                        continue
                    mask = df[group_by] == group_value
                    s = s[mask]
                    if len(s) == 0:
                        results.append({
                            "label": label, "status": "error",
                            "error": f"No rows match {group_by}={group_value}",
                        })
                        all_passed = False
                        continue

                # For numeric functions, try coercion
                if fn_name not in int_fns:
                    s = pd.to_numeric(s, errors="coerce")

                # Drop NaN for all functions except count (which counts non-NaN)
                if fn_name != "count":
                    s = s.dropna()

                computed = agg_fn(s)
                if isinstance(computed, (np.integer,)):
                    computed = int(computed)
                elif isinstance(computed, (np.floating,)):
                    computed = float(computed)

                delta = abs(computed - expected) if expected is not None else None
                passed = delta <= tolerance if expected is not None else True

                if not passed:
                    all_passed = False

                result = {
                    "label": label,
                    "status": "passed" if passed else "failed",
                    "computed": computed,
                    "expected": expected,
                    "delta": round(delta, 6) if delta is not None else None,
                    "tolerance": tolerance,
                }
                if not passed:
                    result["note"] = f"Delta {delta:.4f} exceeds tolerance {tolerance}"
                results.append(result)

            except Exception as e:
                results.append({
                    "label": label, "status": "error",
                    "error": str(e),
                })
                all_passed = False

        return {
            "success": True,
            "all_passed": all_passed,
            "total_checks": len(results),
            "passed": sum(1 for r in results if r["status"] == "passed"),
            "failed": sum(1 for r in results if r["status"] == "failed"),
            "errors": sum(1 for r in results if r["status"] == "error"),
            "results": results,
        }
    except Exception as e:
        return {"success": False, "error": str(e)}



def detect_outliers(params: dict) -> dict:
    """Detect outliers using IQR or Z-score method."""
    try:
        df = _to_data(params)
        if df is None:
            return {"success": False, "error": "Provide headers+rows, data, or filename"}

        method = params.get("method", "iqr")
        columns = params.get("columns")
        threshold = params.get("threshold", 1.5 if method == "iqr" else 3)

        if columns:
            df = df[[c for c in columns if c in df.columns]]

        num_df = df.select_dtypes(include=[np.number])
        if num_df.empty:
            return {"success": False, "error": "No numeric columns found"}

        results = []
        for col in num_df.columns:
            s = num_df[col].dropna()
            if len(s) == 0:
                continue
            if method == "iqr":
                q1, q3 = s.quantile([0.25, 0.75])
                iqr = q3 - q1
                lower = q1 - threshold * iqr
                upper = q3 + threshold * iqr
                mask = (s < lower) | (s > upper)
            else:
                z = np.abs(scipy_stats.zscore(s, nan_policy="omit"))
                mask = pd.Series(z > threshold, index=s.index)

            outlier_indices = s[mask].index.tolist()
            outlier_values = s[mask].values.tolist()
            results.append({
                "column": str(col),
                "method": method,
                "threshold": threshold,
                "total": int(len(s)),
                "outlier_count": int(mask.sum()),
                "outlier_pct": round(float(mask.mean()), 4),
                "outliers": [{"row": int(i), "value": float(v)} for i, v in zip(outlier_indices, outlier_values)],
            })

        return {"success": True, "outliers": results, "num_columns": len(results)}
    except Exception as e:
        return {"success": False, "error": str(e)}


def freq_table(params: dict) -> dict:
    """Frequency table / cross-tabulation for categorical columns."""
    try:
        df = _to_data(params)
        if df is None:
            return {"success": False, "error": "Provide headers+rows, data, or filename"}

        column = params.get("column")
        if not column or column not in df.columns:
            return {"success": False, "error": f"Column not found: {column}"}

        normalize = params.get("normalize", False)
        sort_by = params.get("sort_by", "count")

        vc = df[column].value_counts(normalize=normalize)
        if sort_by in ("value", "index"):
            vc = vc.sort_index()

        total = int(vc.sum()) if not normalize else 1.0
        rows = [[str(k), round(float(v), 6), round(float(v / total * 100) if not normalize else v * 100, 4)]
                for k, v in vc.items()]
        headers = [column, "count" if not normalize else "proportion", "pct"]

        # Cross-tabulation
        cross_col = params.get("cross_column")
        if cross_col and cross_col in df.columns:
            ct = pd.crosstab(df[column], df[cross_col], margins=True, margins_name="Total")
            ct_headers = [column] + ct.columns.tolist()
            ct_rows = [[str(idx)] + [int(v) if pd.notna(v) else 0 for v in row]
                       for idx, row in zip(ct.index, ct.values)]
            return {"success": True, "frequency": {"headers": headers, "rows": rows},
                    "cross_tabulation": {"headers": ct_headers, "rows": ct_rows}}

        return {"success": True, "frequency": {"headers": headers, "rows": rows, "total": int(vc.sum())}}
    except Exception as e:
        return {"success": False, "error": str(e)}


def time_series_stats(params: dict) -> dict:
    """Rolling window statistics and time series operations."""
    try:
        df = _to_data(params)
        if df is None:
            return {"success": False, "error": "Provide headers+rows, data, or filename"}

        date_col = params.get("date_column")
        if date_col and date_col in df.columns:
            try:
                df[date_col] = pd.to_datetime(df[date_col])
                df = df.sort_values(date_col).reset_index(drop=True)
            except Exception:
                pass

        value_col = params.get("value_column")
        if not value_col or value_col not in df.columns:
            return {"success": False, "error": f"Value column not found: {value_col}"}

        ops = params.get("operations", {})
        results = {value_col: df[value_col].tolist()}

        window = ops.get("rolling_window")
        if window and isinstance(window, int) and window > 1:
            results["rolling_mean"] = df[value_col].rolling(window).mean().tolist()
            results["rolling_std"] = df[value_col].rolling(window).std().tolist()
            results["rolling_min"] = df[value_col].rolling(window).min().tolist()
            results["rolling_max"] = df[value_col].rolling(window).max().tolist()

        if ops.get("diff"):
            results["diff"] = df[value_col].diff().tolist()
        if ops.get("pct_change"):
            results["pct_change"] = df[value_col].pct_change().tolist()
        if ops.get("cumsum"):
            results["cumsum"] = df[value_col].cumsum().tolist()
        if ops.get("cumprod"):
            results["cumprod"] = df[value_col].cumprod().tolist()

        # Build output rows
        headers = list(results.keys())
        n = len(df)
        rows_out = []
        for i in range(n):
            row = []
            for h in headers:
                val = results[h][i]
                row.append(round(float(val), 6) if isinstance(val, (int, float)) and not pd.isna(val) else (None if pd.isna(val) else val))
            rows_out.append(row)

        return {"success": True, "headers": headers, "rows": rows_out,
                "num_rows": len(rows_out), "num_cols": len(headers)}
    except Exception as e:
        return {"success": False, "error": str(e)}


def validate_formula(params: dict) -> dict:
    """Validate row-wise formulas across columns.

    Each check specifies:
      - label: description of the check
      - expression: pandas expression string (e.g. "`Mt HT AV. Réd` - `Remise  + Réduction` - `Montant HT (€)`")
      - expected: expected result (default 0)
      - tolerance: max allowed absolute deviation (default 0.01)
    """
    try:
        df = _to_data(params)
        if df is None:
            return {"success": False, "error": "Provide headers+rows, data, or filename"}

        checks = params.get("checks", [])
        if not checks:
            return {"success": False, "error": "At least one check required in 'checks' list"}

        results = []
        all_passed = True
        total_rows = len(df)

        for check in checks:
            label = check.get("label", "Unnamed check")
            expr = check.get("expression", "")
            expected = check.get("expected", 0)
            tolerance = check.get("tolerance", 0.01)

            if not expr:
                results.append({"label": label, "status": "error", "error": "No expression provided"})
                all_passed = False
                continue

            try:
                computed = df.eval(expr)
                diff = (computed - expected).abs()
                failed_mask = diff > tolerance
                failed_count = int(failed_mask.sum())

                passed = failed_count == 0
                if not passed:
                    all_passed = False

                fail_rows_scalar = []
                if not passed:
                    fail_indices = diff[failed_mask].nlargest(min(20, failed_count)).index.tolist()
                    for i in fail_indices:
                        row_data = {str(col): df.iloc[i][col] for col in df.columns[:7]}
                        row_data["_computed"] = float(computed.iloc[i]) if hasattr(computed, "iloc") else float(computed)
                        row_data["_expected"] = expected
                        row_data["_delta"] = float(diff.iloc[i])
                        fail_rows_scalar.append(row_data)

                results.append({
                    "label": label,
                    "status": "passed" if passed else "failed",
                    "expression": expr,
                    "expected": expected,
                    "tolerance": tolerance,
                    "total_rows": total_rows,
                    "pass_count": total_rows - failed_count,
                    "fail_count": failed_count,
                    "pass_pct": round(float((total_rows - failed_count) / total_rows * 100), 2),
                    "max_delta": round(float(diff.max()), 6),
                    "sample_failures": fail_rows_scalar,
                })
            except Exception as e:
                results.append({"label": label, "status": "error", "expression": expr, "error": str(e)})
                all_passed = False

        return {
            "success": True,
            "all_passed": all_passed,
            "total_checks": len(results),
            "passed": sum(1 for r in results if r["status"] == "passed"),
            "failed": sum(1 for r in results if r["status"] == "failed"),
            "errors": sum(1 for r in results if r["status"] == "error"),
            "results": results,
        }
    except Exception as e:
        return {"success": False, "error": str(e)}


def check_consistency(params: dict) -> dict:
    """Check if key column(s) have consistent associated values.

    Groups by `key_column` and checks if `check_columns` have
    a single uniform value within each group. Flags groups where
    multiple distinct values exist (taxonomy drift).

    Also accepts `aggregate_columns` to compute per-group stats.
    """
    try:
        df = _to_data(params)
        if df is None:
            return {"success": False, "error": "Provide headers+rows, data, or filename"}

        key = params.get("key_column")
        if not key or key not in df.columns:
            return {"success": False, "error": f"key_column '{key}' not found"}

        check_cols = params.get("check_columns", [])
        if not check_cols:
            return {"success": False, "error": "At least one check_column required"}

        agg_cols = params.get("aggregate_columns", [])

        group = df.groupby(key)
        results_list = []
        total_groups = group.ngroups
        inconsistent_count = 0

        for name, grp in group:
            entry = {key: str(name), "rows": len(grp)}
            group_inconsistent = False
            for col in check_cols:
                if col not in df.columns:
                    continue
                uniq = grp[col].dropna().unique()
                uniq_list = [str(v) for v in uniq]
                entry[f"{col}_count"] = len(uniq_list)
                entry[f"{col}_values"] = uniq_list if len(uniq_list) <= 5 else (uniq_list[:5] + ["..."])
                if len(uniq_list) > 1:
                    group_inconsistent = True
                    entry[f"{col}_inconsistent"] = True
            for col in agg_cols:
                if col in df.columns and pd.api.types.is_numeric_dtype(grp[col]):
                    entry[f"{col}_sum"] = round(float(grp[col].sum()), 4)
                    entry[f"{col}_mean"] = round(float(grp[col].mean()), 4)

            if group_inconsistent:
                inconsistent_count += 1
            results_list.append(entry)

        def _sort_key(e):
            chk_col = check_cols[0]
            return -(e.get(f"{chk_col}_count", 1))
        results_list.sort(key=_sort_key)

        return {
            "success": True,
            "key_column": key,
            "check_columns": check_cols,
            "total_groups": total_groups,
            "inconsistent_groups": inconsistent_count,
            "consistent_groups": total_groups - inconsistent_count,
            "inconsistency_pct": round(inconsistent_count / total_groups * 100, 2) if total_groups else 0,
            "results": results_list,
        }
    except Exception as e:
        return {"success": False, "error": str(e)}


def scan_anomalies(params: dict) -> dict:
    """Automated anomaly scan across all columns.

    Detects:
      - zero_values: columns with zero values
      - negative_values: columns with negative values
      - null_values: columns with high null rates
      - high_discounts: percentage columns with values > threshold
      - free_items: rows where numeric columns are 0
      - extreme_outliers: Z-score > threshold on numeric columns
    """
    try:
        df = _to_data(params)
        if df is None:
            return {"success": False, "error": "Provide headers+rows, data, or filename"}

        zero_threshold = params.get("zero_threshold", 0.001)
        null_threshold = params.get("null_threshold", 0.05)
        outlier_threshold = params.get("outlier_threshold", 3.0)
        discount_threshold = params.get("discount_threshold", 50)

        anomalies = {}

        zero_cols = []
        for col in df.columns:
            if pd.api.types.is_numeric_dtype(df[col]):
                count = int((df[col].abs() < zero_threshold).sum())
                if count > 0:
                    zero_cols.append({"column": str(col), "zero_count": count, "zero_pct": round(count / len(df) * 100, 2)})
        if zero_cols:
            anomalies["zero_values"] = zero_cols

        neg_cols = []
        for col in df.columns:
            if pd.api.types.is_numeric_dtype(df[col]):
                count = int((df[col] < 0).sum())
                if count > 0:
                    neg_cols.append({"column": str(col), "neg_count": count, "neg_pct": round(count / len(df) * 100, 2)})
        if neg_cols:
            anomalies["negative_values"] = neg_cols

        null_cols = []
        for col in df.columns:
            nulls = int(df[col].isna().sum())
            pct = nulls / len(df) if len(df) else 0
            if pct > null_threshold:
                null_cols.append({"column": str(col), "null_count": nulls, "null_pct": round(pct, 4)})
        if null_cols:
            anomalies["high_null_rates"] = null_cols

        pct_cols = [c for c in df.columns if any(kw in str(c).lower() for kw in ("%", "remise", "réduction", "discount", "eco", "pct"))]
        high_disc = []
        for col in pct_cols:
            if pd.api.types.is_numeric_dtype(df[col]):
                count = int((df[col] > discount_threshold).sum())
                if count > 0:
                    high_disc.append({"column": str(col), "over_threshold": count, "threshold": discount_threshold})
        if high_disc:
            anomalies["high_discounts_or_rates"] = high_disc

        mon_cols = [c for c in df.columns if any(kw in str(c).lower() for kw in ("montant", "prix", "total", "ht", "pu", "price", "amount", "euro", "€"))]
        free_items = []
        for col in mon_cols:
            if pd.api.types.is_numeric_dtype(df[col]):
                free = df[df[col] == 0]
                if len(free) > 0:
                    free_items.append({"column": str(col), "free_count": len(free), "free_pct": round(len(free) / len(df) * 100, 2)})
        if free_items:
            anomalies["free_zero_value_items"] = free_items

        outlier_cols = []
        for col in df.select_dtypes(include=[np.number]).columns:
            s = df[col].dropna()
            if len(s) > 3:
                z = np.abs((s - s.mean()) / s.std())
                count = int((z > outlier_threshold).sum())
                if count > 0:
                    outlier_cols.append({
                        "column": str(col), "outlier_count": count, "outlier_pct": round(count / len(s) * 100, 2),
                        "threshold_z": outlier_threshold,
                        "min_val": float(s.min()), "max_val": float(s.max()),
                    })
        if outlier_cols:
            anomalies["extreme_outliers_zscore"] = outlier_cols

        total_anomalies = sum(len(v) for v in anomalies.values()) if anomalies else 0

        return {
            "success": True,
            "total_anomaly_types": len(anomalies),
            "total_anomalies": total_anomalies,
            "anomalies": anomalies,
        }
    except Exception as e:
        return {"success": False, "error": str(e)}


def cross_validate(params: dict) -> dict:
    """Compare two datasets across a common key column.

    Takes a 'source' dataset (raw data) and a 'target' dataset (summary/reference),
    groups source by key_column with aggregations, then joins to target
    and compares value differences.

    cross_checks: list of {source_column, target_column, function, tolerance, label}
    """
    try:
        source_params = params.get("source")
        target_params = params.get("target")
        if not source_params or not target_params:
            return {"success": False, "error": "Both 'source' and 'target' dataset specs required"}

        def _resolve(spec):
            h = spec.get("headers")
            r = spec.get("rows")
            if h and r:
                return pd.DataFrame(r, columns=h)
            fn = spec.get("data")
            if fn:
                ext = str(fn).rsplit(".", 1)[-1].lower()
                if ext == "csv":
                    return pd.read_csv(fn)
                elif ext in ("xlsx", "xls"):
                    return pd.read_excel(fn, sheet_name=spec.get("sheet", 0))
                elif ext == "json":
                    return pd.read_json(fn)
            return None

        source_df = _resolve(source_params)
        target_df = _resolve(target_params)
        if source_df is None or target_df is None:
            return {"success": False, "error": "Could not resolve source or target dataset"}

        key = params.get("key_column")
        if not key or key not in source_df.columns or key not in target_df.columns:
            return {"success": False, "error": f"key_column '{key}' must exist in both datasets"}

        cross_checks = params.get("cross_checks", [])
        if not cross_checks:
            return {"success": False, "error": "At least one cross_check required"}

        results_list = []
        all_passed = True

        for check in cross_checks:
            label = check.get("label", "Unnamed check")
            src_col = check.get("source_column")
            tgt_col = check.get("target_column")
            fn_name = check.get("function", "sum")
            expected = check.get("expected")
            tolerance = check.get("tolerance", 0.02)

            if not src_col or src_col not in source_df.columns:
                results_list.append({"label": label, "status": "error", "error": f"source_column '{src_col}' not found"})
                all_passed = False
                continue

            fn_map = {"sum": "sum", "mean": "mean", "count": "count", "nunique": "nunique", "min": "min", "max": "max", "std": "std"}
            agg_fn = fn_map.get(fn_name)
            if not agg_fn:
                results_list.append({"label": label, "status": "error", "error": f"Unknown function '{fn_name}'"})
                all_passed = False
                continue

            try:
                src_agg = source_df.groupby(key)[src_col].agg(agg_fn).reset_index()
                src_agg.columns = [key, "_src_val"]

                merged = pd.merge(target_df, src_agg, on=key, how="left")

                if tgt_col and tgt_col in merged.columns:
                    match_mask = merged[tgt_col].notna() & merged["_src_val"].notna()
                    merged["_diff"] = 0.0
                    merged.loc[match_mask, "_diff"] = (merged.loc[match_mask, tgt_col] - merged.loc[match_mask, "_src_val"]).abs()

                    max_diff = float(merged["_diff"].max()) if len(merged) > 0 else 0
                    fail_count = int((merged["_diff"] > tolerance).sum()) if len(merged) > 0 else 0
                    passed = fail_count == 0
                    if not passed:
                        all_passed = False

                    fail_samples = []
                    if not passed:
                        bad = merged[merged["_diff"] > tolerance].head(10)
                        for _, row in bad.iterrows():
                            fail_samples.append({
                                str(key): str(row[key]),
                                f"source_{src_col}": float(row["_src_val"]) if pd.notna(row["_src_val"]) else None,
                                f"target_{tgt_col}": float(row[tgt_col]) if pd.notna(row[tgt_col]) else None,
                                "delta": float(row["_diff"]),
                            })

                    results_list.append({
                        "label": label,
                        "status": "passed" if passed else "failed",
                        "function": fn_name,
                        "key_column": key,
                        "source_column": src_col,
                        "target_column": tgt_col,
                        "total_keys": int(merged[key].nunique()),
                        "matched_keys": int(match_mask.sum()),
                        "fail_count": fail_count,
                        "max_delta": round(max_diff, 6),
                        "tolerance": tolerance,
                        "sample_failures": fail_samples,
                    })
                else:
                    results_list.append({"label": label, "status": "error", "error": f"target_column '{tgt_col}' not found"})
                    all_passed = False

            except Exception as e:
                results_list.append({"label": label, "status": "error", "error": str(e)})
                all_passed = False

        return {
            "success": True,
            "all_passed": all_passed,
            "total_checks": len(results_list),
            "passed": sum(1 for r in results_list if r["status"] == "passed"),
            "failed": sum(1 for r in results_list if r["status"] == "failed"),
            "errors": sum(1 for r in results_list if r["status"] == "error"),
            "results": results_list,
        }
    except Exception as e:
        return {"success": False, "error": str(e)}
