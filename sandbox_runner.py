#!/usr/bin/env python3
"""
generation_engine.py — A plan-based file generation engine for AI agents.

Usage:
    python engine.py --plan plan.json --output-dir outputs
    python engine.py --list-tools
    python engine.py --plan plan.json --validate-only
"""
import argparse
import sys
import os
import json
import subprocess
import re
import time
import copy
import shutil
import hashlib
import math
from pathlib import Path
from datetime import datetime
import importlib.metadata
import importlib.util
import concurrent.futures

from gen_tools.tool_registry import TOOL_REGISTRY, BUILTIN_TOOLS, TOOL_SCHEMAS, BUILTIN_SCHEMAS, TOOL_CATEGORIES
from gen_tools.template_tool import SimpleTemplate

_ACTION_CACHE = {}


def is_package_installed(package_name: str) -> bool:
    return importlib.util.find_spec(package_name) is not None


def install_package(package_name: str) -> bool:
    print(f"  > Installing {package_name}...")
    try:
        subprocess.run([sys.executable, "-m", "pip", "install", package_name], capture_output=True, text=True, check=True)
        print(f"  > Installed {package_name}.")
        return True
    except subprocess.CalledProcessError as e:
        print(f"  > Failed to install {package_name}: {e.stderr}")
        return False


def check_and_install_dependencies(plan: dict, install: bool = True) -> tuple[bool, list]:
    def _all_tools(actions):
        tools = set()
        for a in actions:
            if a.get("parallel"):
                for sa in a["parallel"]:
                    if sa.get("tool"): tools.add(sa["tool"])
            else:
                if a.get("tool"): tools.add(a["tool"])
            for eh in a.get("on_error", []):
                if eh.get("tool"): tools.add(eh["tool"])
        return tools

    needed = set()
    for tn in _all_tools(plan.get("actions", [])):
        pkg = TOOL_REGISTRY.get(tn, {}).get("package")
        if pkg: needed.add(pkg)
    if not needed:
        return True, ["No external dependencies required."]

    if install: print("Checking dependencies...")
    installed = {d.metadata['name'].lower() for d in importlib.metadata.distributions()}
    missing = needed - installed
    report = []
    ok = True
    for p in sorted(needed):
        if p in installed: report.append(f"Dependency '{p}' is installed.")
        elif not install: report.append(f"Dependency '{p}' is MISSING."); ok = False
    if missing and install:
        for p in missing:
            try: subprocess.check_call([sys.executable, "-m", "pip", "install", p]); report.append(f"Installed '{p}'.")
            except: report.append(f"FAILED '{p}'."); ok = False
    if not missing and not install and ok: report.append("All dependencies satisfied.")
    return ok, report


def snapshot_dir(directory: str) -> dict:
    snap = {}
    for f in Path(directory).rglob("*") if Path(directory).exists() else []:
        if f.is_file():
            try:
                s = f.stat(); snap[str(f.resolve())] = (s.st_mtime, s.st_size)
            except OSError: pass
    return snap


def diff_snapshots(before: dict, after: dict) -> list:
    r = []
    for path, (mtime, size) in after.items():
        if path not in before or before[path][0] != mtime:
            r.append({"path": path, "filename": Path(path).name, "extension": Path(path).suffix.lower(), "size_bytes": size, "size_human": _human_size(size)})
    return r


def _human_size(n: int) -> str:
    for u in ("B", "KB", "MB", "GB"):
        if n < 1024: return f"{n:.1f} {u}"
        n /= 1024
    return f"{n:.1f} TB"


def _get_value_by_path(data, path: str):
    for part in path.strip().split("."):
        if isinstance(data, dict): data = data.get(part)
        elif isinstance(data, (list, tuple)):
            try: data = data[int(part)]
            except: return None
        else: return None
        if data is None: return None
    return data


def _estimate_tokens(text: str) -> int:
    return max(1, len(text) // 4)


def _truncate_value(value, max_len: int = 2000):
    if isinstance(value, str) and len(value) > max_len:
        return value[:max_len] + f"\n... [{len(value)} chars total]", True
    if isinstance(value, list) and len(value) > 50:
        return value[:50] + [f"... [{len(value)} items]"], True
    return value, False


def _summarize_result(result: dict, max_len: int = 800) -> dict:
    r = copy.deepcopy(result)
    for key in ("content", "content_text", "data"):
        if key in r and isinstance(r[key], str) and len(r[key]) > max_len:
            r[key] = r[key][:max_len] + f"\n... [truncated {len(r[key])} chars]"
            r["_summary"] = True
    if "paragraphs" in r and isinstance(r["paragraphs"], list):
        r["paragraphs"] = f"[{len(r['paragraphs'])} paragraphs]"
    if "pages" in r and isinstance(r["pages"], list):
        r["pages"] = f"[{len(r['pages'])} pages]"
    if "slides" in r and isinstance(r["slides"], list):
        r["slides"] = f"[{len(r['slides'])} slides]"
    if "entries" in r and isinstance(r["entries"], list):
        r["entries"] = f"[{len(r['entries'])} entries]"
    return r


def resolve_placeholders(data, context):
    if isinstance(data, str):
        def _resolve_ref(m):
            val = _get_value_by_path(context.get(m.group(1), {}), m.group(2))
            if val is None: return m.group(0)
            if isinstance(val, bool): return "true" if val else "false"
            return str(val)
        result = re.sub(r"\{actions\.(\w+)\.([\w.]+)\}", _resolve_ref, data)
        if "{{" not in result:
            try: result = result.format(**{k: v for k, v in os.environ.items() if not k.startswith("(")})
            except KeyError: pass
        return result
    elif isinstance(data, dict): return {k: resolve_placeholders(v, context) for k, v in data.items()}
    elif isinstance(data, list): return [resolve_placeholders(item, context) for item in data]
    return data


def _apply_filters(value, filter_expr):
    if not filter_expr: return value
    for p in filter_expr.split("|"):
        p = p.strip()
        if p == "upper": value = str(value).upper()
        elif p == "lower": value = str(value).lower()
        elif p == "title": value = str(value).title()
        elif p == "strip": value = str(value).strip()
        elif p.startswith("truncate("):
            m = re.match(r"truncate\((\d+)\)", p)
            if m:
                n = int(m.group(1)); s = str(value)
                value = s[:n] + ("..." if len(s) > n else "")
    return value


def resolve_templates(data, context):
    if isinstance(data, str) and "{{" in data:
        merged = {**context, "__vars__": context.get("__vars__", {}), "env": dict(os.environ)}
        def _safe_resolve(m):
            expr = m.group(1).strip()
            parts = expr.split("|")
            v = _get_value_by_path(merged, parts[0].strip())
            if v is not None:
                return str(_apply_filters(v, "|".join(parts[1:]) if len(parts) > 1 else ""))
            return m.group(0)
        return re.sub(r"\{\{(.+?)\}\}", _safe_resolve, data)
    elif isinstance(data, dict): return {k: resolve_templates(v, context) for k, v in data.items()}
    elif isinstance(data, list): return [resolve_templates(item, context) for item in data]
    return data


def _evaluate_condition(condition: str, context: dict) -> bool:
    resolved = resolve_placeholders(condition, context).strip()
    if resolved.lower() in ("true", "yes", "1"): return True
    if resolved.lower() in ("false", "no", "0", ""): return False
    m = re.match(r"^(.+?)\s*(==|!=|>=|<=|>|<|in|not in|contains)\s*(.+)$", resolved)
    if m:
        left, op, right = m.groups()
        left, right = left.strip().strip("\"'"), right.strip().strip("\"'")
        try: lc, rc = float(left), float(right)
        except ValueError: lc, rc = left.lower(), right.lower()
        ops = {"==": lambda a, b: a == b, "!=": lambda a, b: a != b, ">": lambda a, b: a > b, "<": lambda a, b: a < b, ">=": lambda a, b: a >= b, "<=": lambda a, b: a <= b, "in": lambda a, b: a in str(b), "not in": lambda a, b: a not in str(b), "contains": lambda a, b: str(b) in str(a)}
        if op in ops: return ops[op](lc, rc)
    return bool(resolved) and resolved.lower() not in ("false", "no", "0", "")


_TYPE_MAP = {"string": str, "integer": int, "number": (int, float), "boolean": bool, "array": (list, tuple), "object": dict}


def _validate_params(tool_name: str, params: dict) -> list:
    schema = TOOL_SCHEMAS.get(tool_name) or BUILTIN_SCHEMAS.get(tool_name)
    if not schema: return []
    errors = []
    for key, spec in schema.items():
        required = spec.get("required", False)
        if required and key not in params:
            errors.append(f"'{tool_name}': missing required '{key}' ({spec.get('desc', '')})")
            continue
        if key in params and params[key] is not None:
            expected_types = spec.get("type", [])
            if isinstance(expected_types, str): expected_types = [expected_types]
            val = params[key]
            ok = False
            for et in expected_types:
                py_type = _TYPE_MAP.get(et)
                if py_type is None: ok = True; break
                if isinstance(val, py_type): ok = True; break
                if et == "integer" and isinstance(val, bool): pass  # bool is subclass of int
                elif et == "integer" and isinstance(val, (int, float)) and val == int(val): ok = True; break
            if not ok:
                errors.append(f"'{tool_name}.{key}': expected {expected_types}, got {type(val).__name__} (value: {repr(val)[:100]})")
    return errors


def _hash_action(tool_name: str, params: dict, context_keys: set) -> str:
    raw = json.dumps({"tool": tool_name, "params": params, "ctx_keys": sorted(context_keys)}, sort_keys=True, default=str)
    return hashlib.md5(raw.encode()).hexdigest()[:16]


def _execute_single_action(tool_name: str, params: dict, context: dict) -> dict:
    if tool_name in BUILTIN_TOOLS: return BUILTIN_TOOLS[tool_name]["function"](params, context)
    if tool_name in TOOL_REGISTRY: return TOOL_REGISTRY[tool_name]["function"](params)
    return {"success": False, "error": f"Tool '{tool_name}' not recognized."}


def _build_dep_graph(actions: list) -> dict:
    deps = {}
    for a in actions:
        aid = a.get("id")
        deps[aid] = set()
        text = json.dumps(a.get("params", {})) + str(a.get("when", "")) + str(a.get("unless", ""))
        for ref in re.findall(r"\{actions\.(\w+)\.", text):
            if ref != aid: deps[aid].add(ref)
    return deps


def _group_by_levels(actions: list) -> list:
    deps = _build_dep_graph(actions)
    id_map = {a.get("id"): a for a in actions if a.get("id")}
    levels, executed = [], set()
    remaining = {a.get("id") for a in actions if a.get("id")}
    while remaining:
        level = [a for a in actions if a.get("id") in remaining and deps.get(a["id"], set()).issubset(executed)]
        if not level:
            level = [a for a in actions if a.get("id") in remaining]
            if not level: break
        for a in level:
            remaining.discard(a["id"])
            executed.add(a["id"])
        levels.append(level)
    return levels


def _run_action(action: dict, context: dict, dry_run: bool = False, use_cache: bool = False) -> dict:
    tool_name = action.get("tool")
    action_id = action.get("id")
    params = action.get("params", {})
    rc = action.get("retry", {})
    max_attempts = rc.get("max_attempts", 1) if rc else 1
    delay = rc.get("delay_seconds", 1) if rc else 1
    backoff = rc.get("backoff_multiplier", 1) if rc else 1
    continue_on_error = action.get("continue_on_error", False)
    when, unless = action.get("when"), action.get("unless")
    parallel_actions = action.get("parallel")
    error_handlers = action.get("on_error", [])
    timeout_secs = action.get("timeout")

    if parallel_actions: return _run_parallel_actions(parallel_actions, context, dry_run, action_id)
    if when is not None and not _evaluate_condition(when, context):
        return {"action": tool_name, "id": action_id, "success": True, "skipped": True, "reason": f"'when' false: {when}"}
    if unless is not None and _evaluate_condition(unless, context):
        return {"action": tool_name, "id": action_id, "success": True, "skipped": True, "reason": f"'unless' true: {unless}"}

    resolved_params = resolve_placeholders(copy.deepcopy(params), context)
    resolved_params = resolve_templates(resolved_params, context)

    val_errors = _validate_params(tool_name, resolved_params)
    if val_errors:
        err = "; ".join(val_errors)
        r = {"action": tool_name, "id": action_id, "success": False, "error": f"Validation: {err}"}
        if error_handlers: _run_error_handlers(error_handlers, r, context)
        return r

    cache_key = _hash_action(tool_name, resolved_params, set(context.keys())) if use_cache else None
    if cache_key and cache_key in _ACTION_CACHE:
        cached = copy.deepcopy(_ACTION_CACHE[cache_key])
        print(f"  > [CACHED] {tool_name}")
        if action_id: context[action_id] = cached
        return {"action": tool_name, "id": action_id, "cached": True, **cached}

    for attempt in range(max_attempts):
        if attempt > 0:
            wait = delay * (backoff ** attempt)
            print(f"  > Retry {attempt + 1}/{max_attempts} (wait {wait:.1f}s)...")
            time.sleep(wait)
        try:
            if timeout_secs:
                with concurrent.futures.ThreadPoolExecutor(max_workers=1) as ex:
                    f = ex.submit(_execute_single_action, tool_name, resolved_params, context)
                    result = f.result(timeout=timeout_secs)
            else:
                result = _execute_single_action(tool_name, resolved_params, context)
            if action_id: context[action_id] = result
            rec = {"action": tool_name, "id": action_id, **result}
            if result.get("success"):
                if cache_key: _ACTION_CACHE[cache_key] = result
                return rec
            if attempt < max_attempts - 1: continue
            if continue_on_error:
                rec["continue_on_error"] = True
                if error_handlers: _run_error_handlers(error_handlers, rec, context)
                return rec
            if error_handlers: _run_error_handlers(error_handlers, rec, context)
            return rec
        except concurrent.futures.TimeoutError:
            err = f"Timed out after {timeout_secs}s"
            print(f"  > {err}")
            rec = {"action": tool_name, "id": action_id, "success": False, "error": err}
            if attempt < max_attempts - 1: continue
            if error_handlers: _run_error_handlers(error_handlers, rec, context)
            return rec
        except Exception as e:
            err = f"Critical error: {e}"
            print(f"  > {err}")
            if attempt < max_attempts - 1: continue
            rec = {"action": tool_name, "id": action_id, "success": False, "error": err}
            if continue_on_error:
                rec["continue_on_error"] = True
                if error_handlers: _run_error_handlers(error_handlers, rec, context)
                return rec
            if error_handlers: _run_error_handlers(error_handlers, rec, context)
            return rec
    return {"action": tool_name, "id": action_id, "success": False, "error": "All retries exhausted."}


def _run_error_handlers(handlers: list, failure: dict, context: dict):
    print(f"  > Running {len(handlers)} error handler(s)...")
    context["__last_error__"] = failure
    for h in handlers:
        try:
            p = copy.deepcopy(h.get("params", {}))
            p = resolve_placeholders(p, context)
            p = resolve_templates(p, context)
            _execute_single_action(h["tool"], p, context)
        except Exception as e: print(f"  > Error handler failed: {e}")


def _run_parallel_actions(actions: list, context: dict, dry_run: bool = False, parent_id: str = None) -> dict:
    results, ok = [], True
    with concurrent.futures.ThreadPoolExecutor(max_workers=len(actions)) as ex:
        fs = {ex.submit(_run_action, copy.deepcopy(a), context, dry_run): a for a in actions}
        for f in concurrent.futures.as_completed(fs):
            try: r = f.result(); results.append(r); ok = ok and r.get("success", False)
            except Exception as e: results.append({"action": fs[f].get("tool"), "id": fs[f].get("id"), "success": False, "error": str(e)}); ok = False
    return {"success": ok, "parallel": True, "parent_id": parent_id, "action_results": results}


def _process_report(result: dict, cfg: dict) -> dict:
    if not cfg: return result
    exclude, truncate_len = cfg.get("exclude", []), cfg.get("truncate_at", 0)
    summary = cfg.get("summary", False)
    res = copy.deepcopy(result)
    for ar in res.get("action_results", []):
        for k in list(ar.keys()):
            if k in exclude: del ar[k]
        if truncate_len > 0:
            for k in list(ar.keys()): ar[k], _ = _truncate_value(ar[k], truncate_len)
        if summary: ar = _summarize_result(ar)
    for gf in res.get("generated_files", []):
        for k in list(gf.keys()):
            if k in exclude: del gf[k]
    return res


def _compact_json(obj) -> str:
    return json.dumps(obj, indent=None, separators=(",", ":"))


def _ensure_action_ids(actions: list):
    c = 0
    for a in actions:
        if not a.get("id"): c += 1; a["id"] = f"a{c}"
        if a.get("parallel"):
            for sa in a["parallel"]:
                if not sa.get("id"): c += 1; sa["id"] = f"a{c}"
        for eh in a.get("on_error", []):
            if not eh.get("id"): c += 1; eh["id"] = f"eh{c}"


def _load_plan(path: str, visited: set = None) -> dict:
    if visited is None: visited = set()
    abspath = str(Path(path).resolve())
    if abspath in visited: raise ValueError(f"Circular plan inclusion: {path}")
    visited.add(abspath)
    with open(path, "r", encoding="utf-8") as f: plan = json.load(f)
    if "include" in plan:
        base = Path(path).parent
        included = plan.pop("include", [])
        if isinstance(included, str): included = [included]
        for inc in included:
            inc_path = base / inc
            sub = _load_plan(str(inc_path), visited)
            plan.setdefault("actions", []).extend(sub.get("actions", []))
            plan.setdefault("env", {}).update(sub.get("env", {}))
    return plan


def execute_plan(plan: dict, output_dir: str, dry_run: bool = False) -> dict:
    start_time = datetime.now()
    actions = plan.get("actions", [])
    _ensure_action_ids(actions)
    report_cfg = plan.get("report", {})
    auto_parallel = plan.get("auto_parallel", True)
    use_cache = plan.get("cache", False)

    va_errors = []
    for i, a in enumerate(actions):
        if a.get("parallel"):
            for sa in a["parallel"]:
                tn = sa.get("tool")
                if tn and tn not in TOOL_REGISTRY and tn not in BUILTIN_TOOLS: va_errors.append(f"Action {i+1} (parallel): '{tn}' not recognized.")
        else:
            tn = a.get("tool")
            if tn and tn not in TOOL_REGISTRY and tn not in BUILTIN_TOOLS: va_errors.append(f"Action {i+1}: '{tn}' not recognized.")
        for eh in a.get("on_error", []):
            tn = eh.get("tool")
            if tn and tn not in TOOL_REGISTRY and tn not in BUILTIN_TOOLS: va_errors.append(f"Action {i+1} (on_error): '{tn}' not recognized.")

    deps_ok, dep_rep = check_and_install_dependencies(plan, install=not dry_run)
    if not deps_ok: va_errors.extend(dep_rep)

    if dry_run:
        return _process_report({"plan_success": not va_errors, "dry_run": True, "start_time": start_time.isoformat(), "duration_seconds": (datetime.now() - start_time).total_seconds(), "validation_errors": va_errors, "dependencies": dep_rep}, report_cfg)
    if va_errors:
        return _process_report({"plan_success": False, "start_time": start_time.isoformat(), "duration_seconds": (datetime.now() - start_time).total_seconds(), "error": "Validation failed.", "validation_errors": va_errors}, report_cfg)

    base = Path(output_dir).resolve()
    run_dir = base / start_time.strftime("%Y-%m-%d") / start_time.strftime("%H-%M-%S")
    run_dir.mkdir(parents=True, exist_ok=True)
    orig_cwd = os.getcwd()
    os.chdir(run_dir)
    orig_env = os.environ.copy()
    os.environ.update(plan.get("env", {}))

    obs_log, err_log = [], []

    try:
        before = snapshot_dir(str(base))
        results, plan_ok = [], True
        ctx = {}

        if auto_parallel:
            levels = _group_by_levels(actions)
        else:
            levels = [[a] for a in actions]

        for li, level in enumerate(levels):
            if len(level) > 1:
                print(f"Executing batch {li+1}: {len(level)} parallel actions...")
                result_map = {}
                with concurrent.futures.ThreadPoolExecutor(max_workers=len(level)) as ex:
                    fs = {ex.submit(_run_action, copy.deepcopy(a), ctx, dry_run, use_cache): a for a in level}
                    for f in concurrent.futures.as_completed(fs):
                        a = fs[f]; lbl = a.get("tool", "?")
                        try:
                            r = f.result()
                            result_map[a.get("id")] = r
                            if not r.get("success"): plan_ok = False; err_log.append({"action": lbl, "id": a.get("id"), "error": r.get("error", "?")})
                        except Exception as e:
                            result_map[a.get("id")] = {"action": lbl, "id": a.get("id"), "success": False, "error": str(e)}
                            plan_ok = False
                for a in level:
                    r = result_map.get(a.get("id"), {"action": a.get("tool"), "id": a.get("id"), "success": False, "error": "No result"})
                    results.append(r)
                    obs_log.append({"action": a.get("tool"), "id": a.get("id"), "duration_seconds": 0, "success": r.get("success"), "skipped": r.get("skipped", False), "tokens_in": _estimate_tokens(json.dumps(a.get("params", {}))), "tokens_out": _estimate_tokens(json.dumps(r))})
            else:
                a = level[0]; lbl = a.get("tool", "?")
                print(f"Executing action: {lbl}..." if not lbl.startswith("a") else f"Executing action {actions.index(a)+1}: {lbl}...")
                t0 = time.time()
                r = _run_action(a, ctx, dry_run, use_cache)
                td = time.time() - t0
                results.append(r)
                obs_log.append({"action": a.get("tool"), "id": a.get("id"), "duration_seconds": round(td, 3), "success": r.get("success"), "skipped": r.get("skipped", False), "tokens_in": _estimate_tokens(json.dumps(a.get("params", {}))) if not r.get("skipped") else 0, "tokens_out": _estimate_tokens(json.dumps(r)) if not r.get("skipped") else 0})
                if not r.get("success"):
                    plan_ok = False; err_log.append({"action": a.get("tool"), "id": a.get("id"), "error": r.get("error", "?")})
                    print(f"  > Failed: {r.get('error', '?')}")
                    if not a.get("continue_on_error"): break

        after = snapshot_dir(str(base))
        new_files = diff_snapshots(before, after)
        if not plan_ok and plan.get("rollback_on_failure", True):
            print("  > Rolling back...")
            for nf in new_files:
                try: Path(nf["path"]).unlink(missing_ok=True); print(f"  > Removed: {nf['filename']}")
                except Exception as e: print(f"  > Could not remove: {e}")

        res = {"plan_success": plan_ok, "dry_run": False, "start_time": start_time.isoformat(), "end_time": datetime.now().isoformat(), "duration_seconds": (datetime.now() - start_time).total_seconds(), "output_dir": str(run_dir), "action_results": results, "generated_files": new_files if plan_ok else [], "observability": obs_log, "total_tokens_in": sum(o.get("tokens_in", 0) for o in obs_log), "total_tokens_out": sum(o.get("tokens_out", 0) for o in obs_log)}
        if err_log: res["errors"] = err_log
        return _process_report(res, report_cfg)
    finally:
        os.chdir(orig_cwd)
        os.environ.clear(); os.environ.update(orig_env)


def _list_tools():
    print(f"\n{'='*60}")
    print(f"  Code Interpreter — {len(TOOL_REGISTRY)} Tools + {len(BUILTIN_TOOLS)} Builtins")
    print(f"{'='*60}")
    for cat, tools in TOOL_CATEGORIES.items():
        print(f"\n  [{cat}]")
        for t in tools:
            schema = TOOL_SCHEMAS.get(t) or BUILTIN_SCHEMAS.get(t)
            required = [k for k, v in (schema or {}).items() if v.get("required")]
            descs = {k: v.get("desc", "") for k, v in (schema or {}).items() if k in required}
            req_str = ", ".join(f"{k}" for k in required[:5])
            if len(required) > 5: req_str += "..."
            print(f"    {t:30s}  req: [{req_str}]")
    print()


def main():
    parser = argparse.ArgumentParser(description="Plan-based file generation engine for AI agents.", formatter_class=argparse.RawDescriptionHelpFormatter, epilog="Examples:\n  python engine.py --plan plan.json\n  python engine.py --list-tools\n  python engine.py --plan plan.json --compact --validate-only")
    parser.add_argument("--plan", help="Path to JSON plan file.")
    parser.add_argument("--output-dir", default=None, help="Output root directory.")
    parser.add_argument("--dry-run", action="store_true", help="Validate plan without executing.")
    parser.add_argument("--validate-only", action="store_true", help="Validate plan only (lightweight).")
    parser.add_argument("--compact", action="store_true", help="Compact JSON output.")
    parser.add_argument("--list-tools", action="store_true", help="List all available tools and exit.")
    parser.add_argument("--clear-cache", action="store_true", help="Clear action result cache.")
    args = parser.parse_args()

    if args.clear_cache:
        _ACTION_CACHE.clear()
        print("Cache cleared.")
        return

    if args.list_tools:
        _list_tools()
        return

    if not args.plan:
        parser.print_help()
        sys.exit(1)

    config = {}
    cp = Path(".gen_engine.json")
    if cp.exists():
        with open(cp, "r", encoding="utf-8") as f: config = json.load(f)

    out_dir = args.output_dir or config.get("default_output_dir", "outputs")

    try:
        plan = _load_plan(args.plan)
    except (FileNotFoundError, json.JSONDecodeError, ValueError) as e:
        print(f"Error loading plan: {e}"); sys.exit(1)

    result = execute_plan(plan, out_dir, args.dry_run or args.validate_only)

    print("\n--- Execution Report ---")
    if args.compact: print(_compact_json(result))
    else: print(json.dumps(result, indent=2, default=str))
    print("----------------------\n")

    sys.exit(0 if result.get("plan_success") else 1)


if __name__ == "__main__":
    main()
