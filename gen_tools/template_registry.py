import os, json, copy, re
from pathlib import Path

_TEMPLATES_DIR = Path(__file__).parent / "templates"
_TEMPLATE_CACHE = {}
_COMPILED_DIR = None


def set_compiled_dir(path: str):
    global _COMPILED_DIR
    _COMPILED_DIR = Path(path) if path else None


def _ensure_compiled_dir():
    d = _COMPILED_DIR or Path.cwd() / ".templates"
    d.mkdir(parents=True, exist_ok=True)
    return d


def _load_builtin_templates(refresh: bool = False) -> dict:
    if _TEMPLATE_CACHE and not refresh:
        return _TEMPLATE_CACHE
    cache = {}
    for fmt_dir in _TEMPLATES_DIR.iterdir():
        if not fmt_dir.is_dir():
            continue
        fmt = fmt_dir.name
        for f in fmt_dir.glob("*.json"):
            try:
                with open(f, "r", encoding="utf-8") as fh:
                    tpl = json.load(fh)
                tpl.setdefault("format", fmt)
                tpl.setdefault("_source", str(f))
                name = tpl.get("name", f.stem)
                cache[f"{fmt}:{name}"] = tpl
            except Exception:
                pass
    _TEMPLATE_CACHE.clear()
    _TEMPLATE_CACHE.update(cache)
    return _TEMPLATE_CACHE


def discover_templates(format: str = None) -> list:
    builtins = _load_builtin_templates()
    compiled_dir = _ensure_compiled_dir()
    results = []
    for key, tpl in builtins.items():
        fmt, name = key.split(":", 1)
        if format and fmt != format:
            continue
        tpl = copy.deepcopy(tpl)
        tpl.pop("content", None)
        tpl.pop("_source", None)
        tpl["builtin"] = True
        results.append(tpl)
    if compiled_dir.exists():
        for f in compiled_dir.glob("*.json") if not format else compiled_dir.glob(f"{format}_*.json"):
            try:
                with open(f, "r", encoding="utf-8") as fh:
                    tpl = json.load(fh)
                tpl["builtin"] = False
                tpl.pop("content", None)
                results.append(tpl)
            except Exception:
                pass
    return results


def get_template(name: str, format: str = None) -> dict:
    builtins = _load_builtin_templates()
    candidates = []
    if format:
        key = f"{format}:{name}"
        if key in builtins:
            candidates.append(builtins[key])
    else:
        for key, tpl in builtins.items():
            if key.endswith(f":{name}"):
                candidates.append(tpl)
    if candidates:
        return copy.deepcopy(candidates[0])
    compiled_dir = _ensure_compiled_dir()
    pattern = f"{format}_{name}.json" if format else f"*_{name}.json"
    for f in compiled_dir.glob(pattern):
        try:
            with open(f, "r", encoding="utf-8") as fh:
                return json.load(fh)
        except Exception:
            pass
    return None


def compile_template(name: str, format: str, content: list, metadata: dict = None) -> dict:
    compiled = {
        "name": name,
        "format": format,
        "version": metadata.get("version", "1.0") if metadata else "1.0",
        "description": metadata.get("description", f"Compiled {format} template: {name}") if metadata else f"Compiled {format} template: {name}",
        "content": content,
    }
    if metadata:
        for k in ("theme", "default_font", "header", "footer", "page_size", "orientation"):
            if k in metadata:
                compiled[k] = metadata[k]
    out = _ensure_compiled_dir() / f"{format}_{name}.json"
    with open(out, "w", encoding="utf-8") as f:
        json.dump(compiled, f, indent=2, ensure_ascii=False)
    return compiled


def resolve_template(template_spec, variables: dict = None, format: str = None) -> tuple:
    if template_spec is None:
        return None, {}
    if isinstance(template_spec, dict):
        return copy.deepcopy(template_spec), variables or {}
    if isinstance(template_spec, str):
        if template_spec.endswith(".json") and os.path.exists(template_spec):
            with open(template_spec, "r", encoding="utf-8") as f:
                return json.load(f), variables or {}
        tpl = get_template(template_spec, format)
        if tpl:
            merged = copy.deepcopy(tpl.get("variables", {}))
            if variables:
                merged.update(variables)
            return tpl, merged
        if template_spec.endswith(".docx") and os.path.exists(template_spec):
            return {"mode": "template", "template_path": template_spec}, variables or {}
    return None, variables or {}


def resolve_variables_in_content(content: list, variables: dict) -> list:
    resolved = []
    for block in content:
        if isinstance(block, dict):
            rb = _resolve_dict(block, variables)
            resolved.append(rb)
        elif isinstance(block, str):
            resolved.append(_resolve_string(block, variables))
        else:
            resolved.append(block)
    return resolved


def _resolve_dict(d: dict, variables: dict) -> dict:
    result = {}
    for k, v in d.items():
        if isinstance(v, str):
            result[k] = _resolve_string(v, variables)
        elif isinstance(v, dict):
            result[k] = _resolve_dict(v, variables) if k not in ("style", "header_design") else copy.deepcopy(v)
        elif isinstance(v, list):
            result[k] = _resolve_list(v, variables)
        else:
            result[k] = v
    return result


def _resolve_list(lst: list, variables: dict) -> list:
    return [_resolve_item(i, variables) for i in lst]


def _resolve_item(item, variables: dict):
    if isinstance(item, str):
        return _resolve_string(item, variables)
    if isinstance(item, dict):
        return _resolve_dict(item, variables)
    if isinstance(item, list):
        return _resolve_list(item, variables)
    return item


def _resolve_string(text: str, variables: dict):
    if not text or "{{" not in text:
        return text
    # Fast path: entire string is a single {{var}} reference — return actual value
    m = re.match(r"^\{\{(.+?)\}\}$", text.strip())
    if m:
        expr = m.group(1).strip()
        parts = expr.split("|")
        var_path = parts[0].strip()
        filters = parts[1:] if len(parts) > 1 else []
        val = _get_by_path(variables, var_path)
        if val is None:
            val = _get_by_path(variables, var_path.lower())
        if val is None:
            val = _get_by_path(dict(os.environ), var_path)
        if val is not None:
            if isinstance(val, (list, dict)):
                return val
            s = str(val)
            for f in filters:
                f = f.strip()
                if f == "upper": s = s.upper()
                elif f == "lower": s = s.lower()
                elif f == "title": s = s.title()
                elif f == "strip": s = s.strip()
                elif f.startswith("truncate("):
                    m2 = re.match(r"truncate\((\d+)\)", f)
                    if m2: s = s[:int(m2.group(1))] + ("..." if len(s) > int(m2.group(1)) else "")
                elif f.startswith("default("):
                    m2 = re.match(r"default\((.+)\)", f)
                    if m2 and not s: s = m2.group(1).strip("\"'")
            return s
    # General case: inline {{var}} within text — must stringify
    def _repl(m):
        expr = m.group(1).strip()
        parts = expr.split("|")
        var_path = parts[0].strip()
        filters = parts[1:] if len(parts) > 1 else []
        val = _get_by_path(variables, var_path)
        if val is None:
            val = _get_by_path(variables, var_path.lower())
        if val is None:
            val = _get_by_path(dict(os.environ), var_path)
        if val is None:
            return m.group(0)
        s = str(val)
        for f in filters:
            f = f.strip()
            if f == "upper": s = s.upper()
            elif f == "lower": s = s.lower()
            elif f == "title": s = s.title()
            elif f == "strip": s = s.strip()
            elif f.startswith("truncate("):
                m2 = re.match(r"truncate\((\d+)\)", f)
                if m2: s = s[:int(m2.group(1))] + ("..." if len(s) > int(m2.group(1)) else "")
            elif f.startswith("default("):
                m2 = re.match(r"default\((.+)\)", f)
                if m2 and not s: s = m2.group(1).strip("\"'")
        return s
    return re.sub(r"\{\{(.+?)\}\}", _repl, text)


def _get_by_path(d: dict, path: str):
    parts = path.split(".")
    cur = d
    for p in parts:
        if isinstance(cur, dict):
            cur = cur.get(p) if p in cur else cur.get(p.lower())
            if cur is None:
                return None
        elif isinstance(cur, (list, tuple)):
            try:
                cur = cur[int(p)]
            except (ValueError, IndexError):
                return None
        else:
            return None
    return cur
