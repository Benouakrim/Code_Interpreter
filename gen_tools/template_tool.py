import os
import re


def _apply_filters(value, filter_expr):
    if not filter_expr:
        return value
    parts = filter_expr.split("|")
    val = value
    for p in parts:
        p = p.strip()
        if not p:
            continue
        if p == "upper":
            val = str(val).upper()
        elif p == "lower":
            val = str(val).lower()
        elif p == "title":
            val = str(val).title()
        elif p == "strip":
            val = str(val).strip()
        elif p.startswith("truncate"):
            m = re.match(r"truncate\((\d+)\)", p)
            if m:
                n = int(m.group(1))
                val = str(val)[:n] + ("..." if len(str(val)) > n else "")
        elif p.startswith("default"):
            m = re.match(r"default\((.+)\)", p)
            if m and not val:
                val = m.group(1).strip("\"'")
    return val


class SimpleTemplate:
    def __init__(self, template_str):
        self.template = template_str

    def render(self, context: dict) -> str:
        def replacer(match):
            expr = match.group(1).strip()
            parts = expr.split("|")
            var_path = parts[0].strip()
            filters = "|".join(parts[1:]) if len(parts) > 1 else ""

            value = self._resolve(var_path, context)
            if value is None:
                value = "{" + expr + "}"
            return str(_apply_filters(value, filters))

        result = re.sub(r"\{\{(.+?)\}\}", replacer, self.template)
        return result

    def _resolve(self, path: str, context: dict):
        parts = path.split(".")
        current = context
        for part in parts:
            if isinstance(current, dict):
                if part in current:
                    current = current[part]
                else:
                    return None
            elif isinstance(current, (list, tuple)):
                try:
                    idx = int(part)
                    current = current[idx]
                except (ValueError, IndexError):
                    return None
            else:
                return None
        return current


def render_template(params: dict, context: dict = None) -> dict:
    template_str = params.get("template")
    if not template_str:
        return {"success": False, "error": "'template' string is required."}

    variables = params.get("variables", {})

    render_context = {}
    if context:
        render_context["context"] = context
        env_vars = {k: v for k, v in os.environ.items()}
        render_context["env"] = env_vars
    render_context.update(variables)

    try:
        t = SimpleTemplate(template_str)
        output = t.render(render_context)
        return {
            "success": True,
            "output": output,
            "length": len(output),
        }
    except Exception as e:
        return {"success": False, "error": f"Template rendering failed: {e}"}


def render_file_template(params: dict, context: dict = None) -> dict:
    filename = params.get("filename")
    if not filename:
        return {"success": False, "error": "'filename' is required."}

    try:
        with open(filename, "r", encoding="utf-8") as f:
            template_str = f.read()
        return render_template({"template": template_str, "variables": params.get("variables", {})}, context)
    except Exception as e:
        return {"success": False, "error": str(e)}
