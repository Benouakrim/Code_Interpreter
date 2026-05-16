from .tool_registry import TOOL_REGISTRY, BUILTIN_TOOLS, TOOL_SCHEMAS, BUILTIN_SCHEMAS, TOOL_CATEGORIES

AVAILABLE_TOOLS = {name: data["function"] for name, data in TOOL_REGISTRY.items()}
AVAILABLE_BUILTINS = {name: data["function"] for name, data in BUILTIN_TOOLS.items()}
