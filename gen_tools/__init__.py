"""
gen_tools — Token-efficient document generation engine.

Core principle: templates separate structure from data.
AI agents emit compact `template="name" + variables={data}` instead of inline content blocks.
This reduces token cost by 40-65% per document.

Three execution modes:
  - Plan/Sandbox:  sandbox_runner.py --plan plan.json
  - Script:        from gen_tools.docx_tool import create_document
  - MCP:           python gen_tools_mcp_server.py  (any MCP client)

See AGENTS.md in project root for AI agent guidance.
See README.md for full documentation.
"""

from .tool_registry import TOOL_REGISTRY, BUILTIN_TOOLS, TOOL_SCHEMAS, BUILTIN_SCHEMAS, TOOL_CATEGORIES

AVAILABLE_TOOLS = {name: data["function"] for name, data in TOOL_REGISTRY.items()}
AVAILABLE_BUILTINS = {name: data["function"] for name, data in BUILTIN_TOOLS.items()}

from .template_registry import discover_templates, get_template, compile_template, resolve_template, resolve_variables_in_content
