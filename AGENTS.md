# AI Agent Quick-Start Guide

This project is a **template-first document generation engine**. Your primary goal when generating documents is to minimize token usage by using templates + variables instead of inline content.

## Your First Steps

1. **Discover available templates** — always start here:
   ```
   discover_templates()  →  lists all built-in and compiled templates
   ```

2. **Use template + variables** (PREFERRED — saves 40–65% tokens):
   ```
   create_document(template="corporate_report", variables={...})
   create_presentation(template="pitch_deck", variables={...})
   create_pdf(template="letter", variables={...})
   ```
   The `template` parameter is a name string. The `variables` dict contains only data — no structure.

3. **Compile custom templates** when no built-in fits:
   ```
   compile_template(name="my_template", format="docx", content=[...])
   ```
   After compilation, use `template="my_template"` in subsequent calls — same savings.

4. **Inline content** only as a last resort (one-off documents):
   ```
   create_document(content=[...])  # FALLBACK — token-heavy
   ```

## Tool Hierarchy (Most to Least Token-Efficient)

```
┌────────────────────────────────────────────────────────────┐
│  MOST EFFICIENT                                            │
│  discover_templates + template="name" + variables={}       │
│    ↓                                                        │
│  compile_template + template="name" + variables={}          │
│    ↓                                                        │
│  template="name" + variables={}  (with auto-compile)        │
│    ↓                                                        │
│  template_path="file.json" + variables={}                   │
│    ↓                                                        │
│  content=[...]  (inline — LEAST efficient)                  │
└────────────────────────────────────────────────────────────┘
```

## Available Document Tools

| Tool | Formats | Template Patterns |
|------|---------|-------------------|
| `create_document` | DOCX | Use `template` + `variables` instead of `content` |
| `create_presentation` | PPTX | Use `template` + `variables` instead of `content_slides` |
| `create_pdf` | PDF | Use `template` + `variables` instead of inline content blocks |

## Execution Modes

1. **Plan/Sandbox** — write a JSON plan file → `sandbox_runner.py --plan plan.json`
   Best for: multi-document workflows, batch processing, dependency chains
2. **Script** — import gen_tools directly in Python
   Best for: complex logic, conditional generation, loops
3. **MCP** — `gen_tools_mcp_server.py` exposes all tools via MCP protocol
   Best for: agent-driven interactive generation

Choose the mode that matches how you're being invoked. In all modes, the template+variables approach works identically.

## Key Facts

- Templates are JSON files with `{{variable}}` placeholders
- Variables support filters: `{{name|upper}}`, `{{count|default("0")}}`, `{{text|truncate(30)}}`
- Whole-field replacement: if value is `{{var}}` and variable is a list/dict, the list replaces the entire field
- Compiled templates go to `FPX_Workspace/Artifacts/Templates/` (set `template_registry._COMPILED_DIR = Path("FPX_Workspace/Artifacts/Templates/")`)
- There are 10+ built-in DOCX templates, 2 PPTX, 2 PDF
- The `benchmark_prompt.txt` file contains a test prompt for evaluating template discovery

## What NOT To Do

- Do NOT inline full content structures unless no template fits AND the document is a one-off
- Do NOT call `list_templates` — use `discover_templates`
- Do NOT include `cover`, `header`, `footer`, `theme` when using a template that already defines them (adds token overhead)
