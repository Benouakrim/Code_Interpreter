# gen_tools — Token-Efficient AI Document Generation

A template-first document generation engine designed to minimize LLM token consumption when creating formatted documents (DOCX, PPTX, PDF). Instead of inlining full content structures, the AI emits compact `template name + variables` pairs. Templates are resolved server-side, reducing token cost by **40–65%** per document.

## The Problem

When an LLM generates a document using inline content blocks, every structural element (headings, tables, paragraph styles, slide layouts) must be spelled out in the prompt or tool call:

```python
# Inline approach — ~700 tokens
create_document(content=[
    {"type": "heading", "text": "Quarterly Report", "level": 1},
    {"type": "table", "headers": ["Metric", "Value"], "rows": [...]},
    ...
])
```

For multi-document workflows, this structure is repeated for every document, wasting tokens on boilerplate instead of actual content.

## The Solution: Template-First

Templates separate **structure** from **data**. The structure (headings, tables, styling, slide layouts) is defined once in a JSON template file. The AI only sends the **data** (variables) plus a template name:

```python
# Template approach — ~250 tokens (64% savings)
create_document(
    template="corporate_report",
    variables={
        "title": "Quarterly Report",
        "metrics_rows": [["Revenue", "$2.4M"], ...]
    }
)
```

The template is loaded from a built-in registry or user-compiled `FPX_Workspace/Artifacts/Templates/` directory. Variable interpolation (`{{var_name}}`) with filters (`|upper`, `|default("N/A")`) fills in the data.

## Architecture

```
┌─────────────────────────────────────────────────────┐
│                   gen_tools/                         │
│                                                      │
│  tool_registry.py    ← Central registry of all tools │
│  schema_exporter.py  ← Exports OpenAI/Anthropic schemas│
│  template_registry.py ← Template loading, resolution │
│  template_tool.py    ← compile/discover tools        │
│                                                      │
│  docx_tool.py        ← DOCX creation + reading       │
│  pptx_tool.py        ← PPTX creation + reading       │
│  pdf_tool.py         ← PDF creation + reading        │
│  xlsx_tool.py        ← Excel workbooks               │
│  web_tool.py         ← HTTP fetch, search, extract   │
│  ...                 ← 25+ other tool modules        │
│                                                      │
│  templates/           ← Built-in JSON templates      │
│    docx/              ← corporate_report, invoice,   │
│    pptx/                  memo, meeting_minutes, etc │
│    pdf/               ← letter, report               │
│                                                      │
└─────────────────────────────────────────────────────┘

┌─────────────────────────────────────────────────────┐
│                  Execution Modes                     │
│                                                      │
│  Plan/Sandbox (sandbox_runner.py)                    │
│    Reads a plan JSON → executes tools in sequence    │
│    Supports: parallel exec, caching, env vars        │
│                                                      │
│  Script (direct Python imports)                      │
│    from gen_tools.docx_tool import create_document   │
│    create_document({"template":"x", "variables":{}}) │
│                                                      │
│  MCP (gen_tools_mcp_server.py)                       │
│    Exposes all tools via Model Context Protocol      │
│    Works with: Cursor, Continue, Claude Desktop      │
└─────────────────────────────────────────────────────┘
```

## Three Modes of Operation

### Plan/Sandbox Mode
Create a JSON plan file with actions, then execute with `sandbox_runner.py`:

```json
{
  "actions": [
    {
      "id": "compile",
      "tool": "compile_template",
      "params": {"name": "my_report", "format": "docx", "content": [...]}
    },
    {
      "id": "generate",
      "tool": "create_document",
      "params": {
        "filename": "output.docx",
        "template": "my_report",
        "variables": {"title": "...", "rows": [...]}
      }
    }
  ]
}
```

```powershell
python sandbox_runner.py --plan plan.json
```

Features: dependency resolution, parallel execution, caching, env var substitution (`{VAR_NAME}`), observability (token counting, timing).

### Script Mode
Import tools directly and call them from Python:

```python
from gen_tools.docx_tool import create_document

result = create_document({
    "filename": "report.docx",
    "template": "corporate_report",
    "variables": {
        "title": "NovaTech Q1 2026",
        "executive_summary": "...",
        "metrics_rows": [["Revenue", "$2.4M"]],
    }
})
print(result["path"])  # report.docx
```

### MCP Mode
Run the MCP server and connect any MCP-compatible client (Cursor, Continue, Claude Desktop):

```powershell
python gen_tools_mcp_server.py
```

The server exposes all `gen_tools` as MCP tools with full schemas. An AI agent can call `discover_templates` to see what's available, then call `create_document(template="...", variables={...})` directly.

## Template System

### Built-in Templates

| Format | Template | Variables |
|--------|----------|-----------|
| DOCX | `corporate_report` | title, subtitle, author, date, version, executive_summary, metric_1..4_header, metrics_rows, analysis_intro, analysis_points, findings_text |
| DOCX | `executive_summary` | title, subtitle, date, author, version, overview, key_metrics (table), highlights, strategic_recommendations, outlook |
| DOCX | `invoice` | invoice_number, date, due_date, customer_name, customer_address, item_header_1..4, line_items, subtotal, tax_rate, tax, total, payment_terms, notes |
| DOCX | `memo` | to, from, date, subject, purpose, discussion, action_items, closing |
| DOCX | `meeting_minutes` | topic, date, location, attendees, agenda_items, discussion_notes, decisions, action_items, next_meeting |
| PPTX | `pitch_deck` | company_name, tagline, problem_points, solution_points, market_points, traction_points, business_model_points, competitive_table, team_points, financial_table, ask_points |
| PPTX | `corporate_deck` | company_name, title, subtitle, date, presenter, slides, agenda, section_* |
| PDF | `letter` | sender_name, sender_address, date, recipient_name, recipient_title, recipient_organization, recipient_address, salutation, body_paragraph_1..3, sender_title |
| PDF | `report` | title, date, section_*_title, section_*_body, table_headers, table_rows, summary_points |

### Variable Interpolation

Variables use `{{name}}` syntax with optional filters:

```
{{title|upper}}
{{price|default("N/A")}}
{{name|title|truncate(30)}}
```

Available filters: `upper`, `lower`, `title`, `strip`, `truncate(N)`, `default("val")`, and the `currency` preset.

Whole-field replacement: if a variable value is a list/dict and the template field is exactly `{{var_name}}`, the entire list/dict replaces the field — used for tables, bullet points, and slide arrays.

### Compiling Custom Templates

```python
from gen_tools.template_registry import compile_template

tpl = compile_template("status_update", "docx", [
    {"type": "heading", "text": "{{project_name}} — Status Update", "level": 1},
    {"type": "table", "headers": ["Task", "Status", "Owner"],
     "rows": "{{tasks}}"},
    {"type": "paragraph", "text": "{{notes}}"}
])
```

Compiled templates are saved to `FPX_Workspace/Artifacts/Templates/` (set `template_registry._COMPILED_DIR` before compiling) and become available to all future tool calls in any mode.

## Token Efficiency

| Document | Template+vars | Inline Equivalent | Savings |
|----------|--------------|-------------------|---------|
| Corporate Report | ~250 tokens | ~700 tokens | **64%** |
| Invoice | ~320 tokens | ~900 tokens | **64%** |
| Meeting Minutes | ~590 tokens | ~1,190 tokens | **51%** |
| Pitch Deck | ~1,530 tokens | ~1,920 tokens | **20%** |
| Client Letter | ~400 tokens | ~850 tokens | **53%** |

Savings compound with reuse: a 5-document batch saves ~2,600 tokens vs inline.

## Quick Start

```powershell
# Install dependencies
pip install -r requirements.txt

# List available templates
python -c "from gen_tools import discover_templates; print(discover_templates())"

# Generate a document with a template
python -c "
from gen_tools.docx_tool import create_document
r = create_document({
    'filename': 'hello.docx',
    'template': 'memo',
    'variables': {'to': 'Team', 'from': 'You', 'date': '2026-05-17',
                  'subject': 'Welcome', 'purpose': 'Intro',
                  'discussion': 'This is a test.', 'action_items': ['None'],
                  'closing': 'Done.'}
})
print(r)
"

# Run a plan
python sandbox_runner.py --plan sample_plan.json

# Start MCP server
python gen_tools_mcp_server.py
```

## AGENTS.md

AI agents exploring this project should read `AGENTS.md` in the project root for execution guidance.

## Requirements

- Python 3.10+
- See `requirements.txt` for Python packages (python-docx, python-pptx, reportlab, openpyxl, etc.)
