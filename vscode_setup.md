## Testing All 3 Modes in VS Code

### Mode 1 — Script (works with any Copilot plan)
Copilot Chat can write + execute Python scripts that import `gen_tools` directly. The Agent mode (Ctrl+Shift+I or `/ask` with terminal access) can run them. No setup needed.

### Mode 2 — Plan/Sandbox (works with any Copilot plan)
Copilot creates a `plan.json`, then you run:
```powershell
python sandbox_runner.py --plan plan.json
```
No setup needed.

### Mode 3 — MCP (requires an MCP-compatible extension)
Copilot Chat does not support custom MCP tools natively. **Install the Continue extension** to add MCP support with any model:

1. Install **Continue** from the VS Code marketplace
2. Open Continue config: `%USERPROFILE%\.continue\config.json`
3. Add this MCP server entry:
```json
{
  "experimental": {
    "mcpServers": {
      "gen_tools": {
        "command": "python",
        "args": [
          "C:\\Users\\ayper\\Desktop\\Projects_Ayoub\\Coding\\Windows_Scripts_Dev_Ayoub\\Code_interpreter\\gen_tools_mcp_server.py"
        ]
      }
    }
  }
}
```
4. Restart VS Code — Continue will now expose `discover_templates`, `create_document`, etc. as tools.

### Running the Benchmark Prompt
1. Open Copilot Chat (or Continue panel)
2. Paste the prompt from `benchmark_prompt.txt`
3. The model will explore tools, generate documents, and output the metrics table

### Model Selection
| Mode | VS Code Copilot Chat | Continue |
|------|--------------------|----------|
| Plan | ✓ (creates JSON, you run it) | ✓ (auto-runs via sandbox_runner) |
| Script | ✓ (writes + runs .py) | ✓ |
| MCP | ✗ | ✓ (custom tool calls) |
