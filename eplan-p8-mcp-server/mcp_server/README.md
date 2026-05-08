# EPLAN MCP Server

Remote control of EPLAN from GitHub Copilot or any MCP-compatible client via MCP (Model Context Protocol).

## Requirements

- EPLAN installed (2024, 2025, or 2026)
- Python 3.10+
- Dependencies: `pip install pythonnet mcp`
- VS Code 1.99+ with GitHub Copilot enabled

## Installation for GitHub Copilot in VS Code

### 1. Install Dependencies

```bash
cd YOUR_PATH\eplan-p8-mcp-server\mcp_server
pip install pythonnet mcp
```

### 2. Configure MCP in VS Code

Create `.vscode/mcp.json` in the repository root, or open your personal MCP configuration with `MCP: Open User Configuration`.

Add the MCP server configuration:

```json
{
  "servers": {
    "eplan": {
      "type": "stdio",
      "command": "python",
      "args": ["YOUR_PATH/eplan-p8-mcp-server/mcp_server/server.py"]
    }
  }
}
```

> **Note:** If you use a virtual environment, point `command` to that interpreter instead of plain `python`.

### 3. Start the server in VS Code

Open `.vscode/mcp.json`, click `Start`, and confirm that you trust the server. You can also run `MCP: List Servers` from the Command Palette.

## Usage

1. Open EPLAN manually.
2. In Copilot Chat, switch to `Agent` and use the available tools:
   - `eplan_servers` - Detect active EPLAN instances
   - `eplan_connect` - Connect to EPLAN (port auto-detected)
   - `eplan_status` - Get connection status
   - `eplan_ping` - Verify EPLAN is responding
   - `eplan_test` - Show a MessageBox in EPLAN (connection test)
   - `eplan_close_project` - Close the current project
   - `eplan_disconnect` - Disconnect from EPLAN

## Example Session

```
User: Connect to EPLAN
Copilot: [calls eplan_connect]
         Connected to EPLAN at localhost:49152

User: Test the connection
Copilot: [calls eplan_test]
         Check EPLAN for MessageBox

User: Close the project
Copilot: [calls eplan_close_project]
         Executed: XPrjActionProjectClose
```

## Troubleshooting

### "EPLAN not found in Program Files"
Ensure EPLAN is installed in the default location. If installed elsewhere, update the paths in `eplan_connection.py`.

### "pythonnet not installed"
Run: `pip install pythonnet`

### "Not connected"
Make sure EPLAN is running before calling `eplan_connect`.

### Connection timeout
EPLAN must be fully loaded (not just starting up). Wait until the EPLAN interface is responsive.
