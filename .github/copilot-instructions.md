# Copilot instructions for this repository

## Start here

The **primary working area is `scripts\`**. This repo is mainly used to author and refine **EPLAN P8 C# scripts** that are loaded directly inside EPLAN.

The MCP-related folders are still important, but mostly as **local context/reference** for GitHub Copilot Chat / GitHub CLI agents when building EPLAN-specific scripts:

- `eplan-p8-mcp-server\` = local MCP server and EPLAN API bridge
- `eplan-eecpro-rag-builder\` = local EEC Pro documentation scrape/index/query pipeline
- `cloudflare-rag-eplan-p8\` and `cloudflare-rag-eecpro\` = remote documentation search servers
- `.vscode\mcp.json` = checked-in MCP wiring for local Copilot sessions

Prefer the current code in `scripts\`, `.vscode\mcp.json`, and the subproject READMEs over the top-level README when they disagree.

## Build, test, and lint commands

There is **no top-level build/test/lint pipeline** for the `scripts\` folder because these `.cs` files are **loaded directly into EPLAN**, not built through a checked-in `.csproj`.

| Area | Commands |
| --- | --- |
| `scripts\` (primary) | No repo build/lint/test command. Validate by copying the script into the EPLAN Scripts directory, loading it with **File -> Extras -> Interfaces -> Script: Load**, then invoking the registered ribbon action, context-menu action, or `[Start]` entrypoint inside EPLAN. |
| `eplan-p8-mcp-server\` | `cd eplan-p8-mcp-server && pip install -r requirements.txt`  \|  `cd eplan-p8-mcp-server && pytest tests\test_actions_base.py`  \|  single test: `cd eplan-p8-mcp-server && pytest tests\test_actions_base.py -k quoting` |
| `excel-csv-mcp-server\` | `cd excel-csv-mcp-server && npm install`  \|  `cd excel-csv-mcp-server && npm run build`  \|  `cd excel-csv-mcp-server && npm run lint`  \|  `cd excel-csv-mcp-server && npm test`  \|  single test: `cd excel-csv-mcp-server && npm test -- --runTestsByPath tests\path\to\file.test.ts` |
| `cloudflare-rag-eplan-p8\worker` | `cd cloudflare-rag-eplan-p8\worker && npm install`  \|  `cd cloudflare-rag-eplan-p8\worker && npm run dev`  \|  `cd cloudflare-rag-eplan-p8\worker && npm run deploy` |
| `cloudflare-rag-eecpro\worker` | `cd cloudflare-rag-eecpro\worker && npm install`  \|  `cd cloudflare-rag-eecpro\worker && npm run dev`  \|  `cd cloudflare-rag-eecpro\worker && npm run deploy` |
| `eplan-eecpro-rag-builder\` | No formal test/lint script. Main entrypoints are `cd eplan-eecpro-rag-builder && python scrape_eplan.py`, `python rag_index_llama.py`, and `python rag_query_llama.py "your question" --json`. |

## High-level architecture

- `scripts\` contains the actual deliverables: standalone EPLAN script files such as `Script_BOM_Copy.cs`, `Script_BOM_Insert.cs`, `Script_Export_PDF_By_Scheme.cs`, and `Script_Structure_Identifier_Descriptions.cs`.
- Most `Script_*.cs` files register UI integrations inside EPLAN: ribbon buttons under **Tools > Scripts**, right-click menu items in the Page Navigator, or both.
- `scripts\Script_Collect_Objects_Data.cs` is a diagnostic helper for Copilot-driven development. It inspects the current project, selected objects, locations, and reflective property data, then shows a report that can be pasted back into chat to guide further script work.
- `Script_BOM_Copy.cs` and `Script_BOM_Insert.cs` are a linked workflow: the BOM insert script expects the BOM workbook in the project's `DOC` folder and explicitly tells the user to run `Copy Master BOM` first if it is missing.
- `eplan-p8-mcp-server\mcp_server\server.py` is a local MCP facade over the EPLAN Remote Client API. Its tool functions mostly delegate into `mcp_server\actions\*.py`, which all share helper logic in `actions\_base.py`.
- `eplan-p8-mcp-server\mcp_server\eplan_connection.py` owns the Python/.NET bridge and connection lifecycle to a running EPLAN instance. That code is useful reference when a script needs the same API concepts or path/property handling.
- `eplan-eecpro-rag-builder\` is the local documentation pipeline: scrape official docs to Markdown, build a ChromaDB index, then query it locally.
- `cloudflare-rag-eplan-p8\worker\src\index.ts` and `cloudflare-rag-eecpro\worker\src\index.ts` expose remote MCP + REST search over the documentation indexes. These are supporting context systems, not the main script-delivery surface.
- `.vscode\mcp.json` is the bridge that makes those local and remote servers available to GitHub Copilot in VS Code.

## Key conventions

- **Treat `scripts\` as source-of-truth for script behavior.** The repo is centered on EPLAN script authoring, not on extending the Python MCP server first.
- Anchor new work on the patterns used by **working scripts** such as `Script_BOM_Copy.cs` and `Script_BOM_Insert.cs`.
- Script naming is meaningful:
  - `Script_*.cs` means a deliverable EPLAN script; the class name is the file name without the `Script_` prefix (e.g. `Script_BOM_Copy.cs` contains `public class BOM_Copy`).
  - `Manager_Scripts.cs` is the Script Manager that loads/unloads the other scripts from inside EPLAN.
- The common script structure is:
  1. `DeclareRegister` / `DeclareUnregister` for load and unload behavior
  2. ribbon or context-menu setup
  3. one or more `DeclareAction` handlers
  4. optional `[Start]` method for direct execution
- Scripts usually remove their own existing ribbon command before re-adding it during reload. Preserve that pattern so repeated Script: Load operations do not create duplicate commands.
- Most scripts are defensive about EPLAN state before doing work: check `PathMap.SubstitutePath("$(PROJECTPATH)")` / `$(PROJECTNAME)` early, and fail with a user-facing `MessageBox` if no project is open.
- `PathMap.SubstitutePath(...)` is the normal way these scripts resolve EPLAN variables such as `$(PROJECTNAME)`, `$(PROJECTPATH)`, `$(DOC)`, and `$(IMG)`.
- `Script_Structure_Identifier_Descriptions.cs` has a required sidecar asset: `scripts\StructureDescriptions.xlsx`. If you change that script, keep the workbook contract in sync because the script loads rules from sheets named `+`, `++`, `=`, and `&`.
- When you need live EPLAN object/property names, start with `scripts\Script_Collect_Objects_Data.cs` instead of guessing the object model. It was added specifically to gather context for future Copilot sessions.
- The EPLAN MCP server keeps the target version in **three places**: `eplan-p8-mcp-server\mcp_server\server.py`, `eplan-p8-mcp-server\mcp_server\actions\_base.py`, and `eplan-p8-mcp-server\mcp_server\eplan_connection.py`. Keep those synchronized if the repo moves off 2026.
- In the MCP server, action helpers return plain Python dictionaries and the MCP layer serializes them with `json.dumps(..., indent=2)`. Reuse that pattern if you extend the Python side.
- For EEC Pro documentation questions, use the local query flow from `eplan-eecpro-rag-builder\README.md`: `python rag_query_llama.py "question" --json` before inventing formulas, macros, or scripting details.
