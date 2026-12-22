# Adding an Excel Next tool

Use this checklist for each new public operation. Paths are relative to the repository root. The examples below illustrate a proposed tool and do not register it.

## 1. Define the contract

Choose a unique verb_object name in snake_case. Check docs/TOOLS.md for overlap. Keep one clear purpose. Use session_id for an in-memory file and connection_id for desktop Excel. Do not mix them. Document required setup, A1 addressing, default sheet, units, index origin, bounds, changes to disk, undo behavior and likely recovery actions.

Use a synchronous function with explicit parameters and a typed result. The current history decorator wraps synchronous calls. Avoid arbitrary keyword arguments. Prefer Literal choices or constrained types for finite inputs. Use a Pydantic model for structured output. Keep responses JSON-safe and bounded. Use the same names and types on every successful path.

## 2. Implement and register

Use an existing module in src/excel_mcp/tools when possible. For a new module, add its import to tools/__init__.py. Use the shared decorator with the function name as the public name. The dispatcher in app.py uses that name to validate argument keys.

```python
from pydantic import BaseModel
from ..app import mcp
from ..session import manager

class SheetCount(BaseModel):
    count: int

@mcp.tool()
def count_sheets(session_id: str) -> SheetCount:
    """Return the number of worksheet tabs, including hidden worksheets.
    Reads the current file session without saving. Use open_workbook first.
    """
    workbook = manager.get(session_id).workbook
    return SheetCount(count=len(workbook.worksheets))
```

For this example, add count_sheets to READS in profiles.py. Verify that exposing it to every profile inheriting INSPECT is intended. The live profile has a separate allowlist. Full exposes every registered tool. For a restricted read, separate access from read classification explicitly. Never rely on discovery alone for permission enforcement.

## 3. Describe the call

Add an entry to src/excel_mcp/examples.json before running tools/list. Discovery indexes this file by exact tool name. Use portable example paths under C:/QA and placeholders for IDs. The matching entry for the example above is

```json
{
  "count_sheets": {
    "arguments": {"session_id": "<session_id>"},
    "returns": ["count"]
  }
}
```

In catalog.py add help to FIELDS for any new key. Override shared wording in describe when meanings differ. Check readOnlyHint, destructiveHint and openWorldHint. Confirm defaults and required fields through tools/list. Enforce limits in the implementation too. Published schema edits alone do not enforce runtime validation.

## 4. Protect user data

- Use manager.get, the range helpers in ranges.py and validate_file_path for file inputs and outputs. Cap reads and writes before iterating. Validate the entire request before changing any cells.
- For an ordinary file edit set session.dirty after success. The shared decorator captures history. Do not nest decorated writes or save implicitly. Use manager.save for explicit workbook saves. Check profile membership, undo, redo, stale files and failure rollback.
- For live tools use the connection helpers and an explicit history strategy. Capture Excel's normalized state, detect external changes and preserve later user edits. Review the decorator exemptions in app.py. Never close unrelated workbooks or change global trust settings.
- Gate irreversible effects separately. Document exports and macro side effects. Use ExcelMCPError or a specific subclass with a stable error code where available, the reason and one recovery step. Keep diagnostics on stderr. Do not log cell data or secrets in production.

## 5. Prove behavior

Add tests for a valid result, invalid input, meaningful limits and unchanged state after failure. Test profile visibility and direct denial. For the example, create a workbook with two worksheets, call count_sheets and assert count equals two. Also verify unknown sessions fail and the history depth stays unchanged.

Add a call to scripts/qa_mcp.py after its prerequisites exist. Use the local call helper, which injects IDs and validates the actual payload against the discovered schema. Assert the result or read it back independently. Add setup and cleanup for any special fixture. If a separate run is required, verify combined successful coverage by name.

For an intentional registry addition update both count assertions in scripts/build_reference.py, the full count in tests/test_release.py, and current counts in README.md and CLIENT_SETUP.md. Preserve historical QA reports. Do not lower a threshold to silence a missing registration.

## 6. Run before submitting

From the repository root, run the following with Python 3.11+ and uv.

```sh
uv sync --locked
uv run pytest -q
uv run python scripts/build_reference.py
uv build
uv run python scripts/check_package.py
git diff --check
```

Review the generated docs/TOOLS.md diff and include it with the change. Rebuild after any source or documentation changes. On Windows with desktop Excel, run the integration checks separately.

```powershell
uv run --extra com pytest -q
uv run --extra com python scripts/qa_mcp.py
uv run --extra com python scripts/qa_revert.py
uv run --extra com python scripts/qa_mcp.py --macro "C:/QA/QA.xlsm"
```

Use only a disposable trusted macro fixture as described in [Registry QA](docs/REGISTRY-QA.md). The macro run enables execution for its child process and saves the fixture. The main run leaves the temporary copy open for inspection. Close only that copy. The QA client creates local logs under artifacts. Review the results and report the tested platform, coverage gaps, changed files, compatibility implications and any security or recovery limitations.
