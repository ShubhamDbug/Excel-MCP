# Excel Next registry QA

The configured server and the fresh stdio server exposed the same 84 names. All 84 tools returned success on valid inputs across the main run and macro run. The .xlsx negative test correctly rejected a macro request. A trusted disposable .xlsm returned 42 from QA_Add(41). All 267 argument entries had descriptions and all 84 examples validated against their published JSON Schemas. Misspelled arguments, missing required inputs and an unknown history session returned MCP errors.

The [reference](TOOLS.md) contains portable examples. Replace paths and IDs before use. VBA execution, PDF export, recalculation and live operations require Windows desktop Excel with the COM extra. These tests cover selected scenarios, not every parameter combination or user workbook. The suite uses temporary files. The test client leaves its copy.xlsx open in Excel for inspection. Close that disposable copy before repeating the suite.

Version 0.2.0 passed 167 local tests. The installed wheel completed the main MCP scenarios and the opt-in macro check. Windows reported COM disconnect 0x80010108 under pytest during Excel cleanup. The test process exited successfully. Hosted CI has not run. Logs are local and excluded from distributions.

## Repeat from the project folder

1. Run `uv run --extra com python scripts/build_reference.py` to inspect discovery, validate examples, check error handling and regenerate TOOLS.md.
2. Run `uv run --extra com python scripts/qa_mcp.py` to exercise 83 positive cases and the negative .xlsx macro case. The client prints the log filename and temporary directory.
3. Run `uv run --extra com python scripts/qa_mcp.py --macro "C:/QA/QA.xlsm"` with a disposable trusted workbook containing the function below. This test saves the workbook. The fixture is separate from the server.

```vb
Public Function QA_Add(ByVal x As Long) As Long
    QA_Add = x + 1
End Function
```

To refresh examples after intentional API changes, pass the two successful QA JSONL paths to build_reference.py in main and macro order. Inspect changes before distributing. Restart connected clients after registry changes to refresh discovery.
