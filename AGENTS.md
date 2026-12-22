# Excel Next repository instructions

Read [the tool contribution guide](CONTRIBUTING.md) and SECURITY.md before changing tools. Work from the repository root. Keep existing tool names, arguments and output shapes compatible.

- Use the shared @mcp.tool() decorator. Import new modules in src/excel_mcp/tools/__init__.py. Keep stdout exclusively for MCP.
- Classify the operation in profiles.py. Check both discovery and direct execution. Adding a name to READS can expose it in readonly, essential and analysis and bypass undo. Never classify a mutation as a read.
- Define typed arguments, a typed result, field help, a portable example and explicit limits. Add the example to examples.json before starting discovery. Update catalog.py for new keys and tool-specific meanings.
- Respect folder restrictions, file conflict checks, history and macro permissions. Never test against user workbooks. Keep logs, personal paths, tokens, workbooks and generated artifacts out of Git.
- Add behavioral tests and a real schema-validated MCP call in scripts/qa_mcp.py. Update registry count assertions only for an intentional API change. Generate docs/TOOLS.md with scripts/build_reference.py.
- Run the checks in CONTRIBUTING.md. Report blocked, skipped or failed cases separately. A mocked or negative test cannot establish successful Excel execution. Do not publish, tag or push without user authorization.
