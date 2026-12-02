# Project Rules (`word-mcp-live-AnxerConfig`)

## Code Style (`ponytail`)

- Always apply `ponytail` principles when editing code: write minimalist code, avoid over-abstraction, and go straight to the point.
- Reuse existing helpers, patterns, and standard/installed libraries before adding new code or dependencies.
- Keep diffs as small and focused as possible. Do not add unrequested options, wrappers, or boilerplate.

## Communication & Documentation (`caveman` + exceptions)

- Always use the `caveman` communication style (terse, answer-first, no fluff, technical facts intact) when reporting progress or answering in chat.
- **Exceptions (clear, complete technical English required):**
  - `@mcp.tool(...)` docstrings in `word_document_server/main.py` must be written in clear, complete technical English so LLMs and human readers can easily understand parameters, behavior, and return values.
  - `README.md` must be written in clear, complete technical English.

## Live Word Tools (`word_document_server/tools/live_tools.py`)

- Every new live Word function in `word_document_server/tools/live_tools.py` must:
  1. Acquire the Word COM instance via `get_word_app()`.
  2. Resolve the target document via `find_document(app, filename)`.
  3. Wrap all document mutations inside `with undo_record(app, "...", doc):`.

## Backward Compatibility

- Maintain full backward compatibility with all existing MCP tool parameters, defaults, return formats, and behaviors.
