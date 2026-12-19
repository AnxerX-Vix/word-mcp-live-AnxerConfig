<div align="center">

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/en/install-mcp?name=word&config=eyJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJ3b3JkLW1jcC1saXZlIl19)

# word-mcp-live

**The only MCP server that edits Word documents while they're open**

`Live editing` &middot; `Tracked changes` &middot; `Per-action undo` &middot; `130 tools` &middot; `Cross-platform`

[![PyPI](https://img.shields.io/pypi/v/word-mcp-live?color=blue)](https://pypi.org/project/word-mcp-live/)
[![Python 3.11+](https://img.shields.io/badge/python-3.11%2B-blue)](https://www.python.org/downloads/)
[![License: MIT](https://img.shields.io/badge/license-MIT-green)](LICENSE)
[![Platform: Windows + macOS/Linux](https://img.shields.io/badge/platform-Windows%20%2B%20macOS%2FLinux-lightgrey)]()

</div>

---

word-mcp-live gives any AI assistant that supports [MCP](https://modelcontextprotocol.io/) full control of Microsoft Word. Open a document, tell the AI what you need, and watch it happen — formatting, tracked changes, comments, and all. Changes appear live in your open document.

<table>
<tr>
<td width="50%">

### Without word-mcp-live

- AI can discuss your document but can't touch it
- You copy-paste between AI and Word, losing formatting
- Track changes? You do those manually after the fact
- Every edit means save → close → process → reopen

</td>
<td width="50%">

### With word-mcp-live

- "Add a tracked change replacing ABC Corp with XYZ Ltd" — done
- Changes appear live in your open Word document
- Every AI edit is one Ctrl+Z away
- Real tracked changes with your name, not XML hacks

</td>
</tr>
</table>

### See it in action

https://github.com/user-attachments/assets/fbb09af4-1e25-4e49-94d0-45b363278810

## What Sets This Apart

- **Live editing** — Edit documents while they're open in Word. No save-close-reopen cycle.
- **Full undo** — Every AI action is a single Ctrl+Z. Made a mistake? Just undo it.
- **Native tracked changes** — Real Word revisions with your name, not XML hacks.
- **Threaded comments** — Add, reply, resolve, and delete comments like a human reviewer.
- **Layout diagnostics** — Detects formatting problems before they become print disasters.
- **Equations & cross-references** — Insert math formulas and auto-updating references.
- **120+ tools** — Comprehensive Word MCP server with full academic and live editing workflows.

## AnxerConfig Fork Enhancements (`word-mcp-live-AnxerConfig`)

This fork extends the Windows COM live editing suite for academic writing (Indonesian & English theses/papers), automated layout compliance, and long-document workflows:

### 1. Academic Dynamic Captions (`word_live_insert_caption`)
- **Dynamic & Manual Chapter Numbering:** Generates `STYLEREF 1 \s` + `.` + `SEQ <label> \* ARABIC \s 1` fields (e.g., `Gambar 2.1`, `Tabel 2.1`, resetting automatically on each `Heading 1`), or accepts manual `chapter_number` and `start_number` (`\r <start_number>`) for documents with manually typed chapter headings.
- **Indonesian & Custom Labels:** Automatically registers custom labels via `app.CaptionLabels.Add`, supporting `"Gambar"`, `"Tabel"`, `"Figure"`, `"Table"`, and arbitrary custom labels.
- **Academic Layout & Spacing Defaults (All Overridable):**
  - **Tables:** Inserted outside above the table, left-aligned, `SpaceBefore=0`, `SpaceAfter=0`, `KeepWithNext=True`, single-spaced (`1.0`), with `1.5` line spacing applied to the preceding paragraph.
  - **Figures:** Inserted below the figure, centered, `SpaceBefore=0`, `SpaceAfter=0`, single-spaced (`1.0`), with `1.5` line spacing applied to the following paragraph.
- **Single, Cursor, and Bulk Modes:** Supports targeting by index (`target_index=-1` for the last object), active cursor (`target_mode="cursor"`), or batch-captioning every uncaptioned image/table (`apply_to_all=True`).

### 2. Live References & Table of Contents (`word_live_insert_toc`, `word_live_update_fields`, `word_live_list_cross_reference_items`)
- **Unified TOC / List of Figures / List of Tables (`word_live_insert_toc`):** Inserts a Table of Contents (`toc_type="toc"`), List of Figures (`toc_type="figures"`, default label `"Gambar"`), or List of Tables (`toc_type="tables"`, default label `"Tabel"`) using `doc.TablesOfContents.Add` and `doc.TablesOfFigures.Add`.
- **Global Field Refresh (`word_live_update_fields`):** Updates `doc.Fields`, all `doc.StoryRanges` (including `NextStoryRange` and text frames in headers, footers, and textboxes), `doc.Shapes`, `TablesOfContents`, and `TablesOfFigures` in one undoable step.
- **Localized Cross-Reference Discovery (`word_live_list_cross_reference_items`):** Upgraded in-place to recognize `"Gambar"`, `"Tabel"`, `"Persamaan"`, and any custom label registered in `app.CaptionLabels`.

### 3. Full Live Style CRUD & Auto-Numbering (`word_live_manage_style`)
- **Complete Lifecycle (`list`, `get`, `create`, `update`, `delete`):** Inspect and edit built-in styles (`Heading 1`, `Heading 2`, `Normal`, `Caption`) or manage custom paragraph and character styles (`base_style`, `next_paragraph_style`).
- **Full Typography & Paragraph Control:** Configure `font_name`, `font_size`, `bold`, `italic`, `underline`, `color_rgb`, `alignment`, `line_spacing` (`1.0`, `1.15`, `1.5`, `2.0`, or exact/at-least `pt`), `space_before`, `space_after`, `first_line_indent`, `left_indent`, `keep_with_next`, and `keep_together`.
- **Custom Heading Numbering:** Optionally attach an outline `ListTemplate` (`enable_numbering=True`, `number_prefix="BAB "`) via `LinkToListTemplate` so `STYLEREF 1 \s` extracts chapter numbers cleanly even with custom prefixes.
- **Built-in Protection:** Safely refuses deletion of built-in Word styles (`style.BuiltIn`) and wraps all mutations in `undo_record`.

### 4. Extended Live Editing (`word_live_replace_text`, `word_live_manage_images`, `word_live_manage_footnotes`, `word_live_manage_hyperlinks`)
- **>255-Character Find & Replace Across All Stories (`word_live_replace_text`):** Bypasses Word COM's 255-character `Find.Execute` limit using safe `Range.Text` chunking and searches across all `doc.StoryRanges` (body, headers, footers, footnotes, and textboxes).
- **Live Image Management (`word_live_manage_images`):** List inline and floating pictures with dimensions (`cm` and `pt`), surrounding paragraph text, and caption status (`has_caption`), or resize (`width_cm`/`height_cm`, `lock_aspect_ratio`) and delete by index.
- **Live Footnotes & Hyperlinks (`word_live_manage_footnotes`, `word_live_manage_hyperlinks`):** List, add, update, and delete footnotes (with explicit `fn.Range.Text` chunked writing and `reference_paragraph` context) and external/internal hyperlinks (`address` and `sub_address`).
- **Multi-Column Section Layout (`word_live_set_page_layout`):** Configure per-section column count (`columns`), column gap (`column_spacing_inches`, defaulting to `0.25` in for 2-column IEEE formatting), and column divider lines (`line_between_columns`).
- **Live-Only Profile (`MCP_LIVE_ONLY`):** Set `MCP_LIVE_ONLY=true` (accepts `1`, `true`, `yes`) to register only the 56 live Word tools (`word_live_*` and `word_screen_capture`), cutting MCP schema token overhead and preventing accidental calls to disk-only `python-docx` tools while documents are open in Word or SharePoint.
- **Token-Efficient Inspection & Table Cell Metadata (`word_live_get_paragraph_format`, `word_live_get_page_text`):** Filter output with `fields`, `omit_defaults=true`, and `text_preview_chars`; automatically detect table cells (`in_table`, `table_index`, `row`, `col`, `is_row_end_mark`) on `\u0007` or `include_table_info=true`; and track cross-page paragraph splits via `continues_from_prev_page` and `continues_to_next_page`.
- **Unified 1-Based Indexing & Multi-Level List Stability (`word_live_insert_paragraphs`, `word_live_apply_list`):** `word_live_insert_paragraphs` now uses 1-based `target_paragraph_index` by default (`index_base=1`, with `index_base=0` for legacy compatibility) and preserves forward order for `position="before"`; `word_live_apply_list` configures outline `ListLevels` safely for `level >= 1`; COM exceptions return structured JSON (`error`, `hresult`, `context`, `suggestion`).
- **High-Throughput Batch Execution & Bulk Comment Cleanup (`word_live_format_text`, `word_live_set_paragraph_spacing`, `word_live_delete_comment`):** Execute lists of formatting or spacing `operations` in a single `undo_record` with `app.ScreenUpdating = False` guard (supporting `start`/`end`, `start_paragraph`/`end_paragraph`, and `find_text` targets), and delete multiple (`comment_indices`) or all (`delete_all=True`) comments in one atomic step.
- **Complete Academic & IEEE Layout Suite (`word_live_manage_sections`, `word_live_add_page_numbers`, `word_live_add_header_footer`, `word_live_set_paragraph_spacing`):** Inspect, insert, or delete section breaks (`keep_only`), configure per-section Roman/Arabic page numbering with restart/removal, build letterheads with unlinked headers and logo images (`header_image_path`), and set ruler indents (`cm`, negative hanging indent), tab stops with leaders, and smart line-spacing multipliers (`<= 5.0` auto-converted to `line_spacing * 12` pt).
- **Advanced Tables, Shapes & Visual Inspection (`word_live_format_table`, `word_live_modify_table`, `word_live_manage_shapes`, `word_live_get_paragraph_format`):** Control repeating header rows, row page breaks, per-side borders (excluding diagonal X-borders unless explicitly requested), `cell_bold` wildcards (`row=0` / `col=0`), batch table formatting (`operations` in one `undo_record` with `ScreenUpdating` suppression), cell padding/vertical alignment, in-cell images (`insert_image_in_cell`), nested tables (`add_nested_table`), floating textbox/shape cleanup (`word_live_manage_shapes`), plus `font_color`, `left_indent_pt`, `first_line_indent_pt` (including negative hanging indents), custom `tab_stops`, and accurate `list_type` inspection.
- **v2.1 Precision & Workflow Hardening:**
  - `word_live_find_text` advances search ranges strictly forward (`SetRange(found_end, doc_end)` with `Wrap=0`) and stops if `found_end <= prev_end` to prevent repeated offset matches.
  - `word_live_insert_text` and `word_live_replace_text` convert `^l` tokens into Word soft line breaks (`\x0b`) prior to control-character checks while keeping `\x07` blocked.
  - `word_live_setup_heading_numbering` adds optional Level 3 (`h3_*`) support, `trailing_character` (`"tab"`, `"space"`, `"none"`) so centered chapter headings stay centered, and `PageBreakBefore` preservation.
  - `word_live_add_table` accepts `style=None` in both Python and MCP schemas, and `word_live_insert_image` defaults to `own_paragraph=True` so images placed at non-empty paragraphs get their own paragraph above the text.
- **v2.2 Complete Equation Suite & Field Hardening:**
  - **OMML Equation Suite (`word_live_manage_equations` & upgraded `word_live_insert_equation`):** List, update, delete, or convert `doc.OMaths` back to plain text (`word_live_manage_equations`); normalize Unicode math symbols (`−`, `⁻¹`, `ⁿ`, `₀..₉`, `½`, `∑`, `√`, `∞`, `≤`, `≥`, `≠`, `×`, `·`) prior to `OMath.BuildUp()`; convert inline math substrings in place (`find_text`); format IEEE numbered equations (`equation_number="(1)"` with center + right tab stops); and batch-convert equations via `operations` in a single `undo_record`.
  - **Table Batch & `set_range` Safety (`word_live_modify_table`):** Added batch `operations` + `suppress_screen_update` in one `undo_record`, and guarded `set_range` against `None` rows/cells (`'NoneType' object is not iterable`).
  - **Direct TOC/TOF Lifecycle (`word_live_insert_toc`):** Added `action="insert"|"list"|"delete"|"replace"` and `toc_index` directly on `doc.TablesOfContents` / `doc.TablesOfFigures` so deleting or replacing TOCs/TOFs avoids locked-range errors.
  - **Style Outline, Formatting & Paragraph Insertion (`word_live_manage_style`, `word_live_format_text`, `word_live_insert_paragraphs`):** Added `outline_level`, `trailing_character`, `number_position_cm`, `text_position_cm`, and `tab_stops` to `word_live_manage_style`; added `whole_word`, `PageBreakBefore` preservation, and unnumbered list cleanup to `word_live_format_text`; and fixed `word_live_insert_paragraphs(position="after")` so mid-document insertions always append a clean `\r` break.
  - **Parameter Consistency, Filters & Page Capture (`word_live_find_text`, `word_live_get_paragraph_format`, `word_screen_capture`):** Added `find_text` alias (`search_text=None` accepted) on `word_live_find_text`, `exclude_tables` and `styles` filters on `word_live_get_paragraph_format`, and `page` navigation on `word_screen_capture`.
- **v2.3.0 Stability & Capture Hardening:**
  - **Preset Line-Spacing Protection (`word_live_set_paragraph_spacing`):** Preset `line_spacing_rule` values (`"single"`, `"1.5"`/`"1.5_lines"`, `"double"`) set only `LineSpacingRule` and ignore numeric `line_spacing` (e.g., `line_spacing=1`) in both single-call and batch `operations` modes, preventing Word from collapsing paragraph lines to `1.0 pt`.
  - **Serialized & Multi-Page Screenshots (`word_screen_capture`):** Added a module-level `threading.Lock` (`_CAPTURE_LOCK`) with a brief UI repaint pause after `Selection.GoTo` so concurrent calls never race on window navigation, plus `pages: Optional[list[int]]` for sequential multi-page captures in one call (`_p{n}` output suffixes).
  - **Defensive Open-Document Enumeration (`word_live_list_open`, `find_document`):** Added `collect_open_documents` fallback (indexed `Documents(i)` -> direct iteration -> `ActiveDocument` deduplicated by path/name) so `/Automation -Embedding` and Compatibility Mode proxies recover open documents instead of failing with `<unavailable>`.
  - **Existing List Template Geometry Updates (`word_live_manage_style`):** Updating `trailing_character`, `number_position_cm`, or `text_position_cm` now modifies an existing linked `ListTemplate`/`ListLevel` even when `enable_numbering` is omitted, and returns explicit `warnings` when applied to an unnumbered style.
- **v2.3.1 Structural Acceleration & Compact Readback:**
  - **All-in-One Heading Numbering (`word_live_setup_heading_numbering`):** Added per-level `h*_number_style` (`arabic`, `uppercase_letter`, `lowercase_letter`, `uppercase_roman`, `lowercase_roman`), `h*_number_position_cm`/`h*_text_position_cm` (with `LinkToListTemplate` and `ParagraphFormat` indent sync while preserving `OutlineLevel` and `PageBreakBefore`), and delimiter-safe `strip_letter_prefixes` (strips `"A. "`, `"b) "`, `"II. "` without touching words like `"A Study Case"` or `"API Gateway"`).
  - **Reliable Multilevel Continuation (`word_live_apply_list`):** When `list_type="multilevel"` and `continue_previous=True`, scans backward to reuse the preceding compatible `ListTemplate` (falling back with a warning if none exists), honors explicit `start_at`, and accepts `number_position_cm`, `text_position_cm`, and `trailing_character`.
  - **Batch Paragraph Insertion & Deletion (`word_live_insert_paragraphs`, `word_live_delete_text`):** Added batch `operations` (plus `paragraph_indices` on `word_live_delete_text`) with full pre-mutation validation, single `undo_record`, `ScreenUpdating` suppression restored in `finally`, descending execution order (`"after"` before `"before"` at equal indices on insert; overlapping interval merge and final-paragraph protection on delete).
  - **Empty Paragraph Cleanup (`word_live_replace_text`):** Added `delete_empty_paragraph=True` to delete main-body paragraphs left empty after replacements (e.g., removing `^m` manual page breaks) in descending order while skipping table cells, section breaks (`\x0c`), the final document paragraph, and Track Changes mode (with warning).
  - **Compact Format Preset & Tab Stop Deduplication (`word_live_get_paragraph_format`):** Added `compact=True` (enables `omit_defaults=True`, 50-char default preview, and concise structural preset excluding `tab_stops` unless requested via `fields`) and deduplicated identical `tab_stops` by `(round(pos, 2), alignment, leader)`.
- **v2.4.0 Fast XML Audit & Image Management Stage A:**
  - **In-Memory Structural Audit (`word_live_audit_document`):** Reads Flat-OPC XML directly from `doc.WordOpenXML` via `lxml` without touching disk (works for unsaved `Document1` and SharePoint/OneDrive files). Reports sections, fonts/sizes, non-black text/shading/highlight colors, table widths and `tblHeader` status, image widths/crops, and layout warnings (`131` total tools / `56` live tools).
  - **WordOpenXML Fast-Paths (`word_live_diagnose_layout`, `word_live_get_paragraph_format`):** Parses `WordOpenXML` and `styles.xml` inheritance in a single IPC call (`engine="xml"`) with automatic COM fallback (`engine="com_fallback"`) when XML is unavailable or live-only fields (`runs`, `list_string`, `char_start`, `char_end`) are requested; suppresses false-positive `page_break_before_misuse` warnings on `TOC Heading`.
  - **Image Stage A Suite (`word_live_manage_images`):** Extended `list` with original size, crop (`pt`/`cm`), rotation, wrap type, title/alt text, approximate DPI, and `exceeds_content_width`; added `crop` (cm, percent 0–90, and non-destructive `trim_whitespace` via Pillow), `set_layout` (wrap/alignment/position/`z_order` with automatic inline <-> floating conversion and `new_image_index`), `replace`, `reset` (with optional `reset_size`), and `set_alt_text`.
- **v2.5.0 Complete Image Suite Stage B & XML Polish:**
  - **Image Stage B & Batch Mode (`word_live_manage_images`):** Added `rotate` and `flip` (COM for floating shapes, `r:embed`-targeted Pillow transform for inline images with `keep_inline=True`, or conversion when `keep_inline=False`), `adjust` (`brightness`, `contrast`, `color_mode`, `transparent_color`), `style` (border color/width/dash, shadow, glow, soft edge with per-effect COM warnings), `extract` (exact `r:embed` export with optional `apply_crop`), `compress` (downscale-only to `max_dpi`, `bake_crop`, alpha-safe PNG/JPEG, `skip_if_smaller`), plus batch `operations`, `apply_to_all`, and `suppress_screen_update` inside a single `undo_record` (`131` total tools / `56` live tools).
  - **Minor `v2.4.0` Polishes:** Inherited `<w:tblStyle>` metadata/spacing on synthetic `is_row_end_mark` rows in `word_xml.py`, and cleared inherited `PageBreakBefore` on newly added tables in `word_live_add_table` without calling `doc.Styles` when `style=None`.

### Local Fork `mcp_config.json` Example

```json
{
  "mcpServers": {
    "word-live": {
      "command": "D:/word-mcp-live-AnxerConfig/.venv/Scripts/python.exe",
      "args": ["D:/word-mcp-live-AnxerConfig/word_mcp_server.py"],
      "env": {
        "MCP_AUTHOR": "Your Name",
        "MCP_AUTHOR_INITIALS": "YN",
        "MCP_LIVE_ONLY": "true"
      }
    }
  }
}
```

### Example Prompts (Fork Workflows)

```text
"Configure Heading 1 with Times New Roman 14pt bold, centered, and automatic 'BAB ' numbering"
"Add dynamic captions ('Gambar') below every uncaptioned image in the open document"
"Insert a Table caption above the last table using manual chapter_number=2 and start_number=1"
"Insert a List of Figures ('Gambar') at the cursor and refresh all fields and TOCs"
"Replace a 400-character disclaimer across the body, headers, and textboxes"
"List all images without captions and resize image 1 to 12 cm wide"
```

## Quick Start

```bash
pip install word-mcp-live
```

Or install from source:

```bash
git clone https://github.com/ykarapazar/word-mcp-live.git
cd word-mcp-live
pip install -e .
```

## Client Installation

<details open>
<summary><b>Claude Desktop</b></summary>

Add to your `claude_desktop_config.json`:

```json
{
  "mcpServers": {
    "word": {
      "command": "uvx",
      "args": ["word-mcp-live"],
      "env": {
        "MCP_AUTHOR": "Your Name",
        "MCP_AUTHOR_INITIALS": "YN"
      }
    }
  }
}
```

</details>

<details>
<summary><b>Claude Code</b></summary>

Add to your `.mcp.json`:

```json
{
  "mcpServers": {
    "word": {
      "command": "uvx",
      "args": ["word-mcp-live"],
      "env": {
        "MCP_AUTHOR": "Your Name",
        "MCP_AUTHOR_INITIALS": "YN"
      }
    }
  }
}
```

</details>

<details>
<summary><b>Cursor</b></summary>

**One-click:** Click the install button at the top of this page.

**Manual:** Add to `~/.cursor/mcp.json`:

```json
{
  "mcpServers": {
    "word": {
      "command": "uvx",
      "args": ["word-mcp-live"],
      "env": {
        "MCP_AUTHOR": "Your Name",
        "MCP_AUTHOR_INITIALS": "YN"
      }
    }
  }
}
```

</details>

<details>
<summary><b>VS Code / Copilot</b></summary>

**One-click:** [Install in VS Code](vscode:mcp/install?%7B%22name%22%3A%20%22word%22%2C%20%22command%22%3A%20%22uvx%22%2C%20%22args%22%3A%20%5B%22word-mcp-live%22%5D%7D)

**Manual:** Add to your VS Code `settings.json`:

```json
{
  "mcp": {
    "servers": {
      "word": {
        "command": "uvx",
        "args": ["word-mcp-live"],
        "env": {
          "MCP_AUTHOR": "Your Name",
          "MCP_AUTHOR_INITIALS": "YN"
        }
      }
    }
  }
}
```

</details>

<details>
<summary><b>Windsurf</b></summary>

Add to `~/.codeium/windsurf/mcp_config.json`:

```json
{
  "mcpServers": {
    "word": {
      "command": "uvx",
      "args": ["word-mcp-live"],
      "env": {
        "MCP_AUTHOR": "Your Name",
        "MCP_AUTHOR_INITIALS": "YN"
      }
    }
  }
}
```

</details>

<details>
<summary><b>OpenAI Codex (CLI, desktop app, IDE)</b></summary>

```bash
codex mcp add word --env MCP_AUTHOR="Your Name" -- uvx word-mcp-live
```

Or add to `~/.codex/config.toml`:

```toml
[mcp_servers.word]
command = "uvx"
args = ["word-mcp-live"]
startup_timeout_sec = 60
tool_timeout_sec = 120

[mcp_servers.word.env]
MCP_AUTHOR = "Your Name"
```

In the desktop app: Settings → MCP servers → Add server. On Windows, run Codex natively, not under WSL — live tools need native Windows.

</details>

<details>
<summary><b>Docker</b></summary>

```json
{
  "mcpServers": {
    "word": {
      "command": "docker",
      "args": ["run", "-i", "--rm", "ghcr.io/ykarapazar/word-mcp-live"],
      "env": {
        "MCP_AUTHOR": "Your Name",
        "MCP_AUTHOR_INITIALS": "YN"
      }
    }
  }
}
```

> Note: Docker mode supports cross-platform tools only. Live editing requires a native (non-Docker) install on Windows or macOS with Word running.

</details>

> **`MCP_AUTHOR`** sets your name on tracked changes and comments (default: `"Author"`). **`MCP_AUTHOR_INITIALS`** sets comment initials.

## Two Modes

|  | Works everywhere | Live editing (Word open) |
|---|---|---|
| **What it does** | Create and edit saved .docx files | Edit documents live while you work in Word |
| **Platform** | Windows, macOS, Linux | Windows (COM) and macOS (JXA) |
| **Undo** | File-level saves | Per-action Ctrl+Z (Windows); per-operation undo (macOS) |
| **Best for** | Batch processing, document generation | Interactive editing, formatting, review |

Both modes work together. The AI picks the right one for the task.

### macOS Live Editing (New in v1.5.0)

Live tools now work on macOS via JavaScript for Automation (JXA). Same tool names, same parameters — the server detects your platform and uses the right automation backend.

| Feature | Windows | macOS |
|---------|---------|-------|
| Text read/write/find/replace | COM | JXA |
| Formatting (bold, font, style) | COM | JXA |
| Track changes & revisions | COM | JXA |
| Comments (add, delete, list) | COM | JXA |
| Tables (add, read, modify rows/cells) | COM | JXA |
| Page layout, headers, bookmarks | COM | JXA |
| Table formatting (`word_live_format_table`) | COM | Not available |
| Images, multi-paragraph insert | COM | Not available |
| Equations, cross-references | COM | Not available |
| Snapshot diff/status, document properties | COM | Not available |
| Threaded comment replies | COM | Not available |
| Comment resolve/unresolve | COM | Not available |
| Undo history inspection | COM | Not available |
| Watermarks | COM | Not available |

## Configuration

| Variable | Default | Description |
|----------|---------|-------------|
| `MCP_AUTHOR` | `"Author"` | Author name for tracked changes and comments |
| `MCP_AUTHOR_INITIALS` | `""` | Author initials for comments |
| `MCP_LIVE_ONLY` | `""` | Set `"true"`, `"1"`, or `"yes"` to register only the 55 live Word tools |
| `MCP_TRANSPORT` | `stdio` | Transport type: `stdio`, `sse`, or `streamable-http` |
| `MCP_HOST` | `0.0.0.0` | Host to bind (for SSE/HTTP transports) |
| `MCP_PORT` | `8000` | Port to bind (for SSE/HTTP transports) |

For remote deployment, see [RENDER_DEPLOYMENT.md](RENDER_DEPLOYMENT.md).

## Example Prompts

Just tell the AI what you want in plain language:

```
"Draft a contract with tracked changes so my colleague can review"
"Format all headings as Cambria 13pt bold and add automatic numbering"
"Add a comment on paragraph 3 asking about the deadline"
"Find every mention of 'ABC Corp' and replace with 'XYZ Ltd' as a tracked change"
"Set the page to A4 landscape with 2cm margins"
"Insert a table of contents based on the document headings"
"Add page numbers in the footer and our company name in the header"
"Insert a cross-reference to Heading 2 in paragraph 5"
```

## Usage Examples

### Example 1: Read a document (cross-platform)

**Tool call:** `get_document_text`
```json
{ "filename": "C:/Documents/report.docx" }
```
**Expected output:**
```json
{
  "status": "success",
  "paragraphs": [
    {"index": 0, "text": "Quarterly Report", "style": "Heading 1"},
    {"index": 1, "text": "Revenue increased by 15% compared to Q3.", "style": "Normal"},
    {"index": 2, "text": "Key Metrics", "style": "Heading 2"}
  ],
  "total_paragraphs": 3
}
```

### Example 2: Live editing with tracked changes (Windows)

**Tool call:** `word_live_replace_text`
```json
{
  "filename": "report.docx",
  "find_text": "ABC Corporation",
  "replace_text": "XYZ Ltd",
  "match_case": true,
  "replace_all": true,
  "track_changes": true
}
```
**Expected output:**
```json
{
  "status": "success",
  "replacements": 4,
  "message": "Replaced 4 occurrences (tracked changes enabled)"
}
```
The replacements appear as tracked changes in Word with strikethrough on "ABC Corporation" and underline on "XYZ Ltd".

### Example 3: Add a comment anchored to text (cross-platform)

**Tool call:** `add_comment`
```json
{
  "filename": "C:/Documents/contract.docx",
  "target_text": "payment within 30 days",
  "comment_text": "Should we extend this to 45 days?",
  "author": "Jane Smith"
}
```
**Expected output:**
```json
{
  "status": "success",
  "message": "Comment added by Jane Smith on 'payment within 30 days'"
}
```
The comment appears in Word's Review panel, anchored to the specified text.

## Tool Reference

**130 tools** across two modes — see the [complete tool reference](TOOLS.md) for details.

| Category | Count |
|----------|-------|
| Cross-platform (python-docx) | 75 |
| Windows Live (COM automation) | 55 (54 `word_live_*` + `word_screen_capture`) |
| macOS Live (JXA automation) | 32 (of the 55 live tools) |

## Requirements

- **Python 3.11+**
- `python-docx`, `fastmcp`, `msoffcrypto-tool` (installed automatically)
- **Windows Live tools:** Windows 10/11 + Microsoft Word + `pywin32` (installed automatically)
- **macOS Live tools:** macOS + Microsoft Word for Mac (uses built-in JXA — no extra dependencies)

> The cross-platform tools work without Word installed — only python-docx is needed.

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md) for development setup, code style, and how to add new tools.

Found a bug? [Open an issue](https://github.com/ykarapazar/word-mcp-live/issues/new?template=bug_report.md).
Have an idea? [Request a feature](https://github.com/ykarapazar/word-mcp-live/issues/new?template=feature_request.md).

## Acknowledgments

Built on top of [GongRzhe/Office-Word-MCP-Server](https://github.com/GongRzhe/Office-Word-MCP-Server) by GongRzhe (MIT License).

Additional libraries: [python-docx](https://python-docx.readthedocs.io/) &middot; [FastMCP](https://github.com/modelcontextprotocol/python-sdk) &middot; [pywin32](https://github.com/mhammond/pywin32)

## Privacy

This server runs entirely on your local machine. No data is collected, transmitted, or stored. See the full [Privacy Policy](PRIVACY.md).

## Support

- **Bug reports:** [Open an issue](https://github.com/ykarapazar/word-mcp-live/issues/new?template=bug_report.md)
- **Feature requests:** [Request a feature](https://github.com/ykarapazar/word-mcp-live/issues/new?template=feature_request.md)
- **Discussions:** [GitHub Discussions](https://github.com/ykarapazar/word-mcp-live/discussions)

## License

MIT License — see [LICENSE](LICENSE) for details.

## Star History

<a href="https://star-history.com/#ykarapazar/word-mcp-live&Date">
 <picture>
   <source media="(prefers-color-scheme: dark)" srcset="https://api.star-history.com/svg?repos=ykarapazar/word-mcp-live&type=Date&theme=dark" />
   <source media="(prefers-color-scheme: light)" srcset="https://api.star-history.com/svg?repos=ykarapazar/word-mcp-live&type=Date" />
   <img alt="Star History Chart" src="https://api.star-history.com/svg?repos=ykarapazar/word-mcp-live&type=Date" />
 </picture>
</a>

<!-- mcp-name: io.github.ykarapazar/word-mcp-live -->
