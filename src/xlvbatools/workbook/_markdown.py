"""Markdown report rendering for workbook data dumps."""

from __future__ import annotations

from typing import Any


def get_column_letter(col_idx: int) -> str:
    """Convert a 1-based column index to Excel column letter(s)."""
    result = ""
    while col_idx > 0:
        col_idx, remainder = divmod(col_idx - 1, 26)
        result = chr(65 + remainder) + result
    return result


def sanitize_markdown_cell(text: Any) -> str:
    """Sanitize text for insertion into a markdown table cell."""
    if text is None:
        return ""
    text_str = str(text)
    text_str = text_str.replace("|", "\\|")
    text_str = text_str.replace("\r\n", "<br>").replace("\n", "<br>").replace("\r", "<br>")
    return text_str


def render_markdown(dump_data: dict[str, Any], max_rows: int) -> str:
    """
    Render dump data as a rich, agent-readable Markdown document.

    Includes metadata, named ranges with scope, per-sheet grids with
    row/column headers, error highlights, formula annotations, shapes tables,
    and a separate formula listing.
    """
    lines: list[str] = []
    metadata = dump_data.get("metadata", {})
    lines.append(f"# Workbook Data Dump: {metadata.get('workbook', '?')}")
    lines.append(f"- **Generated At**: {metadata.get('timestamp', '?')}")
    lines.append("- **Sheets Processed**: " + ", ".join(metadata.get("sheets_processed", [])))
    lines.append("\n---\n")

    nr = dump_data.get("named_ranges", {})
    if nr:
        lines.append("## Named Ranges")
        lines.append("| Name | Scope | Refers To | Evaluated Value |")
        lines.append("|---|---|---|---|")
        for name, info in sorted(nr.items()):
            ref = sanitize_markdown_cell(info.get("refers_to") or "")
            scope = sanitize_markdown_cell(info.get("scope") or "Workbook")
            val = sanitize_markdown_cell(str(info.get("value"))) if info.get("value") is not None else ""
            if info.get("error"):
                val = f"**❌ {sanitize_markdown_cell(info['error'])}**"
            lines.append(f"| {sanitize_markdown_cell(name)} | {scope} | `{ref}` | {val} |")
        lines.append("\n---\n")

    for sheet_name, sheet_data in dump_data.get("sheets", {}).items():
        lines.append(f"## Sheet: {sheet_name}")

        if "error" in sheet_data:
            lines.append(f"**Error**: {sheet_data['error']}\n")
            continue

        bounds = sheet_data.get("bounds", {})
        cells = sheet_data.get("cells", {})

        if bounds.get("r_count", 0) == 0:
            lines.append("*(This sheet is empty)*\n")
            continue

        lines.append(f"- **Used Range**: {bounds.get('address', '?')} "
                     f"({bounds.get('r_count', 0)} rows, {bounds.get('c_count', 0)} columns)")
        lines.append(f"- **Total Non-Empty Cells**: {len(cells)}")

        errors = sheet_data.get("errors_found", [])
        if errors:
            lines.append(f"- **🚨 Errors Detected**: **{len(errors)} cells contain errors**")
            lines.append("")
            lines.append("### 🚨 Cell Errors Detected")
            lines.append("| Cell | Value | Formula |")
            lines.append("|---|---|---|")
            for addr in sorted(errors):
                info = cells.get(addr, {})
                form_str = f"`{sanitize_markdown_cell(info.get('formula', ''))}`" if info.get("formula") else ""
                lines.append(f"| {addr} | **❌ {info.get('error_type', '?')}** | {form_str} |")
            lines.append("")
        else:
            lines.append("")

        shapes = sheet_data.get("shapes", [])
        if shapes:
            lines.append("### 🎛️ Interactive Controls & Buttons")
            lines.append("| Shape Name | Type | Label / Text | Text Accessor | Linked Macro (OnAction) | Linked Cell |")
            lines.append("|---|---|---|---|---|---|")
            for shape in shapes:
                lines.append(
                    f"| {sanitize_markdown_cell(shape['name'])} | {sanitize_markdown_cell(shape['type'])} "
                    f"| {sanitize_markdown_cell(shape['text'])} "
                    f"| `{sanitize_markdown_cell(shape.get('text_accessor', ''))}` "
                    f"| `{sanitize_markdown_cell(shape['on_action'])}` | `{sanitize_markdown_cell(shape['linked_cell'])}` |"
                )
            lines.append("")

        r_start = bounds.get("r_start", 1)
        c_start = bounds.get("c_start", 1)
        r_count = bounds.get("r_count", 0)
        c_count = bounds.get("c_count", 0)

        if r_count <= max_rows:
            grid = [["" for _ in range(c_count)] for _ in range(r_count)]
            formulas_in_grid = {}

            for addr, cell in cells.items():
                r_idx = cell["row"] - r_start
                c_idx = cell["col"] - c_start

                text = cell.get("text", "")
                if cell.get("is_error"):
                    grid[r_idx][c_idx] = f"**❌ {cell['error_type']}**"
                elif cell.get("formula"):
                    formulas_in_grid[addr] = cell["formula"]
                    sanitized = sanitize_markdown_cell(text)
                    grid[r_idx][c_idx] = f"*{sanitized}*" if sanitized else ""
                else:
                    grid[r_idx][c_idx] = sanitize_markdown_cell(text)

            headers = [""] + [get_column_letter(c) for c in range(c_start, c_start + c_count)]
            lines.append("| " + " | ".join(headers) + " |")
            lines.append("| " + " | ".join(["---"] * len(headers)) + " |")

            for r in range(r_count):
                row_label = str(r_start + r)
                row_cells = [row_label] + grid[r]
                lines.append("| " + " | ".join(row_cells) + " |")

            lines.append("\n*Note: Italicized cells contain formulas.*\n")
        else:
            lines.append(
                f"*(Grid table omitted because row count {r_count} "
                f"exceeds maximum limit of {max_rows})*\n"
            )

        formula_cells = {addr: info for addr, info in cells.items() if info.get("formula")}
        if formula_cells:
            lines.append(f"### Formulas in '{sheet_name}'")
            lines.append("| Cell | Value | Formula |")
            lines.append("|---|---|---|")
            for addr in sorted(formula_cells.keys()):
                info = formula_cells[addr]
                val_str = sanitize_markdown_cell(info.get("text", ""))
                form_str = f"`{sanitize_markdown_cell(info['formula'])}`"
                lines.append(f"| {addr} | {val_str} | {form_str} |")
            lines.append("")
        else:
            lines.append("*(No formulas found in this sheet)*\n")

        lines.append("\n---\n")

    return "\n".join(lines)
