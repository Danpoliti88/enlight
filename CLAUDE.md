# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Repository Purpose

Single-purpose Python utility that generates a Hebrew-language Excel workbook comparing two project financing alternatives: bank project loan (הלוואה בנקאית פרויקטלית) vs. public bond issuance (אג"ח ציבורי).

## Running the Script

```bash
pip install openpyxl
python claude/create_financing_comparison.py
```

Output is written to `claude/debt_financing_comparison.xlsx`.

## Architecture

Everything lives in `claude/create_financing_comparison.py` (~555 lines). The script is purely procedural:

1. **Color/font constants** (top of file) — defines the cell color palette (input cells = light blue, formula cells = white, headers = dark blue, underwriters section = green, bonds section = orange) and font styles.
2. **Styling helpers** (`style_cell`, `make_input`, `make_formula`, `make_label`, `make_section_header`, `make_subtotal_row`) — thin wrappers around openpyxl cell styling. All Hebrew text uses `readingOrder=2` for RTL alignment.
3. **`build_comparison_sheet(wb)`** — the main function; builds the entire worksheet row by row. Sections in order:
   - Summary comparison table (rows 6–14)
   - Financing parameters (rows 15–19)
   - Underwriters & fees / Legal / Accounting / Staffing (rows 20–55)
   - Cost summary + color-code legend (rows 57–63)
4. **Entry point** — calls `build_comparison_sheet`, configures print layout (landscape, frozen panes at B14), and saves the workbook.

## Key Convention

Input cells (user-editable) use light blue fill. Formula cells use white fill with calculated values. When modifying the sheet, maintain this distinction so end-users know which cells to edit.
