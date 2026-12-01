# Academic table rules

Avoid decorative or product-dashboard table styling. Do not add colored headers, gradients, cards, accent fills, zebra striping, or ornamental icons unless the supplied reference explicitly requires them and the user asks for fidelity.

## Three-line tables

Use a three-line table when the template or user requires it.

- No background fill in header or body cells.
- No vertical borders.
- No body-row horizontal gridlines.
- One top border, one border below the header row, and one bottom border.
- Match the reference's line weights exactly; if the reference cannot be measured, use a visually stronger top/bottom line and a lighter header separator.
- Repeat the header row when the table spans pages.
- Keep the caption outside the table and adjacent to it.
- Copy the reference's font, size, paragraph spacing, and alignment. Do not assume all three-line-table body text is centered if the reference uses semantic alignment.
- When building with `scripts/word_report.ps1`, pass `"style": "three-line"` on the `table` block to apply 1.5pt top/bottom rules, a 0.75pt header separator, bold header text, unshaded cells, content-aware column widths, `HeadingFormat`, and `AllowBreakAcrossPages = 0`. Avoid setting cell-level `KeepWithNext`/`KeepTogether` flags across every row by default so Word does not show left-margin black squares (`▪`); pass `"keep_together": true` only when a small table truly needs explicit keep-with-next protection.

## Unnumbered 1×1 code container boxes

When presenting source code snippets, use `kind: "code"` (an unnumbered 1×1 Word table acting as a code frame) rather than a numbered academic data table:

- Do **not** add a `表x-x` table caption above a code box; keep data-table numbering independent.
- Use a single thin outer border (`0.75pt`, `#D0D7DE`), subtle VS Code Light+ surface tint (`#F8F9FA`), `AllowBreakAcrossPages = 0`, and VS Code Default Light+ syntax colors (`Consolas` 8.5pt + `微软雅黑`).
- Keep `KeepWithNext = 0`, `KeepTogether = 0`, and `OutlineLevel = 10` on all code lines inside the cell.

## When the user says not to use three-line tables

Use a plain table with:

- no background color or shading anywhere;
- all cell text horizontally centered;
- all cell text vertically centered;
- consistent plain borders copied from the template, or thin black/gray grid borders when the template has no model;
- no decorative header treatment, zebra striping, icons, badges, or callout styling.

The user's explicit request overrides the template's table style.

## Structural safety

- Preserve merged cells, widths, row heights, cell margins, and repeating headers when filling an existing template table.
- Never rebuild a strict template table just to change its text.
- Do not use fixed row heights that clip content; when the template has fixed heights, shorten content or verify Word expansion behavior before changing them.
- Center text vertically through Word cell properties, not by adding blank paragraphs.

## QA

Inspect table XML and rendered pages. Confirm:

- no unexpected `w:shd` fill remains;
- expected borders are present and forbidden borders absent;
- horizontal and vertical alignment match the selected mode;
- text wraps without clipping;
- captions remain attached;
- multi-page tables repeat headers and do not lose their bottom border.
