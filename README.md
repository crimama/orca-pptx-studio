# Office Studio for Orca

View and edit PowerPoint (`.pptx`, `.pptm`, `.ppsx`, `.potx`), Word (`.docx`, `.docm`), and Excel (`.xlsx`, `.xlsm`) files directly inside Orca tabs with lossless OOXML saving.

## Features

### PowerPoint (`.pptx`, `.pptm`, `.ppsx`, `.potx`)
- **WYSIWYG Canvas**: Click to select, drag with center snap guides, 8-handle resize, arrow-key nudge (`Shift+Arrow`), and cross-slide copy/paste (`Ctrl/Cmd+C`, `Ctrl/Cmd+V`).
- **Rich Insert Tools**: Text boxes, 10 preset shapes (rectangle, rounded rect, ellipse, triangle, diamond, arrows, chevron, hexagon), connector arrows, 3×3 tables (with add/delete row & column), and local image embedding.
- **Formatting & Backgrounds**: Font family, size, bold, italic, underline, strikethrough, bullets, horizontal & vertical alignment, text/fill/stroke colors, fill opacity, stroke width & dash style, rotation, z-order, slide centering, and slide background color.
- **Slides & Presentation**: Thumbnail rail (add, reorder, duplicate, hide, delete), speaker notes editor, find (`Ctrl/Cmd+F`), presentation mode (`F5`), and Undo/Redo (`Ctrl/Cmd+Z`).
- **Large Deck Ready**: Uses cached Blob URLs instead of base64 HTML inlining, avoiding markup size blowup on image-heavy presentations.

### Word (`.docx`, `.docm`)
- **Document View & Outline**: Heading-based TOC sidebar, style inheritance from `word/styles.xml`, embedded images, and tables.
- **Lossless Editing**: Double-click any paragraph or table cell to edit inline; switch heading styles (`Normal`, `Heading 1/2/3`), font size, bold/italic/underline, alignment, text color; insert/delete paragraphs, tables, and table rows.

### Excel (`.xlsx`, `.xlsm`)
- **Multi-Sheet Grid & Formula Bar**: Sheet tabs (switch, add, double-click rename, delete), merged cells, cell styles/number formatting, and `fx` formula bar.
- **Cell & Formula Editing**: Edit text, numbers, booleans, and formulas (`=SUM(...)`, `=AVERAGE(...)`, `=MIN(...)`, `=MAX(...)`, `=COUNT(...)`, arithmetic) with live preview, row insert/delete, cross-sheet find (`Ctrl/Cmd+F`), and Undo/Redo.

## Installation

In Orca Desktop (**Settings → Plugins**) or via CLI:

```bash
orca plugin install crimama/orca-pptx-studio
```

To update an existing installation:

```bash
orca plugin update crimama.pptx-studio
```

## Development & Tests

```bash
node --test index.test.mjs
orca plugin validate . --json
orca plugin check . --json
```

## License

MIT. Bundles [JSZip](https://stuk.github.io/jszip/) (MIT).
