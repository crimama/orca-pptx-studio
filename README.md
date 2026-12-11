# PPTX Studio for Orca

View and edit PowerPoint (`.pptx`, `.pptm`, `.ppsx`, `.potx`) presentations directly inside Orca editor tabs with lossless OOXML saving.

## Features

- **WYSIWYG Canvas Editing**: Click to select, drag to move, resize via 8 handles, nudge with arrow keys (`Shift+Arrow` for larger steps).
- **Inline Text & Table Editing**: Double-click any shape or table cell to edit text directly on the slide while preserving original run and paragraph formatting.
- **Formatting & Shapes**: Add text boxes and shapes (`rect`, `roundRect`, `ellipse`), change font size, bold, italic, underline, alignment, text/fill/stroke colors, z-order, duplicate, and delete.
- **Slide Management**: Left thumbnail sidebar to reorder, add blank slides, duplicate, hide/unhide, and delete slides.
- **Speaker Notes, Find & Present Mode**: Edit speaker notes, search across slides/tables/notes (`Ctrl/Cmd+F`), present full-screen (`F5`), and Undo/Redo (`Ctrl/Cmd+Z` / `Ctrl/Cmd+Shift+Z`).
- **Lossless & Fast Saving**: Runs completely offline in Orca's `sandboxed-ui` isolated frame with Blob URL media caching (no base64 markup bloat on large decks) and writes back only modified XML parts to the original ZIP archive.

## Installation

In Orca Desktop (**Settings → Plugins**) or via CLI:

```bash
orca plugin install crimama/orca-pptx-studio
```

## Development & Tests

```bash
node --test index.test.mjs
orca plugin validate . --json
orca plugin check . --json
```

## License

MIT. Bundles [JSZip](https://stuk.github.io/jszip/) (MIT / GPLv3 dual-licensed, used under MIT).
