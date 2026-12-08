# Changelog

All notable changes to this project are listed here.

## [1.0.0] - 2026-12-01

### Added
- Drag-and-drop of files; every PDF opens in its own tab, images join the tab they are dropped on.
- Images dragged out of a browser are downloaded into the tab they were dropped on, with a
  progress bar, Cancel and Retry buttons.
- Scrollable preview, page-thumbnail side panel, zoom, light and dark mode.
- Right-click a page (or its thumbnail) to delete it; Ctrl+Z undoes.
- Browser-style header and footer on picture pages (date, title, address, page number).
- Printing: double-sided (long or short edge), copies, all tabs merged into one job,
  optional blank back page so each document starts on a new sheet, job summary before printing.
- "Save as PDF" writes exactly what would be printed.
- Print log (`~/.doc_printer_print.log`) for diagnosing printer problems.
