# Doc Printer

**Drop in PDFs, images and documents, preview them in tabs, and print them as one double-sided job.**

A small desktop app for Windows, macOS and Linux, written in Python (Tkinter + PyMuPDF).

<!-- Add screenshots to docs/screenshots/ and uncomment:
![Main window](docs/screenshots/main-window.png)
-->

## Features

- **Drag and drop** - drop several files at once; every PDF opens in its own tab
- **Many file types** - PDF, images (PNG, JPG, GIF, BMP, TIFF, WebP), TXT, SVG, EPUB, XPS,
  and Word / Excel / PowerPoint files when LibreOffice is installed
- **Images join the tab** they are dropped on, one page per image
- **Drag an image out of your browser** - it is downloaded into the tab you dropped it on, with a
  progress bar, Cancel and Retry (works even if you switch tabs while it downloads)
- **Preview everything** - scrollable pages, page-thumbnail side panel, zoom, light and dark mode
- **Delete a single page** - right-click a page or its thumbnail; `Ctrl+Z` undoes
- **Browser-style header and footer on pictures** - date, image name with pixel size, web address and page number
- **Printing built for double-sided**
  - long-edge or short-edge flip, copies, single-sided
  - print the current tab, or **all tabs merged into one job**
  - optional blank back page so each document starts on a fresh sheet
  - a summary of pages and sheets before anything is sent
- **Save as PDF** - writes exactly what would be printed
- **Print log** - every job is recorded to help diagnose printer problems

## Quick start

```bash
git clone https://github.com/YOUR-USERNAME/doc-printer.git
cd doc-printer
python -m pip install -r requirements.txt
python doc_printer.py
```

Requires **Python 3.9+**. On Debian/Ubuntu also install Tkinter: `sudo apt install python3-tk`.

You can also open files straight from the command line: `python doc_printer.py a.pdf b.pdf`.

## How to use

| Do this | To get this |
|---|---|
| Drop PDFs on the window | One new tab per PDF |
| Drop an image on a tab | The image becomes a new page of that tab |
| Drag an image from a web page | It downloads into the tab you dropped it on |
| Right-click a page | Delete that page (Undo is in the same menu) |
| Click **Print...** | Choose printer, sides, copies, then check the summary |
| Click **Save as PDF...** in the Print window | Save the combined document instead of printing |

### Keyboard shortcuts

| Shortcut | Action |
|---|---|
| `Ctrl+O` | Add files |
| `Ctrl+P` | Print |
| `Ctrl+W` | Close tab |
| `Ctrl+Shift+W` | Close all tabs |
| `Ctrl+Tab` / `Ctrl+Shift+Tab` | Next / previous tab |
| `Ctrl+Z` | Undo the last deleted page |
| `Ctrl++` / `Ctrl+-` or `Ctrl`+mouse wheel | Zoom in / out |

## Printing notes

| System | How it prints |
|---|---|
| **Windows** | Uses [SumatraPDF](https://www.sumatrapdfreader.org/) if it is installed (recommended: sharpest output and the most dependable duplex). Otherwise it prints through the built-in Windows printing (needs `pywin32`, included in `requirements.txt`). |
| **macOS / Linux** | Uses the CUPS `lp` command. |
| **PDF printers** | Choosing a printer with "PDF" in its name (for example *Microsoft Print to PDF*) opens a Save dialog instead. |

Every job is first built into one temporary PDF and checked page by page, then sent.
After sending on Windows the app watches the print queue for a few seconds and tells you if the
job is stuck or the printer is offline or out of paper.

**If a print fails:** open `.doc_printer_print.log` in your user folder and include its last lines
when you [open an issue](../../issues/new/choose).

## Build a Windows .exe

```bat
build_exe.bat
```

This installs PyInstaller and creates `dist\DocPrinter.exe`. A few notes:

- Build on Windows to get a Windows program.
- If drag and drop does nothing in the .exe, the `--collect-all tkinterdnd2` option is missing.
- Antivirus programs sometimes flag freshly built PyInstaller programs; use `--onedir` instead of `--onefile` if that happens.

## Project layout

```
doc-printer/
├── doc_printer.py          # the whole application
├── requirements.txt        # runtime dependencies
├── requirements-dev.txt    # only needed to build the .exe
├── build_exe.bat           # builds dist/DocPrinter.exe on Windows
├── README.md
├── CHANGELOG.md
├── LICENSE
├── .gitignore
├── docs/
│   └── screenshots/        # put screenshots here for the README
└── .github/
    └── ISSUE_TEMPLATE/
        └── bug_report.md
```

## Files the app creates

| File (in your user folder) | Purpose |
|---|---|
| `.doc_printer.json` | Remembers dark mode, panel and header/footer settings |
| `.doc_printer_print.log` | Print log for troubleshooting |

Nothing is ever written back to your original documents. Deleted pages and added images only
change the open tab.

## Limitations

- Opening Word, Excel and PowerPoint files needs [LibreOffice](https://www.libreoffice.org/) installed.
- The header and footer font does not show non-Latin characters in file names.
- Images that need a login (for example a private back-office site) cannot be downloaded from a
  link. Save the image from the browser and drop the saved file instead.

## Contributing

Bug reports and pull requests are welcome. Please use the issue template and include your
operating system, Python version and printer details for print problems.

## License

[MIT](LICENSE)
