@echo off
rem Builds dist\DocPrinter.exe  (run this on Windows, in the project folder)
python -m pip install -r requirements.txt -r requirements-dev.txt
pyinstaller --noconfirm --onefile --windowed --name "DocPrinter" ^
  --collect-all tkinterdnd2 --collect-all pymupdf ^
  --hidden-import win32print --hidden-import win32ui --hidden-import win32gui ^
  --hidden-import win32con --hidden-import PIL.ImageWin ^
  doc_printer.py
echo.
echo Done. Your program is in the "dist" folder.
pause
