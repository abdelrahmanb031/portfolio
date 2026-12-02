@echo off
REM Builds "Portfolio PRO" as a normal Windows app with your icon (double-click this file).
py -m pip install --upgrade pyinstaller customtkinter openpyxl reportlab pillow
if not exist icon.ico py make_icon.py
py -m PyInstaller --noconfirm --onedir --windowed --name "Portfolio PRO" --icon icon.ico ^
   --collect-all customtkinter --hidden-import report_pdf --hidden-import tracker_core stock_tracker_pro.py
if exist portfolio.xlsx copy /Y portfolio.xlsx "dist\Portfolio PRO\portfolio.xlsx"
copy /Y icon.ico "dist\Portfolio PRO\icon.ico" >nul
echo.
echo Done. Open the folder  dist\Portfolio PRO  and right-click "Portfolio PRO.exe" ^> Send to ^> Desktop (create shortcut).
echo Your data file (portfolio.xlsx) and backups live in that same folder.
pause
