@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Dang dong goi IUH_Word_Formatter.exe (Tac gia: Trai khoa X)...
".venv\Scripts\pyinstaller.exe" ^
  --noconfirm ^
  --clean ^
  --onefile ^
  --windowed ^
  --name "IUH_Word_Formatter" ^
  --icon "assets\app_icon.ico" ^
  --version-file "version_info.txt" ^
  --collect-all customtkinter ^
  --collect-data docx ^
  --add-data "assets\iuh_logo_hd.png;assets" ^
  --add-data "assets\app_icon.ico;assets" ^
  --add-data "presets;presets" ^
  --hidden-import "win32com.client" ^
  --hidden-import "pythoncom" ^
  --hidden-import "pywintypes" ^
  main.py
echo.
if exist "dist\IUH_Word_Formatter.exe" (
    echo THANH CONG! File EXE nam tai: %~dp0dist\IUH_Word_Formatter.exe
) else (
    echo CO LOI KHI DONG GOI!
)
pause
