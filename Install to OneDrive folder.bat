@echo off
rem Installs or updates DocHub inside your team's shared OneDrive / SharePoint folder.
setlocal EnableDelayedExpansion
cd /d "%~dp0"
echo.
echo  Paste the full path of the shared Dashboard folder as it appears on this PC,
echo  e.g.  C:\Users\you\OneDrive - Company\Dashboard
echo.
set /p "DEST=Folder: "
set "DEST=!DEST:"=!"
python scripts\install_shared.py "!DEST!"
pause
