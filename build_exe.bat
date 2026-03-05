@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Building Zabbix Junk Triggers Tool...
set BUMP=patch
if /i "%~1"=="minor" set BUMP=minor
if /i "%~1"=="major" set BUMP=major
echo Bump type: %BUMP%
for /f "delims=" %%i in ('python bump_version.py %BUMP%') do set VER=%%i
if not defined VER set VER=1.00.001
echo Version: %VER%
pip install pyinstaller --quiet
if exist ZabbixJunkTriggers.spec (
  python -m PyInstaller --clean ZabbixJunkTriggers.spec
) else (
  set EXENAME=ZabbixJunkTriggers_%VER%
  python -m PyInstaller --onefile --windowed --name "%EXENAME%" --clean zabbix_junk_triggers_tool.py
)
if %ERRORLEVEL% equ 0 (
  echo.
  echo Done. exe: dist\ZabbixJunkTriggers_%VER%.exe
  start "" "dist"
) else (
  echo Build failed.
  pause
)
