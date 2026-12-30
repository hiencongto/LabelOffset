@echo off
cd /d "%~dp0"
..\.venv\Scripts\pyinstaller.exe --clean -y LabelOffsetTool.spec
if errorlevel 1 (
    echo Build FAILED!
    pause
    exit /b 1
)
echo Build OK: dist\LabelOffsetTool.exe (Python 3.8 - Win7 compatible)
pause
