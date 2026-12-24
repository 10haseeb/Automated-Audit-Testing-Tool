@echo off
setlocal
cd /d "%~dp0"
set "runtime="
if exist "%USERPROFILE%\.cache\codex-runtimes\codex-primary-runtime\selected-framework" set /p runtime=<"%USERPROFILE%\.cache\codex-runtimes\codex-primary-runtime\selected-framework"
if exist "%runtime%\dependencies\python\python.exe" (
    set "AUDIT_NODE=%runtime%\dependencies\node\bin\node.exe"
    "%runtime%\dependencies\python\python.exe" -B engine\report.py
) else (
    python -B engine\report.py
)
set "result=%errorlevel%"
if not "%1"=="--quiet" pause
exit /b %result%
