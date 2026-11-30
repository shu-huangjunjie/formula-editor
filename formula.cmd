@echo off
setlocal
if exist "%~dp0.venv\Scripts\python.exe" (
    "%~dp0.venv\Scripts\python.exe" -m formula_editor.cli %*
) else (
    python -m formula_editor.cli %*
)
exit /b %errorlevel%
