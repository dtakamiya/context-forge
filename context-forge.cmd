@echo off
rem context-forge entry point for Windows (cmd / PowerShell).
rem Uses the repository .venv if present, otherwise the py launcher, then python.
rem NOTE: not verified on a real Windows machine yet (see docs/practical-trial.md).
setlocal
set "HERE=%~dp0"
set "PYTHONUTF8=1"
if exist "%HERE%.venv\Scripts\python.exe" (
  "%HERE%.venv\Scripts\python.exe" "%HERE%tools\context_forge.py" %*
  exit /b %ERRORLEVEL%
)
where py >nul 2>nul
if not errorlevel 1 (
  py -3 "%HERE%tools\context_forge.py" %*
  exit /b %ERRORLEVEL%
)
python "%HERE%tools\context_forge.py" %*
exit /b %ERRORLEVEL%
