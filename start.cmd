@echo off
setlocal
where py >nul 2>&1
if errorlevel 1 (
    python "%~dp0word_typing.py" %*
) else (
    py -3 "%~dp0word_typing.py" %*
)
if errorlevel 1 pause
