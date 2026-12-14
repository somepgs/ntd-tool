@echo off
chcp 65001 >nul
cd /d "%~dp0"
if exist ".venv\Scripts\pythonw.exe" (
  start "" ".venv\Scripts\pythonw.exe" "%~dp0ntd_web.py"
  exit /b 0
)
echo Не найдено окружение .venv с Python.
echo Выполните установку по инструкции README.md (шаги 2 и 4), затем запустите этот файл снова.
pause
