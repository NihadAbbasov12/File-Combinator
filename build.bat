@echo off
rem Сборка FileCombinator.exe. Требуется Python и: pip install pyinstaller openpyxl
cd /d "%~dp0"

python -m PyInstaller ^
  --noconfirm ^
  --clean ^
  --onefile ^
  --windowed ^
  --name FileCombinator ^
  --icon icon.ico ^
  --exclude-module pandas ^
  --exclude-module numpy ^
  --exclude-module matplotlib ^
  --exclude-module PIL ^
  --exclude-module scipy ^
  --exclude-module pytest ^
  --exclude-module IPython ^
  --exclude-module setuptools ^
  --exclude-module pip ^
  file_combinator.py

if errorlevel 1 (
  echo.
  echo Сборка завершилась с ошибкой.
  pause
  exit /b 1
)

echo.
echo Готово: dist\FileCombinator.exe
pause
