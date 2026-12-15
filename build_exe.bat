@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Перевірка PyInstaller...
".venv\Scripts\pip.exe" install -q pyinstaller
if errorlevel 1 (
  echo Помилка встановлення PyInstaller! Перевірте .venv.
  pause
  exit /b 1
)
echo Збірка AIMailChecker.exe з іконками...
".venv\Scripts\pyinstaller.exe" --noconfirm --onefile --windowed ^
  --name "AIMailChecker" ^
  --icon "assets\app.ico" ^
  --add-data "assets;assets" ^
  --hidden-import "win32timezone" ^
  "main.py"
if errorlevel 1 (
  echo Помилка збірки AIMailChecker.exe!
  pause
  exit /b 1
)
echo.
echo Готово! Файл: dist\AIMailChecker.exe
echo Для встановлення одному користувачу без адмін-прав: AIMailChecker.exe --install
pause
