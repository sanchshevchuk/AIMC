@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo === AI Mail Checker — Встановлення для поточного користувача (без адмін-прав) ===
if not exist ".venv\Scripts\python.exe" (
    echo Створення віртуального середовища...
    python -m venv .venv
)
echo Перевірка залежностей...
".venv\Scripts\pip.exe" install -q -r requirements.txt
echo Реєстрація для поточного користувача (Пуск, автозапуск, aimail://, пункт видалення)...
".venv\Scripts\python.exe" main.py --install
