@echo off
REM Jalankan Claude Word
cd /d "%~dp0"

where python >nul 2>&1
if errorlevel 1 (
    echo Python tidak ditemukan. Install dulu dari https://www.python.org/downloads/
    pause
    exit /b 1
)

python -c "import anthropic" 2>nul
if errorlevel 1 (
    echo Menginstal modul 'anthropic'...
    python -m pip install --user anthropic
)

start "" pythonw claude_word.py
