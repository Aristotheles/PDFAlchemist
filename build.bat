@echo off
chcp 65001 >nul
setlocal

pip install -r requirements.txt || exit /b 1

pyinstaller --noconfirm --onefile --windowed --name PDFAlchemist main.py

echo.
echo Derleme tamamlandı. EXE dosyası: dist\PDFAlchemist.exe
endlocal
