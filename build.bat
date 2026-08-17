@echo off
setlocal

pip install -r requirements.txt || exit /b 1

pyinstaller --noconfirm --onefile --windowed --name PDFAlchemist main.py

echo.
echo Build tamamlandi. EXE dosyasi: dist\PDFAlchemist.exe
endlocal
