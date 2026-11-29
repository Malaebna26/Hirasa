@echo off
REM بناء ملف HirasaSetup.exe لويندوز. شغّله من مجلد desktop بعد تثبيت Python 3.10+ مع tkinter.
chcp 65001 >nul
python -m pip install -r requirements.txt || goto :error
python -m unittest test_core || goto :error
python -m PyInstaller --noconfirm --onefile --windowed --name "HirasaSetup" hirasa_app.py || goto :error
echo.
echo تم البناء بنجاح: dist\HirasaSetup.exe
exit /b 0
:error
echo فشل البناء. راجع الرسائل أعلاه.
exit /b 1
