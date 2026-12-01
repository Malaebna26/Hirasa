@echo off
chcp 65001 >nul
echo [1/3] تثبيت المكتبات...
python -m pip install -r requirements.txt
if errorlevel 1 goto fail
echo [2/3] تشغيل الاختبارات...
python -m unittest test_core
if errorlevel 1 goto fail
echo [3/3] بناء البرنامج مع الأيقونة...
python -m PyInstaller --noconfirm --onefile --windowed --name HirasaSetup --icon app.ico --add-data "app.ico;." hirasa_app.py
if errorlevel 1 goto fail
echo.
echo تم البناء بنجاح: dist\HirasaSetup.exe
echo لتثبيته على سطح المكتب شغّل: install_desktop.bat
pause
exit /b 0

:fail
echo.
echo فشل البناء. راجع الرسائل أعلاه.
pause
exit /b 1
