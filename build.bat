@echo off
REM Сборка TorgsoftImport.exe из исходников.
REM Запускать на Windows, из папки проекта, после установки зависимостей:
REM   pip install -r requirements-desktop.txt

py -m PyInstaller --onefile --windowed --name "TorgsoftImport" --clean ^
  --hidden-import=pythoncom ^
  --hidden-import=pywintypes ^
  --hidden-import=win32com ^
  --hidden-import=win32com.client ^
  desktop_app.py

echo.
echo Готово. Файл лежит в dist\TorgsoftImport.exe
pause
