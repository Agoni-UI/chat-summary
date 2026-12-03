@echo off
chcp 65001 >nul
cd /d "%~dp0"
set PY=D:\software\python\python.exe

echo [1/2] 清理旧构建...
if exist build rmdir /s /q build
if exist dist rmdir /s /q dist

echo [2/2] 打包 onedir 版本...
"%PY%" -m PyInstaller --noconfirm --clean --windowed --onedir ^
  --name 聊天记录总结 ^
  --collect-submodules openpyxl --collect-submodules docx --collect-data docx ^
  --hidden-import lxml._elementpath --hidden-import lxml.etree ^
  --exclude-module tkinter --exclude-module PIL ^
  --exclude-module PyQt5.QtWebEngineWidgets --exclude-module PyQt5.QtWebEngineCore ^
  --exclude-module PyQt5.QtQml --exclude-module PyQt5.QtQuick ^
  --exclude-module PyQt5.QtTest --exclude-module PyQt5.QtSql ^
  --exclude-module PyQt5.QtDesigner --exclude-module PyQt5.QtHelp ^
  --exclude-module PyQt5.QtMultimedia --exclude-module PyQt5.QtBluetooth ^
  --icon logo.ico ChatSummaryApp.py

if errorlevel 1 (
  echo 打包失败，请查看上方日志。
  pause
  exit /b 1
)
echo.
echo 完成：dist\聊天记录总结\聊天记录总结.exe
pause
