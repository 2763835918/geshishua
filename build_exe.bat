@echo off
chcp 65001 >nul
cd /d "%~dp0"

set PY=".venv\Scripts\python.exe"
if not exist %PY% set PY=python

echo [1/2] 检查并安装 PyInstaller...
%PY% -m pip install -q pyinstaller

echo [2/2] 正在打包独立 EXE（dist\Word自动格式刷.exe）...
%PY% -m PyInstaller --noconfirm --clean --onefile --windowed ^
    --name "Word自动格式刷" ^
    --hidden-import "win32com.client" ^
    --hidden-import "pythoncom" ^
    --hidden-import "pywintypes" ^
    main.py

if %ERRORLEVEL% equ 0 (
    echo.
    echo 打包成功！生成文件位于：dist\Word自动格式刷.exe
) else (
    echo.
    echo 打包失败，请检查上方错误信息。
)
pause
