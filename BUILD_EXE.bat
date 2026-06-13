@echo off
chcp 65001 >nul
echo ============================================
echo   BUILD EXE - SEARCH TOOL (HAI ANTIGRAVITY)
echo ============================================
echo.

:: Kiểm tra Python
python --version >nul 2>&1
if errorlevel 1 (
    echo [LỖI] Không tìm thấy Python. Vui lòng cài Python trước.
    pause
    exit /b
)

:: Cài PyInstaller nếu chưa có
echo [1/3] Kiểm tra PyInstaller...
pip show pyinstaller >nul 2>&1
if errorlevel 1 (
    echo      Đang cài PyInstaller...
    pip install pyinstaller
)

:: Cài pandas + openpyxl nếu chưa có
echo [2/3] Kiểm tra thư viện pandas / openpyxl...
pip install pandas openpyxl --quiet

:: Build EXE
echo [3/3] Đang build EXE...
cd /d "%~dp0"

pyinstaller ^
    --onefile ^
    --windowed ^
    --name "SEARCH_TOOL" ^
    --icon NONE ^
    SEARCH_GUI.py

echo.
if exist "dist\SEARCH_TOOL.exe" (
    echo ============================================
    echo   THÀNH CÔNG! File EXE nằm tại:
    echo   %~dp0dist\SEARCH_TOOL.exe
    echo ============================================
    explorer dist
) else (
    echo [LỖI] Build thất bại. Xem log phía trên.
)

pause
