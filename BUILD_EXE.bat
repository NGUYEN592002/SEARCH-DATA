@echo off
chcp 65001 >nul
echo ============================================
echo   BUILD EXE - SEARCH TOOL (HAI ANTIGRAVITY)
echo ============================================
echo.

set "PYTHON_EXE=python"

:: Check if standard 'python' command works
%PYTHON_EXE% --version >nul 2>&1
if errorlevel 1 (
    echo [THÔNG BÁO] Không tìm thấy lệnh 'python' trong PATH.
    echo Đang tìm kiếm Python cài đặt trong thư mục mặc định...
    
    :: Thử đường dẫn mặc định Python310
    if exist "%USERPROFILE%\AppData\Local\Programs\Python\Python310\python.exe" (
        set "PYTHON_EXE=%USERPROFILE%\AppData\Local\Programs\Python\Python310\python.exe"
    ) else (
        :: Tìm kiếm trong thư mục Python bất kỳ phiên bản nào
        for /d %%d in ("%USERPROFILE%\AppData\Local\Programs\Python\Python*") do (
            if exist "%%d\python.exe" (
                set "PYTHON_EXE=%%d\python.exe"
            )
        )
    )
)

:: Kiểm tra lại biến PYTHON_EXE có hoạt động không
"%PYTHON_EXE%" --version >nul 2>&1
if errorlevel 1 (
    echo [LỖI] Không tìm thấy Python trên máy tính của bạn.
    echo Vui lòng cài đặt Python ^(ví dụ phiên bản 3.10^) và tích chọn "Add Python to PATH" khi cài đặt.
    pause
    exit /b
)

echo Tìm thấy Python tại: "%PYTHON_EXE%"
"%PYTHON_EXE%" --version
echo.

:: Cài PyInstaller nếu chưa có
echo [1/3] Kiểm tra PyInstaller...
"%PYTHON_EXE%" -m pip show pyinstaller >nul 2>&1
if errorlevel 1 (
    echo      Đang cài PyInstaller...
    "%PYTHON_EXE%" -m pip install pyinstaller
)

:: Cài pandas + openpyxl nếu chưa có
echo [2/3] Kiểm tra thư viện pandas / openpyxl...
"%PYTHON_EXE%" -m pip install pandas openpyxl --quiet

:: Build EXE
echo [3/3] Đang build EXE...
cd /d "%~dp0"

"%PYTHON_EXE%" -m PyInstaller ^
    --onefile ^
    --windowed ^
    --name "SEARCH" ^
    --icon "icon.ico" ^
    --add-data "icon.ico;." ^
    --add-data "icon.png;." ^
    --noconfirm ^
    SEARCH_GUI.py

echo.
if exist "dist\SEARCH.exe" (
    echo ============================================
    echo   THÀNH CÔNG! File EXE nằm tại:
    echo   %~dp0dist\SEARCH.exe
    echo ============================================
    explorer dist
) else (
    echo [LỖI] Build thất bại. Xem log phía trên.
)

pause
