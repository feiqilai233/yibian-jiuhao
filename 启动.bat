@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ============================================
echo   一遍就好 · 本地工作台 启动中...
echo ============================================
echo.
echo 浏览器会自动打开，也可以访问 http://127.0.0.1:8766
echo.
echo 关闭此窗口即停止服务。
echo ============================================
echo.
set "RUNTIME=%USERPROFILE%\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe"
if exist "%RUNTIME%" (
  "%RUNTIME%" -B -X utf8 server.py --open
) else (
  where py >nul 2>nul
  if errorlevel 1 (
    python -B -X utf8 server.py --open
  ) else (
    py -3 -B -X utf8 server.py --open
  )
)
if errorlevel 1 pause
