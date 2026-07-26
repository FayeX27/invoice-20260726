@echo off
cd /d "%~dp0"

:menu
cls
echo.
echo   ===========================================
echo      飞书审批 - 发票开具自动化
echo   ===========================================
echo.
echo     [1] 只预览，不处理   (--dry-run)
echo     [2] 只处理 1 个实例  (--limit 1)
echo     [3] 处理最近 7 天    (--days 7)
echo     [4] 安装依赖
echo     [0] 退出
echo.
set /p choice=   请选择 (0-4): 

if "%choice%"=="0" exit /b
if "%choice%"=="1" set "ARGS=--dry-run" & goto :run
if "%choice%"=="2" set "ARGS=--limit 1" & goto :run
if "%choice%"=="3" set "ARGS=--days 7" & goto :run
if "%choice%"=="4" goto :install
goto :menu

:install
echo.
echo   正在安装 Python 依赖...
echo   -------------------------------------------
pip install requests pywin32
echo.
echo   安装完成。
echo.
pause
goto :menu

:run
echo.
echo   正在执行: python invoice_automation.py %ARGS%
echo   -------------------------------------------
echo.
python invoice_automation.py %ARGS%
echo.
echo   -------------------------------------------
echo   运行结束。
echo.
pause
goto :menu
