@echo off
setlocal
chcp 936 >nul

rem ============================================================
rem  ExcelSQL 服务管理（可放桌面等任意位置）
rem  [1] 启动服务（后台运行）  [2] 停止服务
rem  [3] 查看服务状态          [0] 退出
rem  说明：功能路径全部使用 ASCII 短名，任何代码页下均可运行；
rem        中文仅用于提示文字。本脚本用记事本修改，保持 GBK+CRLF。
rem ============================================================

set "ROOT=C:\Users\Administrator\.local\share\TeleAgent\TELEAG~1\ExcelSQL"
set "PY=C:\Users\Administrator\AppData\Local\Programs\Python\Python311\python.exe"
set "URL=http://127.0.0.1:8765/"
set "LOG=%ROOT%\data\service.log"
set "ERRLOG=%ROOT%\data\service.err.log"
set "FLAGF=%TEMP%\excelsql_flag.txt"

set "INTERACTIVE=1"
if not "%~1"=="" (
  set "INTERACTIVE=0"
  set "choice=%~1"
  goto dispatch
)

:menu
echo.
echo  ================ ExcelSQL 服务管理 ================
echo   地址：http://127.0.0.1:8765/（仅本机，数据不出本机）
echo   [1] 启动服务（后台运行，自动打开浏览器）
echo   [2] 停止服务
echo   [3] 查看服务状态
echo   [0] 退出
echo  ====================================================
set "choice="
set /p "choice=请输入数字后回车："

:dispatch
if "%choice%"=="1" goto start
if "%choice%"=="2" goto stop
if "%choice%"=="3" goto status
if "%choice%"=="0" exit /b 0
echo 输入无效，请输入 0 至 3。
goto menu

:start
call :check_env
if errorlevel 1 goto after
call :detect
if "%SVC%"=="UP" (
  echo 服务已在运行（PID %SVCPID%），无需重复启动，已为你打开页面。
  start "" "%URL%"
  goto after
)
echo 正在后台启动服务，请稍候……
if not exist "%ROOT%\data" mkdir "%ROOT%\data"
powershell -NoProfile -Command "Start-Process -FilePath '%PY%' -ArgumentList 'main.py' -WorkingDirectory '%ROOT%' -WindowStyle Hidden -RedirectStandardOutput '%LOG%' -RedirectStandardError '%ERRLOG%'"
set /a tries=0
:waitup
call :detect
if "%SVC%"=="UP" goto upok
set /a tries+=1
if %tries% geq 10 goto upfail
ping -n 2 127.0.0.1 >nul
goto waitup
:upok
echo 启动成功，浏览器将自动打开 %URL%
echo 本窗口可以关闭，服务在后台持续运行；停止服务请再次运行本脚本并选 2。
goto after
:upfail
echo [错误] 服务未能启动，最近错误日志如下（完整日志：%ERRLOG%）：
if exist "%ERRLOG%" type "%ERRLOG%"
goto after

:stop
call :detect
if not "%SVC%"=="UP" (
  echo 服务当前未在运行。
  goto after
)
echo 正在停止服务（PID %SVCPID%）……
powershell -NoProfile -Command "$c=Get-NetTCPConnection -LocalPort 8765 -State Listen -ErrorAction SilentlyContinue; $p=Get-CimInstance Win32_Process -Filter ('ProcessId='+$c[0].OwningProcess); if($p.CommandLine -like '*main.py*'){Stop-Process -Id $c[0].OwningProcess -Force; 'STOPPED'}else{'OTHER'}" > "%FLAGF%" 2>nul
set "FLAG="
set /p FLAG=<"%FLAGF%"
if not defined FLAG set "FLAG=ERROR"
if "%FLAG%"=="STOPPED" (echo 服务已停止。) else (echo 8765 端口被非 ExcelSQL 程序占用，已跳过停止，请手动确认。)
goto after

:status
call :detect
if "%SVC%"=="UP" (
  echo 服务运行中（PID %SVCPID%），地址 %URL%
) else (
  echo 服务未运行。如需启动请选 1。
)
goto after

:after
if "%INTERACTIVE%"=="1" goto menu
exit /b 0

:detect
set "SVC=DOWN" & set "SVCPID=0"
powershell -NoProfile -Command "$c=Get-NetTCPConnection -LocalPort 8765 -State Listen -ErrorAction SilentlyContinue; if($c){'UP:'+$c[0].OwningProcess}else{'DOWN:0'}" > "%FLAGF%" 2>nul
set "FLAG="
set /p FLAG=<"%FLAGF%"
if not defined FLAG goto :eof
for /f "tokens=1,2 delims=:" %%a in ("%FLAG%") do (set "SVC=%%a" & set "SVCPID=%%b")
goto :eof

:check_env
if not exist "%PY%" (
  echo [错误] 未找到 Python：%PY%
  echo 请用记事本修改本脚本顶部的 PY 变量为实际安装路径。
  exit /b 1
)
if not exist "%ROOT%\main.py" (
  echo [错误] 项目目录未找到 main.py：%ROOT%
  echo 若项目已移动，请用记事本修改本脚本顶部的 ROOT 变量。
  exit /b 1
)
exit /b 0
