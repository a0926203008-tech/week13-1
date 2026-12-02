@echo off
chcp 65001 >nul
setlocal

set PORT=8080
set URL=http://localhost:%PORT%/index.htm

if /i "%~1"=="start" goto START_SERVER
if /i "%~1"=="stop" goto STOP_SERVER

:MENU
echo ==================================================
echo   航港物流大數據 AI 數位儀表板 - 伺服器控制腳本
echo ==================================================
echo   1. 啟動網站伺服器 (Start)
echo   2. 關閉網站伺服器 (Stop)
echo   3. 離開 (Exit)
echo ==================================================
set /p CHOICE=請輸入選項 (1/2/3): 
if "%CHOICE%"=="1" goto START_SERVER
if "%CHOICE%"=="2" goto STOP_SERVER
if "%CHOICE%"=="3" goto END
goto MENU

:START_SERVER
echo [資訊] 正在檢查連接埠 %PORT%...
for /f "tokens=5" %%a in ('netstat -ano ^| findstr ":%PORT% " ^| findstr "LISTENING"') do (
    echo [警告] 連接埠 %PORT% 已被佔用 (PID: %%a)，請先關閉或執行 run.bat stop
    goto END
)
echo [資訊] 正在啟動本機網站伺服器於 http://localhost:%PORT% ...
start "MaritimeDashboardServer" /min cmd /c "python -m http.server %PORT% || npx --yes http-server -p %PORT%"
timeout /t 2 /nobreak >nul
start "" "%URL%"
echo [成功] 網站已啟動並開啟瀏覽器！若要關閉請執行: run.bat stop
goto END

:STOP_SERVER
echo [資訊] 正在關閉連接埠 %PORT% 的網站伺服器...
set FOUND=0
for /f "tokens=5" %%a in ('netstat -ano ^| findstr ":%PORT% " ^| findstr "LISTENING"') do (
    set FOUND=1
    taskkill /F /PID %%a >nul 2>&1
    echo [成功] 已終止伺服器行程 (PID: %%a)
)
if "%FOUND%"=="0" echo [資訊] 目前沒有執行中的伺服器。
goto END

:END
endlocal
