@echo off
setlocal EnableExtensions DisableDelayedExpansion
chcp 65001 >nul

title Deploy Google Apps Script - MECAS

cd /d "%~dp0"

set "SRC_FILE=google_apps_script.gs"
set "STAGE_DIR=gas_deploy"
set "CLASP_JSON=.clasp.json"
set "DEPLOY_ID_FILE=.gas_deployment_id"

echo ============================================================
echo   UPLOAD GOOGLE APPS SCRIPT (MECAS)
echo ============================================================
echo.

if not exist "%SRC_FILE%" (
    echo [ERROR] File "%SRC_FILE%" tidak ditemukan di folder ini.
    echo.
    pause
    exit /b 1
)

where node >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Node.js belum terpasang. Silakan pasang Node.js dulu dari https://nodejs.org
    echo.
    pause
    exit /b 1
)

where clasp >nul 2>&1
if errorlevel 1 (
    echo [INFO] "@google/clasp" belum terpasang. Memasang secara global...
    call npm install -g @google/clasp
    if errorlevel 1 (
        echo [ERROR] Gagal memasang @google/clasp.
        pause
        exit /b 1
    )
    echo.
)

if not exist "%USERPROFILE%\.clasprc.json" (
    echo [LANGKAH 1] Anda belum login ke Google Apps Script CLI ^(clasp^).
    echo Pastikan Google Apps Script API sudah ON di:
    echo   https://script.google.com/home/usersettings
    echo.
    echo Browser akan terbuka untuk login akun Google pemilik spreadsheet...
    call clasp login
    if errorlevel 1 (
        echo [ERROR] Login clasp gagal atau dibatalkan.
        pause
        exit /b 1
    )
    echo.
)

if not exist "%CLASP_JSON%" goto :setup_clasp
goto :after_clasp

:setup_clasp
echo [LANGKAH 2] Konfigurasi Script ID pertama kali.
echo Cara mengambil Script ID:
echo   1. Buka Google Spreadsheet ^> Ekstensi ^> Apps Script
echo   2. Klik ikon gir ^(Project Settings^)
echo   3. Salin nilai "Script ID"
echo.
set "SCRIPT_ID="
set /p "SCRIPT_ID=Tempel Script ID di sini: "
if not defined SCRIPT_ID (
    echo [ERROR] Script ID tidak boleh kosong.
    pause
    exit /b 1
)
>"%CLASP_JSON%" (
    echo {
    echo   "scriptId": "%SCRIPT_ID%",
    echo   "rootDir": "%STAGE_DIR%"
    echo }
)
echo [OK] File "%CLASP_JSON%" berhasil dibuat.
echo.

:after_clasp

if not exist "%STAGE_DIR%" mkdir "%STAGE_DIR%"

copy /Y "%SRC_FILE%" "%STAGE_DIR%\Code.gs" >nul
if errorlevel 1 (
    echo [ERROR] Gagal menyalin "%SRC_FILE%" ke "%STAGE_DIR%\Code.gs".
    pause
    exit /b 1
)

if exist "index.html" (
    copy /Y "index.html" "%STAGE_DIR%\index.html" >nul
    echo [INFO] index.html ikut disiapkan untuk Mode Hybrid.
)
if exist "admin.html" (
    copy /Y "admin.html" "%STAGE_DIR%\admin.html" >nul
    echo [INFO] admin.html ikut disiapkan untuk Mode Hybrid.
)

if not exist "%STAGE_DIR%\appsscript.json" (
    >"%STAGE_DIR%\appsscript.json" (
        echo {
        echo   "timeZone": "Asia/Makassar",
        echo   "dependencies": {},
        echo   "exceptionLogging": "STACKDRIVER",
        echo   "runtimeVersion": "V8",
        echo   "webapp": {
        echo     "executeAs": "USER_DEPLOYING",
        echo     "access": "ANYONE_ANONYMOUS"
        echo   }
        echo }
    )
    echo [INFO] File "%STAGE_DIR%\appsscript.json" dibuat otomatis ^(WITA / Web App Anyone^).
)

echo [1/2] Mengunggah Code.gs ke Google Apps Script...
call clasp push --force
if errorlevel 1 (
    echo.
    echo [ERROR] Gagal push ke Google Apps Script.
    echo Cek hal berikut:
    echo   - Google Apps Script API sudah ON di https://script.google.com/home/usersettings
    echo   - Script ID di "%CLASP_JSON%" benar
    echo   - Akun login clasp adalah pemilik / editor project Apps Script tersebut
    echo.
    pause
    exit /b 1
)
echo [OK] Kode berhasil diunggah ke editor Apps Script.
echo.

echo [2/2] Deploy versi baru Web App?
echo   Y = Update deployment yang sama ^(URL Web App TETAP^)
echo   N = Hanya push kode ke editor saja
set "DO_DEPLOY="
set /p "DO_DEPLOY=Deploy Web App sekarang? (Y/N): "

if /I not "%DO_DEPLOY%"=="Y" goto :skip_deploy

set "DEPLOY_ID="
if exist "%DEPLOY_ID_FILE%" (
    set /p "DEPLOY_ID="<"%DEPLOY_ID_FILE%"
)
if defined DEPLOY_ID goto :have_deploy_id

echo.
echo Daftar deployment aktif di project ini:
call clasp deployments
echo.
echo Salin Deployment ID aktif ^(yang berawalan AKfycb...^) agar URL Web App tidak berubah.
echo Kosongkan jika ingin membuat deployment BARU.
set /p "DEPLOY_ID=Deployment ID: "
if defined DEPLOY_ID (
    >"%DEPLOY_ID_FILE%" echo %DEPLOY_ID%
)

:have_deploy_id
set "DESC="
set /p "DESC=Catatan versi (opsional, Enter untuk default): "
if not defined DESC set "DESC=Update via deploy_apps_script.bat"

if defined DEPLOY_ID goto :update_deploy

echo.
echo Membuat deployment baru...
call clasp deploy -d "%DESC%"
goto :after_deploy

:update_deploy
echo.
echo Mengupdate deployment "%DEPLOY_ID%"...
call clasp deploy -i "%DEPLOY_ID%" -d "%DESC%"

:after_deploy
if errorlevel 1 (
    echo [ERROR] Deploy gagal. Kode tetap sudah terunggah ke editor Apps Script.
    pause
    exit /b 1
)
echo.
echo [OK] Deploy Web App selesai!
goto :done

:skip_deploy
echo [INFO] Selesai push kode tanpa deploy versi baru.

:done
echo.
echo ============================================================
echo   SELESAI
echo ============================================================
pause
exit /b 0
