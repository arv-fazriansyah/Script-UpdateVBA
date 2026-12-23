@echo off
chcp 65001 >nul
setlocal EnableExtensions
title Tambah Exclusion Defender - Tools Arkas (semua versi)

REM ============================================================
REM  Tambah-Exclusion-Defender-Tools-Arkas.bat  (GENERIK)
REM  Tujuan : menambahkan Windows Defender exclusion HANYA untuk
REM           satu file exe tools ini (false positive), berlaku
REM           untuk semua versi (AMAN14, AMAN15, AMAN16, ...).
REM  Cara pakai (pilih salah satu):
REM    1) Letakkan .bat ini di folder yang SAMA dengan exe tools.
REM       Klik dua kali -> otomatis memakai exe SIMULASI-CLI
REM       v9.3-AMAN*.exe yang paling baru di folder itu.
REM    2) Seret (drag) file exe versi mana pun ke atas .bat ini.
REM  Yang diubah hanya exclusion untuk PATH file itu saja.
REM  Cabut exclusion:
REM    Remove-MpPreference -ExclusionPath "path ke exe"
REM ============================================================

set "BAT_PATH=%~f0"
set "BAT_DIR=%~dp0"
set "ARG_EXE=%~1"
set "TARGET_FILE=%TEMP%\arkas-exclusion-target.txt"

REM --- 1) Pastikan jalan sebagai Administrator (argumen drag-drop dijaga via file temp) ---
net session >nul 2>&1
if %errorlevel% neq 0 (
    echo.
    echo  Program ini butuh izin Administrator. Meminta izin...
    if not "%ARG_EXE%"=="" (
        > "%TARGET_FILE%" echo %ARG_EXE%
    ) else (
        type nul > "%TARGET_FILE%"
    )
    powershell -NoProfile -ExecutionPolicy Bypass -Command "Start-Process -FilePath $env:BAT_PATH -Verb RunAs"
    exit /b
)

REM --- 2) Tentukan exe target ---
set "TARGET_EXE=%ARG_EXE%"
if "%TARGET_EXE%"=="" if exist "%TARGET_FILE%" (
    set /p TARGET_EXE=<"%TARGET_FILE%"
)
if exist "%TARGET_FILE%" del /q "%TARGET_FILE%" >nul 2>&1

if "%TARGET_EXE%"=="" (
    set "BAT_DIR_ENV=%BAT_DIR%"
    for /f "usebackq delims=" %%I in (`powershell -NoProfile -ExecutionPolicy Bypass -Command "$d=$env:BAT_DIR_ENV; $f=Get-ChildItem -LiteralPath $d -Filter 'SIMULASI-CLI_v9.3-AMAN*.exe' -File | Sort-Object LastWriteTime -Descending | Select-Object -First 1; if($f){$f.FullName}"`) do set "TARGET_EXE=%%I"
)

if "%TARGET_EXE%"=="" (
    echo.
    echo  [ERROR] Tidak ditemukan exe target.
    echo  Letakkan .bat ini di folder yang sama dengan exe tools,
    echo  atau seret file exe-nya ke atas .bat ini.
    echo.
    pause
    exit /b 1
)

if not exist "%TARGET_EXE%" (
    echo.
    echo  [ERROR] File exe tidak ditemukan:
    echo          %TARGET_EXE%
    echo.
    pause
    exit /b 1
)

for %%F in ("%TARGET_EXE%") do set "EXE_EXT=%%~xF"
if /i not "%EXE_EXT%"==".exe" (
    echo.
    echo  [ERROR] Target bukan file .exe: %TARGET_EXE%
    pause
    exit /b 1
)

REM --- 3) Tampilkan identitas file + SHA256 untuk dicatat/dibandingkan catatan rilis ---
set "TARGET_EXE_ENV=%TARGET_EXE%"
echo.
echo  Target exclusion (hanya file ini):
echo    %TARGET_EXE%
powershell -NoProfile -ExecutionPolicy Bypass -Command "$i=Get-Item -LiteralPath $env:TARGET_EXE_ENV; Write-Host ('  Ukuran   : ' + $i.Length + ' bytes'); Write-Host ('  Diubah   : ' + $i.LastWriteTime)"
echo.
echo  SHA256 file target (bandingkan dengan catatan rilis versi ini di folder tools):
certutil -hashfile "%TARGET_EXE%" SHA256
echo.
echo  PERHATIAN: exclusion membuat Defender melewati file ini saja.
echo  Jangan jalankan .bat ini untuk file yang tidak dikenal/diragukan.
echo.
choice /M "  Tambahkan exclusion untuk file ini"
if errorlevel 2 (
    echo  Dibatalkan. Tidak ada perubahan.
    pause
    exit /b 0
)

echo.
echo  Menambahkan exclusion file (path lengkap, bukan folder/proses)...
powershell -NoProfile -ExecutionPolicy Bypass -Command "$p=$env:TARGET_EXE_ENV; try { Add-MpPreference -ExclusionPath $p -ErrorAction Stop; Write-Host '  OK - ExclusionPath ditambahkan.' } catch { Write-Host ('  GAGAL ExclusionPath: ' + $_.Exception.Message) }"

echo.
echo  Verifikasi exclusion saat ini:
powershell -NoProfile -ExecutionPolicy Bypass -Command "$p=$env:TARGET_EXE_ENV; $list=(Get-MpPreference).ExclusionPath; Write-Host 'ExclusionPath:'; $list; if($list -contains $p){ Write-Host '  Hasil: target SUDAH termasuk exclusion.' } else { Write-Host '  Hasil: target BELUM termasuk (lihat pesan gagal di atas).' }"

echo.
echo  Selesai. Defender tidak akan memindai/memblokir file exe tersebut.
echo  SmartScreen (peringatan penerbit tidak dikenal) bisa saja tetap muncul
echo  pada pertama kali dijalankan - pilih More info lalu Run anyway.
echo.
echo  Bila gagal karena Tamper Protection: buka Windows Security ^
echo  ^> Virus ^& threat protection ^> Manage settings, matikan Tamper
echo  Protection sementara, ulangi .bat ini, lalu nyalakan kembali.
echo.
echo  Untuk mencabut exclusion kapan saja:
echo    Remove-MpPreference -ExclusionPath "%TARGET_EXE%"
echo.
pause
exit /b 0
