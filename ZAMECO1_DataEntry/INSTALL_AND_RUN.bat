@echo off
setlocal EnableDelayedExpansion
title ZAMECO I — Data Entry System Installer
color 1F

:: ═══════════════════════════════════════════════════════════════════════
::  ZAMECO I Electric Billing Data Entry System
::  Self-Installing Launcher v1.0
::  Automatically installs .NET 6 SDK if missing, then builds & runs app
:: ═══════════════════════════════════════════════════════════════════════

set "APP_NAME=ZAMECO1 Data Entry System"
set "APP_DIR=%~dp0"
set "PUBLISH_DIR=%~dp0ZAMECO1_App"
set "EXE_PATH=%PUBLISH_DIR%\ZAMECO1_DataEntry.exe"
set "DOTNET_MIN_VER=6"
set "DOTNET_INSTALLER_URL=https://dot.net/v1/dotnet-install.ps1"
set "DOTNET_RUNTIME_URL=https://download.visualstudio.microsoft.com/download/pr/0f7f8a3a-8aa6-4e43-8e7e-5e3d3e3a7e3a/dotnet-sdk-6.0.428-win-x64.exe"

echo.
echo  ╔══════════════════════════════════════════════════════════╗
echo  ║    ⚡  ZAMECO I  —  Billing Data Entry System           ║
echo  ║        Zambales I Electric Cooperative                   ║
echo  ║        Self-Installing Launcher v1.0                     ║
echo  ╚══════════════════════════════════════════════════════════╝
echo.
echo  [*] Checking system requirements...
echo.

:: ─── Check if already built ──────────────────────────────────────────
if exist "%EXE_PATH%" (
    echo  [✔] Application already installed.
    echo  [*] Launching ZAMECO I Data Entry System...
    echo.
    start "" "%EXE_PATH%"
    exit /b 0
)

:: ─── Check .NET 6+ installed ─────────────────────────────────────────
set "DOTNET_OK=0"
where dotnet >nul 2>&1
if %errorlevel% equ 0 (
    for /f "tokens=1" %%v in ('dotnet --list-sdks 2^>nul ^| findstr /r "^6\. ^7\. ^8\. ^9\."') do (
        set "DOTNET_OK=1"
    )
)

if "!DOTNET_OK!"=="1" (
    echo  [✔] .NET SDK 6+ detected on this machine.
) else (
    echo  [!] .NET 6 SDK not found. Starting download and install...
    echo.
    call :InstallDotNet
    if errorlevel 1 (
        echo.
        echo  [✘] .NET installation failed. Please install manually:
        echo      https://dotnet.microsoft.com/download/dotnet/6.0
        pause
        exit /b 1
    )
)

:: ─── Check source files exist ────────────────────────────────────────
if not exist "%APP_DIR%\MainForm.vb" (
    echo.
    echo  [✘] Source files not found in: %APP_DIR%
    echo      Make sure all files from the ZIP are extracted together.
    pause
    exit /b 1
)

:: ─── Restore NuGet packages ──────────────────────────────────────────
echo.
echo  [*] Restoring NuGet packages (EPPlus for Excel export)...
cd /d "%APP_DIR%"
dotnet restore >nul 2>&1
if errorlevel 1 (
    echo  [✘] Package restore failed. Check internet connection.
    pause
    exit /b 1
)
echo  [✔] Packages restored.

:: ─── Publish single-file EXE ─────────────────────────────────────────
echo.
echo  [*] Building and compiling application...
echo      (This may take 1-2 minutes on first run)
echo.
dotnet publish -c Release -r win-x64 --self-contained true ^
    /p:PublishSingleFile=true ^
    /p:IncludeNativeLibrariesForSelfExtract=true ^
    -o "%PUBLISH_DIR%" >"%~dp0build_log.txt" 2>&1

if errorlevel 1 (
    echo.
    echo  [✘] Build failed! See build_log.txt for details.
    echo      Location: %~dp0build_log.txt
    pause
    exit /b 1
)

echo  [✔] Application compiled successfully!

:: ─── Create Desktop Shortcut ─────────────────────────────────────────
echo.
echo  [*] Creating desktop shortcut...
set "SHORTCUT=%USERPROFILE%\Desktop\ZAMECO I Data Entry.lnk"
powershell -NoProfile -Command ^
    "$ws = New-Object -ComObject WScript.Shell; ^
     $s = $ws.CreateShortcut('%SHORTCUT%'); ^
     $s.TargetPath = '%EXE_PATH%'; ^
     $s.WorkingDirectory = '%PUBLISH_DIR%'; ^
     $s.Description = 'ZAMECO I Billing Data Entry System'; ^
     $s.Save()" >nul 2>&1
if exist "%SHORTCUT%" (
    echo  [✔] Desktop shortcut created.
) else (
    echo  [!] Shortcut creation skipped (no permission).
)

:: ─── Create Start Menu entry ─────────────────────────────────────────
set "STARTMENU=%APPDATA%\Microsoft\Windows\Start Menu\Programs\ZAMECO I Data Entry.lnk"
powershell -NoProfile -Command ^
    "$ws = New-Object -ComObject WScript.Shell; ^
     $s = $ws.CreateShortcut('%STARTMENU%'); ^
     $s.TargetPath = '%EXE_PATH%'; ^
     $s.WorkingDirectory = '%PUBLISH_DIR%'; ^
     $s.Save()" >nul 2>&1

:: ─── Launch ──────────────────────────────────────────────────────────
echo.
echo  ╔══════════════════════════════════════════════════════════╗
echo  ║  [✔] Installation Complete!                             ║
echo  ║                                                          ║
echo  ║  ► Desktop shortcut: ZAMECO I Data Entry               ║
echo  ║  ► App location: %PUBLISH_DIR:~0,40%  ║
echo  ║                                                          ║
echo  ║  Launching application now...                            ║
echo  ╚══════════════════════════════════════════════════════════╝
echo.
timeout /t 2 /nobreak >nul
start "" "%EXE_PATH%"
exit /b 0

:: ═══════════════════════════════════════════════════════════════════════
:InstallDotNet
:: ─── Download .NET 6 SDK via PowerShell ──────────────────────────────
echo.
echo  ┌─────────────────────────────────────────────────────────┐
echo  │  Downloading .NET 6 SDK (~200MB)                        │
echo  │  Source: Microsoft Official                             │
echo  └─────────────────────────────────────────────────────────┘
echo.

set "DOTNET_TEMP=%TEMP%\dotnet6_sdk_installer.exe"

:: Use PowerShell to download with progress
powershell -NoProfile -Command ^
    "[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12; ^
     $ProgressPreference = 'SilentlyContinue'; ^
     $url = 'https://download.visualstudio.microsoft.com/download/pr/9b09acdf-e28f-4c6e-87a3-50a6a2fb5be9/b28de9c94d7c474c4f00869c65e3c7e1/dotnet-sdk-6.0.428-win-x64.exe'; ^
     Write-Host '  Downloading .NET 6 SDK...'; ^
     Invoke-WebRequest -Uri $url -OutFile '%DOTNET_TEMP%' -UseBasicParsing; ^
     Write-Host '  Download complete.'"

if not exist "%DOTNET_TEMP%" (
    echo  [!] Primary download failed. Trying dotnet-install script...
    powershell -NoProfile -ExecutionPolicy Bypass -Command ^
        "[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12; ^
         $ProgressPreference = 'SilentlyContinue'; ^
         Invoke-WebRequest -Uri 'https://dot.net/v1/dotnet-install.ps1' -OutFile '%TEMP%\dotnet-install.ps1' -UseBasicParsing; ^
         & '%TEMP%\dotnet-install.ps1' -Channel 6.0 -InstallDir '%LOCALAPPDATA%\Microsoft\dotnet' -NoPath"
    
    set "PATH=%LOCALAPPDATA%\Microsoft\dotnet;!PATH!"
    where dotnet >nul 2>&1
    if errorlevel 1 exit /b 1
    exit /b 0
)

echo  [*] Installing .NET 6 SDK silently...
"%DOTNET_TEMP%" /install /quiet /norestart /log "%TEMP%\dotnet6_install_log.txt"
if errorlevel 1 (
    echo  [✘] Installer returned error. See: %TEMP%\dotnet6_install_log.txt
    exit /b 1
)

:: Refresh PATH
for /f "tokens=*" %%i in ('powershell -NoProfile -Command "[Environment]::GetEnvironmentVariable(\"PATH\", \"Machine\")"') do set "PATH=%%i;%PATH%"

echo  [✔] .NET 6 SDK installed successfully.
exit /b 0
