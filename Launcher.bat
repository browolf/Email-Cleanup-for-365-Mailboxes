@echo off
setlocal EnableExtensions
title Email Cleanup - Starting

rem Repository-friendly launcher.
rem Keep this file, EmailCleanupApp.ps1 and EmailCleanupApp.config.json together.
set "APPDIR=%~dp0"
set "SCRIPT=%APPDIR%EmailCleanupApp.ps1"
set "CONFIG=%APPDIR%EmailCleanupApp.config.json"
set "PWSH=pwsh.exe"

echo Email Cleanup
echo =============
echo.

rem Locate PowerShell 7. Install with WinGet if it is not present.
where pwsh.exe >nul 2>&1
if errorlevel 1 (
    echo PowerShell 7 is not installed.
    echo Installing PowerShell 7 using WinGet...
    echo A Windows elevation prompt may appear.
    echo.

    where winget.exe >nul 2>&1
    if errorlevel 1 (
        echo ERROR: WinGet is not available on this computer.
        echo Install Microsoft App Installer or install PowerShell 7 manually.
        echo.
        pause
        exit /b 1
    )

    winget install --id Microsoft.PowerShell --source winget --installer-type wix --exact --silent --accept-source-agreements --accept-package-agreements
    if errorlevel 1 (
        echo.
        echo ERROR: PowerShell 7 could not be installed.
        echo Try running this launcher as an administrator or install PowerShell 7 manually.
        pause
        exit /b 1
    )

    if exist "%ProgramFiles%\PowerShell\7\pwsh.exe" (
        set "PWSH=%ProgramFiles%\PowerShell\7\pwsh.exe"
    ) else (
        where pwsh.exe >nul 2>&1
        if errorlevel 1 (
            echo.
            echo ERROR: PowerShell 7 installation completed, but pwsh.exe could not be found.
            echo Restart Windows and run this launcher again.
            pause
            exit /b 1
        )
    )
) else (
    for /f "delims=" %%P in ('where pwsh.exe 2^>nul') do if not defined PWSHFOUND set "PWSH=%%P"& set "PWSHFOUND=1"
)

rem Check that the application files exist beside the launcher.
if not exist "%SCRIPT%" (
    echo ERROR: EmailCleanupApp.ps1 could not be found.
    echo.
    echo Keep launcher.bat in the same folder as EmailCleanupApp.ps1.
    echo Expected path:
    echo %SCRIPT%
    echo.
    pause
    exit /b 1
)

if not exist "%CONFIG%" (
    echo ERROR: EmailCleanupApp.config.json could not be found.
    echo.
    echo Keep the configuration file in the same folder as launcher.bat.
    echo Expected path:
    echo %CONFIG%
    echo.
    pause
    exit /b 1
)

echo Checking Microsoft Graph modules...
"%PWSH%" -NoLogo -NoProfile -ExecutionPolicy Bypass -Command ^
  "$ErrorActionPreference='Stop';" ^
  "$required=@('Microsoft.Graph.Authentication','Microsoft.Graph.Mail');" ^
  "foreach($module in $required){" ^
  "  if(-not (Get-Module -ListAvailable -Name $module)){" ^
  "    Write-Host ('Installing ' + $module + ' for the current user...');" ^
  "    Install-Module -Name $module -Scope CurrentUser -Repository PSGallery -Force -AllowClobber;" ^
  "  } else { Write-Host ($module + ' is installed.'); }" ^
  "}"

if errorlevel 1 (
    echo.
    echo ERROR: The Microsoft Graph modules could not be installed.
    echo Check the internet connection and PowerShell Gallery access.
    pause
    exit /b 1
)

echo.
echo Starting Email Cleanup...
start "" "%PWSH%" -NoLogo -NoProfile -STA -ExecutionPolicy Bypass -File "%SCRIPT%" -ConfigPath "%CONFIG%"

endlocal
exit /b 0
