@echo off

echo Compiling...

iscc "%~dp0DocToPdfCLI_Installer.iss"

if %errorlevel% equ 0 (
    echo Success
) else (
    echo Fail
)
pause