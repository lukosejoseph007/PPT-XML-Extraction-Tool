@echo off
echo PPTX to XML Extractor - Installation Script
echo ==========================================
echo.

set "INSTALL_DIR=%USERPROFILE%\Desktop\PPTX XML Extractor"
set "EXE_NAME=PPTX_XML_Extractor.exe"

echo Creating installation directory...
if not exist "%INSTALL_DIR%" mkdir "%INSTALL_DIR%"

echo Copying executable...
copy "%~dp0%EXE_NAME%" "%INSTALL_DIR%\%EXE_NAME%"

if %ERRORLEVEL% EQU 0 (
    echo.
    echo Installation completed successfully!
    echo Application installed to: %INSTALL_DIR%
    echo.
    echo You can now run the application from:
    echo %INSTALL_DIR%\%EXE_NAME%
    echo.
    echo Would you like to create a desktop shortcut? (Y/N)
    set /p CREATE_SHORTCUT=
    
    if /i "%CREATE_SHORTCUT%"=="Y" (
        echo Creating desktop shortcut...
        powershell -Command "$WshShell = New-Object -comObject WScript.Shell; $Shortcut = $WshShell.CreateShortcut('%USERPROFILE%\Desktop\PPTX XML Extractor.lnk'); $Shortcut.TargetPath = '%INSTALL_DIR%\%EXE_NAME%'; $Shortcut.WorkingDirectory = '%INSTALL_DIR%'; $Shortcut.Description = 'PPTX to XML Extraction Tool'; $Shortcut.Save()"
        echo Desktop shortcut created!
    )
    
    echo.
    echo Installation complete! Press any key to exit.
    pause >nul
) else (
    echo.
    echo Installation failed!
    echo Please make sure the executable file is in the same directory as this installer.
    echo.
    pause
)