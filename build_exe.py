"""
Build script for creating standalone executable using PyInstaller.
"""

import os
import sys
import subprocess
import shutil
from pathlib import Path


def create_spec_file():
    """Create PyInstaller spec file with custom configuration."""
    spec_content = '''
# -*- mode: python ; coding: utf-8 -*-

block_cipher = None

a = Analysis(
    ['main_app_tkinter.py'],
    pathex=[],
    binaries=[],
    datas=[],
    hiddenimports=[
        'tkinter',
        'tkinter.ttk',
        'tkinter.filedialog',
        'tkinter.messagebox',
        'tkinter.scrolledtext',
        'pptx',
        'pptx.presentation',
        'pptx.slide',
        'pptx.shapes',
        'pptx.enum.shapes',
        'lxml',
        'xml.etree.ElementTree',
        'xml.dom.minidom'
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
    [],
    name='PPTX_XML_Extractor',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon='icon.ico' if os.path.exists('icon.ico') else None,
)
'''
    
    with open('pptx_extractor.spec', 'w') as f:
        f.write(spec_content.strip())
    
    print("✓ Created PyInstaller spec file")


def install_dependencies():
    """Install required dependencies."""
    print("Installing dependencies...")
    try:
        subprocess.run([sys.executable, '-m', 'pip', 'install', '-r', 'requirements.txt'], 
                      check=True, capture_output=True, text=True)
        print("✓ Dependencies installed successfully")
        return True
    except subprocess.CalledProcessError as e:
        print(f"✗ Failed to install dependencies: {e}")
        print(f"Error output: {e.stderr}")
        return False


def build_executable():
    """Build the executable using PyInstaller."""
    print("Building executable...")
    try:
        # Clean previous builds
        if os.path.exists('dist'):
            shutil.rmtree('dist')
        if os.path.exists('build'):
            shutil.rmtree('build')
        
        # Build using spec file
        subprocess.run([sys.executable, '-m', 'PyInstaller', 'pptx_extractor.spec'], 
                      check=True, capture_output=True, text=True)
        
        print("✓ Executable built successfully")
        print(f"✓ Executable location: {os.path.abspath('dist/PPTX_XML_Extractor.exe')}")
        return True
        
    except subprocess.CalledProcessError as e:
        print(f"✗ Failed to build executable: {e}")
        print(f"Error output: {e.stderr}")
        return False


def create_installer_script():
    """Create a simple installer script."""
    installer_content = '''@echo off
echo PPTX to XML Extractor - Installation Script
echo ==========================================
echo.

set "INSTALL_DIR=%USERPROFILE%\\Desktop\\PPTX XML Extractor"
set "EXE_NAME=PPTX_XML_Extractor.exe"

echo Creating installation directory...
if not exist "%INSTALL_DIR%" mkdir "%INSTALL_DIR%"

echo Copying executable...
copy "%~dp0%EXE_NAME%" "%INSTALL_DIR%\\%EXE_NAME%"

if %ERRORLEVEL% EQU 0 (
    echo.
    echo Installation completed successfully!
    echo Application installed to: %INSTALL_DIR%
    echo.
    echo You can now run the application from:
    echo %INSTALL_DIR%\\%EXE_NAME%
    echo.
    echo Would you like to create a desktop shortcut? (Y/N)
    set /p CREATE_SHORTCUT=
    
    if /i "%CREATE_SHORTCUT%"=="Y" (
        echo Creating desktop shortcut...
        powershell -Command "$WshShell = New-Object -comObject WScript.Shell; $Shortcut = $WshShell.CreateShortcut('%USERPROFILE%\\Desktop\\PPTX XML Extractor.lnk'); $Shortcut.TargetPath = '%INSTALL_DIR%\\%EXE_NAME%'; $Shortcut.WorkingDirectory = '%INSTALL_DIR%'; $Shortcut.Description = 'PPTX to XML Extraction Tool'; $Shortcut.Save()"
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
'''
    
    with open('install.bat', 'w', encoding='utf-8') as f:
        f.write(installer_content.strip())
    
    print("✓ Created installer script (install.bat)")


def create_simple_icon():
    """Create a simple icon file if none exists."""
    if not os.path.exists('icon.ico'):
        print("No icon file found. You can add an 'icon.ico' file for a custom application icon.")


def main():
    """Main build process."""
    print("PPTX to XML Extractor - Build Script")
    print("====================================")
    print()
    
    # Check if we're in the right directory
    if not os.path.exists('main_app.py'):
        print("✗ main_app.py not found. Please run this script from the project directory.")
        return False
    
    # Create icon placeholder
    create_simple_icon()
    
    # Install dependencies
    if not install_dependencies():
        return False
    
    # Create spec file
    create_spec_file()
    
    # Build executable
    if not build_executable():
        return False
    
    # Create installer
    create_installer_script()
    
    print()
    print("Build completed successfully!")
    print("============================")
    print()
    print("Files created:")
    print(f"  • Executable: dist/PPTX_XML_Extractor.exe")
    print(f"  • Installer:  install.bat")
    print()
    print("To distribute:")
    print("  1. Copy PPTX_XML_Extractor.exe and install.bat to the target machine")
    print("  2. Run install.bat to install the application")
    print("  3. Or run PPTX_XML_Extractor.exe directly")
    print()
    
    return True


if __name__ == "__main__":
    success = main()
    if not success:
        sys.exit(1)