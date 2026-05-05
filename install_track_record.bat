@echo off
REM Track Record Remittance Updater - Installation Script
REM Installs Python 3.13 (if needed) and required packages

echo ============================================
echo Track Record Updater - Installation
echo ============================================
echo.

set PYTHON_EXE=C:\Users\%USERNAME%\AppData\Local\Programs\Python\Python313\python.exe

if exist "%PYTHON_EXE%" (
    echo [OK] Python 3.13 found: %PYTHON_EXE%
    goto :install_packages
)

echo Python 3.13 not found. Attempting to install via winget...

winget --version >nul 2>&1
if errorlevel 1 (
    echo [ERROR] winget is not available on this system.
    echo Please install Python 3.13 manually from python.org
    pause
    exit /b 1
)

winget install Python.Python.3.13 --silent --accept-package-agreements --accept-source-agreements
if errorlevel 1 (
    echo [ERROR] Failed to install Python via winget.
    echo Please install Python 3.13 manually from python.org
    pause
    exit /b 1
)

echo [OK] Python installed. Re-run this installer after restart if needed.
pause
exit /b 0

:install_packages
echo.
echo Installing required packages...
"%PYTHON_EXE%" -m pip install --upgrade pip --quiet
"%PYTHON_EXE%" -m pip install xlrd openpyxl pandas rapidfuzz

if errorlevel 1 (
    echo.
    echo [ERROR] One or more package installs failed.
    pause
    exit /b 1
)

set CODE_PATH=C:\Users\%USERNAME%\Saluda Grade Advisory LLC\Saluda Grade CRE - Deals\Deals\Z_Automations\Track Record

echo.
echo Checking project files...
if exist "%CODE_PATH%\gui.py"                 (echo   [OK] gui.py)                 else (echo   [MISSING] gui.py)
if exist "%CODE_PATH%\extractor.py"           (echo   [OK] extractor.py)           else (echo   [MISSING] extractor.py)
if exist "%CODE_PATH%\servicer_equitrust.py"  (echo   [OK] servicer_equitrust.py)  else (echo   [MISSING] servicer_equitrust.py)
if exist "%CODE_PATH%\_input\"                (echo   [OK] _input/ folder)         else (echo   [MISSING] _input/ folder)
if exist "%CODE_PATH%\_logs\"                 (echo   [OK] _logs/ folder)          else (echo   [MISSING] _logs/ folder)

echo.
echo Downloading Libre Baskerville font...
"%PYTHON_EXE%" -c "import urllib.request, pathlib, sys; d=pathlib.Path(sys.argv[1]); d.mkdir(exist_ok=True); [urllib.request.urlretrieve('https://cdn.jsdelivr.net/fontsource/fonts/libre-baskerville@latest/latin-'+w+'-normal.ttf', str(d/('LibreBaskerville-'+n+'.ttf'))) for w,n in [('400','Regular'),('700','Bold'),('400-italic','Italic')]]; print('Font download complete.')" "%CODE_PATH%\fonts"

if exist "%CODE_PATH%\fonts\LibreBaskerville-Regular.ttf" (
    echo   [OK] Libre Baskerville fonts ready
) else (
    echo   [WARN] Font download may have failed - app will use system fallback font
)

echo.
echo ============================================
echo   Installation Complete!
echo ============================================
echo.
echo   Usage:
echo     1. Drop remittance report files into _input\ folder
echo     2. Double-click gui.py to launch the updater
echo     3. Select the Track Record workbook when prompted
echo     4. Click "Run Update"
echo.
pause
