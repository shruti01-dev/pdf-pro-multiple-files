@echo off
setlocal
cd /d "%~dp0"

python -m pip install -q pyinstaller
python -m PyInstaller --noconfirm --clean pdf.spec
if errorlevel 1 exit /b 1

set ISCC=
if exist "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
if exist "%ProgramFiles%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles%\Inno Setup 6\ISCC.exe"
if exist "%LocalAppData%\Programs\Inno Setup 6\ISCC.exe" set "ISCC=%LocalAppData%\Programs\Inno Setup 6\ISCC.exe"
if "%ISCC%"=="" (
  echo Inno Setup not found. Install with:
  echo   winget install --id JRSoftware.InnoSetup -e
  exit /b 1
)

"%ISCC%" "installer\ssa_pdf_studio.iss"
echo.
echo Installer: installer_output\SSA-PDF-Studio-Setup.exe
endlocal
