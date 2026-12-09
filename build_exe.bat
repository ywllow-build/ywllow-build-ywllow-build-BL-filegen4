@echo off
REM ------------------------------------------------------------------
REM  Builds BulkFileGenerator.exe (Windows), installing packages from
REM  the company Artifactory mirror. Run it from the project folder.
REM  Needs Python 3.9+ on PATH.
REM
REM  The Artifactory address (with your user and token) is NOT kept in
REM  this file. Set it once for your Windows user, in Command Prompt:
REM      setx ARTIF_URL "https://<user>:<token>@<artifactory address>/simple"
REM  then open a new Command Prompt and run this file.
REM ------------------------------------------------------------------
cd /d "%~dp0"

if "%ARTIF_URL%"=="" (
  echo ARTIF_URL is not set. See the note at the top of this file.
  goto :fail
)

echo Installing build requirements from Artifactory...
python -m pip install --index-url %ARTIF_URL% --default-timeout=1000 --upgrade -r requirements.txt pyinstaller || goto :fail

echo.
echo Packing the project list and the page into the app...
python make_bundle.py || goto :fail

echo.
echo Building the .exe...
python -m PyInstaller --noconfirm --clean --onefile ^
  --name BulkFileGenerator ^
  --noconsole --icon app.ico ^
  --hidden-import _bundled --hidden-import clr ^
  --collect-all webview --collect-all pythonnet --collect-all clr_loader ^
  BulkFileGenerator.py || goto :fail

del /q _bundled.py 2>nul
if exist dist\config.json del /q dist\config.json

echo.
echo Done! Your app is at:  %~dp0dist\BulkFileGenerator.exe
echo Share only the .exe. It opens in its own window and creates the Projects\ folder next to itself.
pause
exit /b 0

:fail
del /q _bundled.py 2>nul
echo.
echo ERROR: Build failed - see the messages above.
pause
exit /b 1
