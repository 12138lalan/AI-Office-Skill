@echo off
setlocal
pushd "%~dp0" || exit /b 1
set "PYTHONUTF8=1"
set "PY=.venv\Scripts\python.exe"
if not exist "%PY%" (
  python -m venv .venv
  if errorlevel 1 goto fail
)
"%PY%" -c "import PIL, pptx, docx, openpyxl, imageio_ffmpeg" >nul 2>&1
if errorlevel 1 (
  "%PY%" -m pip install -r requirements.txt
  if errorlevel 1 goto fail
)
set "SOURCE=examples\wind.json"
if not "%~1"=="" set "SOURCE=%~f1"
set "DEST=out\demo-%RANDOM%-%RANDOM%"
"%PY%" scripts\run.py "%SOURCE%" -o "%DEST%"
if errorlevel 1 goto fail
echo Done. Open %DEST%\replay.html to play the video.
start "" "%DEST%"
popd
exit /b 0
:fail
echo Please check Python and the error above.
pause
popd
exit /b 1
