@echo off
setlocal
set "WORD_LIVE_INSTALLER=%~dp0Install-WordLive.ps1"
if not exist "%WORD_LIVE_INSTALLER%" (
  echo Nie znaleziono pelnego pakietu Word Live.
  echo Uruchom instalator bezposrednio z folderu word-live-marketplace.
  echo Brakuje pliku Install-WordLive.ps1 obok tego instalatora.
  echo.
  pause
  exit /b 2
)
for %%I in ("%WORD_LIVE_INSTALLER%") do cd /d "%%~dpI"
powershell.exe -NoLogo -NoProfile -ExecutionPolicy RemoteSigned -File "%WORD_LIVE_INSTALLER%"
set "WORD_LIVE_EXIT=%ERRORLEVEL%"
echo.
if not "%WORD_LIVE_EXIT%"=="0" echo Instalacja nie powiodla sie. Kod: %WORD_LIVE_EXIT%
pause
exit /b %WORD_LIVE_EXIT%
