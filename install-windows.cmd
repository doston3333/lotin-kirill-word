@echo off
rem Installs the "Lotin <-> Kirill" add-in for Word on this Windows user account.
rem It downloads manifest.xml and registers it the same way Microsoft's own sideloading tools do.
set "DIR=%LOCALAPPDATA%\LotinKirillWord"
if not exist "%DIR%" mkdir "%DIR%"
echo Yuklab olinmoqda...
curl -fsSL -o "%DIR%\manifest.xml" "https://doston3333.github.io/lotin-kirill-word/manifest.xml"
if errorlevel 1 (
  echo Yuklab bo'lmadi. Internetni tekshirib, qayta urinib ko'ring.
  pause
  exit /b 1
)
reg add "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "941180f2-615f-4c13-8c8f-4be18f2ccb2d" /t REG_SZ /d "%DIR%\manifest.xml" /f >nul
if errorlevel 1 (
  echo O'rnatib bo'lmadi.
  pause
  exit /b 1
)
echo.
echo Tayyor! Word'ni to'liq yopib, qayta oching.
echo So'ng "Bosh sahifa" (Home) bo'limida "Lotin <-> Kirill" tugmasi chiqadi.
echo Chiqmasa: Qo'yish (Insert) - Mening qo'shimchalarim (My Add-ins).
echo.
pause
