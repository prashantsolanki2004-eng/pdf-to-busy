@echo off
setlocal
set "SRC=%~dp0"
set "APP_DIR=%LOCALAPPDATA%\Programs\BusyStatementDesk"

if not exist "%APP_DIR%" mkdir "%APP_DIR%"
copy /Y "%SRC%BusyStatementDesk.exe" "%APP_DIR%\BusyStatementDesk.exe" >nul
for %%F in (companies.json busy_format.json name_aliases.json party_accounts.json workbench_history.db) do (
  if exist "%SRC%%%F" if not exist "%APP_DIR%\%%F" copy /Y "%SRC%%%F" "%APP_DIR%\%%F" >nul
)

> "%APP_DIR%\Uninstall_BusyStatementDesk.bat" (
  echo @echo off
  echo taskkill /F /IM BusyStatementDesk.exe ^>nul 2^>^&1
  echo reg delete "HKCU\Software\Microsoft\Windows\CurrentVersion\Uninstall\BusyStatementDesk" /f ^>nul 2^>^&1
  echo del /F /Q "%%APPDATA%%\Microsoft\Windows\Start Menu\Programs\Busy 21 Statement Desk.lnk" ^>nul 2^>^&1
  echo del /F /Q "%%USERPROFILE%%\Desktop\Busy 21 Statement Desk.lnk" ^>nul 2^>^&1
  echo rmdir /S /Q "%APP_DIR%"
)

powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "$appDir = '%APP_DIR%';" ^
  "$exe = Join-Path $appDir 'BusyStatementDesk.exe';" ^
  "Unblock-File -Path $exe -ErrorAction SilentlyContinue;" ^
  "$ws = New-Object -ComObject WScript.Shell;" ^
  "foreach ($lnkPath in @((Join-Path $env:APPDATA 'Microsoft\Windows\Start Menu\Programs\Busy 21 Statement Desk.lnk'), (Join-Path $env:USERPROFILE 'Desktop\Busy 21 Statement Desk.lnk'))) {" ^
  "  $s = $ws.CreateShortcut($lnkPath); $s.TargetPath = $exe; $s.WorkingDirectory = $appDir; $s.IconLocation = $exe; $s.Save()" ^
  "};" ^
  "$reg = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\BusyStatementDesk';" ^
  "New-Item -Path $reg -Force | Out-Null;" ^
  "Set-ItemProperty -Path $reg -Name 'DisplayName' -Value 'Busy 21 Statement Desk';" ^
  "Set-ItemProperty -Path $reg -Name 'DisplayVersion' -Value '2.0.0';" ^
  "Set-ItemProperty -Path $reg -Name 'Publisher' -Value 'Busy 21 Statement Desk';" ^
  "Set-ItemProperty -Path $reg -Name 'InstallLocation' -Value $appDir;" ^
  "Set-ItemProperty -Path $reg -Name 'DisplayIcon' -Value $exe;" ^
  "Set-ItemProperty -Path $reg -Name 'UninstallString' -Value ('\"' + (Join-Path $appDir 'Uninstall_BusyStatementDesk.bat') + '\"');" ^
  "Set-ItemProperty -Path $reg -Name 'NoModify' -Value 1 -Type DWord;" ^
  "Set-ItemProperty -Path $reg -Name 'NoRepair' -Value 1 -Type DWord;"

echo Installed Busy 21 Statement Desk to %APP_DIR%
