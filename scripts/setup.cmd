@echo off
:: Purpose: Install, update or remove the Office add-ins. Double-click to run; no admin needed.
:: Built by scripts/mksetup.ps1 from scripts/setup.ps1 (therepos/office) when a release is made: do not edit.
set "PS_TEMP=%TEMP%\addin-setup-%RANDOM%.ps1"
:: The paths go through variables: written into the command, an apostrophe in a folder name (O'Brien) would end the text
set "PS_SELF=%~f0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$l = [IO.File]::ReadAllLines($env:PS_SELF); $s = [Array]::IndexOf($l, '::__PS_BEGIN__') + 1; [IO.File]::WriteAllLines($env:PS_TEMP, $l[$s..($l.Count - 1)])"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%PS_TEMP%"
set "RC=%ERRORLEVEL%"
del /f /q "%PS_TEMP%" >nul 2>&1
exit /b %RC%
::__PS_BEGIN__
