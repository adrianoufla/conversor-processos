@echo off
if exist "%LOCALAPPDATA%\ConversorProcessos\desinstalar.ps1" (
  copy /y "%LOCALAPPDATA%\ConversorProcessos\desinstalar.ps1" "%TEMP%\desinstalar_conversor.ps1" >nul
) else (
  copy /y "%~dp0arquivos\desinstalar.ps1" "%TEMP%\desinstalar_conversor.ps1" >nul
)
powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "%TEMP%\desinstalar_conversor.ps1"
