@echo off
(
if not exist "%LOCALAPPDATA%\GestorCatalogoAgora" mkdir "%LOCALAPPDATA%\GestorCatalogoAgora"
powershell.exe -NoProfile -WindowStyle Hidden -File "%~dp0ActualizarGestor.ps1" > "%LOCALAPPDATA%\GestorCatalogoAgora\ultima-actualizacion.log" 2>&1
powershell.exe -NoProfile -STA -WindowStyle Hidden -File "%~dp0Conexion.ps1"
exit /b
)
