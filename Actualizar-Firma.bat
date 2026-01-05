@echo off
:: ===========================================
:: ACTUALIZAR FIRMA CYS ADUANALES
:: Doble clic para actualizar tu firma
:: ===========================================

echo.
echo Actualizando firma de correo...
echo.

powershell -ExecutionPolicy Bypass -File "%~dp0Instalar-Firma.ps1"

pause
