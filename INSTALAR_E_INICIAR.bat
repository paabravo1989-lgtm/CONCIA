@echo off
setlocal
set "ORIGEN=%~dp0"
set "DESTINO="
if exist "%~dp0esm_trazabilidad.py" set "DESTINO=%~dp0"
if not defined DESTINO if exist "%~dp0..\esm_trazabilidad.py" set "DESTINO=%~dp0..\"
if not defined DESTINO (
  echo No encuentro el programa. Copia esta carpeta DENTRO de ESM_Trazabilidad_completo y vuelve a abrir este archivo.
  pause
  exit /b 1
)
if /i not "%ORIGEN%"=="%DESTINO%" (
  if not exist "%DESTINO%respaldo_v1" mkdir "%DESTINO%respaldo_v1"
  for %%F in (esm_app.py esm_centro.py esm_resumen.py centro.js) do (
    if not exist "%DESTINO%respaldo_v1\%%F" copy /Y "%DESTINO%%%F" "%DESTINO%respaldo_v1\%%F" >nul
    copy /Y "%ORIGEN%%%F" "%DESTINO%%%F" >nul || (echo No se pudo copiar %%F & pause & exit /b 1)
  )
)
cd /d "%DESTINO%"
findstr /c:"api/seguimiento" centro.js >nul || (echo La carpeta no tiene la version nueva. & pause & exit /b 1)
echo Version 2 instalada en: %CD%
echo Abriendo http://127.0.0.1:8770  -  deja esta ventana abierta.
start "" cmd /c "timeout /t 6 /nobreak >nul & start http://127.0.0.1:8770"
py -3 -m uvicorn esm_app:app --host 127.0.0.1 --port 8770
pause
