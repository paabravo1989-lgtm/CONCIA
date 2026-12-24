@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
echo ======================================================
echo   PROYECTO ESM - TABLERO DE TRAZABILIDAD
echo ======================================================
echo.
if not exist ".venv\Scripts\python.exe" (
  echo Creando entorno Python 3.12...
  py -3.12 -m venv .venv
  if errorlevel 1 (
    echo No se encontro Python 3.12 con el lanzador py. Intentando con python...
    python -m venv .venv
  )
)
if not exist ".venv\Scripts\python.exe" (
  echo No se pudo crear el entorno virtual. Instala Python 3.12 y vuelve a intentar.
  pause
  exit /b 1
)
echo Instalando / verificando dependencias...
.venv\Scripts\python.exe -m pip install --upgrade pip
.venv\Scripts\python.exe -m pip install -r requirements.txt
if errorlevel 1 (
  echo.
  echo No se pudieron instalar las dependencias. Revisa la conexion a internet.
  pause
  exit /b 1
)
echo.
echo Iniciando ESM en http://127.0.0.1:8000
echo Para cerrar el programa, cierra esta ventana.
start "" cmd /c "timeout /t 2 /nobreak >nul & start http://127.0.0.1:8000"
.venv\Scripts\python.exe -m uvicorn esm_app:app --host 127.0.0.1 --port 8000
pause
