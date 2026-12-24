@echo off
cd /d "%~dp0"
echo ===============================================
echo ESM v3.0 - TRAZABILIDAD SAP-SAT R1 A R7
echo ===============================================
py -3 -m pip install -r requirements.txt
py -3 -m uvicorn esm_app:app --host 127.0.0.1 --port 8765
pause
