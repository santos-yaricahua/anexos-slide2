@echo off
rem Ejecuta el agente con el Python de Rocscience (ajusta la ruta si es distinta)
set PY=D:\RS scripting\WinPython\python\python.exe
if exist "%PY%" ("%PY%" "%~dp0agente.py" %*) else (python "%~dp0agente.py" %*)
