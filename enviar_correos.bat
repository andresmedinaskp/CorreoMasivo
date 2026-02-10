@echo off
cd /d "D:\PROYECTOS_PYTHON\Correomasivo"
call .venv\Scripts\activate.bat
start "" /b .venv\Scripts\pythonw.exe enviar_correos.py

