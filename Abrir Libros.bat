@echo off
rem Abre Libros Leidos desde el codigo fuente, con una consola para ver errores.
cd /d "%~dp0"
where py >nul 2>nul && (py -3 app\server.py) || (python app\server.py)
pause
