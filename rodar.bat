@echo off
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
set ROBO_VIDEO=1
rem Pausa de cada passo, em segundos. Aumente para ficar mais lento.
set ROBO_PAUSA=2
cd /d "%~dp0"
set PY=python
py --version >nul 2>nul
if %errorlevel%==0 set PY=py
echo.
echo   Quando quiser iniciar, aperte qualquer tecla.
echo.
pause >nul
%PY% robo_comissoes.py
echo.
echo Terminou!
pause
