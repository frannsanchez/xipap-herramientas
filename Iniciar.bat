@echo off
chcp 65001 >nul
title XIPAP - Herramientas internas
cd /d "%~dp0"
set "GIT_TERMINAL_PROMPT=0"
set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY where python >nul 2>nul && set "PY=python"
if not defined PY (
  echo.
  echo  No se encontro Python en esta PC.
  echo  Instalalo desde https://www.python.org/downloads/ marcando "Add python.exe to PATH".
  goto fin
)
:inicio
if exist ".git" (
  where git >nul 2>nul
  if not errorlevel 1 (
    echo  Buscando actualizaciones...
    git pull --ff-only --quiet
  )
)
%PY% servidor.py
if %errorlevel%==3 (
  echo.
  echo  Actualizacion instalada: reiniciando el servidor...
  echo.
  goto inicio
)
:fin
pause
