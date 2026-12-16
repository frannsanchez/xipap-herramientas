@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Instalando las librerias de la app (Informe tecnico, Llamados preventivos y Convertir a Markdown)...
where py >nul 2>nul
if %errorlevel%==0 (
  py -3 -m pip install --upgrade pip
  py -3 -m pip install -r requisitos.txt
) else (
  python -m pip install --upgrade pip
  python -m pip install -r requisitos.txt
)
echo.
echo Listo. Para convertir el informe a PDF hace falta Microsoft Word o LibreOffice (gratis):
echo https://www.libreoffice.org/download/download/
echo.
echo El OCR (texto de fotos y PDF escaneados) se instala desde la app: Utilidades ^> Convertir a Markdown ^> Opciones.
echo.
pause
