@echo off
chcp 65001 >nul
title Instalar XIPAP - Herramientas internas
set "REPO=https://github.com/frannsanchez/xipap-herramientas.git"
set "DESTINO=C:\XIPAP"
set "ORIGEN=%USERPROFILE%\Desktop\Scripts"
if not exist "%ORIGEN%" if defined OneDrive set "ORIGEN=%OneDrive%\Desktop\Scripts"
echo.
echo  ============================================================
echo   Instalando XIPAP - Herramientas internas en %DESTINO%
echo  ============================================================
echo.
where git >nul 2>nul
if errorlevel 1 (
  echo  Falta instalar Git. Descargalo de https://git-scm.com/download/win
  echo  e instalalo con las opciones que vienen marcadas. Despues volve a abrir este archivo.
  goto fin
)
set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY where python >nul 2>nul && set "PY=python"
if not defined PY (
  echo  Falta instalar Python. Descargalo de https://www.python.org/downloads/
  echo  y en el instalador marca "Add python.exe to PATH". Despues volve a abrir este archivo.
  goto fin
)
if exist "%DESTINO%\.git" (
  echo  Ya estaba instalado: se busca la ultima version.
  git -C "%DESTINO%" pull --ff-only
  goto datos
)
if exist "%DESTINO%" (
  if exist "%DESTINO%_anterior" (
    echo  Ya existen %DESTINO% y %DESTINO%_anterior de instalaciones viejas.
    echo  Renombra o borra %DESTINO%_anterior y volve a abrir este archivo.
    goto fin
  )
  echo  Hay una instalacion anterior en %DESTINO%: se renombra a %DESTINO%_anterior
  ren "%DESTINO%" "XIPAP_anterior"
)
echo  Descargando desde GitHub. La primera vez se abre el navegador para iniciar sesion...
git clone "%REPO%" "%DESTINO%"
if errorlevel 1 (
  echo.
  echo  No se pudo descargar. Revisa la conexion a internet y que hayas iniciado sesion en GitHub.
  goto fin
)
if exist "%DESTINO%_anterior\datos" (
  echo  Copiando los datos de la instalacion anterior...
  xcopy "%DESTINO%_anterior\datos" "%DESTINO%\datos\" /E /I /Y /Q >nul
)
:datos
if not exist "%DESTINO%\datos\plantillas" mkdir "%DESTINO%\datos\plantillas"
if not exist "%DESTINO%\datos\plantillas\Informe_de_Control_Tecnico.docx" (
  if exist "%ORIGEN%\Informe Tecnico\Plantilla\Informe_de_Control_Tecnico.docx" (
    copy "%ORIGEN%\Informe Tecnico\Plantilla\Informe_de_Control_Tecnico.docx" "%DESTINO%\datos\plantillas\" >nul
    echo  Plantilla del informe tecnico copiada desde la carpeta Scripts.
  ) else (
    echo  OJO: copia la plantilla Informe_de_Control_Tecnico.docx a %DESTINO%\datos\plantillas
  )
)
if not exist "%DESTINO%\datos\Llamados preventivos\configuracion.json" (
  if not exist "%DESTINO%\datos\importar" mkdir "%DESTINO%\datos\importar"
  for %%F in (Equipos_Forzados.txt Pacientes_Forzados.txt) do if exist "%ORIGEN%\Llamados preventivos\%%F" copy "%ORIGEN%\Llamados preventivos\%%F" "%DESTINO%\datos\importar\" >nul
)
echo.
echo  Instalando las librerias de Python...
%PY% -m pip install --upgrade pip --quiet
%PY% -m pip install -r "%DESTINO%\requisitos.txt" --quiet
echo  Creando el acceso directo "XIPAP Herramientas" en el Escritorio...
powershell -NoProfile -ExecutionPolicy Bypass -Command "$s=(New-Object -ComObject WScript.Shell).CreateShortcut([Environment]::GetFolderPath('Desktop')+'\XIPAP Herramientas.lnk');$s.TargetPath='%DESTINO%\Iniciar.bat';$s.WorkingDirectory='%DESTINO%';$s.IconLocation='%SystemRoot%\System32\shell32.dll,13';$s.Save()"
echo.
echo  ============================================================
echo   Listo. Para usarla: doble clic en "XIPAP Herramientas"
echo   en el Escritorio. Las actualizaciones se bajan solas.
echo  ============================================================
:fin
echo.
pause
