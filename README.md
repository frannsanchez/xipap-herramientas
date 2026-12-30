# XIPAP · Herramientas internas

Portal interno que corre en una PC de la empresa y se usa desde esa PC y desde el celular por la red local (Wi-Fi).

| Sector | Herramienta | Qué hace |
|---|---|---|
| Stock | Armado de pedidos | Lee las tablas de reserva del mail, permite completar serie, lote y N° de reserva desde el celular e imprime la planilla de armado. |
| Stock | Remitos | Completa el remito manual (RMT) y lo imprime directo sobre el formulario preimpreso, sin imagen de fondo. Si la descripción no entra, lo reparte en varios remitos con el mismo encabezado; cada uno termina con "Continúa en RMT N°" y el número que se cargue (sin ese número no imprime). Los conjuntos de ítems (equipo con sus accesorios, etc.) se arman en la pestaña Conjuntos y se cargan en cualquier bloque con un botón; quedan en la PC (datos\remitos\conjuntos.json). La pestaña Clientes es la cartera de destinatarios (datos\remitos\clientes.json): al escribir o elegir el cliente en Señor(es) se completan domicilio, localidad, I.V.A. y C.U.I.T. El remito en curso queda guardado en el navegador del equipo donde se carga. |
| Todos | Configuración | Modo claro, oscuro o automático (por dispositivo), Buscar actualizaciones y Productos: la lista interna de códigos y nombres (datos\catalogo\productos.json), que se edita en la app y se puede importar de a muchos desde un Excel de dos columnas (código y nombre). Completa solos los nombres en el Armado de pedidos, los Remitos y los Conjuntos. |
| Servicio técnico | Informe técnico | Completa el Informe de Control Técnico a partir del PDF de servicio del fabricante (RESMED) y lo une en un solo PDF. |
| Servicio técnico | Mantenimiento preventivo | Valida serie por serie la planilla de mantenimientos (leída de la carpeta de OneDrive sincronizada en la PC o subida a mano) contra el reporte de ubicaciones de Calipso; si no hay errores arma el análisis del mes (equipos con cambio de filtro o trampa de agua, insumos, vendidos, equipos en XIPAP y mesas de anestesia) con el formato de la hoja ANALISIS, para copiar al mail o descargar en Excel. |
| Servicio | Llamados preventivos | Arma el listado mensual de pacientes con equipos alquilados cruzando el cubo de Calipso con los contactos. Las reglas se editan desde la página. Con el informe del mes anterior (guardado desde la app o cargado a mano desde su Excel, en `datos\Llamados preventivos\Historial`) completa la columna Control con PACIENTE EXISTENTE o NUEVO PACIENTE y agrega debajo la tabla PACIENTES DADOS DE BAJA. |
| Utilidades | Convertir a Markdown | Pasa PDF, Word, Excel, PowerPoint, imágenes, páginas web y otros formatos a `.md` con [MarkItDown](https://github.com/microsoft/markitdown), con las opciones de su línea de comandos en pantalla (tipo de archivo, codificación, imágenes incrustadas, complementos). Agrega OCR local con Tesseract para fotos y PDF escaneados. Todo se convierte en la PC y no se guarda; no se usan las funciones de MarkItDown que mandan datos a servicios en internet (Azure, descripción de imágenes con IA, transcripción de audio). |

## Datos sensibles

Todo lo que tenga datos de pacientes o personales queda **solo en la PC**, en la carpeta `datos/`, que está en `.gitignore`:
reservas, Excel de Calipso y contactos, informes generados, la plantilla del informe (tiene firma) y las reglas de llamados (incluyen pacientes forzados).
Este repositorio tiene solo código.

## Instalación (una sola vez)

1. Instalar [Python](https://www.python.org/downloads/) (marcar *Add python.exe to PATH*) y [Git](https://git-scm.com/download/win).
2. Ejecutar `Instalar_XIPAP.bat`: descarga el repositorio en `C:\XIPAP`, copia la plantilla y los forzados de la carpeta `Scripts` del Escritorio, instala las librerías y crea el acceso directo **XIPAP Herramientas** en el Escritorio.

Para el Informe técnico, la PC necesita Microsoft Word o LibreOffice.

## Actualizaciones

`Iniciar.bat` baja la última versión de GitHub cada vez que se abre, y la página tiene **Menú › Configuración › Buscar actualizaciones**, que la instala y reinicia el servidor sola. La carpeta `datos/` nunca se toca.

Si `requisitos.txt` cambió, el servidor corre `pip install -r requisitos.txt` en segundo plano al iniciar (`app/componentes.py`; la marca queda en `datos/requisitos.instalados`). El OCR (Tesseract, con winget, y los idiomas español e inglés en `datos/ocr/tessdata`) se instala con un botón en Utilidades › Convertir a Markdown › Opciones.

## Estructura

```
servidor.py            servidor local (biblioteca estándar de Python) y API
app/tareas.py          lo que la página le pide a la PC (archivos, reglas, versión)
app/informe_tecnico.py Informe técnico
app/llamados.py        Llamados preventivos
app/mantenimiento.py   Mantenimiento preventivo
app/conversor.py       Convertir a Markdown (MarkItDown + OCR)
app/componentes.py     instalación automática de librerías y del OCR
app/configuracion_inicial.json  reglas de arranque de Llamados (sin pacientes)
web/index.html         la página (una sola, sin dependencias de compilación)
datos/                 solo en la PC, nunca en el repositorio
```
