# Notas para trabajar en este repositorio

- Proyecto: portal interno de XIPAP que corre en una PC de la empresa (Windows) y se usa por la red local. No hay versión online.
- **Nunca subir datos sensibles**: nada de nombres de pacientes, teléfonos, domicilios, Excel reales, informes, la plantilla Word (tiene firma y DNI) ni `datos/`. Para probar, usar datos inventados.
- La lógica de Informe técnico y Llamados preventivos se integró desde scripts que el usuario usaba por consola. Mantener el mismo resultado: la hoja "Equipos por Paciente" tiene que salir igual.
- Las reglas de Llamados (abreviaturas, obras sociales, palabras excluidas, forzados) viven en `datos/Llamados preventivos/configuracion.json` y se editan desde la página; `app/configuracion_inicial.json` es solo el punto de partida y no lleva pacientes.
- La PC se actualiza con `git pull` (Iniciar.bat y Menú › Buscar actualizaciones, que sale con código 3 para que Iniciar.bat reinicie el servidor). Cada cambio que se suba a `main` le llega a la PC: probar antes de subir.
- `web/index.html` es una sola página sin build. `servidor.py` usa solo la biblioteca estándar; las librerías externas (python-docx, pypdf, docx2pdf, openpyxl) se importan solo dentro de las herramientas.
- Textos de la interfaz en español rioplatense, claros y cortos.
- Remitos: las posiciones de cada campo (en mm sobre A4, `RML` en `web/index.html`) salen del Word que se usaba para imprimir sobre el formulario preimpreso; el texto se dibuja en SVG con Calibri. Si se tocan, comparar contra un remito impreso. La guía gris de la vista previa se dibuja con líneas: no usar el escaneo del formulario.
- Conjuntos de ítems de Remitos: viven en `datos/remitos/conjuntos.json` (API `/api/remitos/conjuntos` en `app/tareas.py`). En el remito, la línea de observación se muestra como "Observación" en la interfaz pero se imprime como "OBS:".
