"""Informe técnico: completa el "Informe de Control Técnico" a partir del
informe de servicio del fabricante (RESMED).

Integrado a la app a partir de completar_informe.py: misma lógica, sin
consola. Los datos que antes se pedían por teclado (cliente, marca, modelo y
notas) llegan desde la página.

  1. Lee del PDF la fecha ("Serviced:") y el número de serie ("Reference:").
  2. Completa la plantilla Word (sin tocar el original) y la pasa a PDF con
     Microsoft Word (docx2pdf) o LibreOffice.
  3. Une el informe completado con el PDF del fabricante en un único PDF.
"""
import copy
import re
import subprocess
from datetime import datetime
from pathlib import Path

import docx
from docx.shared import RGBColor
from docx.text.paragraph import Paragraph
from pypdf import PdfReader, PdfWriter

# ------------------------------------------------------------ configuración
APP = Path(__file__).resolve().parent
# La plantilla queda solo en la PC (tiene firma y datos personales): nunca se sube al repositorio.
PLANTILLA_DOCX = APP.parent / "datos" / "plantillas" / "Informe_de_Control_Tecnico.docx"
CARPETA_SALIDA = APP.parent / "datos" / "Informes tecnicos"
FORMATO_FECHA_SALIDA = "%d/%m/%Y"          # None para dejarla como en el PDF (AAAA-MM-DD)
FORMATO_FECHA_NOMBRE_ARCHIVO = "%d.%m.%Y"  # nombre final: "<N° de serie> - DD.MM.AAAA.pdf"
COLOR_PLACEHOLDER = "EE0000"               # rojo de los campos a completar en la plantilla


# ------------------------------------------------------------ 1) datos del PDF del fabricante
def extraer_datos_resmed(pdf_path: Path):
    """Devuelve (fecha_str, fecha_dt, nro_serie_str) leídos del PDF de RESMED."""
    reader = PdfReader(str(pdf_path))
    texto_completo = ""
    for page in reader.pages:
        texto_completo += (page.extract_text() or "") + "\n"
    match = re.search(
        r"Reference:\s*(?P<serie>\S+)\s+Serviced:\s*(?P<fecha>\d{4}\s*-\s*\d{2}\s*-\s*\d{2})",
        texto_completo,
    )
    if not match:
        raise ValueError(
            "No se pudo encontrar 'Reference:' y 'Serviced:' en el PDF de RESMED. "
            "Verificá que el archivo sea el informe de servicio original del software del fabricante."
        )
    nro_serie = match.group("serie").strip()
    fecha_raw = re.sub(r"\s+", "", match.group("fecha"))
    fecha_dt = datetime.strptime(fecha_raw, "%Y-%m-%d")
    fecha_final = fecha_dt.strftime(FORMATO_FECHA_SALIDA) if FORMATO_FECHA_SALIDA else fecha_raw
    return fecha_final, fecha_dt, nro_serie


# ------------------------------------------------------------ 2) completar la plantilla Word
def _es_run_placeholder(run, texto_esperado):
    if run.text.strip() != texto_esperado:
        return False
    try:
        color = run.font.color.rgb
    except Exception:
        color = None
    return color is not None and str(color) == COLOR_PLACEHOLDER


def _reemplazar_run(run, nuevo_texto):
    run.text = nuevo_texto
    try:
        run.font.color.rgb = RGBColor(0x00, 0x00, 0x00)
    except Exception:
        pass


def _clonar_parrafo_despues(paragraph):
    nuevo_p = copy.deepcopy(paragraph._p)
    paragraph._p.addnext(nuevo_p)
    return Paragraph(nuevo_p, paragraph._parent)


def completar_docx(fecha, cliente, marca, modelo, nro_serie, notas, ruta_salida: Path):
    if not PLANTILLA_DOCX.exists():
        raise FileNotFoundError(f"No se encuentra la plantilla en: {PLANTILLA_DOCX}")
    doc = docx.Document(str(PLANTILLA_DOCX))
    campos_simples = {"FECHA": fecha, "CLIENTE": cliente, "MARCA": marca, "MODELO": modelo, "NRO DE SERIE": nro_serie}
    encontrados = {k: False for k in campos_simples}
    parrafo_notas = None
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            for campo, valor in campos_simples.items():
                if not encontrados[campo] and _es_run_placeholder(run, campo):
                    _reemplazar_run(run, valor)
                    encontrados[campo] = True
            if not parrafo_notas and _es_run_placeholder(run, "NOTAS"):
                parrafo_notas = paragraph
    faltantes = [c for c, ok in encontrados.items() if not ok]
    if faltantes:
        raise ValueError(
            "No se encontraron en la plantilla los siguientes campos: " + ", ".join(faltantes)
            + ". Si la plantilla fue editada, revisá que los textos sigan en rojo y con ese texto exacto."
        )
    if parrafo_notas is None:
        raise ValueError("No se encontró el campo 'NOTAS' en la plantilla.")
    if notas:
        parrafos_notas = [parrafo_notas]
        ultimo = parrafo_notas
        for _ in range(len(notas) - 1):
            ultimo = _clonar_parrafo_despues(ultimo)
            parrafos_notas.append(ultimo)
        for paragraph, nota in zip(parrafos_notas, notas):
            for run in paragraph.runs:
                if _es_run_placeholder(run, "NOTAS"):
                    _reemplazar_run(run, nota)
    else:
        for run in parrafo_notas.runs:
            if _es_run_placeholder(run, "NOTAS"):
                _reemplazar_run(run, "")
    ruta_salida.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(ruta_salida))
    return ruta_salida


# ------------------------------------------------------------ 3) Word a PDF
def _buscar_soffice():
    for candidato in ("soffice", "soffice.exe",
                      r"C:\Program Files\LibreOffice\program\soffice.exe",
                      r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        try:
            subprocess.run([candidato, "--version"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=15)
            return candidato
        except Exception:
            continue
    return None


def convertir_docx_a_pdf(ruta_docx: Path) -> Path:
    ruta_pdf = ruta_docx.with_suffix(".pdf")
    try:  # Opción A: Microsoft Word (docx2pdf)
        from docx2pdf import convert
        convert(str(ruta_docx), str(ruta_pdf))
        if ruta_pdf.exists():
            return ruta_pdf
    except Exception:
        pass
    soffice = _buscar_soffice()  # Opción B: LibreOffice
    if soffice:
        subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(ruta_docx.parent), str(ruta_docx)],
                       check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        if ruta_pdf.exists():
            return ruta_pdf
    raise RuntimeError(
        "No se pudo convertir el Word a PDF: no se encontró Microsoft Word ni LibreOffice en la PC. "
        "Instalá alguno de los dos (LibreOffice es gratis: https://www.libreoffice.org/) y volvé a intentar."
    )


# ------------------------------------------------------------ 4) unir PDFs
def combinar_pdfs(pdf_informe: Path, pdf_resmed: Path, pdf_salida: Path):
    writer = PdfWriter()
    for pdf in (pdf_informe, pdf_resmed):
        for page in PdfReader(str(pdf)).pages:
            writer.add_page(page)
    pdf_salida.parent.mkdir(parents=True, exist_ok=True)
    with open(pdf_salida, "wb") as f:
        writer.write(f)


def sanitizar_nombre(texto: str) -> str:
    texto = re.sub(r'[\\/:*?"<>|]+', "_", texto)
    return re.sub(r"\s+", "_", texto.strip())


def nombre_base(nro_serie, fecha_dt):
    return f"{sanitizar_nombre(nro_serie)} - {fecha_dt.strftime(FORMATO_FECHA_NOMBRE_ARCHIVO)}"
