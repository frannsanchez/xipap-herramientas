"""Utilidades › Convertir a Markdown.

Usa MarkItDown (https://github.com/microsoft/markitdown) para pasar PDF, Word, Excel, PowerPoint,
imágenes, páginas web y otros formatos a Markdown (.md), un texto simple que se lee bien en un chat.

Todo se convierte en esta PC y no se guarda nada: el archivo llega, se convierte en memoria y se
devuelve el texto. Las funciones de MarkItDown que mandan el contenido a servicios en internet
(Azure Document Intelligence, descripción de imágenes con IA y transcripción de audio) no se usan.
Para fotos y PDF escaneados se suma el OCR de Tesseract, que también funciona sin internet.
"""
import csv, io, os, re, sys, threading
from importlib.util import find_spec
from pathlib import Path

import componentes
from tareas import ErrorUsuario

LIMITE = 100_000_000          # tamaño máximo de un archivo o una página web
MAX_PAG_OCR = 60              # páginas escaneadas que se reconocen por archivo
FORMATOS = {                  # formato → módulos que necesita MarkItDown (extras de requisitos.txt)
    "PDF": ("pdfminer", "pdfplumber"), "Word (.docx)": ("mammoth", "lxml"),
    "Excel (.xlsx)": ("pandas", "openpyxl"), "Excel 97-2003 (.xls)": ("pandas", "xlrd"),
    "PowerPoint (.pptx)": ("pptx",), "Outlook (.msg)": ("olefile",),
    "Transcripciones de YouTube": ("youtube_transcript_api",), "OCR de PDF escaneados": ("pypdfium2", "PIL"),
}
IMAGENES = {".jpg", ".jpeg", ".png", ".tif", ".tiff", ".bmp", ".gif", ".webp"}
TEXTO = {".csv", ".tsv", ".txt", ".md", ".json", ".jsonl", ".xml", ".html", ".htm", ".rss", ".atom"}
AUDIO_VIDEO = {".mp3", ".wav", ".m4a", ".ogg", ".flac", ".aac", ".wma", ".mp4", ".mov", ".avi", ".mkv", ".webm"}
VIEJOS = {".doc": "Word", ".ppt": "PowerPoint"}
CODIFICACIONES = {"utf-8", "utf-8-sig", "utf-16", "cp1252", "latin-1"}
_lock = threading.Lock()
_md = {}


# ---------------- estado ----------------
def _version():
    if not find_spec("markitdown"):
        return None
    try:
        from importlib.metadata import version
        return version("markitdown")
    except Exception:
        return "?"


def _complementos():
    try:
        from importlib.metadata import entry_points
        return sorted({ep.name for ep in entry_points(group="markitdown.plugin")})
    except Exception:
        return []


def estado():
    v = _version()
    if v is None and componentes.librerias["estado"] == "listo":
        componentes._refrescar_imports()
        v = _version()
    return {
        "markitdown": v,
        "python": f"{sys.version_info[0]}.{sys.version_info[1]}",
        "python_ok": sys.version_info >= (3, 10),
        "librerias": dict(componentes.librerias),
        "faltan": [f for f, mods in FORMATOS.items() if not all(find_spec(m) for m in mods)] if v else [],
        "complementos": _complementos() if v else [],
        "ocr": componentes.ocr_estado(),
    }


def instalar_librerias():
    componentes.revisar_librerias(forzar=True)
    return estado()


def ocr_instalar():
    componentes.ocr_instalar()
    return estado()


# ---------------- opciones y nombres ----------------
def _opciones(o):
    o = o if isinstance(o, dict) else {}
    tipo = str(o.get("tipo") or "").strip().lower().lstrip(".")
    codif = str(o.get("codif") or "").strip().lower()
    return {"ocr": bool(o.get("ocr", True)), "imagenes": bool(o.get("imagenes")),
            "complementos": bool(o.get("complementos")),
            "tipo": "." + tipo if re.fullmatch(r"[a-z0-9]{1,8}", tipo) else "",
            "codif": codif if codif in CODIFICACIONES else ""}


def nombre_md(base):
    s = re.sub(r"[^\w .-]+", " ", str(base or ""), flags=re.UNICODE).replace("_", " ")
    s = re.sub(r"\s+", " ", s).strip(" .-")[:90].strip(" .-")
    return (s or "documento") + ".md"


def _ext(nombre):
    return Path(str(nombre or "")).suffix.lower()


def _ext_contenido(data):
    """Para archivos sin extensión: reconoce PDF e imágenes por los primeros bytes."""
    firmas = ((b"%PDF", ".pdf"), (b"\x89PNG", ".png"), (b"\xff\xd8\xff", ".jpg"), (b"II*\x00", ".tif"),
              (b"MM\x00*", ".tif"), (b"GIF8", ".gif"), (b"BM", ".bmp"))
    return next((e for f, e in firmas if data[:8].startswith(f)), "")


# ---------------- MarkItDown ----------------
def _markitdown(complementos):
    if not find_spec("markitdown"):
        if componentes.librerias["estado"] == "instalando":
            raise ErrorUsuario("MarkItDown todavía se está instalando en la PC. Probá de nuevo en unos minutos.")
        if sys.version_info < (3, 10):
            raise ErrorUsuario(f"MarkItDown necesita Python 3.10 o más nuevo y la PC tiene Python {sys.version_info[0]}.{sys.version_info[1]}.")
        componentes.revisar_librerias(forzar=True)
        raise ErrorUsuario("Falta MarkItDown en la PC. Se está instalando solo; probá de nuevo en unos minutos.")
    clave = bool(complementos)
    if clave not in _md:
        from markitdown import MarkItDown
        _md[clave] = MarkItDown(enable_plugins=clave)
    return _md[clave]


def _error_markitdown(e, nombre, ext):
    from markitdown import FileConversionException, MissingDependencyException, UnsupportedFormatException
    if isinstance(e, UnsupportedFormatException):
        if ext in VIEJOS:
            return ErrorUsuario(f"Los archivos {ext} (formato viejo de {VIEJOS[ext]}) no se pueden convertir. "
                                f"Abrilo en {VIEJOS[ext]} y guardalo como {ext}x.")
        return ErrorUsuario(f"MarkItDown no reconoce este tipo de archivo{f' ({ext})' if ext else ''}.")
    if isinstance(e, MissingDependencyException):
        componentes.revisar_librerias(forzar=True)
        return ErrorUsuario(f"Faltaba un componente para leer archivos {ext or 'de este tipo'}. Se está instalando en la PC; "
                            "probá de nuevo en unos minutos.")
    if isinstance(e, FileConversionException):
        detalle = " ".join(f"{type(a.exc_info[1]).__name__}: {a.exc_info[1]}" for a in (e.attempts or []) if a.exc_info)
        if re.search(r"password|encrypt|contrase", detalle, re.I):
            return ErrorUsuario(f"{nombre} está protegido con contraseña. Quitale la contraseña y volvé a intentar.")
        return ErrorUsuario(f"No se pudo leer {nombre}: puede estar dañado. ({detalle[:200] or e})")
    return None


def _preparar_texto(data, ext, opc):
    """Codificación por defecto pensada para archivos de Windows en español, y CSV con punto y coma."""
    codif = opc["codif"]
    if not codif:
        if data.startswith((b"\xff\xfe", b"\xfe\xff")):
            codif = "utf-16"
        else:
            try:
                data.decode("utf-8")
                codif = "utf-8-sig"
            except UnicodeDecodeError:
                codif = "cp1252"
    if ext not in (".csv", ".tsv"):
        return data, ext, codif
    try:
        texto = data.decode(codif)
    except (UnicodeDecodeError, LookupError):
        return data, ext, codif
    primera = next((l for l in texto.splitlines() if l.strip()), "")
    sep = "\t" if ext == ".tsv" else max((";", "\t", ","), key=primera.count)
    if sep == "," or not primera.count(sep):
        return data, ".csv", codif
    salida = io.StringIO()
    csv.writer(salida, lineterminator="\n").writerows(csv.reader(io.StringIO(texto), delimiter=sep))
    return salida.getvalue().encode("utf-8"), ".csv", "utf-8"


# ---------------- arreglos del resultado ----------------
_SEP = re.compile(r"^\|(\s*:?-{3,}:?\s*\|)+\s*$")


def _celdas(linea):
    return [c.strip() for c in re.split(r"(?<!\\)\|", linea.strip()[1:-1])]


def _es_fila(linea):
    l = linea.strip()
    return len(l) > 1 and l.startswith("|") and l.endswith("|")


def _fila(celdas):
    return "| " + " | ".join(celdas) + " |"


def _arreglar_tablas(md, excel):
    """Word: la primera fila pasa a ser el encabezado (MarkItDown deja uno vacío).
    Excel: sin NaN, sin "Unnamed: 3", sin ".0" en los números enteros y sin filas vacías."""
    ls, i = md.split("\n"), 0
    while i + 2 < len(ls):
        if (_es_fila(ls[i]) and _SEP.match(ls[i + 1].strip()) and _es_fila(ls[i + 2])
                and not any(_celdas(ls[i])) and len(_celdas(ls[i + 2])) == len(_celdas(ls[i]))):
            ls[i] = ls.pop(i + 2)
        i += 1
    if not excel:
        return "\n".join(ls)
    out = []
    for i, l in enumerate(ls):
        if _es_fila(l) and not _SEP.match(l.strip()):
            enc = i + 1 < len(ls) and bool(_SEP.match(ls[i + 1].strip()))
            cs = ["" if c == "NaN" or (enc and re.fullmatch(r"Unnamed: \d+", c)) else
                  (c[:-2] if re.fullmatch(r"-?\d+\.0", c) else c) for c in _celdas(l)]
            if not enc and not any(cs):
                continue
            l = _fila(cs)
        out.append(l)
    return "\n".join(out)


def _limpiar(md, ext):
    md = (md or "").replace("\r\n", "\n")
    if "|" in md:
        md = _arreglar_tablas(md, ext in (".xlsx", ".xls", ".xlsm"))
    md = re.sub(r"[ \t]+\n", "\n", md)
    return re.sub(r"\n{3,}", "\n\n", md).strip() + "\n"


# ---------------- OCR ----------------
def _png(img):
    from PIL import ImageOps
    img = ImageOps.exif_transpose(img).convert("L")
    if max(img.size) < 1400:
        img = img.resize((img.width * 2, img.height * 2))
    b = io.BytesIO()
    img.save(b, "PNG", compress_level=1)
    return b.getvalue()


def _paginas(textos):
    if len(textos) == 1:
        return textos[0][1]
    return "\n\n".join(f"## Página {n}\n\n{t}" for n, t in textos)


def _ocr_imagen(data, nombre):
    from PIL import Image, ImageSequence
    try:
        img = Image.open(io.BytesIO(data))
        cuadros = [c.copy() for c, _ in zip(ImageSequence.Iterator(img), range(MAX_PAG_OCR))]
    except Exception:
        raise ErrorUsuario(f"No se pudo abrir la imagen {nombre}. Si es .heic (iPhone), pasala a JPG.")
    textos = [(n, componentes.ocr_texto(_png(c)).strip()) for n, c in enumerate(cuadros, 1)]
    return _paginas([(n, t) for n, t in textos if t]), len(cuadros)


def _ocr_pdf(data, md):
    """Reconoce las páginas sin texto (escaneadas). Si todo el PDF es escaneado, el resultado es el OCR."""
    import pypdfium2 as pdfium
    try:
        pdf = pdfium.PdfDocument(data)
    except Exception:
        return md, 0, []
    try:
        vacias = []
        for i in range(len(pdf)):
            pag = pdf[i]
            tp = pag.get_textpage()
            if len(re.sub(r"\s", "", tp.get_text_range())) < 25:
                vacias.append(i)
            tp.close()
            pag.close()
        if not vacias:
            return md, 0, []
        avisos = []
        if len(vacias) > MAX_PAG_OCR:
            avisos.append(f"Se reconocieron las primeras {MAX_PAG_OCR} páginas escaneadas de {len(vacias)}.")
            vacias = vacias[:MAX_PAG_OCR]
        textos = []
        for i in vacias:
            pag = pdf[i]
            img = pag.render(scale=300 / 72).to_pil()
            pag.close()
            t = componentes.ocr_texto(_png(img)).strip()
            if t:
                textos.append((i + 1, t))
        todas = len(vacias) == len(pdf)
        if todas or not md.strip():
            return _paginas(textos) if textos else md, len(vacias), avisos
        extra = "\n\n".join(f"### Página {n}\n\n{t}" for n, t in textos)
        return (md.rstrip() + "\n\n## Texto reconocido en páginas escaneadas\n\n" + extra) if extra else md, len(vacias), avisos
    finally:
        pdf.close()


# ---------------- conversión ----------------
def _convertir(data, nombre, ext, opc, hacer):
    ocr_ok = opc["ocr"] and componentes.ocr_estado()["listo"]
    avisos, ocr = [], 0
    with _lock:
        md = ""
        try:
            r = hacer()
            md, titulo = r.markdown or "", r.title
        except ErrorUsuario:
            raise
        except Exception as e:
            err = _error_markitdown(e, nombre, ext)
            if not (ext in IMAGENES and ocr_ok):
                if err:
                    raise err
                raise
            titulo = None
        if ocr_ok and ext in IMAGENES:
            texto, _ = _ocr_imagen(data, nombre)
            md = (md.rstrip() + "\n\n" + texto) if md.strip() and texto else (texto or md)
            ocr = 1
        elif ocr_ok and ext == ".pdf":
            md, ocr, av = _ocr_pdf(data, md)
            avisos += av
    if ext == ".pdf" and md.lstrip().startswith("%PDF"):
        raise ErrorUsuario(f"No se pudo leer {nombre}: el PDF parece dañado.")
    md = _limpiar(md, ext)
    if not md.strip():
        if ext in IMAGENES or ext == ".pdf":
            avisos.append("No se encontró texto." + ("" if ocr_ok else " Si es una foto o un escaneo, activá el reconocimiento de texto (OCR) en Opciones."))
        else:
            avisos.append("El archivo no tiene texto para convertir.")
    return {"nombre": nombre, "nombre_md": nombre_md(Path(nombre).stem),
            "md": md, "caracteres": len(md), "lineas": md.count("\n"), "ocr": ocr, "avisos": avisos, "titulo": titulo or ""}


def convertir(data: bytes, nombre: str, opciones: dict):
    opc = _opciones(opciones)
    nombre = (nombre or "archivo").replace("\\", "/").split("/")[-1][:200] or "archivo"
    if not data:
        raise ErrorUsuario(f"{nombre} está vacío.")
    ext = opc["tipo"] or _ext(nombre) or _ext_contenido(data)
    if ext in (".heic", ".heif"):
        raise ErrorUsuario("Las fotos .heic del iPhone no se pueden leer. Pasala a JPG y volvé a intentar.")
    if ext in AUDIO_VIDEO:
        raise ErrorUsuario("Audio y video no se convierten: MarkItDown los transcribe con un servicio en internet "
                           "y los datos tienen que quedar en la PC.")
    md = _markitdown(opc["complementos"])
    from markitdown import StreamInfo
    datos, ext_md, codif = data, ext, opc["codif"] or None
    if ext in TEXTO or (not ext and opc["codif"]):
        datos, ext_md, codif = _preparar_texto(data, ext, opc)
    info = StreamInfo(filename=nombre, extension=ext_md or None, charset=codif)
    return _convertir(data, nombre, ext, opc,
                      lambda: md.convert_stream(io.BytesIO(datos), stream_info=info, keep_data_uris=opc["imagenes"]))


def convertir_url(d: dict):
    url = str(d.get("url") or "").strip()
    if not url:
        raise ErrorUsuario("Escribí la dirección de la página.")
    if not re.match(r"^https?://", url, re.I):
        if re.match(r"^[\w.-]+\.[a-z0-9]+(:\d+)?(/|$)", url, re.I):
            url = "https://" + url
        else:
            raise ErrorUsuario("La dirección tiene que empezar con http:// o https://")
    opc = _opciones(d.get("opciones"))
    md = _markitdown(opc["complementos"])
    import requests
    from urllib.parse import urlparse
    try:
        resp = requests.get(url, stream=True, timeout=(10, 40), headers={
            "Accept": "text/markdown, text/html;q=0.9, text/plain;q=0.8, */*;q=0.1",
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0 Safari/537.36 XIPAP"})
        resp.raise_for_status()
        buf = bytearray()
        for parte in resp.iter_content(65536):
            buf += parte
            if len(buf) > LIMITE:
                raise ErrorUsuario("La página es demasiado grande (más de 100 MB).")
    except ErrorUsuario:
        raise
    except requests.exceptions.Timeout:
        raise ErrorUsuario("La página tardó demasiado en responder.")
    except requests.exceptions.HTTPError:
        raise ErrorUsuario(f"La página respondió con un error ({resp.status_code}). Revisá la dirección.")
    except requests.exceptions.RequestException:
        raise ErrorUsuario("No se pudo abrir la página. Revisá la dirección y la conexión a internet de la PC.")
    resp._content, resp._content_consumed = bytes(buf), True   # MarkItDown lee de acá lo que ya se bajó
    u = urlparse(resp.url)
    ext = opc["tipo"] or _ext(u.path)
    tipo = resp.headers.get("content-type", "").split(";")[0].strip().lower()
    if tipo == "application/pdf":
        ext = ".pdf"
    elif tipo.startswith("image/") and not ext:
        ext = "." + tipo.split("/")[1].replace("jpeg", "jpg")
    if not ext and not tipo.startswith("text/"):
        ext = _ext_contenido(bytes(buf[:8]))
    nombre = (u.netloc + u.path).rstrip("/") or url
    res = _convertir(bytes(buf), nombre, ext, opc,
                     lambda: md.convert_response(resp, keep_data_uris=opc["imagenes"]))
    base = res["titulo"] or (u.netloc + (" " + Path(u.path).stem if Path(u.path).stem else ""))
    res.update(nombre=resp.url, nombre_md=nombre_md(base))
    return res
