"""Instalación automática de componentes en la PC.

- Librerías de Python: si requisitos.txt cambió desde la última instalación (por ejemplo, después de
  una actualización), el servidor corre "pip install -r requisitos.txt" en segundo plano al iniciar.
- OCR (reconocimiento de texto en imágenes y PDF escaneados): Tesseract, un programa que funciona sin
  internet. Se instala desde Utilidades › Convertir a Markdown con winget, y el idioma español se baja
  a datos/ocr/tessdata.
"""
import hashlib, importlib, os, re, shutil, site, subprocess, sys, tempfile, threading, time, urllib.request
from pathlib import Path

APP = Path(__file__).resolve().parent
BASE = APP.parent
DATOS = BASE / "datos"
REQUISITOS = BASE / "requisitos.txt"
MARCA_REQ = DATOS / "requisitos.instalados"
TESSDATA = DATOS / "ocr" / "tessdata"
IDIOMAS_OCR = ("spa", "eng")
URL_IDIOMA = "https://raw.githubusercontent.com/tesseract-ocr/tessdata_fast/main/{}.traineddata"
SIN_VENTANA = getattr(subprocess, "CREATE_NO_WINDOW", 0)

_lock = threading.Lock()
librerias = {"estado": "", "msg": ""}   # estado: "" (nada que hacer) · instalando · listo · error
ocr_inst = {"estado": "", "msg": ""}    # estado: "" · instalando · listo · error
_tess = {"exe": None, "idiomas": None, "dir": None, "t": 0}


# ---------------- librerías de Python ----------------
def _huella():
    try:
        req = REQUISITOS.read_bytes()
    except OSError:
        req = b""
    return hashlib.sha256(req + f"|{sys.version_info[0]}.{sys.version_info[1]}|{sys.executable}".encode()).hexdigest()


def _refrescar_imports():
    """Hace visibles las librerías recién instaladas sin reiniciar el servidor."""
    try:
        u = site.getusersitepackages()
        if u and os.path.isdir(u) and u not in sys.path:
            site.addsitedir(u)
    except Exception:
        pass
    importlib.invalidate_caches()


def _pip_error(salida):
    salida = salida or ""
    if any(x in salida for x in ("NewConnectionError", "Failed to establish", "getaddrinfo", "ProxyError", "Max retries", "ConnectTimeout")):
        return "No hay conexión a internet en la PC para bajar las librerías."
    m = re.search(r"No matching distribution found for (\S+)", salida)
    if m:
        return f"pip no encontró una versión de {m.group(1)} compatible con Python {sys.version_info[0]}.{sys.version_info[1]} de esta PC."
    lineas = [l.strip() for l in salida.splitlines() if l.strip()]
    errores = [l for l in lineas if l.lower().startswith("error")]
    return " ".join((errores or lineas)[-3:])[:400] or "pip terminó con un error."


def _instalar_librerias():
    try:
        r = subprocess.run([sys.executable, "-m", "pip", "install", "--disable-pip-version-check", "--no-input",
                            "-r", str(REQUISITOS)], capture_output=True, text=True, timeout=1800,
                           creationflags=SIN_VENTANA, cwd=str(BASE))
        if r.returncode != 0:
            raise RuntimeError(_pip_error((r.stderr or "") + "\n" + (r.stdout or "")))
        DATOS.mkdir(parents=True, exist_ok=True)
        MARCA_REQ.write_text(_huella(), encoding="utf-8")
        _refrescar_imports()
        librerias.update(estado="listo", msg="")
        print("  Componentes instalados.")
    except subprocess.TimeoutExpired:
        librerias.update(estado="error", msg="La instalación tardó demasiado. Revisá la conexión a internet de la PC.")
    except FileNotFoundError:
        librerias.update(estado="error", msg="No se encontró Python para instalar las librerías.")
    except Exception as e:
        librerias.update(estado="error", msg=str(e) or "No se pudieron instalar las librerías.")
    if librerias["estado"] == "error":
        print("  No se pudieron instalar los componentes:", librerias["msg"])


def revisar_librerias(forzar=False):
    """Al iniciar el servidor: instala en segundo plano lo que falte de requisitos.txt (solo si cambió)."""
    with _lock:
        if librerias["estado"] == "instalando":
            return librerias
        try:
            hecho = MARCA_REQ.read_text(encoding="utf-8").strip() == _huella()
        except OSError:
            hecho = False
        if hecho and not forzar:
            return librerias
        librerias.update(estado="instalando", msg="")
    print("  Instalando componentes nuevos en segundo plano (pip)…")
    threading.Thread(target=_instalar_librerias, daemon=True).start()
    return librerias


# ---------------- OCR (Tesseract) ----------------
def _buscar_tesseract():
    exe = shutil.which("tesseract")
    if exe:
        return exe
    for base in (os.environ.get("ProgramFiles"), os.environ.get("ProgramFiles(x86)"),
                 os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs") if os.environ.get("LOCALAPPDATA") else None):
        if base:
            p = Path(base) / "Tesseract-OCR" / "tesseract.exe"
            if p.exists():
                return str(p)
    return None


def _dir_propio():
    return str(TESSDATA) if TESSDATA.is_dir() and any(TESSDATA.glob("*.traineddata")) else None


def tesseract(refrescar=False):
    """{exe, idiomas, dir}: dónde está Tesseract y qué idiomas tiene (se guarda un minuto)."""
    if not refrescar and _tess["t"] and time.time() - _tess["t"] < 60:
        return _tess
    exe, idiomas, carpeta = _buscar_tesseract(), [], _dir_propio()
    if exe:
        try:
            r = subprocess.run([exe, "--list-langs"] + (["--tessdata-dir", carpeta] if carpeta else []),
                               capture_output=True, text=True, timeout=20, creationflags=SIN_VENTANA)
            idiomas = [l.strip() for l in (r.stdout + "\n" + r.stderr).splitlines()
                       if l.strip() and " " not in l.strip() and not l.lower().startswith(("list", "error"))]
        except Exception:
            idiomas = []
    _tess.update(exe=exe, idiomas=idiomas, dir=carpeta, t=time.time())
    return _tess


def ocr_estado():
    t = tesseract()
    return {"instalado": bool(t["exe"]), "idiomas": t["idiomas"], "listo": bool(t["exe"]) and "spa" in t["idiomas"],
            "windows": os.name == "nt", "instalacion": dict(ocr_inst)}


def _bajar_idioma(cod):
    destino = TESSDATA / f"{cod}.traineddata"
    if destino.exists() and destino.stat().st_size > 100_000:
        return
    TESSDATA.mkdir(parents=True, exist_ok=True)
    req = urllib.request.Request(URL_IDIOMA.format(cod), headers={"User-Agent": "XIPAP-Herramientas"})
    with urllib.request.urlopen(req, timeout=60) as r:
        datos = r.read(60_000_000)
    if len(datos) < 100_000:
        raise RuntimeError(f"El archivo del idioma {cod} llegó incompleto.")
    tmp = destino.with_suffix(".parcial")
    tmp.write_bytes(datos)
    os.replace(tmp, destino)


def _instalar_ocr():
    try:
        if not _buscar_tesseract():
            if os.name != "nt":
                raise RuntimeError("Instalá Tesseract con el gestor de paquetes del sistema (por ejemplo, apt install tesseract-ocr).")
            winget = shutil.which("winget")
            if not winget:
                raise RuntimeError("Esta PC no tiene winget para instalar programas. Instalá Tesseract a mano desde "
                                   "https://github.com/UB-Mannheim/tesseract/wiki y después tocá Reintentar.")
            ocr_inst["msg"] = "Instalando Tesseract. Si Windows pide permiso, aceptalo en la PC."
            r = subprocess.run([winget, "install", "--id", "UB-Mannheim.TesseractOCR", "-e", "--silent",
                                "--accept-package-agreements", "--accept-source-agreements", "--disable-interactivity"],
                               capture_output=True, text=True, timeout=1200, creationflags=SIN_VENTANA)
            if not _buscar_tesseract():
                detalle = " ".join(l.strip() for l in (r.stdout or "").splitlines()[-3:] if l.strip())[:300]
                raise RuntimeError("No se pudo instalar Tesseract" + (f" ({detalle})" if detalle else "") +
                                   ". Si Windows pidió permiso, hay que aceptarlo en la PC.")
        for cod in IDIOMAS_OCR:
            ocr_inst["msg"] = "Bajando el idioma " + ("español" if cod == "spa" else "inglés") + "…"
            _bajar_idioma(cod)
        t = tesseract(refrescar=True)
        if "spa" not in t["idiomas"]:
            raise RuntimeError("Tesseract quedó instalado pero no reconoce el idioma español.")
        ocr_inst.update(estado="listo", msg="")
    except subprocess.TimeoutExpired:
        ocr_inst.update(estado="error", msg="La instalación tardó demasiado. Si Windows pidió permiso en la PC, aceptalo y tocá Reintentar.")
    except OSError as e:
        ocr_inst.update(estado="error", msg=f"No se pudo bajar el idioma del OCR. Revisá la conexión a internet de la PC. ({e})")
    except Exception as e:
        ocr_inst.update(estado="error", msg=str(e))
    tesseract(refrescar=True)


def ocr_instalar():
    with _lock:
        if ocr_inst["estado"] != "instalando":
            ocr_inst.update(estado="instalando", msg="Preparando la instalación…")
            threading.Thread(target=_instalar_ocr, daemon=True).start()
    return ocr_estado()


def ocr_texto(imagen_png: bytes, timeout=180):
    """Reconoce el texto de una imagen PNG con Tesseract (en la PC, sin internet).
    La imagen pasa por un archivo temporal que se borra enseguida (Tesseract en Windows no lee bien desde stdin)."""
    t = tesseract()
    if not t["exe"]:
        return ""
    idiomas = "+".join(c for c in IDIOMAS_OCR if c in t["idiomas"]) or None
    fd, ruta = tempfile.mkstemp(suffix=".png", prefix="xipap-ocr-")
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(imagen_png)
        extra = ["stdout", "--psm", "3"] + (["-l", idiomas] if idiomas else []) + (["--tessdata-dir", t["dir"]] if t["dir"] else [])
        r = subprocess.run([t["exe"], ruta] + extra, capture_output=True, timeout=timeout, creationflags=SIN_VENTANA)
        if r.returncode != 0:  # por ejemplo, si la carpeta temporal tiene acentos: se prueba pasándola directo
            r = subprocess.run([t["exe"], "stdin"] + extra, input=imagen_png, capture_output=True, timeout=timeout,
                               creationflags=SIN_VENTANA)
        return r.stdout.decode("utf-8", "replace")
    finally:
        try:
            os.unlink(ruta)
        except OSError:
            pass
