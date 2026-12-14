"""Lo que la página le pide a la PC para Informe técnico, Llamados preventivos, los conjuntos de Remitos y el catálogo de productos.

Todo queda dentro de la app: la lógica en app/, la plantilla en
app/plantillas y lo que se genera en datos/.
"""
import json, os, re, shutil, subprocess, sys, threading, time, traceback, unicodedata, uuid
from datetime import date, datetime
from importlib.util import find_spec
from pathlib import Path


class ErrorUsuario(Exception):
    """Error con un mensaje para mostrar tal cual en la página."""


APP = Path(__file__).resolve().parent
BASE = APP.parent
DATOS = BASE / "datos"
CARPETA_INFORMES = DATOS / "Informes tecnicos"
CARPETA_LLAMADOS = DATOS / "Llamados preventivos"
PLANTILLA = DATOS / "plantillas" / "Informe_de_Control_Tecnico.docx"
CONFIG = CARPETA_LLAMADOS / "configuracion.json"
CONFIG_INICIAL = APP / "configuracion_inicial.json"
CONJUNTOS = DATOS / "remitos" / "conjuntos.json"  # conjuntos de ítems para cargar en los remitos
CATALOGO = DATOS / "catalogo" / "productos.json"  # código → descripción, cargado desde Configuración
CARPETA_ENTRADAS = DATOS / "_temporal"
CARPETA_IMPORTAR = DATOS / "importar"  # el instalador deja acá los .txt de forzados de los scripts viejos
LIBS_INFORME = {"docx": "python-docx", "pypdf": "pypdf"}
LIBS_LLAMADOS = {"openpyxl": "openpyxl"}
NOMBRES_EXCEL = {"alquilados": "ALQUILADOS.xlsx", "contactos": "Contactos.xlsx"}
LISTAS = ("obras_sociales", "palabras_excluidas", "equipos_forzados", "pacientes_forzados")
_lock_inf, _lock_ll, _lock_cfg, _lock_rm, _lock_cat = threading.Lock(), threading.Lock(), threading.Lock(), threading.Lock(), threading.Lock()
_entradas = {}
_ultimo = None


def _faltan(libs):
    return [nombre for mod, nombre in libs.items() if find_spec(mod) is None]


def _info(p: Path):
    if not p.exists():
        return None
    st = p.stat()
    return {"nombre": p.name, "fecha": datetime.fromtimestamp(st.st_mtime).strftime("%d/%m/%Y %H:%M"),
            "ts": int(st.st_mtime * 1000), "bytes": st.st_size}


def _ocupado(nombre):
    return ErrorUsuario(f"{nombre} está abierto en otro programa (por ejemplo, Excel). Cerralo y volvé a intentar.")


def _norm(s):
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"\s+", " ", re.sub(r"[^A-Za-z ]", " ", s)).strip().upper()


def estado():
    return {
        "informe": {"plantilla": PLANTILLA.exists(), "faltan": _faltan(LIBS_INFORME)},
        "llamados": {"faltan": _faltan(LIBS_LLAMADOS),
                     "alquilados": _info(CARPETA_LLAMADOS / NOMBRES_EXCEL["alquilados"]),
                     "contactos": _info(CARPETA_LLAMADOS / NOMBRES_EXCEL["contactos"])},
    }


def abrir_carpeta(cual):
    carpeta = CARPETA_INFORMES if cual == "informe" else CARPETA_LLAMADOS
    carpeta.mkdir(parents=True, exist_ok=True)
    if not hasattr(os, "startfile"):
        raise ErrorUsuario("Abrir la carpeta solo funciona en la PC con Windows.")
    os.startfile(str(carpeta))
    return {"ok": True}


def _listar(carpeta: Path, patron, limite=40):
    if not carpeta.exists():
        return []
    fs = sorted(carpeta.glob(patron), key=lambda p: p.stat().st_mtime, reverse=True)
    return [_info(p) for p in fs[:limite]]


def ruta_archivo(cual, nombre):
    """Solo entrega archivos generados por la app (nunca otra ruta)."""
    nombre = str(nombre or "")
    if not nombre or Path(nombre).name != nombre or nombre.startswith("."):
        raise ErrorUsuario("Archivo inválido.")
    if cual == "informe":
        p, ok = CARPETA_INFORMES / nombre, nombre.lower().endswith(".pdf")
    else:
        p, ok = CARPETA_LLAMADOS / nombre, re.fullmatch(r"Equipos_Alquilados_.+\.xlsx", nombre) is not None
    if not ok or not p.is_file():
        raise ErrorUsuario("El archivo ya no existe.")
    return p


# ---------------------------------------------------------------- informe técnico
def _it():
    falt = _faltan(LIBS_INFORME)
    if falt:
        raise ErrorUsuario("Faltan instalar en la PC: " + ", ".join(falt) + ". Ejecutá Instalar_Dependencias.bat y volvé a abrir Iniciar.bat.")
    import informe_tecnico
    return informe_tecnico


def _leer_pdf(it, eid, p, nombre):
    try:
        fecha, fecha_dt, serie = it.extraer_datos_resmed(p)
    except ValueError as e:
        raise ErrorUsuario(str(e))
    except Exception as e:
        raise ErrorUsuario(f"No se pudo leer el PDF: {e}")
    base = it.nombre_base(serie, fecha_dt)
    _entradas[eid] = {"pdf": p, "fecha": fecha, "serie": serie, "base": base}
    return {"id": eid, "archivo": nombre, "fecha": fecha, "serie": serie, "salida": base + ".pdf",
            "existe": (CARPETA_INFORMES / f"{base}.pdf").exists()}


def informe_leer(data: bytes, nombre: str):
    it = _it()
    if not data.startswith(b"%PDF"):
        raise ErrorUsuario("El archivo no es un PDF. Elegí el informe de servicio exportado por el software del fabricante.")
    CARPETA_ENTRADAS.mkdir(parents=True, exist_ok=True)
    for f in CARPETA_ENTRADAS.glob("*.pdf"):
        if time.time() - f.stat().st_mtime > 2 * 86400:
            f.unlink(missing_ok=True)
    eid = uuid.uuid4().hex[:12]
    p = CARPETA_ENTRADAS / f"{eid}.pdf"
    p.write_bytes(data)
    try:
        return _leer_pdf(it, eid, p, nombre)
    except ErrorUsuario:
        p.unlink(missing_ok=True)
        raise


def _com_iniciar():
    try:
        import pythoncom  # Word (docx2pdf) lo necesita fuera del hilo principal
        pythoncom.CoInitialize()
        return pythoncom
    except Exception:
        return None


def informe_generar(d: dict):
    it = _it()
    eid = str(d.get("id", ""))
    if not re.fullmatch(r"[0-9a-f]{12}", eid):
        raise ErrorUsuario("Primero cargá el PDF del informe del fabricante.")
    p = CARPETA_ENTRADAS / f"{eid}.pdf"
    if eid not in _entradas:
        if not p.exists():
            raise ErrorUsuario("El PDF cargado ya no está disponible. Volvé a subirlo.")
        _leer_pdf(it, eid, p, "")
    e = _entradas[eid]
    campos = {k: re.sub(r"\s+", " ", str(d.get(k) or "")).strip() for k in ("cliente", "marca", "modelo")}
    vacios = [k for k, v in campos.items() if not v]
    if vacios:
        raise ErrorUsuario("Completá: " + ", ".join(vacios) + ".")
    notas = [re.sub(r"\s+", " ", str(n)).strip()[:600] for n in (d.get("notas") or []) if str(n).strip()][:60]
    temp = CARPETA_INFORMES / "_temp"
    with _lock_inf:
        com = _com_iniciar()
        try:
            docx_temp = it.completar_docx(e["fecha"], campos["cliente"], campos["marca"], campos["modelo"], e["serie"], notas, temp / f"{e['base']}.docx")
            pdf_informe = it.convertir_docx_a_pdf(docx_temp)
            pdf_final = CARPETA_INFORMES / f"{e['base']}.pdf"
            it.combinar_pdfs(pdf_informe, p, pdf_final)
        except PermissionError:
            raise _ocupado(f"{e['base']}.pdf")
        except (ValueError, FileNotFoundError, RuntimeError) as ex:
            raise ErrorUsuario(str(ex))
        except Exception as ex:
            traceback.print_exc()
            raise ErrorUsuario(f"No se pudo generar el informe: {ex}")
        finally:
            shutil.rmtree(temp, ignore_errors=True)
            if com:
                com.CoUninitialize()
    p.unlink(missing_ok=True)
    _entradas.pop(eid, None)
    return {"archivo": pdf_final.name, "lista": informe_lista()}


def informe_lista():
    return _listar(CARPETA_INFORMES, "*.pdf")


# ---------------------------------------------------------------- llamados: reglas
def _cfg_vacia():
    return {"obras_sociales": ["GARRAHAN", "PAMI"], "palabras_excluidas": ["ANESTESIA", "MONITOR"],
            "abreviaturas": {}, "equipos_forzados": [], "pacientes_forzados": []}


def _cfg_guardar(c):
    CARPETA_LLAMADOS.mkdir(parents=True, exist_ok=True)
    tmp = CONFIG.with_suffix(".tmp")
    tmp.write_text(json.dumps(c, ensure_ascii=False, indent=1), encoding="utf-8")
    os.replace(tmp, CONFIG)


def _cfg_leer():
    if CONFIG.exists():
        try:
            c = json.loads(CONFIG.read_text(encoding="utf-8"))
        except Exception:
            raise ErrorUsuario(f"No se pudo leer {CONFIG}. Si lo editaste a mano, revisá el formato o borralo para volver a las reglas iniciales.")
    else:
        c = json.loads(CONFIG_INICIAL.read_text(encoding="utf-8")) if CONFIG_INICIAL.exists() else _cfg_vacia()
        _importar_forzados(c)
        _cfg_guardar(c)
    base = _cfg_vacia()
    for k in base:
        if not isinstance(c.get(k), type(base[k])):
            c[k] = base[k]
    return c


def _importar_forzados(c):
    """Primera vez: suma los equipos y pacientes forzados de los .txt de los scripts anteriores."""
    for nombre, lista in (("Equipos_Forzados.txt", "equipos_forzados"), ("Pacientes_Forzados.txt", "pacientes_forzados")):
        p = CARPETA_IMPORTAR / nombre
        if not p.exists():
            continue
        for l in p.read_text(encoding="utf-8-sig").splitlines():
            t = l.strip()
            if t and not t.startswith("#") and t not in c[lista]:
                c[lista].append(t)
        p.replace(p.with_name(p.stem + ".importado.txt"))


def _ll():
    falt = _faltan(LIBS_LLAMADOS)
    if falt:
        raise ErrorUsuario("Falta instalar en la PC: " + ", ".join(falt) + ". Ejecutá Instalar_Dependencias.bat y volvé a abrir Iniciar.bat.")
    import llamados
    return llamados


def reglas():
    with _lock_cfg:
        c = _cfg_leer()
    eq, pac = [], []
    entrada = CARPETA_LLAMADOS / NOMBRES_EXCEL["alquilados"]
    if entrada.exists() and not _faltan(LIBS_LLAMADOS):
        try:
            eq, pac = _ll().nombres_conocidos(str(entrada))
        except Exception:
            pass
    return {"reglas": c, "sugerencias": {"equipos": eq, "pacientes": pac}}


def reglas_cambiar(d: dict):
    lista, accion = d.get("lista"), d.get("accion")
    with _lock_cfg:
        c = _cfg_leer()
        if lista == "abreviaturas":
            equipo = str(d.get("equipo") or "").replace("\n", " ").strip()
            if not equipo or len(equipo) > 300:
                raise ErrorUsuario("Escribí el nombre del equipo.")
            if accion == "guardar":
                ab = d.get("abreviatura")
                if ab is not None:
                    ab = re.sub(r"\s+", " ", str(ab)).strip()
                    if not ab or len(ab) > 80:
                        raise ErrorUsuario("Escribí la abreviatura o marcá que no se incluya.")
                c["abreviaturas"][equipo] = ab
            elif accion == "quitar":
                if c["abreviaturas"].pop(equipo, "__no__") == "__no__":
                    raise ErrorUsuario("Ese equipo ya no estaba en la lista.")
            else:
                raise ErrorUsuario("Pedido inválido.")
        elif lista in LISTAS:
            t = str(d.get("texto") or "").replace("\n", " ").strip()
            if lista in ("obras_sociales", "palabras_excluidas"):
                t = re.sub(r"\s+", " ", t).upper()
            if not t or len(t) > 300:
                raise ErrorUsuario("Escribí un nombre válido.")
            L = c[lista]
            igual = (lambda a, b: _norm(a) == _norm(b)) if lista == "pacientes_forzados" else (lambda a, b: a == b)
            if accion == "agregar":
                if any(igual(x, t) for x in L):
                    raise ErrorUsuario("Ya está en la lista.")
                L.append(t)
            elif accion == "quitar":
                if t not in L:
                    raise ErrorUsuario("Ya no estaba en la lista.")
                L.remove(t)
            else:
                raise ErrorUsuario("Pedido inválido.")
        else:
            raise ErrorUsuario("Pedido inválido.")
        _cfg_guardar(c)
    return reglas()


# ---------------------------------------------------------------- llamados: archivos y proceso
def llamados_subir(tipo, data: bytes):
    if tipo not in NOMBRES_EXCEL:
        raise ErrorUsuario("Tipo de archivo desconocido.")
    if not data.startswith(b"PK"):
        raise ErrorUsuario("El archivo no es un Excel (.xlsx).")
    ll = _ll()
    import openpyxl
    CARPETA_LLAMADOS.mkdir(parents=True, exist_ok=True)
    destino = CARPETA_LLAMADOS / NOMBRES_EXCEL[tipo]
    tmp = CARPETA_LLAMADOS / f"_subiendo_{tipo}.xlsx"
    tmp.write_bytes(data)
    aviso = ""
    try:
        if tipo == "contactos":
            ll.cargar_contactos(str(tmp))
        else:
            ws = openpyxl.load_workbook(str(tmp), read_only=True, data_only=True).active
            enc = [_norm(x) for x in list(next(ws.iter_rows(max_row=1, values_only=True), ()))[:3]] + ["", "", ""]
            if not (enc[0].startswith("COD") and enc[1].startswith("PROD") and enc[2].startswith("UBIC")):
                aviso = "Las primeras columnas no son Código, Producto y Ubicación. Revisá que sea el cubo del depósito ALQUILADOS antes de generar."
    except ValueError as ex:
        tmp.unlink(missing_ok=True)
        raise ErrorUsuario(str(ex))
    except Exception:
        tmp.unlink(missing_ok=True)
        raise ErrorUsuario("No se pudo abrir el Excel. Revisá que sea un archivo .xlsx válido.")
    try:
        if destino.exists():
            shutil.copy2(destino, destino.with_name(destino.stem + ".anterior.xlsx"))
        os.replace(tmp, destino)
    except PermissionError:
        tmp.unlink(missing_ok=True)
        raise _ocupado(destino.name)
    return {"archivo": _info(destino), "aviso": aviso}


def llamados_procesar():
    global _ultimo
    entrada = CARPETA_LLAMADOS / NOMBRES_EXCEL["alquilados"]
    if not entrada.exists():
        raise ErrorUsuario("Primero subí el ALQUILADOS.xlsx del mes (cubo del depósito ALQUILADOS de Calipso).")
    ll = _ll()
    contactos = CARPETA_LLAMADOS / NOMBRES_EXCEL["contactos"]
    salida = CARPETA_LLAMADOS / f"Equipos_Alquilados_{date.today():%Y-%m}.xlsx"
    with _lock_cfg:
        cfg = _cfg_leer()
    with _lock_ll:
        try:
            res = ll.generar(str(entrada), str(contactos) if contactos.exists() else None, str(salida), cfg)
        except PermissionError as ex:
            raise _ocupado(Path(getattr(ex, "filename", "") or salida).name)
        except ValueError as ex:
            raise ErrorUsuario(str(ex))
        except Exception as ex:
            traceback.print_exc()
            raise ErrorUsuario(f"No se pudo generar el informe: {ex}")
    rep, s = res["reporte"], (lambda x: "" if x is None else str(x))
    _ultimo = {
        "archivo": salida.name, "generado": datetime.now().strftime("%d/%m/%Y %H:%M"),
        "pacientes": len(res["pacientes"]),
        "excepciones": {"equipos": res["forzados"][0], "pacientes": res["forzados"][1]},
        "contactos": contactos.exists(),
        "alertasContactos": [{k: s(v) for k, v in a.items()} for a in (res["alertas"] or [])],
        "sinAbreviar": sorted(res["sin_abreviar"]),
        "total": rep["total_equipo"], "baldes": [[s(k), v] for k, v in rep["balde"].most_common()],
        "malFormadas": [[s(c), s(p), s(u)] for c, p, u in rep["ubicacion_mal_formada"]],
        "obrasFuera": sorted([[s(o), n] for o, n in rep["obras_no_principal"].items()]),
        "variantes": [[" — ".join(s(x) for x in par) for par in sorted(v)] for v in rep["variantes_conflictivas"].values()],
        "hayAlertas": bool(res["hay_alertas"]),
        "filas": [[s(x) for x in f] for f in res["filas"]],
    }
    return dict(_ultimo, lista=llamados_lista())


def llamados_ultimo():
    return {"ultimo": _ultimo, "lista": llamados_lista()}


def llamados_lista():
    return _listar(CARPETA_LLAMADOS, "Equipos_Alquilados_*.xlsx", 24)


# ---------------------------------------------------------------- versión y actualizaciones (git)
# ---------- remitos: conjuntos de ítems ----------
def _clave(s):
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"\s+", " ", s).strip().upper()


def _limpio(v, n):
    return re.sub(r"\s+", " ", str(v or "")).strip()[:n]


def _conj_leer():
    if not CONJUNTOS.exists():
        return []
    try:
        d = json.loads(CONJUNTOS.read_text(encoding="utf-8"))
        return [c for c in d.get("conjuntos", []) if isinstance(c, dict) and c.get("id") and isinstance(c.get("items"), list)]
    except Exception:
        os.replace(CONJUNTOS, CONJUNTOS.with_name("conjuntos.danado-" + time.strftime("%Y%m%d-%H%M%S") + ".json"))
        return []


def _conj_escribir(lista):
    CONJUNTOS.parent.mkdir(parents=True, exist_ok=True)
    tmp = CONJUNTOS.with_suffix(".tmp")
    tmp.write_text(json.dumps({"conjuntos": lista}, ensure_ascii=False, indent=1), encoding="utf-8")
    os.replace(tmp, CONJUNTOS)


def _conj_orden(lista):
    return sorted(lista, key=lambda c: _clave(c.get("nombre")))


def conjuntos():
    with _lock_rm:
        return {"conjuntos": _conj_orden(_conj_leer())}


def conjunto_guardar(d: dict):
    nombre = _limpio(d.get("nombre"), 120)
    if not nombre:
        raise ErrorUsuario("Ponele un nombre al conjunto.")
    items = []
    for it in d.get("items") or []:
        if isinstance(it, dict):
            x = {"cant": _limpio(it.get("cant"), 20), "cod": _limpio(it.get("cod"), 60), "nom": _limpio(it.get("nom"), 400)}
            if x["cod"] or x["nom"]:
                items.append(x)
    if not items:
        raise ErrorUsuario("El conjunto no tiene ítems: cargá al menos un código o un nombre.")
    if len(items) > 100:
        raise ErrorUsuario("Un conjunto puede tener hasta 100 ítems.")
    cid = str(d.get("id") or "")
    if cid and not re.fullmatch(r"[A-Za-z0-9_-]{1,40}", cid):
        raise ErrorUsuario("Datos inválidos.")
    with _lock_rm:
        lista = _conj_leer()
        if any(_clave(c.get("nombre")) == _clave(nombre) and c["id"] != cid for c in lista):
            raise ErrorUsuario(f'Ya hay un conjunto que se llama "{nombre}". Usá otro nombre.')
        c = {"id": cid or "c" + uuid.uuid4().hex[:12], "nombre": nombre, "items": items,
             "actualizado": datetime.now().isoformat(timespec="seconds")}
        lista = [x for x in lista if x["id"] != c["id"]] + [c]
        _conj_escribir(lista)
        return {"conjuntos": _conj_orden(lista), "id": c["id"]}


def conjunto_borrar(d: dict):
    cid = str(d.get("id") or "")
    with _lock_rm:
        lista = _conj_leer()
        quedan = [x for x in lista if x["id"] != cid]
        if len(quedan) == len(lista):
            raise ErrorUsuario("Ese conjunto ya no existe: puede que lo hayan borrado desde otro dispositivo.")
        _conj_escribir(quedan)
        return {"conjuntos": _conj_orden(quedan)}


# ---------- catálogo de productos (código → descripción) ----------
def _cod(v):
    """Código tal como se busca: sin espacios a los costados y en mayúsculas (24986.0 → 24986)."""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r"\s+", " ", str(v)).strip().upper()


def _col_cat(fila):
    """Busca en una fila los encabezados de código y de descripción. Devuelve (col_código, col_descripción) o None."""
    cod = des = None
    for i, v in enumerate(fila or ()):
        n = _clave(v)
        if not n:
            continue
        if cod is None and (n.startswith("COD") or n in ("ARTICULO", "ITEM", "SKU", "NRO ARTICULO", "N ARTICULO")):
            cod = i
        elif des is None and ("DESCRIP" in n or n in ("NOMBRE", "DETALLE", "PRODUCTO", "NOMBRE DEL PRODUCTO", "ARTICULO DESCRIPCION")):
            des = i
    return (cod, des) if cod is not None and des is not None else None


def _leer_catalogo(ruta):
    import openpyxl
    try:
        wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    except Exception:
        raise ErrorUsuario("No se pudo abrir el Excel. Revisá que sea un archivo .xlsx válido.")
    try:
        elegido = None
        for ws in wb.worksheets:
            for i, fila in enumerate(ws.iter_rows(max_row=30, values_only=True)):
                c = _col_cat(fila)
                if c:
                    elegido = (ws, i, c, [str(fila[c[0]]).strip(), str(fila[c[1]]).strip()])
                    break
            if elegido:
                break
        if not elegido:
            # sin encabezados: primeras dos columnas con datos de la primera hoja
            ws = wb.worksheets[0]
            for i, fila in enumerate(ws.iter_rows(max_row=30, values_only=True)):
                llenas = [k for k, v in enumerate(fila or ()) if str(v if v is not None else "").strip()]
                if len(llenas) >= 2:
                    elegido = (ws, i - 1, (llenas[0], llenas[1]), None)
                    break
        if not elegido:
            raise ErrorUsuario("No encontré una columna de código y otra de descripción en el Excel.")
        ws, enc, (ic, idd), nombres = elegido
        productos, repetidos = {}, 0
        for k, fila in enumerate(ws.iter_rows(values_only=True)):
            if k <= enc or not fila:
                continue
            cod = _cod(fila[ic] if ic < len(fila) else None)
            des = re.sub(r"\s+", " ", str(fila[idd] if idd < len(fila) and fila[idd] is not None else "")).strip()
            if not cod or not des or len(cod) > 60:
                continue
            if cod in productos:
                repetidos += 1
                continue
            productos[cod] = des[:400]
        if not productos:
            raise ErrorUsuario("El Excel no tiene filas con código y descripción.")
        letra = lambda n: chr(65 + n) if n < 26 else "A" + chr(65 + n - 26)
        return productos, repetidos, nombres or [f"columna {letra(ic)}", f"columna {letra(idd)}"], ws.title
    finally:
        wb.close()


def _cat_leer():
    try:
        return json.loads(CATALOGO.read_text(encoding="utf-8"))
    except Exception:
        return None


def catalogo_marca():
    try:
        return str(CATALOGO.stat().st_mtime_ns)
    except OSError:
        return ""


def catalogo():
    with _lock_cat:
        d = _cat_leer()
    if not d:
        return {"info": None, "productos": {}, "marca": ""}
    return {"info": {k: d.get(k) for k in ("archivo", "fecha", "total", "repetidos", "columnas", "hoja")},
            "productos": d.get("productos") or {}, "marca": catalogo_marca()}


def catalogo_subir(data: bytes, nombre: str):
    if not data.startswith(b"PK"):
        raise ErrorUsuario("El archivo no es un Excel (.xlsx).")
    CATALOGO.parent.mkdir(parents=True, exist_ok=True)
    tmp = CATALOGO.with_name("_subiendo.xlsx")
    tmp.write_bytes(data)
    try:
        productos, repetidos, columnas, hoja = _leer_catalogo(str(tmp))
    finally:
        tmp.unlink(missing_ok=True)
    d = {"archivo": _limpio(nombre, 200) or "catalogo.xlsx", "fecha": datetime.now().isoformat(timespec="seconds"),
         "total": len(productos), "repetidos": repetidos, "columnas": columnas, "hoja": hoja, "productos": productos}
    with _lock_cat:
        if CATALOGO.exists():
            shutil.copy2(CATALOGO, CATALOGO.with_name("productos.anterior.json"))
        t2 = CATALOGO.with_suffix(".tmp")
        t2.write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
        os.replace(t2, CATALOGO)
    return catalogo()


def _git(*args, timeout=60):
    env = dict(os.environ, GIT_TERMINAL_PROMPT="0")
    return subprocess.run(["git", "-C", str(BASE), *args], capture_output=True, text=True, timeout=timeout, env=env,
                          creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))


def version():
    try:
        r = _git("log", "-1", "--format=%h|%cd|%s", "--date=format:%d/%m/%Y %H:%M", timeout=15)
        if r.returncode != 0:
            raise RuntimeError
        h, f, m = r.stdout.strip().split("|", 2)
        return {"git": True, "commit": h, "fecha": f, "mensaje": m}
    except Exception:
        return {"git": False}


def actualizar():
    """Baja la última versión de GitHub. Si hubo cambios, el servidor se reinicia solo (Iniciar.bat lo vuelve a abrir)."""
    if not (BASE / ".git").exists():
        raise ErrorUsuario("Esta instalación no está conectada a GitHub. Instalala con Instalar_XIPAP.bat para recibir actualizaciones.")
    try:
        r = _git("fetch", "--quiet", "origin", timeout=90)
        if r.returncode != 0:
            raise ErrorUsuario("No se pudo consultar GitHub. Revisá la conexión a internet de la PC.")
        ahora, nueva = _git("rev-parse", "HEAD").stdout.strip(), _git("rev-parse", "@{u}").stdout.strip()
        if not nueva or ahora == nueva:
            return {"hay": False, "version": version()}
        cambios = [l for l in _git("log", "--format=%s", "HEAD..@{u}").stdout.splitlines() if l.strip()]
        r = _git("pull", "--ff-only", "--quiet", timeout=120)
        if r.returncode != 0:
            raise ErrorUsuario("No se pudo actualizar: hay archivos de la app modificados a mano en la PC. " + (r.stderr.strip()[:300] or ""))
    except subprocess.TimeoutExpired:
        raise ErrorUsuario("GitHub tardó demasiado en responder. Probá de nuevo en un rato.")
    except FileNotFoundError:
        raise ErrorUsuario("Git no está instalado en esta PC.")
    threading.Timer(1.5, lambda: os._exit(3)).start()  # código 3 = Iniciar.bat vuelve a abrir el servidor
    return {"hay": True, "cambios": cambios, "reinicio": True}
