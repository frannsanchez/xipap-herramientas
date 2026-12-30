"""Lo que la página le pide a la PC para Informe técnico, Llamados preventivos, los conjuntos y la cartera de clientes de Remitos, y los productos.

Todo queda dentro de la app: la lógica en app/, la plantilla en
app/plantillas y lo que se genera en datos/.
"""
import io, json, os, re, shutil, subprocess, sys, threading, time, traceback, unicodedata, uuid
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
CATALOGO = DATOS / "catalogo" / "productos.json"  # productos (código → nombre), se editan en Configuración › Productos
CLIENTES = DATOS / "remitos" / "clientes.json"  # cartera de clientes de Remitos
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
    carpeta = {"informe": CARPETA_INFORMES, "mantenimiento": CARPETA_MANT}.get(cual, CARPETA_LLAMADOS)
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


CARPETA_MANT = DATOS / "Mantenimiento preventivo"
CFG_MANT = CARPETA_MANT / "configuracion.json"
ARCH_MANT = {"planilla": "Planilla de mantenimientos.xlsx", "ubicaciones": "Reporte de ubicaciones.xlsx"}
_lock_mant = threading.Lock()
_mant = None  # último análisis generado (para volver a escribir el Excel con lo que hay en A-3)


def ruta_archivo(cual, nombre):
    """Solo entrega archivos generados por la app (nunca otra ruta)."""
    nombre = str(nombre or "")
    if not nombre or Path(nombre).name != nombre or nombre.startswith("."):
        raise ErrorUsuario("Archivo inválido.")
    if cual == "informe":
        p, ok = CARPETA_INFORMES / nombre, nombre.lower().endswith(".pdf")
    elif cual == "mantenimiento":
        p, ok = CARPETA_MANT / nombre, re.fullmatch(r"Analisis mantenimiento .+\.xlsx", nombre) is not None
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
def _borrar(p):
    try:
        p.unlink(missing_ok=True)
    except OSError:
        pass


def llamados_subir(tipo, data: bytes):
    if tipo not in NOMBRES_EXCEL:
        raise ErrorUsuario("Tipo de archivo desconocido.")
    if not data.startswith(b"PK"):
        raise ErrorUsuario("El archivo no es un Excel (.xlsx).")
    ll = _ll()
    import openpyxl
    CARPETA_LLAMADOS.mkdir(parents=True, exist_ok=True)
    for viejo in CARPETA_LLAMADOS.glob("_subiendo_*.xlsx"):  # restos de intentos anteriores
        _borrar(viejo)
    destino = CARPETA_LLAMADOS / NOMBRES_EXCEL[tipo]
    tmp = CARPETA_LLAMADOS / f"_subiendo_{tipo}_{uuid.uuid4().hex[:8]}.xlsx"
    aviso = ""
    try:
        if tipo == "contactos":
            tmp.write_bytes(data)
            ll.cargar_contactos(str(tmp))
        else:
            # El encabezado se lee de la memoria y el libro se cierra: en Windows un archivo abierto no se puede mover.
            wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
            try:
                fila = next(wb.active.iter_rows(max_row=1, values_only=True), ())
            finally:
                wb.close()
            enc = [_norm(x) for x in list(fila)[:3]] + ["", "", ""]
            if not (enc[0].startswith("COD") and enc[1].startswith("PROD") and enc[2].startswith("UBIC")):
                aviso = "Las primeras columnas no son Código, Producto y Ubicación. Revisá que sea el cubo del depósito ALQUILADOS antes de generar."
            tmp.write_bytes(data)
    except ValueError as ex:
        _borrar(tmp)
        raise ErrorUsuario(str(ex))
    except Exception:
        _borrar(tmp)
        raise ErrorUsuario("No se pudo abrir el Excel. Revisá que sea un archivo .xlsx válido.")
    try:
        if destino.exists():
            shutil.copy2(destino, destino.with_name(destino.stem + ".anterior.xlsx"))
        os.replace(tmp, destino)
    except PermissionError:
        _borrar(tmp)
        raise _ocupado(destino.name)
    return {"archivo": _info(destino), "aviso": aviso}


# ---------- llamados: informes guardados para comparar mes a mes ----------
HISTORIAL = CARPETA_LLAMADOS / "Historial"
MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre",
         "noviembre", "diciembre"]
_lock_hist = threading.Lock()


def _mes_actual():
    return f"{date.today():%Y-%m}"


def _mes_previo(mes):
    a, m = map(int, mes.split("-"))
    return f"{a - 1}-12" if m == 1 else f"{a}-{m - 1:02d}"


def _mes_nombre(mes):
    a, m = mes.split("-")
    return f"{MESES[int(m) - 1]} {a}"


def _hist_leer(mes):
    try:
        d = json.loads((HISTORIAL / f"{mes}.json").read_text(encoding="utf-8"))
        return d if isinstance(d.get("pacientes"), list) else None
    except (OSError, ValueError):
        return None


def _hist_resumen(d):
    return None if not d else {"mes": d["mes"], "nombre": _mes_nombre(d["mes"]), "origen": d.get("origen", ""),
                               "archivo": d.get("archivo", ""), "guardado": d.get("guardado", ""),
                               "pacientes": len(d["pacientes"])}


def _hist_meses():
    if not HISTORIAL.exists():
        return []
    return sorted((p.stem for p in HISTORIAL.glob("*.json") if re.fullmatch(r"\d{4}-\d{2}", p.stem)), reverse=True)


def _hist_base(mes):
    """El informe guardado más reciente de un mes anterior a `mes`."""
    for m in _hist_meses():
        if m < mes:
            d = _hist_leer(m)
            if d:
                return d
    return None


def _hist_guardar(mes, pacientes, origen, archivo):
    HISTORIAL.mkdir(parents=True, exist_ok=True)
    destino = HISTORIAL / f"{mes}.json"
    if destino.exists():
        shutil.copy2(destino, destino.with_name(f"{mes}.anterior.json"))
    tmp = destino.with_suffix(".tmp")
    tmp.write_text(json.dumps({"mes": mes, "origen": origen, "archivo": archivo,
                               "guardado": datetime.now().strftime("%d/%m/%Y %H:%M"),
                               "pacientes": [[str(x or "") for x in (list(f) + ["", "", ""])[:3]] for f in pacientes]},
                              ensure_ascii=False, indent=1), encoding="utf-8")
    os.replace(tmp, destino)


def _guardado(mes, filas):
    """Si el informe de `mes` ya está guardado con estos mismos pacientes: si · distinto · no."""
    d = _hist_leer(mes) if mes else None
    if not d:
        return "no"
    ll = _ll()
    claves = lambda L: {k for k in (ll.clave_paciente(x) for x in L) if k}
    return "si" if claves(f[1] for f in d["pacientes"] if len(f) > 1) == claves(f[1] for f in filas) else "distinto"


def llamados_historial():
    mes = _mes_actual()
    return {"actual": mes, "base": _hist_resumen(_hist_base(mes)), "previo": _mes_previo(mes),
            "previoNombre": _mes_nombre(_mes_previo(mes))}


def llamados_guardar(d):
    """Guarda los pacientes del informe generado del mes para compararlos con el informe del mes siguiente."""
    nombre = str(d.get("archivo") or "")
    m = re.fullmatch(r"Equipos_Alquilados_(\d{4}-\d{2})\.xlsx", nombre)
    p = CARPETA_LLAMADOS / nombre
    if not m or not p.exists():
        raise ErrorUsuario("No se encontró el informe generado. Volvé a generarlo.")
    try:
        pacientes = _ll().leer_informe(p.read_bytes())
    except PermissionError:
        raise _ocupado(nombre)
    except ValueError as ex:
        raise ErrorUsuario(str(ex))
    with _lock_hist:
        _hist_guardar(m.group(1), pacientes, "app", nombre)
    if _ultimo and _ultimo.get("archivo") == nombre:
        _ultimo["guardado"] = _guardado(_ultimo.get("mes"), _ultimo["filas"])
    return {"guardado": "si", "mes": m.group(1), "nombre": _mes_nombre(m.group(1)), "pacientes": len(pacientes),
            "historial": llamados_historial()}


def llamados_anterior(data: bytes, nombre: str, confirmar: bool):
    """Carga a mano el informe del mes anterior (Excel) cuando no se guardó desde la app."""
    if not data.startswith(b"PK"):
        raise ErrorUsuario("El archivo no es un Excel (.xlsx).")
    try:
        pacientes = _ll().leer_informe(data)
    except ValueError as ex:
        raise ErrorUsuario(str(ex))
    except Exception:
        raise ErrorUsuario("No se pudo abrir el Excel. Revisá que sea un archivo .xlsx válido.")
    actual = _mes_actual()
    m = re.search(r"(20\d\d)[-_ .](0[1-9]|1[0-2])", nombre or "")
    mes = f"{m.group(1)}-{m.group(2)}" if m and f"{m.group(1)}-{m.group(2)}" < actual else _mes_previo(actual)
    with _lock_hist:
        previo = _hist_leer(mes)
        if previo and not confirmar:
            return {"confirmar": True, "mes": mes, "nombre": _mes_nombre(mes), "pacientes": len(pacientes),
                    "existente": _hist_resumen(previo)}
        _hist_guardar(mes, pacientes, "excel", Path(nombre or "").name[:120])
    return {"mes": mes, "nombre": _mes_nombre(mes), "pacientes": len(pacientes), "historial": llamados_historial()}


def llamados_procesar():
    global _ultimo
    entrada = CARPETA_LLAMADOS / NOMBRES_EXCEL["alquilados"]
    if not entrada.exists():
        raise ErrorUsuario("Primero subí el ALQUILADOS.xlsx del mes (cubo del depósito ALQUILADOS de Calipso).")
    ll = _ll()
    contactos = CARPETA_LLAMADOS / NOMBRES_EXCEL["contactos"]
    mes = _mes_actual()
    salida = CARPETA_LLAMADOS / f"Equipos_Alquilados_{mes}.xlsx"
    base = _hist_base(mes)
    with _lock_cfg:
        cfg = _cfg_leer()
    with _lock_ll:
        try:
            res = ll.generar(str(entrada), str(contactos) if contactos.exists() else None, str(salida), cfg,
                             anterior=base["pacientes"] if base else None,
                             hoja=MESES[int(mes[5:]) - 1].upper())
        except PermissionError as ex:
            raise _ocupado(Path(getattr(ex, "filename", "") or salida).name)
        except ValueError as ex:
            raise ErrorUsuario(str(ex))
        except Exception as ex:
            traceback.print_exc()
            raise ErrorUsuario(f"No se pudo generar el informe: {ex}")
    rep, s = res["reporte"], (lambda x: "" if x is None else str(x))
    comp = res["comparacion"]
    _ultimo = {
        "archivo": salida.name, "generado": datetime.now().strftime("%d/%m/%Y %H:%M"),
        "mes": mes, "mesNombre": _mes_nombre(mes),
        "comparacion": {"mes": base["mes"], "nombre": _mes_nombre(base["mes"]), "nuevos": len(comp["nuevos"]),
                        "existentes": comp["existentes"],
                        "parecidos": [[s(o), s(p), s(a)] for o, p, a in comp["parecidos"]],
                        "bajas": [[s(x) for x in b] for b in comp["bajas"]],
                        "sinEquipos": any(len(f) < 3 for f in base["pacientes"])} if comp else None,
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
        "filas": [[s(x) for x in f] + ([comp["controles"][i]] if comp else []) for i, f in enumerate(res["filas"])],
    }
    _ultimo["guardado"] = _guardado(mes, _ultimo["filas"])
    return dict(_ultimo, lista=llamados_lista(), historial=llamados_historial())


def llamados_ultimo():
    if _ultimo:
        _ultimo["guardado"] = _guardado(_ultimo.get("mes"), _ultimo["filas"])
    return {"ultimo": _ultimo, "lista": llamados_lista(), "historial": llamados_historial()}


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


# ---------- productos (código → nombre): lista interna; el Excel solo sirve para importar varios juntos ----------
def _cod(v):
    """Código tal como se guarda y se busca: sin espacios a los costados y en mayúsculas (24986.0 → 24986)."""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r"\s+", " ", str(v)).strip().upper()[:60]


def _nom(v):
    return re.sub(r"\s+", " ", str(v if v is not None else "")).strip()[:400]


def _es_encabezado(cod, nom):
    a, b = _clave(cod), _clave(nom)
    return a.startswith("COD") or a in ("ARTICULO", "ITEM", "SKU") or b.startswith(("NOMBRE", "DESCRIP", "PRODUCTO", "DETALLE"))


def catalogo_leer_excel(data: bytes, nombre: str):
    """Lee un Excel de dos columnas (código y nombre) y devuelve las filas, sin guardar nada."""
    if not data.startswith(b"PK"):
        raise ErrorUsuario("El archivo no es un Excel (.xlsx).")
    import io
    import openpyxl
    try:
        wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    except Exception:
        raise ErrorUsuario("No se pudo abrir el Excel. Revisá que sea un archivo .xlsx válido.")
    try:
        ws = wb.worksheets[0]
        cols, items, vistos, repetidos, primera = None, [], set(), 0, True
        for fila in ws.iter_rows(values_only=True):
            fila = fila or ()
            if cols is None:  # las dos primeras columnas con datos
                llenas = [k for k, v in enumerate(fila) if str(v if v is not None else "").strip()]
                if len(llenas) < 2:
                    continue
                cols = (llenas[0], llenas[1])
            cod = _cod(fila[cols[0]] if cols[0] < len(fila) else None)
            nom = _nom(fila[cols[1]] if cols[1] < len(fila) else None)
            if primera:
                primera = False
                if _es_encabezado(cod, nom):
                    continue
            if not cod or not nom:
                continue
            if cod in vistos:
                repetidos += 1
                continue
            vistos.add(cod)
            items.append([cod, nom])
        if not items:
            raise ErrorUsuario("No encontré filas con código y nombre. La planilla tiene que tener el código en una columna y el nombre en la siguiente.")
        return {"archivo": _limpio(nombre, 200), "items": items, "repetidos": repetidos}
    finally:
        wb.close()


def _cat_mapa():
    try:
        d = json.loads(CATALOGO.read_text(encoding="utf-8"))
        return d.get("productos") or {}, d.get("actualizado") or d.get("fecha") or ""
    except FileNotFoundError:
        return {}, ""
    except Exception:
        os.replace(CATALOGO, CATALOGO.with_name("productos.danado-" + time.strftime("%Y%m%d-%H%M%S") + ".json"))
        return {}, ""


def _cat_escribir(mapa):
    CATALOGO.parent.mkdir(parents=True, exist_ok=True)
    if CATALOGO.exists():
        shutil.copy2(CATALOGO, CATALOGO.with_name("productos.anterior.json"))
    t = CATALOGO.with_suffix(".tmp")
    orden = dict(sorted(mapa.items()))
    t.write_text(json.dumps({"actualizado": datetime.now().isoformat(timespec="seconds"), "productos": orden}, ensure_ascii=False, indent=0), encoding="utf-8")
    os.replace(t, CATALOGO)


def catalogo_marca():
    try:
        return str(CATALOGO.stat().st_mtime_ns)
    except OSError:
        return ""


def catalogo():
    with _lock_cat:
        mapa, act = _cat_mapa()
        return {"productos": mapa, "info": {"total": len(mapa), "actualizado": act}, "marca": catalogo_marca()}


def catalogo_agregar(d: dict):
    """Suma productos (importación): agrega los códigos nuevos y actualiza el nombre de los que ya estaban."""
    items = d.get("items") or []
    if not isinstance(items, list) or len(items) > 50000:
        raise ErrorUsuario("Datos inválidos.")
    with _lock_cat:
        mapa, _ = _cat_mapa()
        nuevos = actualizados = iguales = 0
        for it in items:
            if not isinstance(it, (list, tuple)) or len(it) < 2:
                continue
            cod, nom = _cod(it[0]), _nom(it[1])
            if not cod or not nom:
                continue
            if cod not in mapa:
                nuevos += 1
            elif mapa[cod] != nom:
                actualizados += 1
            else:
                iguales += 1
                continue
            mapa[cod] = nom
        if nuevos or actualizados:
            _cat_escribir(mapa)
    r = catalogo()
    r["resumen"] = {"nuevos": nuevos, "actualizados": actualizados, "iguales": iguales}
    return r


def catalogo_producto(d: dict):
    """Alta o edición de un producto. 'antes' es el código que tenía (para cambiarlo)."""
    cod, nom, antes = _cod(d.get("cod")), _nom(d.get("nom")), _cod(d.get("antes"))
    if not cod:
        raise ErrorUsuario("Falta el código.")
    if not nom:
        raise ErrorUsuario("Falta el nombre.")
    with _lock_cat:
        mapa, _ = _cat_mapa()
        if cod != antes and cod in mapa:
            raise ErrorUsuario(f"Ya hay un producto con el código {cod}: {mapa[cod]}.")
        if antes and antes != cod:
            mapa.pop(antes, None)
        mapa[cod] = nom
        _cat_escribir(mapa)
    return catalogo()


def catalogo_borrar(d: dict):
    cods = [_cod(c) for c in (d.get("cods") or []) if _cod(c)]
    with _lock_cat:
        mapa, _ = _cat_mapa()
        n = sum(1 for c in cods if mapa.pop(c, None) is not None)
        if not n:
            raise ErrorUsuario("Ese producto ya no existe: puede que lo hayan borrado desde otro dispositivo.")
        _cat_escribir(mapa)
    return catalogo()


# ---------- remitos: cartera de clientes ----------
def _cli_leer():
    if not CLIENTES.exists():
        return []
    try:
        d = json.loads(CLIENTES.read_text(encoding="utf-8"))
        return [c for c in d.get("clientes", []) if isinstance(c, dict) and c.get("id") and c.get("nombre")]
    except Exception:
        os.replace(CLIENTES, CLIENTES.with_name("clientes.danado-" + time.strftime("%Y%m%d-%H%M%S") + ".json"))
        return []


def _cli_escribir(lista):
    CLIENTES.parent.mkdir(parents=True, exist_ok=True)
    tmp = CLIENTES.with_suffix(".tmp")
    tmp.write_text(json.dumps({"clientes": lista}, ensure_ascii=False, indent=1), encoding="utf-8")
    os.replace(tmp, CLIENTES)


def clientes():
    with _lock_rm:
        return {"clientes": sorted(_cli_leer(), key=lambda c: _clave(c.get("nombre")))}


def cliente_guardar(d: dict):
    c = {"nombre": _limpio(d.get("nombre"), 200), "domicilio": _limpio(d.get("domicilio"), 200),
         "localidad": _limpio(d.get("localidad"), 120), "iva": _limpio(d.get("iva"), 80), "cuit": _limpio(d.get("cuit"), 40)}
    if not c["nombre"]:
        raise ErrorUsuario("Falta el nombre del cliente (Señor/es).")
    cid = str(d.get("id") or "")
    if cid and not re.fullmatch(r"[A-Za-z0-9_-]{1,40}", cid):
        raise ErrorUsuario("Datos inválidos.")
    with _lock_rm:
        lista = _cli_leer()
        if any(_clave(x.get("nombre")) == _clave(c["nombre"]) and x["id"] != cid for x in lista):
            raise ErrorUsuario(f'Ya hay un cliente que se llama "{c["nombre"]}". Usá otro nombre o editá ese.')
        c["id"] = cid or "k" + uuid.uuid4().hex[:12]
        c["actualizado"] = datetime.now().isoformat(timespec="seconds")
        lista = [x for x in lista if x["id"] != c["id"]] + [c]
        _cli_escribir(lista)
        return {"clientes": sorted(lista, key=lambda x: _clave(x.get("nombre"))), "id": c["id"]}


def cliente_borrar(d: dict):
    cid = str(d.get("id") or "")
    with _lock_rm:
        lista = _cli_leer()
        quedan = [x for x in lista if x["id"] != cid]
        if len(quedan) == len(lista):
            raise ErrorUsuario("Ese cliente ya no existe: puede que lo hayan borrado desde otro dispositivo.")
        _cli_escribir(quedan)
        return {"clientes": sorted(quedan, key=lambda x: _clave(x.get("nombre")))}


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


# ---------------------------------------------------------------- mantenimiento preventivo
def _mt():
    import mantenimiento
    return mantenimiento


def _mt_cfg():
    try:
        c = json.loads(CFG_MANT.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        c = {}
    return {"ruta": str(c.get("ruta") or ""), "marcas": [str(x) for x in c.get("marcas") or []],
            "aceptadas": dict(c.get("aceptadas") or {})}


def _mt_cfg_escribir(c):
    CARPETA_MANT.mkdir(parents=True, exist_ok=True)
    tmp = CFG_MANT.with_suffix(".tmp")
    tmp.write_text(json.dumps(c, ensure_ascii=False, indent=1), encoding="utf-8")
    os.replace(tmp, CFG_MANT)


def _mt_info(p):
    try:
        st = p.stat()
    except OSError:
        return None
    return {"nombre": p.name, "modificado": datetime.fromtimestamp(st.st_mtime).strftime("%d/%m/%Y %H:%M"), "ts": int(st.st_mtime * 1000)}


def _mt_leer(p, que):
    try:
        return p.read_bytes()
    except FileNotFoundError:
        raise ErrorUsuario(f"No se encuentra {que} en «{p}». Si está en OneDrive, revisá que la carpeta esté sincronizada en la PC.")
    except PermissionError:
        raise ErrorUsuario(f"No se pudo leer {que}: Windows no deja abrirla. Probá de nuevo en unos segundos.")
    except OSError as ex:
        raise ErrorUsuario(f"No se pudo leer {que} ({ex}).")


def _mt_planilla():
    c = _mt_cfg()
    return (Path(c["ruta"]), "onedrive") if c["ruta"] else (CARPETA_MANT / ARCH_MANT["planilla"], "archivo")


def mantenimiento_estado():
    c, (p, origen) = _mt_cfg(), _mt_planilla()
    info = _mt_info(p)
    pl = dict(info, origen=origen, ruta=str(p) if origen == "onedrive" else "") if info else (
        {"origen": origen, "ruta": str(p), "falta": True} if origen == "onedrive" else None)
    return {"planilla": pl, "ubicaciones": _mt_info(CARPETA_MANT / ARCH_MANT["ubicaciones"]),
            "fecha": _mt().fecha_sugerida().isoformat(), "marcas": c["marcas"],
            "aceptadas": [dict(v, sn=k) for k, v in sorted(c["aceptadas"].items())], "ultimo": _mant}


def mantenimiento_subir(tipo, data: bytes, nombre=""):
    if tipo not in ARCH_MANT:
        raise ErrorUsuario("Tipo de archivo desconocido.")
    if not data.startswith(b"PK"):
        raise ErrorUsuario("El archivo no es un Excel (.xlsx).")
    m = _mt()
    try:
        (m.leer_planilla if tipo == "planilla" else m.leer_ubicaciones)(data)
    except ValueError as ex:
        raise ErrorUsuario(str(ex))
    CARPETA_MANT.mkdir(parents=True, exist_ok=True)
    destino = CARPETA_MANT / ARCH_MANT[tipo]
    tmp = CARPETA_MANT / f"_subiendo_{uuid.uuid4().hex[:8]}.xlsx"
    tmp.write_bytes(data)
    try:
        os.replace(tmp, destino)
    except PermissionError:
        try:
            tmp.unlink()
        except OSError:
            pass
        raise _ocupado(destino.name)
    if tipo == "planilla":
        with _lock_mant:
            c = _mt_cfg()
            if c["ruta"]:
                c["ruta"] = ""  # el archivo subido reemplaza al de OneDrive
                _mt_cfg_escribir(c)
    return mantenimiento_estado()


def mantenimiento_ruta(d):
    """Lee la planilla directo de la carpeta de OneDrive sincronizada en la PC (siempre la versión más nueva)."""
    ruta = str(d.get("ruta") or "").strip().strip('"').strip()
    if ruta:
        p = Path(ruta)
        if p.suffix.lower() not in (".xlsx", ".xlsm"):
            raise ErrorUsuario("Tiene que ser la ruta completa de un archivo de Excel (.xlsx), por ejemplo C:\\Users\\…\\OneDrive - XIPAP\\Mantenimientos.xlsx.")
        try:
            _mt().leer_planilla(_mt_leer(p, "la planilla"))
        except ValueError as ex:
            raise ErrorUsuario(str(ex))
    with _lock_mant:
        c = _mt_cfg()
        c["ruta"] = ruta
        _mt_cfg_escribir(c)
    return mantenimiento_estado()


def mantenimiento_aceptar(d):
    """Una serie que está en la planilla y no en el sistema, y es correcto (por ejemplo, un equipo de terceros)."""
    sn = str(d.get("sn") or "").strip()
    if not sn:
        raise ErrorUsuario("Falta la serie.")
    with _lock_mant:
        c = _mt_cfg()
        if d.get("quitar"):
            c["aceptadas"].pop(sn, None)
        else:
            c["aceptadas"][sn] = {"ub": str(d.get("ub") or "")[:200], "fecha": datetime.now().strftime("%d/%m/%Y")}
        _mt_cfg_escribir(c)
    return mantenimiento_estado()


def mantenimiento_marca(d):
    """Suma (o quita) una marca de la columna Analisis que excluye el equipo del análisis."""
    marca = re.sub(r"\s+", " ", str(d.get("marca") or "")).strip()[:60]
    if not marca:
        raise ErrorUsuario("Falta la marca.")
    with _lock_mant:
        c = _mt_cfg()
        c["marcas"] = [x for x in c["marcas"] if x.upper() != marca.upper()] + ([] if d.get("quitar") else [marca])
        _mt_cfg_escribir(c)
    return mantenimiento_estado()


def mantenimiento_analizar(d):
    global _mant
    m = _mt()
    try:
        fecha = date.fromisoformat(str(d.get("fecha") or ""))
    except ValueError:
        raise ErrorUsuario("Elegí la fecha de análisis.")
    p, _ = _mt_planilla()
    pu = CARPETA_MANT / ARCH_MANT["ubicaciones"]
    if not p.exists() and _mt_cfg()["ruta"] == "":
        raise ErrorUsuario("Falta la planilla de mantenimientos.")
    if not pu.exists():
        raise ErrorUsuario("Falta el reporte de ubicaciones de Calipso.")
    c = _mt_cfg()
    try:
        equipos = m.leer_planilla(_mt_leer(p, "la planilla"))
        sistema = m.leer_ubicaciones(_mt_leer(pu, "el reporte de ubicaciones"))
    except ValueError as ex:
        raise ErrorUsuario(str(ex))
    errores, avisos = m.validar(equipos, sistema, c["marcas"], c["aceptadas"].keys())
    resumen = {"equipos": len(equipos), "series": len(sistema), "planilla": _mt_info(p)}
    if errores:
        return {"ok": False, "errores": errores, "avisos": avisos, "resumen": resumen}
    res, errores, av2 = m.analizar(equipos, fecha, c["marcas"])
    avisos += av2
    if errores:
        return {"ok": False, "errores": errores, "avisos": avisos, "resumen": resumen}
    CARPETA_MANT.mkdir(parents=True, exist_ok=True)
    nombre = f"Analisis mantenimiento {res['mes']}.xlsx"
    try:
        m.escribir_excel(res, CARPETA_MANT / nombre)
    except PermissionError:
        raise _ocupado(nombre)
    _mant = dict(res, ok=True, archivo=nombre, avisos=avisos, resumen=resumen,
                 generado=datetime.now().strftime("%d/%m/%Y %H:%M"))
    return _mant


def mantenimiento_excel(d):
    """Vuelve a escribir el Excel del último análisis con las cantidades actuales de A-3."""
    if not _mant:
        raise ErrorUsuario("Primero generá el análisis.")
    act = {}
    for k, v in (d.get("actuales") or {}).items():
        try:
            act[str(k)] = int(v) if str(v).strip() != "" else None
        except (TypeError, ValueError):
            pass
    try:
        _mt().escribir_excel(_mant, CARPETA_MANT / _mant["archivo"], act)
    except PermissionError:
        raise _ocupado(_mant["archivo"])
    _mant["actuales"] = act
    return {"archivo": _mant["archivo"]}

