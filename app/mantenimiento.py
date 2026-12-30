"""Servicio técnico › Mantenimiento preventivo.

Reemplaza el trabajo a mano sobre la planilla de mantenimientos (R-IO-06-01):
  1. Lee las tablas de equipos de la planilla (CPAP, BIPAP, RESPIRADORES, ANESTESIA, MONITOR y los CPAP vendidos).
  2. Valida serie por serie contra el reporte de ubicaciones de Calipso (número de serie y ubicación). Si hay
     errores no se genera el análisis: hay que corregir la planilla y volver a validar.
  3. Con la fecha de análisis elegida, arma el análisis: equipos alquilados a los que les toca el cambio de filtro
     (6 meses) o de trampa de agua (3 meses), insumos necesarios, equipos vendidos, equipos en XIPAP con la fecha
     vencida y mesas de anestesia con el mantenimiento anual o de batería por vencer.
  4. Escribe el Excel con el formato de la hoja ANALISIS de la planilla.
"""
import io
import re
import unicodedata
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Color, Font, PatternFill, Side
from openpyxl.utils import range_boundaries
from openpyxl.worksheet.table import Table, TableStyleInfo

MARCAS_BASE = ["NO COMPRA", "NO CONTACTO", "VENDIDO", "ROBADO", "BAJA", "DESARMADO", "FALLECIO", "PARADERO DESCONOCIDO"]
INSUMOS = [  # equipo → referencia del insumo (uno por equipo), en el orden de la hoja ANALISIS
    ("AIR10", "36852-1"), ("STE150", "24934"), ("AST150", "27939"), ("D-FEND", "876446-HEL"), ("MINI D-FEND", "8002174"),
]
MESES = ["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE",
         "NOVIEMBRE", "DICIEMBRE"]
TEMA_EXCEL = Path(__file__).with_name("tema_excel.xml")


# ---------------------------------------------------------------- normalización
def norm(s) -> str:
    s = unicodedata.normalize("NFKD", str(s if s is not None else "")).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", s).strip().upper()


def norm_sn(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r"\s+", "", str(v)).upper()


def texto(v) -> str:
    return re.sub(r"\s+", " ", str(v if v is not None else "")).strip()


def notas(ub) -> list:
    return [texto(x) for x in re.findall(r"\(([^)]*)\)", str(ub or ""))]


def ub_base(ub) -> str:
    """Ubicación comparable: sin aclaraciones entre paréntesis, mayúsculas, acentos, espacios ni puntos."""
    return re.sub(r"[\s.]", "", norm(re.sub(r"\([^)]*\)", " ", str(ub or ""))))


def es_xipap(ub) -> bool:
    return ub_base(ub).startswith("XIPAP")


def es_xipap_baja(ub) -> bool:
    return es_xipap(ub) and "BAJA" in norm(ub)


def mes_nombre(d: date) -> str:
    return f"{MESES[d.month - 1]} {d.year}"


def fecha_sugerida(hoy: date = None) -> date:
    """Último día del mes siguiente: el análisis se hace a fin de mes para coordinar las visitas del mes que viene."""
    hoy = hoy or date.today()
    a, m = (hoy.year + 1, 1) if hoy.month == 12 else (hoy.year, hoy.month + 1)
    sig = date(a + 1, 1, 1) if m == 12 else date(a, m + 1, 1)
    return sig - timedelta(days=1)


def _fecha(v):
    if isinstance(v, datetime):
        v = v.date()
    elif isinstance(v, (int, float)) and not isinstance(v, bool) and 20000 < v < 80000:
        v = (datetime(1899, 12, 30) + timedelta(days=float(v))).date()
    return v if isinstance(v, date) and v.year >= 2000 else None


def etiqueta(modelo):
    """Nombre corto del equipo para el análisis (en monitores, el tipo de trampa de agua)."""
    m = norm(modelo)
    if re.search(r"AIRSENSE ?10", m):
        return "AIR10"
    if re.search(r"STELLAR ?150", m):
        return "STE150"
    if re.search(r"ASTRAL ?150", m):
        return "AST150"
    if re.search(r"\bB[234]0\b", m):
        return "MINI D-FEND"
    if "CARDIOCAP" in m:
        return "D-FEND"
    return None


def nombre_corto(modelo):
    e = etiqueta(modelo)
    if e:
        return e
    m = norm(modelo)
    x = re.search(r"\b(9100C(?: NXT)?)\b", m)
    if x:
        return x.group(1)
    x = re.search(r"\bMOD(?:ELO|\.)?\s+(.+)$", m)
    return " ".join((x.group(1) if x else m).split()[:2]) or "EQUIPO"


# ---------------------------------------------------------------- lectura de la planilla
def _grupos(ws, fila_titulos, c1, c2):
    """Títulos de la fila de arriba del encabezado ("Filtro (6 meses)", …): columna inicial → título."""
    out = {}
    for c in range(c1, c2 + 1):
        v = ws.cell(row=fila_titulos, column=c).value if fila_titulos >= 1 else None
        if v is not None and str(v).strip():
            out[c] = norm(v)
    return out


def leer_planilla(data: bytes):
    """Equipos de todas las tablas de la planilla. Cada equipo: dict con hoja, fila, serie, modelo, ubicación,
    marca (texto puesto a mano en la columna Analisis), si es vendido y sus mantenimientos [(nombre, próxima fecha)]."""
    try:
        wf = openpyxl.load_workbook(io.BytesIO(data))
        wv = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    except Exception:
        raise ValueError("No se pudo abrir la planilla de mantenimientos. Revisá que sea un archivo .xlsx válido.")
    equipos = []
    for ws in wf.worksheets:
        vs = wv[ws.title]
        for t in ws.tables.values():
            c1, r1, c2, r2 = range_boundaries(t.ref)
            enc = [norm(ws.cell(row=r1, column=c).value) for c in range(c1, c2 + 1)]
            col = lambda pred: next((c1 + i for i, h in enumerate(enc) if pred(h)), None)
            c_sn = col(lambda h: "SERIE" in h)
            c_mod = col(lambda h: h.startswith("MODELO"))
            c_ub = col(lambda h: h.startswith("UBICACION") or h.startswith("PACIENTE"))
            c_an = col(lambda h: h.startswith("ANALISIS"))
            if None in (c_sn, c_mod, c_ub, c_an):
                continue  # no es una tabla de equipos (UBICACIONES, ANALISIS, …)
            vendido = enc[c_ub - c1].startswith("PACIENTE")
            anestesia = "ANESTESIA" in norm(ws.title) or "ANESTESIA" in norm(t.displayName)
            grupos = _grupos(ws, r1 - 1, c1, c2)
            mants = []  # (nombre, columna de la última fecha, columna de la próxima)
            for c, tit in sorted(grupos.items()):
                if anestesia:
                    if "MANTENIMIENTO" in tit and "BATERIA" in tit:
                        mants.append(("BATERÍA (2 AÑOS)", c, c + 1))
                    elif "MANTENIMIENTO" in tit:
                        mants.append(("ANUAL", c, c + 1))
                elif tit.startswith("FILTRO") or "TRAMPA" in tit:
                    mants.append(("FILTRO" if tit.startswith("FILTRO") else "TRAMPA DE AGUA", c, c + 1))
                    break
            if not mants and not anestesia:
                cp = col(lambda h: h.startswith("PROX"))
                if cp:
                    mants.append(("FILTRO", cp - 1, cp))
            for r in range(r1 + 1, r2 + 1):
                sn_v = vs.cell(row=r, column=c_sn).value
                sn = norm_sn(sn_v)
                if not sn:
                    continue
                an = ws.cell(row=r, column=c_an).value
                marca = None
                if isinstance(an, str) and not an.startswith("=") and norm(an) not in ("", "OK", "CAMBIO", "-"):
                    marca = texto(an)
                m_out = []
                for nombre, cu, cp in mants:
                    crudo = vs.cell(row=r, column=cp).value
                    prox = _fecha(crudo)
                    if prox is None and crudo is None:
                        f = ws.cell(row=r, column=cp).value  # sin valor calculado: se calcula como la fórmula
                        ult = _fecha(vs.cell(row=r, column=cu).value)
                        x = re.fullmatch(r"=\s*[^+]+\+\s*([\d*+ ]+)", str(f or ""))
                        if ult and x:
                            try:
                                prox = ult + timedelta(days=int(eval(x.group(1), {"__builtins__": {}})))
                            except Exception:
                                prox = None
                    crudo_txt = crudo.strftime("%d/%m/%Y") if isinstance(crudo, (datetime, date)) else texto(crudo) if crudo is not None else ""
                    m_out.append({"nombre": nombre, "prox": prox, "crudo": crudo_txt})
                equipos.append({
                    "hoja": ws.title, "fila": r, "sn": sn, "sn_txt": texto(sn_v), "modelo": texto(vs.cell(row=r, column=c_mod).value),
                    "ub": texto(vs.cell(row=r, column=c_ub).value), "marca": marca, "vendido": vendido,
                    "anestesia": anestesia, "mants": m_out,
                })
    if not equipos:
        raise ValueError("No se encontraron las tablas de equipos en la planilla de mantenimientos.")
    return equipos


def leer_ubicaciones(data: bytes):
    """Pares (serie, ubicación) del reporte de Calipso. Acepta una o varias columnas «Nro de Serie» seguidas de
    «Ubicacion», en una o varias hojas (como la hoja UBICACIONES de la planilla)."""
    try:
        wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    except Exception:
        raise ValueError("No se pudo abrir el reporte de ubicaciones. Revisá que sea un archivo .xlsx válido.")
    pares = []
    try:
        hojas = [wb["UBICACIONES"]] if "UBICACIONES" in wb.sheetnames else wb.worksheets
        for ws in hojas:
            filas = []
            for i, f in enumerate(ws.iter_rows(values_only=True)):
                filas.append(f)
                if i >= 50000:
                    break
            for i, fila in enumerate(filas[:30]):
                enc = [norm(x) for x in (fila or ())]
                bloques = []
                for j, h in enumerate(enc):
                    if "SERIE" in h and len(h) < 40:
                        k = next((k for k in range(j + 1, min(j + 6, len(enc))) if enc[k].startswith("UBICACION")), None)
                        if k is not None:
                            titulo = texto(filas[i - 1][j]) if i > 0 and j < len(filas[i - 1] or ()) else ""
                            bloques.append((j, k, titulo))
                if not bloques:
                    continue
                for f in filas[i + 1:]:
                    for j, k, titulo in bloques:
                        sn_v = f[j] if f and j < len(f) else None
                        sn = norm_sn(sn_v)
                        if not sn or "SERIE" in sn:
                            continue
                        pares.append({"sn": sn, "sn_txt": texto(sn_v), "ub": texto(f[k] if k < len(f) else ""),
                                      "hoja": ws.title, "bloque": titulo})
                break
    finally:
        wb.close()
    if not pares:
        raise ValueError("No se encontraron columnas «Nro de Serie» y «Ubicacion» en el reporte de ubicaciones.")
    return pares


# ---------------------------------------------------------------- validación
def marca_conocida(marca, extra=()) -> bool:
    m = norm(marca)
    return any(k in m for k in list(MARCAS_BASE) + [norm(x) for x in extra])


def _donde(e):
    return f"{e['hoja']}, fila {e['fila']}"


def validar(equipos, sistema, marcas_extra=(), aceptadas=()):
    """Errores que frenan el análisis y avisos que no. Cada error: {tipo, texto, …}."""
    errores, avisos = [], []
    aceptadas = {norm_sn(x) for x in aceptadas}
    por_sn = defaultdict(list)
    for e in equipos:
        por_sn[e["sn"]].append(e)
    for sn, L in por_sn.items():
        if len(L) > 1:
            errores.append({"tipo": "repetida", "sn": L[0]["sn_txt"],
                            "texto": f"La serie {L[0]['sn_txt']} está más de una vez en la planilla: " + "; ".join(
                                f"{_donde(e)} ({e['ub'] or 'sin ubicación'})" for e in L) + "."})
    sis = {}
    for p in sistema:
        if p["sn"] in sis and ub_base(sis[p["sn"]]["ub"]) != ub_base(p["ub"]):
            errores.append({"tipo": "repetida", "sn": p["sn_txt"],
                            "texto": f"La serie {p['sn_txt']} está dos veces en el reporte de ubicaciones, en «{sis[p['sn']]['ub']}» y en «{p['ub']}»."})
        sis.setdefault(p["sn"], p)
    desconocidas = defaultdict(list)
    for e in equipos:
        if e["marca"] and not marca_conocida(e["marca"], marcas_extra):
            desconocidas[e["marca"]].append(e)
    for m, L in desconocidas.items():
        errores.append({"tipo": "marca", "marca": m,
                        "texto": f"Marca desconocida «{m}» en la columna Analisis: " + "; ".join(f"{_donde(e)} ({e['sn_txt']})" for e in L[:6]) +
                                 (f" y {len(L) - 6} más" if len(L) > 6 else "") + "."})

    def fuera(e):  # no puede generar un mantenimiento: no hace falta compararlo con el sistema
        return e["vendido"] or es_xipap_baja(e["ub"]) or (e["marca"] and marca_conocida(e["marca"], marcas_extra))

    for sn, p in sis.items():
        L = por_sn.get(sn)
        if not L:
            errores.append({"tipo": "falta_planilla", "sn": p["sn_txt"],
                            "texto": f"La serie {p['sn_txt']} está en el sistema en «{p['ub']}» y no está en la planilla."})
            continue
        e = L[0]
        if fuera(e) or len(L) > 1:
            continue
        a, b = ub_base(e["ub"]), ub_base(p["ub"])
        if b == "XIPAP" and a.startswith("XIPAP"):
            continue
        if a != b:
            errores.append({"tipo": "ubicacion", "sn": e["sn_txt"],
                            "texto": f"{e['sn_txt']} ({_donde(e)}): en la planilla está en «{e['ub'] or 'sin ubicación'}» y en el sistema en «{p['ub']}»."})
        elif [norm(x) for x in notas(e["ub"])] != [norm(x) for x in notas(p["ub"])]:
            avisos.append({"tipo": "aclaracion", "sn": e["sn_txt"],
                           "texto": f"{e['sn_txt']} ({_donde(e)}): «{e['ub']}» en la planilla y «{p['ub']}» en el sistema."})
    for e in equipos:
        if e["sn"] not in sis and not fuera(e) and e["sn"] not in aceptadas and len(por_sn[e["sn"]]) == 1:
            errores.append({"tipo": "falta_sistema", "sn": e["sn_txt"], "ub": e["ub"],
                            "texto": f"{e['sn_txt']} ({_donde(e)}, «{e['ub'] or 'sin ubicación'}») está en la planilla y no en el reporte del sistema."})
    return errores, avisos


# ---------------------------------------------------------------- análisis
def separar(ub):
    """Ubicación → (empresa / cliente, nombre). «OBRA SOCIAL - PEREZ JUAN» → («OBRA SOCIAL», «PEREZ JUAN»);
    con «- ALQ. NN» es un alquiler a una empresa: «CLINICA EJEMPLO - ALQ. 01 - MONITOR» → («EMPRESA», «CLINICA EJEMPLO»)."""
    ub = texto(ub)
    m = re.search(r"\s*-\s*ALQ\b\.?\s*\d+", ub, re.I)
    if m:
        resto = " ".join(f"({x})" for x in notas(ub[m.end():]))
        return "EMPRESA", texto(f"{ub[:m.start()]} {resto}")
    p = re.split(r"\s+-\s*|\s*-\s+", ub, maxsplit=1)
    if len(p) == 2 and p[0] and p[1]:
        return texto(p[0]), texto(p[1])
    return "", ub


def _vencido(prox: date, fecha: date):
    return f"VENCIDO EN {mes_nombre(prox)}" if prox < fecha.replace(day=1) else ""


def analizar(equipos, fecha: date, marcas_extra=()):
    """Secciones del análisis para la fecha. Devuelve (resultado, errores, avisos)."""
    errores, avisos = [], []
    grupos = defaultdict(list)
    vendidos, xipap, anestesia, sin_fecha = [], [], [], []
    for e in equipos:
        if (e["marca"] and marca_conocida(e["marca"], marcas_extra)) or es_xipap_baja(e["ub"]):
            continue
        con_fecha = [m for m in e["mants"] if m["prox"]]
        if not con_fecha:
            if e["mants"]:
                sin_fecha.append(e)
            continue
        vencen = [m for m in con_fecha if m["prox"] <= fecha]
        if not vencen:
            continue
        corto = nombre_corto(e["modelo"])
        if es_xipap(e["ub"]) and not e["vendido"]:
            for m in vencen:
                xipap.append([f"{corto} S/N: {e['sn_txt']}", m["nombre"], m["prox"].strftime("%d/%m/%Y")])
            continue
        if e["anestesia"]:
            cli, nom = separar(e["ub"])
            anestesia.append([f"{corto} S/N: {e['sn_txt']}", cli, nom, "; ".join(
                f"{m['nombre']} - {'venció' if m['prox'] < fecha.replace(day=1) else 'vence'} {m['prox']:%d/%m/%Y}" for m in vencen)])
            continue
        m = vencen[0]
        nota = _vencido(m["prox"], fecha)
        cli, nom = separar(e["ub"])
        nom = texto(f"{nom} ({nota})") if nota else nom
        if e["vendido"]:
            vendidos.append([f"{corto} S/N: {e['sn_txt']}", cli, nom])
            continue
        et = etiqueta(e["modelo"])
        if not et:
            errores.append({"tipo": "modelo", "sn": e["sn_txt"],
                            "texto": f"{e['sn_txt']} ({_donde(e)}): no sé qué insumo lleva el modelo «{e['modelo']}»."})
            continue
        grupos[(cli, nom, et)].append(e["sn_txt"])
    orden = {k: i for i, (k, _) in enumerate(INSUMOS)}
    principal = []
    for (cli, nom, et), sns in sorted(grupos.items(), key=lambda x: (norm(x[0][0]), orden.get(x[0][2], 99), norm(x[0][1]))):
        eq = f"{et} S/N: {sns[0]}" if len(sns) == 1 else f"{et} x{len(sns)} S/N: " + "; ".join(sns)
        principal.append([eq, cli, nom])
    cuenta = defaultdict(int)
    for (cli, nom, et), sns in grupos.items():
        cuenta[et] += len(sns)
    insumos = [{"equipo": et, "ref": ref, "cant": cuenta.get(et, 0)} for et, ref in INSUMOS]
    vendidos.sort(key=lambda x: (norm(x[1]), norm(x[2])))
    anestesia.sort(key=lambda x: (norm(x[1]), norm(x[2])))
    if sin_fecha:
        avisos.append({"tipo": "sin_fecha", "texto": f"{len(sin_fecha)} equipos sin fecha de próximo mantenimiento: no se analizaron.",
                       "detalle": [f"{e['sn_txt']} ({_donde(e)}, «{e['ub']}»): " + ", ".join(
                           f"{m['nombre'].lower()} «{m['crudo'] or 'vacío'}»" for m in e["mants"]) for e in sin_fecha]})
    res = {"fecha": fecha.isoformat(), "mes": mes_nombre(fecha), "principal": principal, "insumos": insumos,
           "vendidos": vendidos, "xipap": xipap, "anestesia": anestesia,
           "equipos": sum(cuenta.values())}
    return res, errores, avisos


# ---------------------------------------------------------------- Excel (formato de la hoja ANALISIS)
NEGRO, BLANCO = Color(theme=1), Color(theme=0)
FINA, MEDIA = Side(style="thin", color="FF000000"), Side(style="medium", color="FF000000")


def _titulo(ws, fila, c1, c2, valor, tam=11, borde=None):
    ws.merge_cells(start_row=fila, start_column=c1, end_row=fila, end_column=c2)
    c = ws.cell(row=fila, column=c1, value=valor)
    c.font = Font(name="Calibri", size=tam, bold=True, color=BLANCO, scheme="minor")
    c.fill = PatternFill("solid", fgColor=NEGRO, bgColor=NEGRO)
    c.alignment = Alignment(horizontal="center")
    if borde:
        for j in range(c1, c2 + 1):
            ws.cell(row=fila, column=j).border = borde(j)


def _tabla(ws, nombre, fila, c1, encabezado, filas):
    """Tabla de Excel con estilo TableStyleMedium1, como las de la hoja ANALISIS."""
    for j, h in enumerate(encabezado):
        c = ws.cell(row=fila, column=c1 + j, value=h)
        c.border = Border(left=FINA if j else Side(), right=FINA if j < len(encabezado) - 1 else Side(), bottom=FINA)
    for i, f in enumerate(filas or [[""] * len(encabezado)], start=fila + 1):
        for j, v in enumerate(f):
            ws.cell(row=i, column=c1 + j, value=v if v != "" else None)
    fin = fila + max(len(filas), 1)
    ref = f"{ws.cell(row=fila, column=c1).coordinate}:{ws.cell(row=fin, column=c1 + len(encabezado) - 1).coordinate}"
    ws.add_table(Table(displayName=nombre, ref=ref, tableStyleInfo=TableStyleInfo(
        name="TableStyleMedium1", showFirstColumn=False, showLastColumn=False, showRowStripes=True, showColumnStripes=False)))
    return fin


def escribir_excel(res, ruta, actuales=None):
    actuales = actuales or {}
    wb = openpyxl.Workbook()
    try:
        wb.loaded_theme = TEMA_EXCEL.read_bytes()
    except OSError:
        pass
    ws = wb.active
    ws.title = "ANALISIS"
    for col, ancho in zip("ABCDEFGH", [37.57, 37.57, 46.14, 9.14, 11.57, 19.29, 25.43, 22.0]):
        ws.column_dimensions[col].width = ancho
    _titulo(ws, 1, 1, 3, "EQUIPOS ALQUILADOS")
    _tabla(ws, "Alquilados", 2, 1, ["EQUIPO", "EMPRESA / CLIENTE", "NOMBRE"], res["principal"])

    # insumos: E3:H…, con bordes medianos por fuera como en la planilla
    ins = res["insumos"]
    ult = 4 + len(ins)

    def borde(fila, j):
        return Border(left=MEDIA if j == 5 else FINA, right=MEDIA if j == 8 else FINA,
                      top=MEDIA if fila == 3 else FINA, bottom=MEDIA if fila == ult else FINA)

    _titulo(ws, 3, 5, 8, "INSUMOS TOTALES NECESARIOS", 12,  # bordes como en la planilla (la celda combinada lleva el derecho)
            lambda j: Border(left=MEDIA if j == 5 else Side(), right=MEDIA if j in (5, 8) else Side(), top=MEDIA, bottom=FINA))
    for j, h in enumerate(["REF", "CANT A ENTREGAR", "ACTUAL A-3", "A TRANSFERIR"], start=5):
        c = ws.cell(row=4, column=j, value=h)
        c.font = Font(name="Calibri", size=12, bold=True, color=BLANCO, scheme="minor")
        c.fill = PatternFill("solid", fgColor=NEGRO, bgColor=NEGRO)
        c.alignment = Alignment(horizontal="center")
        c.border = borde(4, j)
    for i, x in enumerate(ins, start=5):
        act = actuales.get(x["ref"])
        valores = [int(x["ref"]) if x["ref"].isdigit() else x["ref"], x["cant"],
                   act if isinstance(act, (int, float)) else None, f"=F{i}-G{i}"]
        for j, v in enumerate(valores, start=5):
            c = ws.cell(row=i, column=j, value=v)
            c.alignment = Alignment(horizontal="center")
            c.border = borde(i, j)
    for r in (3, 4):
        ws.row_dimensions[r].height = 15.75

    fila = ult + 3
    secciones = [
        ("EQUIPOS VENDIDOS", "Vendidos", ["EQUIPO", "EMPRESA / CLIENTE", "NOMBRE"], res["vendidos"]),
        ("EQUIPOS EN XIPAP - ACTUALIZAR FECHA DE MANTENIMIENTO", "EnXipap", ["EQUIPO", "MANTENIMIENTO", "VENCIÓ"], res["xipap"]),
        ("MESAS DE ANESTESIA - MANTENIMIENTO", "Anestesia", ["EQUIPO", "EMPRESA / CLIENTE", "NOMBRE", "MANTENIMIENTO"], res["anestesia"]),
    ]
    for titulo, nombre, enc, filas in secciones:
        if not filas:
            continue
        _titulo(ws, fila, 5, 4 + len(enc), titulo)
        fila = _tabla(ws, nombre, fila + 1, 5, enc, filas) + 3
    wb.save(ruta)
