"""Llamados preventivos: informe mensual de equipos alquilados.

Integrado a la app a partir de procesar_alquilados.py, verificar_alquilados.py
y contactos.py, con la misma lógica. Lo que antes había que cambiar en el
código (abreviaturas, obras sociales, palabras excluidas) y en los .txt
(equipos y pacientes forzados) ahora llega como "reglas" desde
configuracion.json, que se edita desde la página.

Proceso:
  1. Filtra solo equipos (código con XQP o XQT).
  2. Separa la Ubicación en Obra Social y Paciente (los JAEJ se separan dos veces).
  3. Incluye: JAEJ siempre; obras sociales que empiezan con REGION o que
     contienen alguna de las obras configuradas; equipos y pacientes forzados.
  4. Excluye equipos con palabras excluidas (anestesia, monitor).
  5. Quita el número de serie y abrevia el nombre del equipo.
  6. Agrupa por paciente, cruza el teléfono con Contactos.xlsx y arma la
     hoja de Control con la verificación.
  7. Si hay un informe del mes anterior, completa la columna Control con
     PACIENTE EXISTENTE o NUEVO PACIENTE, y debajo del listado agrega la
     tabla PACIENTES DADOS DE BAJA (los que estaban y ya no están).
"""
import difflib
import io
import re
import unicodedata
from collections import Counter, OrderedDict, defaultdict
from dataclasses import dataclass
from typing import Optional

from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Color, Font, PatternFill, Side
from openpyxl.worksheet.table import Table, TableStyleInfo

NO_ENCONTRADO = "__NO_ENCONTRADO__"


# ------------------------------------------------------------ reglas (configuración)
def normalizar_paciente(s) -> str:
    s = str(s or "")
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode("ascii")
    s = re.sub(r"[^A-Za-z ]", " ", s)
    return re.sub(r"\s+", " ", s).strip().upper()


@dataclass
class Reglas:
    obras_sociales: list
    palabras_excluidas: list
    abreviaturas: dict
    equipos_forzados: set
    pacientes_forzados: set  # normalizados

    @classmethod
    def desde(cls, cfg: dict):
        return cls(
            obras_sociales=[str(o).upper() for o in cfg.get("obras_sociales", [])],
            palabras_excluidas=[str(p).upper() for p in cfg.get("palabras_excluidas", [])],
            abreviaturas=dict(cfg.get("abreviaturas", {})),
            equipos_forzados=set(cfg.get("equipos_forzados", [])),
            pacientes_forzados={normalizar_paciente(p) for p in cfg.get("pacientes_forzados", [])},
        )


# ------------------------------------------------------------ reglas básicas
def strip_sn(equipo) -> str:
    """Quita el número de serie (S/N, S/Nº, etc.) del texto del equipo."""
    e = str(equipo)
    m = re.search(r"S\s*/?\s*N[ºo°]?\b", e, re.IGNORECASE)
    if m:
        e = e[: m.start()]
    return e.strip(" -,:")


def split_ubicacion(ubicacion):
    ub = str(ubicacion) if ubicacion else ""
    if "-" in ub:
        obra, resto = ub.split("-", 1)
        return obra.strip(), resto.strip()
    return ub.strip(), ""


def es_equipo(codigo) -> bool:
    codigo = str(codigo) if codigo is not None else ""
    return "XQP" in codigo or "XQT" in codigo


def es_excluido(producto: str, r: Reglas) -> bool:
    p = producto.upper()
    return any(palabra in p for palabra in r.palabras_excluidas)


def pertenece_a_principal(obra_social: str, r: Reglas) -> bool:
    o = obra_social.upper()
    return o.startswith("REGION") or any(clave in o for clave in r.obras_sociales)


def es_inclusion_forzada(equipo_limpio: str, r: Reglas) -> bool:
    return equipo_limpio in r.equipos_forzados


def es_paciente_inclusion_forzada(paciente: str, r: Reglas) -> bool:
    return normalizar_paciente(paciente) in r.pacientes_forzados


def leer_filas(path_entrada):
    wb = openpyxl.load_workbook(path_entrada, data_only=True)
    return list(wb.active.iter_rows(min_row=2, values_only=True))


def _desarmar(row):
    """(codigo, producto, obra, paciente, es_jaej, limpio) o None si no es equipo."""
    if not row or len(row) < 3:
        return None
    codigo, producto, ubicacion = row[0], row[1], row[2]
    if not es_equipo(codigo) or producto is None:
        return None
    obra, paciente = split_ubicacion(ubicacion)
    es_jaej = obra.upper() == "JAEJ"
    if es_jaej:
        obra, paciente = split_ubicacion(paciente)
    return codigo, str(producto), ubicacion, obra, paciente, es_jaej, strip_sn(producto)


# ------------------------------------------------------------ proceso principal
def procesar(rows, r: Reglas):
    """Devuelve (pacientes, sin_abreviar): {(obra, paciente): [equipos]} y los equipos sin abreviatura."""
    pacientes = OrderedDict()
    sin_abreviar = set()
    for row in rows:
        d = _desarmar(row)
        if not d:
            continue
        codigo, producto, ubicacion, obra, paciente, es_jaej, limpio = d
        if es_excluido(producto, r):
            continue
        if (not es_jaej and not pertenece_a_principal(obra, r)
                and not es_inclusion_forzada(limpio, r) and not es_paciente_inclusion_forzada(paciente, r)):
            continue
        abreviatura = r.abreviaturas.get(limpio, NO_ENCONTRADO)
        if abreviatura is None:
            continue  # marcado para no incluir
        if abreviatura == NO_ENCONTRADO:
            sin_abreviar.add(limpio)
            abreviatura = limpio
        pacientes.setdefault((obra, paciente), []).append(abreviatura)
    return pacientes, sin_abreviar


# ------------------------------------------------------------ verificación (hoja Control)
def auditar(rows, r: Reglas):
    total_equipo = 0
    ubicacion_mal_formada = []
    balde = Counter()
    obras_no_principal = Counter()
    variantes = defaultdict(set)
    sin_abreviar = set()
    norm = lambda s: re.sub(r"\s+", " ", str(s).strip().upper())
    for row in rows:
        d = _desarmar(row)
        if not d:
            continue
        codigo, producto, ubicacion, obra, paciente, es_jaej, limpio = d
        total_equipo += 1
        if "-" not in (str(ubicacion) if ubicacion else ""):
            ubicacion_mal_formada.append((codigo, producto, ubicacion))
        forzado_equipo = es_inclusion_forzada(limpio, r)
        forzado_paciente = es_paciente_inclusion_forzada(paciente, r)
        if not es_jaej and not pertenece_a_principal(obra, r) and not (forzado_equipo or forzado_paciente):
            balde["Excluida - obra social fuera de alcance"] += 1
            obras_no_principal[obra] += 1
            continue
        if es_excluido(producto, r):
            balde["Excluida - anestesia/monitor"] += 1
            continue
        variantes[(norm(obra), norm(paciente))].add((obra, paciente))
        if limpio not in r.abreviaturas:
            sin_abreviar.add(limpio)
        fuera = not es_jaej and not pertenece_a_principal(obra, r)
        if forzado_paciente and fuera:
            balde["Incluida - excepcion paciente"] += 1
        elif forzado_equipo and fuera:
            balde["Incluida - excepcion equipo (ej. Lowenstein)"] += 1
        elif es_jaej:
            balde["Incluida - JAEJ"] += 1
        else:
            balde["Incluida - Principal"] += 1
    return {
        "total_equipo": total_equipo, "balde": balde, "ubicacion_mal_formada": ubicacion_mal_formada,
        "obras_no_principal": obras_no_principal,
        "variantes_conflictivas": {k: v for k, v in variantes.items() if len(v) > 1},
        "sin_abreviar": sin_abreviar,
    }


def hay_alertas(rep) -> bool:
    return bool(rep["ubicacion_mal_formada"] or rep["variantes_conflictivas"]
                or sum(rep["balde"].values()) != rep["total_equipo"])


def armar_lineas_reporte(rep):
    L = ["=" * 70, "REPORTE DE VERIFICACION - ALQUILADOS", "=" * 70,
         f"Total filas con equipo (XQP/XQT): {rep['total_equipo']}", "Distribucion por destino:"]
    for k, v in rep["balde"].most_common():
        L.append(f"   {v:5d}  {k}")
    suma = sum(rep["balde"].values())
    L.append(f"   {suma:5d}  TOTAL (debe coincidir con el total de arriba)")
    if suma != rep["total_equipo"]:
        L.append("   *** ATENCION: no coincide, revisar logica de conteo ***")
    L += ["", "-" * 70, "1) UBICACIONES MAL FORMADAS (sin '-' para separar obra/paciente)", "-" * 70]
    if rep["ubicacion_mal_formada"]:
        for codigo, producto, ubic in rep["ubicacion_mal_formada"]:
            L.append(f"   [{codigo}] {producto[:60]!r:62} -> Ubicacion={ubic!r}")
    else:
        L.append("   OK - ninguna encontrada.")
    L += ["", "-" * 70, "2) OBRAS SOCIALES FUERA DE ALCANCE (revisar si alguna es un typo)", "-" * 70,
          "   (No entran al reporte porque no estan en las obras sociales incluidas",
          "    ni tienen equipos o pacientes forzados; si ves algo que en",
          "    realidad SI deberia entrar, es un typo)"]
    for obra, cant in sorted(rep["obras_no_principal"].items()):
        L.append(f"   {cant:4d}  {obra}")
    L += ["", "-" * 70, "3) VARIANTES DE ESCRITURA (mismo paciente/obra escrito distinto)", "-" * 70]
    if rep["variantes_conflictivas"]:
        for _, v in rep["variantes_conflictivas"].items():
            L.append(f"   Posible duplicado: {sorted(v)}")
    else:
        L.append("   OK - no se detectaron variantes conflictivas.")
    L += ["", "-" * 70, "4) EQUIPOS SIN ABREVIATURA", "-" * 70]
    if rep["sin_abreviar"]:
        for e in sorted(rep["sin_abreviar"]):
            L.append(f"   {e}")
    else:
        L.append("   OK - todos los equipos tienen abreviatura.")
    L.append("=" * 70)
    return L


# ------------------------------------------------------------ contactos (teléfonos)
COL_PRESTADOR, COL_PACIENTES, COL_TELEFONO = "PRESTADOR", "PACIENTES", "TELEFONO"


def normalizar_nombre(s) -> str:
    """Mayúsculas, sin acentos, sin anotaciones ("//" o paréntesis) y sin puntuación."""
    s = str(s or "").split("//", 1)[0]
    s = re.sub(r"\([^)]*\)", " ", s)
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode("ascii")
    s = re.sub(r"[^A-Za-z ]", " ", s)
    return re.sub(r"\s+", " ", s).strip().upper()


def obtener_telefono_crudo(raw) -> Optional[str]:
    if raw is None:
        return None
    t = str(raw).strip()
    return t or None


@dataclass
class Contacto:
    prestador: str
    paciente_original: str
    paciente_norm: str
    telefono_raw: object


def _encontrar_columna(headers, nombre):
    for i, h in enumerate(headers):
        if h and str(h).strip().upper() == nombre:
            return i
    return None


def cargar_contactos(path):
    filas = list(openpyxl.load_workbook(path, data_only=True).active.iter_rows(values_only=True))
    if not filas:
        return []
    headers = filas[0]
    idx = {n: _encontrar_columna(headers, n) for n in (COL_PRESTADOR, COL_PACIENTES, COL_TELEFONO)}
    faltantes = [n for n, i in idx.items() if i is None]
    if faltantes:
        raise ValueError("El archivo de contactos no tiene las columnas esperadas: " + ", ".join(faltantes)
                         + ". Los encabezados tienen que ser Prestador, Pacientes y Telefono.")
    contactos = []
    for fila in filas[1:]:
        if not fila or fila[idx[COL_PACIENTES]] is None:
            continue
        original = str(fila[idx[COL_PACIENTES]])
        contactos.append(Contacto(str(fila[idx[COL_PRESTADOR]] or "").strip(), original,
                                  normalizar_nombre(original), fila[idx[COL_TELEFONO]]))
    return contactos


def _es_match_por_palabras(a: str, b: str) -> bool:
    pa, pb = set(a.split()), set(b.split())
    if not pa or not pb:
        return False
    dif = pa.symmetric_difference(pb)
    return len(dif) <= 1 and (pa <= pb or pb <= pa or len(dif) <= 1)


def buscar_contacto(paciente_norm, contactos):
    exactos = [c for c in contactos if c.paciente_norm == paciente_norm]
    if len(exactos) == 1:
        return exactos[0], "exacto"
    if exactos:
        return exactos[0], "exacto_ambiguo"
    aprox = [c for c in contactos if _es_match_por_palabras(paciente_norm, c.paciente_norm)]
    if len(aprox) == 1:
        return aprox[0], "aproximado"
    if aprox:
        return aprox[0], "aproximado_ambiguo"
    return None, None


def completar_telefonos(pacientes_filas, contactos):
    filas, alertas = [], []
    for obra, paciente, equipos_str in pacientes_filas:
        contacto, metodo = buscar_contacto(normalizar_nombre(paciente), contactos)
        if contacto is None:
            filas.append((obra, paciente, equipos_str, ""))
            alertas.append({"paciente": paciente, "obra": obra, "problema": "SIN COINCIDENCIA en Contactos", "detalle": "-"})
            continue
        filas.append((obra, paciente, equipos_str, obtener_telefono_crudo(contacto.telefono_raw) or ""))
        if metodo != "exacto":
            alertas.append({"paciente": paciente, "obra": obra, "problema": f"Coincidencia {metodo.replace('_', ' ')}",
                            "detalle": f"Contactos dice: {contacto.paciente_original!r}"})
    return filas, alertas


def armar_lineas_alertas(alertas):
    L = ["", "-" * 70, "5) CRUCE CON CONTACTOS.XLSX (telefono)", "-" * 70]
    if not alertas:
        return L + ["   OK - todos los pacientes tuvieron coincidencia exacta y",
                    "   telefono de Paciente identificado sin ambiguedad."]
    L.append("   Revisar los siguientes casos (no se completaron 'a ciegas'):")
    for a in alertas:
        L.append(f"   [{a['obra']}] {a['paciente']}")
        L.append(f"        {a['problema']} -> {a['detalle']}")
    return L


# ------------------------------------------------------------ comparación con el mes anterior
EXISTENTE, NUEVO = "PACIENTE EXISTENTE", "NUEVO PACIENTE"
TITULO_BAJAS = "PACIENTES DADOS DE BAJA"


def clave_paciente(s) -> str:
    """Nombre comparable entre meses: sin acentos, anotaciones ni puntuación, y con las palabras ordenadas."""
    return " ".join(sorted(normalizar_nombre(s).split()))


def _parecido(clave, previos):
    """Un paciente del mes anterior con un nombre muy parecido (una palabra de más o de menos, o un error de tipeo)."""
    if not clave:
        return None
    mejor, puntaje = None, 0.0
    for k, original in previos.items():
        if _es_match_por_palabras(clave, k):
            return original
        m = difflib.SequenceMatcher(None, clave, k)
        if m.real_quick_ratio() >= 0.88 and m.quick_ratio() >= 0.88:
            r = m.ratio()
            if r >= 0.88 and r > puntaje:
                mejor, puntaje = original, r
    return mejor


def comparar(filas, anteriores):
    """filas: (obra, paciente, ...) de este mes; anteriores: (obra, paciente, equipos) del informe anterior.
    Devuelve el valor de la columna Control de cada fila, los dados de baja y el resumen."""
    previos, bajas_previas = {}, {}
    for a in anteriores:
        obra, pac, equipos = (list(a) + ["", "", ""])[:3]
        k = clave_paciente(pac)
        if k and k not in previos:
            previos[k] = str(pac)
            bajas_previas[k] = (str(obra or ""), str(pac), str(equipos or ""))
    actuales = {clave_paciente(f[1]) for f in filas}
    controles, nuevos, parecidos = [], [], []
    for fila in filas:
        obra, pac = fila[0], fila[1]
        if not clave_paciente(pac):  # sin nombre (ubicación mal cargada en Calipso): no se puede comparar
            controles.append("")
            continue
        if clave_paciente(pac) in previos:
            controles.append(EXISTENTE)
            continue
        controles.append(NUEVO)
        nuevos.append((obra, pac))
        sim = _parecido(clave_paciente(pac), previos)
        if sim:
            parecidos.append((obra, pac, sim))
    bajas = [b for k, b in bajas_previas.items() if k not in actuales]
    return {"controles": controles, "nuevos": nuevos, "existentes": controles.count(EXISTENTE), "parecidos": parecidos,
            "bajas": bajas}


def armar_lineas_comparacion(comp, mes_anterior):
    L = ["", "-" * 70, f"6) COMPARACION CON EL INFORME ANTERIOR{f' ({mes_anterior})' if mes_anterior else ''}", "-" * 70]
    if comp is None:
        return L + ["   No habia informe del mes anterior guardado: la columna Control quedo vacia."]
    L += [f"   Pacientes existentes:   {comp['existentes']}", f"   Pacientes nuevos:       {len(comp['nuevos'])}",
          f"   Pacientes dados de baja: {len(comp['bajas'])}"]
    if comp["nuevos"]:
        L.append("   Nuevos:")
        L += [f"   [{o}] {p}" for o, p in comp["nuevos"]]
    if comp["bajas"]:
        L.append("   Dados de baja (estaban el mes anterior y ya no estan):")
        L += [f"   [{o}] {p}" for o, p, _ in comp["bajas"]]
    if comp["parecidos"]:
        L += ["", "   Revisar: nombre parecido a uno del mes anterior (quedo como NUEVO PACIENTE",
              "   y el del mes anterior, como dado de baja). Si es la misma persona, corregir la escritura en Calipso:"]
        L += [f"   [{o}] {p!r}  ->  mes anterior: {a!r}" for o, p, a in comp["parecidos"]]
    return L


def leer_informe(data: bytes):
    """Pacientes [(obra, paciente, equipos)] de un informe de llamados ya generado (hoja Equipos por Paciente).
    Se detiene en la tabla de pacientes dados de baja, que no forma parte del listado del mes."""
    wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    try:
        hojas = wb.worksheets
        if "Equipos por Paciente" in wb.sheetnames:
            hojas = [wb["Equipos por Paciente"]] + [h for h in hojas if h.title != "Equipos por Paciente"]
        for ws in hojas:
            filas = []
            for i, fila in enumerate(ws.iter_rows(values_only=True)):
                filas.append(fila)
                if i >= 20000:
                    break
            for i, fila in enumerate(filas[:15]):
                enc = [normalizar_paciente(c) for c in (fila or ())]
                if "PACIENTE" not in enc and "PACIENTES" not in enc:
                    continue
                cp = enc.index("PACIENTE") if "PACIENTE" in enc else enc.index("PACIENTES")
                co = next((j for j, c in enumerate(enc) if c.startswith("OBRA")), None)
                ce = next((j for j, c in enumerate(enc) if c.startswith("EQUIPO")), None)
                celda = lambda f, j: re.sub(r"\s+", " ", str(f[j] or "")).strip() if j is not None and j < len(f) else ""
                vistos, out = set(), []
                for f in filas[i + 1:]:
                    if f and any(normalizar_paciente(c).startswith(TITULO_BAJAS) for c in f):
                        break
                    if not f or cp >= len(f) or f[cp] is None or not str(f[cp]).strip():
                        continue
                    pac = celda(f, cp)
                    k = clave_paciente(pac)
                    if normalizar_paciente(pac) in ("PACIENTE", "PACIENTES"):
                        break  # otra tabla con encabezado propio
                    if k and k not in vistos:
                        vistos.add(k)
                        out.append((celda(f, co), pac, celda(f, ce)))
                if out:
                    return out
    finally:
        wb.close()
    raise ValueError("No se encontró la columna Paciente con pacientes. Tiene que ser un informe de llamados "
                     "(hoja «Equipos por Paciente»).")


# ------------------------------------------------------------ Excel de salida
# Formato tomado del Excel modelo del usuario: tablas de Excel con estilo, tema de Office (Calibri) y
# los colores de la columna Control como los estilos Bueno y Neutral de Excel.
TEMA_EXCEL = Path(__file__).with_name("tema_excel.xml")
ENCABEZADO = ["Obra Social", "Paciente", "Equipos", "Telefono", "Ultimo Contacto", "Nota", "Control"]
ANCHOS = [25, 35, 55, 48.43, 20.14, 30, 20]
ALTO_FILA = 45
ESTILO_LISTADO, ESTILO_BAJAS = "TableStyleMedium1", "TableStyleMedium3"
COLORES_CONTROL = {  # (letra, fondo)
    EXISTENTE: ("FF006100", "FFC6EFCE"),   # verde, como el estilo "Bueno" de Excel
    NUEVO: ("FF9C5700", "FFFFEB9C"),       # amarillo, como el estilo "Neutral" de Excel
}


def _tabla(ws, nombre, ref, estilo):
    ws.add_table(Table(displayName=nombre, ref=ref, tableStyleInfo=TableStyleInfo(
        name=estilo, showFirstColumn=False, showLastColumn=False, showRowStripes=True, showColumnStripes=False)))


def construir_hoja(wb, nombre_hoja, filas, controles=None, bajas=None):
    """filas: lista de (obra, paciente, equipos_str, telefono). controles: valor de la columna Control.
    bajas: (obra, paciente, equipos) del mes anterior que ya no están; van en otra tabla debajo del listado."""
    if nombre_hoja in wb.sheetnames:
        del wb[nombre_hoja]
    ws = wb.create_sheet(nombre_hoja)
    ws.append(ENCABEZADO)
    for i, (obra, paciente, equipos_str, telefono) in enumerate(filas):
        ws.append([obra, paciente, equipos_str, telefono, None, None, (controles[i] or None) if controles else None])
    for col, ancho in zip("ABCDEFG", ANCHOS):
        ws.column_dimensions[col].width = ancho
    ultima = max(ws.max_row, 2)  # una tabla de Excel necesita al menos una fila de datos
    for r in range(2, ultima + 1):
        ws.row_dimensions[r].height = ALTO_FILA
        for j in range(1, 8):
            c = ws.cell(row=r, column=j)
            c.alignment = Alignment(vertical="center", wrap_text=True)
            if j == 7 and c.value in COLORES_CONTROL:
                letra, fondo = COLORES_CONTROL[c.value]
                c.font = Font(name="Calibri", size=11, color=letra, scheme="minor")
                c.fill = PatternFill("solid", fgColor=fondo)
    _tabla(ws, "Llamados", f"A1:G{ultima}", ESTILO_LISTADO)
    ws.freeze_panes = "A2"
    if bajas is not None:
        _tabla_bajas(ws, bajas, ultima)
    return ws


def _tabla_bajas(ws, bajas, ultima):
    """Título PACIENTES DADOS DE BAJA y su tabla, dos filas debajo del listado: obra social, paciente y equipos."""
    fila = ultima + 3
    ws.merge_cells(start_row=fila, start_column=1, end_row=fila, end_column=3)
    linea = Side(style="thin", color=Color(theme=5, tint=0.3999755851924192))
    for j in range(1, 4):
        ws.cell(row=fila, column=j).border = Border(top=linea, bottom=linea)
    t = ws.cell(row=fila, column=1, value=TITULO_BAJAS)
    t.font = Font(name="Calibri", size=14, bold=True, color=Color(theme=1), family=2, scheme="minor")
    t.fill = PatternFill("solid", fgColor=Color(theme=5), bgColor=Color(theme=5))
    t.alignment = Alignment(horizontal="center")
    ws.row_dimensions[fila].height = 18.75
    for j, v in enumerate(["Obra Social", "Paciente", "Equipos"], start=1):
        ws.cell(row=fila + 1, column=j, value=v)
    for i, valores in enumerate(bajas or [("", "Ninguno", "")], start=fila + 2):
        for j, v in enumerate(valores, start=1):
            ws.cell(row=i, column=j, value=v or None)
    _tabla(ws, "DadosDeBaja", f"A{fila + 1}:C{fila + 1 + max(len(bajas), 1)}", ESTILO_BAJAS)


def construir_hoja_control(wb, lineas):
    """Vuelca el reporte de verificación. Las líneas que empiezan con = - + @
    llevan un espacio adelante para que Excel no las tome como fórmula."""
    if "Control" in wb.sheetnames:
        del wb["Control"]
    ws = wb.create_sheet("Control")
    for i, linea in enumerate(lineas, start=1):
        if linea.startswith(("=", "-", "+", "@")):
            linea = " " + linea
        ws.cell(row=i, column=1, value=linea).font = Font(name="Consolas", size=10)
    ws.column_dimensions["A"].width = 100
    return ws


def generar(path_alquilados, path_contactos, path_salida, cfg: dict, anterior=None, mes_anterior=""):
    """Arma el Excel completo y devuelve un resumen para la página.
    anterior: pacientes (obra, paciente) del informe del mes anterior, para la columna Control."""
    r = Reglas.desde(cfg)
    rows = leer_filas(path_alquilados)
    pacientes, sin_abreviar = procesar(rows, r)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    try:
        wb.loaded_theme = TEMA_EXCEL.read_bytes()  # tema de Office: los colores de las tablas salen como en el modelo
    except OSError:
        pass
    alertas = None
    base = [(o, p, ", ".join(eq)) for (o, p), eq in pacientes.items()]
    if path_contactos is not None:
        filas, alertas = completar_telefonos(base, cargar_contactos(path_contactos))
    else:
        filas = [(o, p, e, "") for o, p, e in base]
    comp = comparar(filas, anterior) if anterior is not None else None
    construir_hoja(wb, "Equipos por Paciente", filas, comp["controles"] if comp else None, comp["bajas"] if comp else None)
    rep = auditar(rows, r)
    lineas = armar_lineas_reporte(rep)
    if alertas is not None:
        lineas += armar_lineas_alertas(alertas)
    lineas += armar_lineas_comparacion(comp, mes_anterior)
    construir_hoja_control(wb, lineas)
    wb.save(path_salida)
    return {"pacientes": pacientes, "sin_abreviar": sin_abreviar | rep["sin_abreviar"], "filas": filas,
            "alertas": alertas, "reporte": rep, "comparacion": comp,
            "hay_alertas": hay_alertas(rep) or bool(alertas) or bool(comp and comp["parecidos"]),
            "forzados": (len(r.equipos_forzados), len(r.pacientes_forzados))}


def nombres_conocidos(path_alquilados):
    """Nombres de equipos (sin S/N) y pacientes del ALQUILADOS.xlsx, para sugerir en la página."""
    eq, pac = set(), set()
    for row in leer_filas(path_alquilados):
        d = _desarmar(row)
        if not d:
            continue
        eq.add(d[6])
        if d[4]:
            pac.add(d[4])
    return sorted(eq), sorted(pac)
