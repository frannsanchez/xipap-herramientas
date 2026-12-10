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
"""
import re
import unicodedata
from collections import Counter, OrderedDict, defaultdict
from dataclasses import dataclass
from typing import Optional

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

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


# ------------------------------------------------------------ Excel de salida
def construir_hoja(wb, nombre_hoja, filas):
    """filas: lista de (obra, paciente, equipos_str, telefono)."""
    if nombre_hoja in wb.sheetnames:
        del wb[nombre_hoja]
    ws = wb.create_sheet(nombre_hoja)
    ws.append(["Obra Social", "Paciente", "Equipos", "Telefono", "Ultimo Contacto", "Nota", "Control"])
    for cell in ws[1]:
        cell.font = Font(bold=True, name="Arial", color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4472C4")
        cell.alignment = Alignment(horizontal="center")
    for obra, paciente, equipos_str, telefono in filas:
        ws.append([obra, paciente, equipos_str, telefono, "", "", ""])
    for col, ancho in zip("ABCDEFG", [25, 35, 55, 20, 20, 30, 20]):
        ws.column_dimensions[col].width = ancho
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.font = Font(name="Arial", size=10)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    ws.freeze_panes = "A2"
    return ws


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


def generar(path_alquilados, path_contactos, path_salida, cfg: dict):
    """Arma el Excel completo y devuelve un resumen para la página."""
    r = Reglas.desde(cfg)
    rows = leer_filas(path_alquilados)
    pacientes, sin_abreviar = procesar(rows, r)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    alertas = None
    base = [(o, p, ", ".join(eq)) for (o, p), eq in pacientes.items()]
    if path_contactos is not None:
        filas, alertas = completar_telefonos(base, cargar_contactos(path_contactos))
    else:
        filas = [(o, p, e, "") for o, p, e in base]
    construir_hoja(wb, "Equipos por Paciente", filas)
    rep = auditar(rows, r)
    lineas = armar_lineas_reporte(rep)
    if alertas is not None:
        lineas += armar_lineas_alertas(alertas)
    construir_hoja_control(wb, lineas)
    wb.save(path_salida)
    return {"pacientes": pacientes, "sin_abreviar": sin_abreviar | rep["sin_abreviar"], "filas": filas,
            "alertas": alertas, "reporte": rep, "hay_alertas": hay_alertas(rep) or bool(alertas),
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
