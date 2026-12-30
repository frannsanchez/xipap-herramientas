#!/usr/bin/env python3
"""XIPAP · Herramientas internas — servidor local.

Sirve la página web de la carpeta "web" y guarda las reservas en
"datos/reservas.json", para usarla desde la PC y desde el celular
conectado al mismo Wi-Fi. Solo usa la biblioteca estándar de Python 3.
"""
import json, os, re, socket, sys, threading, time, traceback, webbrowser
from http.server import ThreadingHTTPServer, SimpleHTTPRequestHandler
from urllib.parse import urlparse, unquote, parse_qs, quote

# ---------------- Configuración ----------------
# Valores por defecto. Para cambiarlos en la PC, editá datos/servidor.json
# (se crea solo la primera vez y no se sube a GitHub, así no frena las actualizaciones).
PUERTO = 8080            # cambialo si el 8080 ya está ocupado
CLAVE = ""               # opcional: si ponés una clave (ej. "1234"), la página la pide una vez en cada dispositivo
ABRIR_NAVEGADOR = True   # abre la página en esta PC al iniciar
# ------------------------------------------------

BASE = os.path.dirname(os.path.abspath(__file__))
WEB = os.path.join(BASE, "web")
DATOS = os.path.join(BASE, "datos")
ARCHIVO = os.path.join(DATOS, "reservas.json")
ID_OK = re.compile(r"^[A-Za-z0-9_-]{1,48}$")
lock = threading.Lock()
estado = {"version": 1, "items": {}}
sys.path.insert(0, os.path.join(BASE, "app"))
import tareas  # noqa: E402  (Informe técnico y Llamados preventivos)
import componentes, conversor  # noqa: E402  (instalación automática y Convertir a Markdown)

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass


def cargar_opciones():
    global PUERTO, CLAVE, ABRIR_NAVEGADOR
    os.makedirs(DATOS, exist_ok=True)
    ruta = os.path.join(DATOS, "servidor.json")
    if not os.path.exists(ruta):
        with open(ruta, "w", encoding="utf-8") as f:
            json.dump({"PUERTO": PUERTO, "CLAVE": CLAVE, "ABRIR_NAVEGADOR": ABRIR_NAVEGADOR}, f, ensure_ascii=False, indent=1)
        return
    try:
        with open(ruta, encoding="utf-8-sig") as f:
            o = json.load(f)
        PUERTO = int(o.get("PUERTO", PUERTO))
        CLAVE = str(o.get("CLAVE", CLAVE) or "")
        ABRIR_NAVEGADOR = bool(o.get("ABRIR_NAVEGADOR", ABRIR_NAVEGADOR))
    except Exception as e:
        print("No se pudo leer", ruta, "-", e, "(se usan los valores por defecto)")


def cargar():
    os.makedirs(DATOS, exist_ok=True)
    if os.path.exists(ARCHIVO):
        try:
            with open(ARCHIVO, encoding="utf-8") as f:
                d = json.load(f)
            estado["items"] = {i["id"]: i for i in d.get("items", []) if isinstance(i, dict) and ID_OK.match(str(i.get("id", "")))}
            estado["version"] = int(d.get("version", 1)) + 1
        except Exception as e:
            print("No se pudo leer", ARCHIVO, "-", e, "(se empieza vacío y se guarda una copia del archivo dañado)")
            os.replace(ARCHIVO, ARCHIVO + ".danado-" + time.strftime("%Y%m%d-%H%M%S"))


def guardar():
    tmp = ARCHIVO + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump({"version": estado["version"], "items": list(estado["items"].values())}, f, ensure_ascii=False, indent=1)
    if os.path.exists(ARCHIVO):
        try:
            os.replace(ARCHIVO, os.path.join(DATOS, "reservas.anterior.json"))
        except OSError:
            pass
    os.replace(tmp, ARCHIVO)


def direcciones():
    ips = []
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("10.255.255.255", 1))
        ips.append(s.getsockname()[0])
        s.close()
    except OSError:
        pass
    try:
        for info in socket.getaddrinfo(socket.gethostname(), None, socket.AF_INET):
            ip = info[4][0]
            if ip not in ips:
                ips.append(ip)
    except OSError:
        pass
    ips = [ip for ip in ips if not ip.startswith("127.")]
    return [f"http://{ip}:{PUERTO}" for ip in ips]


class Manejador(SimpleHTTPRequestHandler):
    def __init__(self, *a, **k):
        super().__init__(*a, directory=WEB, **k)

    def log_message(self, *a):
        pass

    def end_headers(self):
        self.send_header("Cache-Control", "no-store")
        super().end_headers()

    def _json(self, code, obj):
        b = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(b)))
        self.end_headers()
        self.wfile.write(b)

    def _archivo(self, ruta, tipo, adjunto):
        b = ruta.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", tipo)
        self.send_header("Content-Length", str(len(b)))
        self.send_header("Content-Disposition", f"{'attachment' if adjunto else 'inline'}; filename*=UTF-8''{quote(ruta.name)}")
        self.end_headers()
        self.wfile.write(b)

    def _cuerpo(self, limite):
        n = int(self.headers.get("Content-Length", "0") or 0)
        if n <= 0 or n > limite:
            raise tareas.ErrorUsuario("El archivo está vacío o es demasiado grande.")
        return self.rfile.read(n)

    def _tarea(self, fn, *args):
        try:
            self._json(200, fn(*args))
        except tareas.ErrorUsuario as e:
            self._json(400, {"error": str(e)})
        except Exception as e:
            traceback.print_exc()
            self._json(500, {"error": f"Error inesperado en la PC: {e}"})

    def _autorizado(self):
        if not CLAVE or self.headers.get("X-Clave", "") == CLAVE:
            return True
        self._json(401, {"error": "clave"})
        return False

    def _id(self, ruta):
        m = re.fullmatch(r"/api/reservas/([^/]+)", ruta)
        rid = unquote(m.group(1)) if m else ""
        return rid if ID_OK.match(rid) else None

    def do_GET(self):
        ruta = urlparse(self.path).path
        if ruta == "/api/info":
            return self._json(200, {"servidor": "xipap", "urls": direcciones(), "clave": bool(CLAVE)})
        if ruta == "/api/version":
            if self._autorizado():
                self._json(200, {"version": estado["version"], "catalogo": tareas.catalogo_marca()})
            return
        if ruta == "/api/reservas":
            if self._autorizado():
                with lock:
                    self._json(200, {"version": estado["version"], "items": list(estado["items"].values())})
            return
        q = {k: v[0] for k, v in parse_qs(urlparse(self.path).query).items()}
        rutas = {
            "/api/tareas/estado": lambda: tareas.estado(),
            "/api/informe/lista": lambda: tareas.informe_lista(),
            "/api/llamados/ultimo": lambda: tareas.llamados_ultimo(),
            "/api/llamados/reglas": lambda: tareas.reglas(),
            "/api/sistema/version": lambda: tareas.version(),
            "/api/remitos/conjuntos": lambda: tareas.conjuntos(),
            "/api/catalogo": lambda: tareas.catalogo(),
            "/api/remitos/clientes": lambda: tareas.clientes(),
            "/api/markdown/estado": lambda: conversor.estado(),
            "/api/mantenimiento/estado": lambda: tareas.mantenimiento_estado(),
        }
        if ruta in rutas:
            if self._autorizado():
                self._tarea(rutas[ruta])
            return
        if ruta in ("/api/informe/pdf", "/api/llamados/excel", "/api/mantenimiento/excel"):
            if not self._autorizado():
                return
            try:
                if ruta == "/api/informe/pdf":
                    return self._archivo(tareas.ruta_archivo("informe", q.get("nombre")), "application/pdf", False)
                if ruta == "/api/mantenimiento/excel":
                    return self._archivo(tareas.ruta_archivo("mantenimiento", q.get("nombre")), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", True)
                return self._archivo(tareas.ruta_archivo("llamados", q.get("nombre")), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", True)
            except tareas.ErrorUsuario as e:
                return self._json(404, {"error": str(e)})
        if ruta.startswith("/api/"):
            return self._json(404, {"error": "no existe"})
        return super().do_GET()

    def do_POST(self):
        u = urlparse(self.path)
        ruta, q = u.path, {k: v[0] for k, v in parse_qs(u.query).items()}
        if not ruta.startswith("/api/"):
            return self._json(404, {"error": "no existe"})
        if not self._autorizado():
            return
        def leer_json(limite=200_000):
            try:
                d = json.loads(self._cuerpo(limite).decode("utf-8"))
            except tareas.ErrorUsuario:
                raise
            except Exception:
                raise tareas.ErrorUsuario("Datos inválidos.")
            if not isinstance(d, dict):
                raise tareas.ErrorUsuario("Datos inválidos.")
            return d
        def opciones():
            try:
                return json.loads(unquote(self.headers.get("X-Opciones", "") or "{}"))
            except Exception:
                return {}
        rutas = {
            "/api/informe/leer": lambda: tareas.informe_leer(self._cuerpo(40_000_000), unquote(self.headers.get("X-Nombre", "") or "")[:200]),
            "/api/informe/generar": lambda: tareas.informe_generar(leer_json()),
            "/api/informe/abrir": lambda: tareas.abrir_carpeta("informe"),
            "/api/llamados/subir": lambda: tareas.llamados_subir(q.get("tipo"), self._cuerpo(40_000_000)),
            "/api/llamados/procesar": lambda: tareas.llamados_procesar(),
            "/api/llamados/guardar": lambda: tareas.llamados_guardar(leer_json()),
            "/api/llamados/anterior": lambda: tareas.llamados_anterior(self._cuerpo(40_000_000), unquote(self.headers.get("X-Nombre", "") or ""), q.get("confirmar") == "1"),
            "/api/llamados/reglas": lambda: tareas.reglas_cambiar(leer_json()),
            "/api/llamados/abrir": lambda: tareas.abrir_carpeta("llamados"),
            "/api/sistema/actualizar": lambda: tareas.actualizar(),
            "/api/remitos/conjuntos": lambda: tareas.conjunto_guardar(leer_json()),
            "/api/remitos/conjuntos/borrar": lambda: tareas.conjunto_borrar(leer_json()),
            "/api/catalogo/leer": lambda: tareas.catalogo_leer_excel(self._cuerpo(60_000_000), unquote(self.headers.get("X-Nombre", "") or "")[:200]),
            "/api/catalogo/agregar": lambda: tareas.catalogo_agregar(leer_json(30_000_000)),
            "/api/catalogo/producto": lambda: tareas.catalogo_producto(leer_json()),
            "/api/catalogo/borrar": lambda: tareas.catalogo_borrar(leer_json()),
            "/api/remitos/clientes": lambda: tareas.cliente_guardar(leer_json()),
            "/api/remitos/clientes/borrar": lambda: tareas.cliente_borrar(leer_json()),
            "/api/mantenimiento/subir": lambda: tareas.mantenimiento_subir(q.get("tipo"), self._cuerpo(60_000_000), unquote(self.headers.get("X-Nombre", "") or "")),
            "/api/mantenimiento/ruta": lambda: tareas.mantenimiento_ruta(leer_json()),
            "/api/mantenimiento/aceptar": lambda: tareas.mantenimiento_aceptar(leer_json()),
            "/api/mantenimiento/marca": lambda: tareas.mantenimiento_marca(leer_json()),
            "/api/mantenimiento/analizar": lambda: tareas.mantenimiento_analizar(leer_json()),
            "/api/mantenimiento/generar-excel": lambda: tareas.mantenimiento_excel(leer_json()),
            "/api/mantenimiento/abrir": lambda: tareas.abrir_carpeta("mantenimiento"),
            "/api/markdown/convertir": lambda: conversor.convertir(self._cuerpo(conversor.LIMITE), unquote(self.headers.get("X-Nombre", "") or "")[:200], opciones()),
            "/api/markdown/url": lambda: conversor.convertir_url(leer_json()),
            "/api/markdown/instalar": lambda: conversor.instalar_librerias(),
            "/api/markdown/ocr": lambda: conversor.ocr_instalar(),
        }
        if ruta not in rutas:
            return self._json(404, {"error": "no existe"})
        self._tarea(rutas[ruta])

    def do_PUT(self):
        ruta = urlparse(self.path).path
        rid = self._id(ruta)
        if rid is None:
            return self._json(404, {"error": "no existe"})
        if not self._autorizado():
            return
        try:
            n = int(self.headers.get("Content-Length", "0"))
            if n <= 0 or n > 2_000_000:
                raise ValueError("tamaño")
            item = json.loads(self.rfile.read(n).decode("utf-8"))
            if not isinstance(item, dict) or item.get("id") != rid:
                raise ValueError("formato")
        except Exception:
            return self._json(400, {"error": "datos inválidos"})
        with lock:
            estado["items"][rid] = item
            estado["version"] += 1
            guardar()
            v = estado["version"]
        self._json(200, {"version": v})

    def do_DELETE(self):
        ruta = urlparse(self.path).path
        rid = self._id(ruta)
        if rid is None:
            return self._json(404, {"error": "no existe"})
        if not self._autorizado():
            return
        with lock:
            estado["items"].pop(rid, None)
            estado["version"] += 1
            guardar()
            v = estado["version"]
        self._json(200, {"version": v})


def main():
    if not os.path.isfile(os.path.join(WEB, "index.html")):
        print("Falta la carpeta 'web' con index.html al lado de servidor.py.")
        sys.exit(1)
    cargar_opciones()
    cargar()
    try:
        srv = ThreadingHTTPServer(("0.0.0.0", PUERTO), Manejador)
    except OSError:
        print(f"El puerto {PUERTO} está ocupado. Cerrá la otra ventana del servidor o cambiá PUERTO en datos\\servidor.json.")
        sys.exit(1)
    urls = direcciones()
    print("=" * 62)
    print("  XIPAP · Herramientas internas — servidor funcionando")
    v = tareas.version()
    if v.get("git"):
        print(f"  Versión: {v['fecha']} ({v['commit']})")
    print("=" * 62)
    print(f"  En esta PC:      http://localhost:{PUERTO}")
    for u in urls:
        print(f"  En el celular:   {u}")
    print("  (el celular tiene que estar en el mismo Wi-Fi que esta PC)")
    print(f"  Datos guardados en: {ARCHIVO}")
    if CLAVE:
        print("  Acceso con clave: activado")
    instalando = componentes.revisar_librerias()["estado"] == "instalando"
    est = tareas.estado()
    for nombre, clave in (("Informe técnico", "informe"), ("Llamados preventivos", "llamados")):
        e = est[clave]
        falta = (["la plantilla"] if clave == "informe" and not e["plantilla"] else []) + e["faltan"]
        print(f"  {nombre}: " + ("listo" if not falta else "falta " + ", ".join(falta) +
                                 (" (se está instalando)" if instalando and e["faltan"] else " (ver LEEME)")))
    md = conversor.estado()
    print("  Convertir a Markdown: " + ("listo" if md["markitdown"] else "se está instalando" if instalando else
                                        "falta MarkItDown (necesita Python 3.10 o más nuevo)" if not md["python_ok"] else "falta MarkItDown")
          + (", con OCR" if md["markitdown"] and md["ocr"]["listo"] else ""))
    print("\n  No cierres esta ventana mientras se use. Para detener: Ctrl+C.")
    print("=" * 62)
    if ABRIR_NAVEGADOR:
        threading.Timer(1.0, lambda: webbrowser.open(f"http://localhost:{PUERTO}")).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("\nServidor detenido.")


if __name__ == "__main__":
    main()
