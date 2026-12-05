"""Pole Dance Rojas Sport — panel de inventario, alumnas y finanzas (v14).

Variables de entorno (en Render → Environment):
  APP_CLAVE              Clave para entrar a la app (si no existe, la app queda abierta).
  CLOUDINARY_CLOUD_NAME  ┐
  CLOUDINARY_API_KEY     ├ "Memoria" permanente: fotos y Excel se guardan en Cloudinary (gratis).
  CLOUDINARY_API_SECRET  ┘ Sin ellas todo se guarda en disco, que en Render gratis se borra.
"""
import os, io, re, glob, hashlib, hmac, time, datetime as dt
from contextlib import asynccontextmanager
import pandas as pd
import uvicorn
from fastapi import FastAPI, HTTPException, UploadFile, File, Request, Form
from fastapi.responses import HTMLResponse, FileResponse, JSONResponse, Response, RedirectResponse

BASE = os.path.dirname(os.path.abspath(__file__))
STATIC = os.path.join(BASE, "static")
EXCEL_PATH = os.path.join(BASE, "Control_Inventario_Pole_Dance.xlsx")
FOTOS_DIR = os.environ.get("FOTOS_DIR", os.path.join(STATIC, "fotos"))
os.makedirs(FOTOS_DIR, exist_ok=True)

CLAVE = os.environ.get("APP_CLAVE", "").strip()
# .strip(): quita espacios o saltos de línea que se cuelan al copiar y pegar las claves
CLD = tuple((os.environ.get(k) or "").strip().strip('"').strip("'") or None
            for k in ("CLOUDINARY_CLOUD_NAME", "CLOUDINARY_API_KEY", "CLOUDINARY_API_SECRET"))
USA_CLOUD = all(CLD)
# Carpeta "secreta" del Excel en Cloudinary (derivada del API secret: nadie más puede adivinar la ruta)
EXCEL_CLD = f"polesport/excel/{hashlib.sha1((CLD[2] or '').encode()).hexdigest()[:20]}" if USA_CLOUD else ""
_cache = {"mtime": None, "data": None}
CO = dt.timezone(dt.timedelta(hours=-5))  # hora de Colombia (Render trabaja en UTC)
_estado = {"excel_origen": "local", "excel_fecha": None}


# =====================================================================  Cloudinary
# Conexión con la librería estándar de Python (no depende de "requests").
import json as _json, base64 as _b64, uuid as _uuid, urllib.request as _ur, urllib.parse as _up, urllib.error as _ue


class _Resp:
    def __init__(self, status, body):
        self.status_code, self.content = status, body
        self.ok = 200 <= status < 300
        self.text = body.decode("utf-8", "replace")

    def json(self):
        return _json.loads(self.content)


def _http(metodo, url, params=None, data=None, files=None, auth=None, timeout=60):
    if params:
        url += "?" + _up.urlencode(params)
    headers, body = {}, None
    if files:
        limite = _uuid.uuid4().hex
        partes = []
        for k, v in (data or {}).items():
            partes.append(f'--{limite}\r\nContent-Disposition: form-data; name="{k}"\r\n\r\n{v}\r\n'.encode())
        for k, (nombre, contenido) in files.items():
            partes.append(f'--{limite}\r\nContent-Disposition: form-data; name="{k}"; filename="{nombre}"\r\n'
                          f'Content-Type: application/octet-stream\r\n\r\n'.encode() + contenido + b"\r\n")
        body = b"".join(partes) + f"--{limite}--\r\n".encode()
        headers["Content-Type"] = f"multipart/form-data; boundary={limite}"
    elif data is not None:
        body = _up.urlencode(data).encode()
        headers["Content-Type"] = "application/x-www-form-urlencoded"
    if auth:
        headers["Authorization"] = "Basic " + _b64.b64encode(f"{auth[0]}:{auth[1]}".encode()).decode()
    req = _ur.Request(url, data=body, headers=headers, method=metodo)
    try:
        with _ur.urlopen(req, timeout=timeout) as r:
            return _Resp(r.status, r.read())
    except _ue.HTTPError as e:
        return _Resp(e.code, e.read())
def _firma(params):
    base = "&".join(f"{k}={v}" for k, v in sorted(params.items()))
    return hashlib.sha1((base + CLD[2]).encode()).hexdigest()


def _cld_post(tipo, accion, params, files=None):
    params = {**params, "timestamp": int(time.time())}
    r = _http("POST", f"https://api.cloudinary.com/v1_1/{CLD[0]}/{tipo}/{accion}",
                      data={**params, "api_key": CLD[1], "signature": _firma(params)}, files=files, timeout=60)
    if not r.ok:
        if "Invalid Signature" in r.text or r.status_code == 401:
            raise HTTPException(502, "Cloudinary rechazó la clave: revisa CLOUDINARY_API_SECRET en Render (cópiala de nuevo con el botón 📋).")
        raise HTTPException(502, "Error con Cloudinary: " + r.text[:200])
    return r.json()


def excel_a_nube(data: bytes):
    """Guarda el Excel como 'actual' y además una copia de respaldo con fecha."""
    if not USA_CLOUD:
        return
    sello = dt.datetime.now(CO).strftime("%Y-%m-%d_%H%M%S")
    for pid in (f"{EXCEL_CLD}/actual.xlsx", f"{EXCEL_CLD}/respaldos/{sello}.xlsx"):
        _cld_post("raw", "upload", {"public_id": pid, "overwrite": "true", "invalidate": "true"},
                  files={"file": ("excel.xlsx", data)})


def excel_desde_nube():
    """Al arrancar, trae el último Excel guardado en Cloudinary (si existe)."""
    if not USA_CLOUD:
        return
    try:
        r = _http("GET", f"https://api.cloudinary.com/v1_1/{CLD[0]}/resources/raw/upload/{EXCEL_CLD}/actual.xlsx",
                         auth=(CLD[1], CLD[2]), timeout=30)
        if not r.ok:
            return  # todavía no se ha subido ningún Excel: se usa el del repositorio
        info = r.json()
        x = _http("GET", info["secure_url"], timeout=60)  # URL con versión: siempre la última
        if x.ok and x.content[:2] == b"PK":
            with open(EXCEL_PATH, "wb") as f:
                f.write(x.content)
            try:  # el archivo queda con la fecha real en que se subió (no la del reinicio)
                t = dt.datetime.fromisoformat(info["created_at"].replace("Z", "+00:00")).timestamp()
                os.utime(EXCEL_PATH, (t, t))
            except Exception:
                pass
            _estado.update(excel_origen="nube", excel_fecha=info.get("created_at"))
    except Exception as e:  # sin internet o Cloudinary caído: seguimos con el Excel local
        print("No se pudo traer el Excel de Cloudinary:", e)


@asynccontextmanager
async def inicio(app):
    excel_desde_nube()
    ajustes_desde_nube()
    yield

app = FastAPI(title="Pole Dance Rojas Sport", version="14.2.0", lifespan=inicio)


# =====================================================================  Clave de acceso
def _token():
    return hmac.new(CLAVE.encode(), b"polesport-sesion", hashlib.sha256).hexdigest()


PUBLICAS = ("/login", "/icono/", "/manifest.webmanifest", "/sw.js", "/favicon.ico", "/logo.png")


@app.middleware("http")
async def proteger(request: Request, call_next):
    p = request.url.path
    if not CLAVE or p.startswith(PUBLICAS) or hmac.compare_digest(request.cookies.get("sesion", ""), _token()):
        return await call_next(request)
    if p == "/":
        return RedirectResponse("/login")
    return JSONResponse({"detail": "Sesión vencida: vuelve a entrar con la clave."}, status_code=401)


@app.get("/login", response_class=HTMLResponse)
def login_form(error: int = 0):
    return LOGIN.replace("{{ERROR}}", '<p class="er">Clave incorrecta</p>' if error else "")


@app.post("/login")
def login(clave: str = Form(...)):
    if not CLAVE or not hmac.compare_digest(clave.strip(), CLAVE):
        time.sleep(1)
        return RedirectResponse("/login?error=1", status_code=303)
    r = RedirectResponse("/", status_code=303)
    r.set_cookie("sesion", _token(), max_age=60 * 60 * 24 * 180, httponly=True, samesite="lax",
                 secure=os.environ.get("RENDER") is not None)
    return r


@app.get("/salir")
def salir():
    r = RedirectResponse("/login" if CLAVE else "/")
    r.delete_cookie("sesion")
    return r


# =====================================================================  Excel
def limpio(v):
    if v is None or (isinstance(v, float) and v != v):
        return None
    if isinstance(v, (pd.Timestamp, dt.datetime, dt.date)):
        return str(v)[:10]
    if isinstance(v, dt.time):  # una fecha vacía o en 0 que Excel guarda como hora
        return None
    if hasattr(v, "item"):
        v = v.item()
    return None if (isinstance(v, float) and v != v) else v


def leer_excel():
    """Lee TODAS las hojas (valores calculados). Nunca modifica el Excel."""
    m = os.path.getmtime(EXCEL_PATH)
    if _cache["mtime"] == m:
        return _cache["data"]
    hojas = {}
    libres = ("contable", "dashboard", "dinámico", "dinamico", "configuraci")
    for nombre, df in pd.read_excel(EXCEL_PATH, sheet_name=None, header=None).items():
        df = df.dropna(how="all").dropna(axis=1, how="all")
        filas = [[limpio(x) for x in r] for r in df.values.tolist()]
        if any(k in nombre.lower() for k in libres):
            hojas[nombre] = {"libre": True, "cols": [], "filas": filas}
        elif filas:
            hojas[nombre] = {"libre": False, "cols": [str(c) for c in filas[0]], "filas": filas[1:]}
    _cache.update(mtime=m, data=hojas)
    return hojas


@app.get("/api/datos")
def datos():
    if not os.path.exists(EXCEL_PATH):
        raise HTTPException(404, "No se encuentra el Excel. Súbelo con el botón ⬆️ Excel.")
    return JSONResponse({"hojas": leer_excel()}, headers=SIN_CACHE)


SIN_CACHE = {"Cache-Control": "no-store, max-age=0"}  # el teléfono siempre pide la última versión
_ping = {}


def prueba_nube():
    """Comprueba con Cloudinary si el API Key y el API Secret son correctos (sin mostrarlos)."""
    if not USA_CLOUD:
        return None
    if time.time() - _ping.get("t", 0) < 300:
        return _ping["r"]
    try:
        r = _http("GET", f"https://api.cloudinary.com/v1_1/{CLD[0]}/ping", auth=(CLD[1], CLD[2]), timeout=20)
        res = {"ok": r.ok, "codigo": r.status_code, "detalle": "" if r.ok else r.text[:160]}
    except Exception as e:
        res = {"ok": False, "codigo": 0, "detalle": str(e)[:160]}
    # pistas para comparar con Cloudinary sin revelar la clave completa
    res.update(cloud=CLD[0], key_final=CLD[1][-4:], secret_largo=len(CLD[2]), secret_final=CLD[2][-3:])
    _ping.update(t=time.time(), r=res)
    return res


@app.get("/api/estado")
def estado():
    hay = os.path.exists(EXCEL_PATH)
    return JSONResponse({"memoria": "nube" if USA_CLOUD else "temporal", "clave": bool(CLAVE), "nube": prueba_nube(), **_estado,
            "version": os.path.getmtime(EXCEL_PATH) if hay else None,
            "excel_modificado": dt.datetime.fromtimestamp(os.path.getmtime(EXCEL_PATH), CO).strftime("%Y-%m-%d %H:%M")
            if hay else None}, headers=SIN_CACHE)


@app.post("/subir-excel")
async def subir_excel(archivo: UploadFile = File(...)):
    if not archivo.filename.lower().endswith(".xlsx"):
        raise HTTPException(400, "Sube un archivo .xlsx")
    data = await archivo.read()
    _guardar_excel(data)
    return {"ok": True, "guardado_en_nube": USA_CLOUD}


def _guardar_excel(data: bytes):
    """Valida el Excel, lo guarda en la nube (con respaldo) y luego reemplaza el archivo local."""
    try:  # validar antes de reemplazar: así un archivo dañado nunca borra los datos buenos
        hojas = pd.read_excel(io.BytesIO(data), sheet_name=None, header=None)
        if not any("ingresos" in n.lower() for n in hojas):
            raise ValueError("no tiene la hoja de Ingresos")
    except Exception as e:
        raise HTTPException(400, f"Ese Excel no se puede leer ({e}).")
    excel_a_nube(data)  # primero la nube: si falla, no se cambia nada y se avisa del error
    tmp = EXCEL_PATH + ".tmp"
    with open(tmp, "wb") as f:
        f.write(data)
    os.replace(tmp, EXCEL_PATH)  # reemplazo de una sola vez: nadie descarga un archivo a medio escribir
    _cache["mtime"] = None
    _estado.update(excel_origen="nube" if USA_CLOUD else "local", excel_fecha=dt.datetime.now().isoformat())


@app.get("/descargar-excel")
def descargar_excel():
    if not os.path.exists(EXCEL_PATH):
        raise HTTPException(404, "El Excel no existe")
    fecha = dt.datetime.fromtimestamp(os.path.getmtime(EXCEL_PATH), CO).strftime("%Y-%m-%d_%H%M")
    return FileResponse(EXCEL_PATH, filename=f"Control_Inventario_Pole_Dance_{fecha}.xlsx", headers=SIN_CACHE)


# =====================================================================  Respaldos del Excel (v14)
def _cld_raw_lista(prefijo):
    out, cursor = [], None
    while True:
        p = {"prefix": prefijo, "max_results": 500}
        if cursor:
            p["next_cursor"] = cursor
        r = _http("GET", f"https://api.cloudinary.com/v1_1/{CLD[0]}/resources/raw/upload", params=p,
                  auth=(CLD[1], CLD[2]), timeout=30)
        if not r.ok:
            raise HTTPException(502, "No se pudo leer la lista de respaldos en Cloudinary: " + r.text[:150])
        j = r.json()
        out += j.get("resources", [])
        cursor = j.get("next_cursor")
        if not cursor:
            return out


@app.get("/api/respaldos")
def lista_respaldos():
    if not USA_CLOUD:
        return JSONResponse({"nube": False, "lista": []}, headers=SIN_CACHE)
    lista = [{"id": x["public_id"].rsplit("/", 1)[1], "bytes": x.get("bytes", 0), "fecha": x.get("created_at")}
             for x in _cld_raw_lista(f"{EXCEL_CLD}/respaldos/")]
    lista.sort(key=lambda x: x["fecha"] or "", reverse=True)
    return JSONResponse({"nube": True, "lista": lista}, headers=SIN_CACHE)


def _respaldo_bytes(nombre: str) -> bytes:
    if not USA_CLOUD:
        raise HTTPException(400, "Los respaldos necesitan Cloudinary activo")
    if not re.fullmatch(r"[\w-]+\.xlsx", nombre):
        raise HTTPException(400, "Nombre de respaldo inválido")
    r = _http("GET", f"https://api.cloudinary.com/v1_1/{CLD[0]}/resources/raw/upload/{EXCEL_CLD}/respaldos/{nombre}",
              auth=(CLD[1], CLD[2]), timeout=30)
    if not r.ok:
        raise HTTPException(404, "Ese respaldo no existe")
    x = _http("GET", r.json()["secure_url"], timeout=60)
    if not (x.ok and x.content[:2] == b"PK"):
        raise HTTPException(502, "No se pudo descargar el respaldo")
    return x.content


@app.get("/respaldo/{nombre}")
def bajar_respaldo(nombre: str):
    return Response(_respaldo_bytes(nombre),
                    media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f'attachment; filename="Respaldo_{nombre}"', **SIN_CACHE})


@app.post("/api/respaldos/{nombre}/restaurar")
def restaurar_respaldo(nombre: str):
    _guardar_excel(_respaldo_bytes(nombre))  # queda también como respaldo nuevo: nada se pierde
    return {"ok": True}


# =====================================================================  Ajustes compartidos (meta del mes, mensajes de WhatsApp)
AJ_LOCAL = os.path.join(BASE, "ajustes.json")
_ajustes = {}


def ajustes_desde_nube():
    try:
        if os.path.exists(AJ_LOCAL):
            with open(AJ_LOCAL, encoding="utf-8") as f:
                _ajustes.update(_json.load(f))
    except Exception:
        pass
    if not USA_CLOUD:
        return
    try:
        r = _http("GET", f"https://api.cloudinary.com/v1_1/{CLD[0]}/resources/raw/upload/{EXCEL_CLD}/ajustes.json",
                  auth=(CLD[1], CLD[2]), timeout=20)
        if r.ok:
            x = _http("GET", r.json()["secure_url"], timeout=20)
            if x.ok:
                _ajustes.update(x.json())
    except Exception as e:
        print("No se pudieron traer los ajustes de Cloudinary:", e)


@app.get("/api/ajustes")
def ver_ajustes():
    return JSONResponse(_ajustes, headers=SIN_CACHE)


@app.post("/api/ajustes")
async def guardar_ajustes(request: Request):
    try:
        body = await request.json()
        nuevo = dict(_ajustes)
        if "meta" in body:
            nuevo["meta"] = max(0.0, float(body["meta"] or 0))
        if "dias_alerta" in body:
            nuevo["dias_alerta"] = min(365, max(7, int(body["dias_alerta"])))
        for k in ("msg_cobro", "msg_regreso"):
            if k in body:
                nuevo[k] = str(body[k]).strip()[:600]
    except Exception:
        raise HTTPException(400, "Datos inválidos")
    data = _json.dumps(nuevo, ensure_ascii=False).encode()
    if USA_CLOUD:
        _cld_post("raw", "upload", {"public_id": f"{EXCEL_CLD}/ajustes.json", "overwrite": "true", "invalidate": "true"},
                  files={"file": ("ajustes.json", data)})
    with open(AJ_LOCAL, "wb") as f:
        f.write(data)
    _ajustes.clear()
    _ajustes.update(nuevo)
    return nuevo


# =====================================================================  Fotos (productos ENT-xxx y alumnas A-xxx)
def _pid(pid):
    pid = re.sub(r"[^A-Za-z0-9_-]", "", pid)
    if not pid:
        raise HTTPException(400, "ID inválido")
    return pid


def _jpeg(data: bytes) -> bytes:
    """Reduce la foto a máx. 1200px (JPEG) para ahorrar espacio."""
    try:
        from PIL import Image, ImageOps
    except ImportError:
        return data
    try:
        img = ImageOps.exif_transpose(Image.open(io.BytesIO(data))).convert("RGB")
    except Exception:
        raise HTTPException(400, "Imagen no válida")
    img.thumbnail((1200, 1200))
    buf = io.BytesIO()
    img.save(buf, "JPEG", quality=85)
    return buf.getvalue()


@app.get("/api/fotos")
def lista_fotos():
    if USA_CLOUD:
        ids, cursor = {}, None
        while True:
            p = {"prefix": "polesport/", "max_results": 500}
            if cursor:
                p["next_cursor"] = cursor
            try:
                r = _http("GET", f"https://api.cloudinary.com/v1_1/{CLD[0]}/resources/image/upload",
                          params=p, auth=(CLD[1], CLD[2]), timeout=30)
            except Exception as e:
                print("No se pudo listar fotos:", e)
                return ids
            if not r.ok:
                return ids
            j = r.json()
            ids.update({x["public_id"].split("/", 1)[1]: x["version"] for x in j.get("resources", [])
                        if x["public_id"].count("/") == 1})
            cursor = j.get("next_cursor")
            if not cursor:
                return ids
    return {os.path.splitext(f)[0]: int(os.path.getmtime(os.path.join(FOTOS_DIR, f)))
            for f in os.listdir(FOTOS_DIR) if f.endswith(".jpg")}


@app.get("/foto/{pid}")
def ver_foto(pid: str, w: int = 0, v: int = 0):
    pid = _pid(pid)
    if USA_CLOUD:
        t = f"c_fill,g_auto,w_{w},h_{w},q_auto,f_auto/" if w else "q_auto,f_auto/"
        return RedirectResponse(f"https://res.cloudinary.com/{CLD[0]}/image/upload/{t}v{v or 1}/polesport/{pid}")
    ruta = os.path.join(FOTOS_DIR, pid + ".jpg")
    if not os.path.exists(ruta):
        raise HTTPException(404, "Sin foto")
    return FileResponse(ruta, media_type="image/jpeg")


@app.post("/fotos/{pid}")
async def subir_foto(pid: str, archivo: UploadFile = File(...)):
    pid = _pid(pid)
    data = await archivo.read()
    if len(data) > 25 * 1024 * 1024:
        raise HTTPException(413, "Foto demasiado grande")
    data = _jpeg(data)
    if USA_CLOUD:
        j = _cld_post("image", "upload", {"public_id": f"polesport/{pid}", "overwrite": "true", "invalidate": "true"},
                      files={"file": (pid + ".jpg", data)})
        return {"ok": True, "v": j.get("version", 1)}
    with open(os.path.join(FOTOS_DIR, pid + ".jpg"), "wb") as f:
        f.write(data)
    return {"ok": True, "v": int(time.time())}


@app.delete("/fotos/{pid}")
def borrar_foto(pid: str):
    pid = _pid(pid)
    if USA_CLOUD:
        _cld_post("image", "destroy", {"public_id": f"polesport/{pid}", "invalidate": "true"})
    else:
        ruta = os.path.join(FOTOS_DIR, pid + ".jpg")
        if os.path.exists(ruta):
            os.remove(ruta)
    return {"ok": True}


# =====================================================================  Logo e ícono de la app (PWA)
def _archivo(*patrones):
    for d in (STATIC, BASE):
        for pat in patrones:
            for f in sorted(glob.glob(os.path.join(d, pat))):
                if f.lower().endswith((".png", ".jpg", ".jpeg", ".webp")):
                    return f
    return None


def _icono_png(n: int, margen: float) -> bytes:
    from PIL import Image
    src = _archivo("icono*", "[Ll]ogo*")
    if not src:
        raise HTTPException(404, "Pon el logo en static/icono.png")
    img = Image.open(src).convert("RGBA")
    bb = img.getchannel("A").getbbox()
    if bb:
        img = img.crop(bb)  # quita el borde transparente para que el logo se vea grande
    lado = int(n * margen)
    img.thumbnail((lado, lado), Image.LANCZOS)
    fondo = Image.new("RGBA", (n, n), (255, 255, 255, 255))
    fondo.paste(img, ((n - img.width) // 2, (n - img.height) // 2), img)
    buf = io.BytesIO()
    fondo.convert("RGB").save(buf, "PNG", optimize=True)
    return buf.getvalue()


_iconos = {}


@app.get("/icono/{nombre}.png")
def icono(nombre: str):
    # 1) íconos ya hechos en static/iconos (no necesitan nada en el servidor)
    m = re.fullmatch(r"(m?)(\d{2,4})", nombre)
    if not m or not 16 <= int(m.group(2)) <= 1024:
        raise HTTPException(404)
    if nombre in ICONOS:  # íconos incluidos dentro de este archivo
        return Response(_icono_incluido(nombre), media_type="image/png", headers={"Cache-Control": "public, max-age=86400"})
    hecho = os.path.join(STATIC, "iconos", nombre + ".png")
    if os.path.exists(hecho):
        return FileResponse(hecho, media_type="image/png", headers={"Cache-Control": "public, max-age=86400"})
    # 2) si no existe ese tamaño, se intenta generar; y si falla, se entrega el logo tal cual
    try:
        if nombre not in _iconos:
            _iconos[nombre] = _icono_png(int(m.group(2)), 0.62 if m.group(1) else 0.86)
        return Response(_iconos[nombre], media_type="image/png", headers={"Cache-Control": "public, max-age=86400"})
    except Exception as e:
        print("No se pudo generar el ícono:", repr(e))
        f = _archivo("icono*", "logo*", "[Ll]ogo*")
        if not f:
            raise HTTPException(404, "Falta el logo")
        return FileResponse(f)


@app.get("/favicon.ico")
def favicon():
    return icono("192")


@app.get("/logo.png")
def logo():
    f = _archivo("logo*", "[Ll]ogo*")
    if not f:
        raise HTTPException(404)
    return FileResponse(f, headers={"Cache-Control": "public, max-age=86400"})


@app.get("/manifest.webmanifest")
def manifest():
    return JSONResponse({
        "id": "/", "name": "Pole Dance Rojas Sport", "short_name": "Rojas Sport",
        "description": "Inventario, alumnas y finanzas de la academia",
        "start_url": "/", "scope": "/", "display": "standalone", "orientation": "any",
        "background_color": "#070b24", "theme_color": "#070b24", "lang": "es-CO",
        "icons": [
            {"src": "/icono/192.png?v=3", "sizes": "192x192", "type": "image/png", "purpose": "any"},
            {"src": "/icono/512.png?v=3", "sizes": "512x512", "type": "image/png", "purpose": "any"},
            {"src": "/icono/m192.png?v=3", "sizes": "192x192", "type": "image/png", "purpose": "maskable"},
            {"src": "/icono/m512.png?v=3", "sizes": "512x512", "type": "image/png", "purpose": "maskable"},
        ]}, media_type="application/manifest+json")


@app.get("/sw.js")
def sw():
    # Guarda la última versión de la app y de los datos: si no hay internet, abre con lo último que vio.
    js = """const C='rojas-v22';
self.addEventListener('install',e=>self.skipWaiting());
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(x=>x!==C).map(x=>caches.delete(x))))));
self.addEventListener('fetch',e=>{const u=new URL(e.request.url);
 if(e.request.method!=='GET'||u.origin!==location.origin||u.pathname.startsWith('/foto'))return;
 e.respondWith(fetch(e.request).then(r=>{if(r.ok&&!r.redirected){const c=r.clone();caches.open(C).then(x=>x.put(e.request,c))}return r})
 .catch(()=>caches.match(e.request)))});"""
    return Response(js, media_type="application/javascript", headers={"Cache-Control": "no-cache"})


@app.get("/", response_class=HTMLResponse)
def interfaz():
    return HTML


HEAD = '''<meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">
<title>Pole Dance Rojas Sport</title>
<link rel="manifest" href="/manifest.webmanifest"><meta name="theme-color" content="#070b24">
<link rel="icon" type="image/png" sizes="192x192" href="/icono/192.png?v=3"><link rel="icon" href="/favicon.ico">
<link rel="apple-touch-icon" sizes="180x180" href="/icono/180.png?v=3">
<meta name="apple-mobile-web-app-capable" content="yes"><meta name="mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-title" content="Rojas Sport">
<meta name="apple-mobile-web-app-status-bar-style" content="black-translucent">'''

LOGIN = '''<!DOCTYPE html><html lang="es"><head>''' + HEAD + '''<style>
*{box-sizing:border-box;margin:0;font-family:system-ui,-apple-system,"Segoe UI",sans-serif}
body{min-height:100vh;display:grid;place-items:center;background:linear-gradient(135deg,#070b24,#0f1a4a 55%,#123a3a);padding:20px}
form{background:#fff;border-radius:24px;padding:32px 28px;width:100%;max-width:340px;text-align:center;box-shadow:0 20px 50px -10px #000a}
img{width:120px;margin-bottom:18px}h1{font-size:1.1rem;color:#1e1b4b;margin-bottom:18px}
input{width:100%;padding:13px 16px;border:1.5px solid #cbd5e1;border-radius:14px;font-size:1rem;margin-bottom:12px;outline:none}
input:focus{border-color:#22a94b}button{width:100%;padding:13px;border:0;border-radius:14px;font-weight:700;font-size:1rem;color:#fff;
background:linear-gradient(135deg,#22a94b,#1e3a8a);cursor:pointer}.er{color:#dc2626;font-size:.85rem;margin-bottom:10px}
</style></head><body><form method="post" action="/login"><img src="/logo.png" alt="Rojas Sport"><h1>Panel de la academia</h1>
{{ERROR}}<input type="password" name="clave" placeholder="Clave" autofocus autocomplete="current-password" required>
<button>Entrar</button></form></body></html>'''

HTML = r'''<!DOCTYPE html><html lang="es"><head>''' + HEAD + r'''<style>
:root{--p:#22a94b;--a:#1e3a8a;--ok:#10b981;--bad:#ef4444;--warn:#f59e0b;--tx:#1e1b4b;--mu:#64748b}
*{box-sizing:border-box;margin:0;padding:0;font-family:system-ui,-apple-system,"Segoe UI",sans-serif}
body{background:linear-gradient(135deg,#070b24,#0f1a4a 55%,#123a3a) fixed;min-height:100vh;color:var(--tx);
padding:env(safe-area-inset-top) 12px 40px}
.w{max-width:1100px;margin:0 auto}
header{display:flex;align-items:center;gap:14px;padding:16px 4px;color:#fff;flex-wrap:wrap}
header img{width:56px;height:56px;border-radius:14px;object-fit:contain;background:#fff;padding:4px;box-shadow:0 0 20px #22c55e55}
header h1{font-size:1.25rem;font-weight:800;background:linear-gradient(135deg,#fff,#86efac,#22c55e);-webkit-background-clip:text;-webkit-text-fill-color:transparent}
header small{color:#cbd5e1;display:block}.sp{flex:1}.acc{display:flex;gap:8px;flex-wrap:wrap}
.bt{background:#ffffff22;color:#fff;border:1px solid #ffffff44;padding:8px 14px;border-radius:30px;font-weight:600;font-size:.8rem;cursor:pointer;text-decoration:none;display:inline-block}
.mem{font-size:.72rem;padding:4px 10px;border-radius:20px;font-weight:700;margin-top:4px;display:inline-block}
.mem.ok{background:#14532d;color:#bbf7d0}.mem.no{background:#7c2d12;color:#fed7aa;cursor:help}
nav{display:flex;gap:6px;overflow-x:auto;padding:6px;background:#00000040;border-radius:40px;margin-bottom:18px;position:sticky;top:0;z-index:5;backdrop-filter:blur(8px)}
nav button{border:0;background:none;color:#a5b4c8;padding:10px 16px;border-radius:30px;font-weight:700;font-size:.85rem;white-space:nowrap;cursor:pointer}
nav button.on{background:linear-gradient(135deg,var(--p),var(--a));color:#fff}
.g{display:grid;gap:14px}.k{grid-template-columns:repeat(auto-fit,minmax(150px,1fr));margin-bottom:16px}
.c2{grid-template-columns:repeat(auto-fit,minmax(310px,1fr))}
.card{background:#fffffff5;border-radius:18px;padding:18px;box-shadow:0 10px 30px -8px #0006}
.kpi{cursor:pointer;text-align:center;transition:.2s}.kpi:hover{transform:translateY(-3px)}
.kpi h4{font-size:.7rem;text-transform:uppercase;letter-spacing:.6px;color:var(--mu)}
.kpi b{font-size:1.45rem;display:block;margin-top:4px}
.card h3{font-size:1rem;margin-bottom:12px}
.br{display:flex;align-items:center;gap:8px;margin:7px 0;font-size:.82rem;cursor:pointer;border-radius:8px;padding:2px}
.br:hover{background:#f0fdf4}.br span:first-child{width:38%;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.br i{display:block;height:14px;border-radius:7px;background:linear-gradient(90deg,var(--p),var(--a));min-width:3px}
.br em{font-style:normal;font-weight:700;margin-left:auto;white-space:nowrap}
.mes{display:flex;align-items:flex-end;gap:10px;height:170px;padding-top:10px;overflow-x:auto}
.mes div{flex:1;min-width:54px;text-align:center;font-size:.7rem}.mes .bb{display:flex;align-items:flex-end;gap:3px;height:130px;justify-content:center}
.mes .bb i{width:20px;border-radius:5px 5px 0 0}
.tb{display:flex;gap:10px;flex-wrap:wrap;margin-bottom:12px}
.tb input,.tb select{padding:10px 14px;border:1.5px solid #cbd5e1;border-radius:30px;font-size:.9rem;background:#f8fafc;outline:none;flex:1;min-width:150px}
.tw{overflow:auto;max-height:68vh;border:1px solid #e2e8f0;border-radius:12px}
table{border-collapse:collapse;width:100%;background:#fff}
th{position:sticky;top:0;background:#f8fafc;font-size:.7rem;text-transform:uppercase;color:#475569;padding:10px 12px;text-align:left;cursor:pointer;white-space:nowrap;border-bottom:1px solid #e2e8f0;z-index:1}
td{padding:8px 12px;border-bottom:1px solid #f1f5f9;font-size:.85rem;white-space:nowrap}
tr:hover td{background:#f0fdf4}
.chip{padding:3px 10px;border-radius:20px;font-size:.72rem;font-weight:700;background:#dcfce7;color:#166534}
.chip.r{background:#fee2e2;color:#991b1b}.chip.a{background:#fef3c7;color:#92400e}
.neg{color:var(--bad);font-weight:700}.pos{color:var(--ok);font-weight:700}
.mu{color:var(--mu);font-size:.8rem;margin:8px 2px}.more{width:100%;margin-top:10px;padding:10px;border:1.5px dashed #cbd5e1;border-radius:10px;background:#f8fafc;cursor:pointer;font-weight:700;color:var(--mu)}
.av{width:44px;height:44px;border-radius:10px;object-fit:cover;cursor:zoom-in;background:#f1f5f9}
.prog{height:16px;border-radius:9px;background:#e2e8f0;overflow:hidden}.prog i{display:block;height:100%;border-radius:9px;background:linear-gradient(90deg,var(--p),var(--a))}
.kpi small{display:block;margin-top:2px}
.cont .ln{display:flex;justify-content:space-between;gap:14px;align-items:flex-start;padding:11px 2px;border-bottom:1px solid #f1f5f9}
.cont .ln span{font-size:.9rem;font-weight:600}.cont .ln small,.cont .nt{display:block;color:var(--mu);font-size:.75rem;margin-top:3px;line-height:1.35}
.cont .ln b{font-size:1rem;white-space:nowrap}.cont .tot{border-bottom:0;border-top:2px solid var(--tx);margin-top:4px;background:#f8fafc;border-radius:8px;padding:12px 8px}
.cont .tot span{font-weight:800}.cont .tot b{font-size:1.1rem}.cont .nt{padding:0 8px 6px}
.res{display:flex;flex-wrap:wrap;gap:6px;align-items:center;margin:0 0 12px}.res .sp{flex:1}.chip.g{background:#e0e7ff;color:#1e3a8a}
.lnk{border:0;background:none;color:var(--a);font-weight:700;cursor:pointer;font-size:.8rem;padding:4px 6px}
.cards{display:grid;gap:10px;grid-template-columns:repeat(auto-fill,minmax(260px,1fr))}
.it{border:1px solid #e2e8f0;border-radius:14px;padding:12px;display:flex;gap:10px;background:#fff}.itb{min-width:0;flex:1}
.itb>div:first-child{margin-bottom:6px;font-size:.92rem}
.it dl{display:grid;gap:3px;margin:0}.it dl div{display:flex;justify-content:space-between;gap:10px;font-size:.8rem;border-bottom:1px dashed #f1f5f9;padding:2px 0}
.it dt{color:var(--mu)}.it dd{margin:0;text-align:right;overflow-wrap:anywhere}
table.bal td,table.bal th{text-align:right}table.bal td:first-child,table.bal th:first-child{text-align:left}
table.bal .e{background:#ecfdf3;font-weight:700}table.bal .s{background:#fef2f2;font-weight:700}table.bal .iv{background:#f5f3ff;color:#6d28d9;font-style:italic}table.bal .b{background:#eff6ff;font-weight:700}
.seg{border:1.5px solid #cbd5e1;background:#f8fafc;border-radius:30px;padding:8px 14px;font-weight:700;cursor:pointer;color:var(--tx)}.seg.on{background:linear-gradient(135deg,var(--p),var(--a));color:#fff;border-color:transparent}
table.bal .tt td{font-weight:800;border-top:2px solid var(--tx);background:#f8fafc}
.fade{animation:fd .25s ease}@keyframes fd{from{opacity:0;transform:translateY(6px)}to{opacity:1;transform:none}}
.seg.sm{padding:6px 11px;font-size:.75rem}.segs{display:flex;gap:4px;flex-wrap:wrap}
.fpanel{display:grid;grid-template-columns:repeat(auto-fill,minmax(140px,1fr));gap:10px;background:#f8fafc;border:1px solid #e2e8f0;border-radius:14px;padding:12px;margin-bottom:12px}
.fsel{display:flex;flex-direction:column;gap:4px;font-size:.72rem;font-weight:700;color:var(--mu);text-transform:uppercase;letter-spacing:.4px}
.fsel select{padding:9px 10px;border:1.5px solid #cbd5e1;border-radius:10px;font-size:.85rem;background:#fff;text-transform:none;letter-spacing:0;color:var(--tx)}
.act{display:flex;flex-wrap:wrap;gap:6px;margin-bottom:10px}.act a{cursor:pointer;margin-left:4px;font-weight:800}
.fbt{display:flex;gap:5px;align-items:center}.fbt .chip{cursor:pointer;padding:5px 8px}.chip.cam{background:#dbeafe;color:#1e3a8a}
.monto{white-space:nowrap;font-weight:800;color:var(--ok)}.monto.neg{color:var(--bad)}.ith{display:flex;justify-content:space-between;gap:8px;margin-bottom:6px;font-size:.92rem}
.it{transition:.2s}.it:hover{box-shadow:0 8px 20px -10px #1e3a8a55;transform:translateY(-2px)}
.gal{display:grid;grid-template-columns:repeat(auto-fill,minmax(160px,1fr));gap:12px}
.gi{background:#fff;border:1px solid #e2e8f0;border-radius:16px;overflow:hidden;display:flex;flex-direction:column;transition:.2s}
.gi:hover{transform:translateY(-3px);box-shadow:0 14px 28px -14px #1e3a8a66}
.gph{position:relative;aspect-ratio:1;background:linear-gradient(135deg,#f1f5f9,#e0e7ff)}.gph img{width:100%;height:100%;object-fit:cover;cursor:zoom-in;display:block}
.noph{height:100%;display:flex;flex-direction:column;align-items:center;justify-content:center;font-size:2.4rem;opacity:.55}.noph small{font-size:.75rem;font-weight:700;color:var(--mu)}
.badge{position:absolute;top:8px;left:8px;background:#dcfce7;color:#166534;font-size:.7rem;font-weight:800;padding:4px 9px;border-radius:20px}
.badge.r{background:#fee2e2;color:#991b1b}.badge.a{background:#fef3c7;color:#92400e}
.code{position:absolute;top:8px;right:8px;background:#0f172acc;color:#fff;font-size:.7rem;font-weight:800;padding:4px 8px;border-radius:8px}
.gb{padding:10px 12px 12px;display:flex;flex-direction:column;gap:4px;flex:1}.gb b{font-size:.85rem;line-height:1.25}.gb small{color:var(--mu);font-size:.75rem}
.gf{display:flex;justify-content:space-between;align-items:center;margin-top:auto;padding-top:6px}
.lb{position:fixed;inset:0;background:#000d;display:flex;align-items:center;justify-content:center;z-index:99;padding:20px;animation:fd .2s}
.lb figure{margin:0;max-width:100%;max-height:100%;display:flex;flex-direction:column;align-items:center;gap:10px}.lb img{max-width:100%;max-height:80vh;border-radius:14px}
.lb figcaption{color:#fff;font-size:.9rem}.lb>button{position:absolute;top:14px;right:14px;border:0;background:#ffffff22;color:#fff;font-size:1.2rem;width:40px;height:40px;border-radius:50%;cursor:pointer}
.sub{background:#fff;padding:18px 24px;border-radius:14px;font-weight:700;display:flex;gap:10px;align-items:center}.sub i{width:18px;height:18px;border:3px solid #cbd5e1;border-top-color:var(--p);border-radius:50%;animation:gira .8s linear infinite}
@keyframes gira{to{transform:rotate(360deg)}}
tbody tr:nth-child(even) td{background:#fafbff}nav button{transition:.2s}nav button:hover:not(.on){color:#fff;background:#ffffff14}
.card{transition:box-shadow .2s}.br{transition:background .15s}
.chartw{overflow-x:auto;-webkit-overflow-scrolling:touch}
.combo .bar{transform-box:fill-box;transform-origin:bottom;animation:crece .6s cubic-bezier(.2,.8,.2,1) both}@keyframes crece{from{transform:scaleY(0)}}
.cg{cursor:pointer}.cg .hov{fill:transparent;transition:.15s}.cg:hover .hov{fill:#eef2ff}
.ln{stroke-dasharray:4000;stroke-dashoffset:4000;animation:traza 1.2s ease forwards}@keyframes traza{to{stroke-dashoffset:0}}
.ley{display:flex;flex-wrap:wrap;gap:14px;font-size:.75rem;color:var(--mu);margin-top:8px}.ley i{display:inline-block;width:10px;height:10px;border-radius:3px;margin-right:5px;vertical-align:middle}
.motiva{display:grid;grid-template-columns:repeat(auto-fit,minmax(230px,1fr));gap:10px;margin-bottom:14px}
.motiva div{display:flex;gap:10px;align-items:center;background:linear-gradient(135deg,#fff,#f0fdf4);border-radius:16px;padding:12px 14px;box-shadow:0 10px 30px -8px #0006;animation:fd .4s ease both}
.motiva span{font-size:1.5rem}.motiva p{font-size:.85rem;line-height:1.35}
.ctl{display:flex;flex-wrap:wrap;gap:8px;align-items:center}
.rec{position:relative;height:26px;border-radius:13px;background:#e2e8f0;overflow:hidden;margin-bottom:14px}.rec i{display:block;height:100%;background:linear-gradient(90deg,#22a94b,#1e3a8a);border-radius:13px;animation:llena 1s ease both}
.rec b{position:absolute;inset:0;display:flex;align-items:center;justify-content:center;font-size:.8rem;color:#fff;text-shadow:0 1px 2px #000a}@keyframes llena{from{width:0}}
.logros{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:10px}.logros div{background:#f8fafc;border:1px solid #e2e8f0;border-radius:14px;padding:12px;display:flex;flex-direction:column;gap:2px}
.logros span{font-size:1.3rem}.logros b{font-size:1.05rem}.logros small{color:var(--mu);font-size:.72rem}
.meses{display:grid;grid-template-columns:repeat(auto-fill,minmax(270px,1fr));gap:12px}
.mc{background:#fff;border-radius:18px;padding:16px;box-shadow:0 10px 30px -8px #0006;border-top:5px solid var(--ok);cursor:pointer;transition:.2s;animation:fd .3s ease both}.mc:hover{transform:translateY(-3px)}.mc.neg-b{border-top-color:var(--bad)}
.mch{display:flex;gap:8px;align-items:center;margin-bottom:10px}.mch b{text-transform:capitalize;flex:1}
.mcb{display:grid;grid-template-columns:62px 1fr auto;gap:8px;align-items:center;font-size:.78rem;margin:5px 0}.mcb i{display:block;height:10px;border-radius:5px;min-width:3px}.mcb em{font-style:normal;font-weight:700}
.mcf{display:flex;justify-content:space-between;gap:8px;margin-top:10px;padding-top:10px;border-top:1px dashed #e2e8f0}.mcf small{display:block;color:var(--mu);font-size:.68rem}
.gv{display:grid;gap:14px;grid-template-columns:repeat(auto-fit,minmax(300px,1fr))}.pz{border:1px solid #e2e8f0;border-radius:14px;padding:14px;background:#fff;min-width:0}.pz.full{grid-column:1/-1}
.pz h3{font-size:.95rem;display:flex;flex-wrap:wrap;gap:6px;align-items:center}.gsel{padding:4px 8px;border:1.5px solid #cbd5e1;border-radius:10px;font-weight:700;font-size:.85rem;background:#f8fafc}
.tips{display:flex;flex-wrap:wrap;gap:8px;margin-top:10px}.tips span{background:#f8fafc;border:1px solid #e2e8f0;border-radius:20px;padding:5px 12px;font-size:.78rem}
.dona{display:flex;flex-wrap:wrap;gap:12px;align-items:center;justify-content:center}.dona circle{transition:stroke-width .2s}.dona circle:hover{stroke-width:32}
.dl{flex:1;min-width:170px;display:grid;gap:4px}.dl div{display:grid;grid-template-columns:12px 1fr auto auto;gap:8px;align-items:center;font-size:.8rem;padding:4px 6px;border-radius:8px}
.dl .cl{cursor:pointer}.dl .cl:hover{background:#f0fdf4}.dl i{width:12px;height:12px;border-radius:4px}.dl span{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
@media (prefers-reduced-motion:reduce){.ln{stroke-dasharray:none!important;stroke-dashoffset:0!important}}
@media (prefers-reduced-motion:reduce){*{animation:none!important;transition:none!important}}
.qw{position:relative;flex:1;min-width:150px;display:flex}.qw input{width:100%;padding-right:42px!important}
.qclr{position:absolute;right:6px;top:50%;transform:translateY(-50%);border:0;background:#e2e8f0;color:#475569;width:30px;height:30px;border-radius:50%;font-weight:800;cursor:pointer;font-size:.85rem}
.qclr:active{background:#cbd5e1}
.sec{display:flex;gap:12px;align-items:flex-start;color:#fff;margin:22px 4px 12px}.sec>span{flex:none;width:34px;height:34px;border-radius:50%;background:linear-gradient(135deg,var(--p),var(--a));display:grid;place-items:center;font-weight:800}
.sec h2{font-size:1.1rem}.sec p{color:#cbd5e1;font-size:.85rem;line-height:1.45;margin-top:3px}
.intro{margin-bottom:6px;line-height:1.5;font-size:.9rem;border-left:5px solid var(--p)}
.crop{flex-direction:column}.cropw{background:#fff;border-radius:20px;padding:16px;max-width:480px;width:100%;display:flex;flex-direction:column;gap:10px;align-items:center;max-height:96vh;overflow:auto}
.cropw h3{align-self:flex-start}.cropw .mu{margin:0;align-self:flex-start}
.cropc{position:relative;border-radius:12px;overflow:hidden;background:#0f172a;line-height:0}.cropc canvas{touch-action:none;cursor:grab;display:block}
.cropc:after{content:"";position:absolute;inset:0;pointer-events:none;background-image:linear-gradient(#ffffff55 1px,transparent 1px),linear-gradient(90deg,#ffffff55 1px,transparent 1px);background-size:33.33% 33.33%;border:2px solid #fff;border-radius:12px}
.zr{width:100%;accent-color:#22a94b}.cropb{display:flex;gap:10px;width:100%}.cropb button{flex:1;padding:13px;border-radius:14px;border:0;font-weight:800;font-size:.95rem;cursor:pointer}
.cropb .no{background:#e2e8f0;color:var(--tx)}.cropb .ok{background:linear-gradient(135deg,#22a94b,#1e3a8a);color:#fff}
.chero{display:grid;gap:14px;grid-template-columns:repeat(auto-fit,minmax(240px,1fr));margin-bottom:14px}
.hc{background:#fff;border-radius:18px;padding:18px;box-shadow:0 10px 30px -8px #0006;border-top:5px solid var(--a);display:flex;flex-direction:column;gap:6px}
.hc.pos-b{border-top-color:var(--ok)}.hc.neg-b{border-top-color:var(--bad)}.hc.inv-b{border-top-color:#7c3aed}
.hc .ic{font-size:1.8rem}.hc h4{font-size:.75rem;text-transform:uppercase;letter-spacing:.6px;color:var(--mu)}.hc b{font-size:1.6rem}.hc p{font-size:.84rem;line-height:1.45;color:#334155}
.mil{position:relative;height:18px;margin-top:4px}.mil span{position:absolute;transform:translateX(-50%);font-size:.7rem;color:var(--mu)}
.csec{border-top:5px solid var(--a)}.csec .num{display:inline-grid;place-items:center;width:26px;height:26px;border-radius:50%;background:#e0e7ff;color:#1e3a8a;font-size:.8rem;margin-right:6px}
.cexp{background:#f8fafc;border-radius:12px;padding:10px 12px;font-size:.83rem;line-height:1.45;color:#334155;margin:-2px 0 10px}
.cr{padding:10px 2px;border-bottom:1px solid #f1f5f9}.cr .t{display:flex;justify-content:space-between;gap:12px;align-items:flex-start}.cr .t span{font-size:.9rem;font-weight:600}
.cr .t b{white-space:nowrap}.cr small{display:block;color:var(--mu);font-size:.76rem;margin-top:3px;line-height:1.35}
.cr i{display:block;height:6px;border-radius:3px;margin-top:6px;background:linear-gradient(90deg,var(--p),var(--a));min-width:2px}.cr i.n{background:linear-gradient(90deg,#fca5a5,#dc2626)}
.cr.tot{background:#f0f9ff;border:1px solid #bae6fd;border-radius:12px;padding:12px;margin-top:8px}.cr.tot span{font-weight:800}.cr.tot b{font-size:1.1rem}
.glos{display:grid;gap:8px;grid-template-columns:repeat(auto-fit,minmax(220px,1fr))}.glos div{background:#f8fafc;border:1px solid #e2e8f0;border-radius:12px;padding:10px 12px;font-size:.82rem;line-height:1.4}
.mod{background:#fff;border-radius:20px;padding:20px 18px 18px;max-width:580px;width:100%;max-height:92vh;overflow:auto;position:relative;animation:fd .2s}
.mod h3{padding-right:40px}.modx{position:absolute;top:10px;right:10px;border:0;background:#f1f5f9;width:36px;height:36px;border-radius:50%;font-size:1rem;cursor:pointer}
.fich{display:flex;gap:14px;align-items:center;margin-bottom:12px}.ficf{width:84px;height:84px;border-radius:18px;object-fit:cover;flex:none;background:#f1f5f9}
.ficf.noph{font-size:2.2rem;display:grid;place-items:center}
.fk{display:grid;grid-template-columns:repeat(auto-fit,minmax(110px,1fr));gap:8px;margin-bottom:12px}.fk div{background:#f8fafc;border:1px solid #e2e8f0;border-radius:12px;padding:10px}
.fk small{display:block;color:var(--mu);font-size:.7rem}.fk b{font-size:1.05rem}
.wa{display:inline-flex;align-items:center;gap:6px;background:#25d366;color:#fff;text-decoration:none;font-weight:800;padding:10px 16px;border-radius:30px;font-size:.88rem;white-space:nowrap}
.wa.sm{padding:7px 12px;font-size:.78rem}
.sg{display:flex;gap:10px;align-items:center;padding:9px 4px;border-bottom:1px solid #f1f5f9}.sgn{flex:1;min-width:0;cursor:pointer}.sgn b{font-size:.9rem}
.sgn small{display:block;color:var(--mu);font-size:.75rem;margin-top:2px}.sg:hover{background:#f0fdf4}
.pre{white-space:pre-wrap;background:#f8fafc;border:1px solid #e2e8f0;border-radius:12px;padding:12px;font-size:.85rem;line-height:1.5;margin:10px 0;font-family:inherit}
td.vac{background:#fef9c3!important}td[contenteditable]{outline:none;min-width:70px}td[contenteditable]:focus{background:#eff6ff!important}
.avn{white-space:normal!important;background:#fffbeb!important;color:#92400e;font-size:.78rem}.avn small{color:var(--mu)}
.fsel textarea{padding:10px;border:1.5px solid #cbd5e1;border-radius:10px;font-size:.88rem;text-transform:none;letter-spacing:0;color:var(--tx);font-weight:400;font-family:inherit}
.dch{display:inline-block;font-size:.7rem;font-weight:800;padding:2px 8px;border-radius:20px;margin:2px 0;white-space:nowrap}
.dch.a{background:#fef9c3;color:#854d0e}.dch.n{background:#ffedd5;color:#9a3412}.dch.r{background:#fee2e2;color:#991b1b}
.pz2{display:grid;grid-template-columns:1fr 1fr;gap:8px;margin:12px 0 8px}.pz2 div{background:#f8fafc;border:1px solid #e2e8f0;border-radius:12px;padding:10px}
.pz2 small{display:block;color:var(--mu);font-size:.72rem}.pz2 b{font-size:1.05rem}
.eqc{display:grid;grid-template-columns:1fr auto 1fr auto 1fr;gap:10px;align-items:stretch;margin-bottom:12px}
.eqo{display:grid;place-items:center;color:#fff;font-size:2rem;font-weight:800}
@media (max-width:760px){.eqc{grid-template-columns:1fr}.eqo{font-size:1.6rem;line-height:1}}
.ck{cursor:pointer;transition:.2s}.hc.ck:hover,.chip.ck:hover{transform:translateY(-2px);box-shadow:0 12px 26px -12px #1e3a8a88}.vd{display:block;margin-top:auto;padding-top:4px;color:var(--a);font-weight:700;font-size:.75rem}
.kpi:after{content:'Ver detalle ›';display:block;margin-top:6px;color:var(--a);font-weight:700;font-size:.68rem}
#toast{position:fixed;left:50%;bottom:24px;transform:translateX(-50%);background:#0f172a;color:#fff;padding:12px 18px;border-radius:14px;font-size:.9rem;z-index:100;display:none;box-shadow:0 10px 30px #0008}
</style></head><body><div class="w">
<header><img src="/icono/192.png?v=3" alt="">
<div><h1>Pole Dance Rojas Sport</h1><small id="sub">Cargando…</small><span id="mem"></span></div><div class="sp"></div>
<div class="acc"><label class="bt">⬆️ Excel<input type="file" accept=".xlsx" hidden onchange="subir(this.files[0]);this.value=''"></label>
<a class="bt" href="/descargar-excel">⬇️ Excel</a><button class="bt" onclick="cargar()">🔄</button><button class="bt" onclick="respaldos()" title="Respaldos del Excel">🗂️ Respaldos</button><button class="bt" id="inst" hidden onclick="instalar()">📲 Instalar</button><a class="bt" id="salir" href="/salir" hidden>🚪</a></div></header>
<nav id="nav"></nav><main id="main"><div class="card">Cargando…</div></main></div><div id="toast"></div>
<script>
if('serviceWorker'in navigator)navigator.serviceWorker.register('/sw.js');
const T={resumen:{n:'📊 Resumen y balance'},seg:{n:'📲 Seguimiento'},alumnas:{n:'🎓 Alumnas',kw:'alumnas',req:'Nombre',fc:'Estado',foto:'ID Alumna'},
ingresos:{n:'🤸 Ingresos',kw:'ingresos',req:'Alumna',fc:'Tipo'},gastos:{n:'💸 Gastos',kw:'gastos',req:'Valor ($)',fc:'Categoría'},
stock:{n:'👗 Catálogo',kw:'catálogo',req:'Código',fc:'Estado',foto:'Código',orden:['Código','Descripción','Talla','Color','Stock','Estado','Precio venta ($)']},merc:{n:'📦 Mercancía',ico:'📦',kw:['mercancia','marcancia'],req:'Código Prenda',fc:'Clasificación',foto:'Código Prenda'},
exist:{n:'🧮 Existencias'},
activos:{n:'🏢 Activos',kw:'activos',req:'Nombre del Activo',fc:'Estado'},ventas:{n:'🛒 Ventas',kw:'ventas',req:'Código Prenda',fc:'Método Pago'},
cont:{n:'📑 Contable',kw:'contable'}};
// Hojas del Excel que NO se muestran como pestaña (Balance Mensual ya va dentro de Resumen)
const SIN_PESTANA=/configuraci|resumen din|dashboard|balance mensual/;
// Columnas de apoyo del Excel que no se muestran en la app
const OCULTAS=/^(Prefijo \(auto\)|Clave modelo \(auto\)|Modelo nuevo \(auto\)|N° modelo \(auto\)|Clave \(auto\)|Alumna \(lista, auto\)|Nombre \+ Apellidos \(auto\)|Orden lista \(auto\)|ID Alumna \(auto\))$/;
let D={},tab='resumen',S={},F=new Map();
const $=s=>document.querySelector(s),esc=v=>String(v??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const fmt=n=>(n<0?'-$':'$')+Math.abs(Math.round(n||0)).toLocaleString('es-CO'),num=v=>Number(v)||0;
const titulo=c=>c.replace(/ \(auto\)$/,'');
function toast(t,ms=3500){const e=$('#toast');e.textContent=t;e.style.display='block';clearTimeout(e._t);e._t=setTimeout(()=>e.style.display='none',ms)}
const norm=t=>String(t).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'');
const hoja=kw=>{const ks=(Array.isArray(kw)?kw:[kw]).map(norm);const k=Object.keys(D).find(n=>ks.some(x=>norm(n).includes(x)));return k?D[k]:null};
function tabla(id){const t=T[id];const h=t.kw?hoja(t.kw):null;if(id==='stock'&&!h)return stock();if(!h)return{cols:[],rows:[]};
// solo filas con ID en la 1.ª columna: así las filas de TOTAL dentro de las hojas no se cuentan dos veces
const rows=h.filas.filter(f=>f[0]!=null&&f[0]!=='').map(f=>Object.fromEntries(h.cols.map((c,i)=>[c,f[i]]))).filter(r=>r[t.req]!=null&&r[t.req]!=='');
return{cols:h.cols.filter(c=>!OCULTAS.test(c)&&c!=='nan'),rows}}
function stock(){const m={};tabla('merc').rows.forEach(r=>{const k=String(r['Código Prenda']).trim().toUpperCase();
const x=m[k]??={'Código':k,'Descripción':String(r['Descripción']||'').trim(),Entradas:0,Vendidas:0,Stock:0,'Costo total ($)':0};x.Entradas+=num(r['Cantidad (+)']);x['Costo total ($)']+=num(r['Costo Total ($)'])});
tabla('ventas').rows.forEach(r=>{const k=String(r['Código Prenda']).trim().toUpperCase();if(m[k])m[k].Vendidas+=num(r['Cant. Vendida (-)'])});
const rows=Object.values(m).map(x=>({...x,Stock:x.Entradas-x.Vendidas}));return{cols:['Código','Descripción','Entradas','Vendidas','Stock','Costo total ($)'],rows}}
const sum=(a,c)=>a.reduce((s,r)=>s+num(r[c]),0);
function group(rows,key,val){const m={};rows.forEach(r=>{const k=r[key]||'(sin dato)';m[k]=(m[k]||0)+(val?num(r[val]):1)});
return Object.entries(m).sort((a,b)=>b[1]-a[1])}
function barras(items,id,col,money){const mx=Math.max(...items.map(i=>i[1]),1);
return items.slice(0,8).map(([k,v])=>`<div class="br" onclick="ir('${id}','${col}',this.dataset.k)" data-k="${esc(k)}"><span>${esc(k)}</span>
<i style="width:${v/mx*45}%"></i><em>${money?fmt(v):v}</em></div>`).join('')||'<p class="mu">Sin datos</p>'}
function ir(id,col,val){S[id]={q:'',fl:col&&val?{[col]:val}:{},mes:'',sc:null,asc:1,n:120,vista:'',panel:false};tab=id;pintar();scrollTo({top:0,behavior:'smooth'})}
function resumen(){const al=tabla('alumnas').rows,ing=tabla('ingresos').rows,ga=tabla('gastos').rows,ac=tabla('activos').rows,st=tabla('stock').rows,ve=tabla('ventas').rows;
const nuevas=al.filter(a=>a.Estado==='Nueva').length,rec=al.filter(a=>a.Estado==='Recurrente').length;
const agot=st.filter(x=>x.Estado==='Agotado').length,ult=st.filter(x=>x.Estado==='Última unidad').length;
const masV={};ve.forEach(r=>{const k=(r['Código Prenda']||'')+' · '+String(r['Descripción']||'').trim();masV[k]=(masV[k]||0)+num(r['Cant. Vendida (-)'])});
const sinAsignar=ing.filter(r=>!String(r['ID Alumna (auto)']||'').startsWith('A-')).length;
const K=(t,v,id,c='',sub='')=>`<div class="card kpi" onclick="ir('${id}')"><h4>${t}</h4><b class="${c}">${v}</b>${sub?`<small class="mu" style="display:block;margin:2px 0 0">${sub}</small>`:''}</div>`;
const KD=(t,v,k,c='',sub='')=>`<div class="card kpi" onclick="detalle('${k}')"><h4>${t}</h4><b class="${c}">${v}</b>${sub?`<small class="mu" style="display:block;margin:2px 0 0">${sub}</small>`:''}</div>`;
const nom=a=>[a.Nombre,a.Apellidos].filter(Boolean).join(' ');
const SEC=(n,t,exp)=>`<div class="sec"><span>${n}</span><div><h2>${t}</h2><p>${exp}</p></div></div>`;
return `<div class="card intro">👋 <b>Aquí está todo el negocio en una sola pantalla.</b> Arriba ves cómo va la plata mes a mes, luego las alumnas y el inventario, y al final de dónde viene y a dónde se va el dinero. <b>Toca cualquier tarjeta, barra o mes</b> para ver el detalle.<div style="margin-top:10px"><button class="seg on" onclick="compartirMes()">📤 Compartir resumen del mes</button> <button class="seg" onclick="tab='seg';pintar()">📲 ¿Quién falta por pagar?</button></div></div>
${agot||ult?`<div class="card" style="margin:10px 0;border-left:5px solid var(--bad);cursor:pointer" onclick="ir('stock','Estado','Agotado')">👗 Inventario: <b>${agot}</b> producto(s) agotado(s) y <b>${ult}</b> en su última unidad. Toca para verlos.</div>`:''}
${(()=>{const I=infoAlumnas(),r=I.filter(x=>x.rompe).length,l=I.filter(x=>!x.rompe&&x.sit==='Alejándose').length;return r+l?`<div class="card" style="margin:10px 0;border-left:5px solid var(--bad);cursor:pointer" onclick="tab='seg';pintar();scrollTo({top:0})">🚨 <b>${r+l} alumna(s) necesitan seguimiento:</b> ${r?r+' rompieron su ritmo de pago':''}${r&&l?' y ':''}${l?l+' llevan más de '+diasAlerta()+' días sin pagar':''}. Toca para verlas.</div>`:''})()}
${sinAsignar?`<div class="card" style="margin:10px 0;border-left:5px solid var(--warn)">⚠️ ${sinAsignar} ingreso(s) sin alumna reconocida. Revísalos en el Excel (celda roja en la columna Alumna).</div>`:''}
${SEC('1','💰 ¿Cómo va la plata?','<b>Gastos desde que opera</b> = gastos operativos + <b>reposición de stock</b> + otros. La <b>mercancía inicial</b> es inversión inicial. Abajo está el detalle de la ropa: cuánto dejaron de verdad las prendas y cuánta plata hay en prendas sin vender. <b>Entradas</b> = pagos de clases + ventas de mercancía. <b>Balance a la fecha</b> = entradas − gastos: si está en rojo, la operación ha costado más de lo que ha entrado. Los <b>preoperativos</b> cuentan como <b>inversión inicial</b>: se muestran aparte y no se restan.')}
${balance()}
${SEC('2','🎓 Alumnas e inventario','Cuántas alumnas tienes, cuántas llegaron por primera vez (nuevas) y cuántas repiten (recurrentes), qué tienes para vender y cuánto valen los equipos de la academia.')}
<div class="g k">${KD('Alumnas',al.length,'alumnas','','registradas en el Excel')}${KD('Nuevas / Recurrentes',nuevas+' / '+rec,'alumnas','','primera vez / repiten')}${KD('Unidades en stock',sum(st,'Stock'),'exStock','',st.length+' productos')}${KD('Valor activos',fmt(sum(ac,'Valor Total ($)')),'activos','','equipos y muebles')}</div>
${SEC('3','🔎 ¿De dónde viene y a dónde va el dinero?','Cada barra muestra el total acumulado de todos los meses. Sirve para ver qué deja más plata (tipo de clase, método de pago) y en qué se gasta más. Toca una barra para ver los registros.')}
<div class="g c2"><div class="card"><h3>💸 Gastos por categoría</h3>${barras(group(ga,'Categoría','Valor ($)'),'gastos','Categoría',1)}</div>
${descCard(ing)}
<div class="card"><h3>💳 Ingresos por método de pago</h3>${barras(group(ing,'Método de Pago','Total ($)'),'ingresos','Método de Pago',1)}</div>
<div class="card"><h3>🎓 Alumnas por estado</h3>${barras(group(al.map(a=>({...a,Estado:a.Estado||'Sin pagos'})),'Estado'),'alumnas','Estado')}</div>
<div class="card"><h3>🏆 Alumnas que más han pagado</h3>${barras(al.map(a=>[nom(a),num(a['Total pagado ($)'])]).sort((a,b)=>b[1]-a[1]),'alumnas','',1)}</div>
<div class="card"><h3>🛒 Productos más vendidos <small class="mu">(unidades)</small></h3>${barras(Object.entries(masV).sort((a,b)=>b[1]-a[1]),'ventas','',0)}</div>
<div class="card"><h3>👗 Inventario por estado</h3>${barras(group(st,'Estado'),'stock','Estado')}</div>
<div class="card"><h3>🏢 Activos por estado</h3>${barras(group(ac,'Estado','Valor Total ($)'),'activos','Estado',1)}</div></div>`}
// ===== Existencias: entradas (Mercancía) − salidas (Ventas), calculado en la app; no modifica el Excel
function existencias(){const s=S.ex??={q:'',est:'',tipo:'',ord:'cod',det:''};
const me=tabla('merc').rows,ve=tabla('ventas').rows,ca=hoja('catálogo')?tabla('stock').rows:[];
const K=v=>String(v??'').trim().toUpperCase(),m={},malos=[],huer=[];
me.forEach(r=>{const k=K(r['Código Prenda']);if(!k||k.startsWith('#')){malos.push(r);return}
const x=m[k]??={'Código':k,Tipo:'',Talla:'',Color:'',Desc:'',ent:0,ven:0,costo:0,pv:0,ing:0,ue:'',uv:'',mov:[]};const fe=String(r.Fecha||'').slice(0,10);if(fe>x.ue)x.ue=fe;
x.Tipo=r.Tipo||x.Tipo;x.Talla=r.Talla||x.Talla;x.Color=r.Color||x.Color;x.Desc=String(r['Descripción']||x.Desc).trim();
x.ent+=num(r['Cantidad (+)']);x.costo+=num(r['Costo Total ($)']);if(num(r['Precio venta']))x.pv=num(r['Precio venta']);
x.mov.push({f:r.Fecha,t:'Entrada',id:r['ID Entrada'],c:num(r['Cantidad (+)'])})});
ve.forEach(r=>{const k=K(r['Código Prenda']);if(!m[k]){huer.push(r);return}m[k].ven+=num(r['Cant. Vendida (-)']);m[k].ing+=num(r['Total Venta ($)']);const fv=String(r.Fecha||'').slice(0,10);if(fv>m[k].uv)m[k].uv=fv;
m[k].mov.push({f:r.Fecha,t:'Venta',id:r['Ref Venta (Consecutivo)'],c:-num(r['Cant. Vendida (-)'])})});
const cat={};ca.forEach(r=>cat[K(r['Código'])]=num(r.Stock));
const L=Object.values(m).map(x=>{const ex=x.ent-x.ven,cu=x.ent?x.costo/x.ent:0,gu=x.pv?x.pv-cu:null,ul=x.uv||x.ue,dq=ul?dias(ul):null;
return{...x,ex,cu,gu,mg:x.pv?gu/x.pv*100:null,gan:x.ing-x.ven*cu,dq,quieto:ex>0&&dq!=null&&dq>60,vc:Math.max(ex,0)*cu,vv:Math.max(ex,0)*x.pv,est:ex<0?'Negativo':ex===0?'Agotado':ex===1?'Última unidad':'Disponible',
cat:x['Código'] in cat?cat[x['Código']]:null}});
EXL=L;const nat=(a,b)=>a['Código'].localeCompare(b['Código'],'es',{numeric:true});
const difs=L.filter(x=>x.cat!=null&&x.cat!==x.ex);
const tipos=[...new Set(L.map(x=>x.Tipo).filter(Boolean))].sort();
const pal=norm(s.q).split(/\s+/).filter(Boolean);
let r=L.filter(x=>(!s.tipo||x.Tipo===s.tipo)&&(!s.est||(s.est==='con'?x.ex>0:s.est==='prob'?(x.ex<0||difs.includes(x)):s.est==='quieto'?x.quieto:x.est===s.est))
&&(!pal.length||pal.every(p=>norm([x['Código'],x.Desc,x.Tipo,x.Talla,x.Color].join(' ')).includes(p))));
r.sort(s.ord==='ex'?(a,b)=>b.ex-a.ex||nat(a,b):s.ord==='exa'?(a,b)=>a.ex-b.ex||nat(a,b):s.ord==='vv'?(a,b)=>b.vv-a.vv:s.ord==='gan'?(a,b)=>b.gan-a.gan:nat);
const tot=(a,c)=>a.reduce((t,x)=>t+x[c],0),uds=L.reduce((t,x)=>t+Math.max(x.ex,0),0);
const B=(v,t)=>`<button class="bt" style="background:${s.est===v?'var(--a)':'#e2e8f0'};color:${s.est===v?'#fff':'var(--tx)'};border:0" onclick="S.ex.est='${v}';pintar()">${t}</button>`;
const chip=e=>`<span class="chip${e==='Agotado'||e==='Negativo'?' r':e==='Última unidad'?' a':''}">${e}</span>`;
const fch=v=>v?String(v).slice(0,10):'—';
const det=x=>`<tr><td colspan="11" style="background:#f8fafc"><b>Movimientos de ${esc(x['Código'])}</b>
<table style="margin-top:6px"><tr><th>Fecha</th><th>Movimiento</th><th>Ref.</th><th>Cantidad</th><th>Saldo</th></tr>
${(()=>{let sal=0;return x.mov.slice().sort((a,b)=>String(a.f||'').localeCompare(String(b.f||''))).map(v=>{sal+=v.c;
return `<tr><td>${fch(v.f)}</td><td>${v.t==='Entrada'?'🟢 Entrada':'🔴 Venta'}</td><td>${esc(v.id)}</td><td>${v.c>0?'+':''}${v.c}</td><td><b>${sal}</b></td></tr>`}).join('')})()}</table></td></tr>`;
const avisos=[
malos.length?`<div class="card" style="margin-bottom:12px;border-left:5px solid var(--bad)">⛔ <b>${malos.length}</b> entrada(s) de Mercancía con el código en error (no se cuentan): ${malos.map(x=>esc(x['ID Entrada'])+' · '+esc(x['Descripción'])).join(' — ')}. Revisa esa fila en el Excel.</div>`:'',
huer.length?`<div class="card" style="margin-bottom:12px;border-left:5px solid var(--bad)">⛔ <b>${huer.length}</b> venta(s) con un código que no existe en Mercancía (no se descuentan): ${huer.map(x=>esc(x['Ref Venta (Consecutivo)'])+' → '+esc(x['Código Prenda'])).join(' — ')}.</div>`:'',
L.some(x=>x.ex<0)?`<div class="card" style="margin-bottom:12px;border-left:5px solid var(--bad)">⛔ Hay productos con existencia negativa (se vendió más de lo que entró): ${L.filter(x=>x.ex<0).map(x=>esc(x['Código'])).join(', ')}.</div>`:'',
difs.length?`<div class="card" style="margin-bottom:12px;border-left:5px solid var(--warn)">⚠️ La hoja Catálogo del Excel no coincide con esta cuenta en ${difs.length} producto(s): ${difs.map(x=>esc(x['Código'])+' (Excel '+x.cat+', cuenta '+x.ex+')').join(', ')}. Abre el Excel, guárdalo y vuelve a subirlo.</div>`:''].join('');
return `<div class="g k">
<div class="card kpi" onclick="detalle('exStock')"><h4>Unidades en existencia</h4><b>${uds}</b><small class="mu">${L.filter(x=>x.ex>0).length} productos con stock</small></div>
<div class="card kpi" onclick="detalle('exMov')"><h4>Entradas / Vendidas</h4><b>${tot(L,'ent')} / ${tot(L,'ven')}</b><small class="mu">unidades en total</small></div>
<div class="card kpi" onclick="detalle('exCosto')"><h4>Inventario a costo</h4><b>${fmt(tot(L,'vc'))}</b><small class="mu">lo que te costó lo que queda</small></div>
<div class="card kpi" onclick="detalle('exVenta')"><h4>Inventario a precio de venta</h4><b class="pos">${fmt(tot(L,'vv'))}</b><small class="mu">si vendes todo lo que queda</small></div>
<div class="card kpi" onclick="detalle('exGan')"><h4>Ganancia en ventas</h4><b class="${tot(L,'gan')<0?'neg':'pos'}">${fmt(tot(L,'gan'))}</b><small class="mu">lo vendido menos lo que costó</small></div>
<div class="card kpi" onclick="detalle('exQuieto')"><h4>Prendas quietas</h4><b>${L.filter(x=>x.quieto).length}</b><small class="mu">con stock y sin venderse en 60+ días</small></div>
<div class="card kpi" onclick="detalle('exAgot')"><h4>Agotados / Última unidad</h4><b class="neg">${L.filter(x=>x.ex===0).length} / ${L.filter(x=>x.ex===1).length}</b></div></div>
${avisos}
<div class="card"><h3>📦 Existencias por producto <small class="mu">(Entradas de Mercancía − Ventas · toca un producto para ver sus movimientos · <b>Gana x unidad</b> = precio de venta − costo promedio · <b>Ganancia ventas</b> = lo que ya vendiste − lo que te costó)</small></h3>
<div class="tb" style="display:flex;flex-wrap:wrap;gap:8px;margin:10px 0">
<span class="qw"><input id="qx" type="text" enterkeyhint="search" autocomplete="off" placeholder="🔍 Buscar código, descripción, talla, color…" value="${esc(s.q)}" oninput="S.ex.q=this.value;const p=this.selectionStart;pintar();const q=$('#qx');q.focus();q.setSelectionRange(p,p)">${s.q?`<button class="qclr" title="Borrar todo" aria-label="Borrar búsqueda" onclick="S.ex.q='';pintar();$('#qx').focus()">✕</button>`:''}</span>
<select onchange="S.ex.tipo=this.value;pintar()"><option value="">Todos los tipos</option>${tipos.map(t=>`<option ${t===s.tipo?'selected':''}>${esc(t)}</option>`).join('')}</select>
<select onchange="S.ex.ord=this.value;pintar()">${[['cod','Ordenar por código'],['ex','Más existencia primero'],['exa','Menos existencia primero'],['vv','Mayor valor primero'],['gan','Más ganancia primero']].map(([v,t])=>`<option value="${v}" ${v===s.ord?'selected':''}>${t}</option>`).join('')}</select></div>
<div style="display:flex;flex-wrap:wrap;gap:6px;margin-bottom:10px">${B('','Todos')}${B('con','Con existencia')}${B('Última unidad','Última unidad')}${B('Agotado','Agotados')}${B('prob','Con problema')}${B('quieto','😴 Quietos +60 días')}<button class="bt" style="background:#22a94b;border:0" onclick="listaCompras()">🛒 Lista de compras</button></div>
<p class="mu">${r.length} producto(s) · ${r.reduce((t,x)=>t+Math.max(x.ex,0),0)} unidades</p>
<div class="tw"><table><thead><tr><th>Código</th><th>Descripción</th><th>Talla</th><th>Color</th><th>Entradas</th><th>Vendidas</th><th>Existencia</th><th>Estado</th><th>Valor venta</th><th>Gana x unidad</th><th>Ganancia ventas</th></tr></thead><tbody>
${r.map(x=>`<tr style="cursor:pointer" data-k="${esc(x['Código'])}" onclick="S.ex.det=S.ex.det===this.dataset.k?'':this.dataset.k;pintar()">
<td><b>${esc(x['Código'])}</b></td><td>${esc(x.Desc)}</td><td>${esc(x.Talla||'-')}</td><td>${esc(x.Color||'-')}</td>
<td>${x.ent}</td><td>${x.ven}</td><td><b style="font-size:1.05rem">${x.ex}</b></td><td>${chip(x.est)}${x.quieto?' <span class="chip a" title="Sin moverse hace '+x.dq+' días">😴 '+x.dq+' d</span>':''}</td><td>${fmt(x.vv)}</td><td>${x.gu==null?'<span class="mu">sin precio</span>':fmt(x.gu)+' <small class="mu">('+x.mg.toFixed(0)+'%)</small>'}</td><td class="${x.gan<0?'neg':''}">${fmt(x.gan)}</td></tr>${s.det===x['Código']?det(x):''}`).join('')||'<tr><td colspan="11">Sin productos con ese filtro.</td></tr>'}
</tbody></table></div></div>`}
// Las pestañas usan el MISMO nombre de la hoja del Excel; las hojas que no tienen pestaña propia también se muestran
function nombres(){const usadas=new Set();for(const k of Object.keys(T))if(T[k].libre)delete T[k];
for(const[k,t]of Object.entries(T)){const kw=k==='bal'?'balance':k==='resumen'||k==='exist'?null:t.kw;if(!kw)continue;
const ks=(Array.isArray(kw)?kw:[kw]).map(norm),n=Object.keys(D).find(x=>ks.some(y=>norm(x).includes(y)));
if(n){usadas.add(n);t.n=/^[\x00-\x7FÀ-ÿ]/.test(n)?(t.ico||'📄')+' '+n:n}}
Object.keys(D).forEach((n,i)=>{if(!usadas.has(n)&&!SIN_PESTANA.test(norm(n)))T['h'+i]={n:/^[\x00-\x7FÀ-ÿ]/.test(n)?'📄 '+n:n,libre:n}})}
function libre(n){const h=D[n];if(!h)return '<div class="card">Esa hoja ya no está en el Excel.</div>';
const F=(h.libre?h.filas:[h.cols,...h.filas]).map(f=>f.map(v=>v==null||v==='nan'?'':v));
const usa=F.length?F[0].map((_,j)=>F.some(f=>f[j]!==''&&f[j]!=null)):[];
const val=v=>typeof v==='number'?(Math.abs(v)>=1000?Math.round(v).toLocaleString('es-CO'):Math.round(v*100)/100):esc(v);
return `<div class="card"><h3>${esc(n)} <small class="mu">(tal como está en el Excel · solo lectura)</small></h3><div class="tw"><table><tbody>
${F.filter(f=>f.some(v=>v!=='')).map(f=>`<tr>${f.map((v,j)=>usa[j]?`<td>${val(v)}</td>`:'').join('')}</tr>`).join('')}</tbody></table></div></div>`}
function vista(id){const t=T[id],s=S[id]??={q:'',fl:{},mes:'',sc:null,asc:1,n:120,vista:'',panel:false};s.fl??={};
if(id==='exist')return existencias();if(id==='seg')return seguimiento();if(t.libre)return libre(t.libre);if(id==='cont')return contable();
let {cols,rows}=tabla(id);if(id==='alumnas'){const I={};infoAlumnas().forEach(x=>I[x.id]=x);const nc=['Situación','Pagos','Último pago','Días sin pagar'];
rows=rows.map(x=>{const i=I[String(x['ID Alumna'])];return i?{...x,'Situación':i.sit,'Pagos':i.n,'Último pago':i.ul||null,'Días sin pagar':i.d}:x});cols=[...cols.filter(c=>!nc.includes(c)),...nc]}
if(t.orden)cols=[...t.orden.filter(c=>cols.includes(c)),...cols.filter(c=>!t.orden.includes(c))];
const fcol=cols.find(c=>/^Fecha/i.test(c)&&!/nacimiento/i.test(c));
const dinero=cols.filter(c=>/\(\$\)|precio|valor/i.test(c)&&rows.some(x=>typeof x[c]==='number'));
// cualquier columna con valores repetidos sirve para filtrar (no solo una)
const VAC='(vacío)',vals=c=>new Set(rows.map(x=>x[c]==null||x[c]===''?VAC:String(x[c])));
const filtrables=cols.filter(c=>{const u=vals(c);return c==='Situación'?u.size>=1:u.size>1&&u.size<=80&&u.size<rows.length&&!dinero.includes(c)&&c!==fcol&&c!=='Días sin pagar'&&c!=='Último pago'});
const meses=fcol?[...new Set(rows.map(x=>String(x[fcol]||'').slice(0,7)).filter(Boolean))].sort().reverse():[];
// búsqueda flexible: sin tildes, sin mayúsculas, cada palabra puede estar en cualquier columna
const pal=norm(s.q).split(/\s+/).filter(Boolean);
const okF=x=>Object.entries(s.fl).every(([c,v])=>!v||(v==='(vacío)'?(x[c]==null||x[c]===''):norm(String(x[c]??'').trim())===norm(String(v).trim())));
let r=rows.filter(x=>okF(x)&&(!s.mes||String(x[fcol]||'').startsWith(s.mes))&&(!pal.length||(t=>pal.every(p=>t.includes(p)))(norm(Object.values(x).join(' ')))));
if(s.sc)r.sort((a,b)=>((a[s.sc]??'')>(b[s.sc]??'')?1:-1)*s.asc);
const C=t.foto?['Foto',...cols]:cols,fc=t.fc;
const est=v=>/Agotado/.test(v)?' r':/Última/.test(v)?' a':'';
const cell=(c,v,x)=>c==='Foto'?foto(x[t.foto]):v==null?'':typeof v==='number'&&dinero.includes(c)?fmt(v)
 :/^(Varias|No encontrada)/.test(String(v))?`<span class="chip r">${esc(v)}</span>`:c==='Estado'||c===fc?`<span class="chip${est(v)}">${esc(v)}</span>`:esc(v);
const modo=s.vista||(t.foto&&(id==='stock')?'g':innerWidth<720?'t':'l');
const nAct=Object.values(s.fl).filter(Boolean).length,hayF=s.q||s.mes||nAct;
const nomMes=m=>{const[y,mm]=m.split('-');return['ene','feb','mar','abr','may','jun','jul','ago','sep','oct','nov','dic'][+mm-1]+' '+y};
const tk=['Descripción','Concepto / Descripción','Alumna','Nombre del Activo','Concepto','Nombre'].find(c=>cols.includes(c))||cols[0];
const titulo1=x=>esc(x[tk]??'')+(tk==='Nombre'&&x.Apellidos?' '+esc(x.Apellidos):'');
// v14h: los valores unitarios (precio/valor/costo unitario) no se suman: solo se muestran los totales
// v14i: en Ventas e Ingresos Pole solo se suman las columnas de TOTAL (no precios por unidad, valor de la clase, etc.)
const soloTot=(id==='ventas'||id==='ingresos')&&dinero.some(c=>/total/i.test(c));
const sumables=dinero.filter(c=>!/unitari|\bunit\b|unit\.|x unidad|por unidad/i.test(c)&&(!soloTot||/total/i.test(c)));
const md=sumables.find(c=>/total/i.test(c))||sumables.find(c=>/valor|precio venta/i.test(c))||sumables[sumables.length-1];
const lado=x=>md&&typeof x[md]==='number'?`<span class="monto${id==='gastos'?' neg':''}">${fmt(x[md])}</span>`:'';
const sel=(c)=>{const o=[...vals(c)].sort((a,b)=>a===VAC?1:b===VAC?-1:a.localeCompare(b,'es',{numeric:true}));
 return `<label class="fsel"><span>${esc(titulo(c))}</span><select onchange="S['${id}'].fl['${esc(c)}']=this.value;S['${id}'].n=120;pintar()"><option value="">Todos</option>${o.map(v=>`<option ${s.fl[c]===v?'selected':''}>${esc(v)}</option>`).join('')}</select></label>`};
const vbtn=(k,tx)=>`<button class="seg sm${modo===k?' on':''}" onclick="S['${id}'].vista='${k}';pintar()">${tx}</button>`;
const galeria=()=>`<div class="gal">${r.slice(0,s.n).map(x=>{const pid=x[t.foto],st=x.Stock;return `<div class="gi">
<div class="gph">${pid&&F.has(pid)?`<img loading="lazy" src="/foto/${pid}?w=400&v=${F.get(pid)}" onclick="zoom('${pid}','${esc(String(x[tk]||'')).replace(/'/g,'')}')">`:`<div class="noph">👗<small>Sin foto</small></div>`}
${st!=null?`<span class="badge${st<=0?' r':st==1?' a':''}">${st<=0?'Agotado':st+' en stock'}</span>`:''}${pid?`<span class="code">${esc(pid)}</span>`:''}</div>
<div class="gb"><b>${titulo1(x)}</b><small>${[x.Talla&&x.Talla!=='-'?'Talla '+esc(x.Talla):'',x.Color&&x.Color!=='-'?esc(x.Color):''].filter(Boolean).join(' · ')}</small>
<div class="gf">${lado(x)||'<span></span>'}${foto(pid,1)}</div></div></div>`}).join('')||'<p class="mu">Sin resultados con estos filtros.</p>'}</div>`;
return `<div class="card fade"><div class="tb"><span class="qw"><input type="text" enterkeyhint="search" autocomplete="off" placeholder="🔍 Busca lo que sea: código, nombre, color, talla…" value="${esc(s.q)}" oninput="S['${id}'].q=this.value;S['${id}'].n=120;repintar('${id}')" id="q">${s.q?`<button class="qclr" title="Borrar todo" aria-label="Borrar búsqueda" onclick="S['${id}'].q='';S['${id}'].n=120;pintar();$('#q').focus()">✕</button>`:''}</span>
${meses.length?`<select aria-label="Mes" onchange="S['${id}'].mes=this.value;pintar()"><option value="">📅 Todos los meses</option>${meses.map(m=>`<option value="${m}" ${m===s.mes?'selected':''}>${nomMes(m)}</option>`).join('')}</select>`:''}
${filtrables.length?`<button class="seg${s.panel||nAct?' on':''}" onclick="S['${id}'].panel=!S['${id}'].panel;pintar()">⚙️ Filtros${nAct?' ('+nAct+')':''}</button>`:''}</div>
${s.panel?`<div class="fpanel">${filtrables.map(sel).join('')}</div>`:''}
${nAct?`<div class="act">${Object.entries(s.fl).filter(([c,v])=>v).map(([c,v])=>`<span class="chip g">${esc(titulo(c))}: <b>${esc(v)}</b> <a onclick="S['${id}'].fl['${esc(c)}']='';pintar()">✕</a></span>`).join('')}</div>`:''}
${(LASTR[id]={r,fcol,filtrables,tk},'')}<div class="res"><span class="chip ck" onclick="detCol('${id}','')">${r.length} de ${rows.length} ›</span>${sumables.map(c=>`<span class="chip g ck" onclick="detCol('${id}',this.dataset.c)" data-c="${esc(c)}">${esc(titulo(c))}: <b>${fmt(sum(r,c))}</b> ›</span>`).join('')}
<span class="sp"></span>${hayF?`<button class="lnk" onclick="S['${id}']={...S['${id}'],q:'',fl:{},mes:''};pintar()">✕ Limpiar</button>`:''}
<span class="segs">${vbtn('gr','📊 Gráfico')}${t.foto?vbtn('g','🖼️ Galería'):''}${vbtn('t','▦ Tarjetas')}${vbtn('l','☰ Tabla')}</span></div>
${modo==='gr'?grafVista(id,r,fcol,md,filtrables,tk,s):modo==='g'&&t.foto?galeria():modo==='t'?`<div class="cards">${r.slice(0,s.n).map(x=>`<div class="it"${id==='alumnas'?` style="cursor:pointer" onclick="ficha(this.dataset.k)" data-k="${esc(x['ID Alumna'])}"`:''}>${t.foto?`<div class="itf">${foto(x[t.foto])}</div>`:''}<div class="itb"><div class="ith"><b>${titulo1(x)}</b>${lado(x)}</div>
<dl>${C.filter(c=>c!=='Foto').map(c=>x[c]==null||x[c]===''?'':`<div><dt>${esc(titulo(c))}</dt><dd>${cell(c,x[c],x)}</dd></div>`).join('')}</dl></div></div>`).join('')||'<p class="mu">Sin resultados con estos filtros.</p>'}</div>`
:`<div class="tw"><table><thead><tr>${C.map(c=>`<th onclick="orden('${id}',this.dataset.c)" data-c="${esc(c)}">${esc(titulo(c))}${s.sc===c?(s.asc>0?' ▲':' ▼'):''}</th>`).join('')}</tr></thead>
<tbody>${r.slice(0,s.n).map(x=>`<tr${id==='alumnas'?` style="cursor:pointer" onclick="ficha(this.dataset.k)" data-k="${esc(x['ID Alumna'])}"`:''}>${C.map(c=>`<td>${cell(c,x[c],x)}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`}
${r.length>s.n?`<button class="more" onclick="S['${id}'].n+=200;pintar()">Ver más (${r.length-s.n} restantes)</button>`:''}</div>`}
// ---- Gráficas (v12): ayudas comunes ----
const MESES=['ene','feb','mar','abr','may','jun','jul','ago','sep','oct','nov','dic'];
const mesC=m=>{const[y,mm]=String(m).split('-');return MESES[+mm-1]+' '+y.slice(2)};
const mesL=m=>{const[y,mm]=String(m).split('-');return['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'][+mm-1]+' '+y};
const hoyM=()=>{const d=new Date();return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')};
const cmp=v=>{const a=Math.abs(v||0),s=v<0?'-':'';return a>=1e6?s+'$'+(a/1e6).toFixed(1).replace('.',',')+' M':a>=1e3?s+'$'+Math.round(a/1e3)+' mil':s+'$'+Math.round(a)};
const pctTxt=p=>(p>0?'+':'')+p.toFixed(0)+'%';
const PAL=['#22a94b','#1e3a8a','#f59e0b','#ef4444','#8b5cf6','#06b6d4','#ec4899','#94a3b8'];
let _gid=0;
function irMes(m){tab='resumen';S.balm=m;pintar();setTimeout(()=>{const d=document.getElementById('detmes');if(d)d.scrollIntoView({behavior:'smooth',block:'start'})},60)}
function fil(id,c,v){const s=S[id];s.fl[c]=v;s.n=120;pintar()}
// Barras dobles entradas/gastos por mes, con balance del mes arriba y 🏆 en el mejor mes
function combo(L,G,B,click){const n=L.length;if(!n)return '<p class="mu">Sin movimientos con fecha.</p>';
const k='c'+(++_gid),st=Math.max(64,Math.min(120,Math.floor(900/n))),W=n*st+56,H=284,T=48,P=186,base=T+P;
const mx=Math.max(...L.map(x=>Math.max(x.e,x[G])),1),bw=Math.max(10,Math.min(24,st/3.4)),cx=i=>52+i*st+st/2,y=v=>base-Math.max(0,v)/mx*P;
const best=L.reduce((a,x)=>x[B]>a[B]?x:a,L[0]),hoy=hoyM();
const grid=[0,.25,.5,.75,1].map(f=>`<line x1="48" x2="${W}" y1="${y(mx*f)}" y2="${y(mx*f)}" stroke="#e2e8f0" ${f?'stroke-dasharray="3 4"':''}/><text x="44" y="${y(mx*f)+4}" font-size="10" text-anchor="end" fill="#94a3b8">${cmp(mx*f)}</text>`).join('');
return `<div class="chartw"><svg viewBox="0 0 ${W} ${H}" width="${W}" height="${H}" class="combo" role="img" aria-label="Entradas y gastos por mes">
<defs><linearGradient id="${k}e" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#4ade80"/><stop offset="1" stop-color="#15803d"/></linearGradient>
<linearGradient id="${k}g" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#fca5a5"/><stop offset="1" stop-color="#dc2626"/></linearGradient></defs>${grid}
${L.map((x,i)=>{const c=cx(i),b=x[B],cur=x.m===hoy;return `<g class="cg"${click?` onclick="${click}('${x.m}')"`:''}><title>${mesL(x.m)}${cur?' (en curso)':''}
Entradas: ${fmt(x.e)}
Gastos: ${fmt(x[G])}
Balance: ${fmt(b)}</title>
<rect class="hov" x="${c-st/2+3}" y="6" width="${st-6}" height="${H-10}" rx="10"/>
<rect class="bar" x="${c-bw-2}" y="${y(x.e)}" width="${bw}" height="${base-y(x.e)}" rx="5" fill="url(#${k}e)" style="animation-delay:${i*45}ms"/>
<rect class="bar" x="${c+2}" y="${y(x[G])}" width="${bw}" height="${base-y(x[G])}" rx="5" fill="url(#${k}g)" style="animation-delay:${i*45+25}ms"/>
<rect x="${c-st/2+6}" y="12" width="${st-12}" height="22" rx="11" fill="${b<0?'#fee2e2':'#dcfce7'}"/>
<text x="${c}" y="27" font-size="10.5" font-weight="800" text-anchor="middle" fill="${b<0?'#b91c1c':'#15803d'}">${b<0?'▼':'▲'} ${cmp(b)}</text>
${x===best&&b>0?`<text x="${c}" y="${base+21}" font-size="15" text-anchor="middle">🏆</text>`:''}
<text x="${c}" y="${H-8}" font-size="11" text-anchor="middle" fill="${cur?'#1e3a8a':'#64748b'}" font-weight="${cur?800:500}">${mesC(x.m)}${cur?' •':''}</text></g>`}).join('')}</svg></div>
<div class="ley"><span><i style="background:#22c55e"></i>Entradas</span><span><i style="background:#ef4444"></i>Gastos</span><span><b class="pos">▲</b> / <b class="neg">▼</b> balance del mes</span><span>🏆 mejor mes</span><span>• mes en curso</span></div>`}
// Línea de acumulado con área sombreada
function acumulado(L,A){const n=L.length,st=Math.max(64,Math.min(120,Math.floor(900/n))),W=n*st+56,H=220,T=30,P=150,k='a'+(++_gid);
const vals=L.map(x=>x[A]),lo=Math.min(0,...vals),hi=Math.max(0,...vals),rg=(hi-lo)||1,cx=i=>52+i*st+st/2,y=v=>T+(hi-v)/rg*P,z=y(0);
const line=L.map((x,i)=>cx(i)+','+y(x[A])).join(' ');
return `<div class="chartw"><svg viewBox="0 0 ${W} ${H}" width="${W}" height="${H}" role="img" aria-label="Acumulado"><defs><linearGradient id="${k}" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#3b82f6" stop-opacity=".35"/><stop offset="1" stop-color="#3b82f6" stop-opacity="0"/></linearGradient></defs>
<line x1="48" x2="${W}" y1="${z}" y2="${z}" stroke="#94a3b8" stroke-dasharray="4 4"/><text x="44" y="${z+4}" font-size="10" text-anchor="end" fill="#64748b">$0</text>
<polygon points="${cx(0)},${z} ${line} ${cx(n-1)},${z}" fill="url(#${k})"/><polyline class="ln" points="${line}" fill="none" stroke="#1e3a8a" stroke-width="3" stroke-linejoin="round" stroke-linecap="round"/>
${L.map((x,i)=>`<circle cx="${cx(i)}" cy="${y(x[A])}" r="6" fill="${x[A]<0?'#ef4444':'#22a94b'}" stroke="#fff" stroke-width="2"><title>${mesL(x.m)}: ${fmt(x[A])}</title></circle><text x="${cx(i)}" y="${y(x[A])-12}" font-size="10.5" text-anchor="middle" fill="#1e1b4b" font-weight="700">${cmp(x[A])}</text><text x="${cx(i)}" y="${H-6}" font-size="11" text-anchor="middle" fill="#64748b">${mesC(x.m)}</text>`).join('')}</svg></div>`}
// Barras verticales por mes (una serie) con línea de promedio
function barrasV(it,money,id){const n=it.length,st=Math.max(56,Math.min(110,Math.floor(880/n))),W=n*st+56,H=236,T=30,P=164,base=T+P,k='v'+(++_gid);
const mx=Math.max(...it.map(x=>x[1]),1),y=v=>base-Math.max(0,v)/mx*P,cx=i=>52+i*st+st/2,bw=Math.min(34,st*.55),best=it.reduce((a,x)=>x[1]>a[1]?x:a,it[0]),hoy=hoyM(),prom=it.reduce((s,x)=>s+x[1],0)/n;
const f=v=>money?cmp(v):String(Math.round(v));
return `<div class="chartw"><svg viewBox="0 0 ${W} ${H}" width="${W}" height="${H}" class="combo" role="img" aria-label="Por mes"><defs><linearGradient id="${k}" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#22a94b"/><stop offset="1" stop-color="#1e3a8a"/></linearGradient></defs>
${[0,.5,1].map(g=>`<line x1="48" x2="${W}" y1="${y(mx*g)}" y2="${y(mx*g)}" stroke="#e2e8f0" ${g?'stroke-dasharray="3 4"':''}/><text x="44" y="${y(mx*g)+4}" font-size="10" text-anchor="end" fill="#94a3b8">${f(mx*g)}</text>`).join('')}
${it.map(([m,v],i)=>{const cur=m===hoy;return `<g class="cg" onclick="S['${id}'].mes='${m}';S['${id}'].n=120;pintar()"><title>${mesL(m)}: ${money?fmt(v):v}</title>
<rect class="hov" x="${cx(i)-st/2+3}" y="4" width="${st-6}" height="${H-8}" rx="10"/>
<rect class="bar" x="${cx(i)-bw/2}" y="${y(v)}" width="${bw}" height="${base-y(v)}" rx="6" fill="url(#${k})" style="animation-delay:${i*45}ms"/>
<text x="${cx(i)}" y="${y(v)-6}" font-size="10.5" font-weight="700" text-anchor="middle" fill="#1e1b4b">${f(v)}</text>
${m===best[0]&&id!=='gastos'&&id!=='merc'?`<text x="${cx(i)}" y="${base+20}" font-size="14" text-anchor="middle">🏆</text>`:''}
<text x="${cx(i)}" y="${H-6}" font-size="11" text-anchor="middle" fill="${cur?'#1e3a8a':'#64748b'}" font-weight="${cur?800:500}">${mesC(m)}${cur?' •':''}</text></g>`}).join('')}
<line x1="48" x2="${W}" y1="${y(prom)}" y2="${y(prom)}" stroke="#f59e0b" stroke-width="1.5" stroke-dasharray="6 4"/><text x="52" y="${y(prom)-5}" font-size="10" text-anchor="start" fill="#b45309" font-weight="700">promedio ${f(prom)}</text></svg></div>`}
function tendencia(it,money,malo){if(it.length<2)return '';const[m1,v1]=it[it.length-1],[m0,v0]=it[it.length-2],d=v0?(v1-v0)/v0*100:null,cur=m1===hoyM();
const best=it.reduce((a,x)=>x[1]>a[1]?x:a,it[0]),bien=d!=null&&((d>=0)!==!!malo);
return `<div class="tips">${d!=null?`<span>${d>=0?'📈':'📉'} ${mesL(m1)}${cur?' (en curso)':''}: <b class="${bien?'pos':'neg'}">${pctTxt(d)}</b> vs ${mesL(m0)}</span>`:''}<span>${malo?'🔎':'🏆'} Mes más alto: <b>${mesL(best[0])}</b> (${money?fmt(best[1]):best[1]})</span></div>`}
// Dona con porcentajes; tocar una categoría la filtra
function dona(g,money,id,col){const sum=g.reduce((s,x)=>s+x[1],0),tot=sum||1;let it=g.slice(0,6);const resto=g.slice(6).reduce((s,x)=>s+x[1],0);if(resto>0)it=[...it,['Otros',resto]];
const R=62,C=2*Math.PI*R;let acc=0;
const segs=it.map(([k,v],i)=>{const len=Math.max(0,v)/tot*C,s=`<circle r="${R}" cx="90" cy="90" fill="none" stroke="${PAL[i%PAL.length]}" stroke-width="26" stroke-dasharray="${len} ${C-len}" stroke-dashoffset="${-acc}" transform="rotate(-90 90 90)"><title>${esc(k)}: ${money?fmt(v):v} (${(v/tot*100).toFixed(1)}%)</title></circle>`;acc+=len;return s}).join('');
return `<div class="dona"><svg viewBox="0 0 180 180" width="170" height="170" role="img" aria-label="Distribución">${segs}<text x="90" y="86" text-anchor="middle" font-size="12" fill="#64748b">Total</text><text x="90" y="105" text-anchor="middle" font-size="15" font-weight="800" fill="#1e1b4b">${money?cmp(sum):sum}</text></svg>
<div class="dl">${it.map(([k,v],i)=>{const ok=!(resto>0&&i===it.length-1)&&k!=='(sin dato)';return `<div${ok?` class="cl" onclick="fil('${id}',this.dataset.c,this.dataset.k)" data-c="${esc(col)}" data-k="${esc(k)}"`:''}><i style="background:${PAL[i%PAL.length]}"></i><span title="${esc(k)}">${esc(k)}</span><small class="mu" style="margin:0">${money?cmp(v):v}</small><b>${(v/tot*100).toFixed(0)}%</b></div>`}).join('')}</div></div>`}
function barrasF(items,id,col,money){const mx=Math.max(...items.map(i=>i[1]),1);
return items.slice(0,10).map(([k,v],i)=>`<div class="br"${k!=='(sin dato)'?` onclick="fil('${id}',this.dataset.c,this.dataset.k)" data-c="${esc(col)}" data-k="${esc(k)}"`:''}><span title="${esc(k)}">${i<3?['🥇','🥈','🥉'][i]+' ':''}${esc(k)}</span><i style="width:${v/mx*45}%"></i><em>${money?fmt(v):v}</em></div>`).join('')||'<p class="mu">Sin datos</p>'}
// Vista "📊 Gráfico" para cualquier pestaña de lista (respeta búsqueda y filtros)
function grafVista(id,r,fcol,md,filtrables,tk,s){if(!r.length)return '<p class="mu">Sin resultados con estos filtros.</p>';
const fc=T[id].fc,gc=filtrables.includes(s.gcol)?s.gcol:filtrables.includes(fc)?fc:filtrables[0],malo=id==='gastos'||id==='merc',P=[];
if(fcol){const M={};r.forEach(x=>{const m=String(x[fcol]||'').slice(0,7);if(/^\d{4}-\d{2}$/.test(m))M[m]=(M[m]||0)+(md?num(x[md]):1)});
 const it=Object.keys(M).sort().map(m=>[m,M[m]]);
 if(it.length)P.push(`<div class="pz full"><h3>📅 ${md?esc(titulo(md)):'Registros'} por mes <small class="mu">(toca un mes para filtrarlo)</small></h3>${barrasV(it,!!md,id)}${tendencia(it,!!md,malo)}</div>`)}
if(gc)P.push(`<div class="pz"><h3>🍩 Distribución por <select class="gsel" onchange="S['${id}'].gcol=this.value;pintar()">${filtrables.map(c=>`<option value="${esc(c)}" ${c===gc?'selected':''}>${esc(titulo(c))}</option>`).join('')}</select></h3>${dona(group(r,gc,md),!!md,id,gc)}</div>`);
if(tk&&tk!==gc)P.push(`<div class="pz"><h3>🏅 Top por ${esc(titulo(tk))}${md?` <small class="mu">(${esc(titulo(md))})</small>`:''}</h3>${barrasF(group(r,tk,md),id,tk,!!md)}</div>`);
return `<div class="gv">${P.join('')||'<p class="mu">No hay columnas para graficar.</p>'}</div>`}
// ---- Balance mes a mes: operativo vs total; la inversión inicial se muestra aparte y no se resta ----
// costo promedio por prenda = todo lo comprado de ese código (inicial + reposiciones) ÷ unidades compradas
function costoUnit(){const K=v=>String(v??'').trim().toUpperCase(),m={};tabla('merc').rows.forEach(r=>{const k=K(r['Código Prenda']);if(!k)return;const x=m[k]??={q:0,c:0};x.q+=num(r['Cantidad (+)']);x.c+=num(r['Costo Total ($)'])});
const cu={};for(const k in m)cu[k]=m[k].q?m[k].c/m[k].q:0;return cu}
// Balance: la reposición de stock es gasto; la mercancía inicial es inversión inicial; el costo de lo vendido (cv) es solo informativo
function datosBal(){const M={},add=(m,k,v)=>{if(!m||!v)return;(M[m]??={cl:0,ve:0,op:0,rep:0,cv:0,pre:0,otr:0,inv:0,mc:0,mi:0})[k]+=v};const cu=costoUnit();
const mes=v=>String(v||'').slice(0,7),INV=/inversi[oó]n inicial/i;
tabla('ingresos').rows.forEach(r=>add(mes(r.Fecha),'cl',num(r['Total ($)'])));
tabla('ventas').rows.forEach(r=>{const m=mes(r.Fecha);add(m,'ve',num(r['Total Venta ($)']));add(m,'cv',num(r['Cant. Vendida (-)'])*(cu[String(r['Código Prenda']??'').trim().toUpperCase()]||0))});
tabla('gastos').rows.forEach(r=>{const c=String(r['Clasificación Contable']||'');add(mes(r.Fecha),INV.test(c)?'inv':/^operativo/i.test(c)?'op':/preoperativo/i.test(c)?'pre':'otr',num(r['Valor ($)']))});
tabla('merc').rows.forEach(r=>{const c=String(r['Clasificación']||''),m=mes(r.Fecha),v=num(r['Costo Total ($)']);add(m,'mc',v);if(INV.test(c)){add(m,'mi',v);add(m,'inv',v)}else add(m,'rep',v)});
tabla('activos').rows.forEach(r=>add(mes(r['Fecha Adquisición']),INV.test(String(r['Clasificación']||''))?'inv':'otr',num(r['Valor Total ($)'])));
const ms=Object.keys(M).sort();let aO=0,aT=0;
const L=ms.map(m=>{const x=M[m],e=x.cl+x.ve,gO=x.op+x.rep,gT=gO+x.otr;aO+=e-gO;aT+=e-gT;return{m,...x,e,gO,gT,bO:e-gO,bT:e-gT,aO,aT}});return L}
function balance(){const L=datosBal();
if(!L.length)return '<div class="card">No hay movimientos con fecha.</div>';
const v=S.balv||'tot',G=v==='op'?'gO':'gT',B=v==='op'?'bO':'bT',A=v==='op'?'aO':'aT',modo=S.balmodo||'g';
const tot=k=>L.reduce((s,x)=>s+x[k],0),n=L.length,ult=L[n-1],ant=L[n-2],hoy=hoyM(),enCurso=ult.m===hoy;
const best=L.reduce((a,x)=>x[B]>a[B]?x:a,L[0]),bestE=L.reduce((a,x)=>x.e>a.e?x:a,L[0]);
let racha=0;for(let i=n-1;i>=0&&L[i][B]>=0;i--)racha++;
const pos=L.filter(x=>x[B]>=0).length,inv=tot('inv')+tot('pre'),rec=inv>0?Math.max(0,Math.min(100,ult.aT/inv*100)):0,dE=ant&&ant.e?(ult.e-ant.e)/ant.e*100:null;
// mensajes que motivan, calculados con los datos reales
const msj=[];
if(racha>=2)msj.push(['🔥',`¡Llevas <b>${racha} meses seguidos</b> en positivo!`]);
else if(ult[B]>=0)msj.push(['✅',`${mesL(ult.m)} va en positivo: <b class="pos">${fmt(ult[B])}</b>.`]);
else msj.push(['💪',`${mesL(ult.m)} va en <b class="neg">${fmt(ult[B])}</b>${enCurso?' y el mes aún no termina':''}. ¡A remontar!`]);
const dia=new Date().getDate(),prevF=enCurso&&ant?entradasHasta(ant.m,dia):0,dF=prevF?(ult.e-prevF)/prevF*100:null;
if(dF!=null)msj.push([dF>=0?'📈':'📉',`A esta fecha (día ${dia}) llevas <b>${fmt(ult.e)}</b> de entradas; en ${mesL(ant.m)} a esta misma fecha llevabas ${fmt(prevF)} (<b class="${dF>=0?'pos':'neg'}">${pctTxt(dF)}</b>).`]);
else if(dE!=null)msj.push([dE>=0?'📈':'📉',`Las entradas ${Math.abs(dE)<0.5?'se mantuvieron':dE>=0?'subieron':'bajaron'} <b class="${dE>=0?'pos':'neg'}">${Math.abs(dE).toFixed(0)}%</b> frente a ${mesL(ant.m)}${enCurso?' (el mes actual sigue abierto)':''}.`]);
if(best[B]>0)msj.push(['🏆',`Mejor mes: <b>${mesL(best.m)}</b> con ${fmt(best[B])} de balance.`]);
if(bestE!==best&&bestE.e>0)msj.push(['💰',`Récord de entradas: <b>${mesL(bestE.m)}</b> con ${fmt(bestE.e)}.`]);
if(inv>0)msj.push(['🎯',rec>=100?'¡Con el balance desde que opera ya se recuperó toda la inversión inicial!':`Con el balance desde que opera llevas <b>${rec.toFixed(1)}%</b> de la inversión inicial recuperada.`]);
const K=(t,txt,c,sub)=>`<div class="card kpi" style="cursor:default"><h4>${t}</h4><b class="${c}">${txt}</b><small class="mu">${sub}</small></div>`;
const btn=(k,t)=>`<button class="seg${v===k?' on':''}" onclick="S.balv='${k}';pintar()">${t}</button>`;
const vb=(k,t)=>`<button class="seg sm${modo===k?' on':''}" onclick="S.balmodo='${k}';pintar()">${t}</button>`;
const mxE=Math.max(...L.map(x=>Math.max(x.e,x[G])),1);
let cuerpo;
if(modo==='t')cuerpo=`<div class="meses">${[...L].reverse().map((x,i,arr)=>{const p=arr[i+1],d=p&&p.e?(x.e-p.e)/p.e*100:null;return `<div class="mc${x[B]<0?' neg-b':''}" onclick="irMes('${x.m}')">
<div class="mch"><b>${mesL(x.m)}</b>${x===best&&x[B]>0?'<span>🏆</span>':''}${x.m===hoy?'<span class="chip a">en curso</span>':''}</div>
<div class="mcb"><span>Entradas</span><i style="width:${x.e/mxE*100}%;background:linear-gradient(90deg,#4ade80,#16a34a)"></i><em>${fmt(x.e)}</em></div>
<div class="mcb"><span>Gastos</span><i style="width:${x[G]/mxE*100}%;background:linear-gradient(90deg,#fca5a5,#dc2626)"></i><em>${fmt(x[G])}</em></div>
<div class="mcf"><div><small>Balance</small><b class="${x[B]<0?'neg':'pos'}">${fmt(x[B])}</b></div><div><small>Acumulado</small><b class="${x[A]<0?'neg':'pos'}">${fmt(x[A])}</b></div>${d!=null?`<div><small>Entradas vs mes ant.</small><b class="${d<0?'neg':'pos'}">${pctTxt(d)}</b></div>`:''}</div>
${x.inv+x.pre?`<small class="mu" style="display:block;margin:8px 0 0">🟣 Inversión inicial y preoperativos (aparte): ${fmt(x.inv+x.pre)}</small>`:''}</div>`}).join('')}</div>`;
else if(modo==='l')cuerpo=`<div class="card"><h3>🧾 Detalle mes a mes</h3><div class="tw"><table class="bal"><thead><tr><th>Mes</th><th class="e">Entradas</th><th>Gastos operativos</th><th>Reposición de stock</th><th>Otros</th><th class="s">Gastos desde que opera</th><th class="iv">Preoperativos (inversión)</th><th class="iv">Inversión inicial (incluye mercancía inicial)</th><th class="b">Balance solo operativo</th><th class="b">Balance del mes</th><th>Acum. solo operativo</th><th>Balance a la fecha</th></tr></thead>
<tbody>${L.map(x=>`<tr style="cursor:pointer" onclick="irMes('${x.m}')"><td><b>${mesC(x.m)}</b></td><td class="e">${fmt(x.e)}</td><td>${fmt(x.op)}</td><td>${fmt(x.rep)}</td><td>${fmt(x.otr)}</td><td class="s">${fmt(x.gT)}</td><td class="iv">${fmt(x.pre)}</td><td class="iv">${fmt(x.inv)}</td><td class="b ${x.bO<0?'neg':'pos'}">${fmt(x.bO)}</td><td class="b ${x.bT<0?'neg':'pos'}">${fmt(x.bT)}</td><td class="${x.aO<0?'neg':'pos'}">${fmt(x.aO)}</td><td class="${x.aT<0?'neg':'pos'}">${fmt(x.aT)}</td></tr>`).join('')}
<tr class="tt"><td>Total</td><td class="e">${fmt(tot('e'))}</td><td>${fmt(tot('op'))}</td><td>${fmt(tot('rep'))}</td><td>${fmt(tot('otr'))}</td><td class="s">${fmt(tot('gT'))}</td><td class="iv">${fmt(tot('pre'))}</td><td class="iv">${fmt(tot('inv'))}</td><td class="${tot('bO')<0?'neg':'pos'}">${fmt(tot('bO'))}</td><td class="${tot('bT')<0?'neg':'pos'}">${fmt(tot('bT'))}</td><td></td><td></td></tr></tbody></table></div></div>`;
else cuerpo=`<div class="card" style="margin-bottom:14px"><h3>📊 Entradas vs ${v==='op'?'gastos operativos':'gastos desde que opera'} <small class="mu">(barra verde = lo que entró, roja = lo que salió, arriba el resultado del mes · toca un mes para ver el detalle)</small></h3>${combo(L,G,B,'irMes')}</div>
<div class="card" style="margin-bottom:14px"><h3>📈 Acumulado ${v==='op'?'operativo':'total'} <small class="mu">(lo que llevas sumado mes a mes: si la línea sube, el negocio va acumulando plata; si baja, se está gastando más de lo que entra)</small></h3>${acumulado(L,A)}</div>
<div class="card" style="margin-bottom:14px"><h3>🎯 Metas y logros</h3>${inv>0?`<p class="mu" style="margin:0 0 6px">Recuperación de la inversión inicial (${fmt(inv)}, incluye preoperativos) con el balance desde que opera</p><div class="rec"><i style="width:${rec}%"></i><b>${rec.toFixed(1)}%</b></div>${explicaInv(L,inv)}`:''}
<div class="logros" onclick="detalle('balance')" style="cursor:pointer"><div><span>✅</span><b>${pos} de ${n}</b><small>meses en positivo</small></div><div><span>🔥</span><b>${racha}</b><small>${racha===1?'mes seguido':'meses seguidos'} en positivo</small></div><div><span>📊</span><b>${fmt(tot(B)/n)}</b><small>balance promedio por mes</small></div><div><span>💰</span><b>${fmt(bestE.e)}</b><small>récord de entradas (${mesC(bestE.m)})</small></div></div></div>`;
return `<div class="card" style="margin-bottom:14px"><div class="ctl"><b>Gráficos con:</b>${btn('tot','Todos los gastos desde que opera')}${btn('op','Solo operativos + reposición')}<span class="sp"></span><span class="segs">${vb('g','📊 Gráfico')}${vb('t','▦ Tarjetas')}${vb('l','☰ Tabla')}</span></div>
<p class="mu" style="margin-bottom:0;line-height:1.5"><b>Todos los gastos desde que opera</b> = operativos + reposición de stock + otros. <b>Solo operativos + reposición</b> = deja por fuera los "otros". La mercancía inicial es inversión inicial; la reposición de stock se resta como gasto. En ninguno se restan los preoperativos ni la inversión inicial.</p></div>
${cuentaBal(L)}${cuentaRopa(L)}
${metaMes(enCurso?ult.e:0)}<div class="motiva">${msj.map(([e,t],i)=>`<div style="animation-delay:${i*70}ms"><span>${e}</span><p>${t}</p></div>`).join('')}</div>
${cuerpo}

${S.balm?`<div id="detmes"><div style="display:flex;justify-content:flex-end;margin-top:14px"><button class="bt" onclick="S.balm='';pintar()">✕ Cerrar detalle de ${mesL(S.balm)}</button></div>${detalleMes(S.balm)}</div>`:''}`}
function detalleMes(m){const NM=['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'][+m.slice(5,7)-1]+' '+m.slice(0,4);
const f=r=>String(r.Fecha||r['Fecha Adquisición']||'').startsWith(m),INV=/inversi[oó]n inicial/i;
const ga=tabla('gastos').rows.filter(f),ing=tabla('ingresos').rows.filter(f),ve=tabla('ventas').rows.filter(f),me=tabla('merc').rows.filter(f),ac=tabla('activos').rows.filter(f);
const et=c=>INV.test(c)?'inv.':/^operativo/i.test(c)?'op.':/preoperativo/i.test(c)?'preop.':'otro';
const gastos=group(ga.filter(r=>!INV.test(String(r['Clasificación Contable']||''))&&!/preoperativo/i.test(String(r['Clasificación Contable']||''))).map(r=>({...r,k:(r['Categoría']||'(sin categoría)')+' ('+et(String(r['Clasificación Contable']||''))+')'})),'k','Valor ($)');
const repm=sum(me.filter(r=>!INV.test(String(r['Clasificación']||''))),'Costo Total ($)');if(repm)gastos.push(['Reposición de stock (mercancía)',repm]);const otA=sum(ac.filter(r=>!INV.test(String(r['Clasificación']||''))),'Valor Total ($)');if(otA)gastos.push(['Activos comprados después de abrir',otA]);
const invI=[['Gastos preoperativos',sum(ga.filter(r=>/preoperativo/i.test(String(r['Clasificación Contable']||''))),'Valor ($)')],['Gastos marcados Inversión Inicial',sum(ga.filter(r=>INV.test(String(r['Clasificación Contable']||''))),'Valor ($)')],['Activos fijos',sum(ac.filter(r=>INV.test(String(r['Clasificación']||''))),'Valor Total ($)')],['Mercancía inicial',sum(me.filter(r=>INV.test(String(r['Clasificación']||''))),'Costo Total ($)')]].filter(x=>x[1]);
const entradas=[...group(ing,'Tipo','Total ($)').map(([k,v])=>['Clases: '+k,v]),['Ventas de mercancía',sum(ve,'Total Venta ($)')]].filter(x=>x[1]).sort((a,b)=>b[1]-a[1]);
const lista=(it,c)=>{it=it.sort((a,b)=>b[1]-a[1]);const mx=Math.max(...it.map(i=>i[1]),1);return it.map(([k,v])=>`<div class="br" style="cursor:default"><span title="${esc(k)}">${esc(k)}</span><i style="width:${v/mx*45}%;background:${c}"></i><em>${fmt(v)}</em></div>`).join('')||'<p class="mu">Sin movimientos</p>'};
return `<div class="g c2" style="margin-top:14px"><div class="card"><h3>🟢 Qué entró en ${NM}</h3>${lista(entradas,'var(--p)')}</div><div class="card"><h3>🔴 Gastos de ${NM} <small class="mu">(op. = operativo · los preoperativos van con la inversión)</small></h3>${lista(gastos,'var(--bad)')}</div>
${invI.length?`<div class="card"><h3>🟣 Inversión inicial y preoperativos de ${NM} <small class="mu">(no se restan)</small></h3>${lista(invI,'#7c3aed')}</div>`:''}</div>`}
// ---- Contable (v14d): lo calcula la APP desde las hojas de datos, con criterio contable (no usa la hoja Resumen Contable del Excel) ----
function sinFecha(){const ok=v=>/^\d{4}-\d{2}/.test(String(v||''));const L=[['Ingresos',tabla('ingresos').rows,'Fecha','Total ($)'],['Ventas',tabla('ventas').rows,'Fecha','Total Venta ($)'],['Gastos',tabla('gastos').rows,'Fecha','Valor ($)'],['Mercancía',tabla('merc').rows,'Fecha','Costo Total ($)'],['Activos',tabla('activos').rows,'Fecha Adquisición','Valor Total ($)']];
return L.map(([n,rows,f,v])=>{const m=rows.filter(r=>!ok(r[f]));return[n,m.length,sum(m,v)]}).filter(x=>x[1])}
function contable(){const L=datosBal();if(!L.length)return '<div class="card">No hay movimientos con fecha.</div>';
const t=k=>L.reduce((s,x)=>s+x[k],0),CL=t('cl'),VE=t('ve'),ING=CL+VE,OP=t('op'),REP=t('rep'),OTR=t('otr'),UT=ING-OP-REP-OTR;
const dsg=invDesglose(),INV=dsg.reduce((s,x)=>s+x[1],0),NETO=UT-INV,pct=INV>0?Math.max(0,Math.min(100,UT/INV*100)):0;
const cerr=L.filter(x=>x.m!==hoyM()),base=cerr.length?cerr:L,prom=base.reduce((s,x)=>s+x.bT,0)/base.length,falta=INV-UT,meses=INV>0&&falta>0&&prom>0?Math.ceil(falta/prom):null;
const sf=sinFecha(),h=hoja('contable'),hn=Object.keys(D).find(n=>norm(n).includes('contable'));
// lo que dice la hoja Resumen Contable del Excel, para comparar
const exV=re=>{if(!h)return null;const f=h.filas.find(r=>re.test(String(r[0]??'').trim()));return f?f.find(x=>typeof x==='number')??null:null};
const exU=exV(/^UTILIDAD/i),exI=exV(/^TOTAL INVERTIDO/i);
const ln=(txt,v,sub,tot,c)=>`<div class="cr${tot?' tot':''}"><div class="t"><span>${txt}</span><b class="${c??(v<0?'neg':'')}">${fmt(v)}</b></div>${sub?`<small>${sub}</small>`:''}</div>`;
const sec=(n,tit,exp,body,col)=>`<div class="card csec" style="${col?'border-top-color:'+col:''}"><h3><span class="num">${n}</span>${tit}</h3><div class="cexp">${exp}</div>${body}</div>`;
const comp=exU==null?'':Math.abs(exU-UT)<=1?`<div class="card" style="margin:10px 0;border-left:5px solid var(--ok)">✅ La utilidad coincide con la hoja «${esc(hn)}» del Excel (${fmt(exU)}).</div>`
:`<div class="card" style="margin:10px 0;border-left:5px solid var(--warn);line-height:1.5">ℹ️ <b>Tu Excel dice ${fmt(exU)} de utilidad y aquí sale ${fmt(UT)}</b> (diferencia ${fmt(exU-UT)}).
${Math.abs(exU-UT-REP-OTR)<=1?`La diferencia es exactamente la <b>reposición de stock (${fmt(REP)})</b>${OTR?` + <b>otros gastos y activos comprados después de abrir (${fmt(OTR)})</b>`:''}: la hoja del Excel solo resta los gastos marcados "Operativo", y la app resta todo lo que ha salido para funcionar.`:'Revisa que el Excel esté guardado después del último cambio y que todas las filas tengan fecha (la app no cuenta las que no tienen).'}</div>`;
return `<div class="card intro">📑 <b>Resumen contable, calculado por la app</b> con tus hojas Ingresos, Ventas, Mercancía, Gastos y Activos, con el mismo criterio de la pestaña Resumen: la <b>mercancía inicial es inversión inicial</b> y la <b>reposición de stock es gasto</b>.</div>
${comp}${exI!=null&&Math.abs(exI-INV)>1?`<div class="card" style="margin:10px 0;border-left:5px solid var(--warn)">ℹ️ Total invertido: Excel ${fmt(exI)} · app ${fmt(INV)}. Puede haber filas sin fecha o un Excel sin guardar.</div>`:''}
${sf.length?`<div class="card" style="margin:10px 0;border-left:5px solid var(--warn)">⚠️ Hay filas <b>sin fecha</b> que la app no cuenta: ${sf.map(([n,c,v])=>`${n}: ${c} fila(s), ${fmt(v)}`).join(' · ')}. Ponles fecha en el Excel y vuelve a subirlo.</div>`:''}
<div class="chero" style="margin-top:12px">
<div class="hc ${UT<0?'neg-b':'pos-b'} ck" onclick="detalle('balance')"><span class="ic">💼</span><h4>Utilidad de la operación</h4><b class="${UT<0?'neg':'pos'}">${fmt(UT)}</b><p>${UT>=0?'Lo que ha dejado el día a día desde que abrió. <b>Es positivo:</b> la operación se sostiene sola.':'El día a día ha costado más de lo que ha entrado. <b>Hay que subir entradas o bajar gastos.</b>'}</p></div>
<div class="hc inv-b ck" onclick="detalle('inversion')"><span class="ic">🏗️</span><h4>Invertido para abrir</h4><b>${fmt(INV)}</b><p>Activos, mercancía inicial, preoperativos y gastos de inversión. Se recupera con la utilidad.</p></div>
<div class="hc ${NETO<0?'neg-b':'pos-b'} ck" onclick="detalle('caja')"><span class="ic">⚖️</span><h4>Balance neto (caja real)</h4><b class="${NETO<0?'neg':'pos'}">${fmt(NETO)}</b><p>${NETO<0?'Lo que ha salido del bolsillo hasta hoy contando la inversión. Parte está en prendas sin vender (ver detalle de la ropa).':'Ya volvió todo lo puesto y hay ganancia.'}</p></div></div>
<div class="card" style="margin-bottom:14px"><h3>🎯 ¿Cuánto llevas recuperado de lo invertido?</h3><div class="rec"><i style="width:${pct}%"></i><b>${pct.toFixed(1)}%</b></div>
<div class="mil">${[0,25,50,75,100].map(p=>`<span style="left:${p}%">${p}%</span>`).join('')}</div>
<p class="cexp" style="margin-top:10px">🧮 <b>% recuperado = utilidad de la operación ÷ total invertido = ${fmt(UT)} ÷ ${fmt(INV)}.</b> ${pct>=100?'🎉 ¡Ya se recuperó todo!':`Faltan <b>${fmt(falta)}</b>.`}${meses?` Al ritmo promedio de ${fmt(prom)} de utilidad por mes${cerr.length<L.length?' (sin contar el mes en curso)':''}, faltarían unos <b>${meses} ${meses===1?'mes':'meses'}</b>. Es solo una estimación.`:''}</p></div>
<div class="g c2">
${sec(1,'Resultado de la operación','📌 <b>El día a día.</b> Lo que entra por clases y ventas menos todo lo que ha salido para funcionar, incluida la reposición de stock. No se restan los preoperativos ni la inversión inicial.',
 ln('Ingresos por clases y paquetes',CL,'')+ln('Ventas de mercancía',VE,'')+ln('Total ingresos',ING,'',1)
 +ln('Menos: gastos operativos',-OP,'Gastos marcados "Operativo".')+ln('Menos: reposición de stock',-REP,'Mercancía comprada después de abrir (hoja Mercancía, todo lo que no es "Inversión Inicial").')
 +ln('Menos: otros gastos y activos después de abrir',-OTR,'Gastos con otra clasificación o sin ella + activos "Posterior a Apertura".')
 +ln('Utilidad de la operación (balance a la fecha)',UT,'Es la misma cifra de "Balance a la fecha" en la pestaña Resumen.',1))}
${sec(2,'Lo que se invirtió para abrir','📌 <b>No es gasto del mes a mes.</b> Es la plata puesta para arrancar el negocio, que se recupera con la utilidad. Igual que en tu Excel.',
 dsg.map(([k,v])=>ln(k,v,'')).join('')+ln('Total invertido para abrir',INV,'',1),'#7c3aed')}
${sec(3,'Balance general (caja real)','📌 <b>Todo junto.</b> La utilidad de la operación menos lo invertido para abrir: lo que ha salido del bolsillo hasta hoy.',
 ln('Utilidad de la operación',UT,'')+ln('Menos: total invertido para abrir',-INV,'')+ln('Balance neto (caja real)',NETO,'',1))}
<div>${cuentaRopa(L)}</div></div>
<div class="card" style="margin-top:14px"><h3>📘 ¿Qué significa cada palabra?</h3><div class="glos">
<div><b>Operativo:</b> gasto del día a día que se repite (arriendo, servicios, pagos).</div>
<div><b>Reposición de stock:</b> mercancía comprada después de abrir. Se resta como gasto el día que se compra.</div>
<div><b>Preoperativo:</b> gasto hecho antes de abrir o para poder abrir. Es inversión.</div>
<div><b>Inversión inicial:</b> activos, mercancía inicial y gastos para arrancar. Se recupera con el tiempo.</div>
<div><b>Ganancia real en prendas:</b> ventas − lo que costaron las prendas vendidas (informativo).</div>
<div><b>Utilidad:</b> lo que queda cuando a lo que entra le restas lo que salió para funcionar.</div></div></div>`}

const foto=(id,mini)=>!id?'':`<span class="fbt" onclick="event.stopPropagation()">${!mini&&F.has(id)?`<img class="av" loading="lazy" src="/foto/${id}?w=120&v=${F.get(id)}" onclick="zoom('${id}')">`:''}
<label class="chip cam" title="Tomar foto con la cámara">📸<input type="file" accept="image/*" capture="environment" hidden onchange="subirFoto('${id}',this.files[0])"></label>
<label class="chip" title="Elegir de la galería">🖼️<input type="file" accept="image/*" hidden onchange="subirFoto('${id}',this.files[0])"></label>
${F.has(id)?`<span class="chip r" title="Borrar foto" onclick="borrarFoto('${id}')">✕</span>`:''}</span>`;
function zoom(id,tit=''){const d=document.createElement('div');d.className='lb';
d.innerHTML=`<figure><img src="/foto/${id}?v=${F.get(id)}"><figcaption><b>${esc(id)}</b> ${esc(tit)}</figcaption></figure><button aria-label="Cerrar">✕</button>`;d.onclick=()=>d.remove();document.body.appendChild(d)}
// ---- v14b: desglose de la inversión inicial (mismos datos que usa el balance: solo filas con fecha) ----
function invDesglose(){const INV=/inversi[oó]n inicial/i,cf=r=>/^\d{4}-\d{2}/.test(String(r.Fecha||'')),ca=r=>/^\d{4}-\d{2}/.test(String(r['Fecha Adquisición']||'')),cc=r=>String(r['Clasificación Contable']||'');
return[['Activos fijos marcados "Inversión Inicial"',sum(tabla('activos').rows.filter(r=>ca(r)&&INV.test(String(r['Clasificación']||''))),'Valor Total ($)')],
['Mercancía inicial (ropa/accesorios para abrir)',sum(tabla('merc').rows.filter(r=>cf(r)&&INV.test(String(r['Clasificación']||''))),'Costo Total ($)')],
['Gastos marcados "Preoperativo"',sum(tabla('gastos').rows.filter(r=>cf(r)&&!INV.test(cc(r))&&/preoperativo/i.test(cc(r))),'Valor ($)')],
['Gastos marcados "Inversión Inicial"',sum(tabla('gastos').rows.filter(r=>cf(r)&&INV.test(cc(r))),'Valor ($)')]]}
function explicaInv(L,inv){const t=k=>L.reduce((s,x)=>s+x[k],0),aT=L[L.length-1].aT,p=inv>0?aT/inv*100:0,falta=inv-aT;
return `<div class="cexp" style="margin-top:10px;line-height:1.6">🧮 <b>¿Cómo se calcula este porcentaje?</b><br>
<b>1. Total invertido para abrir = ${fmt(inv)}</b>:<br>
${invDesglose().map(([k,v])=>`&nbsp;&nbsp;• ${k}: <b>${fmt(v)}</b>`).join('<br>')}<br>
<b>2. Recuperado = ${fmt(aT)}.</b> Es el balance a la fecha: clases ${fmt(t('cl'))} + ventas ${fmt(t('ve'))} − gastos operativos ${fmt(t('op'))} − reposición de stock ${fmt(t('rep'))} − otros ${fmt(t('otr'))}.<br>
<b>3. Porcentaje = recuperado ÷ invertido = ${fmt(aT)} ÷ ${fmt(inv)} = ${Math.max(0,p).toFixed(1)}%.</b> ${aT<0?'La operación está en rojo, por eso va en 0%: primero hay que salir del rojo.':falta>0?`Faltan <b>${fmt(falta)}</b>.`:'¡Ya se recuperó todo! 🎉'}</div>`}
// ---- v14e: la cuenta del balance en tarjetas ----
function cuentaBal(L){const t=k=>L.reduce((s,x)=>s+x[k],0),E=t('e'),G=t('gT'),B=E-G,I=t('inv')+t('pre'),caja=B-I;
return `<div class="eqc"><div class="hc pos-b ck" onclick="detalle('entradas')"><span class="ic">🟢</span><h4>Entradas</h4><b class="pos">${fmt(E)}</b><p>clases ${fmt(t('cl'))} + ventas de mercancía ${fmt(t('ve'))}</p>${ver}</div>
<div class="eqo">−</div><div class="hc neg-b ck" onclick="detalle('gastos')"><span class="ic">🔴</span><h4>Gastos desde que opera</h4><b class="neg">${fmt(G)}</b><p>operativos ${fmt(t('op'))} + reposición de stock ${fmt(t('rep'))} + otros ${fmt(t('otr'))}</p>${ver}</div>
<div class="eqo">=</div><div class="hc ${B<0?'neg-b':'pos-b'} ck" onclick="detalle('balance')"><span class="ic">${B<0?'🔻':'✅'}</span><h4>Balance a la fecha</h4><b class="${B<0?'neg':'pos'}">${fmt(B)}</b>
<p>${B<0?`<b>Vamos en rojo por ${fmt(-B)}.</b> Desde que abrió, la operación ha gastado más de lo que ha entrado.`:`<b>Vamos en positivo por ${fmt(B)}.</b> Es lo que ha dejado la operación desde que abrió.`}</p>${ver}</div></div>
<div class="chero" style="margin-bottom:14px">
<div class="hc inv-b ck" onclick="detalle('inversion')"><span class="ic">🟣</span><h4>Invertido para abrir</h4><b>${fmt(I)}</b><p>activos, mercancía inicial y gastos marcados "Inversión Inicial" ${fmt(t('inv'))} + preoperativos ${fmt(t('pre'))}. No se resta en el balance: se recupera con él.</p>${ver}</div>
<div class="hc ${caja<0?'neg-b':'pos-b'} ck" onclick="detalle('caja')"><span class="ic">💵</span><h4>Caja real (incluye inversión)</h4><b class="${caja<0?'neg':'pos'}">${fmt(caja)}</b><p>balance ${fmt(B)} − invertido ${fmt(I)}. ${caja<0?'Es lo que ha salido del bolsillo hasta hoy; parte de esa plata está en prendas sin vender (ver detalle de la ropa).':'Plata que ha quedado en caja.'}</p>${ver}</div></div>`}
// ---- v14d: cuenta de la ropa: ¿dónde está la plata de la mercancía? ----
function valorVentaBodega(){const K=v=>String(v??'').trim().toUpperCase(),m={};tabla('merc').rows.forEach(r=>{const k=K(r['Código Prenda']);if(!k)return;const x=m[k]??={q:0,pv:0};x.q+=num(r['Cantidad (+)']);if(num(r['Precio venta']))x.pv=num(r['Precio venta'])});
tabla('ventas').rows.forEach(r=>{const x=m[K(r['Código Prenda'])];if(x)x.q-=num(r['Cant. Vendida (-)'])});return Object.values(m).reduce((s,x)=>s+Math.max(0,x.q)*x.pv,0)}
function cuentaRopa(L){const t=k=>L.reduce((s,x)=>s+x[k],0),mi=t('mi'),rep=t('rep'),mc=mi+rep,ve=t('ve'),cv=t('cv'),bod=mc-cv,fuera=mc-ve,vv=valorVentaBodega();
const ln=(txt,v,sub,tot,c='')=>`<div class="cr${tot?' tot':''}"><div class="t"><span>${txt}</span><b class="${c}">${fmt(v)}</b></div>${sub?`<small>${sub}</small>`:''}</div>`;
return `<div class="card" style="margin-bottom:14px;border-top:5px solid #0891b2"><h3>👗 Detalle de la ropa <small class="mu">(informativo: no cambia el balance)</small></h3>
<p class="mu" style="margin-top:-6px;line-height:1.45">La mercancía inicial está en la inversión y la reposición de stock en los gastos. Aquí ves qué pasó con toda esa ropa: cuánto dejó de verdad y dónde está la plata que no aparece en caja.</p>
${ln('Mercancía inicial (está en la inversión inicial)',mi,'')}${ln('+ Reposición de stock (está en los gastos)',rep,'')}
${ln('= Total puesto en ropa',mc,'',1)}${ln('Ventas de ropa (lo que se cobró)',ve,'')}
${ln('− Lo que costaron las prendas vendidas',-cv,'Costo promedio de cada código × unidades vendidas.')}
${ln('= Ganancia real en prendas',ve-cv,'Lo que de verdad dejó la venta de ropa.',1,ve-cv<0?'neg':'pos')}
${ln(fuera>=0?'Plata en ropa que aún no ha vuelto (puesto − ventas)':'Las ventas ya superaron lo puesto en ropa',Math.abs(fuera),fuera>=0?'Por eso no la ves en caja: está convertida en prendas.':'Ya volvió toda la plata de la ropa y sobró esto.')}
${ln('📦 Prendas sin vender (al costo)',bod,`Ahí está esa plata.${vv?` Si se venden todas al precio de venta, entrarían unos <b>${fmt(vv)}</b>.`:''}`,1)}</div>`}
// ---- v14g: ingresos por DESCRIPCIÓN (más detallado que Tipo); junta variantes de mayúsculas/espacios ----
function descCol(){const h=hoja('ingresos');return h?(h.cols.find(c=>/^descripci/i.test(c))||'Tipo'):'Tipo'}
function porDescripcion(ing){const dc=descCol(),m={};ing.forEach(r=>{const raw=String(r[dc]??'').trim(),k=norm(raw)||'(sin descripción)';
 const x=m[k]??={nom:raw||'(sin descripción)',n:0,v:0,tipos:{}};x.n++;x.v+=num(r['Total ($)']);const tp=String(r.Tipo||'(sin tipo)').trim();x.tipos[tp]=(x.tipos[tp]||0)+1});
 return{dc,items:Object.values(m).sort((a,b)=>b.v-a.v||b.n-a.n)}}
function descCard(ing){const{dc,items}=porDescripcion(ing),{es}=promoInfo(),mx=Math.max(...items.map(x=>x.v),1),tot=items.reduce((s,x)=>s+x.v,0);
const P=ing.filter(es),sp=sum(P,'Total ($)');
const filas=items.map(x=>{const tp=Object.entries(x.tipos).sort((a,b)=>b[1]-a[1]),cort=/cortes/i.test(x.nom);
 return `<div class="br" onclick="ir('ingresos',this.dataset.c,this.dataset.k)" data-c="${esc(dc)}" data-k="${esc(x.nom)}"><span title="${esc(x.nom)}">${cort?'🎁 ':''}${esc(x.nom)}</span><i style="width:${x.v/mx*45}%"></i><em>${fmt(x.v)}</em></div>
<small class="mu" style="display:block;margin:-4px 0 7px 4px">${x.n} pago(s)${x.v&&tot?' · '+(x.v/tot*100).toFixed(0)+'% de las clases':''}${cort?' · sin cobro':''} · tipo: ${tp.map(([k,n])=>esc(k)+(tp.length>1?' ('+n+')':'')).join(', ')}</small>`}).join('');
return `<div class="card"><h3>🤸 Ingresos por descripción</h3><p class="mu" style="margin-top:-6px">Según la columna <b>${esc(dc)}</b> de Ingresos. Toca una para ver esos pagos.</p>${filas||'<p class="mu">Sin datos</p>'}
<div class="pz2"><div><small>🎁 Con promoción (2x1)</small><b>${fmt(sp)}</b><small>${P.length} pago(s)</small></div><div><small>💵 Sin promoción</small><b>${fmt(tot-sp)}</b><small>${ing.length-P.length} pago(s)</small></div></div></div>`}
// ---- v14b: promoción 2x1 en ingresos ----
function promoInfo(){const h=hoja('ingresos'),pc=h?h.cols.find(c=>/promo|2\s*x\s*1|descuento/i.test(c)):null;
const es=r=>{if(pc){const v=norm(r[pc]??'').trim();return !!v&&!/^(no|0|false|ninguna?|n\/a|-|sin promocion)$/.test(v)}
 return Object.entries(r).some(([c,v])=>!/^alumna|nombre|apellido/i.test(c)&&typeof v==='string'&&/2\s*x\s*1|promo/i.test(v))};return{pc,es}}
function tipoClaseCard(ing){const{pc,es}=promoInfo(),g=group(ing,'Tipo','Total ($)'),mx=Math.max(...g.map(x=>x[1]),1);
const P=ing.filter(es),sp=sum(P,'Total ($)'),sn=sum(ing,'Total ($)')-sp;
const filas=g.slice(0,8).map(([k,v])=>{const pp=sum(ing.filter(r=>(r.Tipo||'(sin dato)')===k&&es(r)),'Total ($)');
 return `<div class="br" onclick="ir('ingresos','Tipo',this.dataset.k)" data-k="${esc(k)}"><span>${esc(k)}</span><i style="width:${v/mx*45}%"></i><em>${fmt(v)}</em></div>${pp?`<small class="mu" style="display:block;margin:-4px 0 6px 4px">🎁 promoción ${fmt(pp)} · 💵 normal ${fmt(v-pp)}</small>`:''}`}).join('');
return `<div class="card"><h3>🤸 Ingresos por tipo de clase</h3>${filas||'<p class="mu">Sin datos</p>'}
<div class="pz2"><div><small>🎁 Con promoción (2x1)</small><b>${fmt(sp)}</b><small>${P.length} pago(s)</small></div><div><small>💵 Sin promoción</small><b>${fmt(sn)}</b><small>${ing.length-P.length} pago(s)</small></div></div>
<p class="mu" style="margin-bottom:0;line-height:1.45">${P.length?(pc?`La promoción se toma de la columna <b>${esc(pc)}</b> del Excel.`:'La promoción se detecta porque el pago dice "2x1" o "promo" en alguna columna.'):'⚠️ No encontré pagos marcados como promoción. Para separarlos, agrega en Ingresos Pole una columna <b>Promoción</b> y escribe <b>2x1</b> cuando aplique (o escribe "2x1" en el tipo u observaciones).'}</p></div>`}
// =================== v14f: detalle al tocar cualquier tarjeta ===================
const tablaMini=(cols,rows)=>rows.length?`<div class="tw" style="max-height:46vh;margin:6px 0 12px"><table><tr>${cols.map(c=>`<th>${c}</th>`).join('')}</tr>${rows.map(r=>`<tr>${r.map(v=>`<td>${v}</td>`).join('')}</tr>`).join('')}</table></div>`:'<p class="mu">Sin datos</p>';
const barrasD=(items,money=1,n=10)=>{items=items.filter(i=>i[1]);const mx=Math.max(...items.map(i=>Math.abs(i[1])),1);return items.slice(0,n).map(([k,v])=>`<div class="br" style="cursor:default"><span title="${esc(k)}">${esc(k)}</span><i style="width:${Math.abs(v)/mx*45}%"></i><em>${money?fmt(v):v}</em></div>`).join('')||'<p class="mu">Sin datos</p>'};
const irBtn=(id,t,col,val)=>`<button class="seg sm" onclick="document.querySelectorAll('.lb').forEach(x=>x.remove());ir('${id}'${col?`,'${col}','${val}'`:''})">${t} ›</button>`;
const H4=t=>`<h4 style="margin:14px 0 4px">${t}</h4>`;
const cls=v=>`<b class="${v<0?'neg':'pos'}">${fmt(v)}</b>`;
const ver='<small class="vd">Toca para ver el detalle ›</small>';
function detalle(k){const L=datosBal(),t=c=>L.reduce((s,x)=>s+x[c],0),INV=/inversi[oó]n inicial/i,cc=r=>String(r['Clasificación Contable']||'');
const ing=tabla('ingresos').rows,ve=tabla('ventas').rows,ga=tabla('gastos').rows,me=tabla('merc').rows,ac=tabla('activos').rows;let h='';
const grande=(rows,n=10)=>tablaMini(['Fecha','Categoría','Concepto','Valor'],rows.slice().sort((a,b)=>num(b['Valor ($)'])-num(a['Valor ($)'])).slice(0,n).map(r=>[fch(r.Fecha),esc(r['Categoría']||''),esc(r['Concepto / Descripción']||''),fmt(num(r['Valor ($)']))]));
if(k==='entradas'){const pm=[...ing.map(r=>({m:r['Método de Pago'],v:num(r['Total ($)'])})),...ve.map(r=>({m:r['Método Pago'],v:num(r['Total Venta ($)'])}))];
 h=`<h3>🟢 Entradas: ${fmt(t('e'))}</h3><p class="mu">Clases y paquetes ${fmt(t('cl'))} + ventas de mercancía ${fmt(t('ve'))}</p>
 ${H4('📅 Mes a mes')}${tablaMini(['Mes','Clases','Ventas','Total'],L.map(x=>[mesC(x.m),fmt(x.cl),fmt(x.ve),`<b>${fmt(x.e)}</b>`]))}
 ${H4('🤸 Clases por descripción')}${tablaMini(['Descripción','Pagos','Valor'],porDescripcion(ing).items.map(x=>[esc(x.nom),x.n,fmt(x.v)]))}${H4('💳 Por método de pago (clases + ventas)')}${barrasD(group(pm,'m','v'))}
 ${H4('👗 Prendas que más dinero dejaron en ventas')}${barrasD(group(ve.map(r=>({k:(r['Código Prenda']||'')+' · '+String(r['Descripción']||'').trim(),v:num(r['Total Venta ($)'])})),'k','v'))}
 <div class="ctl">${irBtn('ingresos','Ver hoja Ingresos')}${irBtn('ventas','Ver hoja Ventas')}</div>`}
else if(k==='gastos'){const op=ga.filter(r=>/^operativo/i.test(cc(r))),otG=ga.filter(r=>!INV.test(cc(r))&&!/^operativo/i.test(cc(r))&&!/preoperativo/i.test(cc(r))),otA=ac.filter(r=>!INV.test(String(r['Clasificación']||''))),rep=me.filter(r=>!INV.test(String(r['Clasificación']||'')));
 h=`<h3>🔴 Gastos desde que opera: ${fmt(t('gT'))}</h3><p class="mu">Operativos ${fmt(t('op'))} + reposición de stock ${fmt(t('rep'))} + otros ${fmt(t('otr'))}. No incluye preoperativos ni inversión inicial.</p>
 ${H4('📅 Mes a mes')}${tablaMini(['Mes','Operativos','Reposición','Otros','Total'],L.map(x=>[mesC(x.m),fmt(x.op),fmt(x.rep),fmt(x.otr),`<b>${fmt(x.gT)}</b>`]))}
 ${H4('🧾 Gastos operativos por categoría')}${barrasD(group(op,'Categoría','Valor ($)'))}
 ${H4('💸 Los 10 gastos operativos más grandes')}${grande(op)}
 ${H4('📦 Reposición de stock por tipo de prenda')}${barrasD(group(rep,'Tipo','Costo Total ($)'))}
 ${otG.length||otA.length?H4('➕ Otros')+tablaMini(['Fecha','Qué','Valor'],[...otG.map(r=>[fch(r.Fecha),esc((r['Categoría']||'')+' · '+(r['Concepto / Descripción']||'')),fmt(num(r['Valor ($)']))]),...otA.map(r=>[fch(r['Fecha Adquisición']),'🏢 '+esc(r['Nombre del Activo']||''),fmt(num(r['Valor Total ($)']))])]):''}
 <div class="ctl">${irBtn('gastos','Ver hoja Gastos')}${irBtn('merc','Ver hoja Mercancía')}</div>`}
else if(k==='balance'){let best=L.reduce((a,x)=>x.bT>a.bT?x:a,L[0]);
 h=`<h3>⚖️ Balance a la fecha: ${fmt(t('bT'))}</h3><p class="mu">Entradas ${fmt(t('e'))} − gastos desde que opera ${fmt(t('gT'))}. Toca un mes para ver qué entró y qué salió.</p>
 ${H4('📅 Mes a mes')}<div class="tw" style="max-height:50vh;margin:6px 0 12px"><table><tr><th>Mes</th><th>Entradas</th><th>Gastos</th><th>Balance</th><th>Acumulado</th></tr>
 ${L.map(x=>`<tr style="cursor:pointer" onclick="document.querySelectorAll('.lb').forEach(x=>x.remove());irMes('${x.m}')"><td><b>${mesC(x.m)}</b>${x===best?' 🏆':''}</td><td>${fmt(x.e)}</td><td>${fmt(x.gT)}</td><td>${cls(x.bT)}</td><td>${cls(x.aT)}</td></tr>`).join('')}</table></div>
 <div class="tips"><span>✅ ${L.filter(x=>x.bT>=0).length} de ${L.length} meses en positivo</span><span>🏆 Mejor mes: ${mesL(best.m)} (${fmt(best.bT)})</span><span>📊 Promedio: ${fmt(t('bT')/L.length)} por mes</span></div>`}
else if(k==='inversion'){const ai=ac.filter(r=>INV.test(String(r['Clasificación']||''))),mi=me.filter(r=>INV.test(String(r['Clasificación']||''))),pre=ga.filter(r=>!INV.test(cc(r))&&/preoperativo/i.test(cc(r))),gi=ga.filter(r=>INV.test(cc(r)));const dsg=invDesglose();
 h=`<h3>🟣 Invertido para abrir: ${fmt(dsg.reduce((s,x)=>s+x[1],0))}</h3>${barrasD(dsg)}
 ${H4(`🏢 Activos fijos (${ai.length})`)}${tablaMini(['Activo','Categoría','Cant.','Valor'],ai.slice().sort((a,b)=>num(b['Valor Total ($)'])-num(a['Valor Total ($)'])).map(r=>[esc(r['Nombre del Activo']||''),esc(r['Categoría']||''),esc(r.Cantidad??''),fmt(num(r['Valor Total ($)']))]))}
 ${H4('🔨 Gastos preoperativos por categoría')}${barrasD(group(pre,'Categoría','Valor ($)'))}${H4('💸 Los 10 preoperativos más grandes')}${grande(pre)}
 ${gi.length?H4('🧾 Gastos marcados "Inversión Inicial"')+grande(gi,50):''}
 ${H4('👗 Mercancía inicial por tipo de prenda')}${barrasD(group(mi,'Tipo','Costo Total ($)'))}
 <div class="ctl">${irBtn('activos','Ver hoja Activos')}${irBtn('gastos','Ver hoja Gastos')}${irBtn('merc','Ver hoja Mercancía')}</div>`}
else if(k==='caja'){let a=0;const I=t('inv')+t('pre'),B=t('bT');
 h=`<h3>💵 Caja real: ${fmt(B-I)}</h3><p class="mu">Balance a la fecha ${fmt(B)} − invertido para abrir ${fmt(I)}. Es lo que ha salido (o entrado) del bolsillo contando todo.</p>
 ${H4('📅 Mes a mes, contando la inversión')}${tablaMini(['Mes','Balance del mes','Inversión del mes','Caja del mes','Caja acumulada'],L.map(x=>{const iv=x.inv+x.pre,c=x.bT-iv;a+=c;return[mesC(x.m),cls(x.bT),fmt(iv),cls(c),cls(a)]}))}
 <p class="cexp">💡 Parte de esa plata no se perdió: está en <b>prendas sin vender</b> (${fmt(t('mc')-t('cv'))} al costo) y en los <b>activos</b> del local. Mira el detalle de la ropa en Contable.</p>`}
else if(k==='alumnas'){const I=infoAlumnas(),al=tabla('alumnas').rows;
 h=`<h3>🎓 Alumnas: ${al.length}</h3>${H4('📲 Situación de pagos')}${barrasD(group(I.map(x=>({s:x.sit})),'s'),0)}
 ${H4('🏷️ Estado en el Excel')}${barrasD(group(al.map(a=>({...a,Estado:a.Estado||'(vacío)'})),'Estado'),0)}
 ${H4('🏆 Las que más han pagado')}${tablaMini(['Alumna','Pagos','Total','Último pago'],I.map(x=>[x,(pagosPorAlumna()[x.id]||[]).reduce((s,r)=>s+num(r['Total ($)']),0)]).sort((a,b)=>b[1]-a[1]).slice(0,15).map(([x,v])=>[`<a class="lnk" onclick="ficha('${esc(x.id)}')">${esc(nomA(x.a))}</a>`,x.n,fmt(v),x.ul||'—']))}
 <div class="ctl">${irBtn('alumnas','Ver hoja Alumnas')}<button class="seg sm" onclick="document.querySelectorAll('.lb').forEach(x=>x.remove());tab='seg';pintar()">Ver Seguimiento ›</button></div>`}
else if(k==='activos'){h=`<h3>🏢 Activos fijos: ${fmt(sum(ac,'Valor Total ($)'))}</h3>${H4('Por categoría')}${barrasD(group(ac,'Categoría','Valor Total ($)'))}${H4('Por estado')}${barrasD(group(ac,'Estado','Valor Total ($)'))}
 ${H4('Todos')}${tablaMini(['Activo','Estado','Clasificación','Valor'],ac.slice().sort((a,b)=>num(b['Valor Total ($)'])-num(a['Valor Total ($)'])).map(r=>[esc(r['Nombre del Activo']||''),esc(r.Estado||''),esc(r['Clasificación']||''),fmt(num(r['Valor Total ($)']))]))}<div class="ctl">${irBtn('activos','Ver hoja Activos')}</div>`}
else if(k.startsWith('ex')){existencias();const E=EXL,P=(x)=>`<b>${esc(x['Código'])}</b> ${esc(x.Desc)}${x.Talla&&x.Talla!=='-'?' · '+esc(x.Talla):''}`;
 if(k==='exStock')h=`<h3>📦 Productos con existencia (${E.filter(x=>x.ex>0).length})</h3>${tablaMini(['Producto','Existencia','Costo','Precio venta'],E.filter(x=>x.ex>0).sort((a,b)=>b.ex-a.ex).map(x=>[P(x),x.ex,fmt(x.vc),fmt(x.vv)]))}`;
 if(k==='exMov')h=`<h3>🔁 Entradas y ventas por producto</h3><p class="mu">Primero los más vendidos.</p>${tablaMini(['Producto','Entradas','Vendidas','Quedan'],E.slice().sort((a,b)=>b.ven-a.ven).map(x=>[P(x),x.ent,x.ven,`<b>${x.ex}</b>`]))}`;
 if(k==='exCosto')h=`<h3>💰 Inventario a costo: ${fmt(E.reduce((s,x)=>s+x.vc,0))}</h3><p class="mu">Lo que costó lo que queda (existencia × costo promedio).</p>${tablaMini(['Producto','Quedan','Costo unidad','Valor'],E.filter(x=>x.vc>0).sort((a,b)=>b.vc-a.vc).map(x=>[P(x),x.ex,fmt(x.cu),`<b>${fmt(x.vc)}</b>`]))}`;
 if(k==='exVenta')h=`<h3>🏷️ Inventario a precio de venta: ${fmt(E.reduce((s,x)=>s+x.vv,0))}</h3><p class="mu">Lo que entraría si vendes todo lo que queda.</p>${tablaMini(['Producto','Quedan','Precio','Valor'],E.filter(x=>x.vv>0).sort((a,b)=>b.vv-a.vv).map(x=>[P(x),x.ex,fmt(x.pv),`<b>${fmt(x.vv)}</b>`]))}`;
 if(k==='exGan')h=`<h3>📈 Ganancia en ventas: ${fmt(E.reduce((s,x)=>s+x.gan,0))}</h3><p class="mu">Por producto: lo vendido − lo que costó.</p>${tablaMini(['Producto','Vendidas','Vendido','Costo','Ganancia'],E.filter(x=>x.ven).sort((a,b)=>b.gan-a.gan).map(x=>[P(x),x.ven,fmt(x.ing),fmt(x.ven*x.cu),cls(x.gan)]))}`;
 if(k==='exQuieto')h=`<h3>😴 Prendas quietas (${E.filter(x=>x.quieto).length})</h3><p class="mu">Con existencia y sin venderse en más de 60 días. Pueden servir para una promoción.</p>${tablaMini(['Producto','Quedan','Días quieta','Valor a costo'],E.filter(x=>x.quieto).sort((a,b)=>b.dq-a.dq).map(x=>[P(x),x.ex,x.dq,fmt(x.vc)]))}`;
 if(k==='exAgot')h=`<h3>⛔ Agotados y última unidad</h3>${tablaMini(['Producto','Quedan','Vendidas'],E.filter(x=>x.ex<=1).sort((a,b)=>a.ex-b.ex||b.ven-a.ven).map(x=>[P(x),`<b>${x.ex}</b>`,x.ven]))}<div class="ctl"><button class="seg sm on" onclick="listaCompras()">🛒 Lista de compras</button></div>`}
if(h)modal(h)}
// total de una columna de dinero en cualquier hoja (respeta búsqueda y filtros)
let LASTR={};
function detCol(id,c){const o=LASTR[id];if(!o)return;const{r,fcol,filtrables,tk}=o,val=x=>c?num(x[c]):1,tot=r.reduce((s,x)=>s+val(x),0),M={};
if(fcol)r.forEach(x=>{const m=String(x[fcol]||'').slice(0,7);if(/^\d{4}-\d{2}$/.test(m))M[m]=(M[m]||0)+val(x)});
modal(`<h3>${c?esc(titulo(c)):'Registros'}: ${c?fmt(tot):tot}</h3><p class="mu">${r.length} registro(s) con la búsqueda y filtros actuales.</p>
${fcol?H4('📅 Por mes')+tablaMini(['Mes',c?'Total':'Registros'],Object.keys(M).sort().map(m=>[mesL(m),c?fmt(M[m]):M[m]])):''}
${filtrables.filter(f=>!/nombre|apellido|^cel|correo|direcci|tel[eé]f|^id |notas|descripci|nacimiento|^fecha/i.test(f)).slice(0,4).map(f=>H4('Por '+esc(titulo(f)))+barrasD(group(r,f,c||undefined),!!c,8)).join('')}
${tk&&!filtrables.includes(tk)?H4('🏅 Top por '+esc(titulo(tk)))+barrasD(group(r,tk,c||undefined),!!c,10):''}`)}
// =================== v14: funciones nuevas ===================
let EXL=[],AJ={};
const fch=v=>v?String(v).slice(0,10):'—';
const dias=f=>{const t=Date.parse(String(f||'').slice(0,10)+'T12:00:00');return isNaN(t)?null:Math.max(0,Math.floor((Date.now()-t)/864e5))};
const nomA=a=>[a.Nombre,a.Apellidos].filter(Boolean).join(' ');
const telCol=()=>{const h=hoja('alumnas');return h?h.cols.find(c=>/^cel\b|tel[eé]f|celular|whats|m[oó]vil|contacto/i.test(c)):null};
const telDe=a=>{const c=telCol();if(!c)return '';let d=String(a[c]??'').replace(/\.0$/,'').replace(/\D/g,'');if(d.length===10&&d[0]==='3')d='57'+d;return d.length>=11&&d.length<=15?d:''};
const waLink=(tel,txt)=>`https://wa.me/${tel}?text=${encodeURIComponent(txt)}`;
function pagosPorAlumna(){const m={};tabla('ingresos').rows.forEach(r=>{const k=String(r['ID Alumna (auto)']||'');if(!k.startsWith('A-'))return;(m[k]??=[]).push(r)});
Object.values(m).forEach(a=>a.sort((x,y)=>String(x.Fecha||'').localeCompare(String(y.Fecha||''))));return m}
function modal(html){const d=document.createElement('div');d.className='lb';d.innerHTML=`<div class="mod">${html}<button class="modx" aria-label="Cerrar">✕</button></div>`;
d.onclick=e=>{if(e.target===d||e.target.classList.contains('modx'))d.remove()};document.body.appendChild(d);return d}
async function copiar(t){try{await navigator.clipboard.writeText(t);toast('✅ Copiado')}catch(e){toast('❌ No se pudo copiar: selecciona el texto y cópialo a mano',5000)}}
async function guardarAjustes(o){try{const r=await fetch('/api/ajustes',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(o)});const j=await r.json().catch(()=>({}));
if(!r.ok)throw new Error(j.detail||'No se pudo guardar');AJ=j;toast('✅ Guardado para todos los teléfonos');pintar()}catch(e){toast('❌ '+e.message,6000)}}

// ---- Ficha de alumna ----
function ficha(id){const a=tabla('alumnas').rows.find(x=>String(x['ID Alumna'])===String(id));if(!a){toast('No encontré esa alumna');return}
const P=pagosPorAlumna()[id]||[],tot=P.reduce((s,r)=>s+num(r['Total ($)']),0),ul=P[P.length-1],d=ul?dias(ul.Fecha):null,tel=telDe(a);
const meses=new Set(P.map(r=>String(r.Fecha||'').slice(0,7)).filter(Boolean)).size;
const fuera=['ID Alumna','Nombre','Apellidos','Estado','Total pagado ($)'];
const extra=Object.entries(a).filter(([c,v])=>v!=null&&v!==''&&c!=='nan'&&!OCULTAS.test(c)&&!fuera.includes(c));
modal(`<div class="fich">${F.has(id)?`<img class="ficf" src="/foto/${esc(id)}?w=200&v=${F.get(id)}">`:'<div class="ficf noph">🎓</div>'}
<div><h3>${esc(nomA(a))}</h3><small class="mu">${esc(id)}</small> ${a.Estado?`<span class="chip">${esc(a.Estado)}</span>`:''}</div></div>
<div class="fk"><div><small>Total pagado</small><b class="pos">${fmt(tot)}</b></div><div><small>Pagos</small><b>${P.length}</b></div><div><small>Meses con pago</small><b>${meses}</b></div>
<div><small>Último pago</small><b class="${d!=null&&d>35?'neg':''}">${ul?fch(ul.Fecha):'—'}</b>${d!=null?`<small>hace ${d} días</small>`:''}</div>${(()=>{const i=infoAlumnas().find(x=>x.id===String(id));return i?`<div><small>Situación</small><b>${esc(i.sit)}</b>${i.g?`<small>paga cada ~${i.g} días</small>`:''}</div>`:''})()}</div>
${tel?`<a class="wa" target="_blank" rel="noopener" href="${waLink(tel,'Hola '+(a.Nombre||'')+' 👋')}">💬 Escribir por WhatsApp</a>`:telCol()?'<p class="mu">Sin teléfono válido en el Excel.</p>':''}
<h4 style="margin:14px 0 6px">💳 Pagos (${P.length})</h4>${P.length?`<div class="tw" style="max-height:40vh"><table><tr><th>Fecha</th><th>Tipo</th><th>Método</th><th>Valor</th></tr>
${P.slice().reverse().map(r=>`<tr><td>${fch(r.Fecha)}</td><td>${esc(r.Tipo||'')}</td><td>${esc(r['Método de Pago']||'')}</td><td><b>${fmt(num(r['Total ($)']))}</b></td></tr>`).join('')}</table></div>`:'<p class="mu">Todavía no tiene pagos registrados en Ingresos.</p>'}
${extra.length?`<h4 style="margin:14px 0 6px">📋 Datos</h4><div class="it" style="display:block"><dl>${extra.map(([c,v])=>`<div><dt>${esc(titulo(c))}</dt><dd>${esc(v)}</dd></div>`).join('')}</dl></div>`:''}`)}

// ---- Seguimiento (v14b): alertas por días sin pagar y por cambio de ritmo ----
const diasAlerta=()=>num(AJ.dias_alerta)||45;
function infoAlumnas(){const al=tabla('alumnas').rows,P=pagosPorAlumna(),hoy=hoyM(),t=new Date(),pm=new Date(t.getFullYear(),t.getMonth()-1,1),
ant=pm.getFullYear()+'-'+String(pm.getMonth()+1).padStart(2,'0'),U=diasAlerta();
return al.map(a=>{const id=String(a['ID Alumna']),p=P[id]||[],ms=new Set(p.map(r=>String(r.Fecha||'').slice(0,7))),ul=p[p.length-1],d=ul?dias(ul.Fecha):null;
 const fs=[...new Set(p.map(r=>fch(r.Fecha)).filter(f=>f!=='—'))].sort(),gaps=[];for(let i=1;i<fs.length;i++)gaps.push((Date.parse(fs[i])-Date.parse(fs[i-1]))/864e5);
 const g=gaps.length>=2?Math.round(gaps.slice().sort((x,y)=>x-y)[Math.floor(gaps.length/2)]):null; // ritmo = mediana de días entre pagos (mínimo 3 pagos)
 const este=ms.has(hoy),antM=ms.has(ant),rompe=!este&&g!=null&&g>=7&&d!=null&&d>Math.max(g*1.5,g+10);
 const sit=!p.length?'Sin pagos':este?'Al día':d>U?'Alejándose':antM?'Pendiente este mes':'Sin pagar este mes';
 const niv=d==null||d<=U?'':d>=U*2?'r':d>=U*1.4?'n':'a';
 return{a,id,n:p.length,ul:ul?fch(ul.Fecha):'',d,este,ant:antM,tel:telDe(a),g,rompe,sit,niv}})}
let SEGH={};
function verGrupo(k){const g=SEGH[k];if(!g)return;modal(`<h3>${g[0]}</h3><p class="mu" style="margin:4px 0 10px">${g[1]} Toca un nombre para ver su ficha.</p>${g[2]}`)}
const chipDias=x=>x.niv?`<span class="dch ${x.niv}">${x.niv==='r'?'🔴':x.niv==='n'?'🟠':'🟡'} ${x.d} días</span>`:'';
function seguimiento(){const s=S.seg??={edit:false};const L=infoAlumnas(),U=diasAlerta(),hoy=hoyM(),t=new Date(),pm=new Date(t.getFullYear(),t.getMonth()-1,1),
ant=pm.getFullYear()+'-'+String(pm.getMonth()+1).padStart(2,'0');
const az=(x,y)=>nomA(x.a).localeCompare(nomA(y.a),'es');
const rompe=L.filter(x=>x.rompe).sort((x,y)=>y.d/y.g-x.d/x.g),
lejos=L.filter(x=>!x.rompe&&x.sit==='Alejándose').sort((x,y)=>y.d-x.d),
pend=L.filter(x=>!x.rompe&&x.sit==='Pendiente este mes').sort(az),nunca=L.filter(x=>!x.n).sort(az),aldia=L.filter(x=>x.este).length;
const mC=AJ.msg_cobro||'Hola {nombre} 👋, te recordamos que la mensualidad de {mes} en Pole Dance Rojas Sport está pendiente. ¡Te esperamos en clase! 💪';
const mR=AJ.msg_regreso||'Hola {nombre} 👋, ¡te extrañamos en Pole Dance Rojas Sport! Hace {dias} días no te vemos. ¿Te apartamos un cupo esta semana? 💚';
const fill=(m,x)=>m.replace(/\{nombre\}/g,x.a.Nombre||'').replace(/\{mes\}/g,mesL(hoy)).replace(/\{dias\}/g,x.d??'');
const tc=telCol();
const fila=(x,m,extra='')=>`<div class="sg"><div class="sgn" onclick="ficha(this.dataset.k)" data-k="${esc(x.id)}"><b>${esc(nomA(x.a))}</b> ${chipDias(x)}
<small>${x.ul?'Último pago '+x.ul+' · hace '+x.d+' días':'Sin pagos registrados'} · ${x.n} pago(s)${x.g?' · paga cada ~'+x.g+' días':''}</small>${extra}</div>
${m&&x.tel?`<a class="wa sm" target="_blank" rel="noopener" href="${waLink(x.tel,fill(m,x))}" title="Enviar mensaje por WhatsApp">💬 Escribir</a>`:m&&tc?'<span class="chip a" title="Revisa el teléfono en la hoja Alumnas">sin teléfono</span>':''}</div>`;
const lista=(arr,m,vacio,ex)=>arr.length?arr.map(x=>fila(x,m,ex?ex(x):'')).join(''):`<p class="mu">${vacio}</p>`;
// listas para abrir al tocar cada tarjeta de arriba
const exR=x=>`<small class="neg">⚠️ Normalmente paga cada ~${x.g} días y ya lleva ${x.d} (${(x.d/x.g).toFixed(1)} veces su ritmo)</small>`;
const alD=L.filter(x=>x.este).sort((x,y)=>String(y.ul).localeCompare(String(x.ul)));
SEGH={rompe:['🚨 Rompieron su ritmo','Pagaban con regularidad (3 pagos o más) y hoy llevan bastante más tiempo del que acostumbran.',lista(rompe,mR,'Ninguna alumna regular se ha atrasado. 🎉',exR)],
lejos:['👋 Se están alejando',`Más de ${U} días desde su último pago. Primero las más alejadas.`,lista(lejos,mR,'Nadie en este grupo.')],
pend:[`⏰ Pendientes de ${mesL(hoy)}`,`Pagaron en ${mesL(ant)} y todavía no en ${mesL(hoy)}.`,lista(pend,mC,'¡Nadie pendiente! 🎉')],
aldia:['✅ Al día',`Ya pagaron en ${mesL(hoy)}. Primero las que pagaron más reciente.`,lista(alD,'','Nadie ha pagado todavía este mes.')],
nunca:['🆕 Registradas sin pagos','Están en la hoja Alumnas pero no tienen pagos en Ingresos.',lista(nunca,'','Todas tienen al menos un pago. 🎉')]};
const QB=v=>`<button class="seg sm${U===v?' on':''}" onclick="guardarAjustes({dias_alerta:${v}})">${v} días</button>`;
return `<div class="card intro">📲 <b>Seguimiento de alumnas.</b> Primero salen las que más atención necesitan. <b>Toca cualquier tarjeta de arriba</b> para ver quiénes son, o toca un nombre para ver su ficha${tc?' o <b>💬 Escribir</b> para abrir WhatsApp con el mensaje listo':''}.<br>
<span class="dch a">🟡 más de ${U} días</span> <span class="dch n">🟠 más de ${Math.round(U*1.4)} días</span> <span class="dch r">🔴 más de ${U*2} días</span> sin pagar.</div>
${tc?'':`<div class="card" style="margin:10px 0;border-left:5px solid var(--warn)">⚠️ Para los botones de WhatsApp agrega en la hoja <b>Alumnas</b> una columna llamada <b>Teléfono</b> con el celular (10 dígitos, ej. 3001234567) y vuelve a subir el Excel.</div>`}
<div class="g k" style="margin-top:12px">
<div class="card kpi" onclick="verGrupo('rompe')" style="border-top:5px solid var(--bad)"><h4>🚨 Rompieron su ritmo</h4><b class="neg">${rompe.length}</b><small class="mu">eran regulares y ahora se atrasaron</small></div>
<div class="card kpi" onclick="verGrupo('lejos')"><h4>👋 Se están alejando</h4><b>${lejos.length}</b><small class="mu">más de ${U} días sin pagar</small></div>
<div class="card kpi" onclick="verGrupo('pend')"><h4>⏰ Pendientes</h4><b>${pend.length}</b><small class="mu">pagaron en ${mesL(ant)}, aún no en ${mesL(hoy)}</small></div>
<div class="card kpi" onclick="verGrupo('aldia')"><h4>✅ Al día</h4><b class="pos">${aldia}</b><small class="mu">ya pagaron este mes</small></div>
<div class="card kpi" onclick="verGrupo('nunca')"><h4>🆕 Sin pagos</h4><b>${nunca.length}</b><small class="mu">registradas sin ningún pago</small></div></div>
<div class="card" style="margin-bottom:14px"><h3>🔔 ¿Desde cuántos días sin pagar quieres la alerta?</h3><p class="mu" style="margin-top:-6px">Ahora: <b>${U} días</b>. Se guarda para todos los teléfonos.</p>
<div class="ctl">${QB(30)}${QB(45)}${QB(60)}${QB(90)}<input id="diasA" type="number" inputmode="numeric" min="7" max="365" placeholder="Otro" style="width:90px;padding:7px 10px;border:1.5px solid #cbd5e1;border-radius:20px">
<button class="seg sm" onclick="const v=+$('#diasA').value;if(v>=7&&v<=365)guardarAjustes({dias_alerta:v});else toast('Escribe un número entre 7 y 365')">Guardar</button></div></div>
<div class="g c2">
<div class="card" style="border-top:5px solid var(--bad)"><h3>🚨 Rompieron su ritmo</h3><p class="mu" style="margin-top:-6px">Alumnas que pagaban con regularidad (3 pagos o más) y hoy llevan bastante más tiempo del que acostumbran. <b>Son las primeras a las que hay que escribir para no dejarlas ir.</b></p>
${lista(rompe,mR,'Ninguna alumna regular se ha atrasado. 🎉',x=>`<small class="neg">⚠️ Normalmente paga cada ~${x.g} días y ya lleva ${x.d} (${(x.d/x.g).toFixed(1)} veces su ritmo)</small>`)}</div>
<div class="card"><h3>👋 Se están alejando</h3><p class="mu" style="margin-top:-6px">Más de ${U} días desde su último pago. Primero las más alejadas.</p>${lista(lejos,mR,'Nadie en este grupo.')}</div>
<div class="card"><h3>⏰ Pendientes de ${mesL(hoy)}</h3><p class="mu" style="margin-top:-6px">Pagaron el mes pasado y todavía no este mes. Al comienzo del mes es normal que salgan muchas.</p>${lista(pend,mC,'¡Nadie pendiente! 🎉')}</div>
${nunca.length?`<div class="card"><h3>🆕 Registradas sin pagos</h3><p class="mu" style="margin-top:-6px">Están en la hoja Alumnas pero no tienen pagos en Ingresos.</p>${lista(nunca,'','')}</div>`:''}
<div class="card"><h3>✉️ Mensajes de WhatsApp</h3><p class="mu" style="margin-top:-6px">Puedes cambiarlos. Usa <b>{nombre}</b>, <b>{mes}</b> y <b>{dias}</b> y la app los reemplaza por los datos de cada alumna.</p>
${s.edit?`<label class="fsel">Recordatorio de pago (pendientes)<textarea id="mC" rows="3">${esc(mC)}</textarea></label><label class="fsel" style="margin-top:8px">Para las que se alejan o rompieron su ritmo<textarea id="mR" rows="3">${esc(mR)}</textarea></label>
<div class="ctl" style="margin-top:8px"><button class="seg on" onclick="S.seg.edit=false;guardarAjustes({msg_cobro:$('#mC').value,msg_regreso:$('#mR').value})">💾 Guardar</button><button class="seg" onclick="S.seg.edit=false;pintar()">Cancelar</button></div>`
:`<div class="tips" style="flex-direction:column;align-items:stretch"><span>⏰ ${esc(mC)}</span><span>👋 ${esc(mR)}</span></div><button class="seg sm" style="margin-top:8px" onclick="S.seg.edit=true;pintar()">✏️ Cambiar mensajes</button>`}</div></div>`}
// ---- Meta del mes ----
function metaMes(e){const meta=num(AJ.meta),d=new Date(),dm=new Date(d.getFullYear(),d.getMonth()+1,0).getDate(),dia=d.getDate();
if(S.metaEdit||!meta)return `<div class="card" style="margin-bottom:14px"><h3>🎯 Meta de entradas del mes</h3><p class="mu" style="margin-top:-6px">Escribe cuánto quieres que entre este mes (clases + ventas) y la app te muestra cómo vas. Se guarda para todos los teléfonos.</p>
<div class="ctl"><input id="metav" type="number" inputmode="numeric" min="0" step="10000" value="${meta||''}" placeholder="Ej: 3000000" style="padding:10px 14px;border:1.5px solid #cbd5e1;border-radius:30px;font-size:.95rem;flex:1;min-width:150px">
<button class="seg on" onclick="S.metaEdit=false;guardarAjustes({meta:+$('#metav').value||0})">💾 Guardar meta</button>${meta?'<button class="seg" onclick="S.metaEdit=false;pintar()">Cancelar</button>':''}</div></div>`;
const p=e/meta*100,proy=dia?e/dia*dm:0,falta=Math.max(0,meta-e);
return `<div class="card" style="margin-bottom:14px"><h3>🎯 Meta de ${mesL(hoyM())}: ${fmt(meta)} <button class="lnk" onclick="S.metaEdit=true;pintar()">✏️ cambiar</button></h3>
<div class="rec"><i style="width:${Math.min(100,p)}%"></i><b>${p.toFixed(0)}% · ${fmt(e)}</b></div>
<p style="font-size:.88rem;line-height:1.5">${p>=100?'🎉 <b>¡Meta cumplida!</b>':`Faltan <b>${fmt(falta)}</b> y ${dm-dia===1?'queda <b>1</b> día':'quedan <b>'+(dm-dia)+'</b> días'} (unos ${fmt(falta/Math.max(1,dm-dia))} por día).`} Al ritmo de este mes terminarías en <b class="${proy>=meta?'pos':'neg'}">${fmt(proy)}</b>.</p></div>`}
// entradas (clases + ventas) de un mes hasta cierto día, para comparar "a la misma fecha"
function entradasHasta(m,dia){const ok=r=>{const f=String(r.Fecha||'');return f.startsWith(m)&&+f.slice(8,10)<=dia};
return tabla('ingresos').rows.filter(ok).reduce((s,r)=>s+num(r['Total ($)']),0)+tabla('ventas').rows.filter(ok).reduce((s,r)=>s+num(r['Total Venta ($)']),0)}

// ---- Compartir el resumen de un mes ----
function datosMes(m){const L=datosBal(),x=L.find(y=>y.m===m)||{e:0,cl:0,ve:0,gT:0,bT:0};const ing=tabla('ingresos').rows,P=pagosPorAlumna();
const enMes=r=>String(r.Fecha||'').startsWith(m),ids=new Set(ing.filter(enMes).map(r=>String(r['ID Alumna (auto)']||'')).filter(k=>k.startsWith('A-')));
const nuevas=[...ids].filter(k=>String((P[k]||[])[0]?.Fecha||'').startsWith(m)).length,uds=tabla('ventas').rows.filter(enMes).reduce((s,r)=>s+num(r['Cant. Vendida (-)']),0);
return{m,e:x.e,cl:x.cl,ve:x.ve,g:x.gT,b:x.bT,al:ids.size,nuevas,uds}}
function textoMes(d){return `📊 Pole Dance Rojas Sport — ${mesL(d.m)}${d.m===hoyM()?' (en curso)':''}
🟢 Entradas: ${fmt(d.e)} (clases ${fmt(d.cl)} · ventas ${fmt(d.ve)})
🔴 Gastos: ${fmt(d.g)}
${d.b<0?'🔻':'✅'} Balance del mes: ${fmt(d.b)}
🎓 Alumnas que pagaron: ${d.al} (nuevas: ${d.nuevas})
🛒 Prendas vendidas: ${d.uds}${lineaMeta(d)}`}
// línea de la meta para el resumen compartido (solo si hay meta guardada)
function lineaMeta(d){const meta=num(AJ.meta);if(!meta)return '';const p=d.e/meta*100;
if(p>=100)return `\n🎯 Meta: ${fmt(meta)} → ¡cumplida! (${p.toFixed(0)}%) 🎉`;
if(d.m!==hoyM())return `\n🎯 Meta: ${fmt(meta)} → se llegó al ${p.toFixed(0)}% (faltaron ${fmt(meta-d.e)})`;
const t=new Date(),dm=new Date(t.getFullYear(),t.getMonth()+1,0).getDate(),proy=d.e/t.getDate()*dm;
return `\n🎯 Meta: ${fmt(meta)} → vamos en ${p.toFixed(0)}%, faltan ${fmt(meta-d.e)} en ${dm-t.getDate()} ${dm-t.getDate()===1?'día':'días'}\n📈 A este ritmo cerraríamos en ${fmt(proy)}`}
function compartirMes(m){const ms=datosBal().map(x=>x.m).reverse();if(!ms.length){toast('No hay meses con datos');return}m=m||ms[0];const d=datosMes(m);
document.querySelectorAll('.lb').forEach(x=>x.remove());
modal(`<h3>📤 Compartir resumen del mes</h3><select class="gsel" style="margin:10px 0;padding:8px" onchange="compartirMes(this.value)">${ms.map(x=>`<option value="${x}" ${x===m?'selected':''}>${mesL(x)}</option>`).join('')}</select>
<pre class="pre">${esc(textoMes(d))}</pre><p class="mu">Gastos = gastos del mes + reposición de stock (sin inversión inicial ni preoperativos).</p>
<div class="ctl"><a class="wa" target="_blank" rel="noopener" href="https://wa.me/?text=${encodeURIComponent(textoMes(d))}">💬 Enviar por WhatsApp</a><button class="seg" onclick="copiar(this.dataset.t)" data-t="${esc(textoMes(d))}">📋 Copiar</button><button class="seg on" onclick="imagenMes('${m}')">🖼️ Imagen</button></div>`)}
async function imagenMes(m){const d=datosMes(m),c=document.createElement('canvas');c.width=1080;c.height=1350;const x=c.getContext('2d');
const g=x.createLinearGradient(0,0,1080,1350);g.addColorStop(0,'#070b24');g.addColorStop(.55,'#0f1a4a');g.addColorStop(1,'#123a3a');x.fillStyle=g;x.fillRect(0,0,1080,1350);
const logo=await new Promise(r=>{const i=new Image();i.onload=()=>r(i);i.onerror=()=>r(null);i.src='/icono/192.png?v=3'});
if(logo){x.fillStyle='#fff';x.beginPath();x.roundRect(80,80,150,150,32);x.fill();x.drawImage(logo,90,90,130,130)}
x.fillStyle='#fff';x.font='bold 58px system-ui,sans-serif';x.fillText('Pole Dance Rojas Sport',260,150);x.fillStyle='#86efac';x.font='600 44px system-ui,sans-serif';
x.fillText('Resumen de '+mesL(m)+(m===hoyM()?' (en curso)':''),260,212);
const fila=(y,t,v,col,sub)=>{x.fillStyle='#ffffff';x.beginPath();x.roundRect(80,y,920,170,28);x.fill();x.fillStyle='#64748b';x.font='600 34px system-ui,sans-serif';x.fillText(t,120,y+60);
 x.fillStyle=col;x.font='bold 66px system-ui,sans-serif';x.fillText(v,120,y+135);if(sub){x.fillStyle='#64748b';x.font='30px system-ui,sans-serif';x.textAlign='right';x.fillText(sub,960,y+135);x.textAlign='left'}};
fila(300,'🟢 Entradas',fmt(d.e),'#15803d','clases '+cmp(d.cl)+' · ventas '+cmp(d.ve));fila(500,'🔴 Gastos',fmt(d.g),'#dc2626','incluye reposición de stock');
fila(700,'⚖️ Balance del mes',fmt(d.b),d.b<0?'#dc2626':'#15803d','');fila(900,'🎓 Alumnas que pagaron',String(d.al),'#1e3a8a','nuevas: '+d.nuevas+' · prendas vendidas: '+d.uds);
const meta=num(AJ.meta);if(meta){const p=d.e/meta*100;x.fillStyle='#fff';x.font='600 36px system-ui,sans-serif';x.fillText('🎯 Meta '+fmt(meta)+' · '+(p>=100?'¡cumplida! 🎉':p.toFixed(0)+'%'),80,1130);
 x.fillStyle='#ffffff33';x.beginPath();x.roundRect(80,1155,920,40,20);x.fill();const gg=x.createLinearGradient(80,0,1000,0);gg.addColorStop(0,'#22a94b');gg.addColorStop(1,'#4ade80');x.fillStyle=gg;x.beginPath();x.roundRect(80,1155,Math.max(40,920*Math.min(1,p/100)),40,20);x.fill()}
x.fillStyle='#cbd5e1';x.font='28px system-ui,sans-serif';x.fillText('Generado el '+new Date().toLocaleDateString('es-CO'),80,1270);
c.toBlob(async b=>{const f=new File([b],'Resumen_'+m+'.png',{type:'image/png'});
 try{if(navigator.canShare&&navigator.canShare({files:[f]})){await navigator.share({files:[f],title:'Resumen '+mesL(m)});return}}catch(e){if(e.name==='AbortError')return}
 const a=document.createElement('a');a.href=URL.createObjectURL(b);a.download=f.name;a.click();toast('✅ Imagen descargada')},'image/png')}

// ---- Lista de compras ----
function listaCompras(){const L=EXL.filter(x=>x.ex<=1).sort((a,b)=>a.ex-b.ex||b.ven-a.ven);
if(!L.length){toast('🎉 No hay productos agotados ni en última unidad');return}
const t='🛒 Lista de compras — Pole Dance Rojas Sport ('+new Date().toLocaleDateString('es-CO')+')\n'+L.map(x=>`• ${x['Código']} ${x.Desc}${x.Talla&&x.Talla!=='-'?' · talla '+x.Talla:''}${x.Color&&x.Color!=='-'?' · '+x.Color:''} — quedan ${Math.max(0,x.ex)} (se han vendido ${x.ven})`).join('\n');
modal(`<h3>🛒 Lista de compras</h3><p class="mu">Productos agotados o en su última unidad, primero los que más se venden.</p><pre class="pre">${esc(t)}</pre>
<div class="ctl"><a class="wa" target="_blank" rel="noopener" href="https://wa.me/?text=${encodeURIComponent(t)}">💬 Enviar por WhatsApp</a><button class="seg" onclick="copiar(this.dataset.t)" data-t="${esc(t)}">📋 Copiar</button></div>`)}

// ---- Respaldos del Excel ----
async function respaldos(){let j;try{j=await api('/api/respaldos')}catch(e){toast('❌ '+e.message,6000);return}
if(!j.nube){modal('<h3>🗂️ Respaldos</h3><p>Los respaldos solo existen con la memoria permanente (Cloudinary) activa.</p>');return}
const fd=f=>{const t=new Date(f);return isNaN(t)?f:t.toLocaleString('es-CO',{timeZone:'America/Bogota',dateStyle:'medium',timeStyle:'short'})};
modal(`<h3>🗂️ Respaldos del Excel</h3><p class="mu">Cada vez que se sube un Excel queda aquí una copia con fecha. Si un día subes uno equivocado, <b>descarga</b> o <b>restaura</b> una versión anterior. Restaurar no borra nada: el Excel actual también queda guardado como respaldo.</p>
${j.lista.length?`<div class="rsp">${j.lista.map((x,i)=>`<div class="sg"><div class="sgn" style="cursor:default"><b>${fd(x.fecha)}</b>${i===0?' <span class="chip">el más reciente</span>':''}<small>${(x.bytes/1024).toFixed(0)} KB</small></div>
<a class="seg sm" href="/respaldo/${encodeURIComponent(x.id)}" style="text-decoration:none">⬇️</a><button class="seg sm" data-id="${esc(x.id)}" data-f="${esc(fd(x.fecha))}" onclick="restaurar(this.dataset.id,this.dataset.f)">♻️ Restaurar</button></div>`).join('')}</div>`:'<p class="mu">Todavía no hay respaldos.</p>'}`)}
async function restaurar(id,f){if(!confirm('¿Volver al Excel del '+f+'?\nTodos los teléfonos verán esa versión.'))return;toast('Restaurando…',60000);
try{const r=await fetch('/api/respaldos/'+encodeURIComponent(id)+'/restaurar',{method:'POST'});const j=await r.json().catch(()=>({}));if(!r.ok)throw new Error(j.detail||'No se pudo restaurar');
document.querySelectorAll('.lb').forEach(x=>x.remove());await cargar();toast('✅ Excel del '+f+' restaurado')}catch(e){toast('❌ '+e.message,6000)}}
// ---- Recortar foto antes de subirla (v14): mover con el dedo, pellizcar o barra para acercar, girar y elegir forma ----
function recortar(file){return new Promise(fin=>{const url=URL.createObjectURL(file),img=new Image();
img.onerror=()=>{URL.revokeObjectURL(url);toast('❌ No se pudo abrir esa imagen');fin(null)};
img.onload=()=>{const o=document.createElement('div');o.className='lb crop';o.dataset.cancel='1';
o.innerHTML=`<div class="cropw"><h3>✂️ Recorta la foto</h3><p class="mu">Mueve la foto con el dedo · pellizca o usa la barra para acercar</p>
<div class="cropc"><canvas></canvas></div><input class="zr" type="range" min="1" max="6" step="0.01" value="1" aria-label="Acercar">
<div class="segs"><button class="seg sm on" data-ar="1">◻️ Cuadrada</button><button class="seg sm" data-ar="0.75">▯ Vertical</button><button class="seg sm" data-ar="1.3333">▭ Horizontal</button><button class="seg sm" data-rot="1">⟳ Girar</button></div>
<div class="cropb"><button class="no">Cancelar</button><button class="ok">✅ Usar foto</button></div></div>`;
document.body.appendChild(o);
const cv=o.querySelector('canvas'),ctx=cv.getContext('2d'),zr=o.querySelector('.zr'),dpr=Math.min(devicePixelRatio||1,2);
let ar=1,rot=0,z=1,px=0,py=0,W=0,H=0;
const dims=()=>rot%2?[img.height,img.width]:[img.width,img.height];
const base=(w,h)=>{const[iw,ih]=dims();return Math.max(w/iw,h/ih)};
const fija=()=>{const[iw,ih]=dims(),sc=base(W,H)*z,hw=W/2/sc,hh=H/2/sc;px=Math.min(Math.max(px,hw),iw-hw);py=Math.min(Math.max(py,hh),ih-hh)};
const dibuja=(c,w,h,k)=>{const sc=base(w,h)*z,[iw,ih]=dims();c.setTransform(k,0,0,k,0,0);c.fillStyle='#0f172a';c.fillRect(0,0,w,h);
 c.translate(w/2,h/2);c.scale(sc,sc);c.translate(-px,-py);c.translate(iw/2,ih/2);c.rotate(rot*Math.PI/2);c.drawImage(img,-img.width/2,-img.height/2)};
const tam=()=>{W=Math.min(innerWidth-56,440);H=W/ar;const mh=innerHeight*.5;if(H>mh){H=mh;W=H*ar}
 cv.width=Math.round(W*dpr);cv.height=Math.round(H*dpr);cv.style.width=W+'px';cv.style.height=H+'px';fija();dibuja(ctx,W,H,dpr)};
const centra=()=>{const[iw,ih]=dims();px=iw/2;py=ih/2};
centra();tam();
const pin=new Map();let d0=0,z0=1;
cv.onpointerdown=e=>{cv.setPointerCapture(e.pointerId);pin.set(e.pointerId,[e.clientX,e.clientY]);if(pin.size===2){const[a,b]=[...pin.values()];d0=Math.hypot(a[0]-b[0],a[1]-b[1]);z0=z}};
cv.onpointermove=e=>{if(!pin.has(e.pointerId))return;const prev=pin.get(e.pointerId);pin.set(e.pointerId,[e.clientX,e.clientY]);
 if(pin.size===1){const sc=base(W,H)*z;px-=(e.clientX-prev[0])/sc;py-=(e.clientY-prev[1])/sc}
 else if(pin.size===2&&d0){const[a,b]=[...pin.values()];z=Math.min(6,Math.max(1,z0*Math.hypot(a[0]-b[0],a[1]-b[1])/d0));zr.value=z}
 fija();dibuja(ctx,W,H,dpr)};
cv.onpointerup=cv.onpointercancel=e=>{pin.delete(e.pointerId);d0=0};
cv.onwheel=e=>{e.preventDefault();z=Math.min(6,Math.max(1,z*(e.deltaY<0?1.1:.9)));zr.value=z;fija();dibuja(ctx,W,H,dpr)};
zr.oninput=()=>{z=+zr.value;fija();dibuja(ctx,W,H,dpr)};
o.querySelectorAll('[data-ar]').forEach(b=>b.onclick=()=>{ar=+b.dataset.ar;o.querySelectorAll('[data-ar]').forEach(x=>x.classList.toggle('on',x===b));tam()});
o.querySelector('[data-rot]').onclick=()=>{rot=(rot+1)%4;z=1;zr.value=1;centra();tam()};
const cerrar=v=>{o.remove();URL.revokeObjectURL(url);fin(v)};
o._cancelar=()=>cerrar(null);
o.querySelector('.no').onclick=()=>cerrar(null);
o.querySelector('.ok').onclick=()=>{const ow=ar>=1?1200:Math.round(1200*ar),oh=Math.round(ow/ar),c2=document.createElement('canvas');c2.width=ow;c2.height=oh;
 dibuja(c2.getContext('2d'),ow,oh,1);c2.toBlob(b=>cerrar(b),'image/jpeg',.9)}}
img.src=url})}
async function subirFoto(id,f){if(!f)return;const bl=await recortar(f);if(!bl)return;const o=document.createElement('div');o.className='lb';o.innerHTML='<div class="sub"><i></i>Subiendo foto…</div>';document.body.appendChild(o);
try{const fd=new FormData();fd.append('archivo',bl,id+'.jpg');const r=await fetch('/fotos/'+id,{method:'POST',body:fd});const j=await r.json().catch(()=>({}));
if(r.ok){F.set(id,j.v);pintar();toast('✅ Foto guardada')}else toast('❌ '+(j.detail||'No se pudo subir la foto'),6000)}catch(e){toast('❌ Sin conexión: intenta de nuevo')}finally{o.remove()}}
async function borrarFoto(id){if(!confirm('¿Borrar esta foto?'))return;const r=await fetch('/fotos/'+id,{method:'DELETE'});if(r.ok){F.delete(id);pintar()}}
function orden(id,c){const s=S[id];s.asc=s.sc===c?-s.asc:1;s.sc=c;pintar()}
function repintar(id){const p=$('#q').selectionStart;pintar();const q=$('#q');q.focus();q.setSelectionRange(p,p)}
function pintar(){try{const I=infoAlumnas(),k=I.filter(x=>x.rompe||x.sit==='Alejándose').length;T.seg.n='📲 Seguimiento'+(k?' 🔴'+k:'')}catch(e){}
$('#nav').innerHTML=Object.entries(T).map(([k,t])=>`<button class="${k===tab?'on':''}" onclick="tab='${k}';pintar();scrollTo({top:0,behavior:'smooth'})">${t.n}</button>`).join('');
$('#main').innerHTML=tab==='resumen'?resumen():vista(tab);$('#nav .on')?.scrollIntoView({inline:'center',block:'nearest'});
document.querySelectorAll('.chartw').forEach(c=>c.scrollLeft=c.scrollWidth)}
async function api(u){const r=await fetch(u);if(r.status===401){location.href='/login';throw new Error('Sesión vencida')}
if(!r.ok)throw new Error((await r.json()).detail);return r.json()}
async function cargar(){try{D=(await api('/api/datos')).hojas;nombres();if(!T[tab])tab='resumen';
try{F=new Map(Object.entries(await api('/api/fotos')))}catch(e){}
try{AJ=await api('/api/ajustes')}catch(e){}
try{const e=await api('/api/estado');VER=e.version;$('#salir').hidden=!e.clave;
$('#mem').innerHTML=e.memoria==='nube'&&e.nube&&!e.nube.ok?`<span class="mem no" title="${esc(e.nube.detalle)}">⚠️ Cloudinary rechaza la clave · cloud: ${esc(e.nube.cloud)} · key termina en ${esc(e.nube.key_final)} · secret de ${e.nube.secret_largo} caracteres, termina en ${esc(e.nube.secret_final)}</span>`
:e.memoria==='nube'?'<span class="mem ok">☁️ Memoria permanente activa</span>'
:'<span class="mem no" title="Sin Cloudinary: las fotos y el Excel que subas se borran cuando Render reinicia la app.">⚠️ Memoria temporal</span>';
$('#sub').textContent='Inventario, alumnas y finanzas · Excel del '+(e.excel_modificado||'—')}catch(e){}
pintar()}catch(e){$('#main').innerHTML='<div class="card">⚠️ '+esc(e.message)+'</div>'}}
let VER=null;
// Si otro teléfono subió un Excel nuevo, esta pantalla se actualiza sola (cada minuto y al volver a abrir la app)
async function revisar(){if(document.hidden)return;try{const e=await api('/api/estado');if(VER!=null&&e.version!=null&&e.version!==VER){await cargar();toast('🔄 Se cargó el Excel más reciente ('+(e.excel_modificado||'')+')')}}catch(e){}}
setInterval(revisar,60000);document.addEventListener('visibilitychange',revisar);
async function subir(f){if(!f)return;toast('Subiendo Excel…',60000);const fd=new FormData();fd.append('archivo',f);
const r=await fetch('/subir-excel',{method:'POST',body:fd});const j=await r.json().catch(()=>({}));
if(r.ok){toast(j.guardado_en_nube?'✅ Excel guardado (con respaldo en la nube)':'✅ Excel cargado (memoria temporal)');cargar()}else toast('❌ '+(j.detail||'No se pudo subir el Excel'),6000)}
// ---- Instalar como app en el celular ----
let promptInst=null;const enApp=matchMedia('(display-mode: standalone)').matches||navigator.standalone;
const esIOS=/iphone|ipad|ipod/i.test(navigator.userAgent);
addEventListener('beforeinstallprompt',e=>{e.preventDefault();promptInst=e;$('#inst').hidden=false});
addEventListener('appinstalled',()=>{$('#inst').hidden=true;toast('✅ App instalada: búscala en tu pantalla de inicio')});
if(!enApp&&esIOS)$('#inst').hidden=false;
async function instalar(){if(promptInst){promptInst.prompt();await promptInst.userChoice;promptInst=null;$('#inst').hidden=true;return}
const d=document.createElement('div');d.style.cssText='position:fixed;inset:0;background:#000b;display:flex;align-items:flex-end;justify-content:center;z-index:99;padding:16px';
d.innerHTML=`<div class="card" style="max-width:420px;width:100%"><h3>📲 Instalar en iPhone</h3>
<p style="margin:10px 0;line-height:1.6">1. Abre esta página en <b>Safari</b>.<br>2. Toca el botón <b>Compartir</b> (cuadro con flecha ⬆️).<br>3. Elige <b>"Agregar a pantalla de inicio"</b> y luego <b>Agregar</b>.</p>
<button class="more" onclick="this.closest('div[style]').remove()">Entendido</button></div>`;document.body.appendChild(d)}
// ---- Botón "atrás" del celular (v14): primero cierra ventanas abiertas; si no hay, pregunta antes de salir ----
let trampa=false;
function armar(){if(!trampa){history.pushState({app:1},'');trampa=true}}
addEventListener('pointerdown',armar,true);addEventListener('keydown',armar,true);
addEventListener('popstate',()=>{trampa=false;const m=[...document.querySelectorAll('.lb')].pop();
 if(m){m._cancelar?m._cancelar():m.remove();armar();return}
 if(confirm('¿Seguro que quieres salir de la app?')){history.back();setTimeout(()=>{try{window.close()}catch(e){}},300)}else armar()});
document.getElementById('salir').onclick=e=>{if(!confirm('¿Cerrar sesión? Tendrás que volver a escribir la clave.'))e.preventDefault()};
cargar();
</script></body></html>'''


# =====================================================================  Íconos de la app (logo "S"), ya listos
import base64


def _icono_incluido(n):
    return base64.b64decode("".join(ICONOS[n].split()))


ICONOS = {
    "180": """
iVBORw0KGgoAAAANSUhEUgAAALQAAAC0CAMAAAAKE/YAAAAB4FBMVEX//////v/+///+//7+/v/+/v79//79/v79/v38/v37/vv9
/f78/f38/P36/Pzz+fXv8/Xh7urM7dXU3+TEzduc36qTzLRlzH1AxFU3wkk2wUk2wUc3wkU2wkY1wkQ2wE4yv1AvvlMzwEctv0CY
rsBEs3kuvVYtuFwptmQnsmsoulAlq20komUhs1ohqEshp0shpnwhpkwhpGwhpE0hpUwhnlMhoFAhn1AhnlAhoU8hoE8ho04ho00h
ok4hoU4bqV2BlrNrf6ZEfo0kmW4ljXQkeHghmnYhmFQhl1QhmlMhmVMhnVEhnFEhm1Ihk1chlFYhllUhkVghj1khiF8Yl1odjVwf
iWEfi1ogg2AchHsfh1wffGsef2Aed2oeb3IccWYeaXEvXoMfZHEfYXMfXXUfWncfWHgfVnkeWXotUIMeU3seUXweT30eTn4eTH8e
S4AXXXMYT3YkRIQeSYEeSIEeSoAeR4IeRYMeRIQeRIMeRoIeQoUeQYUeQIYeQIUeQ4QeQoQeQnIYRXYhPoIeP4cePocePYgePIge
P4YeO4keOokiOncfN3UYOnMSN3MUMm8SMXASLm4RLW8QLG4QK20OLG0OKmwPKWwOKWsOKGoNKGoNJ2oLJ2kMJmgFI2YBG2GhgLd7
AAAc2UlEQVR42tWd/X/aVpbG7yITwICQQICJ2zixIY7xeNebbtJpM5MgmmRmMunLTvLZjNPUCbW7CUlfsNOXmWY7bZh2261tMDb4
BWPxr+45VxJISFcSjvNDnjqNDUb6cvTcc869unbIv76CIq8k9L+9giL//grq1YT+j5ehN/TDv/FSDk/eOGZduvTGpTd6rPA1PnLM
IsdIe+mN32m6NK3pkv4IffrYoH/34gKeSxprLp1KxeNxMaZJhC9SqXROo+9954uJXDoGIQ7gAithCOgB/ZLG/aIiv38hXXrr8uXL
v8+lkyJP4QJBng+FQgFOUwC+4PlggD7Ji8l07vfwgrcuvdhZjwz91lvwAQAXcilxFJGCo8DKijTQjwbxk1ExlbuA3PjyI0O/dVRd
vHj58tu5pIgoEFsfcZUP4o5/i8nc25cvX7x45FOTt4+mi3BaiDE6whOwARy9AvGGt3zxiCcnF4fX2xcvvnn57XQcbMyF/GRo+UNg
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
""",
    "192": """
iVBORw0KGgoAAAANSUhEUgAAAMAAAADACAMAAABlApw1AAAB4FBMVEX///////7+///+//7+//3+/v/+/v79//79/v79/v38/v37
/vz9/f78/f38/P36/Pvy+PXt8PTc7uXD6s7K3N6+ydiR26GEyqVWyW85wkw2wUs2wUc3wkU2wkY1wkQ2wUYyv1AvvlMwwESXrsBA
tG8tvFguvVMsuF8oulEnsmglqWskoWghslshqHchqEshp00hp0shpk0hpHghpU0hpE0hpUwhoHohnlEhnVEhoFAhn1AhnlAhoU8h
oE8ho04hok4aplxej5xRc5ckknIkdnghl1chmFQhl1QhmlMhmVMhnFIhm1IhkVkhklchlVYhlFYhj1ohkFghhWAak18gi10fil4f
hGYfgWYfhlwffG0dfmAgdmgbdnQebXMdcGgdaHAwYIIfY3IfYHQfXXYsUoMfWXgfV3kfVXoeVXoeU3seUnweUH0eT30eTX4eTH8e
S4AkRIQeSoAeSYEeSIIeR4IeRoMeRYMeRIQeQoUeQYUeQIYeQ4QeQoQeQHYYXnMYUnYXRXUgP4geP4cePocePYgePYcePIgeP4Ue
O4keOokjO3gfOHYZO3QUOnMUNHETMG8RMG8RLm4QLW4RLG4QKmwOLG4OKmwOKWwMKWoOKGsNKGoMJ2kMJmgJJ2gGImYAGWC1cuSf
AAAew0lEQVR42tWd+WPTZprH37U3iu34kGTLR1KOWoEkEPZoZ5hhKIcUWMq23S6dzjalhLrEXB3apgft7rTEZna77CSxjfERJ8Hy
v7rP80qyJVuvJCfhB56hFOzE+n7e53xfKR3yD6+5kdce4J9ecyP/+Job+efX3MhvX3Mjb78iG16pV3Ud8pvDtYsg/eLbv/ntb4ZX
Cl56+yJgXDzkC5JDFY/S0d6em8tms5m0YRn4y9zc2zoIfNFhQpCLh2co/uIs6E6KPE+GjOfFJJDMXkSIQ7zoIQBcor9d+u2luSxI
jxiCQ+FwZMqwSDgcMl6OAEZ2Dr74Uv9bDwhw6aD2zjug/tIiiE9QieGpSCQUDA57IBgMRSJTYfrnBEAswjddfOedA1+evHMwO3fu
0oVLc5kkb2jnAsTVApxBwSczc/Ct584dUAA5mPpzFy4Y6sNT4SDxacEwhUCGCxfOHYyBXNi3ofoL2bSAkR3xLb4PEcFsEdJZ85P2
aeTcvu3ChdOZ5P7UWxmSmdPUDfs08od92blz58+fzsDic/tVbzJw4IbM6fPnz53bn5L9AJz/w+/On5/D2ImEyYEtHMFImjt//nfw
wfsA+N24dh5+wepD4h5s8a1ugIRGL9APH9PI78c1uMrvMXimDkk+RZjCQPo9yB9bztgAsPxZ8fBW3+oFMQtOGBvgX8e087PJw5dv
IiRnz4+rZxyA9+DXexD8kRB5JRaKQCq89x69kH+A9/wbfPJsCpafvDKDj07N0nXybeRdv/beu9evw/JPBckrNMhmPnP9OlzMr/kH
ePf6VYj+MHnFBhdIXr3uXxW57s9A/6z4ipe/7wRxFq/nz8i/+LHr716/lom8yui3Z0Ikcw0u6UuaP4Cr166lCccMnzB7kg5TY7w1
yfomjqSvXbt6aADXrl67mmLXfqo+HBw/1tnfBT0hBRe95gfgmrddvYbhz9ycQNZls8mEw1YsiO+gJUlw+B0xnU2L7KKAiQAX9jby
b54G+nlm+IdxAshnk87vc4lMHizLc6Pv8el8Pp0gk0FWIvBA4K2OHEx/RNfBrCgkkT36Ro4njtFOyQmZPBCBJ8DVD0F/2Dl4YEeV
BBEiiUxFIo7xDF+AfBHW7JPLp6dYYRQGgg+vHhDgQ5b+oF5akm/MpAfCRyGCQT6XTwadHRicJALldyX40APgQ1e7+oGzfnwpISbT
R/M0SdNpPI3T13VyKIiy+SQzVQEsnc9BigeZBB9cdVdI9qMfrhdJprNv5PNH3jiaN+xoLpvWD1iCNg1pG0AwMPxJyWOYQ/smIB+4
2PsfnHbSj8GbBclHZmbe0C2Xy71BUXJ6bbRE1RAAxE1wKBP0RJhkEZwGGS5GXPVfFR3yL0xEKI4zuZkjR45Q+UfeMDkQImcr78Me
oOkzaV8OqEYZRqHAd6+6Erh64IOUo35YshlUf8QksNlRQOD75X0IIBgI0GUPDRNk2QQpV4nkfbbdSDv03xAUxqO5I0csADN2gtxR
Wt4jAccQ4mjCTloDySQIMnpy+oaLSCbAjfdvZBz0Q/zkjk4fO2IjsBjCHMvl8xkjjiKjIcTRRA6HhgkSlCA0NUqQATFMgBsMe//G
rNOpW5hk8rkZC8AgD47Qf9COzcxAHCUwmR0AiFE1uaBRaGlXzuUzehsZuWgwws2CHIaRf2fYjfdFh/k5SIQcyLMTmF6APxgvHDtm
xFHYEYAQmgoBQ2qC5ydpLdK/Ljg6XYvv32DpZAIsJx0SGEZPcXpmBMBEsAAcm5nOH4NkTjgD9G2SF8VkEhtheoYxc9CBZHlcgOWM
4wA9Cb6ecSKgL+bM4jQDADPTx6gT3AHo6pNJMZnNHZ05mmRM7ZAGy+MBLM/ysdEEmBIDNIdRrF3+EbMd62/M6JbLT6chZ5IeRwF6
SkBvPJpjzL3BGD+7PBbAxw4dDBpAmmYbBbASzEDApzEQsjkQMWPqR5fkMzALBV0Agv3mloDBHCa7SUY/+9g/wMfOART8u2wW9iHZ
vB5EgyiaOTqTNEf8dC5/jL4/bVh+Ji+ShK+t/BTMJzDZcUFWEDkxkI8dbHmJD3MOHSCfDZJwH8BwAkYKZF8EdgdYAREBdA8IpnHf
FfFFIIJzzVo0vLcL80vLTlqdAZKOIwRMvjwm5XQ/RI6BF0B/tr8RmKSHzHlUbyGAwAhOesiHmjqJn51jEGAl8guwrJDY6AVgd5iH
fIRJYsZuOVv5w80LOCFniMdggr+lfR2pYtPITTOSPkaUZb8eEAOjn/D3kL7TOLnzufwwQNbWfMAb4ITpgc1AYKATPI8l6f4NPo53
2uCEA6JPD0AGx5wm82R+GkcuWwzRdIXIsl8xghXlONogjKgTvA6PcP+WYwVRDPLYDwBkMMc5u3d6msbQMbsHpnMjLRTPio7PHz8+
gMjREul1NkzzDL5YJA63IDjOKY/Jn+y2/PFN5x4c0TMsS8c5qwvo8gpD5TuIA+b8m29aGcz5zhMgx5gpoJTe/Hh5SDBZttufGA6g
nz1NXRA0m/EAAerrsDK82zJ/8k2TgeaCvk/wAQCjdYDhgj8NCR4G+IjhgD5ANkFrhdmqjH9h2AZHDi7SJ+ZPnOy7ASBgtODd4ojm
wHQuN+0YQ9QFH7kDfLS8JDg6wMgBKjUCBdUs8zrA8ePw8nDpgKqTnJ0/ceLNNy2hBE4IEcZxNexDYVSkCZN0dBTHCUvLH7kD3HQs
QXojmT9OI1nEgWjQpqZ1bfPp0aWliXDihJVhOq/vE8KM3SNtIKwkwEJ00xXgI1YG0DJ6koYy9F3TG335KHA+MzpK0kQwCUw35Kdx
vzkZtnVJ9FjCXBgmAM0COwH5yGbggAhhe0AnSNOlssk/efLkm/NQJ0OTo4kwP4pwHBFIJGQ95ppKYP/LuQLAq+ACmw0DpNgAGb0s
wgWSehpY5YNBxvYPI2xHb7PzcyeGGAAhSZ+SmsLH04LBcCRBdwQ5o2kkmQApV4CbSohZIhJZLCn06pAGQRirbfLRByfnM6PNChNh
cU5HsDDkj2eTgv1+QX+CYnuAhEPKTTcAiXUnJkREFGEQ4EQhZOdt8tEH4ARoVqHQ8KCfXuwjDCDm5/E0VeCnphL4SCZM4bnB/DrF
vHMjuQDcXBICHDMFdA304vMwbyGBTT4CnJifz448SxHChyDgu+cGEDrFm/Pzx3N4ug3zT74/wIIHMsdZZ+5cQFi6yQZg1VB6HrS4
QBXQ9TMJTgwDIEJm+GmWQIQIGZ3ACqFznJynQ5NFfj7DH2fGUGwoje0AyUCM2eWziws6AYiGtcMo4ocIDFWLc/g8kQ0hMnDC3CiI
kRbT9H84TpNslnHLgMQCSSbAzSWecKweLywsLGYzRijTomkQnBiSfwK0Lc7iyGAtSKBHBB8u0EWYGyEZzBtgUCLS84zdPQjkbTFE
bvbtE5cIghQ4tXA5LS6YKwdFMyuQ4FTGJMCX+gBzi6MIuhMWbGaFMBjmc3g4JM4n3WLok4FqG0DSDeDywkKS0Eg2hGLjgp48f/KE
ZfkNABC3OIvPIlsCKQRuzCwMIVhAaDDhh8JYmJjNkBALIOkM8IlLBGEbO3Nmlg+ICwsWAnr/O31y3pqWpn6wy8MIuOPPLJxaYDLQ
KhzBupWZTTCO22kMfeIIoARD7DkXALK44IuW/MPWO6WPnA76FxZOnZpN2p5uxG2xmDlz6tSZIdMZFrEEh/TRd5F58zIUVBgAMvN5
ggD49MwZ2CmEEllrQdcJjJFzRL+OQB/Q7K8MNjkxPXtm1E4t0Ek7aJxBnWImwRSRGQApEmU6gIdLJFGIaKaegZDGNzPzo/qNZT51
eRYfkQ3ZECJiOjP7FthZw946M5tJkf4YAh/JToIozEMOAJACCWYKgG7QgtskdO6CtYzjFB2iey+r/lOWKEEviDYEurR8SspkMgpa
JiOJCWLdbQaI4pIECUsSWAAU9nY1RFKgBMomCYQjmUW7D7KiEUb6q8P6KcMZRBikWCDUzwsuZrw6dOMvc1ZkuSBCFEcAdgpgFYUi
RHfaUARmhwhm8SgtkZ5bdFp/w06foSFikYQ/0RHSf16Cgz8Fhi4oLUm+koBYUyDmAvDWWxndpRBOs4MWhHEzP48jKIzzi4sM+Whv
ndG3ACM3mwLOMbsks1uZJQnIZ4bd/EQgIZdDSwSImDTDI8EibsbACQuXB/ohRUF0Xz41JRkgxM9jsxwRziqsrwwR4ZObpm4TAHM4
4HLqmjl7tr/bdCKYo04QM7r8txzsLK05ShIzwM9jvIrieDhEvYZZPATw2W3FZWkowCAm6WRkZ1i8nKU3OZKzp23l0VQ/MAVygQt5
u0C5IrCqYogot4c98OntDDuHdQBLZ4GQGhkILp/KYJlKpGfPutrSEiKEPBBiRC6kWEs6RTK3Px3xgDwGAB6ynLIhQOhAy5LwI4TM
2SV3Ah2B8wB4ILGqCpShEQ98dtulCOkAtgMLJDh9ashOn1ZoHIkshCXDbi1hX4i5AkgPZNZXQBkaBfhMdDmzBICls3aPRmwEp9Go
Qnri44SwZLUrt5Zk3i0VYF5gA8Co9NkwwO0r7FnaEQCPS2Yv68oN+SAM/jmrI6Qy+Fe7bFM9tVuKhBtE9vBSVFiKoJleuT02wNJw
TsFOPftHU71V4NmM0EdgqKcEK4pIWPMj1PqCwi5RDgCKW2mDlLq1NHJoFyKxDF30Ybs1QLjFUE9t5YqcYDgBOllBjTKbBKeMAhAP
gCujp4544HP2j07rDCEu6LlgIlxxspV1Wo8crjhBEqqagH95NYIxAByqGvRUUfkPhxhZunXLTGf57K1bzupXVgqF9VU57pSrEySu
FvhxADJuVQ2K2pUrjmUZnCItfeoUIn0EQVYcEFZW7txZXV0t3C2pIok6CUUAjnkyMQLg1scowIpzXwkFwQmfQpw4LPOtK0oKvych
KVfsb4N6lH8XrVSQHMNILTJnCUsn8wcAG5or6zLz3g2R9DC55YQg8Xo+w5r3Q4eqR/n3wO6XypjLIzGkFnk/ALepeQKIBSYADgW8
fIUR6bduqbKRDOrK53roUPmrKP/+/fsPwSqqMPzhnCeArtwfABa1kuy24YF6w0JYWTciiZeUO+t99VQ+iH+EVoHJLT4CkDg0gADU
hLLCPLTAnS0u8ZUVFsKKQstqNKUUSsbi33vw4CHVXy6XvypXHg2lGIZQnFWFxgbA8bysug/wIYqwvkKDfIX+NrA76+sFM5IKpVJf
fQnloz2pbMkkGrBXIebFxgeARlBR3YYN47REkNX1dZtyajRoSgVFStCyWiiXMHhKpVLZtCdPtqqyvSsXVBL0DbDiA4Bd1foIMSyZ
FOFO31ZNg4L5QJV5A6H86NGjvvry1hYQPJcHeQAkRZUZswiwMgSQ8RrPy9+lXJLAkgsUwS6dFnwM+1K5QJOBl1WMfMO2DLMQQCcu
KkxJ2MiGAVxHCayj31SMNOPi8XiM+cUBE6G/7iD9LgY9jfqH5bKeDIBQqVjlV+BXtZ/JUJmfyEOFyT5KjAcAs1WhpX9gbBAu7ggl
XPh7d+8+oFbCkAeDwKncxxEOEArVypMtq1WfmF6Gwr3lD8BIts8V95MC+JYudSl8siTLkuh2tIAInKSUSg8M9YZ4I2uhaJYNhOJz
RKgYtrXVKRiPOsCOrMbcE+M4/bkhnHxODXqke42JE1lTyUQgSuS1VrfbeqJKbptaerNQUh6USw8ePrSKN+25jiDITzoVClBF29rq
GoEfJ1KHmXO4oQHJ1PwDSK0i9nu5+xyv9rzbginSNe+hkKSUe+UyEpSHDWrOlooIolKtQ/DrANWtal2isuNEqYtjAACC6FpjIHLW
qnBBqVU1TduAa7lBR2lvK1TKg4Jpy9rWFvWCVOiCcMO26kX6wBJMEk+YZTtKxBVTdx9gPeW6nmRiQtWgV6pdvEztOVi1BWntftIZ
jdKiXxlUTCrfjPhK54kiYCpsdQYEXRxZYL2eFJkbshhJrQ8DrKyzc95Mgp5CUtVatUblI8FzTUl49AYsVoDw3KyYlUo/ZZGh2i3C
KE1S+rroVoPYh4iFlOPYWtZXxgeQtCJkctWQX6+/AAQN5ouod28TsNyAfot2I+q3nncxFRJyrW0CdNU4BykAyxUfC8C9EehJICha
1ZAPAGBAILiH3gChAxXTVG+1bhXnC6kITqjV8IWORDi+qLm2gRGAz9fVRMDjvFjtiqpWq78wxFOraQVvAmjeiPBtp4rddsTgM8AJ
Anw2EAADuGBCajfZbSCQUEdyAHwguLsAk0CCizw39DdaLxoNJCiK7sHXRxCVJ5Z6o683VYxOiJO43Krrf4dSqmibossNjn4RsgCs
S+4rCbVrWwGAF416o9FowS8w+L2mraV8EOh7HqXaNcVbDcoBdBUibXbwjaqmCE+6RZ5dhKR1JwCPLIYYKhQL3doLQ3+DIjSRYMMX
AUVIqZ3OiH4qeg1aewoSAf7SKSqdrnsRcgJQPGIZvq+z1qq/qNUN/Y0mELRbrVoXpkg/BCQUxWzVno8C1KqdOnQVSDLqA2iT7PWM
QQ4PAL4wbd1jmMAY2mzU6xBBrZa+/s1mq90Ggnq3AQQTfhCieIKxpek+qOv/1A0GrMmCTgCZzFwTHCTW+7IHAF+se21YogSLUEsH
aNHVb7YRoV3f7cp0eX0YjSPtRbVWr9ee1+qm0TAqiCShIEG1U3QZJFID/TYAryTAXlZvgQfabQRoW6zR1hRC/BFMwFVkSGYkqFsA
6pgIMNAgAeSxaxtzBvDYEkBR4Ivdmg5Ag2ebiqe/Nxo9aGm+EoHGUaqo1SzyDat2NyVKABE0EWdvBhgAXklANwVViP52iwJsgxke
2G43671iymci4Cdh33Ig6MA2JqF26xuC2+0ZZ4AvvDoBpnEV1roOipttHWC7TX+h1bWqx3xtzwQFCF4ME9Ta0MWEosY+kcAu8AUD
wKuQ6mncbDStAI1t0xpdSGW/YRTiwJ31ugMBLIPUdS+iVoDBAc6d9YJXDEWJtNugAHrgoDW3BwRVmggTfnNZppPVCztErbsmEll0
iaDCukW0FeDOuhTwcAEXUDVMgnYfwcCgtqM3VM5fNcKZWas1cKDSEQwQmHBjgQn2TlWy6rcDlDxjCCppt4FRg3m73cSCZNG/vbtd
03bkmM8wCnG0qukIL170PVFz6cIYQSUmwHqB+fD3oAKqWt1Y+tZuT7MEEDWIsB7u9jl/tUiiLjAJ+kFU5CdYERQQCmwP3Cl5zjRQ
A7q1ZhMJmrtVmE7bFgcgwO52vbcpE+89As71XIK6oEkRGv10cHEBMNsccIesWgxiyHMe0AsRhlADNn2cojUsMQS2u7vT6GoK7yuX
cedYa8JMRd0AY64JwKyi0RBEkFWzDWB11etsgk4i2+CBbQSQY3FO6TV07bj4BkFzu1eU/DgBC1G92TIJzDCqdQuc88NOeB5hV2wH
wDSOe7oAVw1cAAAkwSVUnQD0IwD82gWKprYDTohGfSRBnY7kiNBqvNCTgQ0QJ0MOGPFAgfFzcNbaIWzuYR3CEIqHCBJgKu/s6jGE
LgCCPeqEuPdsUm8jgL69Ayfo21RGCHEcpLCbB1ZXS7KnC2KwOQbJ7QZcJgSNBfJgp7mjr74OoCNodJsYd1sQqIm9ui4f5quWDtB4
wUxiAC6tugPc9XbBRDRR0JCgSycu+HK5qzV08TSEdIK97Z1eFQ/eElH2J/FFzeyKMB3SbQakQYcxyqED7noA+HEB5HGDliGNzrwT
UFo3oRjtmLbboQx7e82XvQ28IRNlRFICIqhh2VU09VCq9RgN1cEBq+TukJW8XUBPWCALYAugh2qciIXedrMfQTrAzu7eblPrbdIT
3Phoa4vGSWqz2+yP5G3cI7VgLu9sChMhhgNKw3pHAFbL3i7gMIjq29t7m+KEQZBQIIy2dy22R50AqdBrq/pN4ngsyunNYYKLxqO4
L9MgeTqDfQUec7QwA1gOKK96AvhyAW4M9hqwhzFh8bRhrbfb7C+/4QKwXQik3oYiCSZ81NgzwM64296F/t1pD3wAAaQVElHOrwMc
AO76cAFWIoje5stNExaSQVC2e82mxQU7qP8l/NPc0XrahipLoqAndFRIyWqjR5vHzo6xLWobJxybjDsV6IC7fgDu3hMDUT9DQJ1O
E/HBHktSNa3Z3NEDaG+POuAlEkAk7Wq9nlbbKKpoxY29Xu9l23CUPkXRzXWr3nnB2BdGA+I9B7Hk3ojd9dGOMQ1gJmrv1AbLhQdv
crGHCHo27+3pBBThJfSKvZdAgaZpe81tRDSt09G9UO+2WPMkNuG7o2odAIBA8p5jokTYgL2NpgbilkXCG48UQU9hk+Cl8Qe9xSGb
/qYpH6YQClDXaiz9UKud9DsC3CsVeO/NOcxVtS4Q2DImTu+dar29th3AMBOmz6QjdLCNd7abjR7znJiL8oWSk1Zy38Hu+cljujvb
bezWbAMsdraEpMJWp93etYnvQ+whx54BoEN0MIYamsvREmbwPSet5IGD3X/wMOVzGAavF3nbgRjeCSApZQOytLm95wjQ/23ghXaj
C12buDwt/RBkOZgjwIP7JZX3sStEgnYN+rH9YfoJnBwEWW32envN3b0hP5ilCf9sdrydNnZsgbAaEBfj1ZKj/gfkoaPd9xVElGAH
R5fhL45SN8hFCKU9LD/6ivcJ+iR6DrT3tCI+ARJ3uU75vrNSBgAQSD4JurvgA35k8ufoC8CgYQN4uWsU1n4iY0Fq73Rpn9M0vM3H
3jtAtrH0swFKRdHP+Q58dnNvU9+8RImDGyRNVgobO0b579KwQQ6NtoRGAzcONfetT5QTiyUmwJcMu19WOT+HI0Cw+bJY7eHkT+Iw
r9kw4vGUBuqElCQr0H83m12N2svm5kZBVWS5udv2OhQGGWr5PksnE+DLL8uKrwMqmKWLO4rS3aNj82i7a0hx8z9yxguplEQtlRJ4
SHyputf1PJaHFlxmq3QB+NJfIsPX8GpPgWjfKCgyiEvYSiq/CckE03N8JMKIoPZe9mqyx40RTGAXkeTPLlb2d/cRrq/01iTCQ5wo
ipywP+m1JpkCAxzM0rE4PrGGTpE3QL+a8jiRh11P2U2jK8CjYsrXCRselb/EE8XRszcyURi99YbZDbsBjR7hxb0GluIjV4BHLvbn
coH3deML9mWpQq+JP1KSSAwtqDoEwGEsiUoNShC2Lq/7inyh/Gc3ja4AQKD6I4CVSsibvSp9IDFmq16q9aifi+uDxmav18SnVOJe
wcmr7vofka9czT8BPtoEy1rTH7ePxfuRbQJgIuMfBAn2Yr0ayvcq07p+d4UeAGMQ4BwqQmL2isaPDODzpWBqKp7olyBBwimvt4Yl
N+p9juyt3xNgDALjoRq1C3t4VU7xxqtFoz1gM1O3QP2mioCe8v3p/4p87WWUIOaLgIQwpkVZraFO6ArQFuSGIsnQhgsbL3GYWNOP
WOJRH1mF+j3leQN883XF/y1sY4YTYLE3jP3vrrkP3iwqul+icV8jiqBW4OKeAN9429flQso3QV8fL+LKKxtaTcWhR0oJdN6JxX3e
fUoVyl/7EOcH4NtvytjRJnwjYP4aMvnNLk5zRlTEfd4Hn8D+VYYL+wD41o998+23st+7p4NtODZctVfXNkSCdcjr//HR9iyFTC/q
w8h3vuyb7ypKbIwwMs4CRUVrd9ramsxxY3xfnMSUClzSl/kEAKtAR4pPjAMQhd3MznZnt95TxmCHfiKqFd+yyPd+7bsKbrvGCqMQ
UfFG8m5N9P999KG0yne+ZfkH+OG7H8s+7572YyEg9+r0VhTnf/l5pfzjdz/4B/jBv33/fYVOMGPEUKrVag0O4f09jlaBxfJv4wA8
/mGt/IMMbdnv/6UdfcTreb2rH7V6ui4EzVf+obwGFxoD4PFY9v3jSsH77qnttn61syH4CSGcpKRCBS4xlpEfx7PH3/9SUUS/CPQZ
NU0NcL7ki0rll+8fjyloXIAff3r8uPIjDmR+EOijIZqPm250jv2x8vjxT+PqIT+Nb49/rhT9IYSIuNXqep3x6fKLlZ8f70PMfgB+
/mntFwPBo7wHSKLY3RJdH4uPGvJ/WYMP3gfAz/uyn9ae6Qicuxs4yOJC1GP6RvnPQP6+jPyyT/sZEYx72BOu9wKZz7FNxPQdPsr/
eb86yH/u3wDhmbHBYm3P8Z6+cw5zVD3sQOFD1g4ggvzXAQy+v1Ix9vDRuNN/WwHr6GgOT9D79Pgj6sVKBT7kIBoOBIAM4AZkEPQN
S2xo6Ic6+pWtjQVg5WPG+QSoh8U/oADylwPb06fPqpVi/xwiimfs5vzPwRbf3Bzgsaiez3xKVouV6rOnTw9+9UMAeEYZQA9s2iXB
TNhoNEqPhQQ8For2D1FisN9XikBM1T87BIBnh2PA8JdfK9XKmqriD+sK/HA28AJu8lV1Db7oV/zqQ7ow+e9Ds78+Bfv1b5VqtfK0
iM9EyH3DxyOKT/Gdv/2KX/XXw7vqIQLo9pRi/Por/rzec/OHLuEv8BJ967CvR359FfbU0V7Jpcj/vOZG/vc1t9cf4P9ecyN/e83t
tQf4f+/k2ca6P6EpAAAAAElFTkSuQmCC
""",
    "512": """
iVBORw0KGgoAAAANSUhEUgAAAgAAAAIACAMAAADDpiTIAAAB4FBMVEX///////7//v/+///+//7+/v/+/v79/v38/f3y+fXg6uvC
29SH059DxFg3wkY2wkY2wUk2wUc2wkU2wEwzv08zwEswv1I1wUgzwEeLr7YzuGAuvFcsu1kstl8ot2MmsWslqnMkom0hr3MhqHoh
qEshp00hp0shpnghpkwhpHkhpU0hpE0hpUwhoHkhnlEhnVEhoFAhn1AhnlAhok8hoU8hoE8ho04ho00hok4hoU4dpWg3mIIhmnch
lFYhllUhlVUhmFQhl1QhnFIhm1IhmlMhmVNcfJ0ng38je3ohkVghk1chjlkhgGYekGMgi10giGEgilwfgWsgfmcghV4fgl8fd24f
e2QfcHAfc2gfa24faHAcankfZHIcZHktVoMfYHQfXXUfW3cfWHgfVXkeVXoeU3seUXweUH0eTn4eTH8eS4AeTX4eSoAeSYEeSXYk
Q4IeR4IeRoIeRYMeSIEeRIQeQ4QeRIMeQYYeQIYeP4ceP4YeQoUeQYUeQIUeQX4aVHgZRHUjPXgePYgePIgePocePYcePXMeO4ke
OokeO4cfOHYYOnEUN3IUM24RMnESL24RLm4RLW4QLW4QLG4QK20PKm0PKmwPKWwOK2wOKWwOKGsNKGoNJ2kMJ2kMJmgII2aVQE8t
AABfl0lEQVR42u29iWPjxpX/iRgkCAJUt9Tqbgnq085ms/ntOPHYm2QySuIjMdSJPY4z49jxxbbdl28lcWYyScat1u5M71qiRFE8
xEMk/9Wt96oAFECAxFEAKYkvTutoNSXhfer7jrqk/21uZ9qk+SOYAzC3OQBzmwMwt7MJwP8+tzNtcwDmAMztTAPwnbmdaZP+j7md
aZsDMAdgbnMA5jYHYG5nFIB/mNuZtjkAZx2A/zW3M21zAOYAzO1MA/B/zu1M25kF4EcemwNw+j0Oived73wH3/6vH3sMP/kj8tf4
9kdzAE6P48Gv5I8f/8M/8A7/zjWXfYf/O/KV7B+dfhCkH59ao9LuePy5tYWFhRIxHUwrukzDT8Lfki9ae+47Qa9y6kz60WkzdNlz
zz3HnPbcd9YW0OnE41JIQx6AhbXvPMcwgBe0XvxU2ekDgLjqn6jrwfPE7wXbsYVCQSVWAFNyLlPwk+xvnX9ASAAOKAb/xCiYAzC7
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
""",
    "m192": """
iVBORw0KGgoAAAANSUhEUgAAAMAAAADACAMAAABlApw1AAAB4FBMVEX///////7+///+//7+//3+/v/+/v79//79/v79/v38/v37
/vz9/f78/f38/P36/Pvy+PXt8PTc7uXD6s7K3N6+ydiR26GEyqVWyW85wkw2wUs2wUc3wkU2wkY1wkQ2wUYyv1AvvlMwwESXrsBA
tG8tvFguvVMsuF8oulEnsmglqWskoWghslshqHchqEshp00hp0shpk0hpHghpU0hpE0hpUwhoHohnlEhnVEhoFAhn1AhnlAhoU8h
oE8ho04hok4aplxej5xRc5ckknIkdnghl1chmFQhl1QhmlMhmVMhnFIhm1IhkVkhklchlVYhlFYhj1ohkFghhWAak18gi10fil4f
hGYfgWYfhlwffG0dfmAgdmgbdnQebXMdcGgdaHAwYIIfY3IfYHQfXXYsUoMfWXgfV3kfVXoeVXoeU3seUnweUH0eT30eTX4eTH8e
S4AkRIQeSoAeSYEeSIIeR4IeRoMeRYMeRIQeQoUeQYUeQIYeQ4QeQoQeQHYYXnMYUnYXRXUgP4geP4cePocePYgePYcePIgeP4Ue
O4keOokjO3gfOHYZO3QUOnMUNHETMG8RMG8RLm4QLW4RLG4QKmwOLG4OKmwOKWwMKWoOKGsNKGoMJ2kMJmgJJ2gGImYAGWC1cuSf
AAAew0lEQVR42tWd+WPTZprH37U3iu34kGTLR1KOWoEkEPZoZ5hhKIcUWMq23S6dzjalhLrEXB3apgft7rTEZna77CSxjfERJ8Hy
v7rP80qyJVuvJCfhB56hFOzE+n7e53xfKR3yD6+5kdce4J9ecyP/+Job+efX3MhvX3Mjb78iG16pV3Ud8pvDtYsg/eLbv/ntb4ZX
Cl56+yJgXDzkC5JDFY/S0d6em8tms5m0YRn4y9zc2zoIfNFhQpCLh2co/uIs6E6KPE+GjOfFJJDMXkSIQ7zoIQBcor9d+u2luSxI
jxiCQ+FwZMqwSDgcMl6OAEZ2Dr74Uv9bDwhw6aD2zjug/tIiiE9QieGpSCQUDA57IBgMRSJTYfrnBEAswjddfOedA1+evHMwO3fu
0oVLc5kkb2jnAsTVApxBwSczc/Ct584dUAA5mPpzFy4Y6sNT4SDxacEwhUCGCxfOHYyBXNi3ofoL2bSAkR3xLb4PEcFsEdJZ85P2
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
tQf4f+/k2ca6P6EpAAAAAElFTkSuQmCC
""",
    "m512": """
iVBORw0KGgoAAAANSUhEUgAAAgAAAAIACAMAAADDpiTIAAAB4FBMVEX///////7//v/+///+//7+/v/+/v79/v38/f3y+fXg6uvC
29SH059DxFg3wkY2wkY2wUk2wUc2wkU2wEwzv08zwEswv1I1wUgzwEeLr7YzuGAuvFcsu1kstl8ot2MmsWslqnMkom0hr3MhqHoh
qEshp00hp0shpnghpkwhpHkhpU0hpE0hpUwhoHkhnlEhnVEhoFAhn1AhnlAhok8hoU8hoE8ho04ho00hok4hoU4dpWg3mIIhmnch
lFYhllUhlVUhmFQhl1QhnFIhm1IhmlMhmVNcfJ0ng38je3ohkVghk1chjlkhgGYekGMgi10giGEgilwfgWsgfmcghV4fgl8fd24f
e2QfcHAfc2gfa24faHAcankfZHIcZHktVoMfYHQfXXUfW3cfWHgfVXkeVXoeU3seUXweUH0eTn4eTH8eS4AeTX4eSoAeSYEeSXYk
Q4IeR4IeRoIeRYMeSIEeRIQeQ4QeRIMeQYYeQIYeP4ceP4YeQoUeQYUeQIUeQX4aVHgZRHUjPXgePYgePIgePocePYcePXMeO4ke
OokeO4cfOHYYOnEUN3IUM24RMnESL24RLm4RLW4QLW4QLG4QK20PKm0PKmwPKWwOK2wOKWwOKGsNKGoNJ2kMJ2kMJmgII2aVQE8t
AABfl0lEQVR42u29iWPjxpX/iRgkCAJUt9Tqbgnq085ms/ntOPHYm2QySuIjMdSJPY4z49jxxbbdl28lcWYyScat1u5M71qiRFE8
xEMk/9Wt96oAFECAxFEAKYkvTutoNSXhfer7jrqk/21uZ9qk+SOYAzC3OQBzmwMwt7MJwP8+tzNtcwDmAMztTAPwnbmdaZP+j7md
aZsDMAdgbnMA5jYHYG5nFIB/mNuZtjkAZx2A/zW3M21zAOYAzO1MA/B/zu1M25kF4EcemwNw+j0Oived73wH3/6vH3sMP/kj8tf4
9kdzAE6P48Gv5I8f/8M/8A7/zjWXfYf/O/KV7B+dfhCkH59ao9LuePy5tYWFhRIxHUwrukzDT8Lfki9ae+47Qa9y6kz60WkzdNlz
zz3HnPbcd9YW0OnE41JIQx6AhbXvPMcwgBe0XvxU2ekDgLjqn6jrwfPE7wXbsYVCQSVWAFNyLlPwk+xvnX9ASAAOKAb/xCiYAzC7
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
""",
}


if __name__ == "__main__":
    uvicorn.run(app, host="0.0.0.0", port=int(os.environ.get("PORT", 8000)))