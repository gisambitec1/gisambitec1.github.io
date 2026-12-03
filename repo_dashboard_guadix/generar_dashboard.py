#!/usr/bin/env python3
"""
Genera el dashboard de partes de trabajo de zonas verdes de Guadix:
  - dashboard_partes_guadix.html  (mapa + filtros cruzados, autocontenido)
  - dashboard_partes_guadix.xlsx  (resumen interno estilo dashboard)

Lee directamente Infraestruc_Verde.gpkg (tablas Tabla_Actuaciones_ZV,
Infraestructura_Verde y Catalogo_Empleados) con sqlite3, sin QGIS.
Los campos concatenados (EMPLEADOS y TAREA_1..10) se "desconcatenan":
una fila por empleado y parte y una fila por tarea, para poder filtrar.

Uso:
  python generar_dashboard.py --gpkg Infraestruc_Verde.gpkg --out salida
  python generar_dashboard.py --gpkg ... --out ... --demo   (añade datos ficticios)
"""
import argparse, base64, datetime as dt, json, os, random, re, sqlite3, struct
from zoneinfo import ZoneInfo
TZ = ZoneInfo("Europe/Madrid")

from shapely import wkb
from shapely.ops import transform
from pyproj import Transformer
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

N_TAREAS = 10
VERDE = "2E6B3A"


# ---------------------------------------------------------------- lectura
def gpkg_geom(blob):
    """GeoPackage binary -> shapely geometry."""
    if blob is None:
        return None
    flags = blob[3]
    env = (flags >> 1) & 0b111
    env_len = {0: 0, 1: 32, 2: 48, 3: 48, 4: 64}.get(env, 0)
    return wkb.loads(bytes(blob[8 + env_len:]))


def lista_concatenada(valor):
    """'{"Empleado 1","Empleado 2"}' -> ['Empleado 1','Empleado 2']"""
    if not valor:
        return []
    txt = str(valor).strip().strip("{}")
    partes = re.findall(r'"([^"]*)"|([^,]+)', txt)
    return [ (a or b).strip() for a, b in partes if (a or b).strip()]


def num(v):
    try:
        return float(v) if v not in (None, "") else 0.0
    except (TypeError, ValueError):
        return 0.0


def leer(gpkg):
    con = sqlite3.connect(gpkg, timeout=30)
    con.row_factory = sqlite3.Row
    cols = {r[1] for r in con.execute("PRAGMA table_info(Tabla_Actuaciones_ZV)")}

    empleados = [r["empleado"] for r in con.execute(
        "SELECT empleado FROM Catalogo_Empleados ORDER BY id")]
    tareas_cat = [r["actuacion"] for r in con.execute(
        "SELECT actuacion FROM Catalogo_Actuaciones_ZV ORDER BY id")]

    tr = Transformer.from_crs(25830, 4326, always_xy=True)
    zonas = {}
    zcols = {r[1] for r in con.execute("PRAGMA table_info(Infraestructura_Verde)")}
    pliego = "PLIEGO" if "PLIEGO" in zcols else "NULL"
    for r in con.execute(f"SELECT ID_ZV, NOMBRE, {pliego} AS PLIEGO, geom FROM Infraestructura_Verde"):
        g = gpkg_geom(r["geom"])
        if g is None or r["ID_ZV"] is None:
            continue
        g = transform(tr.transform, g.simplify(0.5))  # noqa
        pt = g.representative_point()
        zonas[r["ID_ZV"]] = {"id": r["ID_ZV"], "nombre": r["NOMBRE"] or f"Zona {r['ID_ZV']}", "c": [round(pt.y, 6), round(pt.x, 6)],
                             "pliego": r["PLIEGO"] == "Incluido", "geom": g.__geo_interface__}

    partes = []
    for r in con.execute("SELECT * FROM Tabla_Actuaciones_ZV"):
        r = dict(r)
        estado = r.get("fase") or "Programada"
        tareas = []
        if estado == "Ejecutada":
            fecha = r.get("FECHA_PARTE") or (r.get("Fecha_ejecucion") or "")[:10]
            for k in range(1, N_TAREAS + 1):
                t = r.get(f"TAREA_{k}")
                if t:
                    tareas.append({"t": t, "h": num(r.get(f"HORAS_{k}"))})
        else:  # programada / anulada: tareas previstas, sin horas
            fecha = (r.get("fecha") or "")[:10]
            tareas = [{"t": t, "h": 0.0} for t in lista_concatenada(r.get("actuacion"))]
        zid = r.get("id_arbol")
        partes.append({
            "id": r["fid"], "fecha": (fecha or "")[:10], "zona_id": zid, "estado": estado,
            "prioridad": r.get("prioridad") or "",
            "zona": r.get("ZONA_NOMBRE") or zonas.get(zid, {}).get("nombre", f"Zona {zid}"),
            "empleados": lista_concatenada(r.get("EMPLEADOS")),
            "tareas": tareas,
            "horas": num(r.get("HORAS_POR_TRABAJADOR")) or sum(t["h"] for t in tareas),
            "extra": num(r.get("HORAS_EXTRA")) if "HORAS_EXTRA" in cols else 0.0,
            "pelig": num(r.get("HORAS_PELIGROSIDAD")) if "HORAS_PELIGROSIDAD" in cols else 0.0,
            "obs": r.get("observ_actuacion") or "",
        })
    con.close()
    return partes, zonas, empleados, tareas_cat


def datos_demo(zonas, empleados, tareas_cat, n=140, dias=75):
    random.seed(7)
    ids = [z for z, v in zonas.items() if v["pliego"]] or list(zonas)
    tareas_ok = [t for t in tareas_cat if not t.startswith("-")]
    hoy = dt.date.today()
    partes = []
    for i in range(n):
        zid = random.choice(ids)
        ts = random.sample(tareas_ok, random.randint(1, 3))
        tareas = [{"t": t, "h": random.choice([0.5, 1, 1.5, 2, 3, 4])} for t in ts]
        partes.append({
            "id": 100000 + i, "fecha": str(hoy - dt.timedelta(days=random.randint(0, dias))), "estado": "Ejecutada", "prioridad": "",
            "zona_id": zid, "zona": zonas[zid]["nombre"],
            "empleados": random.sample(empleados, random.randint(1, 3)),
            "tareas": tareas, "horas": sum(t["h"] for t in tareas),
            "extra": random.choice([0, 0, 0, 0, 1, 2]), "pelig": random.choice([0, 0, 0, 0, 0, 1.5]),
            "obs": "DATO DE EJEMPLO",
        })
    for i in range(25):
        zid = random.choice(ids)
        partes.append({"id": 200000 + i, "fecha": str(hoy + dt.timedelta(days=random.randint(1, 30))), "estado": "Programada",
                       "prioridad": random.choice(["Alta", "Media", "Baja"]), "zona_id": zid, "zona": zonas[zid]["nombre"],
                       "empleados": [], "tareas": [{"t": random.choice(tareas_ok), "h": 0.0}], "horas": 0.0,
                       "extra": 0.0, "pelig": 0.0, "obs": "DATO DE EJEMPLO"})
    return partes


# ---------------------------------------------------------------- HTML
def leer_arbolado(gpkg):
    """Árboles (Vegetacion_Puntos, TIPOLOGIA='Arbol') + Tabla_Actuaciones (muchos a uno por id_arbol = ID)."""
    con = sqlite3.connect(gpkg, timeout=30)
    con.row_factory = sqlite3.Row
    tr = Transformer.from_crs(25830, 4326, always_xy=True)
    cols = {r[1] for r in con.execute("PRAGMA table_info(Vegetacion_Puntos)")}
    g = lambda r, k: r[k] if k in cols else None
    arboles = []
    for r in con.execute("SELECT * FROM Vegetacion_Puntos WHERE TIPOLOGIA = 'Arbol'"):
        geo = gpkg_geom(r["geom"])
        if geo is None or geo.is_empty or r["ID"] is None:
            continue
        p = geo.geoms[0] if hasattr(geo, "geoms") else geo
        x, y = tr.transform(p.x, p.y)
        arboles.append({"id": r["ID"], "c": [round(y, 6), round(x, 6)],
            "esp": g(r, "ESPECIE") or "", "est": g(r, "ESTADO") or "", "vida": g(r, "ALTABAJA") or "",
            "ubi": g(r, "UBICACION") or "", "via": g(r, "VIA_PARQUE") or "", "pp": g(r, "PUB_PRIV") or "",
            "dt": g(r, "DIAM_TRONCO"), "a1": g(r, "ALTURA_1RAMA"), "ac": g(r, "ALTURA_COPA"), "dc": g(r, "DIAM_COPA"),
            "nf": g(r, "NUM_FUSTES"), "estab": g(r, "ESTABILIDAD") or "", "obs": g(r, "OBSERVACIONES") or "",
            "inc": ", ".join(lista_concatenada(g(r, "INCIDENCIAS"))), "alta": (g(r, "FECHA_ALTA") or "")[:10]})
    acols = {r[1] for r in con.execute("PRAGMA table_info(Tabla_Actuaciones)")}
    h = lambda r, k: r[k] if k in acols else None
    acts = []
    for r in con.execute("SELECT * FROM Tabla_Actuaciones"):
        acts.append({"id": r["fid"], "arb": h(r, "id_arbol"),
            "tipo": ", ".join(lista_concatenada(h(r, "actuacion"))) or "(sin tipo)",
            "ejec": ", ".join(lista_concatenada(h(r, "actuacion_ejecutada"))),
            "fase": h(r, "fase") or "Pendiente", "prio": h(r, "prioridad") or "", "medio": h(r, "medio") or "",
            "fp": (h(r, "fecha_programacion") or "")[:10], "f": (h(r, "fecha") or "")[:10],
            "causa": h(r, "causa") or "", "perfil": h(r, "perfil") or "", "obs": h(r, "observ_actuacion") or "",
            "ayto": "SI" if (h(r, "AYTO") or "") == "SI" else "NO"})
    con.close()
    return {"arboles": arboles, "acts": acts}


SAL = b"visor-guadix-v1"
ITER = 310000


def cifrar(obj, usuario, clave):
    """AES-256-GCM con clave derivada (PBKDF2-SHA256) de usuario:contraseña."""
    from cryptography.hazmat.primitives import hashes
    from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    k = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=SAL, iterations=ITER).derive(
        (usuario.strip().lower() + ":" + clave).encode("utf-8"))
    iv = os.urandom(12)
    ct = AESGCM(k).encrypt(iv, json.dumps(obj, ensure_ascii=False).encode("utf-8"), None)
    b = lambda x: base64.b64encode(x).decode()
    return {"iv": b(iv), "ct": b(ct)}


def generar_html(partes, zonas, empleados, tareas_cat, ruta, demo, usuario=None, clave=None, arbolado=None):
    usadas = {p["zona_id"] for p in partes}
    feats = [{"type": "Feature", "geometry": z["geom"], "properties": {"id": z["id"], "nombre": z["nombre"], "c": z["c"]}}
             for z in zonas.values() if z["pliego"] or z["id"] in usadas]
    datos = {
        "generado": dt.datetime.now(TZ).strftime("%d/%m/%Y %H:%M:%S"),
        "demo": demo,
        "partes": sorted(partes, key=lambda p: p["fecha"] or "9999", reverse=True),
        "zonas": {"type": "FeatureCollection", "features": feats},
        "empleados": empleados,
        "tareas": tareas_cat,
        "arb": arbolado,
    }
    if usuario and clave:
        enc = cifrar(datos, usuario, clave)
        html = PLANTILLA.replace("/*__ENC__*/null", '"ext"').replace("/*__ITER__*/0", str(ITER))
        contenido_js = "window.DATOS_GUADIX_ENC=" + json.dumps(enc) + ";"
    else:
        html = PLANTILLA.replace("/*__DATOS__*/null", json.dumps(datos, ensure_ascii=False))
        contenido_js = "window.DATOS_GUADIX=" + json.dumps(datos, ensure_ascii=False) + ";"
    # Leaflet embebido (vendor/) para que no dependa de un CDN
    vend = os.path.join(os.path.dirname(os.path.abspath(__file__)), "vendor")
    if os.path.exists(os.path.join(vend, "leaflet.js")):
        css = open(os.path.join(vend, "leaflet.css"), encoding="utf-8").read()
        js = open(os.path.join(vend, "leaflet.js"), encoding="utf-8").read()
        html = html.replace('<link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css">', "<style>" + css + "</style>")
        html = html.replace('<script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>', "<script>" + js.replace("</script", "<\\/script") + "</script>")
    with open(ruta, "w", encoding="utf-8") as f:
        f.write(html)
    with open(os.path.join(os.path.dirname(ruta), "dashboard_datos.js"), "w", encoding="utf-8") as f:
        f.write(contenido_js)


PLANTILLA = r"""<!DOCTYPE html>
<html lang="es"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Partes de trabajo · Zonas verdes Guadix</title>
<link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css">
<script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>
<style>
:root{--v:#2E6B3A;--v2:#5E9A68;--bg:#F4F6F3;--tx:#1F2A22;--mu:#6B766D;--ln:#DDE3DC}
*{box-sizing:border-box}body{margin:0;font-family:Segoe UI,Arial,sans-serif;background:var(--bg);color:var(--tx)}
header{background:var(--v);color:#fff;padding:12px 20px;display:flex;justify-content:space-between;align-items:baseline;flex-wrap:wrap;gap:8px}
header h1{font-size:19px;margin:0;font-weight:600}header span{font-size:12px}
.act{font:inherit;font-size:13px;margin-left:10px;padding:6px 14px;border:1px solid #fff;border-radius:6px;background:transparent;color:#fff;cursor:pointer}.act:hover{background:#fff;color:var(--v)}
.login[hidden]{display:none}
.login{position:fixed;inset:0;z-index:5000;background:var(--v);display:flex;align-items:center;justify-content:center}
.login form{background:#fff;padding:28px 30px;border-radius:12px;width:320px;box-shadow:0 10px 30px rgba(0,0,0,.25)}
.login h2{margin:0 0 18px;font-size:18px;color:var(--v)}.login label{display:block;font-size:12px;color:var(--mu);margin:10px 0 4px}
.login input{width:100%;font:inherit;padding:8px 10px;border:1px solid var(--ln);border-radius:6px}
.login button{margin-top:18px;width:100%;font:inherit;padding:9px;border:none;border-radius:6px;background:var(--v);color:#fff;cursor:pointer}
.lerr{color:#C0392B;font-size:13px;margin-top:10px;min-height:18px}
.aviso{position:fixed;top:60px;right:20px;z-index:2000;background:#1F2A22;color:#fff;padding:10px 14px;border-radius:8px;font-size:13px;box-shadow:0 4px 14px rgba(0,0,0,.25)}
.demo{background:#C0392B;color:#fff;text-align:center;font-size:12px;padding:4px}
.filtros{display:flex;flex-wrap:wrap;gap:14px;align-items:flex-end;padding:12px 20px;background:#fff;border-bottom:1px solid var(--ln)}
.filtros label{font-size:11px;color:var(--mu);display:block;margin-bottom:3px;text-transform:uppercase;letter-spacing:.04em}
.filtros input,.filtros select{font:inherit;font-size:13px;padding:5px 7px;border:1px solid var(--ln);border-radius:6px;background:#fff}
.chips{display:flex;flex-wrap:wrap;gap:5px;max-width:520px}
.chip{font-size:12px;padding:4px 9px;border-radius:14px;border:1px solid var(--ln);background:#fff;cursor:pointer;user-select:none}
.chip.on{background:var(--v);border-color:var(--v);color:#fff}
button.reset{font:inherit;font-size:13px;padding:6px 12px;border:none;border-radius:6px;background:#E8EDE7;cursor:pointer}
.activos{font-size:12px;color:var(--v);padding:6px 20px 0;min-height:20px}
.kpis{display:grid;grid-template-columns:repeat(6,1fr);gap:12px;padding:10px 20px}
.kpi{background:#fff;border-radius:10px;padding:12px 14px;border:1px solid var(--ln)}
.kpi b{display:block;font-size:26px;font-weight:600;color:var(--v);font-variant-numeric:tabular-nums}
.kpi span{font-size:12px;color:var(--mu)}
.grid{display:grid;grid-template-columns:1.6fr 1fr;gap:12px;padding:0 20px 12px}
.card{background:#fff;border-radius:10px;border:1px solid var(--ln);padding:12px 14px;min-width:0}
.card h2{font-size:13px;margin:0 0 8px;text-transform:uppercase;letter-spacing:.04em;color:var(--mu);font-weight:600}
#mapa{height:560px;border-radius:8px}
.lado{display:flex;flex-direction:column;gap:12px}
.bars{max-height:250px;overflow:auto}
.bar{display:grid;grid-template-columns:150px 1fr 70px;align-items:center;gap:8px;font-size:12px;padding:3px 2px;cursor:pointer;border-radius:4px}
.bar:hover{background:#F0F4EF}.bar.on{background:#E1ECE2;font-weight:600}
.bar .n{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.bar .t{height:12px;background:var(--v2);border-radius:3px}
.bar .x{height:12px;background:#E0A030;border-radius:0 3px 3px 0}
.bar .p{height:12px;background:#C0392B;border-radius:0 3px 3px 0}
.bar .v{text-align:right;font-variant-numeric:tabular-nums}
.ley{font-size:11px;color:var(--mu);margin-top:6px}.ley i{display:inline-block;width:10px;height:10px;border-radius:2px;margin:0 3px 0 10px;vertical-align:-1px}
table{width:100%;border-collapse:collapse;font-size:12px}
th{text-align:left;background:var(--v);color:#fff;padding:6px;position:sticky;top:0;font-weight:600}
td{padding:5px 6px;border-bottom:1px solid var(--ln);vertical-align:top}
tr.fila{cursor:pointer}tr.fila:hover td{background:#F0F4EF}
.tabla{max-height:380px;overflow:auto;margin:0 20px 20px}
.bd{font-size:11px;padding:2px 7px;border-radius:10px;white-space:nowrap}.bd-Ejecutada{background:#DCEBDD;color:#2E6B3A}.bd-Programada{background:#DCE8F7;color:#1F5FA8}.bd-Anulada{background:#EEE;color:#777}
.chip.est-Programada.on{background:#1F5FA8;border-color:#1F5FA8}.chip.est-Anulada.on{background:#777;border-color:#777}
.num{text-align:right;font-variant-numeric:tabular-nums}
@media(max-width:1000px){.kpis{grid-template-columns:repeat(3,1fr)}.grid{grid-template-columns:1fr}}
nav.tabs{display:flex;gap:4px;margin-left:auto;margin-right:16px}
.tab{font:inherit;font-size:14px;padding:7px 16px;border:1px solid rgba(255,255,255,.6);border-radius:6px;background:transparent;color:#fff;cursor:pointer}
.tab.on{background:#fff;color:var(--v);font-weight:600}
.stabs{display:flex;gap:6px;margin:4px 0 10px}.stab{font:inherit;font-size:12px;padding:4px 12px;border:1px solid var(--ln);border-radius:14px;background:#fff;cursor:pointer}.stab.on{background:var(--v);color:#fff;border-color:var(--v)}
.dl{display:grid;grid-template-columns:140px 1fr;gap:5px 10px;font-size:13px}.dl b{color:var(--mu);font-weight:500}
.hist{max-height:360px;overflow:auto;font-size:12px}.hist .it{border-left:3px solid var(--ln);padding:5px 8px;margin-bottom:6px;background:#FAFBF9}
.hist .it.Pendiente{border-color:#f28c1e}.hist .it.Programada{border-color:#1F5FA8}.hist .it.Ejecutada{border-color:#2e9b46}
.bd-Pendiente{background:#FDEBD5;color:#A65A00}.chip.est-Pendiente.on{background:#E07B00;border-color:#E07B00}
</style></head><body>
<div id="login" class="login" hidden><form id="fLogin"><h2>Partes de trabajo · Guadix</h2>
 <label>Usuario</label><input id="lUser" autocomplete="username" required>
 <label>Contraseña</label><input id="lPass" type="password" autocomplete="current-password" required>
 <button type="submit" id="lBtn">Entrar</button><div id="lErr" class="lerr"></div></form></div>
<header><h1>Gestión del servicio · Guadix</h1><nav class="tabs"><button class="tab on" data-t="ZV">Zonas verdes</button><button class="tab" data-t="ARB" id="tabBtnARB">Arbolado</button></nav><span><span id="gen"></span> <button id="act" class="act">⟳ Actualizar</button></span></header><div id="aviso" class="aviso" hidden></div>
<div id="demo" class="demo" hidden>DATOS DE EJEMPLO · Este dashboard contiene partes ficticios para revisar el diseño</div>
<div id="tabZV">
<div class="filtros">
 <div><label>Desde</label><input type="date" id="desde"></div>
 <div><label>Hasta</label><input type="date" id="hasta"></div>
 <div><label>Zona</label><select id="zona"><option value="">Todas las zonas</option></select></div>
 <div><label>Empleados</label><div class="chips" id="chEmp"></div></div>
 <div><label>Estado</label><div class="chips" id="chEst"></div></div>
 <div><label>Tareas</label><select id="tarea"><option value="">Todas las tareas</option></select></div>
 <button class="reset" id="reset">Quitar filtros</button>
</div>
<div class="activos" id="activos"></div>
<div class="kpis">
 <div class="kpi"><b id="kPartes">0</b><span id="kPartesL">Partes</span></div>
 <div class="kpi"><b id="kZonas">0</b><span>Zonas trabajadas</span></div>
 <div class="kpi"><b id="kTareas">0</b><span>Tareas realizadas</span></div>
 <div class="kpi"><b id="kHH">0</b><span>Horas totales</span></div>
 <div class="kpi"><b id="kExtra">0</b><span>Horas extra</span></div>
 <div class="kpi"><b id="kPel">0</b><span>Horas peligrosidad</span></div>
</div>
<div class="grid">
 <div class="card"><h2>Dónde se trabaja · pincha una zona para filtrar</h2><div id="mapa"></div>
  <div class="ley">Zonas: <i style="background:#7CFC00;border:2px solid #B8FF5A"></i>sin trabajos en el filtro <i style="background:#FFEB3C"></i>pocas horas totales <i style="background:#DC3714"></i>muchas <i style="background:#3D8BFF"></i>solo programadas · el círculo crece con las horas totales (se oculta al acercar)</div></div>
 <div class="lado">
  <div class="card"><h2>Horas por trabajador · pincha para filtrar</h2><div class="bars" id="bEmp"></div>
   <div class="ley"><i style="background:#5E9A68"></i>ordinarias <i style="background:#E0A030"></i>extra <i style="background:#C0392B"></i>peligrosidad</div></div>
  <div class="card"><h2>Tareas (nº de veces, según estado elegido) · pincha para filtrar</h2><div class="bars" id="bTar"></div></div>
 </div>
</div>
<div class="tabla card"><h2>Partes (<span id="nFil">0</span>) · pincha una fila para verla en el mapa</h2>
<table><thead><tr><th>Fecha</th><th>Estado</th><th>Zona</th><th>Empleados</th><th>Tareas (horas)</th><th class="num">H/trabajador</th><th class="num">H. totales</th><th class="num">Extra</th><th class="num">Pelig.</th><th>Observaciones</th></tr></thead><tbody id="tb"></tbody></table></div>
</div><!-- /tabZV -->
<div id="tabARB" hidden>
<div class="filtros">
 <div><label>Vida</label><select id="aVida"><option value="Dado de alta">Dado de alta</option><option value="">Todos</option><option value="Propuesto">Propuesto</option><option value="Dado de baja">Dado de baja</option></select></div>
 <div><label>Estado vitalidad</label><select id="aEst"><option value="">Todos</option></select></div>
 <div><label>Especie</label><select id="aEsp"><option value="">Todas</option></select></div>
 <div><label>Ubicación</label><select id="aUbi"><option value="">Todas</option></select></div>
 <div><label>Buscar nº árbol</label><input id="aQ" type="search" placeholder="ID" style="width:90px"></div>
 <div><label>Estado actuación</label><div class="chips" id="aFase"></div></div>
 <div><label>Tipo actuación</label><select id="aTipo"><option value="">Todos</option></select></div>
 <div><label>Prioridad</label><select id="aPrio"><option value="">Todas</option></select></div>
 <div><label>Programada por</label><select id="aAyto"><option value="">Todos</option><option value="SI">AYTO</option><option value="NO">Nosotros</option></select></div>
 <div><label>Desde</label><input type="date" id="aDesde"></div>
 <div><label>Hasta</label><input type="date" id="aHasta"></div>
 <button class="reset" id="aReset">Quitar filtros</button>
</div>
<div class="activos" id="aActivos"></div>
<div class="kpis">
 <div class="kpi"><b id="akArb">0</b><span>Árboles en el mapa</span></div>
 <div class="kpi"><b id="akConP">0</b><span>Con actuación pendiente o programada</span></div>
 <div class="kpi"><b id="akAct">0</b><span>Actuaciones (según filtros)</span></div>
 <div class="kpi"><b id="akPend">0</b><span>Pendientes</span></div>
 <div class="kpi"><b id="akProg">0</b><span>Programadas</span></div>
 <div class="kpi"><b id="akAyto">0</b><span>Programadas por el AYTO</span></div>
</div>
<div class="grid">
 <div class="card"><h2>Arbolado · pincha un árbol para ver su ficha</h2><div id="mapaA" style="height:560px;border-radius:8px"></div>
  <div class="ley"><i style="background:#e31a1c"></i>pendiente/programada por AYTO <i style="background:#f28c1e"></i>pendiente/programada <i style="background:#2e9b46"></i>sin actuaciones pendientes <i style="background:#9aa19a"></i>baja / propuesto</div></div>
 <div class="lado">
  <div class="card" id="ficha"><h2>Ficha del árbol</h2><div class="ley">Pincha un árbol en el mapa o una fila de la tabla.</div></div>
  <div class="card"><h2>Actuaciones por tipo · pincha para filtrar</h2><div class="bars" id="aBars"></div></div>
 </div>
</div>
<div class="tabla card"><h2>Actuaciones (<span id="aN">0</span>) · pincha una fila para ver el árbol</h2>
<table><thead><tr><th>F. programación</th><th>F. actuación</th><th>Estado</th><th>Árbol</th><th>Especie</th><th>Ubicación</th><th>Actuación</th><th>Prioridad</th><th>Medio</th><th>Por</th><th>Motivo</th><th>Observaciones</th></tr></thead><tbody id="aTb"></tbody></table></div>
</div><!-- /tabARB -->
<script>
let D=/*__DATOS__*/null;
function arrancar(){
const $=id=>document.getElementById(id);
const ESTADOS=['Programada','Ejecutada','Anulada'];
const F={desde:"",hasta:"",zona:"",tarea:"",emp:new Set(),est:new Set(['Programada','Ejecutada'])};
const fmt=n=>(Math.round(n*10)/10).toLocaleString('es-ES');
const fd=s=>s.split('-').reverse().join('/');
$('gen').textContent='Actualizado: '+D.generado;
if(D.demo)$('demo').hidden=false;
const zonasNom={};D.zonas.features.forEach(f=>zonasNom[f.properties.id]=f.properties.nombre);
Object.entries(zonasNom).sort((a,b)=>a[1].localeCompare(b[1])).forEach(([id,n])=>$('zona').add(new Option(n,id)));
D.tareas.forEach(t=>$('tarea').add(new Option(t,t)));
D.empleados.forEach(e=>{const c=document.createElement('span');c.className='chip';c.textContent=e;c.onclick=()=>{F.emp.has(e)?F.emp.delete(e):F.emp.add(e);upd()};c.dataset.e=e;$('chEmp').appendChild(c)});
ESTADOS.forEach(e=>{const c=document.createElement('span');c.className='chip est-'+e;c.textContent=e;c.dataset.s=e;c.onclick=()=>{F.est.has(e)?F.est.delete(e):F.est.add(e);upd()};$('chEst').appendChild(c)});
['desde','hasta','zona','tarea'].forEach(k=>$(k).onchange=e=>{F[k]=e.target.value;upd()});
$('reset').onclick=()=>{F.desde=F.hasta=F.zona=F.tarea="";F.emp.clear();F.est=new Set(['Programada','Ejecutada']);['desde','hasta','zona','tarea'].forEach(k=>$(k).value="");upd()};

const map=L.map('mapa',{preferCanvas:true});
L.tileLayer.wms('https://www.ign.es/wms-inspire/pnoa-ma',{layers:'OI.OrthoimageCoverage',format:'image/jpeg',maxZoom:21,attribution:'Ortofoto PNOA © IGN'}).addTo(map);
let stat={};
const capa=L.geoJSON(D.zonas,{style:f=>estilo(f.properties.id),
 onEachFeature:(f,l)=>{l.on('click',()=>{F.zona=(F.zona==String(f.properties.id))?"":String(f.properties.id);$('zona').value=F.zona;upd()});
 l.bindTooltip(()=>tip(f.properties),{sticky:true})}}).addTo(map);
const puntos=L.layerGroup().addTo(map);
map.on('zoomend',()=>{if(map.getZoom()>=17)map.removeLayer(puntos);else if(!map.hasLayer(puntos))map.addLayer(puntos)});
if(capa.getBounds().isValid())map.fitBounds(capa.getBounds(),{padding:[10,10]});else map.setView([37.30,-3.137],15);
function estilo(id){const s=stat[id],mx=Math.max(1,...Object.values(stat).map(v=>v.hh));
 const sel=F.zona==String(id);
 if(!s)return{color:sel?'#FF3B30':'#B8FF5A',weight:sel?4:2,fillColor:'#7CFC00',fillOpacity:.18};
 if(!s.n)return{color:sel?'#FF3B30':'#3D8BFF',weight:sel?4:3,dashArray:'6 4',fillColor:'#3D8BFF',fillOpacity:.45};
 const t=Math.sqrt(s.hh/mx);const c=`rgb(${Math.round(255-35*t)},${Math.round(235-180*t)},${Math.round(60-40*t)})`;
 return{color:sel?'#FF3B30':'#FFFFFF',weight:sel?4:2.5,fillColor:c,fillOpacity:.75}}
function tip(p){const s=stat[p.id];if(!s)return `<b>${p.nombre}</b><br>Sin trabajos con los filtros actuales`;
 const top=Object.entries(s.tar).sort((a,b)=>b[1]-a[1]).slice(0,5).map(([t,n])=>`${t}: ${n}`).join('<br>');
 return `<b>${p.nombre}</b><br>${s.n} ejecutadas · ${s.prog} programadas<br>${fmt(s.hh)} h totales${s.ult?'<br>Último trabajo: '+fd(s.ult):''}${s.emp.size?'<br>Trabajadores: '+[...s.emp].join(', '):''}<br><br>${top}`}

function pasa(p,ign){
 if(!F.est.has(p.estado))return false;
 if(F.desde&&(!p.fecha||p.fecha<F.desde))return false;if(F.hasta&&(!p.fecha||p.fecha>F.hasta))return false;
 if(ign!=='zona'&&F.zona&&String(p.zona_id)!==F.zona)return false;
 if(ign!=='emp'&&F.emp.size&&!p.empleados.some(e=>F.emp.has(e)))return false;
 if(ign!=='tarea'&&F.tarea&&!p.tareas.some(t=>t.t===F.tarea))return false;return true}
const empsDe=p=>F.emp.size?p.empleados.filter(e=>F.emp.has(e)):p.empleados;
const tarsDe=p=>F.tarea?p.tareas.filter(t=>t.t===F.tarea):p.tareas;

function upd(){
 document.querySelectorAll('#chEst .chip').forEach(c=>c.classList.toggle('on',F.est.has(c.dataset.s)));
 document.querySelectorAll('#chEmp .chip').forEach(c=>c.classList.toggle('on',F.emp.has(c.dataset.e)));
 const sel=D.partes.filter(p=>pasa(p));
 // KPIs (horas totales = horas por trabajador x empleados contados)
 let hh=0,ex=0,pe=0,nt=0;const zs=new Set();
 sel.forEach(p=>{zs.add(p.zona_id);if(p.estado!=='Ejecutada')return;const ne=empsDe(p).length;const h=F.tarea?tarsDe(p).reduce((a,t)=>a+t.h,0):p.horas;hh+=h*ne;ex+=p.extra*ne;pe+=p.pelig*ne;nt+=tarsDe(p).length;zs.add(p.zona_id)});
 const ne_=sel.filter(p=>p.estado==='Ejecutada').length,np_=sel.filter(p=>p.estado==='Programada').length;
 $('kPartes').textContent=sel.length;$('kPartesL').textContent=`Actuaciones (${ne_} ejecutadas · ${np_} programadas)`;$('kZonas').textContent=zs.size;$('kTareas').textContent=nt;$('kHH').textContent=fmt(hh);$('kExtra').textContent=fmt(ex);$('kPel').textContent=fmt(pe);
 // mapa: ignora el filtro de zona para que se sigan viendo las demás
 stat={};D.partes.filter(p=>pasa(p,'zona')).forEach(p=>{const s=stat[p.zona_id]??={n:0,prog:0,hh:0,ult:'',emp:new Set(),tar:{}};
  if(p.estado!=='Ejecutada'){s.prog=(s.prog||0)+1;tarsDe(p).forEach(t=>s.tar[t.t+' (prog.)']=(s.tar[t.t+' (prog.)']||0)+1);return}
  const ne=empsDe(p).length;s.n++;s.hh+=(F.tarea?tarsDe(p).reduce((a,t)=>a+t.h,0):p.horas)*ne;if(p.fecha>s.ult)s.ult=p.fecha;
  empsDe(p).forEach(e=>s.emp.add(e));tarsDe(p).forEach(t=>s.tar[t.t]=(s.tar[t.t]||0)+1)});
 capa.setStyle(f=>estilo(f.properties.id));
 puntos.clearLayers();const mxh=Math.max(1,...Object.values(stat).map(v=>v.hh));
 D.zonas.features.forEach(f=>{const s=stat[f.properties.id];if(!s||!s.n)return;
  const m=L.circleMarker(f.properties.c,{radius:3+7*Math.sqrt(s.hh/mxh),color:'#fff',weight:1.5,fillColor:F.zona==String(f.properties.id)?'#FF3B30':'#E8452C',fillOpacity:.8,weight:1.5});
  m.bindTooltip(()=>tip(f.properties));m.on('click',()=>{F.zona=(F.zona==String(f.properties.id))?"":String(f.properties.id);$('zona').value=F.zona;upd()});puntos.addLayer(m)});
 // barras empleados (ignora filtro de empleado para poder elegir otro)
 const he={};D.partes.filter(p=>pasa(p,'emp')).forEach(p=>{const h=F.tarea?tarsDe(p).reduce((a,t)=>a+t.h,0):p.horas;
  p.empleados.forEach(e=>{const o=he[e]??={h:0,x:0,p:0};o.h+=h;o.x+=p.extra;o.p+=p.pelig})});
 const mxe=Math.max(1,...Object.values(he).map(o=>o.h+o.x+o.p));
 $('bEmp').innerHTML=Object.entries(he).sort((a,b)=>(b[1].h+b[1].x+b[1].p)-(a[1].h+a[1].x+a[1].p)).map(([e,o])=>
  `<div class="bar${F.emp.has(e)?' on':''}" data-e="${e}"><span class="n">${e}</span><span style="display:flex"><span class="t" style="width:${o.h/mxe*100}%"></span><span class="x" style="width:${o.x/mxe*100}%"></span><span class="p" style="width:${o.p/mxe*100}%"></span></span><span class="v">${fmt(o.h+o.x+o.p)} h</span></div>`).join('')||'<div class="ley">Sin datos</div>';
 document.querySelectorAll('#bEmp .bar').forEach(b=>b.onclick=()=>{const e=b.dataset.e;F.emp.has(e)?F.emp.delete(e):F.emp.add(e);upd()});
 // barras tareas (ignora filtro de tarea)
 const ct={};D.partes.filter(p=>pasa(p,'tarea')).forEach(p=>p.tareas.forEach(t=>{const o=ct[t.t]??={n:0,h:0};o.n++;o.h+=t.h}));
 const mxt=Math.max(1,...Object.values(ct).map(o=>o.n));
 $('bTar').innerHTML=Object.entries(ct).sort((a,b)=>b[1].n-a[1].n).map(([t,o])=>
  `<div class="bar${F.tarea===t?' on':''}" data-t="${t}"><span class="n" title="${t}">${t}</span><span class="t" style="width:${o.n/mxt*100}%"></span><span class="v">${o.n} · ${fmt(o.h)} h</span></div>`).join('')||'<div class="ley">Sin datos</div>';
 document.querySelectorAll('#bTar .bar').forEach(b=>b.onclick=()=>{F.tarea=F.tarea===b.dataset.t?"":b.dataset.t;$('tarea').value=F.tarea;upd()});
 // tabla
 $('nFil').textContent=sel.length;
 $('tb').innerHTML=sel.slice(0,500).map(p=>{const ne=p.empleados.length;return `<tr class="fila" data-z="${p.zona_id}"><td>${p.fecha?fd(p.fecha):'sin fecha'}</td><td><span class="bd bd-${p.estado}">${p.estado}${p.prioridad?' · '+p.prioridad:''}</span></td><td>${p.zona}</td><td>${p.empleados.join(', ')}</td><td>${p.tareas.map(t=>p.estado==='Ejecutada'?`${t.t} (${fmt(t.h)} h)`:t.t).join(' · ')}</td><td class="num">${fmt(p.horas)}</td><td class="num">${fmt(p.horas*ne)}</td><td class="num">${fmt(p.extra)}</td><td class="num">${fmt(p.pelig)}</td><td>${p.obs}</td></tr>`}).join('');
 document.querySelectorAll('#tb tr').forEach(r=>r.onclick=()=>{capa.eachLayer(l=>{if(String(l.feature.properties.id)===r.dataset.z){map.fitBounds(l.getBounds(),{maxZoom:18});l.openTooltip(l.getBounds().getCenter())}})});
 // resumen de filtros activos
 const a=[];if(F.desde||F.hasta)a.push(`Fechas: ${F.desde?fd(F.desde):'…'} – ${F.hasta?fd(F.hasta):'…'}`);if(F.zona)a.push('Zona: '+zonasNom[F.zona]);if(F.emp.size)a.push('Empleados: '+[...F.emp].join(', '));if(F.tarea)a.push('Tarea: '+F.tarea);if(F.est.size!==2||!F.est.has('Programada')||!F.est.has('Ejecutada'))a.push('Estado: '+([...F.est].join(', ')||'ninguno'));
 $('activos').textContent=a.length?'Filtrando por → '+a.join(' · '):'';
}
upd();
iniciarPestanas();
setInterval(async()=>{const N=await obtener();if(N&&N.generado!==D.generado)$('act').click()},120000);
function aviso(t){$('aviso').textContent=t;$('aviso').hidden=false;clearTimeout(aviso.t);aviso.t=setTimeout(()=>$('aviso').hidden=true,4000)}
function rellenarSelects(){const z=$('zona').value,t=$('tarea').value;
 $('zona').length=1;$('tarea').length=1;for(const k in zonasNom)delete zonasNom[k];
 D.zonas.features.forEach(f=>zonasNom[f.properties.id]=f.properties.nombre);
 Object.entries(zonasNom).sort((a,b)=>a[1].localeCompare(b[1])).forEach(([id,n])=>$('zona').add(new Option(n,id)));
 D.tareas.forEach(x=>$('tarea').add(new Option(x,x)));$('zona').value=z;$('tarea').value=t}
$('act').onclick=async()=>{const b=$('act');b.disabled=true;b.textContent='⟳ Cargando…';
 const N=await obtener();b.disabled=false;b.textContent='⟳ Actualizar';
 if(!N){aviso('No se han podido leer los datos');return}
 const antes=D.generado;D=N;capa.clearLayers();capa.addData(D.zonas);rellenarSelects();
 $('gen').textContent='Actualizado: '+D.generado;$('demo').hidden=!D.demo;upd();if(window.ARB)ARB.cargar();
 aviso(antes===D.generado?'Ya tienes los datos más recientes ('+D.generado+')':'Datos actualizados: '+D.partes.length+' partes')};
}  // fin arrancar

// ================= PESTAÑAS =================
function iniciarPestanas(){
 if(!D.arb){$('tabBtnARB').hidden=true;return}
 document.querySelectorAll('nav.tabs .tab').forEach(b=>b.onclick=()=>{
  document.querySelectorAll('nav.tabs .tab').forEach(x=>x.classList.toggle('on',x===b));
  $('tabZV').hidden=b.dataset.t!=='ZV';$('tabARB').hidden=b.dataset.t!=='ARB';
  if(b.dataset.t==='ARB'){if(!window.ARB)window.ARB=crearArbolado();setTimeout(()=>ARB.map.invalidateSize(),50)}
  else setTimeout(()=>window.dispatchEvent(new Event('resize')),50);
 })}

// ================= ARBOLADO =================
function crearArbolado(){
 const FASES=['Pendiente','Programada','Ejecutada'];
 const FA={vida:'Dado de alta',est:'',esp:'',ubi:'',q:'',tipo:'',prio:'',ayto:'',desde:'',hasta:'',fase:new Set(['Pendiente','Programada']),sel:null};
 let A=[],ACT=[],porArbol=new Map(),porId=new Map(),encuadrado=false,sub='datos';
 const esc=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
 const fd2=s=>s?s.split('-').reverse().join('/'):'';
 const fe=a=>a.fp||a.f||'';
 const mapA=L.map('mapaA',{preferCanvas:true});
 L.tileLayer.wms('https://www.ign.es/wms-inspire/pnoa-ma',{layers:'OI.OrthoimageCoverage',format:'image/jpeg',maxZoom:21,attribution:'Ortofoto PNOA © IGN'}).addTo(mapA);
 const capaA=L.layerGroup().addTo(mapA);let marcas=new Map();
 const opts=(sel,arr)=>{const v=$(sel).value;$(sel).length=1;arr.forEach(x=>$(sel).add(new Option(x,x)));$(sel).value=v};
 const uniq=a=>[...new Set(a.filter(Boolean))].sort((x,y)=>String(x).localeCompare(String(y),'es'));
 FASES.forEach(f=>{const c=document.createElement('span');c.className='chip est-'+f;c.textContent=f;c.dataset.s=f;
  c.onclick=()=>{FA.fase.has(f)?FA.fase.delete(f):FA.fase.add(f);upd()};$('aFase').appendChild(c)});
 const M={aVida:'vida',aEst:'est',aEsp:'esp',aUbi:'ubi',aTipo:'tipo',aPrio:'prio',aAyto:'ayto',aDesde:'desde',aHasta:'hasta'};
 for(const [id,k] of Object.entries(M))$(id).onchange=e=>{FA[k]=e.target.value;upd()};
 $('aQ').oninput=e=>{FA.q=e.target.value.trim();upd()};
 $('aReset').onclick=()=>{Object.assign(FA,{vida:'Dado de alta',est:'',esp:'',ubi:'',q:'',tipo:'',prio:'',ayto:'',desde:'',hasta:''});
  FA.fase=new Set(['Pendiente','Programada']);for(const [id,k] of Object.entries(M))$(id).value=FA[k];$('aQ').value='';upd()};
 function cargar(){
  A=D.arb.arboles;ACT=D.arb.acts;porId=new Map(A.map(t=>[t.id,t]));porArbol=new Map();
  ACT.forEach(a=>{if(!porArbol.has(a.arb))porArbol.set(a.arb,[]);porArbol.get(a.arb).push(a)});
  porArbol.forEach(l=>l.sort((x,y)=>fe(y).localeCompare(fe(x))));
  opts('aEst',uniq(A.map(t=>t.est)));opts('aEsp',uniq(A.map(t=>t.esp)));opts('aUbi',uniq(A.map(t=>t.ubi)));
  opts('aTipo',uniq(ACT.map(a=>a.tipo)));opts('aPrio',uniq(ACT.map(a=>a.prio)));
  capaA.clearLayers();marcas=new Map();
  A.forEach(t=>{const m=L.circleMarker(t.c,{radius:5,weight:1,color:'#fff',fillOpacity:.95});
   m.on('click',()=>seleccionar(t.id,false));m.bindTooltip(()=>`<b>Árbol ${t.id}</b><br>${esc(t.esp)}<br>${esc(t.ubi)}`);marcas.set(t.id,m)});
  if(!encuadrado){encuadrado=true;const b=L.latLngBounds(A.filter(t=>t.vida==='Dado de alta').map(t=>t.c));
   b.isValid()?mapA.fitBounds(b,{padding:[10,10]}):mapA.setView([37.30,-3.137],15)}
  upd();if(FA.sel&&porId.has(FA.sel))ficha(FA.sel)}
 const pasaArbol=t=>(!FA.vida||t.vida===FA.vida)&&(!FA.est||t.est===FA.est)&&(!FA.esp||t.esp===FA.esp)&&(!FA.ubi||t.ubi===FA.ubi)&&(!FA.q||String(t.id)===FA.q);
 const pasaAct=(a,ign)=>FA.fase.has(a.fase)&&(ign==='tipo'||!FA.tipo||a.tipo===FA.tipo)&&(!FA.prio||a.prio===FA.prio)&&(!FA.ayto||a.ayto===FA.ayto)
  &&(!FA.desde||(fe(a)&&fe(a)>=FA.desde))&&(!FA.hasta||(fe(a)&&fe(a)<=FA.hasta));
 const filtroAct=()=>FA.tipo||FA.prio||FA.ayto||FA.desde||FA.hasta;
 const abiertas=t=>(porArbol.get(t.id)||[]).filter(a=>a.fase==='Pendiente'||a.fase==='Programada');
 function color(t){if(t.vida&&t.vida!=='Dado de alta')return '#9aa19a';const l=abiertas(t);
  if(l.some(a=>a.ayto==='SI'))return '#e31a1c';if(l.length)return '#f28c1e';return '#2e9b46'}
 function upd(){
  document.querySelectorAll('#aFase .chip').forEach(c=>c.classList.toggle('on',FA.fase.has(c.dataset.s)));
  const arbs=A.filter(pasaArbol);const ok=new Set(arbs.map(t=>t.id));
  const acts=ACT.filter(a=>ok.has(a.arb)&&pasaAct(a));const conAct=new Set(acts.map(a=>a.arb));
  const vis=filtroAct()?arbs.filter(t=>conAct.has(t.id)):arbs;
  capaA.clearLayers();vis.forEach(t=>{const m=marcas.get(t.id);const s=FA.sel===t.id;
   m.setStyle({fillColor:color(t),color:s?'#000':'#fff',weight:s?3:1});m.setRadius(s?9:5);capaA.addLayer(m);if(s)m.bringToFront()});
  const n=x=>x.toLocaleString('es-ES');
  $('akArb').textContent=n(vis.length);$('akConP').textContent=n(vis.filter(t=>abiertas(t).length).length);
  $('akAct').textContent=n(acts.length);$('akPend').textContent=n(acts.filter(a=>a.fase==='Pendiente').length);
  $('akProg').textContent=n(acts.filter(a=>a.fase==='Programada').length);$('akAyto').textContent=n(acts.filter(a=>a.ayto==='SI').length);
  const ct={};ACT.filter(a=>ok.has(a.arb)&&pasaAct(a,'tipo')).forEach(a=>ct[a.tipo]=(ct[a.tipo]||0)+1);
  const mx=Math.max(1,...Object.values(ct));
  $('aBars').innerHTML=Object.entries(ct).sort((a,b)=>b[1]-a[1]).map(([t,c])=>`<div class="bar${FA.tipo===t?' on':''}" data-t="${esc(t)}"><span class="n" title="${esc(t)}">${esc(t)}</span><span class="t" style="width:${c/mx*100}%"></span><span class="v">${c}</span></div>`).join('')||'<div class="ley">Sin actuaciones con estos filtros</div>';
  document.querySelectorAll('#aBars .bar').forEach(b=>b.onclick=()=>{FA.tipo=FA.tipo===b.dataset.t?'':b.dataset.t;$('aTipo').value=FA.tipo;upd()});
  $('aN').textContent=n(acts.length)+(acts.length>600?' · se muestran las 600 más recientes':'');
  const ord=acts.slice().sort((x,y)=>fe(y).localeCompare(fe(x))).slice(0,600);
  $('aTb').innerHTML=ord.map(a=>{const t=porId.get(a.arb)||{};return `<tr class="fila" data-a="${a.arb}"><td>${fd2(a.fp)}</td><td>${fd2(a.f)}</td><td><span class="bd bd-${a.fase}">${a.fase}</span></td><td>${a.arb??''}</td><td>${esc(t.esp)}</td><td>${esc(t.ubi)}</td><td>${esc(a.tipo)}${a.ejec?'<br><small>Ejec.: '+esc(a.ejec)+'</small>':''}</td><td>${esc(a.prio)}</td><td>${esc(a.medio)}</td><td>${a.ayto==='SI'?'<b style="color:#e31a1c">AYTO</b>':'Nosotros'}</td><td>${esc(a.causa)}</td><td>${esc(a.obs)}</td></tr>`}).join('');
  document.querySelectorAll('#aTb tr').forEach(r=>r.onclick=()=>seleccionar(+r.dataset.a,true));
  const x=[];if(FA.vida)x.push('Vida: '+FA.vida);if(FA.est)x.push('Estado: '+FA.est);if(FA.esp)x.push('Especie: '+FA.esp);if(FA.ubi)x.push('Ubicación: '+FA.ubi);if(FA.q)x.push('Árbol '+FA.q);
  if(FA.tipo)x.push('Tipo: '+FA.tipo);if(FA.prio)x.push('Prioridad: '+FA.prio);if(FA.ayto)x.push(FA.ayto==='SI'?'Programadas por AYTO':'Programadas por nosotros');
  if(FA.desde||FA.hasta)x.push(`Fechas: ${fd2(FA.desde)||'…'} – ${fd2(FA.hasta)||'…'}`);x.push('Actuaciones: '+([...FA.fase].join(', ')||'ninguna'));
  $('aActivos').textContent='Filtrando por → '+x.join(' · ');
 }
 function seleccionar(id,zoom){const t=porId.get(id);if(!t)return;FA.sel=id;if(zoom)mapA.setView(t.c,Math.max(mapA.getZoom(),19));ficha(id);upd()}
 function ficha(id){const t=porId.get(id);if(!t)return;const h=porArbol.get(id)||[];
  const v=(k,x)=>x!==null&&x!==undefined&&x!==''?`<b>${k}</b><span>${esc(x)}</span>`:'';
  const datos=`<div class="dl">${v('Especie',t.esp)}${v('Ubicación',t.ubi)}${v('Vía / parque',t.via)}${v('Vida',t.vida)}${v('Estado vitalidad',t.est)}${v('Estabilidad',t.estab)}${v('Diám. tronco (cm)',t.dt)}${v('Altura 1ª rama (m)',t.a1)}${v('Altura copa (m)',t.ac)}${v('Diám. copa (m)',t.dc)}${v('Nº fustes',t.nf)}${v('Público / privado',t.pp)}${v('Advertencias',t.inc)}${v('Fecha alta',fd2(t.alta))}${v('Observaciones',t.obs)}</div>`;
  const hist=h.length?h.map(a=>`<div class="it ${a.fase}"><b>${esc(a.tipo)}</b> · <span class="bd bd-${a.fase}">${a.fase}</span>${a.ayto==='SI'?' · <b style="color:#e31a1c">AYTO</b>':''}<br>${a.fp?'Programada: '+fd2(a.fp)+' · ':''}${a.f?'Actuación: '+fd2(a.f)+' · ':''}${a.prio?'Prioridad '+esc(a.prio):''}${a.medio?' · '+esc(a.medio):''}${a.ejec?'<br>Ejecutada: '+esc(a.ejec):''}${a.causa?'<br>Motivo: '+esc(a.causa):''}${a.obs?'<br>'+esc(a.obs):''}</div>`).join(''):'<div class="ley">Sin actuaciones registradas</div>';
  $('ficha').innerHTML=`<h2>Árbol ${t.id} · ${esc(t.esp)}</h2><div class="stabs"><button class="stab ${sub==='datos'?'on':''}" data-s="datos">Datos</button><button class="stab ${sub==='hist'?'on':''}" data-s="hist">Histórico (${h.length})</button></div><div>${sub==='datos'?datos:'<div class="hist">'+hist+'</div>'}</div>`;
  $('ficha').querySelectorAll('.stab').forEach(b=>b.onclick=()=>{sub=b.dataset.s;ficha(id)})}
 cargar();
 return {map:mapA,cargar};
}


// ---------- acceso y cifrado
const $=id=>document.getElementById(id);
const ENC=/*__ENC__*/null, ITER=/*__ITER__*/0;let KEY=null;
const b64=s=>Uint8Array.from(atob(s),c=>c.charCodeAt(0));
async function derivar(u,p){const m=await crypto.subtle.importKey('raw',new TextEncoder().encode(u.trim().toLowerCase()+':'+p),'PBKDF2',false,['deriveKey']);
 return crypto.subtle.deriveKey({name:'PBKDF2',salt:new TextEncoder().encode('visor-guadix-v1'),iterations:ITER,hash:'SHA-256'},m,{name:'AES-GCM',length:256},true,['decrypt'])}
async function descifrar(e,k){const pt=await crypto.subtle.decrypt({name:'AES-GCM',iv:b64(e.iv)},k,b64(e.ct));return JSON.parse(new TextDecoder().decode(pt))}
function cargarJs(){return new Promise(r=>{delete window.DATOS_GUADIX;delete window.DATOS_GUADIX_ENC;const s=document.createElement('script');
 s.src='dashboard_datos.js?t='+Date.now();s.onload=()=>{s.remove();r(window.DATOS_GUADIX_ENC||window.DATOS_GUADIX||null)};s.onerror=()=>{s.remove();r(null)};document.body.appendChild(s)})}
async function obtener(){const r=await cargarJs();if(!r)return null;if(!r.ct)return r;try{return await descifrar(r,KEY)}catch(e){return null}}
async function entrarCon(k){const e=ENC==="ext"?await cargarJs():ENC;if(!e||!e.ct)throw new Error("sin datos");D=await descifrar(e,k);KEY=k;$('login').hidden=true;arrancar()}
if(!ENC){arrancar()}else{
 $('login').hidden=false;
 (async()=>{const g=sessionStorage.getItem('kvg');if(g){try{const k=await crypto.subtle.importKey('raw',b64(g),'AES-GCM',true,['decrypt']);await entrarCon(k)}catch(e){sessionStorage.removeItem('kvg')}}})();
 $('fLogin').onsubmit=async ev=>{ev.preventDefault();$('lErr').textContent='';$('lBtn').disabled=true;$('lBtn').textContent='Comprobando…';
  try{const k=await derivar($('lUser').value,$('lPass').value);await entrarCon(k);
   const raw=await crypto.subtle.exportKey('raw',k);sessionStorage.setItem('kvg',btoa(String.fromCharCode(...new Uint8Array(raw))))}
  catch(e){$('lErr').textContent='Usuario o contraseña incorrectos'}
  $('lBtn').disabled=false;$('lBtn').textContent='Entrar'}}
</script></body></html>"""


# ---------------------------------------------------------------- EXCEL
def generar_excel(partes, empleados, tareas_cat, ruta, demo):
    wb = Workbook()
    f_tit = Font(name="Arial", size=16, bold=True, color="FFFFFF")
    f_h = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    f_n = Font(name="Arial", size=10)
    f_in = Font(name="Arial", size=11, bold=True, color="0000FF")
    fill_v = PatternFill("solid", fgColor=VERDE)
    fill_in = PatternFill("solid", fgColor="FFFF00")
    fill_k = PatternFill("solid", fgColor="EEF4EF")
    borde = Border(*(Side(style="thin", color="DDE3DC"),) * 4)

    # --- hojas de datos (una fila por empleado/parte y por tarea: sin concatenados)
    ws_p = wb.active; ws_p.title = "Partes"
    ws_e = wb.create_sheet("Empleados_Partes")
    ws_t = wb.create_sheet("Tareas")
    hojas = [
        (ws_p, ["ID_PARTE", "FECHA", "ESTADO", "ZONA", "EMPLEADOS", "N_EMPLEADOS", "TAREAS", "HORAS_POR_TRABAJADOR", "HORAS_TOTALES", "HORAS_EXTRA", "HORAS_PELIGROSIDAD", "OBSERVACIONES"], "tPartes"),
        (ws_e, ["ID_PARTE", "FECHA", "ESTADO", "ZONA", "EMPLEADO", "HORAS", "HORAS_EXTRA", "HORAS_PELIGROSIDAD", "HORAS_TOTALES_EMPLEADO"], "tEmpleados"),
        (ws_t, ["ID_PARTE", "FECHA", "ESTADO", "ZONA", "TAREA", "HORAS_POR_TRABAJADOR", "N_EMPLEADOS", "HORAS_TOTALES"], "tTareas"),
    ]
    for ws, cab, _ in hojas:
        ws.append(cab)
    for p in sorted(partes, key=lambda x: x["fecha"] or "9999"):
        f = dt.date.fromisoformat(p["fecha"]) if p["fecha"] else None
        es = p.get("estado", "Ejecutada")
        ne = len(p["empleados"])
        ws_p.append([p["id"], f, es, p["zona"], ", ".join(p["empleados"]), ne,
                     " · ".join(f"{t['t']} ({t['h']} h)" for t in p["tareas"]), p["horas"], None,
                     p["extra"], p["pelig"], p["obs"]])
        r = ws_p.max_row
        ws_p[f"I{r}"] = f"=H{r}*F{r}"
        for e in p["empleados"]:
            ws_e.append([p["id"], f, es, p["zona"], e, p["horas"], p["extra"], p["pelig"], None])
            r = ws_e.max_row
            ws_e[f"I{r}"] = f"=F{r}+G{r}+H{r}"
        for t in p["tareas"]:
            ws_t.append([p["id"], f, es, p["zona"], t["t"], t["h"], ne, None])
            r = ws_t.max_row
            ws_t[f"H{r}"] = f"=F{r}*G{r}"
    for ws, cab, nombre in hojas:
        n = max(ws.max_row, 2)
        if ws.max_row == 1:
            ws.append([None] * len(cab))
        for c in ws[1]:
            c.font = f_h; c.fill = fill_v
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.font = f_n
                if c.column == 2: c.number_format = "dd/mm/yyyy"
                elif isinstance(c.value, (int, float)) or (isinstance(c.value, str) and c.value.startswith("=")):
                    c.number_format = "#,##0.0"
        for i, h in enumerate(cab, 1):
            ws.column_dimensions[get_column_letter(i)].width = max(12, min(45, len(h) + 4))
        tab = Table(displayName=nombre, ref=f"A1:{get_column_letter(len(cab))}{n}")
        tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium7", showRowStripes=True)
        ws.add_table(tab)
        ws.freeze_panes = "A2"
    ws_p.column_dimensions["G"].width = 60; ws_p.column_dimensions["E"].width = 35; ws_p.column_dimensions["D"].width = 35
    ws_e.column_dimensions["D"].width = 35; ws_t.column_dimensions["D"].width = 35; ws_t.column_dimensions["E"].width = 32

    # --- listas para desplegables
    ws_l = wb.create_sheet("Listas")
    zonas = sorted({p["zona"] for p in partes})
    ws_l["A1"] = "ZONAS"; ws_l["A2"] = "Todas"
    for i, z in enumerate(zonas, 3): ws_l[f"A{i}"] = z
    ws_l.sheet_state = "hidden"

    # --- DASHBOARD
    d = wb.create_sheet("Dashboard", 0)
    d.sheet_view.showGridLines = False
    for col, w in zip("ABCDEFGHIJK", [3, 34, 14, 14, 14, 16, 3, 34, 14, 14, 16]):
        d.column_dimensions[col].width = w
    d.merge_cells("B1:K1"); d["B1"] = "DASHBOARD PARTES DE TRABAJO · ZONAS VERDES GUADIX"
    d["B1"].font = f_tit; d["B1"].fill = fill_v; d.row_dimensions[1].height = 30
    d["B2"] = f"Actualizado: {dt.datetime.now(TZ):%d/%m/%Y %H:%M}" + ("   ·   DATOS DE EJEMPLO" if demo else "")
    d["B2"].font = Font(name="Arial", size=9, italic=True, color="C0392B" if demo else "6B766D")

    hoy = dt.date.today()
    fechas = [dt.date.fromisoformat(p["fecha"]) for p in partes if p["fecha"]] or [hoy]
    for r, (lab, val, fmt_) in enumerate([("Desde", min(fechas), "dd/mm/yyyy"), ("Hasta", max(max(fechas), hoy), "dd/mm/yyyy"), ("Zona", "Todas", None), ("Estado", "Todos", None)], 4):
        d[f"B{r}"] = lab; d[f"B{r}"].font = Font(name="Arial", size=10, bold=True)
        c = d[f"C{r}"]; c.value = val; c.font = f_in; c.fill = fill_in; c.border = borde
        if fmt_: c.number_format = fmt_
    d.merge_cells("C6:F6")
    dv = DataValidation(type="list", formula1=f"=Listas!$A$2:$A${len(zonas) + 2}", allow_blank=False)
    d.add_data_validation(dv); dv.add("C6")
    ws_l["B1"] = "ESTADOS"
    for i, e in enumerate(["Todos", "Ejecutada", "Programada", "Anulada"], 2): ws_l[f"B{i}"] = e
    dv2 = DataValidation(type="list", formula1="=Listas!$B$2:$B$5", allow_blank=False)
    d.add_data_validation(dv2); dv2.add("C7")
    d.merge_cells("C7:F7")
    d["H4"] = "Cambia las celdas amarillas (fechas, zona y estado) y todo el resumen se recalcula."
    d["H4"].font = Font(name="Arial", size=9, italic=True, color="6B766D")

    Z = 'IF($C$6="Todas","*",$C$6)'
    S = 'IF($C$7="Todos","*",$C$7)'
    rngP = f'tPartes[FECHA],">="&$C$4,tPartes[FECHA],"<="&$C$5,tPartes[ZONA],{Z},tPartes[ESTADO],{S}'
    rngE = f'tEmpleados[FECHA],">="&$C$4,tEmpleados[FECHA],"<="&$C$5,tEmpleados[ZONA],{Z},tEmpleados[ESTADO],{S}'
    rngT = f'tTareas[FECHA],">="&$C$4,tTareas[FECHA],"<="&$C$5,tTareas[ZONA],{Z},tTareas[ESTADO],{S}'
    kpis = [("ACTUACIONES", f"=COUNTIFS({rngP})", "0"),
            ("HORAS TOTALES", f"=SUMIFS(tPartes[HORAS_TOTALES],{rngP})", "#,##0.0"),
            ("TAREAS", f"=COUNTIFS({rngT})", "0"),
            ("HORAS EXTRA", f"=SUMIFS(tEmpleados[HORAS_EXTRA],{rngE})", "#,##0.0"),
            ("HORAS PELIGROSIDAD", f"=SUMIFS(tEmpleados[HORAS_PELIGROSIDAD],{rngE})", "#,##0.0")]
    # tarjetas en fila 9-10
    pos = [("B", "B"), ("C", "D"), ("E", "F"), ("H", "H"), ("I", "K")]
    for (lab, fml, nf), (c1, c2) in zip(kpis, pos):
        if c1 != c2:
            d.merge_cells(f"{c1}9:{c2}9"); d.merge_cells(f"{c1}10:{c2}10")
        d[f"{c1}9"] = lab; d[f"{c1}9"].font = Font(name="Arial", size=9, bold=True, color="6B766D")
        d[f"{c1}10"] = fml; d[f"{c1}10"].font = Font(name="Arial", size=22, bold=True, color=VERDE)
        d[f"{c1}10"].number_format = nf
        for c in (d[f"{c1}9"], d[f"{c1}10"]):
            c.fill = fill_k; c.alignment = Alignment(horizontal="center", vertical="center")
    d.row_dimensions[10].height = 34

    # tabla por empleado
    r0 = 13
    d[f"B{r0-1}"] = "HORAS POR TRABAJADOR"; d[f"B{r0-1}"].font = Font(name="Arial", size=11, bold=True, color=VERDE)
    for c, h in zip("BCDEF", ["EMPLEADO", "PARTES", "HORAS", "H. EXTRA", "H. PELIGROSIDAD"]):
        d[f"{c}{r0}"] = h; d[f"{c}{r0}"].font = f_h; d[f"{c}{r0}"].fill = fill_v
    for i, e in enumerate(empleados, r0 + 1):
        d[f"B{i}"] = e
        crit = f'{rngE},tEmpleados[EMPLEADO],$B{i}'
        d[f"C{i}"] = f"=COUNTIFS({crit})"
        d[f"D{i}"] = f"=SUMIFS(tEmpleados[HORAS],{crit})"
        d[f"E{i}"] = f"=SUMIFS(tEmpleados[HORAS_EXTRA],{crit})"
        d[f"F{i}"] = f"=SUMIFS(tEmpleados[HORAS_PELIGROSIDAD],{crit})"
        for c in "BCDEF":
            d[f"{c}{i}"].font = f_n; d[f"{c}{i}"].border = borde
            if c != "B": d[f"{c}{i}"].number_format = "#,##0.0" if c != "C" else "0"
    re_ = r0 + len(empleados)
    ch = BarChart(); ch.type = "bar"; ch.grouping = "stacked"; ch.overlap = 100
    ch.title = "Horas por trabajador"; ch.height = 7.5; ch.width = 16
    ch.add_data(Reference(d, min_col=4, max_col=6, min_row=r0, max_row=re_), titles_from_data=True)
    ch.set_categories(Reference(d, min_col=2, min_row=r0 + 1, max_row=re_))
    for s, col in zip(ch.series, ["5E9A68", "E0A030", "C0392B"]):
        s.graphicalProperties.solidFill = col; s.graphicalProperties.line.noFill = True
    ch.roundedCorners = False; ch.legend.position = "b"; ch.legend.overlay = False; ch.title.overlay = False
    ch.x_axis.delete = False; ch.y_axis.delete = False; ch.x_axis.scaling.orientation = "maxMin"
    d.add_chart(ch, f"B{re_ + 2}")

    # tabla por tarea
    d[f"H{r0-1}"] = "TAREAS (según el estado elegido)"; d[f"H{r0-1}"].font = Font(name="Arial", size=11, bold=True, color=VERDE)
    for c, h in zip("HIJK", ["TAREA", "Nº VECES", "H/TRABAJADOR", "HORAS TOTALES"]):
        d[f"{c}{r0}"] = h; d[f"{c}{r0}"].font = f_h; d[f"{c}{r0}"].fill = fill_v
    tar = [t for t in tareas_cat]
    for i, t in enumerate(tar, r0 + 1):
        d[f"H{i}"] = t
        crit = f'{rngT},tTareas[TAREA],$H{i}'
        d[f"I{i}"] = f"=COUNTIFS({crit})"
        d[f"J{i}"] = f"=SUMIFS(tTareas[HORAS_POR_TRABAJADOR],{crit})"
        d[f"K{i}"] = f"=SUMIFS(tTareas[HORAS_TOTALES],{crit})"
        for c in "HIJK":
            d[f"{c}{i}"].font = f_n; d[f"{c}{i}"].border = borde
            if c != "H": d[f"{c}{i}"].number_format = "0" if c == "I" else "#,##0.0"
    rt = r0 + len(tar)
    ch2 = BarChart(); ch2.type = "bar"; ch2.title = "Nº de veces por tarea"; ch2.height = 11; ch2.width = 16
    ch2.add_data(Reference(d, min_col=9, min_row=r0, max_row=rt), titles_from_data=True)
    ch2.set_categories(Reference(d, min_col=8, min_row=r0 + 1, max_row=rt))
    ch2.series[0].graphicalProperties.solidFill = VERDE
    ch2.roundedCorners = False; ch2.legend = None; ch2.title.overlay = False
    ch2.x_axis.delete = False; ch2.y_axis.delete = False; ch2.x_axis.scaling.orientation = "maxMin"
    d.add_chart(ch2, f"H{rt + 2}")
    d.freeze_panes = "A11"
    wb.save(ruta)


# ---------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--gpkg", required=True)
    ap.add_argument("--gpkg-arbolado", help="Vegetacion_Puntos.gpkg (pestaña Arbolado)")
    ap.add_argument("--out", default="salida")
    ap.add_argument("--demo", action="store_true", help="añade partes ficticios para revisar el diseño")
    ap.add_argument("--sin-excel", action="store_true", help="genera solo el visor HTML")
    ap.add_argument("--si-cambia", action="store_true", help="solo regenera si el gpkg ha cambiado desde la última vez")
    a = ap.parse_args()
    os.makedirs(a.out, exist_ok=True)
    js = os.path.join(a.out, "dashboard_datos.js")
    if a.si_cambia and os.path.exists(js):
        mt = max(os.path.getmtime(p) for p in (a.gpkg, a.gpkg + "-wal") if os.path.exists(p))
        if mt <= os.path.getmtime(js):
            print("Sin cambios en el gpkg; no se regenera.")
            return
    partes, zonas, empleados, tareas = leer(a.gpkg)
    if a.demo:
        partes += datos_demo(zonas, empleados, tareas)
    usuario, clave = os.environ.get("VISOR_USUARIO"), os.environ.get("VISOR_CLAVE")
    if bool(usuario) != bool(clave):
        raise SystemExit("Falta VISOR_USUARIO o VISOR_CLAVE")
    arbolado = leer_arbolado(a.gpkg_arbolado) if a.gpkg_arbolado else None
    if arbolado: print(f"Arbolado: {len(arbolado['arboles'])} árboles · {len(arbolado['acts'])} actuaciones")
    generar_html(partes, zonas, empleados, tareas, os.path.join(a.out, "index.html" if a.sin_excel else "dashboard_partes_guadix.html"), a.demo, usuario, clave, arbolado)
    print("Visor cifrado con usuario y contraseña" if clave else "AVISO: visor SIN contraseña")
    if a.sin_excel:
        print(f"{len(partes)} partes · {len(zonas)} zonas -> {a.out}")
        return
    try:
        generar_excel(partes, empleados, tareas, os.path.join(a.out, "dashboard_partes_guadix.xlsx"), a.demo)
    except PermissionError:
        print("AVISO: el Excel está abierto; se actualizará en la próxima ejecución.")
        os.utime(js, (0, 0))  # fuerza a reintentar la próxima vez
    print(f"{len(partes)} partes · {len(zonas)} zonas -> {a.out}")


if __name__ == "__main__":
    main()
