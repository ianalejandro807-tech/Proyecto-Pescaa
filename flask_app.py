import csv
import io
import json
import random
import re
import secrets
import shutil
import sqlite3
import threading
import time
from collections import Counter
from datetime import datetime, timedelta, timezone
from pathlib import Path

from flask import (Flask, abort, flash, g, get_flashed_messages, redirect,
                   render_template_string, request, send_from_directory, session, url_for)
import openpyxl
from werkzeug.security import check_password_hash, generate_password_hash

import algoritmos as alg

CARPETA = Path(__file__).resolve().parent
CARPETA_USUARIOS = CARPETA / "usuarios"
RUTA_EXCEL_15000 = CARPETA / "15000.xlsx"
RUTA_EXCEL_30000 = CARPETA / "30000.xlsx"
RUTAS_EXCEL = {15000: RUTA_EXCEL_15000, 30000: RUTA_EXCEL_30000}
CANTIDADES_PERMITIDAS = (15000, 30000)
OPCIONES_MUESTRA_RAPIDA = (15, 30, 60, 80, 100)
NOMBRES_CAMPO = {1: "id_embarcacion", 2: "toneladas_capturadas", 3: "fecha_arribo"}
TIPOS_CAMPO = {1: "Numérico", 2: "Decimal / Numérico", 3: "Fecha / Texto"}
PROYECTO_TITULO = "PROYECTO 4: CAPTURA MARÍTIMA Y REGISTRO PESQUERO RIBEREÑO Y DE ALTA MAR"

DESCRIPCIONES_COLUMNAS = {
    "id_embarcacion": ("Campo Clave #1", "Registro marítimo / matrícula", "Identificador único de la embarcación pesquera."),
    "toneladas_capturadas": ("Campo Clave #2", "Aviso de arribo pesquero", "Volumen numérico de captura descargada en toneladas."),
    "fecha_arribo": ("Campo Clave #3", "Bitácora de puerto / desembarque", "Fecha de arribo o registro cronológico de la embarcación."),
    "especie_maritima": ("Complemento #1", "Aviso de arribo pesquero", "Especie o recurso pesquero reportado en la descarga."),
    "puerto_desembarque": ("Complemento #2", "Bitácora de puerto / capitanía", "Puerto o sitio de desembarque de la captura."),
    "estado": ("Complemento #3", "Registro estatal / CONAPESCA", "Entidad federativa costera donde se registra el arribo."),
    "nombre_permisionario": ("Complemento #4", "Padrón / permiso de pesca", "Titular o permisionario asociado a la embarcación."),
    "tipo_arte_pesca": ("Complemento #5", "Permiso de pesca / bitácora", "Arte o método de captura utilizado en la faena."),
    "dias_alta_mar": ("Complemento #6", "Bitácora de viaje", "Días de operación o permanencia en alta mar."),
    "precio_kilo_venta": ("Complemento #7", "Reporte comercial / lonja", "Precio por kilogramo de venta de la captura."),
}

ESTRUCTURA_CAMPOS = [
    {
        "campo": col,
        "rol": DESCRIPCIONES_COLUMNAS.get(col, (f"Complemento #{i+1}", "Dataset pesquero", "Atributo del registro pesquero."))[0],
        "origen": DESCRIPCIONES_COLUMNAS.get(col, (f"Complemento #{i+1}", "Dataset pesquero", "Atributo del registro pesquero."))[1],
        "descripcion": DESCRIPCIONES_COLUMNAS.get(col, (f"Complemento #{i+1}", "Dataset pesquero", "Atributo del registro pesquero."))[2],
    }
    for i, col in enumerate(alg.COLUMNAS)
]

RUTA_DB = CARPETA / "usuarios.db"
RUTA_CLAVE = CARPETA / "secret.key"
MIN_USUARIO, MAX_USUARIO, MIN_CLAVE = 8, 15, 8
MAX_INVITADO = 24
ADMIN_USUARIO, ADMIN_CLAVE_INICIAL, ADMIN_CORREO = "admin", "admin1234", "ianalejandro807@gmail.com"
VIDA_SESION = 15 * 60
ZONA_LOCAL = timezone(timedelta(hours=-6))


def nombre_valido(nombre):
    if not (MIN_USUARIO <= len(nombre) <= MAX_USUARIO) or "  " in nombre:
        return False
    cuerpo = nombre.rstrip("0123456789")
    return bool(cuerpo) and cuerpo[0].isalpha() and all(c.isalpha() or c in " ._-" for c in cuerpo)


def _clave_secreta():
    if not RUTA_CLAVE.exists():
        RUTA_CLAVE.write_text(secrets.token_hex(32))
    return RUTA_CLAVE.read_text().strip()


app = Flask(__name__)
app.secret_key = _clave_secreta()
app.config.update(SESSION_COOKIE_HTTPONLY=True, SESSION_COOKIE_SAMESITE="Lax",
                  PERMANENT_SESSION_LIFETIME=7 * 86400)
SESIONES, SESIONES_LOCK, INTENTOS = {}, threading.Lock(), {}
INVITADOS = {}
EJECUCIONES_INVITADOS = []
_SEQ_INVITADO = 0


class _Estado:
    def __getitem__(self, k): return g.st[k]
    def __setitem__(self, k, v): g.st[k] = v
    def __contains__(self, k): return k in g.st
    def __bool__(self): return bool(g.st)
    def get(self, k, d=None): return g.st.get(k, d)
    def clear(self): g.st.clear()
    def update(self, *a, **kw): g.st.update(*a, **kw)
    def setdefault(self, k, d=None): return g.st.setdefault(k, d)
    def pop(self, k, d=None): return g.st.pop(k, d)


ST = _Estado()


def fmt_fecha(utc_txt):
    try:
        d = datetime.strptime(utc_txt, "%Y-%m-%d %H:%M:%S").replace(tzinfo=timezone.utc).astimezone(ZONA_LOCAL)
        return f"{d.day:02d}/{d.month:02d}/{d.year} {d.hour % 12 or 12}:{d.minute:02d} {'a. m.' if d.hour < 12 else 'p. m.'}"
    except Exception:
        return utc_txt


def _fmt_bytes(tam):
    if tam < 1024:
        return f"{tam} B"
    if tam < 1024 ** 2:
        return f"{tam / 1024:.1f} KB"
    return f"{tam / (1024 ** 2):.2f} MB"


def _es_numero(val):
    try:
        float(val)
        return True
    except ValueError:
        return False


def _resolver_cantidad_muestra(form_data, max_permitido=None, actual_defecto=None, modo_defecto=None):
    actual = actual_defecto if isinstance(actual_defecto, int) and actual_defecto >= 1 else ST.get("cant_muestra", 30)
    modo_actual = modo_defecto if modo_defecto else ST.get("modo_muestra", "30")
    raw_sel = (form_data.get("cant_muestra_sel") or "").strip()
    raw_custom = (form_data.get("cant_muestra_custom") or "").strip()

    if raw_sel == "custom":
        modo = "custom"
        try:
            valor = int(raw_custom)
        except (TypeError, ValueError):
            valor = actual if isinstance(actual, int) and actual >= 1 else 30
    elif raw_sel:
        try:
            val_opt = int(raw_sel)
            if val_opt in OPCIONES_MUESTRA_RAPIDA:
                modo = str(val_opt)
                valor = val_opt
            else:
                modo = modo_actual
                valor = actual if isinstance(actual, int) and actual >= 1 else 30
        except ValueError:
            modo = modo_actual
            valor = actual if isinstance(actual, int) and actual >= 1 else 30
    else:
        modo = modo_actual
        valor = actual if isinstance(actual, int) and actual >= 1 else 30

    if valor < 1:
        valor = 1
    if isinstance(max_permitido, int) and max_permitido >= 1:
        valor = min(valor, max_permitido)
    return valor, modo


def _resolver_cantidad_busqueda(form_data, max_permitido=None):
    actual = ST.get("cant_muestra_busqueda", ST.get("cant_muestra", 30))
    modo_actual = ST.get("modo_muestra_busqueda", "custom")
    return _resolver_cantidad_muestra(
        form_data,
        max_permitido=max_permitido,
        actual_defecto=actual,
        modo_defecto=modo_actual,
    )


def _sincronizar_orden_vistas(clave, activa):
    vistas = [v for v in ST.get("orden_vistas", []) if v != clave]
    if activa:
        vistas.append(clave)
    ST["orden_vistas"] = vistas


def _consulta(sql, args=(), insertar=False, todos=False):
    con = sqlite3.connect(RUTA_DB)
    con.row_factory = sqlite3.Row
    try:
        with con:
            cur = con.execute(sql, args)
            if insertar:
                return cur.lastrowid
            return cur.fetchall() if todos else cur.fetchone()
    finally:
        con.close()


def init_db():
    _consulta("""CREATE TABLE IF NOT EXISTS usuarios (
                  id INTEGER PRIMARY KEY AUTOINCREMENT,
                  nombre TEXT UNIQUE COLLATE NOCASE NOT NULL,
                  clave_hash TEXT NOT NULL,
                  correo TEXT,
                  token_recuperacion TEXT,
                  token_expira TEXT,
                  creado TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
                  es_admin INTEGER NOT NULL DEFAULT 0)""")
    _consulta("""CREATE TABLE IF NOT EXISTS ejecuciones (
                  id INTEGER PRIMARY KEY AUTOINCREMENT,
                  usuario_id INTEGER NOT NULL,
                  numero_ejecucion INTEGER,
                  campo INTEGER NOT NULL,
                  nombre_campo TEXT NOT NULL,
                  metodo TEXT NOT NULL,
                  ns INTEGER NOT NULL,
                  creado TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP)""")
    cols = [c["name"] for c in _consulta("PRAGMA table_info(usuarios)", todos=True)]
    for col, tipo in [("es_admin", "INTEGER NOT NULL DEFAULT 0"), ("correo", "TEXT"),
                      ("token_recuperacion", "TEXT"), ("token_expira", "TEXT")]:
        if col not in cols:
            _consulta(f"ALTER TABLE usuarios ADD COLUMN {col} {tipo}")
    cols_ej = [c["name"] for c in _consulta("PRAGMA table_info(ejecuciones)", todos=True)]
    if "numero_ejecucion" not in cols_ej:
        _consulta("ALTER TABLE ejecuciones ADD COLUMN numero_ejecucion INTEGER")
        _consulta("""UPDATE ejecuciones
                     SET numero_ejecucion = (
                         SELECT COUNT(*) FROM ejecuciones e2
                         WHERE e2.usuario_id = ejecuciones.usuario_id AND e2.id <= ejecuciones.id
                     )""")
    if not _consulta("SELECT 1 FROM usuarios WHERE es_admin = 1"):
        h = generate_password_hash(ADMIN_CLAVE_INICIAL)
        if _consulta("SELECT 1 FROM usuarios WHERE nombre = ?", (ADMIN_USUARIO,)):
            _consulta("UPDATE usuarios SET es_admin=1, clave_hash=?, correo=? WHERE nombre=?",
                      (h, ADMIN_CORREO, ADMIN_USUARIO))
        else:
            _consulta("INSERT INTO usuarios (nombre, clave_hash, es_admin, correo) VALUES (?, ?, 1, ?)",
                      (ADMIN_USUARIO, h, ADMIN_CORREO))


def registrar_ejecucion_db(uid, campo, nombre_campo, metodo, ns):
    if uid is None or uid < 0:
        return
    fila = _consulta("SELECT COALESCE(MAX(numero_ejecucion), 0) + 1 AS sig FROM ejecuciones WHERE usuario_id = ?", (uid,))
    sig = fila["sig"] if fila else 1
    _consulta("""INSERT INTO ejecuciones (usuario_id, numero_ejecucion, campo, nombre_campo, metodo, ns)
                 VALUES (?, ?, ?, ?, ?, ?)""",
              (uid, sig, campo, nombre_campo, metodo, ns))


def historial_usuario_db(uid):
    if uid is None or uid < 0:
        return []
    filas = _consulta("""SELECT COALESCE(numero_ejecucion, ROW_NUMBER() OVER (ORDER BY id)) AS n,
                                campo, nombre_campo, metodo, ns, creado
                         FROM ejecuciones WHERE usuario_id = ? ORDER BY n ASC""",
                      (uid,), todos=True)
    return [{"n": f["n"], "campo": f["campo"], "nombre": f["nombre_campo"],
             "metodo": f["metodo"], "ns": f["ns"], "creado": fmt_fecha(f["creado"])}
            for f in filas]


def todas_ejecuciones_db():
    filas = _consulta("""SELECT e.id AS db_id,
                                COALESCE(e.numero_ejecucion, ROW_NUMBER() OVER (PARTITION BY e.usuario_id ORDER BY e.id)) AS id_usuario,
                                e.usuario_id,
                                COALESCE(u.nombre, 'Usuario eliminado') AS usuario,
                                e.campo, e.nombre_campo, e.metodo, e.ns, e.creado
                         FROM ejecuciones e
                         LEFT JOIN usuarios u ON u.id = e.usuario_id
                         ORDER BY e.usuario_id ASC, id_usuario ASC""", todos=True)
    return [dict(db_id=f["db_id"], id=f["id_usuario"], usuario_id=f["usuario_id"], usuario=f["usuario"],
                 campo=f["campo"], nombre=f["nombre_campo"],
                 metodo=f["metodo"], ns=f["ns"], creado=fmt_fecha(f["creado"])) for f in filas]


def _catalogo_metodos_alfa():
    campo_por_metodo = {}
    for num_campo in (1, 2, 3):
        metodos = alg.METODOS.get(num_campo) or []
        nombre_c = NOMBRES_CAMPO.get(num_campo, f"campo_{num_campo}")
        for m in metodos:
            if m not in campo_por_metodo:
                campo_por_metodo[m] = f"Campo {num_campo} · {nombre_c}"
    return [(m, campo_por_metodo[m]) for m in sorted(campo_por_metodo.keys())]


def _construir_catalogo_ordenacion(metodo_actual=None, historial_sesion=None):
    conteo = Counter(h.get("metodo") for h in (historial_sesion or []) if h.get("metodo"))
    grupos = []
    total_metodos = 0
    for c_idx in (1, 2, 3):
        metodos = list(alg.METODOS.get(c_idx) or [])
        total_metodos += len(metodos)
        items = [
            {
                "metodo": m,
                "es_actual": bool(metodo_actual and m == metodo_actual),
                "veces": conteo.get(m, 0),
            }
            for m in metodos
        ]
        grupos.append({
            "campo_num": c_idx,
            "campo_nombre": NOMBRES_CAMPO.get(c_idx, f"campo_{c_idx}"),
            "tipo_dato": TIPOS_CAMPO.get(c_idx, "Dato"),
            "metodos": items,
        })
    return grupos, total_metodos


def _construir_tarjetas_alfa(registros):
    catalogo = _catalogo_metodos_alfa()
    conteo = Counter(r["metodo"] for r in registros if r.get("metodo"))
    for m, _ in catalogo:
        conteo.setdefault(m, 0)
    total = sum(conteo.values())
    max_v = max(conteo.values()) if total > 0 else 0
    tarjetas = []
    for metodo, desc_campo in catalogo:
        cant = conteo[metodo]
        pct = round((cant / total) * 100, 1) if total > 0 else 0.0
        es_alfa = total > 0 and cant == max_v
        tarjetas.append({
            "metodo": metodo,
            "campo_desc": desc_campo,
            "selecciones": cant,
            "pct": pct,
            "es_alfa": es_alfa,
        })
    return tarjetas, total


def _construir_comparativa_campos(bench_campos, historial_sesion):
    ultimo_por_campo = {}
    for h in historial_sesion:
        c_idx = h.get("campo")
        if c_idx in NOMBRES_CAMPO:
            ultimo_por_campo[c_idx] = {
                "metodo": h.get("metodo", "—"),
                "ns": h.get("ns", 0),
                "comp": h.get("comp"),
                "mov": h.get("mov"),
            }
    for c_idx, info in (bench_campos or {}).items():
        if c_idx in NOMBRES_CAMPO:
            ultimo_por_campo[c_idx] = {
                "metodo": info.get("metodo", "—"),
                "ns": info.get("ns", 0),
                "comp": info.get("comp"),
                "mov": info.get("mov"),
            }

    max_ns = max((v["ns"] for v in ultimo_por_campo.values() if (v.get("ns") or 0) > 0), default=0)
    filas = []
    for c_idx in (1, 2, 3):
        campo_nombre = NOMBRES_CAMPO[c_idx]
        tipo_dato = TIPOS_CAMPO[c_idx]
        reg = ultimo_por_campo.get(c_idx)
        if reg and (reg.get("ns") is not None):
            ns_val = int(reg["ns"])
            seg = ns_val / 1_000_000_000
            tiempo_txt = f"{seg:.6f} s" if seg < 0.001 else f"{seg:.3f} s"
            comp_txt = f"{reg['comp']:,}" if isinstance(reg.get("comp"), int) else "—"
            mov_txt = f"{reg['mov']:,}" if isinstance(reg.get("mov"), int) else "—"
            barra_pct = round((ns_val / max_ns) * 100, 1) if max_ns > 0 else 0.0
            etiqueta_grafica = f"{campo_nombre} — {reg['metodo']} ({tiempo_txt})"
            activo = True
        else:
            tiempo_txt = "—"
            comp_txt = "—"
            mov_txt = "—"
            barra_pct = 0.0
            etiqueta_grafica = f"{campo_nombre} — Pendiente de ejecución"
            activo = False

        filas.append({
            "campo": campo_nombre,
            "tipo_dato": tipo_dato,
            "metodo": reg["metodo"] if reg else "—",
            "tiempo_txt": tiempo_txt,
            "comp_txt": comp_txt,
            "mov_txt": mov_txt,
            "barra_pct": barra_pct,
            "etiqueta_grafica": etiqueta_grafica,
            "activo": activo,
        })
    return filas


def construir_simulacion(datos, campo, tam=10):
    """Genera pocos fotogramas clave (10 elementos) con especies marinas para animación fluida."""
    if not datos:
        return []
    col = alg.CAMPOS_CLAVE[campo]
    salto = max(1, len(datos) // tam)
    muestra = [datos[i * salto][col] for i in range(min(tam, len(datos)))]
    n = len(muestra)
    if n == 0:
        return []

    ref = sorted(muestra)
    especies_catalogo = ["pez_amarillo", "tortuga", "medusa", "pez_espada", "pez_azul"]
    items = []
    for idx, val in enumerate(muestra):
        rango_norm = ref.index(val) / max(1, n - 1)
        esp_idx = min(len(especies_catalogo) - 1, int(rango_norm * len(especies_catalogo)))
        items.append({
            "id": idx,
            "val": val,
            "label": str(val),
            "especie": especies_catalogo[esp_idx],
        })

    def fotograma(texto, comp=(), ordenados=0):
        return {
            "items": [dict(it) for it in items],
            "comp": list(comp),
            "ordenados": ordenados,
            "texto": texto,
        }

    pasos = [fotograma("Muestra inicial sin ordenar (10 registros).")]
    for i in range(n - 1):
        min_idx = i
        for j in range(i + 1, n):
            if items[j]["val"] < items[min_idx]["val"]:
                min_idx = j
        if min_idx != i:
            v_a, v_b = items[i]["label"], items[min_idx]["label"]
            items[i], items[min_idx] = items[min_idx], items[i]
            pasos.append(fotograma(
                f"Pasada {i + 1}: se ubica {v_b} antes que {v_a}.",
                comp=(i, min_idx),
                ordenados=i + 1,
            ))
        else:
            pasos.append(fotograma(
                f"Pasada {i + 1}: {items[i]['label']} ya está en su posición.",
                comp=(i,),
                ordenados=i + 1,
            ))

    pasos.append(fotograma("¡Ordenamiento completado!", ordenados=n))
    return pasos


def sortear_busqueda():
    ST["busqueda"] = random.choice(["Lineal", "Binaria"])
    ST["resultado"] = ST["error"] = None


def nueva_ejecucion():
    campo = random.choice([1, 2, 3])
    metodos_campo = list(alg.METODOS.get(campo) or [])
    if not metodos_campo:
        metodos_campo = [m for ms in alg.METODOS.values() for m in ms] or ["Quick Sort"]
    metodo = random.choice(metodos_campo)

    ordenado, ns, comp, mov = alg.ordenar(ST["datos"], campo, metodo)
    nombre = NOMBRES_CAMPO[campo]
    ST["ordenado"] = ordenado
    ST["ultimo"] = dict(campo=campo, metodo=metodo, ns=ns, comp=comp, mov=mov)
    ST["simulacion"] = construir_simulacion(ST["datos"], campo)
    ST["simulacion_metodo"] = metodo
    ST.setdefault("bench_campos", {})[campo] = dict(metodo=metodo, ns=ns, comp=comp, mov=mov)
    ST["msg_orden"] = alg.mensaje_ordenacion(len(ST["datos"]), nombre, metodo, ns, comp, mov)
    alg.guardar_bitacora_ordenacion(g.carpeta, ST["msg_orden"])
    if not (g.carpeta / alg.REGISTROS_ORDENADOS).exists():
        alg.guardar_registros_ordenados(g.carpeta, ordenado, nombre)

    if not g.get("es_invitado"):
        registrar_ejecucion_db(g.uid, campo, nombre, metodo, ns)
    else:
        with SESIONES_LOCK:
            EJECUCIONES_INVITADOS.append(metodo)

    ahora_txt = fmt_fecha(datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S"))
    ST.setdefault("historial_sesion", []).append(
        {"n": len(ST.get("historial_sesion", [])) + 1, "campo": campo, "nombre": nombre,
         "metodo": metodo, "ns": ns, "comp": comp, "mov": mov, "creado": ahora_txt}
    )
    ST["historial"] = list(ST["historial_sesion"])
    ST["orden_activo"] = True
    if ST.get("busqueda") == "Binaria":
        ST["resultado"] = ST["error"] = None


def iniciar():
    ST.clear()
    ST.update(cargado=False, historial=[], historial_sesion=[], bench_campos={},
              historial_busquedas=[], ver_carga=False, ver_no_ordenados=False,
              ver_ordenados=False, orden_vistas=[], cant_muestra=30, modo_muestra="30",
              cant_muestra_busqueda=30, modo_muestra_busqueda="custom",
              resultado=None, error=None, error_carga=None, _mostrar=True,
              orden_activo=False, ver_todos_busqueda=False, busqueda="—",
              meta_archivo=None)


def limpiar_alfa_sesion():
    ST["historial_sesion"] = []
    ST["historial"] = []
    ST["bench_campos"] = {}


def limpiar_ejecuciones_sesion():
    for nombre in (alg.BITACORA_ORDENACION, alg.BITACORA_BUSQUEDA, alg.REGISTROS_ORDENADOS):
        (g.carpeta / nombre).unlink(missing_ok=True)
    limpiar_alfa_sesion()
    ST["historial_busquedas"] = []
    ST["orden_activo"] = False
    ST["ver_no_ordenados"] = False
    ST["ver_ordenados"] = False
    ST["orden_vistas"] = []
    ST.pop("ordenado", None)
    ST.pop("ultimo", None)
    ST.pop("msg_orden", None)
    ST.pop("simulacion", None)
    ST.pop("simulacion_metodo", None)
    ST["resultado"] = ST["error"] = None


def aplicar_datos(datos, ns_carga, meta=None):
    ST.update(datos=datos, ns_carga=ns_carga, cargado=True, orden_activo=False,
              ver_no_ordenados=False, ver_ordenados=False, orden_vistas=[], busqueda="—",
              resultado=None, error=None, error_carga=None, meta_archivo=meta)


def cargar_registros(ruta, cantidad):
    datos, ns_carga = alg.cargar_excel(ruta)
    tam = ruta.stat().st_size if ruta.exists() else 0
    meta = {
        "nombre": ruta.name,
        "tamano": _fmt_bytes(tam),
        "origen": "Dataset del proyecto (local)",
    }
    aplicar_datos(datos[:cantidad], ns_carga, meta=meta)


def _extraer_encabezados_y_filas_xlsx(ruta):
    datos, ns = alg.cargar_excel(ruta)
    encabezados = []
    wb = None
    try:
        wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
        ws = wb.active
        primera = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), None)
        if primera:
            encabezados = [str(c).strip() for c in primera if c is not None]
    except Exception:
        encabezados = []
    finally:
        if wb is not None:
            try:
                wb.close()
            except Exception:
                pass
    return encabezados, datos, ns


def _parsear_texto_plano(raw_bytes, sep):
    texto = raw_bytes.decode("utf-8-sig", errors="replace")
    reader = csv.reader(io.StringIO(texto), delimiter=sep)
    filas_raw = [
        [c.strip() for c in row]
        for row in reader
        if row and any(c.strip() for c in row)
    ]
    if not filas_raw:
        return [], []

    primera = filas_raw[0]
    esperadas_lower = {str(x).strip().lower() for x in alg.COLUMNAS}
    es_encabezado = any(not _es_numero(c) for c in primera) and (
        [c.lower() for c in primera] == [str(x).strip().lower() for x in alg.COLUMNAS]
        or any(c.lower() in esperadas_lower for c in primera)
        or (len(filas_raw) > 1 and all(_es_numero(x) for x in filas_raw[1] if x))
    )

    encabezados = primera if es_encabezado else []
    cuerpo = filas_raw[1:] if es_encabezado else filas_raw

    filas = []
    for row in cuerpo:
        parsed = []
        for cell in row:
            try:
                parsed.append(int(cell))
            except ValueError:
                try:
                    parsed.append(float(cell))
                except ValueError:
                    parsed.append(cell)
        filas.append(parsed)
    return encabezados, filas


def _validar_archivo_cargado(datos, encabezados=None, ext=".xlsx"):
    etiqueta = ext.lstrip(".").upper() if ext else "archivo"
    esperadas = [str(c).strip() for c in alg.COLUMNAS]
    ncols = len(esperadas)

    if encabezados:
        set_actual = {h.strip().lower() for h in encabezados if h and h.strip()}
        faltantes = [col for col in esperadas if col.lower() not in set_actual]
        if faltantes:
            return (
                f"No se pudieron agregar los registros: Al {etiqueta} le faltan estas columnas: "
                + ", ".join(faltantes)
            )

    if not datos:
        return f"No se pudieron agregar los registros: El {etiqueta} está vacío o no contiene registros válidos."

    if len(datos[0]) != ncols:
        return (
            f"No se pudieron agregar los registros: Se esperaban {ncols} columnas "
            f"({', '.join(esperadas)}) y el {etiqueta} tiene {len(datos[0])}."
        )

    if any(len(fila) != ncols for fila in datos):
        return (
            f"No se pudieron agregar los registros: Hay filas con un número de columnas "
            f"distinto al esperado ({ncols} columnas)."
        )

    return None


def _cantidad_pedida():
    c = request.form.get("cantidad", type=int)
    return c if c in CANTIDADES_PERMITIDAS else 30000


def reiniciar_total():
    for nombre in (alg.BITACORA_ORDENACION, alg.BITACORA_BUSQUEDA, alg.REGISTROS_ORDENADOS):
        (g.carpeta / nombre).unlink(missing_ok=True)
    iniciar()


def limpiar_sesiones():
    ahora = time.time()
    with SESIONES_LOCK:
        viejos = [s for s, v in SESIONES.items() if ahora - v["uso"] > VIDA_SESION]
        for s in viejos:
            SESIONES.pop(s, None)
            if s < 0:
                INVITADOS.pop(s, None)
    for s in viejos:
        shutil.rmtree(CARPETA_USUARIOS / str(s), ignore_errors=True)


def _preparar_nombre_invitado(raw_nombre):
    limpio = " ".join((raw_nombre or "").strip().split())
    if not limpio:
        return None
    cuerpo = "".join(c for c in limpio if c.isalpha() or c.isdigit() or c in " ._-")
    if not cuerpo or not cuerpo[0].isalpha():
        return None
    return cuerpo[:MAX_INVITADO].strip() or None


def crear_invitado(nombre=None):
    global _SEQ_INVITADO
    with SESIONES_LOCK:
        _SEQ_INVITADO -= 1
        uid = _SEQ_INVITADO
        nombre_final = _preparar_nombre_invitado(nombre) or "Invitado"
        creado_txt = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")
        inv = {
            "id": uid,
            "nombre": nombre_final,
            "correo": "Modo invitado",
            "creado": creado_txt,
            "es_admin": 0,
            "es_invitado": True,
        }
        INVITADOS[uid] = inv
        return inv


def invitado_por_id(uid):
    if uid is None or uid >= 0:
        return None
    with SESIONES_LOCK:
        return INVITADOS.get(uid)


def invitados_activos():
    with SESIONES_LOCK:
        return [dict(v) for v in INVITADOS.values()]


def invitado_en_uso(nombre):
    with SESIONES_LOCK:
        return any(v["nombre"].casefold() == nombre.casefold() for v in INVITADOS.values())


def usuario_por_nombre(n): return _consulta("SELECT * FROM usuarios WHERE nombre = ?", (n,))
def usuario_por_correo(c): return _consulta("SELECT * FROM usuarios WHERE correo = ?", (c,))
def usuario_por_token(t): return _consulta("SELECT * FROM usuarios WHERE token_recuperacion = ?", (t,))


def usuario_por_id(uid):
    if uid is not None and uid < 0:
        return invitado_por_id(uid)
    return _consulta("SELECT * FROM usuarios WHERE id = ?", (uid,))


def crear_usuario(nombre, clave, correo):
    return _consulta("INSERT INTO usuarios (nombre, clave_hash, correo) VALUES (?, ?, ?)",
                     (nombre, generate_password_hash(clave), correo), insertar=True)


def nombre_en_uso(nombre):
    return (any(f["nombre"].casefold() == nombre.casefold() for f in _consulta("SELECT nombre FROM usuarios", todos=True))
            or invitado_en_uso(nombre))


def correo_en_uso(correo):
    return any(f["correo"] and f["correo"].casefold() == correo.casefold()
               for f in _consulta("SELECT correo FROM usuarios", todos=True))


def clave_en_uso(clave, excepto_uid=None):
    return any(f["id"] != excepto_uid and check_password_hash(f["clave_hash"], clave)
               for f in _consulta("SELECT id, clave_hash FROM usuarios WHERE es_admin = 0", todos=True))


def cuentas_no_admin():
    return _consulta("SELECT id, nombre, creado, correo FROM usuarios WHERE es_admin = 0 ORDER BY id", todos=True)


def cambiar_clave(uid, clave):
    _consulta("UPDATE usuarios SET clave_hash=?, token_recuperacion=NULL, token_expira=NULL WHERE id=?",
              (generate_password_hash(clave), uid))


def olvidar_sesion(uid):
    with SESIONES_LOCK:
        SESIONES.pop(uid, None)
        if uid is not None and uid < 0:
            INVITADOS.pop(uid, None)
    shutil.rmtree(CARPETA_USUARIOS / str(uid), ignore_errors=True)


def borrar_cuenta(uid):
    if uid is not None and uid < 0:
        olvidar_sesion(uid)
        return
    _consulta("DELETE FROM ejecuciones WHERE usuario_id = ?", (uid,))
    _consulta("DELETE FROM usuarios WHERE id = ? AND es_admin = 0", (uid,))
    olvidar_sesion(uid)


def resumen_cuenta(uid, es_invitado=False):
    with SESIONES_LOCK:
        en_linea = uid in SESIONES
        s_obj = SESIONES.get(uid)
    if es_invitado:
        hist_ram = []
        if s_obj:
            with s_obj["lock"]:
                hist_ram = list(s_obj["st"].get("historial_sesion", []))
        c = Counter(h["metodo"] for h in hist_ram)
        alfa = "%s (%d)" % max(c.items(), key=lambda x: x[1]) if c else "—"
        return dict(en_linea=en_linea, ejecuciones=len(hist_ram), alfa=alfa)

    filas = _consulta("SELECT metodo FROM ejecuciones WHERE usuario_id = ?", (uid,), todos=True)
    c = Counter(f["metodo"] for f in filas)
    alfa = "%s (%d)" % max(c.items(), key=lambda x: x[1]) if c else "—"
    return dict(en_linea=en_linea, ejecuciones=sum(c.values()), alfa=alfa)


def archivos_generados():
    nombres = (alg.BITACORA_ORDENACION, alg.BITACORA_BUSQUEDA, alg.REGISTROS_ORDENADOS)
    return [p for n in nombres for p in CARPETA_USUARIOS.glob(f"*/{n}")]


init_db()


def bloqueado(nombre):
    ahora = time.time()
    INTENTOS[nombre.lower()] = [t for t in INTENTOS.get(nombre.lower(), []) if ahora - t < 300]
    return len(INTENTOS[nombre.lower()]) >= 5


def registrar_fallo(nombre):
    INTENTOS.setdefault(nombre.lower(), []).append(time.time())


@app.before_request
def preparar_sesion():
    limpiar_sesiones()
    if request.endpoint in (None, "static", "login", "invitado", "registro", "recuperar", "resetear"):
        return None
    uid = session.get("uid")
    usuario = usuario_por_id(uid) if uid is not None else None
    if usuario is None:
        session.clear()
        return redirect(url_for("login"))

    es_inv = bool(usuario.get("es_invitado")) if isinstance(usuario, dict) else False
    g.uid, g.usuario, g.es_admin, g.es_invitado = usuario["id"], usuario["nombre"], bool(usuario["es_admin"]), es_inv
    g.carpeta = CARPETA_USUARIOS / str(g.uid)

    if request.endpoint and request.endpoint.startswith("admin"):
        if not g.es_admin:
            abort(403)
        return None

    with SESIONES_LOCK:
        s = SESIONES.get(g.uid)
        if s is None:
            s = {"st": {}, "lock": threading.RLock(), "uso": 0}
            SESIONES[g.uid] = s
        s["uso"] = time.time()
    g.st, g.lock = s["st"], s["lock"]
    with g.lock:
        if not g.st:
            shutil.rmtree(g.carpeta, ignore_errors=True)
            g.carpeta.mkdir(parents=True, exist_ok=True)
            iniciar()
    return None


@app.after_request
def marcar_post(resp):
    resp.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    if request.method == "POST" and g.get("st") is not None:
        with g.lock:
            g.st["_mostrar"] = True
    return resp


CSS_BASE = """
<link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap" rel="stylesheet">
<style>
 :root,[data-tema="streamlit"]{
  color-scheme:dark; --fondo:#0b0f19; --texto:#e2e8f0; --panel:#111827; --panel-suave:#111827;
  --borde:#1f293d; --fila:#162032; --th:#1a2740; --acento:#38bdf8; --acento-2:#0284c7;
  --acento-glow:rgba(56,189,248,.25); --titulo:#f8fafc; --btn-bg:#1e293b; --btn-tx:#f8fafc; --btn-bd:#334155;
  --rojo:#f43f5e; --ok-bg:rgba(16,185,129,.12); --ok-tx:#34d399; --ok-bd:#059669;
  --info-bg:rgba(56,189,248,.1); --info-tx:#38bdf8; --info-bd:#0284c7;
  --warn-bg:rgba(245,158,11,.12); --warn-tx:#fcd34d; --warn-bd:#d97706;
  --err-bg:rgba(69,26,26,.78); --err-tx:#f8fafc; --err-bd:rgba(248,113,113,.24);
  --svg-laptop:#0f172a; --svg-screen:#162032; --svg-circulo:rgba(56,189,248,.10);
 }
 [data-tema="blanco"]{
  color-scheme:light; --fondo:#f1f5f9; --texto:#334155; --panel:#ffffff; --panel-suave:#ffffff;
  --borde:#cbd5e1; --fila:#f8fafc; --th:#e2e8f0; --acento:#0284c7; --acento-2:#0369a1;
  --acento-glow:rgba(2,132,199,.2); --titulo:#0f172a; --btn-bg:#0284c7; --btn-tx:#ffffff; --btn-bd:transparent;
  --rojo:#e11d48; --ok-bg:#ecfdf5; --ok-tx:#065f46; --ok-bd:#10b981;
  --info-bg:#e0f2fe; --info-tx:#0369a1; --info-bd:#0284c7;
  --warn-bg:#fffbeb; --warn-tx:#92400e; --warn-bd:#f59e0b;
  --err-bg:#fef2f2; --err-tx:#7f1d1d; --err-bd:#fecaca;
  --svg-laptop:#0f172a; --svg-screen:#f8fafc; --svg-circulo:rgba(2,132,199,.12);
 }
 [data-tema="azul"]{
  color-scheme:light; --fondo:#d8edfe; --texto:#0f172a; --panel:#edf6ff; --panel-suave:#edf6ff;
  --borde:#bae6fd; --fila:#e2f0ff; --th:#bae6fd; --acento:#0066cc; --acento-2:#004c99;
  --acento-glow:rgba(0,102,204,.2); --titulo:#0c4a6e; --btn-bg:#0066cc; --btn-tx:#ffffff; --btn-bd:transparent;
  --rojo:#e11d48; --ok-bg:#ecfdf5; --ok-tx:#065f46; --ok-bd:#10b981;
  --info-bg:#e0f2fe; --info-tx:#0369a1; --info-bd:#0284c7;
  --warn-bg:#fef3c7; --warn-tx:#78350f; --warn-bd:#d97706;
  --err-bg:#fef2f2; --err-tx:#7f1d1d; --err-bd:#fecaca;
  --svg-laptop:#0c4a6e; --svg-screen:#ffffff; --svg-circulo:rgba(0,102,204,.12);
 }
 *{box-sizing:border-box}
 body{font-family:"Plus Jakarta Sans",system-ui,sans-serif;margin:0;background:var(--fondo);color:var(--texto);line-height:1.48;overflow-x:hidden}
 .topbar{position:fixed;top:0;left:0;right:0;height:82px;background:var(--panel);color:var(--titulo);display:flex;align-items:center;justify-content:space-between;padding:0 22px;z-index:1000;border-bottom:1px solid var(--borde);box-shadow:0 6px 24px rgba(0,0,0,.16)}
 .topbar-izq,.topbar-der{display:flex;align-items:center;gap:14px}
 .logo-box{width:46px;height:46px;border-radius:13px;background:var(--fila);border:1px solid var(--borde);display:flex;align-items:center;justify-content:center;color:var(--acento);box-shadow:0 0 16px var(--acento-glow)}
 .topbar-sep{width:1px;height:42px;background:var(--borde)}
 .topbar-centro{flex:1;display:flex;flex-direction:column;align-items:center;text-align:center;padding:0 14px;min-width:0}
 .topbar-titulo{font-size:1.3rem;font-weight:800;letter-spacing:-.02em;color:var(--titulo);margin:0 0 4px;line-height:1.15;white-space:nowrap}
 .topbar-pildora{background:var(--fila);color:var(--acento);border:1px solid var(--borde);font-weight:800;font-size:.73rem;letter-spacing:.03em;padding:4px 20px;border-radius:999px;box-shadow:0 0 12px var(--acento-glow);max-width:100%;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}

 .perfil-wrap{position:relative}
 .perfil-trigger{background:linear-gradient(135deg,var(--acento-2),#1d4ed8);color:#ffffff;border:1px solid rgba(255,255,255,.22);border-radius:13px;padding:7px 14px 7px 9px;display:flex;align-items:center;gap:10px;cursor:pointer;font-family:inherit;font-size:.86rem;font-weight:800;letter-spacing:.02em;box-shadow:0 4px 14px var(--acento-glow);transition:all .2s}
 .perfil-trigger:hover{transform:translateY(-1px);filter:brightness(1.07)}
 .perfil-avatar{width:34px;height:34px;border-radius:50%;border:2px solid #ffffff;background:rgba(255,255,255,.14);display:flex;align-items:center;justify-content:center;color:#ffffff;position:relative;flex-shrink:0}
 .punto-online{position:absolute;bottom:-1px;right:-1px;width:10px;height:10px;background:#10b981;border:2px solid #0f172a;border-radius:50%}
 .perfil-flecha{font-size:.72rem;opacity:.9;transition:transform .2s}
 .perfil-wrap.abierto .perfil-flecha{transform:rotate(180deg)}
 .perfil-dropdown{display:none;position:absolute;top:calc(100% + 8px);right:0;min-width:225px;background:#ffffff;color:#0f172a;border:1px solid #cbd5e1;border-radius:14px;padding:6px;box-shadow:0 16px 36px rgba(0,0,0,.28);z-index:1200}
 .perfil-wrap.abierto .perfil-dropdown{display:block;animation:aparecerMenu .16s ease}
 @keyframes aparecerMenu{from{opacity:0;transform:translateY(-6px)}to{opacity:1;transform:translateY(0)}}
 .drop-item{width:100%;background:transparent;color:#0f172a;border:none;border-radius:10px;padding:10px 12px;display:flex;align-items:center;gap:11px;font-family:inherit;font-size:.92rem;font-weight:600;text-align:left;text-decoration:none;cursor:pointer;box-shadow:none;transition:background .15s}
 .drop-item:hover{background:#eff6ff;color:#0284c7;transform:none;filter:none}
 .drop-item svg{width:19px;height:19px;flex-shrink:0;color:#0f172a}
 .drop-item:hover svg{color:#0284c7}
 .drop-sep{height:1px;background:#e2e8f0;margin:5px 6px}
 .drop-item.salir{color:#e11d48}
 .drop-item.salir svg{color:#e11d48}
 .drop-item.salir:hover{background:#fff1f2;color:#be123c}

 .modal-overlay{display:none;position:fixed;inset:0;background:rgba(2,6,23,.68);backdrop-filter:blur(4px);z-index:1500;align-items:center;justify-content:center;padding:18px}
 .modal-overlay.visible{display:flex}
 .modal-card{background:var(--panel);color:var(--texto);border:1px solid var(--borde);border-radius:20px;width:100%;max-width:460px;padding:24px 26px;box-shadow:0 24px 48px rgba(0,0,0,.35)}
 .modal-head{display:flex;align-items:center;justify-content:space-between;border-bottom:1px solid var(--borde);padding-bottom:12px;margin-bottom:16px}
 .modal-head h3{margin:0;font-size:1.18rem;color:var(--titulo);display:flex;align-items:center;gap:8px}
 .modal-close{background:var(--fila);color:var(--texto);border:1px solid var(--borde);width:32px;height:32px;padding:0;border-radius:9px;justify-content:center;font-size:1rem}
 .tema-opciones{display:grid;grid-template-columns:repeat(3,1fr);gap:10px;margin-top:10px}
 .tema-btn{background:var(--fila);color:var(--texto);border:1.5px solid var(--borde);border-radius:12px;padding:12px 10px;justify-content:center;font-size:.86rem;font-weight:700}
 .tema-btn.activo-tema{border-color:var(--acento);color:var(--acento);box-shadow:0 0 12px var(--acento-glow)}

 .sidebar{position:fixed;top:82px;left:0;bottom:0;width:230px;background:var(--panel);border-right:1px solid var(--borde);padding:16px 14px 20px;display:flex;flex-direction:column;gap:9px;z-index:900;overflow-y:auto}
 .sidebar-label{font-size:.69rem;font-weight:800;letter-spacing:.08em;text-transform:uppercase;opacity:.55;padding:0 8px 2px}
 .nav-btn{width:100%;background:var(--fila);color:var(--texto);border:1px solid var(--borde);border-radius:14px;padding:10px 14px;display:flex;align-items:center;gap:12px;text-align:left;text-decoration:none;font-family:inherit;font-size:.87rem;font-weight:600;line-height:1.25;cursor:pointer;box-shadow:none;transition:all .2s}
 .nav-btn:hover{border-color:var(--acento);color:var(--titulo);transform:translateX(3px)}
 .nav-btn.activo{background:linear-gradient(135deg,var(--acento-2),var(--acento));border-color:var(--acento);color:#fff;font-weight:700;box-shadow:0 6px 18px var(--acento-glow)}
 [data-tema="streamlit"] .nav-btn.activo{color:#06101f}
 .nav-btn svg{width:21px;height:21px;flex-shrink:0;stroke:currentColor}

 .app-shell{margin-top:82px;margin-left:230px;min-height:calc(100vh - 82px);display:flex;flex-direction:column;position:relative;background:var(--panel-suave)}
 main{position:relative;z-index:1;flex:1;width:100%;max-width:none;margin:0;padding:8px 10px 10px}
 .seccion-panel{display:none}.seccion-panel.activa{display:block}
 .intro-card,.tarjeta-seccion{background:var(--panel-suave);border:1px solid var(--borde);border-radius:8px;padding:12px 16px;box-shadow:none}
 .intro-grid{display:grid;grid-template-columns:1.22fr .78fr;gap:18px;align-items:start}
 .intro-titulo{font-size:1.75rem;font-weight:800;color:var(--titulo);letter-spacing:-.03em;margin:0 0 6px;line-height:1.15}
 .intro-desc{font-size:.93rem;opacity:.92;margin:0 0 12px}
 .info-box{background:var(--fila);border:1px solid var(--borde);border-radius:10px;overflow:hidden}
 .info-box-head{background:var(--th);border-bottom:1px solid var(--borde);padding:9px 14px;display:flex;align-items:center;gap:9px;font-weight:800;font-size:.94rem;color:var(--titulo)}
 .info-box-body{padding:11px 14px}
 .check-list{list-style:none;margin:0;padding:0;display:flex;flex-direction:column;gap:7px}
 .check-list li{display:flex;align-items:flex-start;gap:9px;font-size:.89rem;line-height:1.38}
 .check-icon{width:19px;height:19px;border-radius:50%;background:var(--acento);color:#fff;display:inline-flex;align-items:center;justify-content:center;flex-shrink:0;margin-top:1px;font-size:.68rem;font-weight:800}
 [data-tema="streamlit"] .check-icon{color:#06101f}
 .intro-visual-col{display:flex;flex-direction:column;align-items:center;gap:10px}
 .resumen-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:8px;width:100%;margin-top:10px}
 .mini-card{background:var(--fila);border:1px solid var(--borde);border-radius:9px;padding:8px 11px}
 .mini-card small{display:block;text-transform:uppercase;font-size:.65rem;font-weight:700;opacity:.68;margin-bottom:2px}
 .mini-card strong{font-size:.88rem;color:var(--titulo)}
 h2{margin-top:0;font-size:1.25rem;font-weight:700;border-bottom:1px solid var(--borde);padding-bottom:8px;margin-bottom:10px;color:var(--titulo)}
 .ok,.info,.warn{padding:9px 13px;margin:8px 0;border-radius:9px;font-size:.88rem;border-left:3px solid;display:flex;align-items:center;gap:9px}
 .ok{background:var(--ok-bg);color:var(--ok-tx);border-color:var(--ok-bd)}
 .info{background:var(--info-bg);color:var(--info-tx);border-color:var(--info-bd)}
 .warn{background:var(--warn-bg);color:var(--warn-tx);border-color:var(--warn-bd)}

 .metodo-sorteado-card{
  background:linear-gradient(135deg,rgba(56,189,248,.11),rgba(16,185,129,.07));
  border:1px solid var(--acento);
  border-radius:10px;
  padding:11px 14px;
  margin:8px 0;
 }
 .metodo-sorteado-top{
  display:flex;
  flex-wrap:wrap;
  align-items:center;
  justify-content:space-between;
  gap:8px;
 }
 .metodo-sorteado-label{
  font-size:.68rem;
  font-weight:800;
  text-transform:uppercase;
  letter-spacing:.06em;
  color:var(--acento);
 }
 .metodo-sorteado-nombre{
  font-size:1.18rem;
  font-weight:800;
  color:var(--titulo);
  line-height:1.15;
 }
 .metodo-badge-tocado{
  background:linear-gradient(135deg,#059669,#10b981);
  color:#ffffff;
  font-size:.72rem;
  font-weight:800;
  padding:4px 10px;
  border-radius:999px;
  letter-spacing:.02em;
 }
 .metricas-compactas{
  display:grid;
  grid-template-columns:repeat(4,minmax(0,1fr));
  gap:8px;
  margin-top:8px;
 }
 @media (max-width:900px){.metricas-compactas{grid-template-columns:repeat(2,minmax(0,1fr))}}

 .catalogo-metodos-grid{
  display:grid;
  grid-template-columns:repeat(3,minmax(0,1fr));
  gap:8px;
  margin-top:6px;
 }
 @media (max-width:1050px){.catalogo-metodos-grid{grid-template-columns:1fr}}
 .campo-metodos-box{
  background:var(--fila);
  border:1px solid var(--borde);
  border-radius:9px;
  padding:9px 11px;
 }
 .campo-metodos-head{
  display:flex;
  align-items:center;
  justify-content:space-between;
  gap:6px;
  border-bottom:1px solid var(--borde);
  padding-bottom:5px;
  margin-bottom:6px;
  font-size:.83rem;
 }
 .campo-metodos-head strong{color:var(--titulo)}
 .campo-metodos-head span{font-size:.7rem;font-weight:700;color:var(--acento)}
 .lista-pildoras-metodos{
  display:flex;
  flex-direction:column;
  gap:4px;
 }
 .metodo-item-pill{
  display:flex;
  align-items:center;
  justify-content:space-between;
  gap:6px;
  padding:4px 8px;
  border-radius:7px;
  background:var(--panel);
  border:1px solid var(--borde);
  font-size:.81rem;
 }
 .metodo-item-pill.actual{
  border-color:#10b981;
  background:rgba(16,185,129,.14);
 }
 .metodo-item-tag{
  font-size:.65rem;
  font-weight:800;
  padding:1px 6px;
  border-radius:999px;
  background:#10b981;
  color:#052e16;
  white-space:nowrap;
 }
 .metodo-item-conteo{
  font-size:.72rem;
  font-weight:700;
  opacity:.78;
  white-space:nowrap;
 }

 .carga-exito-banner{
  background:linear-gradient(135deg,rgba(16,185,129,.15),rgba(56,189,248,.1));
  border:1px solid var(--ok-bd);
  border-left:4px solid var(--ok-bd);
  border-radius:10px;
  padding:14px 16px;
  margin:10px 0 12px;
  animation:aparecerMenu .2s ease;
 }
 .carga-exito-top{
  display:flex;
  flex-wrap:wrap;
  align-items:center;
  justify-content:space-between;
  gap:10px;
  margin-bottom:8px;
 }
 .carga-exito-titulo{
  display:flex;
  align-items:center;
  gap:10px;
  color:var(--titulo);
  font-size:1.02rem;
  font-weight:800;
 }
 .carga-exito-icono{
  width:32px;
  height:32px;
  border-radius:9px;
  background:var(--ok-bd);
  color:#ffffff;
  display:inline-flex;
  align-items:center;
  justify-content:center;
  font-size:1rem;
  font-weight:800;
  flex-shrink:0;
 }
 .carga-exito-badge{
  padding:4px 10px;
  border-radius:999px;
  font-size:.74rem;
  font-weight:800;
  letter-spacing:.03em;
  background:var(--ok-bg);
  color:var(--ok-tx);
  border:1px solid var(--ok-bd);
 }
 .carga-exito-sub{
  margin:2px 0 0;
  font-size:.86rem;
  color:var(--texto);
  opacity:.9;
 }

 .err{
  background:var(--err-bg);
  color:var(--err-tx);
  border:1px solid var(--err-bd);
  border-radius:10px;
  padding:14px 18px;
  margin:10px 0;
  font-size:.94rem;
  font-weight:500;
  line-height:1.55;
  display:block;
  animation:aparecerMenu .18s ease;
 }
 .err-opcion2{
  position:relative;
  padding-right:44px;
  margin-top:10px;
  margin-bottom:0;
 }
 .err-cerrar{
  position:absolute;
  top:9px;
  right:9px;
  width:26px;
  height:26px;
  padding:0;
  border-radius:7px;
  background:rgba(255,255,255,.12);
  color:#ffffff;
  border:1px solid rgba(255,255,255,.22);
  display:inline-flex;
  align-items:center;
  justify-content:center;
  font-size:.86rem;
  font-weight:800;
  line-height:1;
  cursor:pointer;
 }
 .err-cerrar:hover{
  background:rgba(248,113,113,.35);
  border-color:rgba(248,113,113,.65);
  transform:none;
 }
 button,.btn{background:var(--btn-bg);color:var(--btn-tx);border:1px solid var(--btn-bd);padding:8px 15px;border-radius:9px;cursor:pointer;font-size:.88rem;font-weight:600;font-family:inherit;text-decoration:none;display:inline-flex;align-items:center;gap:7px;transition:all .2s}
 button:hover,.btn:hover{transform:translateY(-1px);filter:brightness(1.08);border-color:var(--acento)}
 button.rojo{background:var(--rojo);color:#fff;border-color:var(--rojo)}
 button.sm,.btn.sm{padding:6px 10px;font-size:.8rem;border-radius:8px}
 button.aplicar-btn{background:linear-gradient(135deg,var(--acento-2),var(--acento));color:#fff;border:none;padding:6px 12px;font-size:.8rem;font-weight:700;border-radius:8px}
 [data-tema="streamlit"] button.aplicar-btn{color:#06101f}
 input[type=text],input[type=number],input[type=password],input[type=email],input[type=file],select{padding:9px 12px;border:1px solid var(--borde);border-radius:9px;min-width:180px;background:var(--panel);color:var(--texto);font-family:inherit;font-size:.88rem;outline:none}
 input.num-custom{min-width:105px;width:115px;padding:6px 9px;font-size:.84rem;border-radius:8px}
 input[type=file]{min-width:0;max-width:100%;padding:7px 10px}
 input.sm{min-width:135px;padding:6px 9px;font-size:.82rem;border-radius:8px}
 .wrap{overflow-x:auto;max-height:560px;overflow-y:auto;background:var(--panel);border:1px solid var(--borde);border-radius:10px;margin:10px 0}
 .tabla-wrap-rel{position:relative}
 .tabla-toolbar{
  position:sticky;
  top:40px;
  right:10px;
  float:right;
  z-index:5;
  display:inline-flex;
  align-items:center;
  gap:4px;
  padding:4px 6px;
  margin:8px 10px 4px 8px;
  border-radius:12px;
  background:rgba(15,23,42,.92);
  border:1px solid var(--borde);
  box-shadow:0 8px 20px rgba(0,0,0,.35);
 }
 [data-tema="blanco"] .tabla-toolbar{background:rgba(248,250,252,.96)}
 [data-tema="azul"] .tabla-toolbar{background:rgba(240,249,255,.96)}
 .tabla-tool-btn{
  width:32px;
  height:32px;
  padding:0;
  border-radius:9px;
  background:transparent;
  color:var(--texto);
  border:1px solid transparent;
  display:inline-flex;
  align-items:center;
  justify-content:center;
  cursor:pointer;
  transition:all .16s ease;
  box-shadow:none;
 }
 .tabla-tool-btn:hover{
  background:var(--fila);
  color:var(--acento);
  border-color:var(--borde);
  transform:none;
  filter:none;
 }
 .tabla-tool-btn.activo{
  background:var(--acento);
  color:#06101f;
  border-color:var(--acento);
 }
 .tabla-tool-btn svg{
  width:16px;
  height:16px;
  stroke:currentColor;
  fill:none;
  stroke-width:2;
  stroke-linecap:round;
  stroke-linejoin:round;
 }
 .bloque.tabla-fullscreen,
 .wrap.tabla-fullscreen{
  position:fixed;
  inset:14px;
  z-index:2000;
  margin:0;
  max-height:none !important;
  height:calc(100vh - 28px);
  overflow:auto;
  background:var(--panel);
  border:2px solid var(--acento);
  box-shadow:0 24px 60px rgba(0,0,0,.65);
 }
 table{border-collapse:collapse;font-size:.88rem;width:100%}
 th,td{padding:10px 12px;border-bottom:1px solid var(--borde);white-space:nowrap;text-align:left}
 th{background:var(--th);position:sticky;top:0;cursor:pointer;font-weight:700;color:var(--titulo);text-transform:uppercase;font-size:.75rem;z-index:2}
 tr:hover td{background:var(--fila)}
 .tabla-resize-bar{display:flex;align-items:center;justify-content:space-between;gap:10px;margin:-4px 0 6px;padding:4px 6px;background:var(--fila);border:1px solid var(--borde);border-top:none;border-radius:0 0 10px 10px}
 .tabla-resize-btns{display:flex;gap:6px;flex-wrap:wrap}
 .tabla-resize-btn{padding:4px 10px;font-size:.74rem;font-weight:700;border-radius:7px;background:var(--panel);color:var(--texto);border:1px solid var(--borde);box-shadow:none}
 .tabla-resize-btn:hover{color:var(--acento);border-color:var(--acento);transform:none}
 .tabla-resize-grip{width:34px;height:26px;display:flex;align-items:center;justify-content:center;cursor:ns-resize;border-radius:7px;color:var(--acento);touch-action:none;transition:background .15s}
 .tabla-resize-grip:hover{background:var(--panel)}
 .tabla-resize-grip svg{width:18px;height:18px;fill:none;stroke:currentColor;stroke-width:2;stroke-linecap:round}
 .bloque .wrap + .tabla-resize-bar{margin-top:0}
 .menu-columnas{position:fixed;z-index:3000;width:268px;max-height:62vh;overflow-y:auto;background:var(--panel);color:var(--texto);border:1px solid var(--acento);border-radius:12px;padding:6px;box-shadow:0 18px 44px rgba(0,0,0,.45),0 0 18px var(--acento-glow);animation:aparecerMenu .14s ease;font-family:"Plus Jakarta Sans",system-ui,sans-serif}
 .menu-columnas::before{content:"";position:absolute;top:-6px;left:var(--flecha-x,16px);width:10px;height:10px;background:var(--panel);border-left:1px solid var(--acento);border-top:1px solid var(--acento);transform:rotate(45deg)}
 .menu-col-titulo{font-size:.68rem;font-weight:800;letter-spacing:.08em;text-transform:uppercase;color:var(--acento);padding:6px 10px 4px}
 .menu-col-item{display:flex;align-items:center;gap:11px;padding:8px 10px;border-radius:8px;font-size:.88rem;font-weight:600;color:var(--texto);cursor:pointer;white-space:nowrap;transition:background .15s}
 .menu-col-item:hover{background:var(--fila);color:var(--titulo)}
 .menu-col-item input{width:17px;height:17px;margin:0;accent-color:var(--acento);cursor:pointer;flex-shrink:0}
 .menu-col-item span{overflow:hidden;text-overflow:ellipsis}
 .menu-col-todos{font-weight:800;color:var(--titulo);background:var(--fila);border:1px solid var(--borde)}
 .menu-col-sep{height:1px;background:var(--borde);margin:6px 4px}
 .badge-inv{display:inline-block;margin-top:3px;padding:2px 8px;border-radius:999px;font-size:.72rem;font-weight:700;background:var(--info-bg);color:var(--info-tx);border:1px solid var(--info-bd)}

 .progreso-wrap{width:100%;height:8px;background:var(--fila);border:1px solid var(--borde);border-radius:999px;overflow:hidden;margin:8px 0 2px}
 .progreso-bar{height:100%;width:0;background:linear-gradient(90deg,var(--acento-2),var(--acento));transition:width .55s ease}
 .pos-track{width:100%;height:24px;background:var(--fila);border:1px solid var(--borde);border-radius:999px;position:relative;overflow:hidden;margin:8px 0}
 .pos-marker{position:absolute;top:0;bottom:0;width:16px;background:linear-gradient(135deg,#10b981,#34d399);border:2px solid #fff;border-radius:999px;transform:translateX(-50%);box-shadow:0 0 12px rgba(16,185,129,.65)}

 .rep-tabs{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:10px;margin:10px 0 12px}
 @media (max-width:820px){.rep-tabs{grid-template-columns:1fr}}
 .rep-tab-btn{justify-content:center;background:var(--fila);color:var(--titulo);border:1px solid var(--borde);border-radius:9px;padding:10px 14px;font-size:.9rem;font-weight:700}
 .rep-tab-btn.activa{background:linear-gradient(135deg,#0c4a6e,#0369a1);color:#ffffff;border-color:var(--acento);box-shadow:0 6px 16px var(--acento-glow)}
 [data-tema="streamlit"] .rep-tab-btn.activa{background:linear-gradient(135deg,var(--acento-2),var(--acento));color:#06101f}
 .rep-subpanel{display:none}.rep-subpanel.activa{display:block}
 .comp-banner{background:linear-gradient(135deg,#0c4a6e,#075985);color:#ffffff;text-align:center;font-weight:800;font-size:1rem;padding:9px 14px;border-radius:8px 8px 0 0;border:1px solid rgba(255,255,255,.14)}
 .comp-table-wrap{margin:0 0 14px;border-radius:0 0 8px 8px;border-top:none}
 .comp-table th,.comp-table td{text-align:center}
 .comp-graf-box{background:var(--panel);border:1px solid var(--borde);border-radius:8px;overflow:hidden;margin-bottom:14px}
 .comp-graf-body{padding:12px 14px;display:flex;flex-direction:column;gap:8px}
 .comp-bar-row{width:100%;height:32px;background:var(--fila);border:1px solid var(--borde);border-radius:6px;overflow:hidden;position:relative;display:flex;align-items:center}
 .comp-bar-fill{height:100%;background:linear-gradient(90deg,#0c4a6e,#0284c7);color:#ffffff;font-weight:700;font-size:.86rem;display:inline-flex;align-items:center;padding:0 12px;white-space:nowrap;min-width:fit-content;transition:width .3s ease}
 [data-tema="streamlit"] .comp-bar-fill{background:linear-gradient(90deg,#0369a1,#38bdf8);color:#06101f}
 .comp-bar-empty{padding:0 12px;font-size:.85rem;opacity:.72;white-space:nowrap}

 .alfa-head-bar{display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;gap:10px;margin-bottom:10px}
 .alfa-grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:12px;margin-top:8px}
 @media (max-width:960px){.alfa-grid{grid-template-columns:1fr}}
 .alfa-col{background:var(--fila);border:1px solid var(--borde);border-radius:10px;padding:12px 14px}
 .alfa-col-title{text-align:center;font-size:1rem;font-weight:800;color:var(--titulo);margin:0 0 12px}
 .alfa-item{margin-bottom:12px}
 .alfa-item:last-child{margin-bottom:0}
 .alfa-item-top{display:flex;justify-content:space-between;align-items:baseline;gap:10px;margin-bottom:2px}
 .alfa-metodo{font-weight:700;font-size:.94rem;color:var(--titulo)}
 .alfa-sel{font-weight:700;font-size:.86rem;color:var(--texto);opacity:.9;white-space:nowrap}
 .alfa-campo{font-size:.8rem;opacity:.68;margin-bottom:4px}
 .alfa-track{width:100%;height:26px;border-radius:6px;background:var(--panel);border:1px solid var(--borde);overflow:hidden;position:relative}
 .alfa-fill{height:100%;border-radius:5px;background:linear-gradient(90deg,#2563eb,#3b82f6);color:#ffffff;font-weight:800;font-size:.82rem;display:inline-flex;align-items:center;padding-left:10px;min-width:64px;transition:width .3s ease}
 .alfa-fill.es-alfa{background:linear-gradient(90deg,#10b981,#22c55e);color:#052e16}
 .alfa-fill.cero{background:transparent;color:var(--texto);opacity:.78;min-width:auto}

 .pie-pagina{width:100%;min-height:46px;display:flex;align-items:center;justify-content:center;padding:8px 14px;background:var(--panel);border-top:1px solid var(--borde);font-size:.82rem;opacity:.9;text-align:center}
 .pie-pagina p{margin:0}
 form{display:inline}
 .bloque{margin:9px 0;padding:11px 13px;border:1px solid var(--borde);border-radius:9px;background:var(--panel)}
 .bloque .wrap{border:1px solid var(--borde);border-radius:8px;margin:0;max-height:620px;overflow-y:auto;overflow-x:auto}
 .bloque .wrap.wrap-10-campos{max-height:460px}
 .bloque-t{display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;gap:8px;margin-bottom:6px}
 .chip{background:var(--fila);border:1px solid var(--borde);padding:3px 11px;border-radius:999px;font-weight:700;font-size:.8rem;color:var(--acento)}
 .rango{opacity:.78;font-size:.82rem}
 .separador{text-align:center;letter-spacing:.8em;opacity:.35;font-size:1.1rem;margin:8px 0}
 .filtro-input{width:100%;margin-bottom:8px;padding:8px 12px;border:1px solid var(--borde);border-radius:9px;background:var(--panel);color:var(--texto);font-size:.9rem}
 code{background:var(--fila);padding:2px 6px;border-radius:5px;font-family:monospace;color:var(--acento);font-weight:600}

 .menu-movil-btn{display:inline-flex;width:40px;height:40px;padding:0;font-size:1.2rem;border-radius:11px;justify-content:center;align-items:center;flex-shrink:0;margin-right:10px}
 .sidebar{transition:transform .25s ease}
 .app-shell{transition:margin-left .25s ease}
 body.sidebar-oculta .sidebar{transform:translateX(-105%)}
 body.sidebar-oculta .app-shell{margin-left:0}

 @media (min-width: 761px){
  body.sidebar-oculta.sidebar-peek .sidebar{transform:translateX(0);box-shadow:0 0 30px rgba(0,0,0,.5)}
 }

 @media (max-width: 760px) {
  .menu-movil-btn{width:42px;height:42px;font-size:1.3rem}
  .topbar{position:fixed;height:64px;padding:0 10px;gap:8px}
  .topbar-izq .topbar-sep,.topbar-der .topbar-sep,.topbar-pildora{display:none}
  .logo-box{width:38px;height:38px;border-radius:10px}
  .topbar-titulo{font-size:.95rem;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;margin:0}
  .topbar-centro{padding:0 6px;min-width:0}
  .perfil-trigger{padding:4px 6px;font-size:.75rem;gap:4px}
  .perfil-trigger > span:nth-child(2){display:none}
  .perfil-avatar{width:30px;height:30px}
  .perfil-dropdown{right:-4px;min-width:200px}

  .sidebar{position:fixed;top:64px;left:0;bottom:0;width:250px;transform:translateX(-105%);
           transition:transform .25s ease;z-index:1100;box-shadow:0 0 30px rgba(0,0,0,.5)}
  body.menu-abierto .sidebar{transform:translateX(0)}
  body.menu-abierto::after{content:"";position:fixed;inset:64px 0 0 0;background:rgba(2,6,23,.55);z-index:1050}

  .app-shell{margin:64px 0 0 0;min-height:calc(100vh - 64px)}
  main{padding:8px 6px 14px}
  .tarjeta-seccion,.intro-card{padding:10px}
  .intro-grid{grid-template-columns:1fr;gap:12px}
  .intro-titulo{font-size:1.35rem}
  .intro-visual-col svg{width:200px;height:auto}
  .resumen-grid{grid-template-columns:1fr 1fr;gap:6px}
  .metricas-compactas{grid-template-columns:1fr 1fr}
  h2{font-size:1.05rem}
  .bloque{padding:8px;margin:8px 0}
  .wrap{max-height:420px}
  table{font-size:.78rem}
  th,td{padding:6px 7px}
  .bloque-t{flex-direction:column;align-items:flex-start}
  main form{display:flex;flex-wrap:wrap;gap:8px;align-items:center;max-width:100%}
  main select,main input[type=text],main input[type=number],main input[type=password],main input[type=file]{min-width:0;max-width:100%;width:100%}
  input.num-custom{width:110px}
  button,.btn{font-size:.82rem;padding:7px 11px}
  .tabla-toolbar{float:none;margin:6px 4px}
  .info,.ok,.warn,.err{font-size:.82rem}
 }

 /* === VISUALIZADOR PROCESO DE ORDENAMIENTO (ESTILO TARJETAS MARINAS) === */
 .sim-card{margin-top:10px;background:#0d1526;border:1px solid #1c2a44;border-radius:14px;padding:16px 18px 18px;color:#e2e8f0}
 .sim-head{display:flex;align-items:center;justify-content:space-between;gap:10px;padding-bottom:12px}
 .sim-titulo{font-size:1.05rem;font-weight:800;color:#f8fafc;display:flex;align-items:center;gap:7px;flex-wrap:wrap}
 .sim-titulo-metodo{color:#38bdf8;font-weight:700}
 .sim-head-der{display:flex;align-items:center;gap:12px}
 .sim-estado-badge{
  display:inline-flex;align-items:center;gap:6px;
  padding:4px 12px;border-radius:999px;
  font-size:.73rem;font-weight:800;letter-spacing:.04em;
  background:rgba(14,116,144,.22);color:#38bdf8;border:1px solid #0284c7;
  transition:all .2s ease;
 }
 .sim-estado-badge.reproduciendo{
  background:rgba(16,185,129,.18);color:#34d399;border-color:#10b981;
 }
 .sim-ayuda-btn{background:none;border:none;color:#38bdf8;text-decoration:underline;font-size:.84rem;font-weight:600;padding:0;box-shadow:none;cursor:pointer}
 .sim-ayuda-btn:hover{transform:none;filter:none;color:#7dd3fc}
 .sim-ayuda{margin:0 0 12px;font-size:.84rem;line-height:1.45;color:#cbd5e1;background:#132038;border:1px solid #223556;border-radius:10px;padding:10px 13px}
 .sim-ayuda.oculto{display:none}
 .sim-stage{
  margin-top:2px;
  padding:28px 18px 0;
  border-radius:12px;
  background:radial-gradient(circle at 50% 45%, #123842 0%, #0d222e 58%, #091722 100%);
  border:1px solid #183446;
  overflow-x:auto;
 }
 .sim-pecera{
  display:flex;
  align-items:center;
  justify-content:center;
  gap:14px;
  min-height:142px;
  padding-bottom:24px;
  min-width:max-content;
 }
 .sim-tarjeta{
  width:84px;
  height:96px;
  border-radius:12px;
  background:rgba(15, 42, 48, 0.72);
  border:1.5px solid rgba(45, 212, 191, 0.35);
  box-shadow:0 0 18px rgba(20, 184, 166, 0.16), inset 0 0 14px rgba(20, 184, 166, 0.08);
  display:flex;
  flex-direction:column;
  align-items:center;
  justify-content:space-between;
  padding:14px 8px 10px;
  position:relative;
  will-change:transform;
  transition:border-color .28s ease, box-shadow .28s ease, background .28s ease;
 }
 .sim-tarjeta.comp{
  border-color:#38bdf8;
  background:rgba(14, 65, 82, 0.9);
  box-shadow:0 0 22px rgba(56, 189, 248, 0.45), inset 0 0 16px rgba(56, 189, 248, 0.2);
 }
 .sim-tarjeta.ok{
  border-color:#34d399;
  box-shadow:0 0 20px rgba(52, 211, 153, 0.32), inset 0 0 12px rgba(52, 211, 153, 0.12);
 }
 .sim-icono-wrap{
  width:46px;
  height:34px;
  display:flex;
  align-items:center;
  justify-content:center;
  filter:drop-shadow(0 0 8px rgba(45,212,191,.45));
 }
 .sim-icono-wrap svg{width:100%;height:100%;display:block}
 .sim-valor-pill{
  padding:2px 10px;
  border-radius:999px;
  background:rgba(7, 25, 32, 0.85);
  border:1px solid rgba(52, 211, 153, 0.55);
  color:#a7f3d0;
  font-size:.72rem;
  font-weight:800;
  letter-spacing:.02em;
  max-width:74px;
  overflow:hidden;
  text-overflow:ellipsis;
  white-space:nowrap;
 }
 .sim-base{
  height:10px;
  margin:0 -18px;
  background:linear-gradient(90deg,#d99b38,#eab348,#d99b38);
  border-radius:0 0 11px 11px;
 }
 .sim-ctrl{
  display:flex;
  gap:8px;
  justify-content:center;
  align-items:center;
  margin:16px 0 14px;
  flex-wrap:wrap;
 }
 .sim-ctrl button{
  height:40px;
  min-width:44px;
  padding:0 12px;
  justify-content:center;
  background:#151f34;
  color:#e2e8f0;
  border:1px solid #263552;
  border-radius:10px;
  font-size:.9rem;
  font-weight:700;
  box-shadow:none;
  transition:all .18s ease;
 }
 .sim-ctrl button:hover{
  transform:translateY(-1px);
  filter:none;
  border-color:#38bdf8;
  background:#1b2842;
 }
 .sim-ctrl button.principal{
  background:linear-gradient(135deg,#0ea5e9,#38bdf8);
  color:#061324;
  border-color:#38bdf8;
  min-width:58px;
  font-size:1rem;
  box-shadow:0 4px 14px rgba(56,189,248,.35);
 }
 .sim-ctrl button.principal:hover{
  filter:brightness(1.06);
 }
 .sim-ctrl button.bucle-btn{
  padding:0 13px;
  font-size:.82rem;
  gap:6px;
 }
 .sim-ctrl button.bucle-btn.activo{
  border-color:#38bdf8;
  color:#38bdf8;
  background:rgba(56,189,248,.12);
 }
 .sim-vel-sel{
  height:40px;
  min-width:68px !important;
  padding:0 10px !important;
  border-radius:10px !important;
  background:#151f34 !important;
  color:#e2e8f0 !important;
  border:1px solid #263552 !important;
  font-size:.83rem !important;
  font-weight:700;
  cursor:pointer;
 }
 .sim-slider{
  width:100%;
  accent-color:#38bdf8;
  margin:2px 0 0;
  min-width:0;
  cursor:pointer;
 }
 .sim-meta-pie{
  display:flex;
  align-items:center;
  justify-content:space-between;
  gap:10px;
  margin-top:8px;
  font-size:.82rem;
  color:#94a3b8;
  flex-wrap:wrap;
 }
 .sim-paso{font-weight:700;color:#e2e8f0}
 .sim-texto{color:#cbd5e1}
</style>
<script>
 (function(){var t='streamlit';try{t=localStorage.getItem('tema')||'streamlit';}catch(e){}
  document.documentElement.setAttribute('data-tema',t);})();
 function setTema(t){document.documentElement.setAttribute('data-tema',t);try{localStorage.setItem('tema',t);}catch(e){}marcar();}
 function marcar(){var t=document.documentElement.getAttribute('data-tema');document.querySelectorAll('[data-t]').forEach(function(b){b.classList.toggle('activo-tema',b.getAttribute('data-t')===t);});}
 function verClave(cb){cb.form.querySelectorAll('input[data-clave]').forEach(function(i){i.type=cb.checked?'text':'password';});}
 function toggleMenuPerfil(e){
  e.stopPropagation();
  var w=document.getElementById('perfil-wrap'); if(w) w.classList.toggle('abierto');
 }
 function abrirModal(id){
  var w=document.getElementById('perfil-wrap'); if(w) w.classList.remove('abierto');
  var m=document.getElementById(id); if(m) m.classList.add('visible');
 }
 function cerrarModal(id){
  var m=document.getElementById(id); if(m) m.classList.remove('visible');
 }
 function cerrarErrorCarga(btn){
  var box = btn ? btn.closest('.err-opcion2') : document.getElementById('err-opcion2-box');
  if (box) box.remove();
  fetch('/limpiar_error_carga', { method: 'POST', credentials: 'same-origin' }).catch(function(){});
 }
 function toggleMenuLateral(){
  if (window.innerWidth <= 760) {
   document.body.classList.toggle('menu-abierto');
  } else {
   document.body.classList.toggle('sidebar-oculta');
  }
 }
 function toggleMuestraCustom(sel){
  var form = sel.closest('form');
  var cont = form ? form.querySelector('.custom-muestra-wrap') : null;
  if (!cont) return;
  var activo = sel.value === 'custom';
  cont.style.display = activo ? 'inline-flex' : 'none';
  var inp = cont.querySelector('input[type="number"]');
  if (inp) {
   inp.disabled = !activo;
   if (activo) inp.focus();
  }
  if (!activo && form) {
   var esOrden = form.action.includes('/alternar_orden') &&
     (document.getElementById('t_oprim') || document.getElementById('t_oult') || document.getElementById('t_orig'));
   var esCarga = form.action.includes('/alternar') && !form.action.includes('/alternar_orden') && !form.action.includes('/alternar_busqueda') &&
     (document.getElementById('t_prim') || document.getElementById('t_ult'));
   var esBusqueda = form.action.includes('/alternar_busqueda') && document.getElementById('t_res');
   if (esOrden || esCarga || esBusqueda) form.requestSubmit();
  }
 }
 document.addEventListener('click', function(e){
  var w=document.getElementById('perfil-wrap'); if(w) w.classList.remove('abierto');
  if (e.target && e.target.closest && e.target.closest('.sidebar .nav-btn')) {
   document.body.classList.remove('menu-abierto');
  }
  if (e.target === document.body && document.body.classList.contains('menu-abierto')) {
   document.body.classList.remove('menu-abierto');
  }
 });
 document.addEventListener('DOMContentLoaded', function(){
  marcar();
  document.body.classList.remove('menu-abierto');
  if (window.innerWidth > 760) document.body.classList.remove('sidebar-oculta');
 });

 (function(){
  var BORDE = 14;
  var MARGEN = 24;
  function enMovil(){ return window.innerWidth <= 760; }
  function dentroBarra(x, y){
   var s = document.querySelector('.sidebar');
   if (!s) return false;
   var r = s.getBoundingClientRect();
   return x >= r.left - MARGEN && x <= r.right + MARGEN && y >= r.top - MARGEN && y <= r.bottom;
  }
  function quitarPeek(){
   document.body.classList.remove('sidebar-peek');
  }
  document.addEventListener('mousemove', function(e){
   var body = document.body;
   if (enMovil() || !body.classList.contains('sidebar-oculta')) {
    quitarPeek();
    return;
   }
   if (!body.classList.contains('sidebar-peek')) {
    if (e.clientX <= BORDE && e.clientY > 82) body.classList.add('sidebar-peek');
    return;
   }
   if (!dentroBarra(e.clientX, e.clientY)) quitarPeek();
  });
  document.addEventListener('mouseout', function(e){
   if (!e.relatedTarget) quitarPeek();
  });
 })();
</script>
"""

SVG_PECES = """
<svg width="30" height="26" viewBox="0 0 64 54" fill="none" xmlns="http://www.w3.org/2000/svg">
 <path d="M45 17C37 9 22 9 14 17C22 25 37 25 45 17Z" fill="currentColor"/>
 <path d="M14 17L4 10V24L14 17Z" fill="currentColor"/>
 <circle cx="37" cy="15.5" r="2.1" fill="var(--panel)"/>
 <path d="M56 37C49 30 36 30 29 37C36 44 49 44 56 37Z" fill="currentColor" opacity="0.82"/>
 <path d="M29 37L20 31V43L29 37Z" fill="currentColor" opacity="0.82"/>
 <circle cx="49" cy="35.7" r="1.8" fill="var(--panel)"/>
</svg>
"""

MODALES_PERFIL = """
<div class="modal-overlay" id="modal-perfil" onclick="cerrarModal('modal-perfil')">
 <div class="modal-card" onclick="event.stopPropagation()">
  <div class="modal-head">
   <h3>👤 Perfil de Usuario</h3>
   <button type="button" class="modal-close" onclick="cerrarModal('modal-perfil')">✕</button>
  </div>
  <div style="display:flex;flex-direction:column;gap:10px;font-size:.94rem">
   <div class="mini-card"><small>Nombre de usuario</small><strong>{{ usuario }}</strong></div>
   <div class="mini-card"><small>Correo registrado</small><strong>{{ correo_usuario }}</strong></div>
   <div class="mini-card"><small>Rol en el sistema</small><strong>{{ 'Administrador del Proyecto' if es_admin else ('Usuario Invitado (sin historial guardado)' if es_invitado else 'Usuario / Investigador') }}</strong></div>
   <div class="mini-card"><small>Fecha de registro / sesión</small><strong>{{ creado_usuario }}</strong></div>
  </div>
 </div>
</div>

<div class="modal-overlay" id="modal-config" onclick="cerrarModal('modal-config')">
 <div class="modal-card" onclick="event.stopPropagation()">
  <div class="modal-head">
   <h3>⚙️ Configuración de Apariencia</h3>
   <button type="button" class="modal-close" onclick="cerrarModal('modal-config')">✕</button>
  </div>
  <p style="margin:0 0 10px;font-size:.92rem">Selecciona el tema visual de la interfaz:</p>
  <div class="tema-opciones">
   <button type="button" class="tema-btn" data-t="streamlit" onclick="setTema('streamlit')">⚫ Dark</button>
   <button type="button" class="tema-btn" data-t="blanco" onclick="setTema('blanco')">⚪ Minimal</button>
   <button type="button" class="tema-btn" data-t="azul" onclick="setTema('azul')">🔵 Océano</button>
  </div>
 </div>
</div>

<div class="modal-overlay" id="modal-ayuda" onclick="cerrarModal('modal-ayuda')">
 <div class="modal-card" onclick="event.stopPropagation()">
  <div class="modal-head">
   <h3>❓ Guía Rápida de Ayuda</h3>
   <button type="button" class="modal-close" onclick="cerrarModal('modal-ayuda')">✕</button>
  </div>
  <ul class="check-list">
   <li><span class="check-icon">1</span><span><b>Carga de Datos:</b> Elige 15,000 o 30,000 registros del proyecto o sube un archivo <code>.xlsx</code>, <code>.csv</code> o <code>.txt</code>.</span></li>
   <li><span class="check-icon">2</span><span><b>Ordenación:</b> Ejecuta el disparador aleatorio para ordenar y ver tiempo, comparaciones e intercambios.</span></li>
   <li><span class="check-icon">3</span><span><b>Búsqueda:</b> Usa el disparador de búsqueda Lineal o Binaria y revisa posición, coincidencias y métricas.</span></li>
   <li><span class="check-icon">4</span><span><b>Reportes y Método Alfa:</b> Revisa comparativas por campo clave, bitácoras y Método Alfa dual (Usuario vs. General).</span></li>
  </ul>
 </div>
</div>
"""

JS_SPA_TABLAS = """
<script>
 (function() {
  window.seccionActual = window.seccionInicial || 'introduccion';
  window.subtabReportes = window.subtabReportes || 'comparativo';

  window.animarProgresos = function() {
   document.querySelectorAll('[data-progreso]').forEach(function(el) {
    var pct = parseFloat(el.getAttribute('data-progreso') || '0');
    el.style.width = '0%';
    setTimeout(function() {
     el.style.width = Math.max(0, Math.min(100, pct)) + '%';
    }, 40);
   });
  };

  window.mostrarSeccion = function(id, subirScroll) {
   if (subirScroll === undefined) subirScroll = true;
   window.seccionActual = id;
   document.querySelectorAll('.seccion-panel').forEach(function(s) {
    s.classList.toggle('activa', s.id === 'sec-' + id);
   });
   document.querySelectorAll('.nav-btn[data-sec]').forEach(function(b) {
    b.classList.toggle('activo', b.getAttribute('data-sec') === id);
   });
   if (id === 'reportes') window.mostrarSubtabReportes(window.subtabReportes);
   window.animarProgresos();
   if (subirScroll) window.scrollTo({ top: 0, behavior: 'smooth' });
  };

  window.mostrarSubtabReportes = function(tab) {
   window.subtabReportes = tab;
   document.querySelectorAll('.rep-subpanel').forEach(function(p) {
    p.classList.toggle('activa', p.id === 'rep-tab-' + tab);
   });
   document.querySelectorAll('.rep-tab-btn[data-rep]').forEach(function(b) {
    b.classList.toggle('activa', b.getAttribute('data-rep') === tab);
   });
  };

  window.filtrarTabla = function(input, idTabla) {
   var f = (input.value || '').toLowerCase();
   document.querySelectorAll('#' + idTabla + ' tbody tr').forEach(function(r) {
    r.style.display = r.textContent.toLowerCase().indexOf(f) !== -1 ? '' : 'none';
   });
  };

  window.ordenarTabla = function(idTabla, col) {
   var t = document.getElementById(idTabla);
   if (!t) return;
   var tb = t.querySelector('tbody');
   if (!tb) return;
   var filas = Array.prototype.slice.call(tb.querySelectorAll('tr'));
   var asc = t.getAttribute('data-asc') !== 'true';
   t.setAttribute('data-asc', asc ? 'true' : 'false');
   filas.sort(function(a, b) {
    var vA = (a.children[col] ? a.children[col].textContent : '').trim();
    var vB = (b.children[col] ? b.children[col].textContent : '').trim();
    var nA = parseFloat(vA.replace('#', '').replace(/,/g, ''));
    var nB = parseFloat(vB.replace('#', '').replace(/,/g, ''));
    if (!isNaN(nA) && !isNaN(nB)) return asc ? (nA - nB) : (nB - nA);
    return asc ? vA.localeCompare(vB) : vB.localeCompare(vA);
   });
   filas.forEach(function(f) { tb.appendChild(f); });
  };

  window.cambiarAltoTabla = function(idTabla, delta) {
   var t = document.getElementById(idTabla);
   var w = t ? t.closest('.wrap') : null;
   if (!w) return;
   if (delta === 0) { w.style.maxHeight = ''; w.style.height = ''; return; }
   var actual = w.getBoundingClientRect().height;
   var nuevo = Math.max(140, Math.min(window.innerHeight * 3, actual + delta));
   w.style.maxHeight = nuevo + 'px';
  };

  window.iniciarResizeTabla = function(e, idTabla) {
   var t = document.getElementById(idTabla);
   var w = t ? t.closest('.wrap') : null;
   if (!w) return;
   e.preventDefault();
   var grip = e.currentTarget;
   var y0 = e.clientY;
   var h0 = w.getBoundingClientRect().height;
   try { grip.setPointerCapture(e.pointerId); } catch (err) {}
   document.body.style.userSelect = 'none';
   document.body.style.cursor = 'ns-resize';
   function mover(ev) {
    var nuevo = Math.max(140, Math.min(window.innerHeight * 3, h0 + (ev.clientY - y0)));
    w.style.maxHeight = nuevo + 'px';
   }
   function soltar() {
    grip.removeEventListener('pointermove', mover);
    grip.removeEventListener('pointerup', soltar);
    grip.removeEventListener('pointercancel', soltar);
    document.body.style.userSelect = '';
    document.body.style.cursor = '';
   }
   grip.addEventListener('pointermove', mover);
   grip.addEventListener('pointerup', soltar);
   grip.addEventListener('pointercancel', soltar);
  };

  window.cerrarMenuColumnas = function() {
   var m = document.getElementById('menu-columnas');
   if (m) {
    var b = document.querySelector('.tabla-tool-btn[data-menu-activo="true"]');
    if (b) { b.classList.remove('activo'); b.removeAttribute('data-menu-activo'); }
    m.remove();
   }
  };

  window.aplicarColumna = function(idTabla, idx, visible) {
   var t = document.getElementById(idTabla);
   if (!t) return;
   t.querySelectorAll('tr').forEach(function(tr) {
    var c = tr.children[idx];
    if (c) c.style.display = visible ? '' : 'none';
   });
  };

  window.toggleVerTabla = function(idTabla, btn) {
   var existente = document.getElementById('menu-columnas');
   var mismo = existente && existente.getAttribute('data-tabla') === idTabla;
   window.cerrarMenuColumnas();
   if (mismo) return;

   var tablaEl = document.getElementById(idTabla);
   if (!tablaEl) return;
   var ths = Array.prototype.slice.call(tablaEl.querySelectorAll('thead th'));
   if (!ths.length) return;

   var menu = document.createElement('div');
   menu.id = 'menu-columnas';
   menu.className = 'menu-columnas';
   menu.setAttribute('data-tabla', idTabla);
   menu.addEventListener('click', function(e) { e.stopPropagation(); });

   var checks = [];
   function actualizarTodos() {
    var marcados = checks.filter(function(c) { return c.checked; }).length;
    todos.checked = marcados === checks.length;
    todos.indeterminate = marcados > 0 && marcados < checks.length;
   }
   function crearFila(texto, checked, onChange, esTodos) {
    var lab = document.createElement('label');
    lab.className = 'menu-col-item' + (esTodos ? ' menu-col-todos' : '');
    var cb = document.createElement('input');
    cb.type = 'checkbox';
    cb.checked = checked;
    cb.addEventListener('change', function() { onChange(cb.checked); });
    var sp = document.createElement('span');
    sp.textContent = texto;
    lab.appendChild(cb);
    lab.appendChild(sp);
    return { lab: lab, cb: cb };
   }

   var filaTodos = crearFila('Select all', true, function(v) {
    checks.forEach(function(c, i) { c.checked = v; window.aplicarColumna(idTabla, i, v); });
    todos.indeterminate = false;
   }, true);
   var todos = filaTodos.cb;
   menu.appendChild(filaTodos.lab);
   var sep = document.createElement('div');
   sep.className = 'menu-col-sep';
   menu.appendChild(sep);
   var tit = document.createElement('div');
   tit.className = 'menu-col-titulo';
   tit.textContent = 'Campos de la tabla';
   menu.appendChild(tit);

   ths.forEach(function(th, i) {
    var etiqueta = th.textContent.replace(/\\s*↕\\s*$/, '').trim();
    if (etiqueta === '#') etiqueta = '(index)';
    var visible = th.style.display !== 'none';
    var fila = crearFila(etiqueta, visible, function(v) {
     window.aplicarColumna(idTabla, i, v);
     actualizarTodos();
    }, false);
    checks.push(fila.cb);
    menu.appendChild(fila.lab);
   });
   actualizarTodos();

   var host = document.fullscreenElement || document.body;
   host.appendChild(menu);
   var r = btn.getBoundingClientRect();
   var ancho = 268;
   var left = Math.max(8, Math.min(window.innerWidth - ancho - 8, r.left - 12));
   menu.style.left = left + 'px';
   menu.style.top = (r.bottom + 8) + 'px';
   var flecha = Math.max(10, Math.min(ancho - 24, r.left + r.width / 2 - left - 5));
   menu.style.setProperty('--flecha-x', flecha + 'px');
   btn.classList.add('activo');
   btn.setAttribute('data-menu-activo', 'true');
  };

  document.addEventListener('click', function(e) {
   if (e.target.closest && e.target.closest('.tabla-tool-btn')) return;
   window.cerrarMenuColumnas();
  });
  document.addEventListener('scroll', function(e) {
   var m = document.getElementById('menu-columnas');
   if (m && e.target && e.target !== m && !m.contains(e.target)) window.cerrarMenuColumnas();
  }, true);

  window.enfocarFiltroTabla = function(idTabla, btn) {
   var filtro = document.getElementById('filtro_' + idTabla);
   if (!filtro) return;
   var oculto = filtro.style.display === 'none';
   filtro.style.display = oculto ? '' : 'none';
   if (btn) btn.classList.toggle('activo', oculto);
   if (oculto) filtro.focus();
  };

  window.descargarTablaCSV = function(idTabla, nombreBase) {
   var tablaEl = document.getElementById(idTabla);
   if (!tablaEl) return;
   var filas = [];
   tablaEl.querySelectorAll('tr').forEach(function(tr) {
    if (tr.parentElement && tr.parentElement.tagName === 'TBODY' && tr.style.display === 'none') return;
    var celdas = Array.prototype.slice.call(tr.children).map(function(td) {
     var txt = td.textContent.replace(/\\s*↕\\s*$/, '').trim().replace(/"/g, '""');
     return '"' + txt + '"';
    });
    if (celdas.length) filas.push(celdas.join(','));
   });
   var blob = new Blob(['\\ufeff' + filas.join('\\n')], { type: 'text/csv;charset=utf-8;' });
   var url = URL.createObjectURL(blob);
   var a = document.createElement('a');
   a.href = url;
   a.download = (nombreBase || idTabla) + '.csv';
   document.body.appendChild(a);
   a.click();
   document.body.removeChild(a);
   setTimeout(function() { URL.revokeObjectURL(url); }, 1000);
  };

  window.pantallaCompletaTabla = function(idTabla, btn) {
   var tablaEl = document.getElementById(idTabla);
   if (!tablaEl) return;
   var cont = tablaEl.closest('.bloque') || tablaEl.closest('.wrap');
   if (!cont) return;
   if (document.fullscreenElement) {
    document.exitFullscreen().catch(function(){});
   } else if (cont.requestFullscreen) {
    cont.requestFullscreen().catch(function() {
     cont.classList.toggle('tabla-fullscreen');
     if (btn) btn.classList.toggle('activo', cont.classList.contains('tabla-fullscreen'));
    });
   } else {
    cont.classList.toggle('tabla-fullscreen');
    if (btn) btn.classList.toggle('activo', cont.classList.contains('tabla-fullscreen'));
   }
  };

  window.reproducirAlerta = function() {
   try {
    var AudioCtx = window.AudioContext || window.webkitAudioContext;
    var ctx = new AudioCtx();
    [0, 0.25].forEach(function(t) {
     var o = ctx.createOscillator(), g = ctx.createGain();
     o.type = 'square';
     o.frequency.value = 440;
     g.gain.setValueAtTime(0.0001, ctx.currentTime + t);
     g.gain.exponentialRampToValueAtTime(0.2, ctx.currentTime + t + 0.01);
     g.gain.exponentialRampToValueAtTime(0.0001, ctx.currentTime + t + 0.2);
     o.connect(g).connect(ctx.destination);
     o.start(ctx.currentTime + t);
     o.stop(ctx.currentTime + t + 0.22);
    });
   } catch (e) {}
  };

  window.revisarAlerta = function() {
   if (document.querySelector('[data-sonido="error"]')) window.reproducirAlerta();
  };

  var SVGS_MARINOS = {
   pez_amarillo: '<svg viewBox="0 0 64 44" fill="none"><path d="M48 22C39 10 22 10 13 22C22 34 39 34 48 22Z" fill="#fbbf24" stroke="#0f172a" stroke-width="1.8"/><path d="M13 22L3 13V31L13 22Z" fill="#f59e0b" stroke="#0f172a" stroke-width="1.6"/><path d="M31 12L25 6L23 13" fill="#f59e0b"/><circle cx="40" cy="19.5" r="2.2" fill="#0f172a"/><circle cx="40.6" cy="18.9" r="0.8" fill="#ffffff"/></svg>',
   tortuga: '<svg viewBox="0 0 64 44" fill="none"><path d="M18 25C18 15 44 15 44 25H18Z" fill="#10b981" stroke="#064e3b" stroke-width="1.8"/><path d="M24 25V17M31 25V16M38 25V17M20 21H42" stroke="#065f46" stroke-width="1.3"/><circle cx="50" cy="23" r="4.5" fill="#34d399" stroke="#064e3b" stroke-width="1.5"/><circle cx="51.3" cy="22" r="1" fill="#0f172a"/><path d="M22 25L17 31H24L26 25M38 25L41 31H46L42 25M18 24L12 22L15 26" fill="#34d399" stroke="#064e3b" stroke-width="1.3"/></svg>',
   medusa: '<svg viewBox="0 0 64 44" fill="none"><path d="M18 22C18 11 46 11 46 22H18Z" fill="#fb7185" stroke="#881337" stroke-width="1.8"/><circle cx="27" cy="17.5" r="1.6" fill="#0f172a"/><circle cx="37" cy="17.5" r="1.6" fill="#0f172a"/><path d="M22 22C20 28 24 32 21 37M28 22C27 29 30 33 28 38M36 22C37 29 34 33 36 38M42 22C44 28 40 32 43 37" stroke="#f43f5e" stroke-width="2.2" stroke-linecap="round"/></svg>',
   pez_espada: '<svg viewBox="0 0 68 44" fill="none"><path d="M46 22C38 12 22 12 13 22C22 32 38 32 46 22Z" fill="#818cf8" stroke="#1e1b4b" stroke-width="1.8"/><path d="M46 22L65 21L46 24Z" fill="#c7d2fe" stroke="#1e1b4b" stroke-width="1.2"/><path d="M13 22L4 13V31L13 22Z" fill="#6366f1" stroke="#1e1b4b" stroke-width="1.6"/><path d="M31 14L27 6L22 15" fill="#6366f1" stroke="#1e1b4b" stroke-width="1.4"/><circle cx="39" cy="19.5" r="2" fill="#0f172a"/><circle cx="39.5" cy="19" r="0.7" fill="#ffffff"/></svg>',
   pez_azul: '<svg viewBox="0 0 64 44" fill="none"><path d="M49 22C40 10 22 10 13 22C22 34 40 34 49 22Z" fill="#38bdf8" stroke="#0c4a6e" stroke-width="1.8"/><path d="M13 22L3 13V31L13 22Z" fill="#0284c7" stroke="#0c4a6e" stroke-width="1.6"/><path d="M26 14V30M33 13V31" stroke="#facc15" stroke-width="2.4" stroke-linecap="round"/><circle cx="41" cy="19.5" r="2.2" fill="#0f172a"/><circle cx="41.6" cy="18.9" r="0.8" fill="#ffffff"/></svg>'
  };

  window.simBucle = false;
  window.simVel = 1;

  window.simAyuda = function() {
   var a = document.getElementById('sim-ayuda');
   if (a) a.classList.toggle('oculto');
  };

  window.simToggleBucle = function() {
   window.simBucle = !window.simBucle;
   var btn = document.getElementById('sim-bucle');
   if (btn) {
    btn.classList.toggle('activo', window.simBucle);
    btn.textContent = window.simBucle ? '🔁 Bucle: ON' : '🔁 Bucle: OFF';
   }
  };

  window.simCambiarVel = function(val) {
   window.simVel = parseFloat(val) || 1;
   if (window.simTimer) {
    window.simDetener();
    window.simPlay();
   }
  };

  function actualizarBadgeSim(reproduciendo) {
   var badge = document.getElementById('sim-estado-badge');
   if (!badge) return;
   badge.classList.toggle('reproduciendo', !!reproduciendo);
   badge.textContent = reproduciendo ? '▶ REPRODUCIENDO' : '⏸ PAUSADO';
  }

  window.simIr = function(i, animarFlip) {
   var pasos = window.simPasos || [];
   if (!pasos.length) return;
   window.simI = Math.max(0, Math.min(pasos.length - 1, i));
   var f = pasos[window.simI];
   var esc = document.getElementById('sim-escena');
   if (!esc) return;

   var items = f.items || [];
   var posAntes = {};
   if (animarFlip) {
    Array.prototype.forEach.call(esc.children, function(card) {
     var id = card.getAttribute('data-item-id');
     if (id !== null) posAntes[id] = card.getBoundingClientRect().left;
    });
   }

   var mapaNodos = {};
   Array.prototype.forEach.call(esc.children, function(card) {
    var id = card.getAttribute('data-item-id');
    if (id !== null) mapaNodos[id] = card;
   });

   items.forEach(function(it, k) {
    var idStr = String(it.id);
    var card = mapaNodos[idStr];
    if (!card) {
     card = document.createElement('div');
     card.setAttribute('data-item-id', idStr);
     card.innerHTML = '<div class="sim-icono-wrap"></div><div class="sim-valor-pill"></div>';
    }
    var iconWrap = card.querySelector('.sim-icono-wrap');
    if (iconWrap && card.getAttribute('data-esp') !== it.especie) {
     iconWrap.innerHTML = SVGS_MARINOS[it.especie] || SVGS_MARINOS.pez_amarillo;
     card.setAttribute('data-esp', it.especie);
    }
    var pill = card.querySelector('.sim-valor-pill');
    if (pill) pill.textContent = it.label;

    var esComp = (f.comp || []).indexOf(k) !== -1;
    var esOk = k < (f.ordenados || 0);
    card.className = 'sim-tarjeta' + (esComp ? ' comp' : '') + (esOk ? ' ok' : '');
    card.title = it.label;
    esc.appendChild(card);
   });

   if (animarFlip && Object.keys(posAntes).length) {
    var dur = Math.max(180, Math.round(380 / (window.simVel || 1)));
    Array.prototype.forEach.call(esc.children, function(card) {
     var id = card.getAttribute('data-item-id');
     if (posAntes[id] !== undefined) {
      var dx = posAntes[id] - card.getBoundingClientRect().left;
      if (Math.abs(dx) > 1) {
       card.style.transition = 'none';
       card.style.transform = 'translateX(' + dx + 'px) translateY(-6px)';
       card.getBoundingClientRect();
       card.style.transition = 'transform ' + dur + 'ms cubic-bezier(0.22, 1, 0.36, 1), border-color .25s ease, box-shadow .25s ease';
       card.style.transform = 'translateX(0px) translateY(0px)';
      }
     }
    });
   }

   var s = document.getElementById('sim-slider');
   if (s) { s.max = pasos.length - 1; s.value = window.simI; }
   var p = document.getElementById('sim-paso');
   if (p) p.textContent = 'Paso ' + (window.simI + 1) + ' de ' + pasos.length;
   var t = document.getElementById('sim-texto');
   if (t) t.textContent = f.texto || '';

   if (window.simI >= pasos.length - 1 && !window.simBucle) {
    window.simDetener();
   }
  };

  window.simPaso = function(d) {
   window.simDetener();
   window.simIr((window.simI || 0) + d, true);
  };

  window.simDetener = function() {
   clearInterval(window.simTimer);
   window.simTimer = null;
   var b = document.getElementById('sim-play');
   if (b) b.textContent = '▶';
   actualizarBadgeSim(false);
  };

  window.simPlay = function() {
   if (window.simTimer) { window.simDetener(); return; }
   if (!window.simPasos || !window.simPasos.length) return;
   if (window.simI >= window.simPasos.length - 1) window.simIr(0, false);
   var b = document.getElementById('sim-play');
   if (b) b.textContent = '❚❚';
   actualizarBadgeSim(true);
   var intervalo = Math.max(240, Math.round(520 / (window.simVel || 1)));
   window.simTimer = setInterval(function() {
    if (window.simI >= window.simPasos.length - 1) {
     if (window.simBucle) {
      window.simIr(0, false);
     } else {
      window.simDetener();
     }
     return;
    }
    window.simIr(window.simI + 1, true);
   }, intervalo);
  };

  window.simIniciar = function() {
   window.simDetener();
   window.simBucle = false;
   window.simVel = 1;
   var el = document.getElementById('sim-datos');
   if (!el) return;
   try { window.simPasos = JSON.parse(el.textContent) || []; }
   catch (e) { window.simPasos = []; }
   var esc = document.getElementById('sim-escena');
   if (esc) esc.innerHTML = '';
   window.simIr(0, false);
  };

  document.addEventListener('DOMContentLoaded', function() {
   window.mostrarSeccion(window.seccionActual, false);
   window.mostrarSubtabReportes(window.subtabReportes);
   window.animarProgresos();
   window.simIniciar();

   document.addEventListener('submit', function(e) {
    var form = e.target;
    if (!(form instanceof HTMLFormElement) || form.method.toLowerCase() !== 'post' || form.action.indexOf('/salir') !== -1) return;
    e.preventDefault();
    var boton = e.submitter || form.querySelector('button[type="submit"], button:not([type])');
    if (boton && boton.dataset.enviando === 'true') return;
    if (boton) {
     boton.dataset.enviando = 'true';
     boton.disabled = true;
     boton.dataset.txtOrig = boton.innerHTML;
     boton.innerHTML = '⏳ Procesando...';
    }
    var scroll = window.scrollY;
    var datos = new FormData(form);
    if (e.submitter && e.submitter.name) datos.append(e.submitter.name, e.submitter.value);

    fetch(form.action || window.location.href, {
     method: 'POST',
     body: datos,
     headers: { 'X-Requested-With': 'XMLHttpRequest' },
     credentials: 'same-origin'
    }).then(function(resp) {
     return resp.text();
    }).then(function(html) {
     var doc = new DOMParser().parseFromString(html, 'text/html');
     var nuevoMain = doc.querySelector('main'), mainActual = document.querySelector('main');
     if (nuevoMain && mainActual) {
      mainActual.innerHTML = nuevoMain.innerHTML;
      window.mostrarSeccion(window.seccionActual, false);
      window.mostrarSubtabReportes(window.subtabReportes);
      window.animarProgresos();
      window.simIniciar();

      var accionFormulario = (form.action || '').split('?')[0];
      if (
       accionFormulario.endsWith('/reordenar') ||
       accionFormulario.endsWith('/alternar_ordenamiento')
      ) {
       var escenaSim = document.getElementById('sim-escena');
       if (escenaSim && window.simPasos && window.simPasos.length > 1) {
        window.simPlay();
       }
      }

      if (typeof marcar === 'function') marcar();
      window.revisarAlerta();
      window.scrollTo(0, scroll);
     }
    }).finally(function() {
     if (boton && boton.isConnected) {
      boton.disabled = false;
      if (boton.dataset.txtOrig) boton.innerHTML = boton.dataset.txtOrig;
      delete boton.dataset.enviando;
     }
    });
   });

   setInterval(function() {
    if (window.location.pathname.indexOf('/admin') !== 0) return;
    if (document.activeElement && ['INPUT', 'SELECT'].indexOf(document.activeElement.tagName) !== -1) return;
    fetch(window.location.href, { credentials: 'same-origin' })
     .then(function(resp) { return resp.text(); })
     .then(function(html) {
      var doc = new DOMParser().parseFromString(html, 'text/html');
      if (window.seccionActual === 'cuentas' || window.seccionActual === 'resumen') {
       var secActiva = document.getElementById('sec-' + window.seccionActual);
       var nuevaSec = doc.getElementById('sec-' + window.seccionActual);
       if (secActiva && nuevaSec) {
        secActiva.innerHTML = nuevaSec.innerHTML;
       }
      }
     })
     .catch(function() {});
   }, 5000);

   window.revisarAlerta();
  });
 })();
</script>
"""

PLANTILLA = """<!doctype html>
<html lang="es"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>{{ proyecto_titulo }}</title>""" + CSS_BASE + """
<script>window.seccionInicial = 'introduccion';</script>""" + JS_SPA_TABLAS + """</head><body>

<header class="topbar">
 <div class="topbar-izq">
  <div class="logo-box" title="Captura Marítima y Registro Pesquero">""" + SVG_PECES + """</div>
  <button type="button" class="menu-movil-btn" aria-label="Mostrar u ocultar menú" title="Mostrar / ocultar menú" onclick="toggleMenuLateral()">☰</button>
  <div class="topbar-sep"></div>
 </div>

 <div class="topbar-centro">
  <div class="topbar-titulo">Métodos de Ordenamiento y Búsqueda</div>
  <div class="topbar-pildora">{{ proyecto_titulo }}</div>
 </div>

 <div class="topbar-der">
  <div class="topbar-sep"></div>
  <div class="perfil-wrap" id="perfil-wrap">
   <button type="button" class="perfil-trigger" onclick="toggleMenuPerfil(event)">
    <span class="perfil-avatar">
     <svg width="19" height="19" viewBox="0 0 24 24" fill="currentColor">
      <circle cx="12" cy="8" r="4"/>
      <path d="M4.5 20.5c1.5-4.3 13.5-4.3 15 0z"/>
     </svg>
     <span class="punto-online"></span>
    </span>
    <span style="display:flex;flex-direction:column;align-items:flex-start;line-height:1.12">
     <span>{{ usuario }}</span>
     {% if es_invitado and usuario != 'Invitado' %}<span style="font-size:.67rem;font-weight:700;opacity:.9">Invitado</span>{% endif %}
    </span>
    <span class="perfil-flecha">▼</span>
   </button>

   <div class="perfil-dropdown" onclick="event.stopPropagation()">
    <button type="button" class="drop-item" onclick="abrirModal('modal-perfil')">
     <svg viewBox="0 0 24 24" fill="currentColor"><circle cx="12" cy="8" r="4"/><path d="M4.5 20.5c1.5-4.3 13.5-4.3 15 0z"/></svg>
     <span>Perfil</span>
    </button>
    <button type="button" class="drop-item" onclick="abrirModal('modal-config')">
     <svg viewBox="0 0 24 24" fill="currentColor"><path d="M19.14 12.94c.04-.31.06-.63.06-.94s-.02-.63-.06-.94l2.03-1.58a.5.5 0 0 0 .12-.64l-1.92-3.32a.5.5 0 0 0-.6-.22l-2.39.96a7.1 7.1 0 0 0-1.63-.94l-.36-2.54a.5.5 0 0 0-.5-.42h-3.84a.5.5 0 0 0-.5.42l-.36 2.54c-.58.23-1.12.54-1.63.94l-2.39-.96a.5.5 0 0 0-.6.22L2.71 8.84a.5.5 0 0 0 .12.64l2.03 1.58c-.04.31-.06.63-.06.94s.02.63.06.94l-2.03 1.58a.5.5 0 0 0-.12.64l1.92 3.32c.13.22.39.31.6.22l2.39-.96c.51.4 1.05.71 1.63.94l.36 2.54c.05.24.26.42.5.42h3.84c.24 0 .45-.18.5-.42l.36-2.54c.58-.23 1.12-.54 1.63-.94l2.39.96c.22.09.47 0 .6-.22l1.92-3.32a.5.5 0 0 0-.12-.64l-2.03-1.58zM12 15.5A3.5 3.5 0 1 1 12 8.5a3.5 3.5 0 0 1 0 7z"/></svg>
     <span>Configuración</span>
    </button>
    <button type="button" class="drop-item" onclick="abrirModal('modal-ayuda')">
     <svg viewBox="0 0 24 24" fill="currentColor"><path d="M12 2a10 10 0 1 0 0 20 10 10 0 0 0 0-20zm1 15h-2v-2h2v2zm2.07-7.75-.9.92C13.45 10.9 13 11.5 13 13h-2v-.5c0-1.1.45-2.1 1.17-2.83l1.24-1.26c.37-.36.59-.86.59-1.41a2 2 0 1 0-4 0H8a4 4 0 1 1 8 0c0 .88-.36 1.68-.93 2.25z"/></svg>
     <span>Ayuda</span>
    </button>
    {% if es_admin %}
    <div class="drop-sep"></div>
    <a class="drop-item" href="{{ url_for('admin') }}">
     <svg viewBox="0 0 24 24" fill="currentColor"><path d="M12 1L3 5v6c0 5.55 3.84 10.74 9 12 5.16-1.26 9-6.45 9-12V5l-9-4z"/></svg>
     <span>Panel Admin</span>
    </a>
    {% endif %}
    <div class="drop-sep"></div>
    <form method="post" action="{{ url_for('salir') }}" style="display:block">
     <button class="drop-item salir">
      <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4"/><polyline points="16 17 21 12 16 7"/><line x1="21" y1="12" x2="9" y2="12"/></svg>
      <span>SALIR</span>
     </button>
    </form>
   </div>
  </div>
 </div>
</header>
""" + MODALES_PERFIL + """
<aside class="sidebar">
 <div class="sidebar-label">Navegación</div>
 <button type="button" class="nav-btn activo" data-sec="introduccion" onclick="mostrarSeccion('introduccion')">
  <svg viewBox="0 0 24 24" fill="none" stroke-width="2"><path d="M3 10.5L12 3l9 7.5"/><path d="M5 9.5V20h5v-6h4v6h5V9.5"/></svg>
  <span>Introducción<br>del proyecto</span>
 </button>
 <button type="button" class="nav-btn" data-sec="carga" onclick="mostrarSeccion('carga')">
  <svg viewBox="0 0 24 24" fill="none" stroke-width="2"><ellipse cx="12" cy="5" rx="8" ry="3"/><path d="M4 5v6c0 1.66 3.58 3 8 3s8-1.34 8-3V5"/><path d="M4 11v6c0 1.66 3.58 3 8 3s8-1.34 8-3v-6"/></svg>
  <span>Carga<br>de Datos</span>
 </button>
 <button type="button" class="nav-btn" data-sec="ordenacion" onclick="mostrarSeccion('ordenacion')">
  <svg viewBox="0 0 24 24" fill="none" stroke-width="2.2"><path d="M7 4v16M7 4l-3 3M7 4l3 3"/><path d="M17 20V4M17 20l-3-3M17 20l3-3"/></svg>
  <span>Ordenación</span>
 </button>
 <button type="button" class="nav-btn" data-sec="busqueda" onclick="mostrarSeccion('busqueda')">
  <svg viewBox="0 0 24 24" fill="none" stroke-width="2.2"><circle cx="11" cy="11" r="7"/><path d="M20 20l-3.8-3.8"/></svg>
  <span>Búsqueda</span>
 </button>
 <button type="button" class="nav-btn" data-sec="reportes" onclick="mostrarSeccion('reportes')">
  <svg viewBox="0 0 24 24" fill="none" stroke-width="2"><rect x="4" y="13" width="3.5" height="7" rx="1"/><rect x="10.25" y="9" width="3.5" height="11" rx="1"/><rect x="16.5" y="5" width="3.5" height="15" rx="1"/></svg>
  <span>Reportes</span>
 </button>
 <button type="button" class="nav-btn" data-sec="alfa" onclick="mostrarSeccion('alfa')">
  <svg viewBox="0 0 24 24" fill="none" stroke-width="2.2"><path d="M18 5H6l6 7-6 7h12"/></svg>
  <span>Método Alfa</span>
 </button>
 <button type="button" class="nav-btn" data-sec="fuentes" onclick="mostrarSeccion('fuentes')">
  <svg viewBox="0 0 24 24" fill="none" stroke-width="2"><path d="M6 3h9l4 4v14H6z"/><path d="M9 12h6M9 16h6M9 8h3"/></svg>
  <span>Fuentes</span>
 </button>
 {% if es_admin %}
 <div class="sidebar-label" style="margin-top:8px">Administración</div>
 <a class="nav-btn" href="{{ url_for('admin') }}">
  <svg viewBox="0 0 24 24" fill="none" stroke-width="2"><path d="M12 2L3 6v6c0 5.55 3.84 10.74 9 12 5.16-1.26 9-6.45 9-12V6l-9-4z"/></svg>
  <span>Panel Admin</span>
 </a>
 {% endif %}
</aside>

<div class="app-shell">
 <main>
  {% if es_invitado %}<div class="info">👤 <b>Modo Invitado ({{ usuario }}):</b> Puedes usar todo el sistema; tus ejecuciones <b>no se guardan</b> en la base de datos.</div>{% endif %}
  {% for cat, m in mensajes %}<div class="{{ cat }}"{% if cat == 'err' %} data-sonido="error"{% endif %}>{{ m }}</div>{% endfor %}

  {% macro selector_muestra(max_items=None, modo_sel=None, cant_sel=None) %}
  {% set limite_max = max_items if max_items is defined and max_items else (n_datos if n_datos is defined and n_datos else None) %}
  {% set modo_actual = modo_sel if modo_sel is not none else modo_muestra %}
  {% set cant_actual = cant_sel if cant_sel is not none else cant_muestra %}
  <label style="font-size:.85rem;font-weight:600;display:inline-flex;align-items:center;gap:7px;flex-wrap:wrap">
   <span>Cantidad a visualizar:</span>
   <select name="cant_muestra_sel" onchange="toggleMuestraCustom(this)" style="min-width:120px;padding:7px 11px;font-size:.85rem">
    {% for n_opt in (15, 30, 60, 80, 100) %}
    <option value="{{ n_opt }}" {{ 'selected' if modo_actual == (n_opt|string) }}>{{ n_opt }} regs.</option>
    {% endfor %}
    <option value="custom" {{ 'selected' if modo_actual == 'custom' }}>Personalizado...</option>
   </select>
   <span class="custom-muestra-wrap" style="display:{{ 'inline-flex' if modo_actual == 'custom' else 'none' }};align-items:center;gap:6px">
    <input type="number" name="cant_muestra_custom" class="num-custom" min="1" {% if limite_max %}max="{{ limite_max }}"{% endif %} value="{{ cant_actual }}" placeholder="Ej. 45" {{ '' if modo_actual == 'custom' else 'disabled' }}>
    <button type="submit" name="accion" value="aplicar" class="aplicar-btn" title="Aplicar cantidad personalizada">✓ Aplicar</button>
   </span>
  </label>
  {% endmacro %}

  {% macro tabla(filas, tid, numerar=False) %}
  <input type="text" id="filtro_{{ tid }}" class="filtro-input" placeholder="🔍 Filtrar registros en tiempo real..." onkeyup="filtrarTabla(this, '{{ tid }}')">
  <div class="wrap tabla-wrap-rel">
   <div class="tabla-toolbar" role="group" aria-label="Acciones de tabla">
    <button type="button" class="tabla-tool-btn" title="Mostrar / ocultar columnas (campos)" onclick="toggleVerTabla('{{ tid }}', this)">
     <svg viewBox="0 0 24 24"><path d="M1 12s4-7 11-7 11 7 11 7-4 7-11 7S1 12 1 12z"/><circle cx="12" cy="12" r="3"/></svg>
    </button>
    <button type="button" class="tabla-tool-btn" title="Descargar registros (CSV)" onclick="descargarTablaCSV('{{ tid }}', 'registros_{{ tid }}')">
     <svg viewBox="0 0 24 24"><path d="M12 3v12"/><path d="M7 10l5 5 5-5"/><path d="M4 21h16"/></svg>
    </button>
    <button type="button" class="tabla-tool-btn" title="Buscar / filtrar en tabla" onclick="enfocarFiltroTabla('{{ tid }}', this)">
     <svg viewBox="0 0 24 24"><circle cx="11" cy="11" r="7"/><path d="M21 21l-4.35-4.35"/></svg>
    </button>
    <button type="button" class="tabla-tool-btn" title="Pantalla completa" onclick="pantallaCompletaTabla('{{ tid }}', this)">
     <svg viewBox="0 0 24 24"><path d="M8 3H5a2 2 0 0 0-2 2v3"/><path d="M16 3h3a2 2 0 0 1 2 2v3"/><path d="M8 21H5a2 2 0 0 1-2-2v-3"/><path d="M16 21h3a2 2 0 0 0 2-2v-3"/></svg>
    </button>
   </div>
   <table id="{{ tid }}" data-asc="true">
   <thead><tr>
    {% if numerar %}<th onclick="ordenarTabla('{{ tid }}', 0)"># ↕</th>{% endif %}
    {% for c in columnas %}<th onclick="ordenarTabla('{{ tid }}', {{ loop.index0 + (1 if numerar else 0) }})">{{ c }} ↕</th>{% endfor %}
   </tr></thead>
   <tbody>
    {% for f in filas %}<tr>{% if numerar %}<td><b>{{ loop.index }}</b></td>{% endif %}{% for v in f %}<td>{{ v }}</td>{% endfor %}</tr>{% endfor %}
   </tbody></table>
  </div>
  <div class="tabla-resize-bar" title="Arrastra para cambiar el alto de la tabla">
   <div class="tabla-resize-btns">
    <button type="button" class="tabla-resize-btn" onclick="cambiarAltoTabla('{{ tid }}', -160)">▲ Mostrar menos</button>
    <button type="button" class="tabla-resize-btn" onclick="cambiarAltoTabla('{{ tid }}', 160)">▼ Mostrar más</button>
   </div>
   <div class="tabla-resize-grip" onpointerdown="iniciarResizeTabla(event, '{{ tid }}')" ondblclick="cambiarAltoTabla('{{ tid }}', 0)" title="Arrastra para ajustar · doble clic para restablecer">
    <svg viewBox="0 0 24 24"><path d="M20 10L10 20M20 15l-5 5M20 5L5 20"/></svg>
   </div>
  </div>
  {% endmacro %}

  <section id="sec-introduccion" class="seccion-panel activa">
   <div class="intro-card">
    <div class="intro-grid">
     <div>
      <h1 class="intro-titulo">Bienvenido al proyecto</h1>
      <p class="intro-desc"><b>Objetivo del sistema:</b> Implementar y evaluar métodos de ordenamiento y búsqueda aplicados al registro pesquero ribereño y de alta mar, midiendo su rendimiento en nanosegundos, comparaciones, intercambios e iteraciones de forma interactiva.</p>
      <div class="info-box">
       <div class="info-box-head"><span>💡 ¿Qué encontrarás aquí? / ¿Qué incluye?</span></div>
       <div class="info-box-body">
        <ul class="check-list">
         <li><span class="check-icon">✓</span><span>Estructura de campos clave y complemento, metadatos de archivo y tablas duales de primeros y últimos registros.</span></li>
         <li><span class="check-icon">✓</span><span>Disparador aleatorio de ordenación con visualización del proceso, datos originales y métricas de benchmarking.</span></li>
         <li><span class="check-icon">✓</span><span>Disparador de búsqueda Lineal y Binaria con barra de posición, tarjeta de registro encontrado y métricas.</span></li>
         <li><span class="check-icon">✓</span><span>Reportes comparativos por 3 campos clave, bitácoras descargables y Método Alfa dual (Usuario vs. General).</span></li>
         <li><span class="check-icon">✓</span><span>Referencias bibliográficas en formato APA y declaración de recursos, herramientas e IAs utilizadas.</span></li>
        </ul>
       </div>
      </div>
     </div>
     <div class="intro-visual-col">
      <svg width="260" height="170" viewBox="0 0 380 250" fill="none">
       <circle cx="195" cy="125" r="106" fill="var(--svg-circulo)"/>
       <rect x="86" y="54" width="194" height="138" rx="13" fill="var(--svg-laptop)" stroke="var(--acento)" stroke-width="2.5"/>
       <rect x="97" y="65" width="172" height="114" rx="7" fill="var(--svg-screen)"/>
       <rect x="115" y="132" width="21" height="36" rx="3" fill="var(--acento)" opacity="0.5"/>
       <rect x="145" y="114" width="21" height="54" rx="3" fill="var(--acento)" opacity="0.72"/>
       <rect x="175" y="95" width="21" height="73" rx="3" fill="var(--acento)" opacity="0.9"/>
       <rect x="205" y="78" width="21" height="90" rx="3" fill="var(--acento-2)"/>
       <path d="M60 192H306L297 205C295 208 291 210 287 210H79C75 210 71 208 69 205L60 192Z" fill="var(--svg-laptop)" stroke="var(--acento)" stroke-width="2"/>
       <circle cx="262" cy="138" r="47" fill="var(--panel)" stroke="var(--acento)" stroke-width="10"/>
       <circle cx="262" cy="138" r="35" fill="var(--fila)"/>
       <line x1="296" y1="173" x2="332" y2="209" stroke="var(--acento)" stroke-width="15" stroke-linecap="round"/>
      </svg>
      <div class="info-box" style="width:100%">
       <div class="info-box-head"><span>📊 Profundidad de la Investigación Teórica y Benchmarking</span></div>
       <div class="info-box-body"><p style="margin:0;font-size:.88rem">Se analiza el comportamiento asintótico y empírico de algoritmos de ordenamiento y búsqueda (<b>Lineal</b> y <b>Binaria</b>) sobre <b>embarcaciones y capturas</b>, contrastando tiempo en nanosegundos, comparaciones, intercambios e iteraciones en conjuntos de 15,000 y 30,000 registros o archivos externos.</p></div>
      </div>
     </div>
    </div>
    <div class="resumen-grid">
     <div class="mini-card"><small>Datasets</small><strong>15000.xlsx · 30000.xlsx · .xlsx/.csv/.txt</strong></div>
     <div class="mini-card"><small>Estado en Memoria RAM</small><strong>{{ '🟢 Cargado (' ~ "{:,}".format(n_datos) ~ ' regs.)' if cargado else '⚪ Pendiente de carga' }}</strong></div>
     <div class="mini-card"><small>Disparador de Ordenación</small><strong>{{ '🟢 Activo (' ~ u.metodo ~ ')' if orden_activo else '💤 En reposo' }}</strong></div>
     <div class="mini-card"><small>Mecánica de Búsqueda</small><strong>{{ '🔎 ' ~ busqueda if busqueda != '—' else '⏸️ Apagada' }}</strong></div>
    </div>
   </div>
  </section>

  <section id="sec-carga" class="seccion-panel">
   <div class="tarjeta-seccion">
    <h2>📥 1. Carga de Datos y Estructura en Memoria RAM</h2>

    {% if not cargado %}
    <div class="info">⚠️ <b>Base de datos inactiva:</b> Elige un archivo del proyecto (15,000 o 30,000 registros) o sube un archivo local (<code>.xlsx</code>, <code>.csv</code>, <code>.txt</code>).</div>
    {% else %}
    <div class="carga-exito-banner">
     <div class="carga-exito-top">
      <div class="carga-exito-titulo">
       <span class="carga-exito-icono">✓</span>
       <div>
        <div>¡Registros cargados y listos en memoria RAM!</div>
        <p class="carga-exito-sub">Se incorporaron <b>{{ "{:,}".format(n_datos) }}</b> registros en <b>{{ "{:,}".format(ns_carga) }}</b> ns (<b>{{ "%.6f"|format(ns_carga / 1e9) }}</b> s) y ya puedes ordenarlos o buscar en ellos.</p>
       </div>
      </div>
      <span class="carga-exito-badge">🟢 RAM ACTIVA · {{ estructura_campos|length }} COLUMNAS</span>
     </div>
     {% if meta_archivo %}
     <div class="resumen-grid" style="margin-top:8px;padding-top:10px;border-top:1px solid rgba(16,185,129,.28)">
      <div class="mini-card"><small>Nombre de archivo</small><strong>{{ meta_archivo.nombre }}</strong></div>
      <div class="mini-card"><small>Tamaño</small><strong>{{ meta_archivo.tamano }}</strong></div>
      <div class="mini-card"><small>Origen</small><strong>{{ meta_archivo.origen }}</strong></div>
      <div class="mini-card"><small>Registros cargados</small><strong>{{ "{:,}".format(n_datos) }}</strong></div>
     </div>
     {% endif %}
    </div>
    {% endif %}

    <div class="bloque">
     <div class="bloque-t"><span class="chip">📁 Opción 1: Archivo del proyecto</span></div>
     <form method="post" action="{{ url_for('cargar') }}" style="display:flex;gap:10px;flex-wrap:wrap;align-items:center">
      <select name="cantidad">
       <option value="15000">15,000 registros (15000.xlsx)</option>
       <option value="30000" selected>30,000 registros (30000.xlsx)</option>
      </select>
      <button>📥 Cargar registros</button>
     </form>
    </div>

    <div class="bloque">
     <div class="bloque-t"><span class="chip">⬆️ Opción 2: Subir archivo local (.xlsx / .csv / .txt)</span></div>
     <form method="post" action="{{ url_for('subir') }}" enctype="multipart/form-data" style="display:flex;gap:10px;flex-wrap:wrap;align-items:center">
      <input type="file" name="archivo" accept=".xlsx,.csv,.txt" required>
      <button>⬆️ Subir y validar</button>
     </form>
     {% if error_carga %}
     <div class="err err-opcion2" id="err-opcion2-box" data-sonido="error">
      <button type="button" class="err-cerrar" title="Cerrar error" aria-label="Cerrar error" onclick="cerrarErrorCarga(this)">✕</button>
      {{ error_carga }}
     </div>
     {% endif %}
    </div>

    <div class="bloque">
     <div class="bloque-t"><span class="chip">🧩 Estructura de Campos Clave y Complemento ({{ estructura_campos|length }} campos)</span></div>
     <div class="wrap wrap-10-campos">
      <table>
       <thead><tr><th>#</th><th>Campo</th><th>Clasificación</th><th>Origen</th><th>Descripción</th></tr></thead>
       <tbody>
        {% for ec in estructura_campos %}
        <tr>
         <td><b>{{ loop.index }}</b></td>
         <td><code>{{ ec.campo }}</code></td>
         <td><b>{{ ec.rol }}</b></td>
         <td>{{ ec.origen }}</td>
         <td>{{ ec.descripcion }}</td>
        </tr>
        {% endfor %}
       </tbody>
      </table>
     </div>
    </div>

    {% if cargado %}
     <form method="post" action="{{ url_for('alternar_carga') }}" style="display:flex;gap:10px;flex-wrap:wrap;align-items:center">
      {{ selector_muestra(n_datos) }}
      <button type="submit" name="accion" value="toggle">{{ 'Ocultar vista previa' if ver_carga else '📄 Mostrar primeros y últimos registros' }}</button>
     </form>
     {% if ver_carga %}
     <div class="bloque"><div class="bloque-t"><span class="chip">🔼 Primeros {{ primeros|length }} registros</span><span class="rango">1 al {{ primeros|length }} de {{ "{:,}".format(n_datos) }}</span></div>{{ tabla(primeros, 't_prim', true) }}</div>
     <div class="separador">⋯</div>
     <div class="bloque"><div class="bloque-t"><span class="chip">🔽 Últimos {{ ultimos|length }} registros</span><span class="rango">Últimos {{ ultimos|length }} de {{ "{:,}".format(n_datos) }}</span></div>{{ tabla(ultimos, 't_ult', true) }}</div>
     {% endif %}
    {% endif %}
   </div>
  </section>

  <section id="sec-ordenacion" class="seccion-panel">
   <div class="tarjeta-seccion">
    <h2>⚡ 2. Módulo de Ordenación Aleatoria y Benchmarking</h2>
    <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center">
     <form method="post" action="{{ url_for('reordenar') }}">
      <button style="background:linear-gradient(135deg,#059669,#10b981);color:#fff;border:none">🎲 Ejecutar ordenación (Sorteo aleatorio)</button>
     </form>
     <form method="post" action="{{ url_for('alternar_ordenamiento') }}">
      {% if not orden_activo %}<button>🟢 Encender disparador</button>
      {% else %}<button class="rojo">🔴 Apagar disparador</button>{% endif %}
     </form>
    </div>

    {% if orden_activo and u is defined and ord_primeros is defined %}
     <div class="metodo-sorteado-card">
      <div class="metodo-sorteado-top">
       <div>
        <div class="metodo-sorteado-label">🎲 Método que te tocó en este sorteo</div>
        <div class="metodo-sorteado-nombre">{{ u.metodo }}</div>
       </div>
       <span class="metodo-badge-tocado">✓ ASIGNADO · CAMPO {{ u.campo }} ({{ nombre_campo }})</span>
      </div>
      <div class="metricas-compactas">
       <div class="mini-card"><small>Campo Clave</small><strong>#{{ u.campo }} · <code>{{ nombre_campo }}</code></strong></div>
       <div class="mini-card"><small>Tiempo</small><strong>{{ "{:,}".format(u.ns) }} ns ({{ "%.4f"|format(u.ns / 1e9) }} s)</strong></div>
       <div class="mini-card"><small>Comparaciones</small><strong>{{ "{:,}".format(u.comp) if u.comp is not none else "—" }}</strong></div>
       <div class="mini-card"><small>Intercambios</small><strong>{{ "{:,}".format(u.mov) if u.mov is not none else "—" }}</strong></div>
      </div>
      <div class="progreso-wrap"><div class="progreso-bar" data-progreso="100"></div></div>
     </div>

     <div class="ok" style="padding:8px 12px;font-size:.84rem;margin:6px 0">
      <span>{{ msg_orden }} ({{ 'Solo en sesión de invitado' if es_invitado else 'Guardado en bitácora y BD' }})</span>
     </div>

     {% if simulacion_json and simulacion_json != '[]' %}
     <div class="sim-card">
      <div class="sim-head">
       <div class="sim-titulo">
        <span>Proceso de Ordenamiento</span>
        <span>·</span>
        <span class="sim-titulo-metodo">{{ simulacion_metodo or u.metodo }}</span>
       </div>
       <div class="sim-head-der">
        <span class="sim-estado-badge" id="sim-estado-badge">⏸ PAUSADO</span>
        <button type="button" class="sim-ayuda-btn" onclick="simAyuda()">¿Cómo funciona?</button>
       </div>
      </div>
      <div class="sim-ayuda oculto" id="sim-ayuda">
       Cada tarjeta marina muestra un registro de muestra del campo clave <code>{{ nombre_campo }}</code>. En cada paso se ubica el menor elemento restante en su posición ordenada con transición fluida hasta dejar toda la fila ordenada de menor a mayor.
      </div>
      <div class="sim-stage">
       <div class="sim-pecera" id="sim-escena"></div>
       <div class="sim-base"></div>
      </div>
      <div class="sim-ctrl">
       <button type="button" onclick="simIr(0, false)" title="Inicio">⏮</button>
       <button type="button" onclick="simPaso(-1)" title="Paso anterior">◀</button>
       <button type="button" class="principal" id="sim-play" onclick="simPlay()" title="Reproducir / Pausar">▶</button>
       <button type="button" onclick="simPaso(1)" title="Paso siguiente">▶</button>
       <button type="button" onclick="simIr(window.simPasos.length - 1, true)" title="Final">⏭</button>
       <button type="button" class="bucle-btn" id="sim-bucle" onclick="simToggleBucle()" title="Activar o desactivar bucle">🔁 Bucle: OFF</button>
       <select class="sim-vel-sel" onchange="simCambiarVel(this.value)" title="Velocidad de reproducción">
        <option value="0.5">0.5x</option>
        <option value="1" selected>1x</option>
        <option value="1.5">1.5x</option>
        <option value="2">2x</option>
       </select>
      </div>
      <input type="range" id="sim-slider" class="sim-slider" min="0" max="0" value="0" oninput="simDetener(); simIr(+this.value, true)">
      <div class="sim-meta-pie">
       <span class="sim-paso" id="sim-paso"></span>
       <span class="sim-texto" id="sim-texto"></span>
      </div>
      <script type="application/json" id="sim-datos">{{ simulacion_json|safe }}</script>
     </div>
     {% endif %}

     <div class="bloque" id="visor-registros-ordenacion" style="margin:8px 0">
      <div class="bloque-t">
       <span class="chip">👁️ Visor de Registros (Mismo Apartado)</span>
       <span class="rango">
        {% if ver_no_ordenados and ver_ordenados %}Mostrando ORDENADOS y NO ORDENADOS
        {% elif ver_ordenados %}Mostrando ORDENADOS
        {% elif ver_no_ordenados %}Mostrando NO ORDENADOS
        {% else %}Pulsa un botón para mostrar registros aquí mismo{% endif %}
       </span>
      </div>

      <form method="post" action="{{ url_for('alternar_orden') }}" style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin:6px 0 10px">
       {{ selector_muestra(n_datos) }}
       <button type="submit" name="accion_vista" value="ordenados" class="sm"
        style="{{ 'background:linear-gradient(135deg,#059669,#10b981);color:#ffffff;border-color:#10b981' if ver_ordenados else '' }}">
        {{ '✓ Ocultar ORDENADOS' if ver_ordenados else '📊 Mostrar registros ORDENADOS' }}
       </button>
       <button type="submit" name="accion_vista" value="no_ordenados" class="sm"
        style="{{ 'background:linear-gradient(135deg,#0284c7,#38bdf8);color:#06101f;border-color:var(--acento)' if ver_no_ordenados else '' }}">
        {{ '✓ Ocultar NO ORDENADOS' if ver_no_ordenados else '📋 Mostrar registros NO ORDENADOS' }}
       </button>
      </form>

      {% set secuencia_vistas = orden_vistas if orden_vistas else (
          (['ordenados'] if ver_ordenados else []) + (['no_ordenados'] if ver_no_ordenados else [])
      ) %}

      {% if ver_no_ordenados or ver_ordenados %}
      <div style="display:flex;flex-direction:column;gap:10px">
       {% for vista in secuencia_vistas %}
        {% if vista == 'ordenados' and ver_ordenados %}
         <div class="bloque" style="margin:0">
          <div class="bloque-t">
           <span class="chip">🔼 Ordenados — Primeros ({{ ord_primeros|length }})</span>
           <span class="rango">1 al {{ ord_primeros|length }} de {{ "{:,}".format(n_datos) }}</span>
          </div>
          {{ tabla(ord_primeros, 't_oprim', true) }}
         </div>
         <div class="bloque" style="margin:0">
          <div class="bloque-t">
           <span class="chip">🔽 Ordenados — Últimos ({{ ord_ultimos|length }})</span>
           <span class="rango">Últimos {{ ord_ultimos|length }} de {{ "{:,}".format(n_datos) }}</span>
          </div>
          {{ tabla(ord_ultimos, 't_oult', true) }}
         </div>
        {% elif vista == 'no_ordenados' and ver_no_ordenados %}
         <div class="bloque" style="margin:0">
          <div class="bloque-t">
           <span class="chip">📋 Datos Originales (NO ORDENADOS · {{ orig_primeros|length }})</span>
           <span class="rango">1 al {{ orig_primeros|length }} de {{ "{:,}".format(n_datos) }}</span>
          </div>
          {{ tabla(orig_primeros, 't_orig', true) }}
         </div>
        {% endif %}
       {% endfor %}
      </div>
      {% endif %}
     </div>
    {% else %}
     <div class="info">💤 El disparador se encuentra apagado. Pulsa <b>Ejecutar ordenación</b> o <b>Encender disparador</b> para sortear qué método te toca y ordenar.</div>
    {% endif %}

    <div class="bloque" style="margin-top:8px">
     <div class="bloque-t">
      <span class="chip">📚 Todos los Métodos Disponibles ({{ total_metodos_orden }})</span>
      <span class="rango">{% if orden_activo and u is defined %}Te tocó: <b>{{ u.metodo }}</b>{% else %}Aún no se ha sorteado método{% endif %}</span>
     </div>
     <div class="catalogo-metodos-grid">
      {% for grp in catalogo_ordenacion %}
      <div class="campo-metodos-box">
       <div class="campo-metodos-head">
        <strong>C{{ grp.campo_num }} · <code>{{ grp.campo_nombre }}</code></strong>
        <span>{{ grp.tipo_dato }}</span>
       </div>
       <div class="lista-pildoras-metodos">
        {% for item in grp.metodos %}
        <div class="metodo-item-pill {{ 'actual' if item.es_actual else '' }}">
         <div style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap">
          <b>{{ item.metodo }}</b>
          {% if item.es_actual %}<span class="metodo-item-tag" style="margin-left:5px">★ Te tocó</span>{% endif %}
         </div>
         <span class="metodo-item-conteo">{{ item.veces }}x</span>
        </div>
        {% endfor %}
       </div>
      </div>
      {% endfor %}
     </div>
    </div>
   </div>
  </section>

  <section id="sec-busqueda" class="seccion-panel">
   <div class="tarjeta-seccion">
    <h2>🔎 3. Módulo de Búsqueda Aleatoria (Binaria y Lineal)</h2>
    <div style="display:flex;gap:10px;flex-wrap:wrap;align-items:center">
     <form method="post" action="{{ url_for('alternar_disparador_busqueda') }}">
      {% if busqueda == '—' %}<button style="background:linear-gradient(135deg,#059669,#10b981);color:#fff;border:none">🟢 Encender disparador de búsqueda</button>
      {% else %}<button class="rojo">🔴 Apagar disparador de búsqueda</button>{% endif %}
     </form>
     <form method="post" action="{{ url_for('resortear') }}"><button>🎲 Nuevo sorteo aleatorio (Lineal / Binaria)</button></form>
    </div>
    <div class="info">🎲 Selección aleatoria activa: <b>{{ busqueda }}</b></div>
    {% if busqueda == 'Binaria' and not orden_activo %}
     <div class="err">🔒 Búsqueda Binaria bloqueada: Activa primero el ordenamiento en Ordenación o realiza un nuevo sorteo.</div>
    {% elif busqueda != '—' %}
     {% if busqueda == 'Binaria' and nombre_campo is defined %}<p><b>[VALIDACIÓN]</b> Campo clave del ordenamiento: <b>[{{ nombre_campo }}]</b> &bull; Arreglo ordenado listo.</p>{% endif %}
     <form method="post" action="{{ url_for('buscar') }}" style="display:flex;gap:10px;flex-wrap:wrap;align-items:center;margin-top:10px">
      {% if busqueda == 'Lineal' %}<select name="campo">{% for c in columnas %}<option value="{{ loop.index0 }}" {{ 'selected' if loop.index0 == campo_sel }}>{{ c }}</option>{% endfor %}</select>{% endif %}
      <input type="text" name="dato" placeholder="Ingresa el valor exacto a buscar..." required>
      <button>🔍 Ejecutar búsqueda</button>
     </form>
    {% endif %}
    {% if error %}<div class="err">{{ error }}</div>{% endif %}
    {% if r %}
     <div class="resumen-grid" style="margin-top:10px;margin-bottom:10px;padding-top:0;border-top:none">
      <div class="mini-card"><small>Tiempo de ejecución</small><strong>{{ "{:,}".format(r.ns) }} ns</strong></div>
      <div class="mini-card"><small>Comparaciones</small><strong>{{ "{:,}".format(r.comp) }}</strong></div>
      <div class="mini-card"><small>Iteraciones</small><strong>{{ "{:,}".format(r.iteraciones) }}</strong></div>
      <div class="mini-card"><small>Posición en arreglo</small><strong>{{ ('Índice #' ~ r.pos_idx) if r.pos_idx is not none else 'No localizado' }}</strong></div>
     </div>
     <div class="bloque">
      <div class="bloque-t"><span class="chip">📍 Recorrido / Posición en el Arreglo</span><span class="rango">{{ r.pos_pct }}% del arreglo</span></div>
      <div class="pos-track">
       <div class="progreso-bar" data-progreso="{{ r.pos_pct }}"></div>
       {% if r.pos_idx is not none %}<div class="pos-marker" style="left:{{ r.pos_pct }}%"></div>{% endif %}
      </div>
     </div>
     <div class="ok">{{ r.msg }} (Registrado en bitacora_busqueda.txt)</div>
     {% if r.n > 0 %}
      <div class="info">🎯 <b>Registro encontrado:</b> <b>{{ "{:,}".format(r.n) }}</b> coincidencia(s) para <b>'{{ r.dato }}'</b> (Primera coincidencia en posición <b>#{{ r.pos_idx }}</b>: <code>{{ r.primer_fila }}</code>).</div>
      <form method="post" action="{{ url_for('alternar_busqueda') }}" style="display:flex;gap:10px;flex-wrap:wrap;align-items:center;margin:8px 0">
       {{ selector_muestra(r.n, modo_muestra_busqueda, cant_muestra_busqueda) }}
       {% if r.n > 1 %}
       <button type="submit" name="accion" value="toggle_todos" class="sm">{{ '🔽 Usar cantidad seleccionada' if ver_todos_busqueda else '📄 Mostrar todos (' ~ "{:,}".format(r.n) ~ ')' }}</button>
       {% endif %}
      </form>
      {% set filas_busqueda = r.tabla_completa if ver_todos_busqueda else r.tabla_completa[:cant_muestra_busqueda] %}
      <div class="bloque">
       <div class="bloque-t">
        <span class="chip">📋 Coincidencias mostradas ({{ filas_busqueda|length }})</span>
        <span class="rango">{{ 'Todos (' ~ "{:,}".format(r.n) ~ ')' if ver_todos_busqueda else ('1 al ' ~ filas_busqueda|length ~ ' de ' ~ "{:,}".format(r.n)) }}</span>
       </div>
       {{ tabla(filas_busqueda, 't_res', true) }}
      </div>
     {% else %}<div class="warn">⚠️ Sin coincidencias para '{{ r.dato }}'.</div>{% endif %}
    {% endif %}
   </div>
  </section>

  <section id="sec-reportes" class="seccion-panel">
   <div class="tarjeta-seccion">
    <div class="alfa-head-bar">
     <h2 style="margin:0;border:none;padding:0">📊 4. Reportes, Benchmarking y Análisis Comparativo ({{ historial_sesion|length }} en sesión)</h2>
    </div>

    <div class="rep-tabs">
     <button type="button" class="rep-tab-btn" data-rep="ordenamiento" onclick="mostrarSubtabReportes('ordenamiento')">Benchmarking de Ordenamiento</button>
     <button type="button" class="rep-tab-btn" data-rep="busqueda" onclick="mostrarSubtabReportes('busqueda')">Benchmarking de Búsqueda</button>
     <button type="button" class="rep-tab-btn activa" data-rep="comparativo" onclick="mostrarSubtabReportes('comparativo')">Análisis Comparativo</button>
    </div>

    <div id="rep-tab-ordenamiento" class="rep-subpanel">
     {% if es_invitado %}<div class="warn">⚠️ Estás en modo invitado: este historial es temporal y no se guarda en la base de datos.</div>{% endif %}
     {% if historial_sesion %}
     <div class="wrap"><table>
     <tr><th>Ejecución #</th><th>Campo Clave</th><th>Nombre del Campo</th><th>Método</th><th>Tiempo (ns)</th><th>Comparaciones</th><th>Intercambios</th><th>Fecha y Hora</th></tr>
     {% for h in historial_sesion %}<tr><td><b>#{{ h.n }}</b></td><td>{{ h.campo }}</td><td>{{ h.nombre }}</td><td>{{ h.metodo }}</td><td><code>{{ "{:,}".format(h.ns) }} ns</code></td><td>{{ "{:,}".format(h.comp) if h.comp is not none else "—" }}</td><td>{{ "{:,}".format(h.mov) if h.mov is not none else "—" }}</td><td>{{ h.creado }}</td></tr>{% endfor %}
     </table></div>
     {% else %}<div class="info">ℹ️ Todavía no se registran ejecuciones de ordenamiento en esta sesión.</div>{% endif %}
    </div>

    <div id="rep-tab-busqueda" class="rep-subpanel">
     {% if historial_busquedas %}
     <div style="display:flex;justify-content:flex-end;margin-bottom:8px">
      <form method="post" action="{{ url_for('limpiar_busqueda') }}" onsubmit="return confirm('¿Reiniciar el historial de benchmarking de búsqueda de esta sesión?')">
       <button class="rojo sm">🔄 Reiniciar benchmarking de búsqueda</button>
      </form>
     </div>
     <div class="wrap"><table>
     <tr><th>Búsqueda #</th><th>Mecánica</th><th>Campo</th><th>Dato Buscado</th><th>Coincidencias</th><th>Tiempo (ns)</th><th>Comparaciones</th><th>Iteraciones</th></tr>
     {% for b in historial_busquedas %}<tr><td><b>#{{ b.n }}</b></td><td>{{ b.metodo }}</td><td>{{ b.campo }}</td><td><code>{{ b.dato }}</code></td><td>{{ "{:,}".format(b.coincidencias) }}</td><td><code>{{ "{:,}".format(b.ns) }} ns</code></td><td>{{ "{:,}".format(b.comp) }}</td><td>{{ "{:,}".format(b.iteraciones) }}</td></tr>{% endfor %}
     </table></div>
     {% else %}<div class="info">ℹ️ Todavía no se registran búsquedas en esta sesión. Ve a <b>Búsqueda</b> para ejecutar una consulta.</div>{% endif %}
    </div>

    <div id="rep-tab-comparativo" class="rep-subpanel activa">
     <div class="comp-banner">Análisis Comparativo por los 3 Campos Clave</div>
     <div class="wrap comp-table-wrap">
      <table class="comp-table">
       <thead>
        <tr>
         <th>CAMPO CLAVE</th>
         <th>TIPO DE DATO</th>
         <th>MÉTODO DE ORDENAMIENTO</th>
         <th>TIEMPO (s)</th>
         <th>COMPARACIONES</th>
         <th>INTERCAMBIOS</th>
        </tr>
       </thead>
       <tbody>
        {% for f in comparativa_campos %}
        <tr>
         <td><b>{{ f.campo }}</b></td>
         <td>{{ f.tipo_dato }}</td>
         <td>{{ f.metodo }}</td>
         <td>{{ f.tiempo_txt }}</td>
         <td>{{ f.comp_txt }}</td>
         <td>{{ f.mov_txt }}</td>
        </tr>
        {% endfor %}
       </tbody>
      </table>
     </div>

     <div class="comp-graf-box">
      <div class="comp-banner" style="border-radius:0;border-left:none;border-right:none;border-top:none">Comparación Gráfica por Campo Clave y Método</div>
      <div class="comp-graf-body">
       {% for f in comparativa_campos %}
       <div class="comp-bar-row">
        {% if f.activo %}
         <span class="comp-bar-fill" style="width:{{ f.barra_pct if f.barra_pct >= 18 else 18 }}%">{{ f.etiqueta_grafica }}</span>
        {% else %}
         <span class="comp-bar-empty">{{ f.etiqueta_grafica }}</span>
        {% endif %}
       </div>
       {% endfor %}
      </div>
     </div>
    </div>

    <h3 style="margin-top:1.2rem;color:var(--titulo)">📁 Descarga de Archivos de Bitácora (Sesión actual)</h3>
    <div style="display:flex;gap:10px;flex-wrap:wrap;margin-top:8px">
    {% for nombre, existe in archivos %}
     {% if existe %}<a class="btn" href="{{ url_for('descargar', nombre=nombre) }}">⬇️ Descargar {{ nombre }}</a>
     {% else %}<span style="opacity:.6;padding:8px 12px;border:1px dashed var(--borde);border-radius:8px">⏳ {{ nombre }}: pendiente</span>{% endif %}
    {% endfor %}
    </div>
   </div>
  </section>

  <section id="sec-alfa" class="seccion-panel">
   <div class="tarjeta-seccion">
    <div class="alfa-head-bar">
     <h2 style="margin:0;border:none;padding:0">∑ 5. Método Alfa Dual (Alfa Usuario vs. Alfa General)</h2>
     {% if historial_sesion %}
     <form method="post" action="{{ url_for('limpiar_alfa') }}" onsubmit="return confirm('¿Reiniciar el Alfa de Usuario? El acumulado Alfa General no se verá afectado.')">
      <button class="rojo sm">🔄 Reiniciar Alfa del Usuario</button>
     </form>
     {% endif %}
    </div>
    <hr style="border:none;border-top:1px solid var(--borde);margin:8px 0 12px">

    <div class="alfa-grid">
     <div class="alfa-col">
      <div class="alfa-col-title">
       <div>Alfa Usuario ({{ usuario }})</div>
       {% if es_invitado and usuario != 'Invitado' %}<div style="font-size:.76rem;font-weight:700;opacity:.78;margin-top:2px">Invitado</div>{% endif %}
      </div>
      {% for item in alfa_sesion %}
      <div class="alfa-item">
       <div class="alfa-item-top">
        <span class="alfa-metodo">{{ item.metodo }}</span>
        <span class="alfa-sel">{{ item.selecciones }} selecciones</span>
       </div>
       <div class="alfa-campo">{{ item.campo_desc }}</div>
       <div class="alfa-track">
        {% if item.pct > 0 %}
         <span class="alfa-fill {{ 'es-alfa' if item.es_alfa else '' }}" style="width:{{ item.pct if item.pct >= 12 else 12 }}%">{{ '★ ALFA · ' if item.es_alfa else '' }}{{ item.pct }} %</span>
        {% else %}
         <span class="alfa-fill cero">0 %</span>
        {% endif %}
       </div>
      </div>
      {% endfor %}
      <div class="wrap" style="max-height:220px;margin-top:10px">
       <table>
        <thead><tr><th>Método</th><th>Selecciones</th><th>%</th></tr></thead>
        <tbody>
         {% for item in alfa_sesion %}
         <tr><td><b>{{ item.metodo }}</b></td><td>{{ item.selecciones }}</td><td>{{ item.pct }}%</td></tr>
         {% endfor %}
        </tbody>
       </table>
      </div>
     </div>

     <div class="alfa-col">
      <div class="alfa-col-title">Alfa General (Acumulado Global)</div>
      {% for item in alfa_general %}
      <div class="alfa-item">
       <div class="alfa-item-top">
        <span class="alfa-metodo">{{ item.metodo }}</span>
        <span class="alfa-sel">{{ item.selecciones }} selecciones</span>
       </div>
       <div class="alfa-campo">{{ item.campo_desc }}</div>
       <div class="alfa-track">
        {% if item.pct > 0 %}
         <span class="alfa-fill {{ 'es-alfa' if item.es_alfa else '' }}" style="width:{{ item.pct if item.pct >= 12 else 12 }}%">{{ '★ ALFA · ' if item.es_alfa else '' }}{{ item.pct }} %</span>
        {% else %}
         <span class="alfa-fill cero">0 %</span>
        {% endif %}
       </div>
      </div>
      {% endfor %}
      <div class="wrap" style="max-height:220px;margin-top:10px">
       <table>
        <thead><tr><th>Método</th><th>Selecciones</th><th>%</th></tr></thead>
        <tbody>
         {% for item in alfa_general %}
         <tr><td><b>{{ item.metodo }}</b></td><td>{{ item.selecciones }}</td><td>{{ item.pct }}%</td></tr>
         {% endfor %}
        </tbody>
       </table>
      </div>
     </div>
    </div>
   </div>
  </section>

  <section id="sec-fuentes" class="seccion-panel">
   <div class="tarjeta-seccion">
    <h2>📄 6. Fuentes APA, Recursos, Herramientas e IA Utilizada</h2>
    <div class="info-box" style="margin:12px 0 14px">
     <div class="info-box-head"><span>📚 Referencias Bibliográficas en Formato APA (7.ª ed.)</span></div>
     <div class="info-box-body">
      <ul class="check-list">
       <li><span class="check-icon">1</span><span>Comisión Nacional de Acuacultura y Pesca. (2024). <i>Anuario estadístico de acuacultura y pesca 2024</i>. Secretaría de Agricultura y Desarrollo Rural. www.gob.mx</span></li>
       <li><span class="check-icon">2</span><span>Cormen, T. H., Leiserson, C. E., Rivest, R. L., y Stein, C. (2022). <i>Introduction to algorithms</i> (4.ª ed.). MIT Press.</span></li>
       <li><span class="check-icon">3</span><span>Gobierno de México. (s. f.). <i>Datos Abiertos México: Catálogo de datos abiertos del Gobierno Federal</i>. datos.gob.mx</span></li>
       <li><span class="check-icon">4</span><span>Instituto Mexicano de Investigación en Pesca y Acuacultura Sustentables. (2025). <i>Carta Nacional Pesquera</i>. Diario Oficial de la Federación; Secretaría de Agricultura y Desarrollo Rural.</span></li>
       <li><span class="check-icon">5</span><span>Knuth, D. E. (1998). <i>The art of computer programming: Vol. 3. Sorting and searching</i> (2.ª ed.). Addison-Wesley.</span></li>
       <li><span class="check-icon">6</span><span>Sedgewick, R., y Wayne, K. (2011). <i>Algorithms</i> (4.ª ed.). Addison-Wesley.</span></li>
       <li><span class="check-icon">7</span><span>Servicio de Información Agroalimentaria y Pesquera. (s. f.). <i>Portal oficial del Servicio de Información Agroalimentaria y Pesquera</i>. Secretaría de Agricultura y Desarrollo Rural. www.gob.mx</span></li>
      </ul>
     </div>
    </div>

    <div class="bloque">
     <div class="bloque-t"><span class="chip">🧰 Declaración de Recursos, Herramientas e IA Utilizada</span></div>
     <div class="wrap" style="max-height:260px">
      <table>
       <thead><tr><th>Rubro</th><th>Herramienta / Recurso</th><th>Aplicación Concreta en el Proyecto</th></tr></thead>
       <tbody>
        <tr><td><b>Desarrolladores</b></td><td>Ian Muñoz-Hector Muñoz · Licenciatura en Informática</td><td>Desarrollo, pruebas, análisis de resultados y documentación del Proyecto 4.</td></tr>
        <tr><td><b>Diseño UI/UX</b></td><td>CSS Variables, Plus Jakarta Sans, SVG y diseño responsivo</td><td>Interfaz con menú lateral fijo, menú de perfil, temas visuales, tablas filtrables y gráficas de barras.</td></tr>
        <tr><td><b>Desarrollo</b></td><td>Python 3, Flask, SQLite3, Werkzeug y módulo <code>algoritmos</code></td><td>Enrutamiento web, autenticación, sesiones, persistencia en <code>usuarios.db</code> y ejecución de algoritmos.</td></tr>
        <tr><td><b>Inteligencia Artificial</b></td><td>Claude (Anthropic) y Gemini (Google)</td><td>Apoyo en diseño de interfaz, estructuración de código, depuración y alineación a criterios de evaluación.</td></tr>
        <tr><td><b>Fuente de Datos</b></td><td>Datasets <code>15000.xlsx</code> / <code>30000.xlsx</code> y archivos locales (<code>.xlsx</code>, <code>.csv</code>, <code>.txt</code>)</td><td>Registros de captura marítima ribereña y de alta mar para pruebas de ordenación, búsqueda y benchmarking.</td></tr>
       </tbody>
      </table>
     </div>
    </div>

    <form method="post" action="{{ url_for('eliminar') }}" onsubmit="return confirm('¿Limpiar memoria RAM de esta sesión? (Tu historial en base de datos se conservará)')">
     <button class="rojo">🗑️ Limpiar memoria RAM y reiniciar espacio de trabajo</button>
    </form>
   </div>
  </section>
 </main>
 <footer class="pie-pagina"><p>Proyecto 4 · <b>Desarrolladores:</b> Ian Muñoz-Hector Muñoz · Licenciatura en Informática · <b>IAs utilizadas:</b> Claude (Anthropic) y Gemini (Google).</p></footer>
</div>
</body></html>
"""


@app.get("/")
def inicio():
    with g.lock:
        if not ST.get("_mostrar"):
            reiniciar_total()
        ST["_mostrar"] = False
        cargado = ST.get("cargado", False)
        historial_sesion = ST.get("historial_sesion", [])
        historial_busquedas = ST.get("historial_busquedas", [])
        es_inv = g.get("es_invitado", False)
        err_carga = ST.get("error_carga")

        registros_generales = [
            {"metodo": f["metodo"]}
            for f in _consulta("SELECT metodo FROM ejecuciones", todos=True)
        ]
        with SESIONES_LOCK:
            registros_generales += [{"metodo": m} for m in EJECUCIONES_INVITADOS]

        alfa_sesion, _ = _construir_tarjetas_alfa(historial_sesion)
        alfa_general, _ = _construir_tarjetas_alfa(registros_generales)
        comparativa_campos = _construir_comparativa_campos(ST.get("bench_campos"), historial_sesion)

        u_db = usuario_por_id(g.uid)
        correo_usuario = u_db["correo"] if u_db and u_db["correo"] else "No registrado"
        creado_usuario = fmt_fecha(u_db["creado"]) if u_db and u_db["creado"] else "—"
        cant_m = ST.get("cant_muestra", 30)
        modo_m = ST.get("modo_muestra", "30")
        cant_m_busq = ST.get("cant_muestra_busqueda", cant_m)
        modo_m_busq = ST.get("modo_muestra_busqueda", "custom")

        mensajes_top = [
            (cat, m) for cat, m in get_flashed_messages(with_categories=True)
            if not (cat == "err" and err_carga and m == err_carga)
        ]

        orden_activo = ST.get("orden_activo", False)
        ultimo_info = ST.get("ultimo") if orden_activo else None
        metodo_actual = ultimo_info.get("metodo") if ultimo_info else None
        catalogo_ordenacion, total_metodos_orden = _construir_catalogo_ordenacion(
            metodo_actual=metodo_actual,
            historial_sesion=historial_sesion,
        )

        ctx = dict(
            proyecto_titulo=PROYECTO_TITULO, cargado=cargado, columnas=alg.COLUMNAS,
            estructura_campos=ESTRUCTURA_CAMPOS, meta_archivo=ST.get("meta_archivo"),
            cant_muestra=cant_m, modo_muestra=modo_m,
            cant_muestra_busqueda=cant_m_busq, modo_muestra_busqueda=modo_m_busq,
            usuario=g.usuario, correo_usuario=correo_usuario, creado_usuario=creado_usuario,
            es_admin=g.es_admin, es_invitado=es_inv,
            ver_carga=ST.get("ver_carga", False),
            ver_no_ordenados=ST.get("ver_no_ordenados", False),
            ver_ordenados=ST.get("ver_ordenados", False),
            orden_vistas=ST.get("orden_vistas", []),
            ver_todos_busqueda=ST.get("ver_todos_busqueda", False),
            historial_sesion=historial_sesion, historial_busquedas=historial_busquedas,
            comparativa_campos=comparativa_campos,
            catalogo_ordenacion=catalogo_ordenacion, total_metodos_orden=total_metodos_orden,
            alfa_sesion=alfa_sesion, alfa_general=alfa_general,
            campo_sel=ST.get("campo_sel", 0),
            error=ST.get("error"), error_carga=err_carga, r=ST.get("resultado"),
            busqueda=ST.get("busqueda", "—"), orden_activo=orden_activo,
            archivos=[(n, (g.carpeta / n).exists()) for n in
                      (alg.BITACORA_ORDENACION, alg.BITACORA_BUSQUEDA, alg.REGISTROS_ORDENADOS)],
            mensajes=mensajes_top
        )
        sim = ST.get("simulacion", [])
        ctx["simulacion_json"] = json.dumps(sim, ensure_ascii=False).replace("</", "<\\/")
        ctx["simulacion_metodo"] = ST.get("simulacion_metodo", "")
        if cargado:
            datos = ST["datos"]
            ctx.update(n_datos=len(datos), ns_carga=ST["ns_carga"],
                       primeros=datos[:cant_m], ultimos=datos[-cant_m:])
        if orden_activo and ST.get("ultimo") and ST.get("ordenado") is not None:
            ordenado, u = ST["ordenado"], ST["ultimo"]
            orig = ST.get("datos", [])
            ctx.update(u=u, nombre_campo=NOMBRES_CAMPO[u["campo"]], msg_orden=ST.get("msg_orden", ""),
                       orig_primeros=orig[:cant_m], ord_primeros=ordenado[:cant_m],
                       ord_ultimos=ordenado[-cant_m:])
        return render_template_string(PLANTILLA, **ctx)


@app.post("/limpiar_error_carga")
def limpiar_error_carga():
    with g.lock:
        ST["error_carga"] = None
    return ("", 204)


@app.post("/limpiar_alfa")
def limpiar_alfa():
    with g.lock:
        limpiar_alfa_sesion()
        flash("🧹 Se reinició el Alfa del Usuario en esta sesión. El Alfa General y Admin no se modificaron.", "ok")
    return redirect(url_for("inicio"))


@app.post("/limpiar_busqueda")
def limpiar_busqueda():
    with g.lock:
        ST["historial_busquedas"] = []
        flash("🧹 Se reinició el benchmarking de búsqueda en esta sesión.", "ok")
    return redirect(url_for("inicio"))


@app.post("/limpiar_sesion")
def limpiar_sesion():
    with g.lock:
        limpiar_ejecuciones_sesion()
        flash("🧹 Se eliminaron las ejecuciones y bitácoras de esta sesión. El registro en Admin se conserva.", "ok")
    return redirect(url_for("inicio"))


@app.post("/cargar")
def cargar():
    cantidad = _cantidad_pedida()
    ruta = RUTAS_EXCEL[cantidad]
    with g.lock:
        if not ruta.exists():
            msg = f"No se pudieron agregar los registros: No se encontró el archivo {ruta.name} en la carpeta del proyecto."
            ST["error_carga"] = msg
            flash(msg, "err")
            return redirect(url_for("inicio"))
        ST["error_carga"] = None
        cargar_registros(ruta, cantidad)
        flash(f"✅ Se cargaron {cantidad:,} registros desde {ruta.name}.", "ok")
    return redirect(url_for("inicio"))


@app.post("/subir")
def subir():
    archivo = request.files.get("archivo")
    with g.lock:
        if not archivo or not archivo.filename:
            msg = "No se pudieron agregar los registros: Selecciona un archivo .xlsx, .csv o .txt."
            ST["error_carga"] = msg
            flash(msg, "err")
            return redirect(url_for("inicio"))
        nombre_orig = archivo.filename
        ext = Path(nombre_orig).suffix.lower()
        if ext not in {".xlsx", ".csv", ".txt"}:
            msg = "No se pudieron agregar los registros: El formato debe ser .xlsx, .csv o .txt."
            ST["error_carga"] = msg
            flash(msg, "err")
            return redirect(url_for("inicio"))

        raw = archivo.read()
        tam_txt = _fmt_bytes(len(raw))
        problema = None
        datos, ns_carga = None, 0

        if ext == ".xlsx":
            tmp = g.carpeta / "subida_tmp.xlsx"
            tmp.write_bytes(raw)
            try:
                t0 = time.perf_counter_ns()
                encabezados, datos, ns_c = _extraer_encabezados_y_filas_xlsx(tmp)
                ns_carga = ns_c or (time.perf_counter_ns() - t0)
                problema = _validar_archivo_cargado(datos, encabezados=encabezados, ext=ext)
            except Exception:
                problema = "No se pudieron agregar los registros: No se pudo leer como un archivo Excel válido."
            finally:
                for _ in range(3):
                    try:
                        tmp.unlink(missing_ok=True)
                        break
                    except PermissionError:
                        time.sleep(0.05)
                    except Exception:
                        break
        else:
            sep = "," if ext == ".csv" else "\t"
            try:
                t0 = time.perf_counter_ns()
                encabezados, datos = _parsear_texto_plano(raw, sep)
                if ext == ".txt" and (
                    (datos and len(datos[0]) == 1 and "," in str(datos[0][0]))
                    or (encabezados and len(encabezados) == 1 and "," in encabezados[0])
                ):
                    encabezados, datos = _parsear_texto_plano(raw, ",")
                ns_carga = time.perf_counter_ns() - t0
                problema = _validar_archivo_cargado(datos, encabezados=encabezados, ext=ext)
            except Exception:
                etiqueta = ext.lstrip(".").upper()
                problema = f"No se pudieron agregar los registros: No se pudo interpretar el {etiqueta}."

        if problema:
            ST["error_carga"] = problema
            flash(problema, "err")
            return redirect(url_for("inicio"))

        ST["error_carga"] = None
        meta = {
            "nombre": nombre_orig,
            "tamano": tam_txt,
            "origen": f"Archivo local subido ({ext})",
        }
        aplicar_datos(datos, ns_carga, meta=meta)
        flash(f"✅ Archivo cargado: {len(datos):,} registros desde {nombre_orig}.", "ok")
    return redirect(url_for("inicio"))


@app.post("/alternar")
def alternar_carga():
    with g.lock:
        max_reg = len(ST["datos"]) if ST.get("cargado") and ST.get("datos") else None
        cm, modo = _resolver_cantidad_muestra(request.form, max_permitido=max_reg)
        ST["cant_muestra"] = cm
        ST["modo_muestra"] = modo
        if request.form.get("accion") == "toggle":
            ST["ver_carga"] = not ST.get("ver_carga", False)
    return redirect(url_for("inicio"))


@app.post("/alternar_orden")
def alternar_orden():
    with g.lock:
        if not ST.get("cargado") or ST.get("ordenado") is None:
            flash("⚠️ Primero ejecuta una ordenación para tener registros ordenados.", "warn")
            return redirect(url_for("inicio"))
        ST["orden_activo"] = True
        max_reg = len(ST["ordenado"])
        cm, modo = _resolver_cantidad_muestra(request.form, max_permitido=max_reg)
        ST["cant_muestra"] = cm
        ST["modo_muestra"] = modo

        accion = (request.form.get("accion_vista") or "").strip()
        if accion == "no_ordenados":
            nuevo_estado = not ST.get("ver_no_ordenados", False)
            ST["ver_no_ordenados"] = nuevo_estado
            _sincronizar_orden_vistas("no_ordenados", nuevo_estado)
        elif accion == "ordenados":
            nuevo_estado = not ST.get("ver_ordenados", False)
            ST["ver_ordenados"] = nuevo_estado
            _sincronizar_orden_vistas("ordenados", nuevo_estado)
        else:
            if not ST.get("ver_no_ordenados") and not ST.get("ver_ordenados"):
                ST["ver_ordenados"] = True
                _sincronizar_orden_vistas("ordenados", True)
    return redirect(url_for("inicio"))


@app.post("/alternar_ordenamiento")
def alternar_ordenamiento():
    with g.lock:
        if not ST.get("cargado"):
            flash("⚠️ Debes cargar los registros primero.", "warn")
            return redirect(url_for("inicio"))
        if ST.get("orden_activo"):
            ST["orden_activo"] = False
            ST["ver_no_ordenados"] = False
            ST["ver_ordenados"] = False
            ST["orden_vistas"] = []
            ST.pop("ordenado", None)
            ST.pop("simulacion", None)
            ST.pop("simulacion_metodo", None)
            ST["resultado"] = ST["error"] = None
        else:
            nueva_ejecucion()
    return redirect(url_for("inicio"))


@app.post("/reordenar")
def reordenar():
    with g.lock:
        if not ST.get("cargado"):
            flash("⚠️ Debes cargar los registros primero.", "warn")
            return redirect(url_for("inicio"))
        nueva_ejecucion()
    return redirect(url_for("inicio"))


@app.post("/resortear")
def resortear():
    with g.lock:
        if not ST.get("cargado"):
            flash("⚠️ Debes cargar los registros primero.", "warn")
            return redirect(url_for("inicio"))
        sortear_busqueda()
    return redirect(url_for("inicio"))


@app.post("/alternar_disparador_busqueda")
def alternar_disparador_busqueda():
    with g.lock:
        if not ST.get("cargado"):
            flash("⚠️ Debes cargar los registros primero.", "warn")
            return redirect(url_for("inicio"))
        if ST.get("busqueda") != "—":
            ST["busqueda"] = "—"
            ST["resultado"] = ST["error"] = None
        else:
            sortear_busqueda()
    return redirect(url_for("inicio"))


@app.post("/alternar_busqueda")
def alternar_busqueda():
    with g.lock:
        res_actual = ST.get("resultado")
        max_coincidencias = res_actual.get("n") if isinstance(res_actual, dict) and res_actual.get("n") else None
        cm, modo = _resolver_cantidad_busqueda(request.form, max_permitido=max_coincidencias)
        ST["cant_muestra_busqueda"] = cm
        ST["modo_muestra_busqueda"] = modo

        accion = (request.form.get("accion") or "").strip()
        if accion == "toggle_todos":
            ST["ver_todos_busqueda"] = not ST.get("ver_todos_busqueda", False)
        elif accion == "aplicar" or request.form.get("cant_muestra_sel"):
            ST["ver_todos_busqueda"] = False
        else:
            ST["ver_todos_busqueda"] = not ST.get("ver_todos_busqueda", False)
    return redirect(url_for("inicio"))


@app.post("/buscar")
def buscar():
    with g.lock:
        if not ST.get("cargado"):
            flash("⚠️ Debes cargar los registros primero.", "warn")
            return redirect(url_for("inicio"))
        datos, dato = ST["datos"], request.form.get("dato", "").strip()
        if not dato:
            return redirect(url_for("inicio"))
        if ST["busqueda"] == "Binaria":
            if not ST.get("orden_activo"):
                ST["error"] = "La búsqueda binaria requiere que los datos estén ordenados."
                return redirect(url_for("inicio"))
            k = alg.CAMPOS_CLAVE[ST["ultimo"]["campo"]]
            col, campo_buscado = k, alg.COLUMNAS[k]
        else:
            try:
                col = min(max(int(request.form.get("campo", 0)), 0), len(alg.COLUMNAS) - 1)
            except Exception:
                col = 0
            ST["campo_sel"], campo_buscado = col, alg.COLUMNAS[col]
        muestra = datos[0][col]
        try:
            valor = int(dato) if isinstance(muestra, int) else (float(dato) if isinstance(muestra, float) else dato)
        except Exception:
            ST["error"], ST["resultado"] = "El dato no tiene el formato del campo.", None
            return redirect(url_for("inicio"))

        if ST["busqueda"] == "Binaria":
            enc, _, ns, comp = alg.busqueda_binaria(ST["ordenado"], k, valor)
            metodo_b = "Búsqueda Binaria"
            iteraciones = comp if isinstance(comp, int) and comp > 0 else 1
            pos_idx = None
            if enc:
                for idx_f, fila_o in enumerate(ST["ordenado"]):
                    if fila_o[k] == valor:
                        pos_idx = idx_f
                        break
        else:
            enc, _, ns, comp = alg.busqueda_lineal(datos, col, valor)
            metodo_b = "Búsqueda Lineal"
            iteraciones = comp if isinstance(comp, int) and comp > 0 else len(datos)
            pos_idx = None
            if enc:
                for idx_f, fila_d in enumerate(datos):
                    if fila_d[col] == valor:
                        pos_idx = idx_f
                        break

        pos_pct = round(((pos_idx + 1) / len(datos)) * 100, 1) if pos_idx is not None and len(datos) > 0 else 0.0
        msg = alg.mensaje_busqueda(len(datos), campo_buscado, metodo_b, ns, comp)
        alg.guardar_bitacora_busqueda(g.carpeta, msg)
        ST.setdefault("historial_busquedas", []).append({
            "n": len(ST.get("historial_busquedas", [])) + 1,
            "metodo": metodo_b,
            "campo": campo_buscado,
            "dato": dato,
            "coincidencias": len(enc),
            "ns": ns,
            "comp": comp,
            "iteraciones": iteraciones,
        })
        ST["error"], ST["ver_todos_busqueda"] = None, False
        ST["modo_muestra_busqueda"] = "custom"
        ST["cant_muestra_busqueda"] = min(30, len(enc)) if len(enc) > 0 else 30
        ST["resultado"] = dict(
            msg=msg, dato=dato, campo=campo_buscado, n=len(enc),
            tabla_completa=enc, ns=ns, comp=comp, iteraciones=iteraciones,
            pos_idx=pos_idx, pos_pct=pos_pct,
            primer_fila=enc[0] if enc else None
        )
    return redirect(url_for("inicio"))


@app.post("/eliminar")
def eliminar():
    with g.lock:
        reiniciar_total()
    return redirect(url_for("inicio"))


@app.get("/descargar/<nombre>")
def descargar(nombre):
    if nombre not in {alg.BITACORA_ORDENACION, alg.BITACORA_BUSQUEDA, alg.REGISTROS_ORDENADOS} or not (g.carpeta / nombre).exists():
        abort(404)
    return send_from_directory(g.carpeta, nombre, as_attachment=True)


AUTH = """<!doctype html>
<html lang="es"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>{{ titulo }} · Proyecto 4</title>""" + CSS_BASE + """
<style>
 .escena-maritima{
  position:fixed;
  inset:0;
  z-index:0;
  pointer-events:none;
  overflow:hidden;
  background:radial-gradient(circle at 24% 20%, rgba(56,189,248,.18), transparent 52%),
             radial-gradient(circle at 82% 38%, rgba(16,185,129,.12), transparent 48%),
             linear-gradient(180deg, var(--fondo) 0%, #091629 66%, #050f1d 100%);
 }
 [data-tema="blanco"] .escena-maritima{
  background:radial-gradient(circle at 24% 20%, rgba(2,132,199,.16), transparent 52%),
             radial-gradient(circle at 82% 38%, rgba(16,185,129,.14), transparent 48%),
             linear-gradient(180deg, var(--fondo) 0%, #bae6fd 70%, #7dd3fc 100%);
 }
 [data-tema="azul"] .escena-maritima{
  background:radial-gradient(circle at 24% 20%, rgba(0,102,204,.18), transparent 52%),
             radial-gradient(circle at 82% 38%, rgba(245,158,11,.14), transparent 48%),
             linear-gradient(180deg, var(--fondo) 0%, #93c5fd 70%, #60a5fa 100%);
 }
 .mapa-mexico-wrap{
  position:absolute;
  right:2.2%;
  top:47%;
  transform:translateY(-52%);
  width:min(42vw, 560px);
  max-height:76vh;
  z-index:1;
  opacity:.92;
  filter:drop-shadow(0 18px 34px rgba(0,0,0,.42));
 }
 .mapa-mexico-svg{
  width:100%;
  height:auto;
  display:block;
 }
 .estado-mx{
  stroke:#1e293b;
  stroke-width:1.45;
  stroke-linejoin:round;
 }
 .ruta-maritima{
  fill:none;
  stroke:rgba(255,255,255,.52);
  stroke-width:1.65;
  stroke-dasharray:5 5;
 }
 .puerto-pulso{
  transform-box:fill-box;
  transform-origin:center;
  animation:pulsarPuerto 6s ease-in-out infinite;
 }
 .barco-pais{
  transform-box:fill-box;
  transform-origin:center;
  offset-rotate:auto 0deg;
 }
 .barco-pais.b-pacifico{
  offset-path:path("M 42 150 C 56 218, 86 244, 108 188 C 122 146, 134 156, 148 198 C 174 268, 236 332, 314 358 C 378 378, 424 384, 468 380");
  animation:navegarRutaA 28s linear infinite;
 }
 .barco-pais.b-golfo{
  offset-path:path("M 412 166 C 446 132, 544 134, 616 216 C 632 252, 620 318, 574 352 C 524 382, 488 386, 466 380");
  animation:navegarRutaB 32s linear -10s infinite;
 }
 .embarcadero-grupo{
  position:absolute;
  left:13%;
  bottom:55px;
  width:270px;
  height:185px;
  z-index:2;
  opacity:.98;
  filter:drop-shadow(0 10px 18px rgba(0,0,0,.42));
 }
 .faro-luz{
  transform-box:fill-box;
  transform-origin:center;
  animation:parpadearFaro 6.5s ease-in-out infinite;
 }
 .registrador-cuerpo{
  transform-box:fill-box;
  transform-origin:center bottom;
  animation:caminarSuave 17s ease-in-out infinite;
 }
 .registrador-cabeza{
  transform-box:fill-box;
  transform-origin:center bottom;
  animation:mirarSuave 7s ease-in-out infinite;
 }
 .registrador-pierna-izq{
  transform-box:fill-box;
  transform-origin:center top;
  animation:pasoSuaveIzq 3.2s ease-in-out infinite;
 }
 .registrador-pierna-der{
  transform-box:fill-box;
  transform-origin:center top;
  animation:pasoSuaveDer 3.2s ease-in-out infinite;
 }
 .registrador-brazo-pluma{
  transform-box:fill-box;
  transform-origin:2px 2px;
  animation:anotarSuave 3.4s ease-in-out infinite;
 }
 .trazo-bitacora{
  stroke-dasharray:12;
  stroke-dashoffset:12;
  animation:trazarLineaAlLlegar 17s linear infinite;
 }
 .etiqueta-arrivo-bg{
  animation:arrivoFondoVerde 17s linear infinite;
 }
 .etiqueta-arrivo-texto{
  animation:arrivoTextoVerde 17s linear infinite;
 }

 .barco-capa{
  position:absolute;
  left:0;
  right:0;
  bottom:75px;
  height:142px;
  z-index:3;
 }
 .barco-turno{
  position:absolute;
  bottom:0px;
  left:-240px;
  width:214px;
  height:98px;
  opacity:0;
  animation:turnoPorArribo 68s linear infinite;
 }
 .barco-turno.b1{
  bottom:0px;
  animation-delay:0s;
 }
 .barco-turno.b2{
  bottom:5px;
  animation-delay:-17s;
 }
 .barco-turno.b3{
  bottom:3px;
  animation-delay:-34s;
 }
 .barco-turno.b4{
  bottom:10px;
  animation-delay:-51s;
 }
 .barco-cuerpo{
  transform-box:fill-box;
  transform-origin:center bottom;
  animation:seguirOleajeBarco 7.2s ease-in-out infinite;
 }

 .especies-capa{
  position:absolute;
  left:0;
  right:0;
  bottom:0px;
  height:116px;
  z-index:5;
 }
 .pez-pequeno{
  position:absolute;
  width:30px;
  height:17px;
  opacity:.92;
  filter:drop-shadow(0 2px 4px rgba(2,6,23,.45));
 }
 .pez-pequeno.p1{
  bottom:28px;
  left:-40px;
  animation:nadarDerecha 22s linear infinite;
 }
 .pez-pequeno.p2{
  bottom:48px;
  left:-40px;
  width:24px;
  height:14px;
  animation:nadarDerecha 27s linear -9s infinite;
 }
 .pez-pequeno.p3{
  bottom:15px;
  left:-40px;
  width:26px;
  height:15px;
  animation:nadarDerecha 31s linear -17s infinite;
 }
 .pez-pequeno.p4{
  bottom:38px;
  right:-40px;
  width:26px;
  height:15px;
  transform:scaleX(-1);
  animation:nadarIzquierda 25s linear -5s infinite;
 }
 .pez-pequeno.p5{
  bottom:19px;
  right:-40px;
  width:22px;
  height:13px;
  transform:scaleX(-1);
  animation:nadarIzquierda 29s linear -14s infinite;
 }
 .pez-pequeno.p6{
  bottom:54px;
  left:-40px;
  width:21px;
  height:13px;
  animation:nadarDerecha 24s linear -4s infinite;
 }
 .pez-pequeno.p7{
  bottom:23px;
  left:-40px;
  width:25px;
  height:15px;
  animation:nadarDerecha 28s linear -13s infinite;
 }
 .pez-pequeno.p8{
  bottom:45px;
  right:-40px;
  width:23px;
  height:14px;
  transform:scaleX(-1);
  animation:nadarIzquierda 26s linear -19s infinite;
 }
 .pez-cuerpo{
  transform-box:fill-box;
  transform-origin:center;
  animation:aletearPeque 1.6s ease-in-out infinite;
 }

 .ola-capa{
  position:absolute;
  left:-12%;
  right:-12%;
  bottom:0;
  height:clamp(190px, 43vh, 360px);
  pointer-events:none;
 }
 .ola-svg{
  width:124%;
  height:100%;
  display:block;
 }
 /* Franja de agua más profunda, detrás de la ola clara */
 .ola-1{
  bottom:-30px;
  z-index:2;
  height:clamp(170px, 35vh, 300px);
  animation:moverOlaA 12s ease-in-out infinite;
  opacity:0.90;
 }
 /* Ola frontal en azul turquesa brillante */
 .ola-2{
  bottom:-24px;
  z-index:3;
  height:clamp(155px, 31vh, 270px);
  animation:moverOlaB 15s ease-in-out infinite;
  opacity:1;
 }
 @keyframes caminarSuave{
  0%,100%{transform:translateX(0px)}
  35%{transform:translateX(-4px)}
  70%{transform:translateX(4px)}
 }
 @keyframes mirarSuave{
  0%,100%{transform:rotate(0deg)}
  50%{transform:rotate(-2.5deg)}
 }
 @keyframes pasoSuaveIzq{
  0%,100%{transform:rotate(2.5deg)}
  50%{transform:rotate(-2.5deg)}
 }
 @keyframes pasoSuaveDer{
  0%,100%{transform:rotate(-2.5deg)}
  50%{transform:rotate(2.5deg)}
 }
 @keyframes anotarSuave{
  0%,100%{transform:rotate(0deg)}
  50%{transform:rotate(-4deg)}
 }
 @keyframes trazarLineaAlLlegar{
  0%,17%{stroke-dashoffset:12;opacity:.35}
  21%,33%{stroke-dashoffset:0;opacity:1}
  36.5%,100%{stroke-dashoffset:12;opacity:.35}
 }
 @keyframes arrivoFondoVerde{
  0%,20.9%{fill:#0f172a;stroke:#38bdf8}
  21%,33%{fill:#065f46;stroke:#34d399}
  34%,100%{fill:#0f172a;stroke:#38bdf8}
 }
 @keyframes arrivoTextoVerde{
  0%,20.9%{fill:#38bdf8}
  21%,33%{fill:#6ee7b7}
  34%,100%{fill:#38bdf8}
 }
 @keyframes turnoPorArribo{
  0%{left:-230px;opacity:0}
  4%{left:-215px;opacity:1}
  21%{left:calc(13% + 22px);opacity:1}
  33%{left:calc(13% + 22px);opacity:1}
  60%{left:calc(100% + 240px);opacity:1}
  60.5%{left:calc(100% + 240px);opacity:0}
  100%{left:calc(100% + 240px);opacity:0}
 }
 @keyframes seguirOleajeBarco{
  0%{transform:translateY(1px) rotate(-1.6deg)}
  30%{transform:translateY(-3.2px) rotate(1.0deg)}
  55%{transform:translateY(0px) rotate(1.6deg)}
  80%{transform:translateY(-2.5px) rotate(-1.0deg)}
  100%{transform:translateY(1px) rotate(-1.6deg)}
 }
 @keyframes nadarDerecha{
  0%{transform:translateX(-40px) translateY(0px)}
  25%{transform:translateX(28vw) translateY(-4px)}
  50%{transform:translateX(56vw) translateY(3px)}
  75%{transform:translateX(84vw) translateY(-3px)}
  100%{transform:translateX(112vw) translateY(0px)}
 }
 @keyframes nadarIzquierda{
  0%{transform:scaleX(-1) translateX(-40px) translateY(0px)}
  25%{transform:scaleX(-1) translateX(28vw) translateY(3px)}
  50%{transform:scaleX(-1) translateX(56vw) translateY(-4px)}
  75%{transform:scaleX(-1) translateX(84vw) translateY(2px)}
  100%{transform:scaleX(-1) translateX(112vw) translateY(0px)}
 }
 @keyframes aletearPeque{
  0%,100%{transform:rotate(-2deg)}
  50%{transform:rotate(2.5deg)}
 }
 @keyframes pulsarPuerto{
  0%,100%{transform:scale(1);opacity:.92}
  50%{transform:scale(1.22);opacity:.65}
 }
 @keyframes navegarRutaA{
  0%{offset-distance:0%;opacity:0}
  5%{opacity:1}
  22%,28%{offset-distance:24%;opacity:1}
  58%,67%{offset-distance:66%;opacity:1}
  94%{offset-distance:100%;opacity:1}
  100%{offset-distance:100%;opacity:0}
 }
 @keyframes navegarRutaB{
  0%{offset-distance:0%;opacity:0}
  5%{opacity:1}
  42%,51%{offset-distance:44%;opacity:1}
  94%{offset-distance:100%;opacity:1}
  100%{offset-distance:100%;opacity:0}
 }
 @keyframes parpadearFaro{
  0%,100%{opacity:.95;transform:scale(1)}
  50%{opacity:.6;transform:scale(1.12)}
 }
 @keyframes moverOlaA{
@keyframes moverOlaA{
  0%,100%{
    transform:translateX(0) translateY(0);
  }
  50%{
    transform:translateX(-1.5%) translateY(-3px);
  }
}

@keyframes moverOlaB{
  0%,100%{
    transform:translateX(0) translateY(0);
  }
  50%{
    transform:translateX(1.5%) translateY(3px);
  }
}  0%,100%{transform:translateX(0%) translateY(0px)}
  50%{transform:translateX(-4.5%) translateY(-6px)}
 }
 @keyframes moverOlaB{
  0%,100%{transform:translateX(-4%) translateY(4px)}
  50%{transform:translateX(4%) translateY(-5px)}
 }

 /* === TARJETA AUTH ALINEADA A LA INTERFAZ === */
 .auth{
  position:relative;
  z-index:10;
  max-width:430px;
  margin:4vh auto 2vh;
  zoom:1.06;
  background:color-mix(in srgb, var(--panel) 88%, transparent);
  backdrop-filter:blur(9px);
  padding:28px 30px 24px;
  border-radius:16px;
  border:1px solid rgba(56, 189, 248, 0.14);
  box-shadow:0 24px 54px rgba(0, 0, 0, 0.58);
  color:#e2e8f0;
 }
 [data-tema="blanco"] .auth{
  background:rgba(255, 255, 255, 0.92);
  color:#0f172a;
  border-color:#cbd5e1;
 }
 [data-tema="azul"] .auth{
  background:rgba(237, 246, 255, 0.92);
  color:#0c4a6e;
  border-color:#bae6fd;
 }
 .auth-header-centrado{
  text-align:center;
  margin-bottom:20px;
 }
 .auth-titulo-fila{
  display:inline-flex;
  align-items:center;
  justify-content:center;
  gap:9px;
  color:#38bdf8;
  margin:0 0 8px;
 }
 .auth-titulo-fila h2{
  border:none;
  margin:0;
  padding:0;
  font-size:1.52rem;
  font-weight:800;
  letter-spacing:-.02em;
  color:#f8fafc;
 }
 [data-tema="blanco"] .auth-titulo-fila h2{color:#0f172a}
 [data-tema="azul"] .auth-titulo-fila h2{color:#0c4a6e}
 .auth-subtitulo-proy{
  margin:0;
  font-size:.73rem;
  font-weight:800;
  letter-spacing:.04em;
  text-transform:uppercase;
  line-height:1.42;
  color:#cbd5e1;
 }
 [data-tema="blanco"] .auth-subtitulo-proy{color:#475569}
 [data-tema="azul"] .auth-subtitulo-proy{color:#0369a1}
 .auth-label{
  display:block;
  font-size:.86rem;
  font-weight:600;
  color:#e2e8f0;
  margin-bottom:6px;
 }
 [data-tema="blanco"] .auth-label{color:#1e293b}
 [data-tema="azul"] .auth-label{color:#0f172a}
 .auth form{display:block}
 .auth input[type=text],.auth input[type=password],.auth input[type=email]{width:100%;margin:6px 0 14px;padding:12px 14px;border:1px solid var(--borde);border-radius:12px;background:var(--fila);color:var(--texto);font-family:inherit;font-size:.94rem}
 .input-icon-wrap{
  position:relative;
  display:flex;
  align-items:center;
  margin:0 0 15px;
 }
 .input-icon-svg{
  position:absolute;
  left:15px;
  width:17px;
  height:17px;
  color:#94a3b8;
  pointer-events:none;
  flex-shrink:0;
 }
 .auth .input-icon-wrap input[type=text],
 .auth .input-icon-wrap input[type=password],
 .auth .input-icon-wrap input[type=email]{
  width:100%;
  margin:0;
  padding:12px 15px 12px 42px;
  border:1px solid #2b374f;
  border-radius:12px;
  background:#222c40;
  color:#f1f5f9;
  font-family:inherit;
  font-size:.95rem;
  transition:border-color .18s ease, box-shadow .18s ease, background .18s ease;
 }
 .auth .input-icon-wrap input:focus{
  border-color:#38bdf8;
  box-shadow:0 0 0 3px rgba(56,189,248,.16);
  background:#27334a;
 }
 .auth .input-icon-wrap input::placeholder{
  color:#94a3b8;
  opacity:1;
 }
 [data-tema="blanco"] .auth .input-icon-wrap input[type=text],
 [data-tema="blanco"] .auth .input-icon-wrap input[type=password],
 [data-tema="blanco"] .auth .input-icon-wrap input[type=email]{
  background:#f8fafc;
  color:#0f172a;
  border-color:#cbd5e1;
 }
 [data-tema="azul"] .auth .input-icon-wrap input[type=text],
 [data-tema="azul"] .auth .input-icon-wrap input[type=password],
 [data-tema="azul"] .auth .input-icon-wrap input[type=email]{
  background:#f0f9ff;
  color:#0c4a6e;
  border-color:#bae6fd;
 }
 .auth-fila-opciones{
  display:flex;
  justify-content:space-between;
  align-items:center;
  gap:10px;
  margin:2px 0 18px;
  font-size:.84rem;
 }
 .auth-check-mostrar{
  display:inline-flex;
  align-items:center;
  gap:7px;
  margin:0;
  color:#cbd5e1;
  cursor:pointer;
  font-weight:500;
 }
 [data-tema="blanco"] .auth-check-mostrar{color:#334155}
 [data-tema="azul"] .auth-check-mostrar{color:#0f172a}
 .auth-check-mostrar input[type=checkbox]{
  width:15px;
  height:15px;
  margin:0;
  accent-color:#38bdf8;
  cursor:pointer;
 }
 .auth-link-olvide{
  color:#38bdf8;
  font-weight:700;
  text-decoration:none;
  font-size:.86rem;
 }
 .auth-link-olvide:hover{
  color:#7dd3fc;
  text-decoration:underline;
 }
 .auth .btn-ingresar{
  width:100%;
  justify-content:center;
  padding:12px 16px;
  font-size:.98rem;
  font-weight:700;
  border-radius:12px;
  background:#162235;
  color:#f8fafc;
  border:1px solid #2b3a55;
  box-shadow:none;
 }
 .auth .btn-ingresar:hover{
  background:#1e2d45;
  border-color:#38bdf8;
  transform:translateY(-1px);
  filter:none;
 }
 .auth .btn-invitado-captura{
  width:100%;
  justify-content:center;
  gap:8px;
  padding:12px 16px;
  font-size:.98rem;
  font-weight:700;
  border-radius:12px;
  background:#162235;
  color:#38bdf8;
  border:1px solid #2b3a55;
  margin-top:10px;
  box-shadow:none;
 }
 .auth .btn-invitado-captura:hover{
  background:#1e2d45;
  border-color:#38bdf8;
  color:#7dd3fc;
  transform:translateY(-1px);
  filter:none;
 }
 .auth-registro-pie{
  margin:18px 0 14px;
  font-size:.88rem;
  text-align:center;
  color:#e2e8f0;
 }
 [data-tema="blanco"] .auth-registro-pie{color:#334155}
 [data-tema="azul"] .auth-registro-pie{color:#0f172a}
 .auth-registro-pie a{
  color:#38bdf8;
  font-weight:700;
 }
 .auth-registro-pie a:hover{
  color:#7dd3fc;
  text-decoration:underline;
 }
 .creditos-auth{
  margin-top:12px;
  padding-top:12px;
  border-top:none;
  font-size:.76rem;
  line-height:1.45;
  color:#94a3b8;
  text-align:center;
 }
 .creditos-auth strong{
  color:#cbd5e1;
  font-weight:700;
 }
 [data-tema="blanco"] .creditos-auth,[data-tema="blanco"] .creditos-auth strong{color:#475569}
 [data-tema="azul"] .creditos-auth,[data-tema="azul"] .creditos-auth strong{color:#0369a1}
 a{color:var(--acento);text-decoration:none;font-weight:600}
 @media (max-width:980px){
  .mapa-mexico-wrap{
   right:50%;
   top:13%;
   transform:translateX(50%);
   width:min(86vw, 390px);
   opacity:.42;
  }
  .embarcadero-grupo{left:8%;bottom:38px}
  @keyframes turnoPorArribo{
   0%{left:-230px;opacity:0}
   4%{left:-215px;opacity:1}
   21%{left:calc(8% + 22px);opacity:1}
   33%{left:calc(8% + 22px);opacity:1}
   60%{left:calc(100% + 240px);opacity:1}
   60.5%{left:calc(100% + 240px);opacity:0}
   100%{left:calc(100% + 240px);opacity:0}
  }
 }
 @media (max-width:520px){
  .auth{
   margin:2.5vh 12px;
   padding:22px 18px 20px;
  }
  .auth-titulo-fila h2{font-size:1.32rem}
 }
</style></head><body>
<div class="escena-maritima" aria-hidden="true">
 <div class="mapa-mexico-wrap">
  <svg class="mapa-mexico-svg" viewBox="0 0 680 440" fill="none" xmlns="http://www.w3.org/2000/svg">
   <!-- Península de Baja California -->
   <path class="estado-mx" fill="#c084fc" d="M22 44 L54 50 L62 72 L74 106 L88 134 L66 136 L52 108 L36 80 L20 56 Z"/>
   <path class="estado-mx" fill="#65a30d" d="M66 136 L88 134 L106 172 L120 208 L112 222 L98 206 L82 170 Z"/>

   <!-- Noroeste y Norte -->
   <path class="estado-mx" fill="#f97316" d="M54 50 L138 66 L154 96 L146 136 L124 156 L104 128 L82 94 L62 72 Z"/>
   <path class="estado-mx" fill="#38bdf8" d="M138 66 L228 76 L246 112 L238 158 L206 168 L174 154 L146 136 L154 96 Z"/>
   <path class="estado-mx" fill="#ef4444" d="M228 76 L312 86 L326 128 L316 176 L284 184 L254 172 L238 158 L246 112 Z"/>
   <path class="estado-mx" fill="#facc15" d="M312 86 L372 108 L384 148 L374 188 L340 192 L316 176 L326 128 Z"/>
   <path class="estado-mx" fill="#84cc16" d="M372 108 L412 128 L418 164 L404 204 L382 204 L374 188 L384 148 Z"/>

   <!-- Pacífico Norte y Centro-Norte -->
   <path class="estado-mx" fill="#eab308" d="M124 156 L146 136 L174 154 L194 198 L178 228 L152 204 L132 178 Z"/>
   <path class="estado-mx" fill="#65a30d" d="M174 154 L206 168 L238 158 L248 198 L226 226 L194 218 L194 198 Z"/>
   <path class="estado-mx" fill="#fb923c" d="M238 158 L254 172 L284 184 L286 224 L256 234 L236 218 L248 198 Z"/>
   <path class="estado-mx" fill="#a855f7" d="M284 184 L316 176 L340 192 L346 234 L312 242 L286 224 Z"/>
   <path class="estado-mx" fill="#22c55e" d="M340 192 L374 188 L382 204 L404 204 L414 246 L384 264 L346 234 Z"/>

   <!-- Occidente, Bajío y Centro -->
   <path class="estado-mx" fill="#ef4444" d="M178 228 L194 218 L226 226 L238 258 L212 276 L184 256 Z"/>
   <path class="estado-mx" fill="#c084fc" d="M226 226 L256 234 L286 224 L294 256 L264 268 L238 258 Z"/>
   <path class="estado-mx" fill="#facc15" d="M286 224 L312 242 L346 234 L354 268 L322 278 L294 256 Z"/>
   <path class="estado-mx" fill="#f97316" d="M212 276 L238 258 L264 268 L286 296 L268 318 L232 298 Z"/>
   <path class="estado-mx" fill="#38bdf8" d="M264 268 L294 256 L322 278 L314 304 L286 296 Z"/>
   <path class="estado-mx" fill="#65a30d" d="M286 296 L314 304 L354 294 L378 326 L348 348 L302 332 L268 318 Z"/>

   <!-- Golfo Centro-Sur, Sur e Istmo de Tehuantepec -->
   <path class="estado-mx" fill="#ef4444" d="M346 234 L384 264 L414 246 L434 286 L464 308 L446 326 L412 316 L378 326 L354 294 L354 268 Z"/>
   <path class="estado-mx" fill="#eab308" d="M348 348 L378 326 L412 316 L446 326 L456 352 L424 366 L382 362 Z"/>
   <path class="estado-mx" fill="#22c55e" d="M446 326 L464 308 L504 312 L506 334 L478 342 L456 352 Z"/>
   <path class="estado-mx" fill="#c084fc" d="M456 352 L478 342 L506 334 L526 354 L506 382 L476 372 Z"/>

   <!-- Península de Yucatán -->
   <path class="estado-mx" fill="#fb923c" d="M504 312 L538 268 L564 262 L566 306 L544 334 L506 334 Z"/>
   <path class="estado-mx" fill="#ef4444" d="M538 268 L566 236 L618 232 L606 266 L566 276 L564 262 Z"/>
   <path class="estado-mx" fill="#facc15" d="M618 232 L634 244 L614 294 L594 328 L566 334 L544 334 L566 306 L566 276 L606 266 Z"/>

   <!-- Rutas marítimas costeras -->
   <path class="ruta-maritima" d="M 42 150 C 56 218, 86 244, 108 188 C 122 146, 134 156, 148 198 C 174 268, 236 332, 314 358 C 378 378, 424 384, 468 380"/>
   <path class="ruta-maritima" d="M 412 166 C 446 132, 544 134, 616 216 C 632 252, 620 318, 574 352 C 524 382, 488 386, 466 380"/>

   <!-- Puertos principales -->
   <g class="puerto-pulso">
    <circle cx="148" cy="198" r="9" fill="#fef08a" opacity=".55"/>
    <circle cx="148" cy="198" r="4.2" fill="#facc15" stroke="#0f172a" stroke-width="1.3"/>
   </g>
   <g class="puerto-pulso">
    <circle cx="314" cy="358" r="9" fill="#6ee7b7" opacity=".55"/>
    <circle cx="314" cy="358" r="4.2" fill="#10b981" stroke="#0f172a" stroke-width="1.3"/>
   </g>
   <g class="puerto-pulso">
    <circle cx="426" cy="276" r="9" fill="#7dd3fc" opacity=".55"/>
    <circle cx="426" cy="276" r="4.2" fill="#38bdf8" stroke="#0f172a" stroke-width="1.3"/>
   </g>
   <g class="puerto-pulso">
    <circle cx="626" cy="248" r="9" fill="#fda4af" opacity=".55"/>
    <circle cx="626" cy="248" r="4.2" fill="#fb7185" stroke="#0f172a" stroke-width="1.3"/>
   </g>

   <!-- Embarcaciones animadas -->
   <g class="barco-pais b-pacifico" transform="translate(-26,-16)">
    <path d="M4 22H48L41 31H11L4 22Z" fill="#0284c7" stroke="#ffffff" stroke-width="1.3"/>
    <rect x="17" y="13" width="16" height="9" rx="2" fill="#fef08a" stroke="#0f172a" stroke-width="1"/>
    <line x1="34" y1="22" x2="34" y2="7" stroke="#ffffff" stroke-width="1.6"/>
    <circle cx="34" cy="6" r="2.2" fill="#34d399"/>
   </g>

   <g class="barco-pais b-golfo" transform="translate(-26,-16)">
    <path d="M4 22H48L41 31H11L4 22Z" fill="#f59e0b" stroke="#ffffff" stroke-width="1.3"/>
    <rect x="17" y="13" width="16" height="9" rx="2" fill="#e0f2fe" stroke="#0f172a" stroke-width="1"/>
    <line x1="34" y1="22" x2="34" y2="7" stroke="#ffffff" stroke-width="1.6"/>
    <circle cx="34" cy="6" r="2.2" fill="#fb7185"/>
   </g>
  </svg>
 </div>

 <div class="embarcadero-grupo">
  <svg width="270" height="185" viewBox="0 0 270 185" fill="none">
   <rect x="28" y="96" width="15" height="88" rx="3" fill="#92400e" stroke="#451a03" stroke-width="1.2"/>
   <rect x="84" y="98" width="14" height="86" rx="3" fill="#92400e" stroke="#451a03" stroke-width="1.2"/>
   <rect x="140" y="100" width="14" height="84" rx="3" fill="#92400e" stroke="#451a03" stroke-width="1.2"/>
   <rect x="196" y="102" width="13" height="82" rx="3" fill="#92400e" stroke="#451a03" stroke-width="1.2"/>
   <rect x="16" y="88" width="206" height="12" rx="4" fill="#d97706" stroke="#fef3c7" stroke-width="1.6"/>
   <line x1="34" y1="88" x2="34" y2="66" stroke="#fbbf24" stroke-width="3.2"/>
   <line x1="92" y1="88" x2="92" y2="66" stroke="#fbbf24" stroke-width="3.2"/>
   <line x1="148" y1="88" x2="148" y2="66" stroke="#fbbf24" stroke-width="3.2"/>
   <line x1="31" y1="69" x2="152" y2="69" stroke="#fde68a" stroke-width="2.6"/>
   <rect x="198" y="44" width="10" height="46" rx="2" fill="#f8fafc" stroke="#94a3b8" stroke-width="1.2"/>
   <circle class="faro-luz" cx="203" cy="38" r="10" fill="#fde047" opacity=".5"/>
   <circle cx="203" cy="38" r="5" fill="#fef08a"/>
   <g id="registrador-muneco" class="registrador-cuerpo">
    <rect class="registrador-pierna-izq" x="116" y="76" width="4.5" height="12" rx="1.5" fill="#1e293b"/>
    <rect class="registrador-pierna-der" x="123" y="76" width="4.5" height="12" rx="1.5" fill="#1e293b"/>
    <rect x="114" y="61" width="15" height="16" rx="3.5" fill="#f97316" stroke="#fff7ed" stroke-width="0.9"/>
    <rect x="109" y="63" width="6" height="4.5" rx="2" fill="#f97316"/>
    <g class="registrador-cabeza">
     <circle cx="121.5" cy="54" r="6" fill="#fcd9b6"/>
     <path d="M115 51.5 Q121.5 43.5 128 51.5 Z" fill="#0ea5e9"/>
    </g>
    <rect x="130" y="64" width="12" height="14" rx="1.8" fill="#f8fafc" stroke="#475569" stroke-width="1.1"/>
    <line class="trazo-bitacora" x1="132" y1="68" x2="140" y2="68" stroke="#0284c7" stroke-width="1.3"/>
    <line class="trazo-bitacora" x1="132" y1="71.5" x2="140" y2="71.5" stroke="#10b981" stroke-width="1.3"/>
    <line class="trazo-bitacora" x1="132" y1="75" x2="138" y2="75" stroke="#64748b" stroke-width="1.1"/>
    <g class="registrador-brazo-pluma">
     <rect x="128" y="63" width="6.5" height="4.5" rx="2" fill="#f97316"/>
     <line x1="132" y1="78" x2="140" y2="72" stroke="#fde047" stroke-width="2.4" stroke-linecap="round"/>
    </g>
    <g class="etiqueta-arrivo">
     <rect class="etiqueta-arrivo-bg" x="101" y="28" width="41" height="12" rx="3.5" fill="#0f172a" stroke="#38bdf8" stroke-width="1.2"/>
     <text class="etiqueta-arrivo-texto" x="121.5" y="36.5" fill="#38bdf8" font-size="6.8" font-weight="800" letter-spacing="0.5" text-anchor="middle">ARRIVO</text>
    </g>
   </g>
  </svg>
 </div>

 <div class="barco-capa">
  <div class="barco-turno b1">
   <svg class="barco-cuerpo" width="196" height="96" viewBox="0 0 210 98" fill="none">
    <path d="M14 62H188L165 86H37L14 62Z" fill="var(--acento)" stroke="#e0f2fe" stroke-width="1.4"/>
    <path d="M22 62H180L174 69H28L22 62Z" fill="#ffffff" opacity=".28"/>
    <rect x="52" y="67" width="46" height="11.5" rx="2.5" fill="#0f172a" stroke="#ffffff" stroke-opacity=".55" stroke-width="1"/>
    <text x="75" y="75" fill="#ffffff" font-size="6.4" font-weight="800" letter-spacing="0.4" text-anchor="middle">REG-04</text>
    <rect x="68" y="38" width="56" height="24" rx="4" fill="var(--panel)" stroke="var(--acento-2)" stroke-width="2.5"/>
    <rect x="82" y="22" width="24" height="16" rx="3" fill="var(--acento-2)"/>
    <circle cx="94" cy="30" r="3.5" fill="#fde047"/>
    <line x1="138" y1="62" x2="138" y2="11" stroke="var(--titulo)" stroke-width="3"/>
    <line x1="122" y1="25" x2="154" y2="25" stroke="var(--titulo)" stroke-width="2.5"/>
    <circle cx="138" cy="9" r="3.5" fill="#34d399"/>
   </svg>
  </div>

  <div class="barco-turno b2">
   <svg class="barco-cuerpo" width="176" height="86" viewBox="0 0 180 88" fill="none">
    <path d="M12 56H164L144 78H32L12 56Z" fill="#f59e0b" stroke="#fef3c7" stroke-width="1.4"/>
    <path d="M18 56H158L152 62H24L18 56Z" fill="#ffffff" opacity=".28"/>
    <rect x="44" y="61" width="44" height="10.5" rx="2.5" fill="#0f172a" stroke="#ffffff" stroke-opacity=".55" stroke-width="1"/>
    <text x="66" y="68.5" fill="#fde047" font-size="6.1" font-weight="800" letter-spacing="0.4" text-anchor="middle">PES-19</text>
    <rect x="58" y="34" width="46" height="22" rx="4" fill="#1e293b" stroke="#f59e0b" stroke-width="2.2"/>
    <rect x="70" y="20" width="22" height="14" rx="2.5" fill="#d97706"/>
    <circle cx="81" cy="27" r="3" fill="#fef08a"/>
    <line x1="118" y1="56" x2="118" y2="12" stroke="#f8fafc" stroke-width="2.8"/>
    <path d="M118 14L142 32H118V14Z" fill="#38bdf8" opacity=".88"/>
    <circle cx="118" cy="10" r="3.2" fill="#34d399"/>
   </svg>
  </div>

  <div class="barco-turno b3">
   <svg class="barco-cuerpo" width="166" height="82" viewBox="0 0 165 82" fill="none">
    <path d="M10 52H150L132 72H28L10 52Z" fill="#10b981" stroke="#d1fae5" stroke-width="1.4"/>
    <path d="M16 52H144L138 58H22L16 52Z" fill="#ffffff" opacity=".28"/>
    <rect x="38" y="56.5" width="42" height="10" rx="2.5" fill="#0f172a" stroke="#ffffff" stroke-opacity=".55" stroke-width="1"/>
    <text x="59" y="63.8" fill="#6ee7b7" font-size="6.0" font-weight="800" letter-spacing="0.4" text-anchor="middle">RIB-08</text>
    <rect x="52" y="32" width="42" height="20" rx="3.5" fill="#0f172a" stroke="#10b981" stroke-width="2"/>
    <rect x="62" y="19" width="20" height="13" rx="2" fill="#059669"/>
    <circle cx="72" cy="25.5" r="2.8" fill="#fde047"/>
    <line x1="106" y1="52" x2="106" y2="12" stroke="#f8fafc" stroke-width="2.6"/>
    <line x1="94" y1="24" x2="118" y2="24" stroke="#f8fafc" stroke-width="2.2"/>
    <circle cx="106" cy="10" r="3" fill="#38bdf8"/>
   </svg>
  </div>

  <div class="barco-turno b4">
   <svg class="barco-cuerpo" width="138" height="68" viewBox="0 0 124 62" fill="none">
    <path d="M8 40H112L98 55H22L8 40Z" fill="#e11d48" stroke="#ffe4e6" stroke-width="1.3"/>
    <path d="M14 40H106L102 45H18L14 40Z" fill="#ffffff" opacity=".28"/>
    <rect x="30" y="44" width="38" height="8.5" rx="2" fill="#0f172a" stroke="#ffffff" stroke-opacity=".55" stroke-width="0.9"/>
    <text x="49" y="50.2" fill="#fda4af" font-size="5.6" font-weight="800" letter-spacing="0.3" text-anchor="middle">LAN-12</text>
    <rect x="40" y="25" width="32" height="15" rx="3" fill="#f8fafc" stroke="#be123c" stroke-width="1.8"/>
    <rect x="49" y="16" width="14" height="9" rx="2" fill="#fb7185"/>
    <line x1="80" y1="40" x2="80" y2="12" stroke="#f8fafc" stroke-width="2.2"/>
    <circle cx="80" cy="10" r="2.6" fill="#fde047"/>
   </svg>
  </div>
 </div>

 <div class="especies-capa">
  <div class="pez-pequeno p1">
   <svg class="pez-cuerpo" viewBox="0 0 64 36" fill="none">
    <path d="M48 18C39 7 22 7 14 18C22 29 39 29 48 18Z" fill="#f59e0b"/>
    <path d="M14 18L3 10V26L14 18Z" fill="#d97706"/>
    <circle cx="40" cy="15.5" r="2" fill="#0f172a"/>
   </svg>
  </div>
  <div class="pez-pequeno p2">
   <svg class="pez-cuerpo" viewBox="0 0 64 36" fill="none">
    <path d="M48 18C39 7 22 7 14 18C22 29 39 29 48 18Z" fill="#38bdf8"/>
    <path d="M14 18L3 10V26L14 18Z" fill="#0284c7"/>
    <circle cx="40" cy="15.5" r="2" fill="#0f172a"/>
   </svg>
  </div>
  <div class="pez-pequeno p3">
   <svg class="pez-cuerpo" viewBox="0 0 64 36" fill="none">
    <path d="M48 18C39 7 22 7 14 18C22 29 39 29 48 18Z" fill="#fb7185"/>
    <path d="M14 18L3 10V26L14 18Z" fill="#e11d48"/>
    <circle cx="40" cy="15.5" r="2" fill="#0f172a"/>
   </svg>
  </div>
  <div class="pez-pequeno p4">
   <svg class="pez-cuerpo" viewBox="0 0 64 36" fill="none">
    <path d="M48 18C39 7 22 7 14 18C22 29 39 29 48 18Z" fill="#34d399"/>
    <path d="M14 18L3 10V26L14 18Z" fill="#059669"/>
    <circle cx="40" cy="15.5" r="2" fill="#0f172a"/>
   </svg>
  </div>
  <div class="pez-pequeno p5">
   <svg class="pez-cuerpo" viewBox="0 0 64 36" fill="none">
    <path d="M48 18C39 7 22 7 14 18C22 29 39 29 48 18Z" fill="#c084fc"/>
    <path d="M14 18L3 10V26L14 18Z" fill="#9333ea"/>
    <circle cx="40" cy="15.5" r="2" fill="#0f172a"/>
   </svg>
  </div>
  <div class="pez-pequeno p6">
   <svg class="pez-cuerpo" viewBox="0 0 64 36" fill="none">
    <path d="M48 18C39 7 22 7 14 18C22 29 39 29 48 18Z" fill="#fde047"/>
    <path d="M14 18L3 10V26L14 18Z" fill="#eab308"/>
    <circle cx="40" cy="15.5" r="2" fill="#0f172a"/>
   </svg>
  </div>
  <div class="pez-pequeno p7">
   <svg class="pez-cuerpo" viewBox="0 0 64 36" fill="none">
    <path d="M48 18C39 7 22 7 14 18C22 29 39 29 48 18Z" fill="#22d3ee"/>
    <path d="M14 18L3 10V26L14 18Z" fill="#0891b2"/>
    <circle cx="40" cy="15.5" r="2" fill="#0f172a"/>
   </svg>
  </div>
  <div class="pez-pequeno p8">
   <svg class="pez-cuerpo" viewBox="0 0 64 36" fill="none">
    <path d="M48 18C39 7 22 7 14 18C22 29 39 29 48 18Z" fill="#fb923c"/>
    <path d="M14 18L3 10V26L14 18Z" fill="#ea580c"/>
    <circle cx="40" cy="15.5" r="2" fill="#0f172a"/>
   </svg>
  </div>
 </div>

 <div class="ola-capa ola-1">
  <svg class="ola-svg" viewBox="0 0 1440 200" preserveAspectRatio="none">
   <path fill="#087fa8" fill-opacity="0.96" d="M0,78 C210,42 410,102 650,76 C900,49 1110,95 1440,62 L1440,200 L0,200 Z"/>
  </svg>
 </div>

 <div class="ola-capa ola-2">
  <svg class="ola-svg" viewBox="0 0 1440 200" preserveAspectRatio="none">
   <path fill="#27b8e8" fill-opacity="0.98" d="M0,92 C230,68 420,112 680,88 C940,65 1160,105 1440,78 L1440,200 L0,200 Z"/>
  </svg>
 </div>
</div>

<div class="auth">
 <div class="auth-header-centrado">
  <div class="auth-titulo-fila">
   <svg width="26" height="26" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round">
    <circle cx="12" cy="5" r="2.2"/>
    <line x1="12" y1="7.2" x2="12" y2="20"/>
    <line x1="8.5" y1="11" x2="15.5" y2="11"/>
    <path d="M5 14a7 7 0 0 0 14 0"/>
   </svg>
   <h2>{{ titulo }}</h2>
  </div>
  <p class="auth-subtitulo-proy">{{ proyecto_titulo }}</p>
 </div>

 {% for cat, m in mensajes %}<div class="{{ cat }}"{% if cat == 'err' %} data-sonido="error"{% endif %}>{{ m }}</div>{% endfor %}

 {% if modo == 'login' %}
  <form method="post" id="form-login">
   <label class="auth-label">Usuario</label>
   <div class="input-icon-wrap">
    <svg class="input-icon-svg" viewBox="0 0 24 24" fill="currentColor"><circle cx="12" cy="8" r="4"/><path d="M4.5 20.5c1.5-4.3 13.5-4.3 15 0z"/></svg>
    <input type="text" id="input-usuario-login" name="usuario" placeholder="Ingresa tu usuario" required autofocus>
   </div>

   <label class="auth-label">Contraseña</label>
   <div class="input-icon-wrap">
    <svg class="input-icon-svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="4" y="11" width="16" height="10" rx="2"/><path d="M8 11V7a4 4 0 0 1 8 0v4"/></svg>
    <input type="password" data-clave name="clave" placeholder="Ingresa tu contraseña" required>
   </div>

   <div class="auth-fila-opciones">
    <label class="auth-check-mostrar"><input type="checkbox" onchange="verClave(this)"> Mostrar contraseña</label>
    <a class="auth-link-olvide" href="{{ url_for('recuperar') }}">Olvidé mi contraseña</a>
   </div>

   <button class="btn-ingresar">Ingresar al sistema</button>
  </form>

  <form method="post" action="{{ url_for('invitado') }}" onsubmit="document.getElementById('nombre-invitado-hidden').value = document.getElementById('input-usuario-login').value;">
   <input type="hidden" name="nombre_invitado" id="nombre-invitado-hidden">
   <button class="btn-invitado-captura">
    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="8" r="4"/><path d="M4.5 20.5c1.5-4.3 13.5-4.3 15 0"/></svg>
    <span>Entrar como Invitado</span>
   </button>
  </form>

  <p class="auth-registro-pie">¿No tienes cuenta? <a href="{{ url_for('registro') }}">Regístrate aquí</a></p>

 {% elif modo == 'registro' %}
  <form method="post">
   <label class="auth-label">Usuario ({{ min_u }}–{{ max_u }} caracteres)</label>
   <div class="input-icon-wrap">
    <svg class="input-icon-svg" viewBox="0 0 24 24" fill="currentColor"><circle cx="12" cy="8" r="4"/><path d="M4.5 20.5c1.5-4.3 13.5-4.3 15 0z"/></svg>
    <input type="text" name="usuario" minlength="{{ min_u }}" maxlength="{{ max_u }}" required autofocus>
   </div>

   <label class="auth-label">Correo electrónico</label>
   <div class="input-icon-wrap">
    <svg class="input-icon-svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="5" width="18" height="14" rx="2"/><polyline points="3 7 12 13 21 7"/></svg>
    <input type="email" name="correo" placeholder="usuario@dominio.com" required>
   </div>

   <label class="auth-label">Contraseña (mín. {{ min_c }} caracteres)</label>
   <div class="input-icon-wrap">
    <svg class="input-icon-svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="4" y="11" width="16" height="10" rx="2"/><path d="M8 11V7a4 4 0 0 1 8 0v4"/></svg>
    <input type="password" data-clave name="clave" minlength="{{ min_c }}" required>
   </div>

   <label class="auth-label">Confirmar contraseña</label>
   <div class="input-icon-wrap">
    <svg class="input-icon-svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="4" y="11" width="16" height="10" rx="2"/><path d="M8 11V7a4 4 0 0 1 8 0v4"/></svg>
    <input type="password" data-clave name="confirmar" minlength="{{ min_c }}" required>
   </div>

   <div class="auth-fila-opciones">
    <label class="auth-check-mostrar"><input type="checkbox" onchange="verClave(this)"> Mostrar contraseña</label>
   </div>

   <button class="btn-ingresar">Crear cuenta</button>
  </form>
  <p class="auth-registro-pie"><a href="{{ url_for('login') }}">← Volver a iniciar sesión</a></p>

 {% elif modo == 'recuperar' %}
  <form method="post">
   <label class="auth-label">Correo electrónico registrado</label>
   <div class="input-icon-wrap">
    <svg class="input-icon-svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="5" width="18" height="14" rx="2"/><polyline points="3 7 12 13 21 7"/></svg>
    <input type="email" name="correo" placeholder="usuario@dominio.com" required autofocus>
   </div>
   <button class="btn-ingresar">Generar enlace de recuperación</button>
  </form>
  {% if enlace %}
  <div class="ok" style="flex-direction:column;align-items:flex-start">
   <div>🔗 Enlace generado (válido por 15 minutos):</div>
   <a href="{{ enlace }}" style="word-break:break-all;font-size:.82rem">{{ enlace }}</a>
  </div>
  {% endif %}
  <p class="auth-registro-pie"><a href="{{ url_for('login') }}">← Volver a iniciar sesión</a></p>

 {% elif modo == 'resetear' %}
  <form method="post">
   <label class="auth-label">Nueva contraseña (mín. {{ min_c }} caracteres)</label>
   <div class="input-icon-wrap">
    <svg class="input-icon-svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="4" y="11" width="16" height="10" rx="2"/><path d="M8 11V7a4 4 0 0 1 8 0v4"/></svg>
    <input type="password" data-clave name="clave" minlength="{{ min_c }}" required autofocus>
   </div>

   <label class="auth-label">Confirmar nueva contraseña</label>
   <div class="input-icon-wrap">
    <svg class="input-icon-svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="4" y="11" width="16" height="10" rx="2"/><path d="M8 11V7a4 4 0 0 1 8 0v4"/></svg>
    <input type="password" data-clave name="confirmar" minlength="{{ min_c }}" required>
   </div>

   <div class="auth-fila-opciones">
    <label class="auth-check-mostrar"><input type="checkbox" onchange="verClave(this)"> Mostrar contraseña</label>
   </div>

   <button class="btn-ingresar">Guardar nueva contraseña</button>
  </form>
  <p class="auth-registro-pie"><a href="{{ url_for('login') }}">← Volver a iniciar sesión</a></p>
 {% endif %}

 <div class="creditos-auth">
  <div><strong>Equipo:</strong> Ian Muñoz-Hector Muñoz · Licenciatura en Informática</div>
  <div><strong>IAs utilizadas:</strong> Claude (Anthropic) y Gemini (Google)</div>
 </div>
</div>
<script>
 document.addEventListener('DOMContentLoaded', function() {
  if (document.querySelector('[data-sonido="error"]')) {
   try {
    var AudioCtx = window.AudioContext || window.webkitAudioContext;
    var ctx = new AudioCtx();
    [0, 0.25].forEach(function(t) {
     var o = ctx.createOscillator(), g = ctx.createGain();
     o.type = 'square';
     o.frequency.value = 440;
     g.gain.setValueAtTime(0.0001, ctx.currentTime + t);
     g.gain.exponentialRampToValueAtTime(0.2, ctx.currentTime + t + 0.01);
     g.gain.exponentialRampToValueAtTime(0.0001, ctx.currentTime + t + 0.2);
     o.connect(g).connect(ctx.destination);
     o.start(ctx.currentTime + t);
     o.stop(ctx.currentTime + t + 0.22);
    });
   } catch (e) {}
  }
 });
</script>
</body></html>"""


def _auth(modo, titulo, **extra):
    return render_template_string(AUTH, modo=modo, titulo=titulo, proyecto_titulo=PROYECTO_TITULO,
                                  min_u=MIN_USUARIO, max_u=MAX_USUARIO, min_c=MIN_CLAVE,
                                  mensajes=get_flashed_messages(with_categories=True), **extra)


@app.route("/login", methods=["GET", "POST"])
def login():
    if "uid" in session and usuario_por_id(session["uid"]) is not None:
        return redirect(url_for("inicio"))
    if request.method == "POST":
        nombre = request.form.get("usuario", "").strip()
        clave = request.form.get("clave", "")
        if bloqueado(nombre):
            flash("⏳ Demasiados intentos fallidos. Espera 5 minutos.", "err")
            return _auth("login", "Registro de Usuarios")
        u = usuario_por_nombre(nombre)
        if not u or not check_password_hash(u["clave_hash"], clave):
            registrar_fallo(nombre)
            flash("❌ Usuario o contraseña incorrectos.", "err")
            return _auth("login", "Registro de Usuarios")
        INTENTOS.pop(nombre.lower(), None)
        session.clear()
        session["uid"] = u["id"]
        session.permanent = True
        return redirect(url_for("admin" if u["es_admin"] else "inicio"))
    return _auth("login", "Registro de Usuarios")


@app.post("/invitado")
def invitado():
    raw_nombre = request.form.get("nombre_invitado", "").strip()
    nombre_limpio = _preparar_nombre_invitado(raw_nombre)
    if nombre_limpio and nombre_en_uso(nombre_limpio):
        flash("⚠️ Ese nombre ya está en uso (registrado o conectado). Elige otro o déjalo vacío.", "err")
        return redirect(url_for("login"))
    inv = crear_invitado(nombre_limpio)
    session.clear()
    session["uid"] = inv["id"]
    session.permanent = False
    return redirect(url_for("inicio"))


@app.route("/registro", methods=["GET", "POST"])
def registro():
    if request.method == "POST":
        nombre = request.form.get("usuario", "").strip()
        correo = request.form.get("correo", "").strip().lower()
        clave = request.form.get("clave", "")
        confirmar = request.form.get("confirmar", "")
        if not nombre_valido(nombre):
            flash(f"⚠️ Usuario inválido ({MIN_USUARIO}–{MAX_USUARIO} caracteres, inicia con letra).", "err")
        elif not re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", correo):
            flash("⚠️ Correo electrónico inválido.", "err")
        elif len(clave) < MIN_CLAVE or clave != confirmar:
            flash(f"⚠️ La contraseña debe tener al menos {MIN_CLAVE} caracteres y coincidir.", "err")
        elif nombre_en_uso(nombre):
            flash("⚠️ Ese nombre de usuario ya está registrado.", "err")
        elif correo_en_uso(correo):
            flash("⚠️ Ese correo ya está registrado.", "err")
        elif clave_en_uso(clave):
            flash("⚠️ Esa contraseña ya está en uso, elige otra.", "err")
        else:
            uid = crear_usuario(nombre, clave, correo)
            session.clear()
            session["uid"] = uid
            session.permanent = True
            return redirect(url_for("inicio"))
    return _auth("registro", "Registro de Nuevo Usuario")


@app.route("/recuperar", methods=["GET", "POST"])
def recuperar():
    enlace = None
    if request.method == "POST":
        correo = request.form.get("correo", "").strip().lower()
        u = usuario_por_correo(correo)
        if not u:
            flash("❌ No existe una cuenta asociada a ese correo.", "err")
        else:
            token = secrets.token_urlsafe(32)
            expira = (datetime.now(timezone.utc) + timedelta(minutes=15)).strftime("%Y-%m-%d %H:%M:%S")
            _consulta("UPDATE usuarios SET token_recuperacion=?, token_expira=? WHERE id=?", (token, expira, u["id"]))
            enlace = url_for("resetear", token=token, _external=True)
            flash("✅ Enlace de recuperación generado correctamente.", "ok")
    return _auth("recuperar", "Recuperar Contraseña", enlace=enlace)


@app.route("/resetear/<token>", methods=["GET", "POST"])
def resetear(token):
    u = usuario_por_token(token)
    if not u or not u["token_expira"]:
        flash("❌ Enlace inválido o ya utilizado.", "err")
        return redirect(url_for("login"))
    if datetime.now(timezone.utc) > datetime.strptime(u["token_expira"], "%Y-%m-%d %H:%M:%S").replace(tzinfo=timezone.utc):
        flash("⏳ El enlace expiró. Solicita uno nuevo.", "err")
        return redirect(url_for("recuperar"))
    if request.method == "POST":
        clave = request.form.get("clave", "")
        confirmar = request.form.get("confirmar", "")
        if len(clave) < MIN_CLAVE or clave != confirmar:
            flash(f"⚠️ La contraseña debe tener al menos {MIN_CLAVE} caracteres y coincidir.", "err")
        elif clave_en_uso(clave, excepto_uid=u["id"]):
            flash("⚠️ Esa contraseña ya está en uso, elige otra.", "err")
        else:
            cambiar_clave(u["id"], clave)
            flash("✅ Contraseña actualizada. Ya puedes iniciar sesión.", "ok")
            return redirect(url_for("login"))
    return _auth("resetear", f"Nueva Contraseña · {u['nombre']}")


@app.post("/salir")
def salir():
    uid = session.get("uid")
    if uid is not None:
        olvidar_sesion(uid)
    session.clear()
    return redirect(url_for("login"))


PLANTILLA_ADMIN = """<!doctype html>
<html lang="es"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>Panel Admin · Proyecto 4</title>""" + CSS_BASE + """
<script>window.seccionInicial = 'cuentas';</script>""" + JS_SPA_TABLAS + """</head><body>

<header class="topbar">
 <div class="topbar-izq">
  <div class="logo-box">""" + SVG_PECES + """</div>
  <button type="button" class="menu-movil-btn" aria-label="Mostrar u ocultar menú" title="Mostrar / ocultar menú" onclick="toggleMenuLateral()">☰</button>
  <div class="topbar-sep"></div>
 </div>
 <div class="topbar-centro">
  <div class="topbar-titulo">Panel de Administración</div>
  <div class="topbar-pildora">{{ proyecto_titulo }}</div>
 </div>
 <div class="topbar-der">
  <div class="topbar-sep"></div>
  <div class="perfil-wrap" id="perfil-wrap">
   <button type="button" class="perfil-trigger" onclick="toggleMenuPerfil(event)">
    <span class="perfil-avatar">
     <svg width="19" height="19" viewBox="0 0 24 24" fill="currentColor"><circle cx="12" cy="8" r="4"/><path d="M4.5 20.5c1.5-4.3 13.5-4.3 15 0z"/></svg>
     <span class="punto-online"></span>
    </span>
    <span>{{ usuario }}</span>
    <span class="perfil-flecha">▼</span>
   </button>
   <div class="perfil-dropdown" onclick="event.stopPropagation()">
    <button type="button" class="drop-item" onclick="abrirModal('modal-perfil')">
     <svg viewBox="0 0 24 24" fill="currentColor"><circle cx="12" cy="8" r="4"/><path d="M4.5 20.5c1.5-4.3 13.5-4.3 15 0z"/></svg>
     <span>Perfil</span>
    </button>
    <button type="button" class="drop-item" onclick="abrirModal('modal-config')">
     <svg viewBox="0 0 24 24" fill="currentColor"><path d="M19.14 12.94c.04-.31.06-.63.06-.94s-.02-.63-.06-.94l2.03-1.58a.5.5 0 0 0 .12-.64l-1.92-3.32a.5.5 0 0 0-.6-.22l-2.39.96a7.1 7.1 0 0 0-1.63-.94l-.36-2.54a.5.5 0 0 0-.5-.42h-3.84a.5.5 0 0 0-.5.42l-.36 2.54c-.58.23-1.12.54-1.63.94l-2.39-.96a.5.5 0 0 0-.6.22L2.71 8.84a.5.5 0 0 0 .12.64l2.03 1.58c-.04.31-.06.63-.06.94s.02.63.06.94l-2.03 1.58a.5.5 0 0 0-.12.64l1.92 3.32c.13.22.39.31.6.22l2.39-.96c.51.4 1.05.71 1.63.94l.36 2.54c.05.24.26.42.5.42h3.84c.24 0 .45-.18.5-.42l.36-2.54c.58-.23 1.12-.54 1.63-.94l2.39.96c.22.09.47 0 .6-.22l1.92-3.32a.5.5 0 0 0-.12-.64l-2.03-1.58zM12 15.5A3.5 3.5 0 1 1 12 8.5a3.5 3.5 0 0 1 0 7z"/></svg>
     <span>Configuración</span>
    </button>
    <button type="button" class="drop-item" onclick="abrirModal('modal-ayuda')">
     <svg viewBox="0 0 24 24" fill="currentColor"><path d="M12 2a10 10 0 1 0 0 20 10 10 0 0 0 0-20zm1 15h-2v-2h2v2zm2.07-7.75-.9.92C13.45 10.9 13 11.5 13 13h-2v-.5c0-1.1.45-2.1 1.17-2.83l1.24-1.26c.37-.36.59-.86.59-1.41a2 2 0 1 0-4 0H8a4 4 0 1 1 8 0c0 .88-.36 1.68-.93 2.25z"/></svg>
     <span>Ayuda</span>
    </button>
    <div class="drop-sep"></div>
    <a class="drop-item" href="{{ url_for('inicio') }}">
     <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M3 10.5L12 3l9 7.5"/><path d="M5 9.5V20h5v-6h4v6h5V9.5"/></svg>
     <span>Ir al Sistema</span>
    </a>
    <div class="drop-sep"></div>
    <form method="post" action="{{ url_for('salir') }}" style="display:block">
     <button class="drop-item salir">
      <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4"/><polyline points="16 17 21 12 16 7"/><line x1="21" y1="12" x2="9" y2="12"/></svg>
      <span>SALIR</span>
     </button>
    </form>
   </div>
  </div>
 </div>
</header>
""" + MODALES_PERFIL + """
<aside class="sidebar">
 <div class="sidebar-label">Panel Admin</div>
 <button type="button" class="nav-btn activo" data-sec="cuentas" onclick="mostrarSeccion('cuentas')">
  <svg viewBox="0 0 24 24" fill="none" stroke-width="2"><circle cx="9" cy="8" r="3.5"/><path d="M3 19c1-3.5 11-3.5 12 0"/><circle cx="17" cy="9" r="2.5"/><path d="M15 19c.6-2.2 5-2.2 6 0"/></svg>
  <span>Cuentas<br>Registradas</span>
 </button>
 <button type="button" class="nav-btn" data-sec="resumen" onclick="mostrarSeccion('resumen')">
  <svg viewBox="0 0 24 24" fill="none" stroke-width="2"><rect x="4" y="13" width="3.5" height="7" rx="1"/><rect x="10.25" y="9" width="3.5" height="11" rx="1"/><rect x="16.5" y="5" width="3.5" height="15" rx="1"/></svg>
  <span>Ejecuciones y<br>Método Alfa</span>
 </button>
 <button type="button" class="nav-btn" data-sec="seguridad" onclick="mostrarSeccion('seguridad')">
  <svg viewBox="0 0 24 24" fill="none" stroke-width="2"><rect x="4" y="11" width="16" height="9" rx="2"/><path d="M8 11V7a4 4 0 0 1 8 0v4"/></svg>
  <span>Clave Admin y<br>Mantenimiento</span>
 </button>
 <div class="sidebar-label" style="margin-top:8px">Navegación</div>
 <a class="nav-btn" href="{{ url_for('inicio') }}">
  <svg viewBox="0 0 24 24" fill="none" stroke-width="2"><path d="M3 10.5L12 3l9 7.5"/><path d="M5 9.5V20h5v-6h4v6h5V9.5"/></svg>
  <span>Volver al Sistema</span>
 </a>
</aside>

<div class="app-shell">
 <main>
  {% for cat, m in mensajes %}<div class="{{ cat }}">{{ m }}</div>{% endfor %}

  <section id="sec-cuentas" class="seccion-panel activa">
   <div class="tarjeta-seccion">
    <h2>👥 1. Cuentas Registradas ({{ cuentas|length }})</h2>
    {% if cuentas %}
    <div class="wrap"><table>
    <tr><th>ID</th><th>Usuario</th><th>Correo</th><th>Creación</th><th>Estado</th><th>Ejecuciones</th><th>Método Alfa</th><th>Cambiar contraseña</th><th>Acciones</th></tr>
    {% for c in cuentas %}
     {% set es_inv = c.es_invitado if c.es_invitado is defined else false %}
     {% set r = resumen_cuenta(c.id, es_inv) %}
     <tr>
      <td><b>{{ 'INV' if es_inv else c.id }}</b></td>
      <td>
       <b>{{ c.nombre }}</b>
       {% if es_inv %}<br><span class="badge-inv">Invitado</span>{% endif %}
      </td>
      <td>{{ c.correo or '—' }}</td>
      <td>{{ fmt_fecha(c.creado) }}</td>
      <td>{{ '🟢 En línea' if r.en_linea else '⚪ Desconectado' }}</td>
      <td>{{ r.ejecuciones }}</td>
      <td><b>{{ r.alfa }}</b></td>
      <td>
       {% if not es_inv %}
       <form method="post" action="{{ url_for('admin_clave', uid=c.id) }}" style="display:flex;gap:6px;align-items:center">
        <input class="sm" type="password" name="nueva" minlength="{{ min_c }}" placeholder="Nueva clave" required>
        <button class="sm">Guardar</button>
       </form>
       {% else %}
       <span style="opacity:.6;font-size:.82rem">Sin contraseña</span>
       {% endif %}
      </td>
      <td style="white-space:nowrap">
       {% if r.en_linea %}<form method="post" action="{{ url_for('admin_desconectar', uid=c.id) }}"><button class="sm">Desconectar</button></form> {% endif %}
       <form method="post" action="{{ url_for('admin_borrar', uid=c.id) }}" onsubmit="return confirm('¿Eliminar {{ 'invitado' if es_inv else 'cuenta' }} {{ c.nombre }}?')"><button class="rojo sm">Eliminar</button></form>
      </td>
     </tr>
    {% endfor %}
    </table></div>
    {% else %}<p>No hay cuentas registradas todavía.</p>{% endif %}
   </div>
  </section>

  <section id="sec-resumen" class="seccion-panel">
   <div class="tarjeta-seccion">
    <h2>📊 2. Ejecuciones Globales y Método Alfa</h2>
    <div class="resumen-grid" style="margin-bottom:16px">
     <div class="mini-card"><small>Total de ejecuciones</small><strong>{{ todas|length }}</strong></div>
     <div class="mini-card"><small>Método Alfa Global</small><strong>{{ alfa_global }}</strong></div>
    </div>
    {% if todas %}
    <div class="wrap"><table>
    <tr><th>ID</th><th>Usuario</th><th>Campo</th><th>Nombre</th><th>Método</th><th>Tiempo</th><th>Fecha</th><th>Borrar</th></tr>
    {% for e in todas %}<tr><td><b>#{{ e.id }}</b></td><td>{{ e.usuario }}</td><td>{{ e.campo }}</td><td>{{ e.nombre }}</td><td>{{ e.metodo }}</td><td><code>{{ "{:,}".format(e.ns) }} ns</code></td><td>{{ e.creado }}</td>
    <td><form method="post" action="{{ url_for('admin_borrar_ejecucion', eid=e.db_id) }}" onsubmit="return confirm('¿Eliminar ejecución #{{ e.id }} de {{ e.usuario }}?')"><button class="rojo sm">✕</button></form></td></tr>{% endfor %}
    </table></div>
    {% else %}<p>Sin ejecuciones registradas aún.</p>{% endif %}
   </div>
  </section>

  <section id="sec-seguridad" class="seccion-panel">
   <div class="tarjeta-seccion">
    <h2>🔐 3. Contraseña Admin y Mantenimiento</h2>
    <form method="post" action="{{ url_for('admin_mi_clave') }}" style="display:flex;gap:10px;flex-wrap:wrap;align-items:center;margin-bottom:18px">
     <input type="password" name="actual" placeholder="Contraseña actual" required>
     <input type="password" name="nueva" minlength="{{ min_c }}" placeholder="Nueva contraseña (mín. {{ min_c }})" required>
     <input type="password" name="confirmar" minlength="{{ min_c }}" placeholder="Confirmar nueva contraseña" required>
     <button>Actualizar clave Admin</button>
    </form>
    <h3>🧹 Mantenimiento de Bitácoras y Registros</h3>
    <p>Archivos temporales en sesiones activas: <b>{{ n_archivos }}</b>.</p>
    <div style="display:flex;gap:10px;flex-wrap:wrap">
     <form method="post" action="{{ url_for('admin_limpiar_archivos') }}" onsubmit="return confirm('¿Borrar todos los archivos de bitácora generados?')"><button class="rojo">🧹 Limpiar bitácoras generadas</button></form>
     <form method="post" action="{{ url_for('admin_limpiar_ejecuciones') }}" onsubmit="return confirm('¿Borrar TODAS las ejecuciones registradas en la base de datos?')"><button class="rojo">🗑️ Borrar todas las ejecuciones</button></form>
    </div>
   </div>
  </section>
 </main>
 <footer class="pie-pagina"><p>Proyecto 4 · Panel Administrativo · <b>Desarrolladores:</b> Ian Muñoz-Hector Muñoz · Licenciatura en Informática</p></footer>
</div>
</body></html>"""


@app.get("/admin")
def admin():
    todas = todas_ejecuciones_db()
    c = Counter(e["metodo"] for e in todas)
    with SESIONES_LOCK:
        c.update(EJECUCIONES_INVITADOS)
    alfa_global = "%s (%d)" % max(c.items(), key=lambda x: x[1]) if c else "—"
    u_db = usuario_por_id(g.uid)
    correo_usuario = u_db["correo"] if u_db and u_db["correo"] else ADMIN_CORREO
    creado_usuario = fmt_fecha(u_db["creado"]) if u_db and u_db["creado"] else "—"
    cuentas_lista = list(cuentas_no_admin()) + invitados_activos()
    return render_template_string(
        PLANTILLA_ADMIN, proyecto_titulo=PROYECTO_TITULO, usuario=g.usuario,
        correo_usuario=correo_usuario, creado_usuario=creado_usuario, es_admin=g.es_admin, es_invitado=False,
        cuentas=cuentas_lista, todas=todas, alfa_global=alfa_global, min_c=MIN_CLAVE,
        n_archivos=len(archivos_generados()), resumen_cuenta=resumen_cuenta,
        fmt_fecha=fmt_fecha, mensajes=get_flashed_messages(with_categories=True)
    )


@app.post("/admin/clave/<int:uid>")
def admin_clave(uid):
    nueva = request.form.get("nueva", "")
    u = usuario_por_id(uid)
    if not u or u["es_admin"]:
        abort(404)
    if len(nueva) < MIN_CLAVE:
        flash(f"⚠️ La contraseña debe tener al menos {MIN_CLAVE} caracteres.", "err")
    elif clave_en_uso(nueva, excepto_uid=uid):
        flash("⚠️ Esa contraseña ya está en uso por otra cuenta.", "err")
    else:
        cambiar_clave(uid, nueva)
        flash(f"✅ Contraseña de '{u['nombre']}' actualizada.", "ok")
    return redirect(url_for("admin"))


@app.post("/admin/mi_clave")
def admin_mi_clave():
    actual, nueva, conf = request.form.get("actual", ""), request.form.get("nueva", ""), request.form.get("confirmar", "")
    u = usuario_por_id(g.uid)
    if not check_password_hash(u["clave_hash"], actual):
        flash("❌ La contraseña actual no es correcta.", "err")
    elif len(nueva) < MIN_CLAVE or nueva != conf:
        flash(f"⚠️ La nueva contraseña debe tener al menos {MIN_CLAVE} caracteres y coincidir.", "err")
    else:
        cambiar_clave(g.uid, nueva)
        flash("✅ Contraseña del administrador actualizada.", "ok")
    return redirect(url_for("admin"))


@app.post("/admin/desconectar/<path:uid>")
def admin_desconectar(uid):
    try:
        uid_int = int(uid)
    except ValueError:
        abort(404)
    u = usuario_por_id(uid_int)
    if not u or u["es_admin"]:
        abort(404)
    olvidar_sesion(uid_int)
    flash(f"🔌 Sesión de '{u['nombre']}' cerrada.", "ok")
    return redirect(url_for("admin"))


@app.post("/admin/borrar/<path:uid>")
def admin_borrar(uid):
    try:
        uid_int = int(uid)
    except ValueError:
        abort(404)
    u = usuario_por_id(uid_int)
    if not u or u["es_admin"]:
        abort(404)
    borrar_cuenta(uid_int)
    flash(f"🗑️ Cuenta '{u['nombre']}' eliminada.", "ok")
    return redirect(url_for("admin"))


@app.post("/admin/borrar_ejecucion/<int:eid>")
def admin_borrar_ejecucion(eid):
    fila = _consulta("SELECT usuario_id FROM ejecuciones WHERE id = ?", (eid,))
    _consulta("DELETE FROM ejecuciones WHERE id = ?", (eid,))
    if fila:
        uid_ej = fila["usuario_id"]
        restantes = _consulta("SELECT id FROM ejecuciones WHERE usuario_id = ? ORDER BY id ASC", (uid_ej,), todos=True)
        for idx_nuevo, r in enumerate(restantes, start=1):
            _consulta("UPDATE ejecuciones SET numero_ejecucion = ? WHERE id = ?", (idx_nuevo, r["id"]))
    flash("🗑️ Ejecución eliminada y numeración reajustada.", "ok")
    return redirect(url_for("admin"))


@app.post("/admin/limpiar_ejecuciones")
def admin_limpiar_ejecuciones():
    _consulta("DELETE FROM ejecuciones")
    with SESIONES_LOCK:
        EJECUCIONES_INVITADOS.clear()
        for s in SESIONES.values():
            with s["lock"]:
                s["st"]["historial"] = []
                s["st"]["historial_sesion"] = []
                s["st"]["bench_campos"] = {}
    flash("🗑️ Historial global de ejecuciones borrado.", "ok")
    return redirect(url_for("admin"))


@app.post("/admin/limpiar_archivos")
def admin_limpiar_archivos():
    for p in archivos_generados():
        p.unlink(missing_ok=True)
    flash("🧹 Bitácoras y archivos generados eliminados.", "ok")
    return redirect(url_for("admin"))


if __name__ == "__main__":
    app.run(debug=True, threaded=True)
