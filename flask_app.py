"""Proyecto 4: Captura Marítima y Registro Pesquero (versión Flask para PythonAnywhere).

Usa el mismo algoritmos.py de la versión Streamlit (sin cambios).
Archivos en la misma carpeta: flask_app.py, algoritmos.py y 15000.xlsx

Cada visitante (navegador) recibe una cookie "sid" y tiene su propio estado:
sus propios datos en RAM, historial, sorteos, bitácoras y archivos generados.
Nadie ve ni modifica lo de los demás.
"""
import random
import re
import shutil
import threading
import time
import uuid
from collections import Counter
from pathlib import Path

from flask import (Flask, abort, g, redirect, render_template_string, request,
                   send_from_directory, url_for)

import algoritmos as alg

CARPETA = Path(__file__).resolve().parent
CARPETA_USUARIOS = CARPETA / "usuarios"  # una subcarpeta por visitante
RUTA_EXCEL = CARPETA / "15000.xlsx"
NOMBRES_CAMPO = {1: "id_embarcacion", 2: "toneladas_capturadas", 3: "fecha_arribo"}

VIDA_SESION = 2 * 3600  # segundos sin actividad antes de borrar la sesión
SID_RE = re.compile(r"^[0-9a-f]{32}$")

app = Flask(__name__)
SESIONES = {}  # sid -> {"st": dict, "lock": RLock, "uso": timestamp}
SESIONES_LOCK = threading.Lock()


class _Estado:
    """Proxy: ST[...] apunta siempre al estado del visitante de la petición actual."""

    def __getitem__(self, k):
        return g.st[k]

    def __setitem__(self, k, v):
        g.st[k] = v

    def __contains__(self, k):
        return k in g.st

    def __bool__(self):
        return bool(g.st)

    def get(self, k, d=None):
        return g.st.get(k, d)

    def clear(self):
        g.st.clear()

    def update(self, *a, **kw):
        g.st.update(*a, **kw)


ST = _Estado()


# ------------------------------------------------------------ lógica
def sortear_busqueda():
    """Disparador aleatorio de búsqueda."""
    ST["busqueda"] = random.choice(["Lineal", "Binaria"])
    ST["resultado"] = None
    ST["error"] = None


def nueva_ejecucion():
    """Disparador aleatorio de ordenación + sorteo del tipo de búsqueda."""
    campo = random.randint(1, 3)
    metodo = random.choice(alg.METODOS[campo])
    ordenado, ns, comp, mov = alg.ordenar(ST["datos"], campo, metodo)
    nombre = NOMBRES_CAMPO[campo]
    ST["ordenado"] = ordenado
    ST["ultimo"] = dict(campo=campo, metodo=metodo, ns=ns, comp=comp, mov=mov)
    ST["msg_orden"] = alg.mensaje_ordenacion(len(ST["datos"]), nombre, metodo, ns, comp, mov)
    alg.guardar_bitacora_ordenacion(g.carpeta, ST["msg_orden"])
    if not ST["historial"]:  # 1ª ejecución: guardar los 15,000 registros ordenados
        alg.guardar_registros_ordenados(g.carpeta, ordenado, nombre)
    ST["historial"].append(
        {"n": len(ST["historial"]) + 1, "campo": campo, "nombre": nombre,
         "metodo": metodo, "ns": ns}
    )
    if "busqueda" not in ST:
        sortear_busqueda()  # solo el primer sorteo (al abrir la página o al eliminar registros)
    elif ST["busqueda"] == "Binaria":
        ST["resultado"] = None  # el resultado de una binaria depende del orden anterior
        ST["error"] = None


def iniciar():
    datos, ns_carga = alg.cargar_excel(RUTA_EXCEL)
    ST.clear()
    ST.update(datos=datos, ns_carga=ns_carga, historial=[], ver_carga=False, ver_orden=False,
              resultado=None, error=None, _mostrar=True)
    nueva_ejecucion()


def reiniciar_total():
    """Borra archivos generados del visitante y recarga todo desde cero
    (lo usan tanto el botón Eliminar como el recargar la página)."""
    for nombre in (alg.BITACORA_ORDENACION, alg.BITACORA_BUSQUEDA, alg.REGISTROS_ORDENADOS):
        ruta = g.carpeta / nombre
        if ruta.exists():
            ruta.unlink()
    iniciar()


# ------------------------------------------------------------ sesiones por visitante
def limpiar_sesiones():
    """Elimina sesiones inactivas (memoria y carpeta de archivos)."""
    ahora = time.time()
    with SESIONES_LOCK:
        viejos = [s for s, v in SESIONES.items() if ahora - v["uso"] > VIDA_SESION]
        for s in viejos:
            SESIONES.pop(s, None)
    for s in viejos:
        shutil.rmtree(CARPETA_USUARIOS / s, ignore_errors=True)


@app.before_request
def preparar_sesion():
    limpiar_sesiones()
    sid = request.cookies.get("sid", "")
    g.nuevo_cookie = False
    if not SID_RE.match(sid):  # sin cookie o inválida (evita rutas maliciosas)
        sid = uuid.uuid4().hex
        g.nuevo_cookie = True
    with SESIONES_LOCK:
        s = SESIONES.get(sid)
        if s is None:
            s = {"st": {}, "lock": threading.RLock(), "uso": 0}
            SESIONES[sid] = s
        s["uso"] = time.time()
    g.sid = sid
    g.st = s["st"]
    g.lock = s["lock"]
    g.carpeta = CARPETA_USUARIOS / sid
    with g.lock:
        if not g.st:  # visitante nuevo: carpeta limpia y carga propia
            shutil.rmtree(g.carpeta, ignore_errors=True)
            g.carpeta.mkdir(parents=True, exist_ok=True)
            iniciar()


@app.after_request
def poner_cookie(resp):
    # Tras una acción (POST) la redirección a "/" debe mostrar el estado tal cual;
    # cualquier otra visita a "/" (recargar con F5, abrir el link) reinicia los datos.
    if request.method == "POST" and g.get("st") is not None:
        with g.lock:
            g.st["_mostrar"] = True
    if g.get("nuevo_cookie"):
        resp.set_cookie("sid", g.sid, max_age=7 * 86400, httponly=True,
                        samesite="Lax", secure=request.is_secure)
    return resp


# ------------------------------------------------------------ plantilla
PLANTILLA = """
<!doctype html>
<html lang="es"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Captura Marítima y Registro Pesquero</title>
<link href="https://fonts.googleapis.com/css2?family=Source+Sans+3:wght@400;600;700&display=swap" rel="stylesheet">
<style>
 :root,[data-tema="streamlit"]{color-scheme:dark;--fondo:#0e1117;--texto:#fafafa;--panel:#0e1117;--borde:#31333f;--fila:#262730;--th:#1a1c24;--acento:#ff4b4b;--titulo:#fafafa;
  --btn-bg:#262730;--btn-tx:#fafafa;--btn-bd:rgba(250,250,250,.2);--rojo:#ff4b4b;
  --ok-bg:rgba(33,195,84,.18);--ok-tx:#5ce488;--ok-bd:#21c354;
  --info-bg:rgba(28,131,225,.18);--info-tx:#c7ebff;--info-bd:#1c83e1;
  --warn-bg:rgba(255,227,18,.12);--warn-tx:#ffffc2;--warn-bd:#ffe312;
  --err-bg:rgba(255,43,43,.14);--err-tx:#ffb3b3;--err-bd:#ff2b2b}
 [data-tema="blanco"]{color-scheme:light;--fondo:#ffffff;--texto:#1b2a38;--panel:#ffffff;--borde:#d5dde6;--fila:#e6ebf1;--th:#eef2f7;--acento:#2f6fb5;--titulo:#1b2a38;
  --btn-bg:#2f6fb5;--btn-tx:#fff;--btn-bd:transparent;--rojo:#c0392b;
  --ok-bg:#e3f6e8;--ok-tx:#14361f;--ok-bd:#2e9d4f;
  --info-bg:#e6f0fb;--info-tx:#12304f;--info-bd:#2f6fb5;
  --warn-bg:#fff6dd;--warn-tx:#4a3a00;--warn-bd:#d9a400;
  --err-bg:#fde7e7;--err-tx:#5a1a14;--err-bd:#c0392b}
 [data-tema="azul"]{color-scheme:light;--fondo:#e3eefb;--texto:#12304f;--panel:#f7fbff;--borde:#a9c4e4;--fila:#cfe0f5;--th:#cfe0f5;--acento:#1f5fa8;--titulo:#0d3a6b;
  --btn-bg:#1f5fa8;--btn-tx:#fff;--btn-bd:transparent;--rojo:#c0392b;
  --ok-bg:#e3f6e8;--ok-tx:#14361f;--ok-bd:#2e9d4f;
  --info-bg:#e6f0fb;--info-tx:#12304f;--info-bd:#2f6fb5;
  --warn-bg:#fff6dd;--warn-tx:#4a3a00;--warn-bd:#d9a400;
  --err-bg:#fde7e7;--err-tx:#5a1a14;--err-bd:#c0392b}
 body{font-family:"Source Sans 3","Source Sans Pro",system-ui,Arial,sans-serif;margin:0;background:var(--fondo);color:var(--texto)}
 main{max-width:1200px;margin:auto;padding:20px}
 h1{font-size:2.2rem;font-weight:700;color:var(--titulo)} h2{margin-top:2rem;border-bottom:1px solid var(--borde);padding-bottom:4px;color:var(--titulo)}
 .ok{background:var(--ok-bg);color:var(--ok-tx);border-left:5px solid var(--ok-bd);padding:12px 16px;margin:10px 0;border-radius:8px}
 .info{background:var(--info-bg);color:var(--info-tx);border-left:5px solid var(--info-bd);padding:12px 16px;margin:10px 0;border-radius:8px}
 .warn{background:var(--warn-bg);color:var(--warn-tx);border-left:5px solid var(--warn-bd);padding:12px 16px;margin:10px 0;border-radius:8px}
 .err{background:var(--err-bg);color:var(--err-tx);border-left:5px solid var(--err-bd);padding:12px 16px;margin:10px 0;border-radius:8px}
 button,.btn{background:var(--btn-bg);color:var(--btn-tx);border:1px solid var(--btn-bd);padding:8px 16px;border-radius:8px;cursor:pointer;font-size:1rem;font-family:inherit;text-decoration:none;display:inline-block}
 button:hover,.btn:hover{border-color:var(--acento);color:var(--acento)}
 button.rojo{background:var(--rojo);color:#fff;border-color:var(--rojo)}
 button.rojo:hover{color:#fff;filter:brightness(1.1)}
 .temas{display:flex;gap:8px;align-items:center;justify-content:flex-end;margin-bottom:6px}
 .temas button{background:var(--panel);color:var(--texto);border:2px solid var(--borde);padding:5px 12px}
 .temas button.activo{border-color:var(--acento);font-weight:700}
 input[type=text],select{padding:8px;border:1px solid var(--borde);border-radius:8px;min-width:260px;background:var(--fila);color:var(--texto);font-family:inherit}
 .wrap{overflow-x:auto;background:var(--panel);border:1px solid var(--borde);border-radius:8px;margin:6px 0}
 table{border-collapse:collapse;font-size:.85rem;width:100%}
 th,td{padding:6px 10px;border-bottom:1px solid var(--fila);white-space:nowrap;text-align:left}
 th{background:var(--th);position:sticky;top:0}
 .cols{display:grid;grid-template-columns:1fr 1fr;gap:14px} @media(max-width:900px){.cols{grid-template-columns:1fr}}
 pre{background:var(--panel);border:1px solid var(--borde);padding:10px;border-radius:8px;overflow-x:auto}
 hr{border:0;border-top:1px solid var(--borde)}
 form{display:inline}
 h2{scroll-margin-top:12px}
 .bloque{margin:18px 0;padding:14px;border:1px solid var(--borde);border-radius:12px;background:var(--panel)}
 .bloque .wrap{border:0;margin:0}
 .bloque-t{display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;gap:8px;margin-bottom:10px}
 .chip{background:var(--th);border:1px solid var(--borde);padding:4px 14px;border-radius:999px;font-weight:700}
 .rango{opacity:.7;font-size:.9rem}
 .separador{text-align:center;letter-spacing:.6em;opacity:.45;font-size:1.4rem;margin:2px 0}
</style>
<script>
 (function(){var t='streamlit';try{t=localStorage.getItem('tema')||'streamlit';}catch(e){}
  document.documentElement.setAttribute('data-tema',t);})();
 function setTema(t){document.documentElement.setAttribute('data-tema',t);
  try{localStorage.setItem('tema',t);}catch(e){}marcar();}
 function marcar(){var t=document.documentElement.getAttribute('data-tema');
  document.querySelectorAll('.temas button').forEach(function(b){
   b.className=(b.getAttribute('data-t')===t)?'activo':'';});}
 document.addEventListener('DOMContentLoaded',marcar);
</script></head><body><main>

<div class="temas"><span>Color:</span>
 <button type="button" data-t="streamlit" onclick="setTema('streamlit')">⚫ Oscuro</button>
 <button type="button" data-t="blanco" onclick="setTema('blanco')">⚪ Blanco</button>
 <button type="button" data-t="azul" onclick="setTema('azul')">🔵 Azul</button>
</div>


<h1>🐟 Captura Marítima y Registro Pesquero Ribereño y de Alta Mar</h1>
<p>Proyecto que procesa <b>15,000 registros de arribo</b> de CONAPESCA/SEMAR/INAPESCA
(Golfo de México, Mar de Cortés y Pacífico). Se ordenan los registros con un método elegido
<b>al azar</b> y luego se busca un dato con búsqueda lineal o binaria, midiendo el rendimiento
de cada algoritmo en nanosegundos.</p>

<div class="ok">Se cargaron {{ "{:,}".format(n_datos) }} registros en memoria RAM en {{ "{:,}".format(ns_carga) }} nanosegundos.</div>

{% macro tabla(filas, numerar=False) %}
<div class="wrap"><table>
<tr>{% if numerar %}<th>#</th>{% endif %}{% for c in columnas %}<th>{{ c }}</th>{% endfor %}</tr>
{% for f in filas %}<tr>{% if numerar %}<td><b>{{ loop.index }}</b></td>{% endif %}{% for v in f %}<td>{{ v }}</td>{% endfor %}</tr>{% endfor %}
</table></div>
{% endmacro %}

<h2 id="registros">Registros cargados</h2>
<form method="post" action="{{ url_for('alternar_carga') }}">
 <button>{{ 'Ocultar' if ver_carga else 'Mostrar' }} primeros 30 y últimos 30</button></form>
{% if ver_carga %}
<div class="bloque">
 <div class="bloque-t"><span class="chip">🔼 Primeros 30 registros</span>
  <span class="rango">Registros 1 al 30 de {{ "{:,}".format(n_datos) }}</span></div>
 {{ tabla(primeros, true) }}
</div>
<div class="separador">⋯</div>
<div class="bloque">
 <div class="bloque-t"><span class="chip">🔽 Últimos 30 registros</span>
  <span class="rango">Registros {{ "{:,}".format(n_datos - 29) }} al {{ "{:,}".format(n_datos) }} de {{ "{:,}".format(n_datos) }}</span></div>
 {{ tabla(ultimos, true) }}
</div>
{% endif %}

<h2 id="ordenamiento">Ordenamiento (disparador aleatorio)</h2>
<form method="post" action="{{ url_for('reordenar') }}"><button>🔄 Volver a ordenar (nuevo sorteo aleatorio)</button></form>
<div class="info">Campo clave sorteado: <b>{{ u.campo }} ({{ nombre_campo }})</b> · Método sorteado: <b>{{ u.metodo }}</b></div>
<div class="ok">{{ msg_orden }} (guardado en bitacora_ordenacion.txt)</div>
<form method="post" action="{{ url_for('alternar_orden') }}">
 <button>{{ 'Ocultar' if ver_orden else 'Mostrar' }} primeros 30 y últimos 30 ordenados</button></form>
{% if ver_orden %}
<div class="bloque">
 <div class="bloque-t"><span class="chip">🔼 Primeros 30 ordenados</span>
  <span class="rango">Posiciones 1 al 30 de {{ "{:,}".format(n_datos) }}</span></div>
 {{ tabla(ord_primeros, true) }}
</div>
<div class="separador">⋯</div>
<div class="bloque">
 <div class="bloque-t"><span class="chip">🔽 Últimos 30 ordenados</span>
  <span class="rango">Posiciones {{ "{:,}".format(n_datos - 29) }} al {{ "{:,}".format(n_datos) }} de {{ "{:,}".format(n_datos) }}</span></div>
 {{ tabla(ord_ultimos, true) }}
</div>
{% endif %}

<h2 id="busqueda">Búsqueda (disparador aleatorio)</h2>
<form method="post" action="{{ url_for('resortear') }}"><button>🔄 Nuevo sorteo de búsqueda</button></form>
<div class="info">Tipo de búsqueda sorteado: <b>{{ busqueda }}</b></div>

{% if busqueda == 'Binaria' %}
 <p><b>[VALIDACIÓN DE SEGURIDAD]</b> Verificando estado físico de la memoria...<br>
 El campo clave requerido para la búsqueda es: <b>[{{ nombre_campo }}]</b><br>
 Estado del campo en memoria: <b>YA ORDENADO PREVIAMENTE.</b></p>
{% else %}
 <p>Puedes buscar en cualquier campo (clave o informativo).</p>
{% endif %}

<form method="post" action="{{ url_for('buscar') }}">
 {% if busqueda == 'Lineal' %}
  <select name="campo">
   {% for c in columnas %}<option value="{{ loop.index0 }}" {{ 'selected' if loop.index0 == campo_sel }}>{{ c }}</option>{% endfor %}
  </select>
 {% endif %}
 <input type="text" name="dato" placeholder="Introduzca el dato a buscar" required>
 <button>Buscar</button>
</form>

{% if error %}<div class="err">{{ error }}</div>{% endif %}
{% if r %}
 <div class="ok">{{ r.msg }} (guardado en bitacora_busqueda.txt)</div>
 {% if r.n > 0 %}
  <p>Dato encontrado en la posición indexada de memoria RAM [Fila {{ r.fila }}].</p>
  <pre>{{ r.ficha }}</pre>
  {% if r.n > 1 %}
   <small>Hay {{ "{:,}".format(r.n) }} registros con ese valor (se muestran hasta 100).</small>
   <p>Filas: {{ r.filas_txt }}</p>
   {{ tabla(r.tabla) }}
  {% endif %}
 {% else %}
  <div class="warn">No se encontró '{{ r.dato }}' en {{ r.campo }}.</div>
 {% endif %}
{% endif %}

<h2>Registro de ejecuciones</h2>
<div class="wrap"><table>
<tr><th>Ejecución #</th><th>Campo Clave Seleccionado (1-3)</th><th>Nombre del Campo</th>
<th>Método de Ordenamiento Asignado</th><th>Tiempo de Ejecución (ns)</th></tr>
{% for h in historial %}<tr><td>{{ h.n }}</td><td>{{ h.campo }}</td><td>{{ h.nombre }}</td>
<td>{{ h.metodo }}</td><td>{{ "{:,}".format(h.ns) }}</td></tr>{% endfor %}
</table></div>

<h2>Método Alfa (selección de métodos de ordenamiento)</h2>
<div class="wrap"><table>
<tr><th>Método</th><th>Veces seleccionado</th></tr>
{% for m, v in conteo %}<tr><td>{{ m }}</td><td>{{ v }}</td></tr>{% endfor %}
</table></div>
<div class="ok">Método Alfa (el más seleccionado): <b>{{ alfa[0] }}</b> con {{ alfa[1] }} selección(es).</div>

<h2>Archivos generados</h2>
{% for nombre, existe in archivos %}
 {% if existe %}<a class="btn" href="{{ url_for('descargar', nombre=nombre) }}">⬇️ {{ nombre }}</a>
 {% else %}<small>{{ nombre }}: aún no se genera</small>{% endif %}
{% endfor %}

<hr style="margin-top:2rem">
<p><small>El programa ha finalizado su ejecución. Las bitácoras han sido actualizadas.</small></p>

<form method="post" action="{{ url_for('eliminar') }}">
 <button class="rojo">🗑️ Eliminar registros y recargar página</button></form>

</main></body></html>
"""


# ------------------------------------------------------------ rutas
@app.get("/")
def inicio():
    with g.lock:
        if not ST.get("_mostrar"):  # recarga del navegador: reiniciar datos
            reiniciar_total()
        ST["_mostrar"] = False
        datos, ordenado, u = ST["datos"], ST["ordenado"], ST["ultimo"]
        conteo = Counter(h["metodo"] for h in ST["historial"])
        todos = sorted({m for ms in alg.METODOS.values() for m in ms})
        alfa = max(conteo.items(), key=lambda x: x[1])
        archivos = [(n, (g.carpeta / n).exists()) for n in
                    (alg.BITACORA_ORDENACION, alg.BITACORA_BUSQUEDA, alg.REGISTROS_ORDENADOS)]
        return render_template_string(
            PLANTILLA,
            columnas=alg.COLUMNAS, n_datos=len(datos), ns_carga=ST["ns_carga"],
            ver_carga=ST["ver_carga"], ver_orden=ST.get("ver_orden", False), primeros=datos[:30], ultimos=datos[-30:],
            u=u, nombre_campo=NOMBRES_CAMPO[u["campo"]], msg_orden=ST["msg_orden"],
            ord_primeros=ordenado[:30], ord_ultimos=ordenado[-30:],
            busqueda=ST["busqueda"], campo_sel=ST.get("campo_sel", 0),
            error=ST.get("error"), r=ST.get("resultado"),
            historial=ST["historial"], conteo=[(m, conteo.get(m, 0)) for m in todos],
            alfa=alfa, archivos=archivos,
        )


@app.post("/alternar")
def alternar_carga():
    with g.lock:
        ST["ver_carga"] = not ST["ver_carga"]
    return redirect(url_for("inicio", _anchor="registros"))


@app.post("/alternar_orden")
def alternar_orden():
    with g.lock:
        ST["ver_orden"] = not ST.get("ver_orden", False)
    return redirect(url_for("inicio", _anchor="ordenamiento"))


@app.post("/reordenar")
def reordenar():
    with g.lock:
        nueva_ejecucion()
    return redirect(url_for("inicio", _anchor="ordenamiento"))


@app.post("/resortear")
def resortear():
    with g.lock:
        sortear_busqueda()
    return redirect(url_for("inicio", _anchor="busqueda"))


@app.post("/buscar")
def buscar():
    with g.lock:
        datos, u = ST["datos"], ST["ultimo"]
        k = alg.CAMPOS_CLAVE[u["campo"]]
        dato = request.form.get("dato", "").strip()
        if not dato:
            return redirect(url_for("inicio", _anchor="busqueda"))
        if ST["busqueda"] == "Binaria":
            col = k
        else:
            try:
                col = int(request.form.get("campo", 0))
            except ValueError:
                col = 0
            col = min(max(col, 0), len(alg.COLUMNAS) - 1)
            ST["campo_sel"] = col
        campo_buscado = alg.COLUMNAS[col]
        muestra = datos[0][col]
        try:
            if isinstance(muestra, int):
                valor = int(dato)
            elif isinstance(muestra, float):
                valor = float(dato)
            else:
                valor = dato
        except ValueError:
            ST["error"] = "El dato no tiene el formato del campo (se esperaba un número)."
            ST["resultado"] = None
            return redirect(url_for("inicio", _anchor="busqueda"))

        if ST["busqueda"] == "Binaria":
            enc, filas, ns, comp = alg.busqueda_binaria(ST["ordenado"], k, valor)
            metodo_b = "Búsqueda Binaria"
        else:
            enc, filas, ns, comp = alg.busqueda_lineal(datos, col, valor)
            metodo_b = "Búsqueda Lineal"
        msg = alg.mensaje_busqueda(len(datos), campo_buscado, metodo_b, ns, comp)
        alg.guardar_bitacora_busqueda(g.carpeta, msg)
        ST["error"] = None
        ST["resultado"] = dict(
            msg=msg, dato=dato, campo=campo_buscado, n=len(enc),
            fila=filas[0] if filas else None,
            ficha=alg.ficha_registro(enc[0], filas[0]) if enc else "",
            filas_txt=", ".join(str(f) for f in filas[:100]),
            tabla=enc[:100],
        )
    return redirect(url_for("inicio", _anchor="busqueda"))


@app.post("/eliminar")
def eliminar():
    """Borra bitácoras y registros ordenados DE ESTE VISITANTE y recarga todo desde cero."""
    with g.lock:
        reiniciar_total()
    return redirect(url_for("inicio"))


@app.get("/descargar/<nombre>")
def descargar(nombre):
    permitidos = {alg.BITACORA_ORDENACION, alg.BITACORA_BUSQUEDA, alg.REGISTROS_ORDENADOS}
    if nombre not in permitidos or not (g.carpeta / nombre).exists():
        abort(404)
    return send_from_directory(g.carpeta, nombre, as_attachment=True)


if __name__ == "__main__":  # prueba local: python flask_app.py
    app.run(debug=True)
