"""Proyecto 4: Captura Marítima y Registro Pesquero (versión Flask para PythonAnywhere).

Usa el mismo algoritmos.py de la versión Streamlit (sin cambios).
Archivos en la misma carpeta: flask_app.py, algoritmos.py y 15000.xlsx
"""
import random
import threading
from collections import Counter
from pathlib import Path

from flask import Flask, abort, redirect, render_template_string, request, send_from_directory, url_for

import algoritmos as alg

CARPETA = Path(__file__).resolve().parent
RUTA_EXCEL = CARPETA / "15000.xlsx"
NOMBRES_CAMPO = {1: "id_embarcacion", 2: "toneladas_capturadas", 3: "fecha_arribo"}

app = Flask(__name__)
LOCK = threading.RLock()
ST = {}  # estado en memoria (equivale al session_state de Streamlit)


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
    alg.guardar_bitacora_ordenacion(CARPETA, ST["msg_orden"])
    if not ST["historial"]:  # 1ª ejecución: guardar los 15,000 registros ordenados
        alg.guardar_registros_ordenados(CARPETA, ordenado, nombre)
    ST["historial"].append(
        {"n": len(ST["historial"]) + 1, "campo": campo, "nombre": nombre,
         "metodo": metodo, "ns": ns}
    )
    sortear_busqueda()


def iniciar():
    datos, ns_carga = alg.cargar_excel(RUTA_EXCEL)
    ST.clear()
    ST.update(datos=datos, ns_carga=ns_carga, historial=[], ver_carga=False,
              resultado=None, error=None)
    nueva_ejecucion()


@app.before_request
def asegurar_datos():
    with LOCK:
        if not ST:
            iniciar()


# ------------------------------------------------------------ plantilla
PLANTILLA = """
<!doctype html>
<html lang="es"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Captura Marítima y Registro Pesquero</title>
<style>
 body{font-family:system-ui,Arial,sans-serif;margin:0;background:#f4f7fa;color:#1b2a38}
 main{max-width:1200px;margin:auto;padding:20px}
 h1{font-size:1.7rem} h2{margin-top:2rem;border-bottom:2px solid #cfd8e3;padding-bottom:4px}
 .ok{background:#e3f6e8;border-left:5px solid #2e9d4f;padding:10px 14px;margin:10px 0;border-radius:4px}
 .info{background:#e6f0fb;border-left:5px solid #2f6fb5;padding:10px 14px;margin:10px 0;border-radius:4px}
 .warn{background:#fff6dd;border-left:5px solid #d9a400;padding:10px 14px;margin:10px 0;border-radius:4px}
 .err{background:#fde7e7;border-left:5px solid #c0392b;padding:10px 14px;margin:10px 0;border-radius:4px}
 button,.btn{background:#2f6fb5;color:#fff;border:0;padding:8px 16px;border-radius:6px;cursor:pointer;font-size:.95rem;text-decoration:none;display:inline-block}
 button.rojo{background:#c0392b}
 input[type=text],select{padding:7px;border:1px solid #aab7c4;border-radius:6px;min-width:260px}
 .wrap{overflow-x:auto;background:#fff;border:1px solid #d5dde6;border-radius:6px;margin:6px 0}
 table{border-collapse:collapse;font-size:.8rem;width:100%}
 th,td{padding:4px 8px;border-bottom:1px solid #e6ebf1;white-space:nowrap;text-align:left}
 th{background:#eaf0f6;position:sticky;top:0}
 .cols{display:grid;grid-template-columns:1fr 1fr;gap:14px} @media(max-width:900px){.cols{grid-template-columns:1fr}}
 pre{background:#fff;border:1px solid #d5dde6;padding:10px;border-radius:6px;overflow-x:auto}
 form{display:inline}
</style></head><body><main>

<h1>🐟 Captura Marítima y Registro Pesquero Ribereño y de Alta Mar</h1>
<p>Proyecto que procesa <b>15,000 registros de arribo</b> de CONAPESCA/SEMAR/INAPESCA
(Golfo de México, Mar de Cortés y Pacífico). Se ordenan los registros con un método elegido
<b>al azar</b> y luego se busca un dato con búsqueda lineal o binaria, midiendo el rendimiento
de cada algoritmo en nanosegundos.</p>

<div class="ok">Se cargaron {{ "{:,}".format(n_datos) }} registros en memoria RAM en {{ "{:,}".format(ns_carga) }} nanosegundos.</div>

{% macro tabla(filas) %}
<div class="wrap"><table>
<tr>{% for c in columnas %}<th>{{ c }}</th>{% endfor %}</tr>
{% for f in filas %}<tr>{% for v in f %}<td>{{ v }}</td>{% endfor %}</tr>{% endfor %}
</table></div>
{% endmacro %}

<h2>Registros cargados</h2>
<form method="post" action="{{ url_for('alternar_carga') }}">
 <button>{{ 'Ocultar' if ver_carga else 'Mostrar' }} primeros 30 y últimos 30</button></form>
{% if ver_carga %}
<div class="cols">
 <div><small>Primeros 30</small>{{ tabla(primeros) }}</div>
 <div><small>Últimos 30</small>{{ tabla(ultimos) }}</div>
</div>
{% endif %}

<h2>Ordenamiento (disparador aleatorio)</h2>
<form method="post" action="{{ url_for('reordenar') }}"><button>🔄 Volver a ordenar (nuevo sorteo aleatorio)</button></form>
<div class="info">Campo clave sorteado: <b>{{ u.campo }} ({{ nombre_campo }})</b> · Método sorteado: <b>{{ u.metodo }}</b></div>
<div class="ok">{{ msg_orden }} (guardado en bitacora_ordenacion.txt)</div>
<div class="cols">
 <div><small>Primeros 30 ordenados</small>{{ tabla(ord_primeros) }}</div>
 <div><small>Últimos 30 ordenados</small>{{ tabla(ord_ultimos) }}</div>
</div>

<h2>Búsqueda (disparador aleatorio)</h2>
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
    with LOCK:
        datos, ordenado, u = ST["datos"], ST["ordenado"], ST["ultimo"]
        conteo = Counter(h["metodo"] for h in ST["historial"])
        todos = sorted({m for ms in alg.METODOS.values() for m in ms})
        alfa = max(conteo.items(), key=lambda x: x[1])
        archivos = [(n, (CARPETA / n).exists()) for n in
                    (alg.BITACORA_ORDENACION, alg.BITACORA_BUSQUEDA, alg.REGISTROS_ORDENADOS)]
        return render_template_string(
            PLANTILLA,
            columnas=alg.COLUMNAS, n_datos=len(datos), ns_carga=ST["ns_carga"],
            ver_carga=ST["ver_carga"], primeros=datos[:30], ultimos=datos[-30:],
            u=u, nombre_campo=NOMBRES_CAMPO[u["campo"]], msg_orden=ST["msg_orden"],
            ord_primeros=ordenado[:30], ord_ultimos=ordenado[-30:],
            busqueda=ST["busqueda"], campo_sel=ST.get("campo_sel", 0),
            error=ST.get("error"), r=ST.get("resultado"),
            historial=ST["historial"], conteo=[(m, conteo.get(m, 0)) for m in todos],
            alfa=alfa, archivos=archivos,
        )


@app.post("/alternar")
def alternar_carga():
    with LOCK:
        ST["ver_carga"] = not ST["ver_carga"]
    return redirect(url_for("inicio"))


@app.post("/reordenar")
def reordenar():
    with LOCK:
        nueva_ejecucion()
    return redirect(url_for("inicio"))


@app.post("/resortear")
def resortear():
    with LOCK:
        sortear_busqueda()
    return redirect(url_for("inicio"))


@app.post("/buscar")
def buscar():
    with LOCK:
        datos, u = ST["datos"], ST["ultimo"]
        k = alg.CAMPOS_CLAVE[u["campo"]]
        dato = request.form.get("dato", "").strip()
        if not dato:
            return redirect(url_for("inicio"))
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
            return redirect(url_for("inicio"))

        if ST["busqueda"] == "Binaria":
            enc, filas, ns, comp = alg.busqueda_binaria(ST["ordenado"], k, valor)
            metodo_b = "Búsqueda Binaria"
        else:
            enc, filas, ns, comp = alg.busqueda_lineal(datos, col, valor)
            metodo_b = "Búsqueda Lineal"
        msg = alg.mensaje_busqueda(len(datos), campo_buscado, metodo_b, ns, comp)
        alg.guardar_bitacora_busqueda(CARPETA, msg)
        ST["error"] = None
        ST["resultado"] = dict(
            msg=msg, dato=dato, campo=campo_buscado, n=len(enc),
            fila=filas[0] if filas else None,
            ficha=alg.ficha_registro(enc[0], filas[0]) if enc else "",
            filas_txt=", ".join(str(f) for f in filas[:100]),
            tabla=enc[:100],
        )
    return redirect(url_for("inicio"))


@app.post("/eliminar")
def eliminar():
    """Borra bitácoras y registros ordenados, y recarga todo desde cero."""
    with LOCK:
        for nombre in (alg.BITACORA_ORDENACION, alg.BITACORA_BUSQUEDA, alg.REGISTROS_ORDENADOS):
            ruta = CARPETA / nombre
            if ruta.exists():
                ruta.unlink()
        iniciar()
    return redirect(url_for("inicio"))


@app.get("/descargar/<nombre>")
def descargar(nombre):
    permitidos = {alg.BITACORA_ORDENACION, alg.BITACORA_BUSQUEDA, alg.REGISTROS_ORDENADOS}
    if nombre not in permitidos or not (CARPETA / nombre).exists():
        abort(404)
    return send_from_directory(CARPETA, nombre, as_attachment=True)


if __name__ == "__main__":  # prueba local: python flask_app.py
    app.run(debug=True)
