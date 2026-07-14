#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Servidor de la nueva interfaz web (reemplaza a Tkinter). Usa la misma
lógica de negocio ya probada en logica.py — este archivo solo conecta
esa lógica con el navegador.

Uso:
    python3 app_web.py

Abre una ventana de Chrome/Edge en "modo app" (sin barra de
direcciones) apuntando al servidor local, para que se sienta como un
programa de escritorio y no como una página web cualquiera.
"""

import os
import sys
import shutil
import threading
import subprocess
import webbrowser
import datetime
from werkzeug.utils import secure_filename
from flask import Flask, jsonify, request, send_file, send_from_directory

import logica

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
STATIC_DIR = os.path.join(BASE_DIR, "web") if os.path.isdir(os.path.join(BASE_DIR, "web")) else BASE_DIR
PUERTO = 8765

app = Flask(__name__, static_folder=STATIC_DIR, static_url_path="")


@app.route("/")
def index():
    return send_from_directory(STATIC_DIR, "index.html")


@app.route("/api/inicio")
def api_inicio():
    """Todo lo que la pantalla necesita para armarse la primera vez:
    lista de movimientos, secciones/campos, y valores por defecto."""
    return jsonify({
        "movimientos": logica.MOVIMIENTOS,
        "secciones": [
            {"titulo": titulo, "campos": [{"clave": k, "etiqueta": e} for k, e in campos]}
            for titulo, campos in logica.SECCIONES_DATOS_GENERALES
        ],
        "valores_por_defecto": {
            "titulo_tramite": logica.DEFAULT_TITULO,
            "concesion_modalidad": logica.DEFAULT_MODALIDAD,
            "concesion_region": logica.DEFAULT_REGION,
            "titular_calle": logica.DEFAULT_CALLE,
            "tramite_calle": logica.DEFAULT_CALLE,
        },
    })


@app.route("/api/movimiento_cambiado", methods=["POST"])
def api_movimiento_cambiado():
    """Cuando el usuario elige un Movimiento distinto: dice si lleva
    prórroga y si debe ocultarse el campo Folio largo / la pestaña de
    Vehículo de Baja (movimientos de un solo vehículo)."""
    datos = request.get_json(force=True)
    titulo = datos.get("titulo_tramite", "")
    return jsonify({
        "tiene_prorroga": logica.tiene_prorroga(titulo),
        "vehiculo_unico": logica.usa_vehiculo_unico(titulo),
        "es_k00": logica.es_baja_k00(titulo),
    })


@app.route("/api/autocompletar_cp", methods=["POST"])
def api_autocompletar_cp():
    datos = request.get_json(force=True)
    resultado = logica.autollenar_cp(datos.get("cp", ""))
    if not resultado:
        return jsonify({"encontrado": False})
    municipio, estado = resultado
    return jsonify({"encontrado": True, "municipio": municipio, "estado": estado})


@app.route("/api/autocompletar_clave", methods=["POST"])
def api_autocompletar_clave():
    datos = request.get_json(force=True)
    municipio = logica.autollenar_municipio_operacion(datos.get("clave", ""))
    return jsonify({"encontrado": municipio is not None, "municipio_operacion": municipio})


@app.route("/api/calcular_vencimiento", methods=["POST"])
def api_calcular_vencimiento():
    datos = request.get_json(force=True)
    vencimiento = logica.calcular_fecha_vencimiento(datos.get("otorgamiento", ""))
    return jsonify({"vencimiento": vencimiento})


@app.route("/api/generar", methods=["POST"])
def api_generar():
    datos = request.get_json(force=True)
    campos = datos.get("campos", {})
    prorroga_activa = bool(datos.get("prorroga_activa", True))

    contexto = {k: (v or "").strip().upper() if k not in
                ("fecha_dia", "fecha_mes", "fecha_anio", "titulo_tramite")
                else (v or "").strip()
                for k, v in campos.items()}

    if not prorroga_activa:
        contexto["anios_prorrogados"] = ""
        contexto["concesion_fecha_prorroga"] = ""

    plantilla = logica.plantilla_actual(contexto.get("titulo_tramite", ""), prorroga_activa)
    if not os.path.exists(plantilla):
        return jsonify({"error": f"No se encontró la plantilla: {os.path.basename(plantilla)}"}), 400

    nombre_archivo = "documento_generado.docx"
    folio = contexto.get("folio") or contexto.get("folio_corto")
    if folio:
        seguro = "".join(c for c in folio if c.isalnum() or c in "-_")
        codigo = logica.codigo_movimiento(contexto.get("titulo_tramite", "")) or "documento"
        nombre_archivo = f"{codigo}_{seguro}.docx"

    salida_tmp = os.path.join(BASE_DIR, "_tmp_" + nombre_archivo)
    try:
        logica.render_docx(plantilla, salida_tmp, contexto)
    except Exception as e:
        return jsonify({"error": str(e)}), 500

    logica.guardar_registro({
        "fecha_hora": datetime.datetime.now().strftime("%d/%m/%Y %H:%M"),
        "folio": folio or "",
        "movimiento": logica.codigo_movimiento(contexto.get("titulo_tramite", "")),
        "titular": contexto.get("titular_nombre", ""),
        "placa": contexto.get("placa_principal", ""),
        "archivo": nombre_archivo,
    })

    respuesta = send_file(salida_tmp, as_attachment=True, download_name=nombre_archivo)

    @respuesta.call_on_close
    def _limpiar():
        try:
            os.remove(salida_tmp)
        except OSError:
            pass

    return respuesta


@app.route("/api/tramites", methods=["GET"])
def api_listar_tramites():
    return jsonify({
        "tramites": logica.cargar_tramites(),
        "estados": logica.ESTADOS_TRAMITE,
        "movimientos": logica.MOVIMIENTOS,
    })


@app.route("/api/tramites", methods=["POST"])
def api_crear_tramite():
    datos = request.get_json(force=True)
    tramite = logica.crear_tramite(datos)
    return jsonify(tramite), 201


@app.route("/api/tramites/<tramite_id>", methods=["PUT"])
def api_actualizar_tramite(tramite_id):
    datos = request.get_json(force=True)
    tramite = logica.actualizar_tramite(tramite_id, datos)
    if not tramite:
        return jsonify({"error": "Trámite no encontrado"}), 404
    return jsonify(tramite)


@app.route("/api/tramites/<tramite_id>", methods=["DELETE"])
def api_eliminar_tramite(tramite_id):
    if not logica.eliminar_tramite(tramite_id):
        return jsonify({"error": "Trámite no encontrado"}), 404
    return jsonify({"ok": True})


@app.route("/api/tramites/<tramite_id>/archivo", methods=["POST"])
def api_subir_archivo_tramite(tramite_id):
    archivo = request.files.get("archivo")
    if not archivo or not archivo.filename:
        return jsonify({"error": "No se recibió ningún archivo"}), 400

    nombre_seguro = secure_filename(archivo.filename)
    if not nombre_seguro:
        return jsonify({"error": "Nombre de archivo no válido"}), 400

    tramite = logica.guardar_archivo_tramite(tramite_id, nombre_seguro, archivo.read())
    if not tramite:
        return jsonify({"error": "Trámite no encontrado"}), 404
    return jsonify(tramite)


@app.route("/api/tramites/<tramite_id>/archivo", methods=["GET"])
def api_descargar_archivo_tramite(tramite_id):
    ruta, nombre = logica.ruta_archivo_tramite(tramite_id)
    if not ruta:
        return jsonify({"error": "Este trámite no tiene archivo final guardado"}), 404
    return send_file(ruta, as_attachment=True, download_name=nombre)


def _abrir_ventana():
    """Abre Chrome o Edge en modo app (sin barra de direcciones). Si no
    encuentra ninguno de los dos, abre el navegador normal como
    respaldo."""
    url = f"http://127.0.0.1:{PUERTO}"
    candidatos_windows = [
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    ]
    candidatos_mac = [
        "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
        "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
    ]
    candidatos_linux = ["google-chrome", "chromium-browser", "microsoft-edge"]

    if sys.platform.startswith("win"):
        candidatos = candidatos_windows
    elif sys.platform == "darwin":
        candidatos = candidatos_mac
    else:
        candidatos = candidatos_linux

    for candidato in candidatos:
        ruta = candidato if os.path.isabs(candidato) else shutil.which(candidato)
        if ruta and (os.path.exists(ruta) or not os.path.isabs(candidato)):
            try:
                subprocess.Popen([ruta, f"--app={url}", "--window-size=1360,840"])
                return
            except Exception:
                continue

    webbrowser.open(url)


if __name__ == "__main__":
    threading.Timer(1.0, _abrir_ventana).start()
    app.run(host="127.0.0.1", port=PUERTO, debug=False)
