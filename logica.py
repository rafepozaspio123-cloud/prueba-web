#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Lógica de negocio del generador de documentos — SIN nada de interfaz
gráfica. La usan tanto la app de escritorio (Tkinter) como la nueva app
web (Flask). Aquí no hay tkinter ni flask, solo funciones y datos.
"""

import os
import re
import csv
import json
import uuid
import zipfile
import datetime
import calendar
from xml.sax.saxutils import escape as xml_escape

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_PATH = os.path.join(BASE_DIR, "plantilla.docx")
TEMPLATE_INSCRIPCION_PATH = os.path.join(BASE_DIR, "plantilla_inscripcion.docx")
TEMPLATE_K00_PATH = os.path.join(BASE_DIR, "plantilla_baja_k00.docx")
TEMPLATE_SIN_PRORROGA_PATH = os.path.join(BASE_DIR, "plantilla_sin_prorroga.docx")
CODIGOS_POSTALES_PATH = os.path.join(BASE_DIR, "codigos_postales.csv")
REGISTRO_PATH = os.path.join(BASE_DIR, "registro_documentos.csv")
REGISTRO_COLUMNAS = ["fecha_hora", "folio", "movimiento", "titular", "placa", "archivo"]

TRAMITES_PATH = os.path.join(BASE_DIR, "tramites.json")
TRAMITES_ARCHIVOS_DIR = os.path.join(BASE_DIR, "tramites_archivos")
ESTADOS_TRAMITE = ["Pendiente", "En proceso", "Terminado"]


def cargar_codigos_postales():
    catalogo = {}
    if os.path.exists(CODIGOS_POSTALES_PATH):
        try:
            with open(CODIGOS_POSTALES_PATH, encoding="utf-8") as f:
                reader = csv.DictReader(f)
                for row in reader:
                    cp = (row.get("cp") or "").strip()
                    if cp:
                        catalogo[cp] = (
                            (row.get("municipio_display") or "").strip(),
                            (row.get("estado_display") or "").strip(),
                        )
        except Exception:
            pass
    return catalogo


CATALOGO_CP = cargar_codigos_postales()


def derivar_municipios_por_numero(catalogo_cp):
    resultado = {}
    for municipio_display, _estado in catalogo_cp.values():
        if "(" in municipio_display and municipio_display.endswith(")"):
            nombre, numero = municipio_display.rsplit("(", 1)
            numero = numero.rstrip(")").strip()
            if numero and numero not in resultado:
                resultado[numero] = municipio_display
    return resultado


MUNICIPIOS_POR_NUMERO = derivar_municipios_por_numero(CATALOGO_CP)
CLAVE_CONCESION_REGEX = re.compile(r"^CAS(\d{3})")

DEFAULT_TITULO = "D01    D01 – SUSTITUCION DE VEHICULO CON PRORROGA"
DEFAULT_MODALIDAD = "AUTOMOVIL DE ALQUILER DE SITIO (CAS)"
DEFAULT_REGION = "DELEGACION REGIONAL "
DEFAULT_CALLE = "DOMICILIO CONOCIDO"
DEFAULT_CLASE = "SEDAN (105)"
DEFAULT_COMBUSTIBLE = "GASOLINA (01)"
DEFAULT_CILINDROS = "4"

MOVIMIENTOS = [
    "000 - INSCRIPCION AL REGISTRO PUBLICO ESTATAL DEL TRANSPORTE",
    "D00    D00 – SUSTITUCION DE VEHICULO",
    "D01    D01 – SUSTITUCION DE VEHICULO CON PRORROGA",
    "D02    D02 – SUSTITUCION CON CAMBIO DE PROPIETARIO",
    "D05    D05 – SUSTITUCION CON PRORROGA Y CAMBIO DE PROPIETARIO",
    "K00    K00– BAJA DE SERVICIO PUBLICO ESTATAL Y/O METROPOLITANO",
]
CODIGO_INSCRIPCION = "000"
CODIGO_K00 = "K00"

RFC_REGEX = re.compile(r"^[A-ZÑ&]{3,4}\d{6}$")
CP_REGEX = re.compile(r"^\d{5}$")
ANIO_MINIMO = 1980
ANIO_MAXIMO = datetime.date.today().year + 1

# Campos de la pestaña "1. Datos generales" (primer tramo migrado a la
# app web). El resto (Vehículo, Propietario, Seguros) se agrega en los
# siguientes pasos.
SECCIONES_DATOS_GENERALES = [
    ("Movimiento", [
        ("titulo_tramite", "Movimiento / Trámite"),
    ]),
    ("Folio y fecha", [
        ("folio", "Folio (ej. ST-87162543-3)"),
        ("folio_corto", "Folio corto (máx. 9 dígitos)"),
        ("fecha_dia", "Día"),
        ("fecha_mes", "Mes"),
        ("fecha_anio", "Año"),
        ("placa_principal", "Placa (encabezado)"),
        ("numero_otorgamiento", "No. de otorgamiento (solo Inscripción)"),
    ]),
    ("Datos del titular de la concesión", [
        ("titular_nombre", "Nombre o Razón Social"),
        ("titular_rfc", "RFC (sin homoclave)"),
        ("titular_calle", "Calle"),
        ("titular_ext", "No. Exterior"),
        ("titular_int", "No. Interior"),
        ("titular_colonia", "Colonia"),
        ("titular_cp", "Código Postal"),
        ("titular_localidad", "Localidad"),
        ("titular_municipio", "Municipio"),
        ("titular_estado", "Estado"),
        ("titular_telefono", "Teléfono"),
    ]),
    ("Datos de la concesión", [
        ("concesion_clave", "Clave Concesión"),
        ("concesion_modalidad", "Modalidad"),
        ("concesion_fecha_otorgamiento", "Fecha Otorgamiento"),
        ("concesion_fecha_prorroga", "Fecha Última Prórroga"),
        ("concesion_fecha_vencimiento", "Fecha Vencimiento (se autollena, editable)"),
        ("concesion_region", "Región"),
        ("concesion_municipio_operacion", "Municipio de operación"),
    ]),
    ("Datos de quien realiza el trámite", [
        ("tramite_nombre", "Nombre"),
        ("tramite_calle", "Calle"),
        ("tramite_ext", "No. Exterior"),
        ("tramite_int", "No. Interior"),
        ("tramite_colonia", "Colonia"),
        ("tramite_cp", "Código Postal"),
        ("tramite_localidad", "Localidad"),
        ("tramite_municipio", "Municipio"),
        ("tramite_estado", "Estado"),
        ("tramite_telefono", "Teléfono"),
    ]),
    ("Datos de la prórroga", [
        ("anios_prorrogados", "Años prorrogados"),
    ]),
]

ALL_KEYS_DATOS_GENERALES = [c[0] for _, campos in SECCIONES_DATOS_GENERALES for c in campos]


def anio_mas_uno(anio_texto):
    anio_texto = (anio_texto or "").strip()
    if not anio_texto.isdigit():
        return ""
    digitos = len(anio_texto)
    if digitos == 2:
        return str((int(anio_texto) + 1) % 100).zfill(2)
    return str(int(anio_texto) + 1).zfill(digitos)


def calcular_fecha_vencimiento(fecha_otorgamiento_texto, anios=10):
    texto = (fecha_otorgamiento_texto or "").strip()
    partes = texto.split("/")
    if len(partes) != 3:
        return ""
    anio_str, mes_str, dia_str = (p.strip() for p in partes)
    if not (anio_str.isdigit() and mes_str.isdigit() and dia_str.isdigit()):
        return ""
    anio, mes, dia = int(anio_str), int(mes_str), int(dia_str)
    if not (1 <= mes <= 12 and 1 <= dia <= 31):
        return ""
    anio_nuevo = anio + anios
    if mes == 2 and dia == 29 and not calendar.isleap(anio_nuevo):
        dia = 28
    return f"{anio_nuevo:04d}/{mes:02d}/{dia:02d}"


def codigo_movimiento(titulo_tramite):
    valor = (titulo_tramite or "").strip()
    return valor.split()[0] if valor else ""


def es_inscripcion(titulo_tramite):
    return codigo_movimiento(titulo_tramite) == CODIGO_INSCRIPCION


def es_baja_k00(titulo_tramite):
    return codigo_movimiento(titulo_tramite) == CODIGO_K00


def usa_vehiculo_unico(titulo_tramite):
    return es_inscripcion(titulo_tramite) or es_baja_k00(titulo_tramite)


def tiene_prorroga(titulo_tramite):
    valor = (titulo_tramite or "").upper()
    return "PRORROGA" in valor or "PRÓRROGA" in valor


def plantilla_actual(titulo_tramite, prorroga_activa):
    if es_inscripcion(titulo_tramite):
        return TEMPLATE_INSCRIPCION_PATH
    if es_baja_k00(titulo_tramite):
        return TEMPLATE_K00_PATH
    if prorroga_activa:
        return TEMPLATE_PATH
    return TEMPLATE_SIN_PRORROGA_PATH


def autollenar_cp(cp):
    return CATALOGO_CP.get((cp or "").strip())


def autollenar_municipio_operacion(concesion_clave):
    valor = (concesion_clave or "").strip().upper()
    m = CLAVE_CONCESION_REGEX.match(valor)
    if not m:
        return None
    return MUNICIPIOS_POR_NUMERO.get(m.group(1))


def render_docx(template_path, output_path, context):
    """Rellena la plantilla .docx sustituyendo cada {{clave}} presente en
    'context' por su valor. Reordena el ZIP de salida para cumplir el
    formato OPC que exige Word ('[Content_Types].xml' primero, sin
    carpetas vacías) — la misma corrección aplicada en la app de
    escritorio."""
    with zipfile.ZipFile(template_path, "r") as zin:
        names = [n for n in zin.namelist() if not n.endswith("/")]
        ordenados = []
        for prioritario in ("[Content_Types].xml", "_rels/.rels"):
            if prioritario in names:
                ordenados.append(prioritario)
        for n in names:
            if n not in ordenados:
                ordenados.append(n)

        xml_content = zin.read("word/document.xml").decode("utf-8")
        for key, value in context.items():
            xml_content = xml_content.replace("{{%s}}" % key, xml_escape(value or ""))

        with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for name in ordenados:
                data = zin.read(name)
                if name == "word/document.xml":
                    zout.writestr(name, xml_content.encode("utf-8"))
                else:
                    zout.writestr(name, data)


def guardar_registro(fila):
    existe = os.path.exists(REGISTRO_PATH)
    try:
        with open(REGISTRO_PATH, "a", encoding="utf-8", newline="") as f:
            writer = csv.DictWriter(f, fieldnames=REGISTRO_COLUMNAS)
            if not existe:
                writer.writeheader()
            writer.writerow(fila)
        return True
    except Exception:
        return False


def cargar_registros():
    registros = []
    if os.path.exists(REGISTRO_PATH):
        try:
            with open(REGISTRO_PATH, encoding="utf-8") as f:
                reader = csv.DictReader(f)
                for row in reader:
                    registros.append(row)
        except Exception:
            pass
    return registros


# ---------------------------------------------------------------------------
# Control de trámites: seguimiento de estatus y archivo final por trámite.
# Cada trámite se guarda como un objeto en tramites.json; su archivo final
# (si ya lo subieron) vive en tramites_archivos/<id>/<nombre_archivo>.
# ---------------------------------------------------------------------------

def cargar_tramites():
    if not os.path.exists(TRAMITES_PATH):
        return []
    try:
        with open(TRAMITES_PATH, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return []


def guardar_tramites(tramites):
    with open(TRAMITES_PATH, "w", encoding="utf-8") as f:
        json.dump(tramites, f, ensure_ascii=False, indent=2)


def crear_tramite(datos):
    ahora = datetime.datetime.now().strftime("%d/%m/%Y %H:%M")
    estado = datos.get("estado") or "Pendiente"
    if estado not in ESTADOS_TRAMITE:
        estado = "Pendiente"
    tramite = {
        "id": uuid.uuid4().hex,
        "folio": (datos.get("folio") or "").strip(),
        "movimiento": (datos.get("movimiento") or "").strip(),
        "titular": (datos.get("titular") or "").strip(),
        "descripcion": (datos.get("descripcion") or "").strip(),
        "estado": estado,
        "archivo_final": None,
        "fecha_creacion": ahora,
        "fecha_actualizacion": ahora,
    }
    tramites = cargar_tramites()
    tramites.append(tramite)
    guardar_tramites(tramites)
    return tramite


def _buscar_tramite(tramites, tramite_id):
    for t in tramites:
        if t.get("id") == tramite_id:
            return t
    return None


def actualizar_tramite(tramite_id, cambios):
    tramites = cargar_tramites()
    tramite = _buscar_tramite(tramites, tramite_id)
    if not tramite:
        return None
    for campo in ("folio", "movimiento", "titular", "descripcion"):
        if campo in cambios:
            tramite[campo] = (cambios.get(campo) or "").strip()
    if "estado" in cambios and cambios["estado"] in ESTADOS_TRAMITE:
        tramite["estado"] = cambios["estado"]
    tramite["fecha_actualizacion"] = datetime.datetime.now().strftime("%d/%m/%Y %H:%M")
    guardar_tramites(tramites)
    return tramite


def eliminar_tramite(tramite_id):
    tramites = cargar_tramites()
    tramite = _buscar_tramite(tramites, tramite_id)
    if not tramite:
        return False
    tramites = [t for t in tramites if t.get("id") != tramite_id]
    guardar_tramites(tramites)
    carpeta = os.path.join(TRAMITES_ARCHIVOS_DIR, tramite_id)
    if os.path.isdir(carpeta):
        for nombre in os.listdir(carpeta):
            try:
                os.remove(os.path.join(carpeta, nombre))
            except OSError:
                pass
        try:
            os.rmdir(carpeta)
        except OSError:
            pass
    return True


def guardar_archivo_tramite(tramite_id, nombre_archivo, contenido):
    """Guarda el archivo final ya subido en la carpeta propia del trámite
    y marca el trámite como Terminado."""
    tramites = cargar_tramites()
    tramite = _buscar_tramite(tramites, tramite_id)
    if not tramite:
        return None

    carpeta = os.path.join(TRAMITES_ARCHIVOS_DIR, tramite_id)
    os.makedirs(carpeta, exist_ok=True)

    if tramite.get("archivo_final") and tramite["archivo_final"] != nombre_archivo:
        anterior = os.path.join(carpeta, tramite["archivo_final"])
        if os.path.exists(anterior):
            try:
                os.remove(anterior)
            except OSError:
                pass

    with open(os.path.join(carpeta, nombre_archivo), "wb") as f:
        f.write(contenido)

    tramite["archivo_final"] = nombre_archivo
    tramite["estado"] = "Terminado"
    tramite["fecha_actualizacion"] = datetime.datetime.now().strftime("%d/%m/%Y %H:%M")
    guardar_tramites(tramites)
    return tramite


def ruta_archivo_tramite(tramite_id):
    tramites = cargar_tramites()
    tramite = _buscar_tramite(tramites, tramite_id)
    if not tramite or not tramite.get("archivo_final"):
        return None, None
    ruta = os.path.join(TRAMITES_ARCHIVOS_DIR, tramite_id, tramite["archivo_final"])
    if not os.path.exists(ruta):
        return None, None
    return ruta, tramite["archivo_final"]
