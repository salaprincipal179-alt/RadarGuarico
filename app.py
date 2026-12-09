#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
app.py — Servidor web local (Flask) para el visor geoespacial estilo Google Earth
del estado Guárico, Venezuela. Incluye subida de archivos .xlsx desde la interfaz web.
"""

from __future__ import annotations

import json
import os
import secrets
import webbrowser
from functools import wraps
from pathlib import Path
from threading import Timer

from flask import Flask, abort, jsonify, request, send_file, send_from_directory, session
from werkzeug.security import check_password_hash, generate_password_hash
from werkzeug.utils import secure_filename

import firebase_store
import procesar

BASE_DIR = Path(__file__).resolve().parent
IS_VERCEL = bool(os.environ.get("VERCEL") or os.environ.get("VERCEL_ENV"))
DATA_DIR = Path("/tmp/radar_guarico") if IS_VERCEL else BASE_DIR
ENTRADAS_DIR = DATA_DIR / "entradas"
SALIDAS_DIR = DATA_DIR / "salidas"
DATOS_JSON = SALIDAS_DIR / "datos_guarico.json"
USUARIOS_JSON = DATA_DIR / "usuarios.json"
SECRET_KEY_FILE = BASE_DIR / ".secret_key"


def obtener_secret_key() -> str:
    env_key = os.environ.get("FLASK_SECRET_KEY")
    if env_key:
        return env_key
    if IS_VERCEL:
        return os.environ.get("VERCEL_PROJECT_ID") or "radar-guarico-vercel-secret-key-2026"
    if SECRET_KEY_FILE.exists():
        return SECRET_KEY_FILE.read_text(encoding="utf-8").strip()
    key = secrets.token_hex(32)
    SECRET_KEY_FILE.write_text(key, encoding="utf-8")
    return key


app = Flask(__name__, static_folder=str(BASE_DIR), static_url_path="/static")
app.secret_key = obtener_secret_key()
app.config["MAX_CONTENT_LENGTH"] = 32 * 1024 * 1024


def cargar_usuarios() -> dict:
    if firebase_store.firebase_activo():
        fb_users = firebase_store.cargar_usuarios_firebase()
        if fb_users:
            return fb_users

    if not USUARIOS_JSON.exists():
        USUARIOS_JSON.parent.mkdir(parents=True, exist_ok=True)
        seed_usuarios = BASE_DIR / "usuarios.json"
        if IS_VERCEL and seed_usuarios.exists():
            inicial = json.loads(seed_usuarios.read_text(encoding="utf-8"))
        else:
            inicial = {
                "admin": {
                    "nombre": "Administrador Guárico",
                    "rol": "admin",
                    "sector": "Todos",
                    "password_hash": generate_password_hash("guarico2026"),
                }
            }
        USUARIOS_JSON.write_text(json.dumps(inicial, ensure_ascii=False, indent=2), encoding="utf-8")
        if firebase_store.firebase_activo():
            firebase_store.guardar_usuarios_firebase(inicial)
        return inicial

    usuarios = json.loads(USUARIOS_JSON.read_text(encoding="utf-8"))
    if firebase_store.firebase_activo():
        firebase_store.guardar_usuarios_firebase(usuarios)
    return usuarios


def guardar_usuarios(usuarios: dict) -> None:
    if firebase_store.firebase_activo():
        firebase_store.guardar_usuarios_firebase(usuarios)
    USUARIOS_JSON.parent.mkdir(parents=True, exist_ok=True)
    USUARIOS_JSON.write_text(json.dumps(usuarios, ensure_ascii=False, indent=2), encoding="utf-8")


def requiere_sesion(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if not session.get("usuario"):
            return jsonify({"ok": False, "error": "Sesión no iniciada."}), 401
        return fn(*args, **kwargs)
    return wrapper


def requiere_admin(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if not session.get("usuario"):
            return jsonify({"ok": False, "error": "Sesión no iniciada."}), 401
        if session.get("rol") != "admin":
            return jsonify({"ok": False, "error": "Se requieren permisos de administrador."}), 403
        return fn(*args, **kwargs)
    return wrapper


def cargar_o_generar_datos() -> dict:
    """Lee desde Firebase si está activo; si no, desde salidas/datos_guarico.json."""
    if firebase_store.firebase_activo():
        fb_datos = firebase_store.cargar_datos_firebase()
        if fb_datos is not None:
            return fb_datos

    datos = None
    if not DATOS_JSON.exists():
        seed_datos = BASE_DIR / "salidas" / "datos_guarico.json"
        if IS_VERCEL and seed_datos.exists():
            try:
                datos = json.loads(seed_datos.read_text(encoding="utf-8"))
            except Exception:
                datos = None
        if datos is None:
            datos = procesar.procesar_todo()
    else:
        try:
            datos = json.loads(DATOS_JSON.read_text(encoding="utf-8"))
        except Exception:
            datos = procesar.procesar_todo()

    if firebase_store.firebase_activo() and datos is not None:
        firebase_store.guardar_datos_firebase(datos)
    return datos


@app.route("/")
def index():
    return send_from_directory(str(BASE_DIR), "index.html")


@app.route("/logo_radar_guarico.jpg")
def logo_radar_guarico():
    return send_from_directory(str(BASE_DIR), "logo_radar_guarico.jpg")


@app.route("/api/sesion")
def api_sesion():
    usuario = session.get("usuario")
    if not usuario:
        return jsonify({"autenticado": False})
    return jsonify({
        "autenticado": True,
        "usuario": usuario,
        "nombre": session.get("nombre", usuario),
        "rol": session.get("rol", "operador"),
        "sector": session.get("sector", "Todos"),
    })


@app.route("/api/login", methods=["POST"])
def api_login():
    body = request.get_json(force=True, silent=True) or {}
    usuario = str(body.get("usuario", "")).strip().lower()
    clave = str(body.get("clave", ""))
    usuarios = cargar_usuarios()
    info = usuarios.get(usuario)
    if not info or not check_password_hash(info.get("password_hash", ""), clave):
        return jsonify({"ok": False, "error": "Usuario o clave incorrectos."}), 401

    session["usuario"] = usuario
    session["nombre"] = info.get("nombre", usuario)
    session["rol"] = info.get("rol", "operador")
    session["sector"] = info.get("sector", "Todos")
    return jsonify({
        "ok": True,
        "usuario": usuario,
        "nombre": session["nombre"],
        "rol": session["rol"],
        "sector": session["sector"],
    })


@app.route("/api/logout", methods=["POST"])
def api_logout():
    session.clear()
    return jsonify({"ok": True})


@app.route("/api/cambiar-clave", methods=["POST"])
@requiere_sesion
def api_cambiar_clave():
    body = request.get_json(force=True, silent=True) or {}
    clave_actual = str(body.get("clave_actual", ""))
    clave_nueva = str(body.get("clave_nueva", ""))
    if len(clave_nueva) < 4:
        return jsonify({"ok": False, "error": "La clave nueva debe tener al menos 4 caracteres."}), 400

    usuario = session["usuario"]
    usuarios = cargar_usuarios()
    info = usuarios.get(usuario)
    if not info or not check_password_hash(info.get("password_hash", ""), clave_actual):
        return jsonify({"ok": False, "error": "La clave actual no es correcta."}), 400

    info["password_hash"] = generate_password_hash(clave_nueva)
    guardar_usuarios(usuarios)
    return jsonify({"ok": True})


@app.route("/api/usuarios", methods=["GET"])
@requiere_admin
def api_listar_usuarios():
    usuarios = cargar_usuarios()
    lista = [
        {
            "usuario": u,
            "nombre": d.get("nombre", u),
            "rol": d.get("rol", "operador"),
            "sector": d.get("sector", "Todos"),
        }
        for u, d in sorted(usuarios.items())
    ]
    return jsonify({"ok": True, "usuarios": lista})


@app.route("/api/usuarios", methods=["POST"])
@requiere_admin
def api_crear_usuario():
    body = request.get_json(force=True, silent=True) or {}
    usuario = str(body.get("usuario", "")).strip().lower()
    nombre = str(body.get("nombre", "")).strip() or usuario
    clave = str(body.get("clave", ""))
    rol = "admin" if body.get("rol") == "admin" else "operador"
    sector = str(body.get("sector", "Todos")).strip() or "Todos"

    if not usuario or not usuario.isalnum():
        return jsonify({"ok": False, "error": "El usuario debe ser alfanumérico sin espacios."}), 400
    if len(clave) < 4:
        return jsonify({"ok": False, "error": "La clave debe tener al menos 4 caracteres."}), 400

    usuarios = cargar_usuarios()
    usuarios[usuario] = {
        "nombre": nombre,
        "rol": rol,
        "sector": sector,
        "password_hash": generate_password_hash(clave),
    }
    guardar_usuarios(usuarios)
    return jsonify({"ok": True})


@app.route("/api/usuarios/<username>", methods=["DELETE"])
@requiere_admin
def api_eliminar_usuario(username: str):
    u = username.strip().lower()
    if u == "admin" or u == session.get("usuario"):
        return jsonify({"ok": False, "error": "No se puede eliminar al usuario administrador actual."}), 400
    usuarios = cargar_usuarios()
    if u in usuarios:
        del usuarios[u]
        guardar_usuarios(usuarios)
    return jsonify({"ok": True})


@app.route("/api/datos")
@requiere_sesion
def api_datos():
    datos = cargar_o_generar_datos()
    return jsonify(datos)


@app.route("/api/subir", methods=["POST"])
@requiere_sesion
def api_subir():
    """Recibe archivos .xlsx, .kml o .kmz desde la web, los guarda en entradas/ y reprocesa."""
    ENTRADAS_DIR.mkdir(parents=True, exist_ok=True)
    archivos = request.files.getlist("archivos")
    if not archivos:
        return jsonify({"ok": False, "error": "No se recibieron archivos."}), 400

    guardados = []
    for f in archivos:
        nombre = secure_filename(f.filename or "")
        if not nombre.lower().endswith((".xlsx", ".kml", ".kmz")):
            continue
        f.save(ENTRADAS_DIR / nombre)
        guardados.append(nombre)

    if not guardados:
        return jsonify({"ok": False, "error": "Solo se admiten archivos .xlsx, .kml o .kmz."}), 400

    datos = procesar.procesar_todo()
    if firebase_store.firebase_activo():
        firebase_store.guardar_datos_firebase(datos)
    return jsonify({"ok": True, "guardados": guardados, "datos": datos})


@app.route("/api/reprocesar", methods=["POST"])
@requiere_sesion
def api_reprocesar():
    try:
        datos = procesar.procesar_todo()
        if firebase_store.firebase_activo():
            firebase_store.guardar_datos_firebase(datos)
        return jsonify({"ok": True, "datos": datos})
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 500


@app.route("/api/guardar", methods=["POST"])
@requiere_sesion
def api_guardar():
    """Guarda el estado actual del visor web en salidas/ (JSON, KMZ y XLSX)."""
    try:
        payload = request.get_json(force=True, silent=True) or {}
        registros = payload.get("registros", [])
        SALIDAS_DIR.mkdir(parents=True, exist_ok=True)

        # Limpiar campos internos del navegador antes de guardar en disco
        registros_limpios = []
        for r in registros:
            copia = {k: v for k, v in r.items() if k not in {"original_headers", "original_row"}}
            registros_limpios.append(copia)

        ruta_xlsx = SALIDAS_DIR / "guarico_consolidado_auditado.xlsx"
        procesar.generar_excel_consolidado(registros_limpios, ruta_xlsx)

        ruta_kmz = SALIDAS_DIR / "guarico_verificado.kmz"
        procesar.generar_kmz(
            registros_limpios,
            ruta_kmz,
            "Estado Guárico — Infraestructura Verificada",
        )

        datos_guardados = procesar.generar_datos_json(
            registros=registros_limpios,
            archivos_excel_salida=[ruta_xlsx.name],
            archivos_kmz_salida=[ruta_kmz.name],
            destino=DATOS_JSON,
        )
        if firebase_store.firebase_activo():
            firebase_store.guardar_datos_firebase(datos_guardados)
        return jsonify({"ok": True, "datos": datos_guardados})
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 500


@app.route("/api/descargar/kmz")
@requiere_sesion
def descargar_kmz_principal():
    cargar_o_generar_datos()
    ruta = SALIDAS_DIR / "guarico_verificado.kmz"
    if not ruta.exists():
        abort(404, description="No se encontró el archivo KMZ verificado.")
    return send_file(
        ruta,
        mimetype="application/vnd.google-earth.kmz",
        as_attachment=True,
        download_name="guarico_verificado.kmz",
    )


@app.route("/api/descargar/xlsx")
@requiere_sesion
def descargar_xlsx_principal():
    cargar_o_generar_datos()
    ruta = SALIDAS_DIR / "guarico_consolidado_auditado.xlsx"
    if not ruta.exists():
        abort(404, description="No se encontró el archivo Excel auditado.")
    return send_file(
        ruta,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name="guarico_consolidado_auditado.xlsx",
    )


@app.route("/api/descargar/archivo/<path:nombre>")
@requiere_sesion
def descargar_archivo_especifico(nombre: str):
    nombre_seguro = Path(nombre).name
    if nombre_seguro != nombre or not (nombre_seguro.endswith(".kmz") or nombre_seguro.endswith(".kml") or nombre_seguro.endswith(".xlsx")):
        abort(400, description="Nombre de archivo inválido.")
    ruta = SALIDAS_DIR / nombre_seguro
    if not ruta.exists():
        abort(404, description="Archivo no encontrado en salidas/.")
    if nombre_seguro.endswith(".kmz"):
        mime = "application/vnd.google-earth.kmz"
    elif nombre_seguro.endswith(".kml"):
        mime = "application/vnd.google-earth.kml+xml"
    else:
        mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    return send_file(ruta, mimetype=mime, as_attachment=True, download_name=nombre_seguro)


if __name__ == "__main__":
    cargar_usuarios()
    cargar_o_generar_datos()
    port = int(os.environ.get("PORT", "5000"))
    url = f"http://127.0.0.1:{port}"
    print(f"\nVisor Geoespacial Guárico activo en: {url}")
    print("Presiona Ctrl+C para detener el servidor.\n")
    if os.environ.get("NO_BROWSER") != "1":
        Timer(1.2, lambda: webbrowser.open(url)).start()
    app.run(host="127.0.0.1", port=port, debug=False)
