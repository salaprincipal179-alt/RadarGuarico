#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
firebase_store.py — Persistencia opcional en Firebase (Cloud Firestore) para Radar Guárico.

Se activa automáticamente si existe la variable de entorno FIREBASE_SERVICE_ACCOUNT_JSON
(contenido JSON de la cuenta de servicio de Firebase) o el archivo local
firebase-credentials.json en la raíz del proyecto.

Para evitar el límite de 1 MB por documento en Firestore, los registros se guardan
automáticamente divididos en lotes (chunks) dentro de una subcolección.
"""

from __future__ import annotations

import json
import os
from pathlib import Path
from typing import Any, Dict, List, Optional

BASE_DIR = Path(__file__).resolve().parent
LOCAL_CRED_FILE = BASE_DIR / "firebase-credentials.json"

COLLECTION_ROOT = "radar_guarico"
DOC_ESTADO = "estado_actual"
DOC_USUARIOS = "usuarios"
CHUNK_SIZE = 200

_db = None
_init_attempted = False
_init_error: Optional[str] = None


def _cargar_credenciales_dict() -> Optional[dict]:
    raw_env = os.environ.get("FIREBASE_SERVICE_ACCOUNT_JSON", "").strip()
    if raw_env:
        return json.loads(raw_env)
    if LOCAL_CRED_FILE.exists():
        return json.loads(LOCAL_CRED_FILE.read_text(encoding="utf-8"))
    return None


def get_db():
    """Inicializa y devuelve el cliente de Firestore, o None si Firebase no está configurado."""
    global _db, _init_attempted, _init_error
    if _init_attempted:
        return _db
    _init_attempted = True

    try:
        cred_dict = _cargar_credenciales_dict()
        if not cred_dict:
            return None

        import firebase_admin
        from firebase_admin import credentials, firestore

        if not firebase_admin._apps:
            cred = credentials.Certificate(cred_dict)
            firebase_admin.initialize_app(cred)
        _db = firestore.client()
        return _db
    except Exception as exc:
        _init_error = str(exc)
        _db = None
        return None


def firebase_activo() -> bool:
    return get_db() is not None


def firebase_estado_detalle() -> Dict[str, Any]:
    db = get_db()
    return {
        "conectado": db is not None,
        "error": _init_error,
    }


def cargar_usuarios_firebase() -> Optional[dict]:
    db = get_db()
    if not db:
        return None
    snap = db.collection(COLLECTION_ROOT).document(DOC_USUARIOS).get()
    if not snap.exists:
        return None
    data = snap.to_dict() or {}
    return data.get("usuarios")


def guardar_usuarios_firebase(usuarios: dict) -> bool:
    db = get_db()
    if not db:
        return False
    db.collection(COLLECTION_ROOT).document(DOC_USUARIOS).set({"usuarios": usuarios})
    return True


def cargar_datos_firebase() -> Optional[Dict[str, Any]]:
    db = get_db()
    if not db:
        return None
    doc_ref = db.collection(COLLECTION_ROOT).document(DOC_ESTADO)
    snap = doc_ref.get()
    if not snap.exists:
        return None

    meta = snap.to_dict() or {}
    if "datos" in meta and isinstance(meta["datos"], dict):
        return meta["datos"]

    chunk_count = int(meta.get("chunk_count", 0))
    registros: List[Dict[str, Any]] = []
    if chunk_count > 0:
        chunks_snap = doc_ref.collection("chunks").order_by("index").stream()
        for ch in chunks_snap:
            payload = ch.to_dict() or {}
            registros.extend(payload.get("registros", []))

    resultado = {k: v for k, v in meta.items() if k not in {"chunk_count"}}
    resultado["registros"] = registros
    return resultado


def guardar_datos_firebase(datos: Dict[str, Any]) -> bool:
    db = get_db()
    if not db:
        return False

    doc_ref = db.collection(COLLECTION_ROOT).document(DOC_ESTADO)
    registros = datos.get("registros", []) or []
    meta = {k: v for k, v in datos.items() if k != "registros"}

    chunks = [
        registros[i : i + CHUNK_SIZE]
        for i in range(0, len(registros), CHUNK_SIZE)
    ]
    meta["chunk_count"] = len(chunks)

    # Guardar metadata principal
    doc_ref.set(meta)

    # Limpiar chunks sobrantes si antes había más
    chunks_col = doc_ref.collection("chunks")
    existing = list(chunks_col.stream())
    batch = db.batch()
    ops = 0
    for idx, ch_registros in enumerate(chunks):
        batch.set(
            chunks_col.document(f"chunk_{idx:05d}"),
            {"index": idx, "registros": ch_registros},
        )
        ops += 1
        if ops >= 400:
            batch.commit()
            batch = db.batch()
            ops = 0

    for old_doc in existing:
        if old_doc.id.startswith("chunk_"):
            try:
                old_idx = int(old_doc.id.split("_")[1])
            except Exception:
                old_idx = 999999
            if old_idx >= len(chunks):
                batch.delete(old_doc.reference)
                ops += 1
                if ops >= 400:
                    batch.commit()
                    batch = db.batch()
                    ops = 0

    if ops > 0:
        batch.commit()

    return True
