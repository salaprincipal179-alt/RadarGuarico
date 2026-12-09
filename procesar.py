#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
procesar.py — Auditoría geoespacial, limpieza de coordenadas y exportación
para datos georreferenciados del estado Guárico, Venezuela.

Lee archivos .xlsx desde entradas/, normaliza municipios y coordenadas,
valida espacialmente cada punto contra los 15 municipios de Guárico y exporta:
  - Excel auditados (*_auditado.xlsx y guarico_consolidado_auditado.xlsx)
  - Archivos KMZ para Google Earth (*_verificado.kmz y guarico_verificado.kmz)
  - Consolidado JSON (salidas/datos_guarico.json) para el visor web
"""

from __future__ import annotations

import json
import math
import os
import re
import unicodedata
import urllib.parse
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from xml.sax.saxutils import escape as xml_escape

import openpyxl
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


BASE_DIR = Path(__file__).resolve().parent
IS_VERCEL = bool(os.environ.get("VERCEL") or os.environ.get("VERCEL_ENV"))
DATA_DIR = Path("/tmp/radar_guarico") if IS_VERCEL else BASE_DIR
ENTRADAS_DIR = DATA_DIR / "entradas"
SALIDAS_DIR = DATA_DIR / "salidas"

# Límites geográficos aproximados del estado Guárico
GUARICO_LAT_MIN = 7.3
GUARICO_LAT_MAX = 10.7
GUARICO_LON_MIN = -68.3
GUARICO_LON_MAX = -64.9


@dataclass(frozen=True)
class AnclaMunicipio:
    nombre: str
    lat: float
    lon: float
    radio_km: float


@dataclass(frozen=True)
class MunicipioRef:
    nombre: str
    capital: str
    centro_lat: float
    centro_lon: float
    radio_km: float
    anclas: Tuple[AnclaMunicipio, ...]
    aliases: Tuple[str, ...]


# Los 15 municipios oficiales del estado Guárico con centros de referencia y parroquias/anclas
MUNICIPIOS_GUARICO: Tuple[MunicipioRef, ...] = (
    MunicipioRef(
        nombre="Roscio",
        capital="San Juan de los Morros",
        centro_lat=9.9117,
        centro_lon=-67.3536,
        radio_km=38.0,
        anclas=(
            AnclaMunicipio("San Juan de los Morros", 9.9117, -67.3536, 22.0),
            AnclaMunicipio("Parapara", 9.7267, -67.2914, 18.0),
            AnclaMunicipio("Cantagallo", 9.8550, -67.4850, 18.0),
        ),
        aliases=(
            "roscio",
            "juan german roscio",
            "juan german roscio nieves",
            "j g roscio",
            "jg roscio",
            "roscio nieves",
            "san juan de los morros",
            "san juan",
            "sjlm",
        ),
    ),
    MunicipioRef(
        nombre="Ortiz",
        capital="Ortiz",
        centro_lat=9.6225,
        centro_lon=-67.2875,
        radio_km=50.0,
        anclas=(
            AnclaMunicipio("Ortiz", 9.6225, -67.2875, 22.0),
            AnclaMunicipio("San Francisco de Tiznados", 9.5667, -67.5500, 28.0),
            AnclaMunicipio("San José de Tiznados", 9.4667, -67.5167, 25.0),
            AnclaMunicipio("San Lorenzo de Tiznados", 9.4000, -67.3833, 22.0),
        ),
        aliases=("ortiz",),
    ),
    MunicipioRef(
        nombre="Mellado",
        capital="El Sombrero",
        centro_lat=9.3867,
        centro_lon=-67.0583,
        radio_km=45.0,
        anclas=(
            AnclaMunicipio("El Sombrero", 9.3867, -67.0583, 28.0),
            AnclaMunicipio("Sosa", 9.2500, -66.9667, 22.0),
        ),
        aliases=(
            "mellado",
            "julian mellado",
            "j mellado",
            "el sombrero",
            "sombrero",
        ),
    ),
    MunicipioRef(
        nombre="Miranda",
        capital="Calabozo",
        centro_lat=8.9242,
        centro_lon=-67.4292,
        radio_km=85.0,
        anclas=(
            AnclaMunicipio("Calabozo", 8.9242, -67.4292, 32.0),
            AnclaMunicipio("El Rastro", 9.0717, -67.4167, 22.0),
            AnclaMunicipio("El Calvario", 8.7725, -66.9350, 35.0),
            AnclaMunicipio("Guardatinajas", 8.7419, -67.7425, 35.0),
            AnclaMunicipio("Uverito / Sur Miranda", 8.5800, -67.4500, 30.0),
        ),
        aliases=(
            "miranda",
            "francisco de miranda",
            "f de miranda",
            "fco de miranda",
            "calabozo",
        ),
    ),
    MunicipioRef(
        nombre="Camaguán",
        capital="Camaguán",
        centro_lat=8.1094,
        centro_lon=-67.6064,
        radio_km=35.0,
        anclas=(
            AnclaMunicipio("Camaguán", 8.1094, -67.6064, 24.0),
            AnclaMunicipio("Puerto Miranda", 7.9167, -67.4667, 20.0),
            AnclaMunicipio("Uverito (Camaguán)", 8.2200, -67.5600, 18.0),
        ),
        aliases=(
            "camaguan",
            "esteros de camaguan",
        ),
    ),
    MunicipioRef(
        nombre="Guayabal",
        capital="Guayabal",
        centro_lat=8.0011,
        centro_lon=-67.4047,
        radio_km=55.0,
        anclas=(
            AnclaMunicipio("Guayabal", 8.0011, -67.4047, 28.0),
            AnclaMunicipio("Cazorla", 8.1167, -66.9833, 35.0),
        ),
        aliases=(
            "guayabal",
            "san geronimo de guayabal",
            "san jeronimo de guayabal",
            "s g de guayabal",
        ),
    ),
    MunicipioRef(
        nombre="Monagas",
        capital="Altagracia de Orituco",
        centro_lat=9.8603,
        centro_lon=-66.3814,
        radio_km=52.0,
        anclas=(
            AnclaMunicipio("Altagracia de Orituco", 9.8603, -66.3814, 25.0),
            AnclaMunicipio("San Rafael de Orituco", 9.7500, -66.4333, 20.0),
            AnclaMunicipio("Lezama", 9.7333, -66.2833, 22.0),
            AnclaMunicipio("Paso Real de Macaira", 9.7667, -66.1500, 22.0),
            AnclaMunicipio("San Francisco de Macaira", 9.9333, -66.0833, 22.0),
            AnclaMunicipio("Sabana Grande de Orituco", 9.7833, -66.2000, 20.0),
            AnclaMunicipio("Libertad de Orituco", 9.6333, -66.4333, 22.0),
        ),
        aliases=(
            "monagas",
            "jose tadeo monagas",
            "j t monagas",
            "jt monagas",
            "altagracia de orituco",
            "altagracia",
            "orituco",
        ),
    ),
    MunicipioRef(
        nombre="Guaribe",
        capital="San José de Guaribe",
        centro_lat=9.8617,
        centro_lon=-65.8125,
        radio_km=32.0,
        anclas=(AnclaMunicipio("San José de Guaribe", 9.8617, -65.8125, 25.0),),
        aliases=(
            "guaribe",
            "san jose de guaribe",
            "s j de guaribe",
        ),
    ),
    MunicipioRef(
        nombre="Chaguaramas",
        capital="Chaguaramas",
        centro_lat=9.3358,
        centro_lon=-66.2561,
        radio_km=38.0,
        anclas=(AnclaMunicipio("Chaguaramas", 9.3358, -66.2561, 30.0),),
        aliases=("chaguaramas",),
    ),
    MunicipioRef(
        nombre="Rondón",
        capital="Las Mercedes del Llano",
        centro_lat=9.1108,
        centro_lon=-66.3978,
        radio_km=65.0,
        anclas=(
            AnclaMunicipio("Las Mercedes del Llano", 9.1108, -66.3978, 35.0),
            AnclaMunicipio("Santa Rita de Manapire", 8.1833, -66.2167, 45.0),
            AnclaMunicipio("Cabruta", 7.6481, -66.2464, 38.0),
        ),
        aliases=(
            "rondon",
            "juan jose rondon",
            "j j rondon",
            "jj rondon",
            "las mercedes",
            "las mercedes del llano",
            "mercedes del llano",
            "cabruta",
        ),
    ),
    MunicipioRef(
        nombre="Infante",
        capital="Valle de la Pascua",
        centro_lat=9.2153,
        centro_lon=-66.0072,
        radio_km=55.0,
        anclas=(
            AnclaMunicipio("Valle de la Pascua", 9.2153, -66.0072, 32.0),
            AnclaMunicipio("Espino", 8.5567, -66.0044, 48.0),
            AnclaMunicipio("Parmana", 7.8333, -65.7667, 35.0),
        ),
        aliases=(
            "infante",
            "leonardo infante",
            "l infante",
            "valle de la pascua",
            "valle la pascua",
            "vlp",
        ),
    ),
    MunicipioRef(
        nombre="Ribas",
        capital="Tucupido",
        centro_lat=9.2819,
        centro_lon=-65.7717,
        radio_km=42.0,
        anclas=(
            AnclaMunicipio("Tucupido", 9.2819, -65.7717, 28.0),
            AnclaMunicipio("San Rafael de Laya", 9.4667, -65.6500, 25.0),
        ),
        aliases=(
            "ribas",
            "rivas",
            "jose felix ribas",
            "jose felix rivas",
            "j f ribas",
            "jf ribas",
            "tucupido",
        ),
    ),
    MunicipioRef(
        nombre="El Socorro",
        capital="El Socorro",
        centro_lat=8.9953,
        centro_lon=-65.7419,
        radio_km=42.0,
        anclas=(AnclaMunicipio("El Socorro", 8.9953, -65.7419, 32.0),),
        aliases=("el socorro", "socorro"),
    ),
    MunicipioRef(
        nombre="Zaraza",
        capital="Zaraza",
        centro_lat=9.3497,
        centro_lon=-65.3247,
        radio_km=42.0,
        anclas=(
            AnclaMunicipio("Zaraza", 9.3497, -65.3247, 28.0),
            AnclaMunicipio("San José de Unare", 9.4500, -65.2333, 24.0),
        ),
        aliases=("zaraza", "pedro zaraza", "p zaraza"),
    ),
    MunicipioRef(
        nombre="Santa María de Ipire",
        capital="Santa María de Ipire",
        centro_lat=8.8111,
        centro_lon=-65.3239,
        radio_km=55.0,
        anclas=(
            AnclaMunicipio("Santa María de Ipire", 8.8111, -65.3239, 35.0),
            AnclaMunicipio("Altamira", 8.5600, -65.4300, 35.0),
        ),
        aliases=(
            "santa maria de ipire",
            "sta maria de ipire",
            "santa maria",
            "ipire",
            "santa maria ipire",
        ),
    ),
)

MUNICIPIOS_POR_NOMBRE: Dict[str, MunicipioRef] = {m.nombre: m for m in MUNICIPIOS_GUARICO}

# Colores hex (web) y KML (AABBGGRR) + íconos Google Earth por sector
SECTOR_ESTILOS: Dict[str, Dict[str, str]] = {
    "Agua": {
        "color_hex": "#0ea5e9",
        "kml_color": "ffe9a50e",
        "kml_icon": "http://maps.google.com/mapfiles/kml/shapes/water.png",
    },
    "Alimentación": {
        "color_hex": "#10b981",
        "kml_color": "ff81b910",
        "kml_icon": "http://maps.google.com/mapfiles/kml/shapes/grocery.png",
    },
    "Educación": {
        "color_hex": "#f59e0b",
        "kml_color": "ff0b9ef5",
        "kml_icon": "http://maps.google.com/mapfiles/kml/shapes/schools.png",
    },
    "Comunicación": {
        "color_hex": "#06b6d4",
        "kml_color": "ffd4b606",
        "kml_icon": "http://maps.google.com/mapfiles/kml/shapes/electronics.png",
    },
    "Estaciones de Gasolina": {
        "color_hex": "#ef4444",
        "kml_color": "ff4444ef",
        "kml_icon": "http://maps.google.com/mapfiles/kml/shapes/gas_stations.png",
    },
    "Transporte": {
        "color_hex": "#6366f1",
        "kml_color": "fff16663",
        "kml_icon": "http://maps.google.com/mapfiles/kml/shapes/bus.png",
    },
    "Deportes": {
        "color_hex": "#f97316",
        "kml_color": "ff1673f9",
        "kml_icon": "http://maps.google.com/mapfiles/kml/shapes/play.png",
    },
    "Salud": {
        "color_hex": "#ec4899",
        "kml_color": "ff9948ec",
        "kml_icon": "http://maps.google.com/mapfiles/kml/shapes/hospitals.png",
    },
    "Energía": {
        "color_hex": "#eab308",
        "kml_color": "ff08b3ea",
        "kml_icon": "http://maps.google.com/mapfiles/kml/shapes/earthquake.png",
    },
    "Seguridad": {
        "color_hex": "#8b5cf6",
        "kml_color": "fff65c8b",
        "kml_icon": "http://maps.google.com/mapfiles/kml/shapes/police.png",
    },
    "Vivienda": {
        "color_hex": "#14b8a6",
        "kml_color": "ffa6b814",
        "kml_icon": "http://maps.google.com/mapfiles/kml/shapes/homegardenbusiness.png",
    },
    "Cultura": {
        "color_hex": "#a855f7",
        "kml_color": "fff755a8",
        "kml_icon": "http://maps.google.com/mapfiles/kml/shapes/arts.png",
    },
    "Instituciones": {
        "color_hex": "#3b82f6",
        "kml_color": "fff6823b",
        "kml_icon": "http://maps.google.com/mapfiles/kml/shapes/ranger_station.png",
    },
    "General": {
        "color_hex": "#38bdf8",
        "kml_color": "fff8bd38",
        "kml_icon": "http://maps.google.com/mapfiles/kml/paddle/wht-circle.png",
    },
}

SECTOR_CANONICAL_KEYWORDS: Tuple[Tuple[str, Tuple[str, ...]], ...] = (
    ("Agua", ("agua", "aguas", "hidroven", "hidropaez", "hidrolog", "acueducto", "pozo", "potabilizadora")),
    ("Alimentación", ("alimentacion", "alimentos", "clap", "mercal", "pdval", "cnae", "casa de alimentacion", "bodega")),
    ("Educación", ("educacion", "escuela", "liceo", "plantel", "universidad", "simoncito", "colegio", "preescolar")),
    ("Comunicación", ("comunicacion", "emisora", "emisoras", "radio", "televisora", "medios", "prensa")),
    ("Estaciones de Gasolina", ("gasolina", "combustible", "estacion de servicio", "estacion de gasolina", "bomba", "pdv", "surtidor", "e s ")),
    ("Transporte", ("transporte", "terminal", "transguarico", "parada", "vialidad", "aeropuerto")),
    ("Deportes", ("deporte", "deportes", "irdebg", "cancha", "estadio", "gimnasio", "polideportivo", "complejo deportivo")),
    ("Salud", ("salud", "hospital", "cdi", "ambulatorio", "clinica", "consultorio", "asic", "sri", "cat")),
    ("Energía", ("energia", "electricidad", "corpoelec", "subestacion", "gas")),
    ("Seguridad", ("seguridad", "policia", "cuadrante", "proteccion civil", "bombero", "gnb", "cicpc")),
    ("Vivienda", ("vivienda", "urbanismo", "gmvv", "obra", "infraestructura")),
    ("Cultura", ("cultura", "fundaculgua", "ateneo", "patrimonio", "museo")),
    ("Instituciones", ("caracterizacion", "institucion", "instituciones")),
)


def quitar_acentos(texto: str) -> str:
    """Elimina tildes/diacríticos para comparaciones robustas."""
    nfkd = unicodedata.normalize("NFKD", texto)
    return "".join(c for c in nfkd if not unicodedata.combining(c))


def limpiar_texto(valor: Any) -> str:
    """Limpia espacios múltiples, saltos de línea y valores nulos."""
    if valor is None:
        return ""
    texto = str(valor).replace("\r\n", " ").replace("\n", " ").replace("\t", " ")
    texto = re.sub(r"\s+", " ", texto).strip()
    if texto.lower() in {"none", "null", "nan"}:
        return ""
    return texto


def normalizar_clave(texto: str) -> str:
    """Normaliza encabezados o alias a minúsculas sin acentos ni signos."""
    t = quitar_acentos(limpiar_texto(texto).lower())
    t = re.sub(r"[^a-z0-9\s]", " ", t)
    return re.sub(r"\s+", " ", t).strip()


def normalizar_sector(nombre_bruto: str, fallback: str = "Instituciones") -> str:
    """Mapea un nombre de archivo, hoja o columna únicamente a un sector principal conocido."""
    clave = normalizar_clave(nombre_bruto)
    if not clave:
        return fallback
    for canonico, kws in SECTOR_CANONICAL_KEYWORDS:
        if any(kw in clave for kw in kws):
            return canonico
    return fallback


def normalizar_municipio(valor: Any) -> Tuple[str, Optional[MunicipioRef]]:
    """
    Unifica el nombre de los 15 municipios de Guárico.
    Retorna (nombre_normalizado, MunicipioRef o None si no coincide con Guárico).
    """
    bruto = limpiar_texto(valor)
    if not bruto:
        return ("", None)

    clave = normalizar_clave(bruto)
    # Quitar prefijos comunes como "municipio", "mcpo", "mpio"
    clave_sin_prefijo = re.sub(r"^(municipio|mcpo|mpio|mun)\s+", "", clave).strip()

    # 1. Coincidencia exacta contra alias
    for mun in MUNICIPIOS_GUARICO:
        for alias in mun.aliases:
            if clave_sin_prefijo == alias or clave == alias:
                return (mun.nombre, mun)

    # 2. Coincidencia parcial segura (mayor longitud primero para evitar falsos positivos)
    candidatos: List[Tuple[int, MunicipioRef]] = []
    for mun in MUNICIPIOS_GUARICO:
        for alias in mun.aliases:
            if len(alias) >= 4 and re.search(rf"\b{re.escape(alias)}\b", clave_sin_prefijo):
                candidatos.append((len(alias), mun))
    if candidatos:
        candidatos.sort(key=lambda x: x[0], reverse=True)
        mun = candidatos[0][1]
        return (mun.nombre, mun)

    return (bruto.title(), None)


def haversine_km(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    """Distancia geodésica en kilómetros entre dos puntos WGS84."""
    r = 6371.0088
    p1 = math.radians(lat1)
    p2 = math.radians(lat2)
    dp = math.radians(lat2 - lat1)
    dl = math.radians(lon2 - lon1)
    a = math.sin(dp / 2.0) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2.0) ** 2
    return 2.0 * r * math.asin(min(1.0, math.sqrt(a)))


# Patrones de coordenadas DMS y DM
_DMS_RE = re.compile(
    r"""
    (?P<hemi_pre>[NSOEW])?\s*
    (?P<sign>[-+])?\s*
    (?P<deg>\d{1,3})\s*[°º˚]\s*
    (?P<min>\d{1,2}(?:[.,]\d+)?)\s*(?:['’′]|min)?\s*
    (?:(?P<sec>\d{1,2}(?:[.,]\d+)?)\s*(?:["”″]|''|seg)?)?\s*
    (?P<hemi_post>[NSOEW])?
    """,
    re.IGNORECASE | re.VERBOSE,
)


def _a_float(texto: str) -> Optional[float]:
    try:
        return float(texto.replace(",", "."))
    except (ValueError, TypeError):
        return None


def utm_a_wgs84(easting: float, northing: float, zona: int = 19, hemisferio_norte: bool = True) -> Tuple[float, float]:
    """Convierte coordenadas UTM WGS84 (m) a (lat, lon) en grados decimales."""
    a = 6378137.0
    f = 1.0 / 298.257223563
    e2 = f * (2.0 - f)
    e_prime2 = e2 / (1.0 - e2)
    k0 = 0.9996

    x = easting - 500000.0
    y = northing if hemisferio_norte else northing - 10000000.0

    m = y / k0
    mu = m / (a * (1.0 - e2 / 4.0 - 3.0 * (e2 ** 2) / 64.0 - 5.0 * (e2 ** 3) / 256.0))

    e1 = (1.0 - math.sqrt(1.0 - e2)) / (1.0 + math.sqrt(1.0 - e2))
    j1 = 3.0 * e1 / 2.0 - 27.0 * (e1 ** 3) / 32.0
    j2 = 21.0 * (e1 ** 2) / 16.0 - 55.0 * (e1 ** 4) / 32.0
    j3 = 151.0 * (e1 ** 3) / 96.0
    j4 = 1097.0 * (e1 ** 4) / 512.0

    fp = mu + j1 * math.sin(2.0 * mu) + j2 * math.sin(4.0 * mu) + j3 * math.sin(6.0 * mu) + j4 * math.sin(8.0 * mu)

    sin_fp = math.sin(fp)
    cos_fp = math.cos(fp)
    tan_fp = math.tan(fp)

    c1 = e_prime2 * (cos_fp ** 2)
    t1 = tan_fp ** 2
    r1 = a * (1.0 - e2) / ((1.0 - e2 * (sin_fp ** 2)) ** 1.5)
    n1 = a / math.sqrt(1.0 - e2 * (sin_fp ** 2))
    d = x / (n1 * k0)

    q1 = n1 * tan_fp / r1
    q2 = (d ** 2) / 2.0
    q3 = (5.0 + 3.0 * t1 + 10.0 * c1 - 4.0 * (c1 ** 2) - 9.0 * e_prime2) * (d ** 4) / 24.0
    q4 = (61.0 + 90.0 * t1 + 298.0 * c1 + 45.0 * (t1 ** 2) - 3.0 * (c1 ** 2) - 252.0 * e_prime2) * (d ** 6) / 720.0
    lat_rad = fp - q1 * (q2 - q3 + q4)

    q5 = d
    q6 = (1.0 + 2.0 * t1 + c1) * (d ** 3) / 6.0
    q7 = (5.0 - 2.0 * c1 + 28.0 * t1 - 3.0 * (c1 ** 2) + 8.0 * e_prime2 + 24.0 * (t1 ** 2)) * (d ** 5) / 120.0
    lon0_rad = math.radians((zona - 1) * 6 - 180 + 3)
    lon_rad = lon0_rad + (q5 - q6 + q7) / cos_fp

    return (math.degrees(lat_rad), math.degrees(lon_rad))


def extraer_google_maps(texto: str) -> Optional[Tuple[float, float]]:
    """Extrae (lat, lon) desde enlaces de Google Maps."""
    if not texto or ("maps" not in texto.lower() and "goo.gl" not in texto.lower() and "!3d" not in texto.lower()):
        return None
    dec = urllib.parse.unquote(texto)
    patrones = (
        r"@([-+]?\d{1,2}\.\d+)\s*,\s*([-+]?\d{1,3}\.\d+)",
        r"[?&](?:q|ll|query|center)=([-+]?\d{1,2}\.\d+)\s*,\s*([-+]?\d{1,3}\.\d+)",
        r"!3d([-+]?\d{1,2}\.\d+)!4d([-+]?\d{1,3}\.\d+)",
    )
    for pat in patrones:
        m = re.search(pat, dec)
        if m:
            v1 = _a_float(m.group(1))
            v2 = _a_float(m.group(2))
            if v1 is not None and v2 is not None:
                return (v1, v2)
    return None


def _intentar_utm_guarico(
    v1: float,
    v2: float,
    texto_contexto: str = "",
    mun_ref: Optional[MunicipioRef] = None,
) -> Optional[Tuple[float, float, int]]:
    """
    Si (v1, v2) están en rango métrico UTM para Guárico (Este ~140k..860k, Norte ~780k..1.22M),
    los convierte a (lat, lon, zona).
    """
    easting: Optional[float] = None
    northing: Optional[float] = None

    if 140000.0 <= v1 <= 860000.0 and 780000.0 <= v2 <= 1220000.0:
        easting, northing = v1, v2
    elif 140000.0 <= v2 <= 860000.0 and 780000.0 <= v1 <= 1220000.0:
        easting, northing = v2, v1
    else:
        return None

    zona_m = re.search(r"\b(19|20)\s*[NP]?\b", texto_contexto, re.IGNORECASE)
    if zona_m:
        z = int(zona_m.group(1))
        lat, lon = utm_a_wgs84(easting, northing, z)
        return (lat, lon, z)

    if easting >= 480000.0:
        zonas_orden = (19, 20)
    elif easting < 360000.0:
        zonas_orden = (20, 19)
    elif mun_ref is not None and mun_ref.centro_lon > -66.0:
        zonas_orden = (20, 19)
    else:
        zonas_orden = (19, 20)

    for z in zonas_orden:
        lat, lon = utm_a_wgs84(easting, northing, z)
        if GUARICO_LAT_MIN <= lat <= GUARICO_LAT_MAX and GUARICO_LON_MIN <= lon <= GUARICO_LON_MAX:
            return (lat, lon, z)

    z = zonas_orden[0]
    lat, lon = utm_a_wgs84(easting, northing, z)
    return (lat, lon, z)


def _parsear_dms_match(m: re.Match) -> Optional[Tuple[float, Optional[str]]]:
    deg = _a_float(m.group("deg"))
    mins = _a_float(m.group("min"))
    sec = _a_float(m.group("sec")) if m.group("sec") else 0.0
    if deg is None or mins is None or sec is None:
        return None
    if mins >= 60.0 or sec >= 60.0:
        return None
    val = abs(deg) + mins / 60.0 + sec / 3600.0
    hemi = (m.group("hemi_pre") or m.group("hemi_post") or "").upper() or None
    sign = m.group("sign")
    if sign == "-" or hemi in {"S", "O", "W"}:
        val = -val
    return (val, hemi)


def parsear_valor_unico(texto: Any, es_longitud: Optional[bool] = None) -> Optional[float]:
    """
    Convierte una celda individual de latitud o longitud a decimal.
    Soporta DMS, DM, comas decimales, etiquetas ("Lat. 9,91") y signos cardinales.
    """
    if texto is None:
        return None
    if isinstance(texto, (int, float)):
        if math.isnan(texto) if isinstance(texto, float) else False:
            return None
        val = float(texto)
        if val == 0.0:
            return None
        return val

    s = limpiar_texto(texto)
    if not s:
        return None
    if normalizar_clave(s) in {"s i", "si", "n a", "na", "no tiene", "pendiente", "sin informacion", "por levantar", "ninguno", "0"}:
        return None

    # Quitar etiquetas tipo "Lat.:", "Long:", "Latitud", "Longitud"
    s = re.sub(
        r"\b(latitud|longitud|lat|lon|lng|long|coordenada[s]?|norte|este)\b\.?\s*[:=]?",
        " ",
        s,
        flags=re.IGNORECASE,
    ).strip()

    # Intentar DMS primero
    m = _DMS_RE.search(s)
    if m:
        res = _parsear_dms_match(m)
        if res is not None:
            return res[0]

    # Extraer número con posible coma decimal y hemisferio
    s_norm = re.sub(r"(\d),(\d)", r"\1.\2", s)
    hemi_m = re.search(r"\b([NSOEW])\b", s_norm, re.IGNORECASE)
    hemi = hemi_m.group(1).upper() if hemi_m else None

    num_m = re.search(r"[-+]?\d+(?:\.\d+)?", s_norm)
    if not num_m:
        return None
    val = _a_float(num_m.group(0))
    if val is None or val == 0.0:
        return None

    if hemi in {"S", "O", "W"}:
        val = -abs(val)
    elif hemi in {"N", "E"} and es_longitud is False:
        val = abs(val)
    return val


def parsear_par_coordenadas(
    texto_combinado: Any = None,
    texto_lat: Any = None,
    texto_lon: Any = None,
    mun_ref: Optional[MunicipioRef] = None,
) -> Tuple[Optional[float], Optional[float], List[str]]:
    """
    Extrae (lat, lon, notas) desde columnas separadas o una columna combinada.
    Soporta DMS, decimales con coma, enlaces de Google Maps, UTM Zona 19N/20N,
    y corrige longitudes positivas en Guárico a negativas.
    """
    notas: List[str] = []
    lat: Optional[float] = None
    lon: Optional[float] = None

    s_lat = limpiar_texto(texto_lat)
    s_lon = limpiar_texto(texto_lon)
    s_comb = limpiar_texto(texto_combinado)

    # 0. Enlaces de Google Maps en cualquiera de las celdas
    for candidato_url in (s_comb, s_lat, s_lon):
        gmaps = extraer_google_maps(candidato_url)
        if gmaps:
            lat, lon = gmaps
            notas.append("Extraída de enlace Google Maps")
            break

    # 1. Intentar desde columnas separadas si tienen contenido
    if (lat is None or lon is None) and (s_lat or s_lon):
        lat = parsear_valor_unico(texto_lat, es_longitud=False)
        lon = parsear_valor_unico(texto_lon, es_longitud=True)

    # 2. Si falta alguno y existe texto combinado, intentar extraer el par
    if (lat is None or lon is None) and s_comb:
        if normalizar_clave(s_comb) not in {"s i", "n a", "no tiene", "pendiente", "sin informacion", "por levantar"}:
            # 2a. Buscar dos expresiones DMS en la misma cadena
            dms_matches = list(_DMS_RE.finditer(s_comb))
            if len(dms_matches) >= 2:
                p1 = _parsear_dms_match(dms_matches[0])
                p2 = _parsear_dms_match(dms_matches[1])
                if p1 and p2:
                    v1, h1 = p1
                    v2, h2 = p2
                    if h1 in {"O", "W", "E"} or h2 in {"N", "S"}:
                        lon, lat = v1, v2
                    else:
                        lat, lon = v1, v2

            # 2b. Buscar pares etiquetados ("Lat. 9,91 / Long. 67,34")
            if lat is None or lon is None:
                s_clean = re.sub(r"(\d),(\d)", r"\1.\2", s_comb)
                lat_lbl = re.search(
                    r"(?:latitud|lat\.?|norte)\s*[:=]?\s*([-+]?\d+(?:\.\d+)?)\s*([NS])?",
                    s_clean,
                    re.IGNORECASE,
                )
                lon_lbl = re.search(
                    r"(?:longitud|long?\.?|lng\.?|este)\s*[:=]?\s*([-+]?\d+(?:\.\d+)?)\s*([OEW])?",
                    s_clean,
                    re.IGNORECASE,
                )
                if lat_lbl and lon_lbl:
                    lat_v = _a_float(lat_lbl.group(1))
                    lon_v = _a_float(lon_lbl.group(1))
                    if lat_v is not None and lon_v is not None:
                        if (lat_lbl.group(2) or "").upper() == "S":
                            lat_v = -abs(lat_v)
                        if (lon_lbl.group(2) or "").upper() in {"O", "W"}:
                            lon_v = -abs(lon_v)
                        lat, lon = lat_v, lon_v

            # 2c. Buscar dos números decimales/UTM separados por coma, barra, espacio o punto y coma
            if lat is None or lon is None:
                s_clean = re.sub(r"(\d),(\d)", r"\1.\2", s_comb)
                s_clean = re.sub(
                    r"\b(latitud|longitud|lat|lon|lng|long|coordenadas?|utm|zona|norte|este)\b\.?\s*[:=]?",
                    " ",
                    s_clean,
                    flags=re.IGNORECASE,
                )
                nums = re.findall(r"[-+]?\d+(?:\.\d+)?", s_clean)
                if len(nums) >= 2:
                    v1 = _a_float(nums[0])
                    v2 = _a_float(nums[1])
                    if v1 is not None and v2 is not None and v1 != 0.0 and v2 != 0.0:
                        lat, lon = v1, v2

    # 3. Detectar si el par está en metros UTM (Zona 19N / 20N) y convertir a WGS84
    if lat is not None and lon is not None:
        utm_res = _intentar_utm_guarico(lat, lon, f"{s_comb} {s_lat} {s_lon}", mun_ref=mun_ref)
        if utm_res is not None:
            lat, lon, zona_utm = utm_res
            notas.append(f"Convertida de UTM Zona {zona_utm}N")

    # 3b. Restaurar punto decimal si Excel guardó la coordenada sin separador decimal (ej. -6706189608 -> -67.06189608)
    def _restaurar_decimal(v: Optional[float]) -> Tuple[Optional[float], bool]:
        if v is None or abs(v) <= 1000.0:
            return (v, False)
        signo = -1.0 if v < 0 else 1.0
        digs = str(int(round(abs(v))))
        if len(digs) >= 6:
            if digs[:2] in {"64", "65", "66", "67", "68"}:
                res = signo * float(f"{digs[:2]}.{digs[2:]}")
                return (res, True)
            if digs[0] in {"7", "8", "9"}:
                res = signo * float(f"{digs[0]}.{digs[1:]}")
                return (res, True)
            if digs[:2] == "10":
                res = signo * float(f"{digs[:2]}.{digs[2:]}")
                return (res, True)
        return (v, False)

    lat_rest, ok_lat_rest = _restaurar_decimal(lat)
    lon_rest, ok_lon_rest = _restaurar_decimal(lon)
    if ok_lat_rest or ok_lon_rest:
        lat, lon = lat_rest, lon_rest
        notas.append("Punto decimal restaurado")

    # 3c. Detectar e intercambiar Lat/Lon si vinieron invertidas (ej. X=-67.06 en Lat, Y=9.39 en Lon)
    if lat is not None and lon is not None:
        if (64.5 <= abs(lat) <= 68.5) and (7.0 <= lon <= 11.0):
            lat, lon = lon, lat
            notas.append("Lat/Lon intercambiadas corregidas")

    # 4. Corrección de longitud positiva en Guárico / Venezuela (60° a 74° W)
    if lon is not None and 60.0 <= lon <= 74.0:
        lon = -abs(lon)
        notas.append("Longitud positiva corregida a negativa")

    return (lat, lon, notas)


def validar_coordenada(
    lat: Optional[float],
    lon: Optional[float],
    mun_ref: Optional[MunicipioRef],
    mun_bruto: str,
    notas: List[str],
) -> Tuple[str, str, Optional[float], Optional[str]]:
    """
    Valida espacialmente la coordenada respecto al estado Guárico y al municipio declarado.
    Retorna: (coincide_si_no, diagnostico, distancia_centro_km, municipio_detectado)
    """
    sufijo_notas = f" [{'; '.join(notas)}]" if notas else ""

    if lat is None or lon is None:
        return (
            "NO",
            "Sin coordenada válida (faltante, vacía o formato no reconocido).",
            None,
            None,
        )

    # Detectar posible intercambio Lat/Lon (ej. Lat = -67.3, Lon = 9.9)
    if (abs(lat) > 50.0 and 4.0 <= abs(lon) <= 14.0) or (lat < -50.0):
        return (
            "NO",
            f"Coordenadas aparentemente invertidas (Lat={lat:.5f}, Lon={lon:.5f}). Intercambie Latitud y Longitud.{sufijo_notas}",
            None,
            None,
        )

    # Verificar rango geográfico del estado Guárico
    if not (GUARICO_LAT_MIN <= lat <= GUARICO_LAT_MAX and GUARICO_LON_MIN <= lon <= GUARICO_LON_MAX):
        return (
            "NO",
            f"Coordenada fuera del rango geográfico de Guárico (Lat {lat:.5f}, Lon {lon:.5f}; esperado Lat {GUARICO_LAT_MIN}..{GUARICO_LAT_MAX}, Lon {GUARICO_LON_MIN}..{GUARICO_LON_MAX}).{sufijo_notas}",
            None,
            None,
        )

    # Calcular municipio más cercano por anclas y distancia al centro
    mejor_mun: Optional[MunicipioRef] = None
    mejor_ancla_dist = float("inf")
    mejor_ancla_nombre = ""
    for m in MUNICIPIOS_GUARICO:
        for ancla in m.anclas:
            d = haversine_km(lat, lon, ancla.lat, ancla.lon)
            if d < mejor_ancla_dist:
                mejor_ancla_dist = d
                mejor_mun = m
                mejor_ancla_nombre = ancla.nombre

    if mun_ref is None:
        dist_m = haversine_km(lat, lon, mejor_mun.centro_lat, mejor_mun.centro_lon) if mejor_mun else None
        extra = f" La coordenada cae cerca de {mejor_mun.nombre} ({mejor_ancla_nombre}, a {mejor_ancla_dist:.1f} km)." if mejor_mun else ""
        etiqueta = f"'{mun_bruto}'" if mun_bruto else "(vacío)"
        return (
            "NO",
            f"Municipio declarado {etiqueta} no reconocido dentro de los 15 municipios de Guárico.{extra}{sufijo_notas}",
            round(dist_m, 2) if dist_m is not None else None,
            mejor_mun.nombre if mejor_mun else None,
        )

    dist_centro = haversine_km(lat, lon, mun_ref.centro_lat, mun_ref.centro_lon)
    dist_ancla_decl = min(haversine_km(lat, lon, a.lat, a.lon) for a in mun_ref.anclas)
    dentro_ancla_decl = any(
        haversine_km(lat, lon, a.lat, a.lon) <= a.radio_km for a in mun_ref.anclas
    )
    dentro_radio_principal = dist_centro <= mun_ref.radio_km

    # Detectar si claramente cayó en el núcleo de otro municipio distinto al declarado
    cae_en_otro = (
        mejor_mun is not None
        and mejor_mun.nombre != mun_ref.nombre
        and mejor_ancla_dist < dist_ancla_decl * 0.45
        and dist_ancla_decl > 18.0
    )

    if (dentro_radio_principal or dentro_ancla_decl) and not cae_en_otro:
        return (
            "SÍ",
            f"Coordenada válida en {mun_ref.nombre} ({dist_centro:.1f} km del centro de referencia {mun_ref.capital}).{sufijo_notas}",
            round(dist_centro, 2),
            mun_ref.nombre,
        )

    if mejor_mun is not None and mejor_mun.nombre != mun_ref.nombre:
        return (
            "NO",
            f"No coincide con {mun_ref.nombre} ({dist_centro:.1f} km de {mun_ref.capital}); la coordenada cae en jurisdicción de {mejor_mun.nombre} (cerca de {mejor_ancla_nombre}, a {mejor_ancla_dist:.1f} km).{sufijo_notas}",
            round(dist_centro, 2),
            mejor_mun.nombre,
        )

    return (
        "NO",
        f"Fuera del radio esperado de {mun_ref.nombre} ({dist_centro:.1f} km de {mun_ref.capital}, máx. {mun_ref.radio_km:.0f} km).{sufijo_notas}",
        round(dist_centro, 2),
        mejor_mun.nombre if mejor_mun else None,
    )


# Detección de columnas por palabras clave normalizadas
COLUMN_PATTERNS: Dict[str, Tuple[str, ...]] = {
    "nombre": (
        "nombre",
        "institucion",
        "establecimiento",
        "plantel",
        "escuela",
        "liceo",
        "centro",
        "obra",
        "proyecto",
        "infraestructura",
        "instalacion",
        "cancha",
        "pozo",
        "planta",
        "base",
        "clap",
        "bodega",
        "hospital",
        "ambulatorio",
        "cdi",
        "denominacion",
        "ente",
    ),
    "municipio": ("municipio", "mcpo", "mpio"),
    "parroquia": ("parroquia", "pq", "parr"),
    "comunidad": ("comunidad", "direccion", "sector comunidad", "urbanizacion", "barrio", "caserio", "localidad", "ubicacion"),
    "sector": ("sector", "area", "categoria", "tipo"),
    "responsable": ("responsable", "director", "encargado", "coordinador", "contacto", "jefe", "vocero", "representante"),
    "telefono": ("telefono", "tlf", "telf", "celular", "movil", "whatsapp"),
    "latitud": ("latitud", "lat", "norte", "coord y", "y"),
    "longitud": ("longitud", "lon", "lng", "long", "oeste", "coord x", "x"),
    "coordenadas": ("coordenada", "coordenadas", "ubicacion geografica", "gps", "lat long", "latitud longitud"),
}


def clasificar_columna(header_text: str) -> Optional[str]:
    """Identifica el rol semántico de una columna a partir de su encabezado."""
    clave = normalizar_clave(header_text)
    if not clave:
        return None

    # Reglas específicas primero: distinguir columnas separadas de lat/lon antes que combinadas
    palabras = set(clave.split())
    if "latitud" in palabras or "lat" in palabras or clave in {"coord y", "coordenada y", "coordenada norte"}:
        return "latitud"
    if "longitud" in palabras or "lon" in palabras or "lng" in palabras or "long" in palabras or clave in {"coord x", "coordenada x", "coordenada este"}:
        return "longitud"
    if "coordenada" in clave or "lat long" in clave or "latitud longitud" in clave or clave == "gps":
        return "coordenadas"
    if "municipio" in clave or clave in {"mcpo", "mpio", "mun"}:
        return "municipio"
    if "parroquia" in clave or clave in {"pq", "parr"}:
        return "parroquia"
    if any(k in clave for k in ("telefono", "tlf", "telf", "celular", "movil")):
        return "telefono"
    if any(k in clave for k in ("responsable", "director", "encargado", "coordinador", "vocero", "jefe", "representante")):
        return "responsable"
    if any(k in clave for k in ("comunidad", "direccion", "urbanizacion", "barrio", "caserio", "localidad")):
        return "comunidad"
    if clave in {"sector", "area", "categoria"}:
        return "sector"
    if any(k in clave for k in COLUMN_PATTERNS["nombre"]):
        return "nombre"
    if "ubicacion" in clave:
        return "comunidad"
    return None


def construir_grilla_descombinada(ws: openpyxl.worksheet.worksheet.Worksheet) -> Dict[Tuple[int, int], Any]:
    """
    Lee los valores de la hoja propagando el valor superior izquierdo
    de todas las celdas combinadas sin modificar todavía la hoja original.
    """
    grid: Dict[Tuple[int, int], Any] = {}
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            val = ws.cell(r, c).value
            if val is not None:
                grid[(r, c)] = val

    for mr in ws.merged_cells.ranges:
        top_val = ws.cell(mr.min_row, mr.min_col).value
        if top_val is not None:
            for r in range(mr.min_row, mr.max_row + 1):
                for c in range(mr.min_col, mr.max_col + 1):
                    grid[(r, c)] = top_val
    return grid


def detectar_fila_encabezado(
    grid: Dict[Tuple[int, int], Any], max_row: int, max_col: int
) -> Optional[int]:
    """
    Detecta la fila de encabezado (soporta encabezados desplazados por títulos/banners).
    """
    limite_busqueda = min(max_row, 30)
    mejor_fila: Optional[int] = None
    mejor_puntaje = -1

    for r in range(1, limite_busqueda + 1):
        valores = [limpiar_texto(grid.get((r, c))) for c in range(1, max_col + 1)]
        no_vacios = [v for v in valores if v]
        if len(no_vacios) < 2:
            continue

        roles = [clasificar_columna(v) for v in valores if v]
        roles_validos = [x for x in roles if x is not None]
        if not roles_validos:
            continue

        # Mayor peso por diversidad de columnas clave reconocidas
        puntaje = len(set(roles_validos)) * 10 + len(roles_validos) * 3 + len(no_vacios)
        if "municipio" in roles_validos:
            puntaje += 15
        if any(x in roles_validos for x in ("latitud", "longitud", "coordenadas")):
            puntaje += 15
        if "nombre" in roles_validos:
            puntaje += 10

        if puntaje > mejor_puntaje:
            mejor_puntaje = puntaje
            mejor_fila = r

    # Verificar si la fila siguiente es un sub-encabezado (ej. fila r="COORDENADAS", r+1="LATITUD | LONGITUD")
    if mejor_fila is not None and mejor_fila + 1 <= max_row:
        vals_next = [limpiar_texto(grid.get((mejor_fila + 1, c))) for c in range(1, max_col + 1)]
        roles_next = [clasificar_columna(v) for v in vals_next if v]
        if any(x in roles_next for x in ("latitud", "longitud")) and len([v for v in vals_next if v]) >= 2:
            # Si la fila siguiente aporta latitud/longitud donde la anterior solo decía "coordenadas"
            vals_curr = [limpiar_texto(grid.get((mejor_fila, c))) for c in range(1, max_col + 1)]
            roles_curr = [clasificar_columna(v) for v in vals_curr if v]
            if "latitud" not in roles_curr and "longitud" not in roles_curr:
                return mejor_fila + 1

    return mejor_fila


def descombinar_desde_fila(ws: openpyxl.worksheet.worksheet.Worksheet, header_row: int) -> None:
    """
    Descombina celdas a partir de header_row para que el autofiltro de Excel
    funcione correctamente, propagando los valores en cada celda descombinada.
    """
    for mr in list(ws.merged_cells.ranges):
        if mr.max_row >= header_row:
            top_val = ws.cell(mr.min_row, mr.min_col).value
            ws.unmerge_cells(str(mr))
            for r in range(mr.min_row, mr.max_row + 1):
                for c in range(mr.min_col, mr.max_col + 1):
                    if r >= header_row:
                        ws.cell(r, c).value = top_val


def es_fila_resumen_o_vacia(valores: List[str]) -> bool:
    """Detecta filas vacías, plantillas pre-numeradas sin datos o totales al pie."""
    no_vacios = [v for v in valores if v]
    if not no_vacios:
        return True
    # Filas de plantilla vacías que solo tienen el número de ítem (ej. "79") o un guion/"0"
    if len(no_vacios) == 1 and re.fullmatch(r"[\d.\-]+", no_vacios[0]):
        return True
    if all(re.fullmatch(r"[\d.\-/]+", v) for v in no_vacios) and len(no_vacios) <= 2:
        return True
    primero = normalizar_clave(no_vacios[0])
    if len(no_vacios) <= 2 and any(primero.startswith(p) for p in ("total", "subtotal", "observacion", "nota", "fuente")):
        return True
    return False


def estilizar_hoja_auditada(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    header_row: int,
    last_col: int,
    last_row: int,
    col_coincide: int,
    col_diag: int,
) -> None:
    """Aplica estilos, filtros activos, inmovilización y formato condicional verde/rojo."""
    thin = Side(border_style="thin", color="D1D5DB")
    borde = Border(left=thin, right=thin, top=thin, bottom=thin)

    header_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    audit_header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")

    audit_cols = {
        "LAT_AUDITADA",
        "LON_AUDITADA",
        "DISTANCIA_KM",
        "COINCIDE_MUNICIPIO",
        "DIAGNOSTICO_COORDENADA",
    }
    for c in range(1, last_col + 1):
        cell = ws.cell(header_row, c)
        cell.fill = audit_header_fill if limpiar_texto(cell.value) in audit_cols else header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = borde
    ws.row_dimensions[header_row].height = 28

    for r in range(header_row + 1, last_row + 1):
        for c in range(1, last_col + 1):
            cell = ws.cell(r, c)
            cell.border = borde
            if c == col_coincide:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c == col_diag:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # Formato condicional verde / rojo para COINCIDE_MUNICIPIO y DIAGNOSTICO_COORDENADA
    green_fill = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
    green_font = Font(color="166534", bold=True)
    red_fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    red_font = Font(color="991B1B", bold=True)

    if last_row > header_row:
        col_coincide_ltr = get_column_letter(col_coincide)
        col_diag_ltr = get_column_letter(col_diag)
        rango_coincide = f"{col_coincide_ltr}{header_row + 1}:{col_coincide_ltr}{last_row}"
        rango_diag = f"{col_diag_ltr}{header_row + 1}:{col_diag_ltr}{last_row}"

        ws.conditional_formatting.add(
            rango_coincide,
            CellIsRule(operator="equal", formula=['"SÍ"'], fill=green_fill, font=green_font),
        )
        ws.conditional_formatting.add(
            rango_coincide,
            CellIsRule(operator="equal", formula=['"NO"'], fill=red_fill, font=red_font),
        )
        ws.conditional_formatting.add(
            rango_diag,
            FormulaRule(
                formula=[f'${col_coincide_ltr}{header_row + 1}="SÍ"'],
                fill=green_fill,
                font=Font(color="166534"),
            ),
        )
        ws.conditional_formatting.add(
            rango_diag,
            FormulaRule(
                formula=[f'${col_coincide_ltr}{header_row + 1}="NO"'],
                fill=red_fill,
                font=Font(color="991B1B"),
            ),
        )

    # Filtros activos y panel inmovilizado
    ws.auto_filter.ref = f"A{header_row}:{get_column_letter(last_col)}{last_row}"
    ws.freeze_panes = f"A{header_row + 1}"

    # Ajuste automático de ancho de columnas
    for c in range(1, last_col + 1):
        max_len = 12
        for r in range(header_row, min(last_row + 1, header_row + 200)):
            val = limpiar_texto(ws.cell(r, c).value)
            if val:
                max_len = max(max_len, min(len(val) + 3, 48))
        if c == col_diag:
            max_len = max(max_len, 46)
        ws.column_dimensions[get_column_letter(c)].width = max_len


def procesar_archivo_excel(ruta_xlsx: Path) -> Tuple[List[Dict[str, Any]], Path]:
    """
    Procesa todas las hojas de un .xlsx en entradas/, audita cada registro
    y guarda su versión auditada en salidas/<nombre>_auditado.xlsx.
    """
    wb = openpyxl.load_workbook(ruta_xlsx, data_only=True)
    registros_archivo: List[Dict[str, Any]] = []
    sector_archivo = normalizar_sector(ruta_xlsx.stem, fallback="Instituciones")
    hojas_procesadas = 0

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        if ws.max_row < 2 or ws.max_column < 2:
            continue

        grid = construir_grilla_descombinada(ws)
        header_row = detectar_fila_encabezado(grid, ws.max_row, ws.max_column)
        if header_row is None:
            continue

        # Descombinar desde el encabezado para permitir autofiltros y lectura limpia
        descombinar_desde_fila(ws, header_row)

        # Determinar última columna con contenido en el encabezado
        last_orig_col = ws.max_column
        while last_orig_col > 1 and not limpiar_texto(ws.cell(header_row, last_orig_col).value):
            last_orig_col -= 1

        headers: List[str] = []
        col_roles: Dict[str, int] = {}
        for c in range(1, last_orig_col + 1):
            h_txt = limpiar_texto(ws.cell(header_row, c).value)
            # Si había una fila padre inmediatamente arriba (ej. "COORDENADAS"), enriquecer detección
            parent_txt = limpiar_texto(grid.get((header_row - 1, c))) if header_row > 1 else ""
            headers.append(h_txt or f"Columna_{c}")
            rol = clasificar_columna(h_txt) or clasificar_columna(f"{parent_txt} {h_txt}")
            if rol and rol not in col_roles:
                col_roles[rol] = c

        # Si el nombre de la hoja indica un sector específico distinto de genéricos, usarlo; si no, conservar el del archivo
        sector_hoja_cand = normalizar_sector(sheet_name, fallback="")
        if (
            not re.match(r"^(hoja|sheet)\s*\d*$", normalizar_clave(sheet_name))
            and sector_hoja_cand not in {"", "General", "Instituciones"}
        ):
            sector_hoja = sector_hoja_cand
        else:
            sector_hoja = sector_archivo

        # Añadir columnas de auditoría al final
        col_lat_dec = last_orig_col + 1
        col_lon_dec = last_orig_col + 2
        col_coincide = last_orig_col + 3
        col_diag = last_orig_col + 4

        ws.cell(header_row, col_lat_dec).value = "LAT_AUDITADA"
        ws.cell(header_row, col_lon_dec).value = "LON_AUDITADA"
        ws.cell(header_row, col_coincide).value = "COINCIDE_MUNICIPIO"
        ws.cell(header_row, col_diag).value = "DIAGNOSTICO_COORDENADA"

        last_data_row = header_row
        for r in range(header_row + 1, ws.max_row + 1):
            fila_vals = [limpiar_texto(ws.cell(r, c).value) for c in range(1, last_orig_col + 1)]
            if es_fila_resumen_o_vacia(fila_vals):
                continue

            last_data_row = r

            def get_val(rol: str) -> str:
                c_idx = col_roles.get(rol)
                return limpiar_texto(ws.cell(r, c_idx).value) if c_idx else ""

            nombre_inst = get_val("nombre")
            if not nombre_inst:
                # Tomar primera columna de texto no vacía que no sea un número de ítem
                for idx_c, v in enumerate(fila_vals, start=1):
                    if v and not v.isdigit() and idx_c not in {
                        col_roles.get("municipio"),
                        col_roles.get("parroquia"),
                        col_roles.get("latitud"),
                        col_roles.get("longitud"),
                        col_roles.get("coordenadas"),
                    }:
                        nombre_inst = v
                        break
            if not nombre_inst:
                nombre_inst = f"Registro fila {r}"

            mun_original = get_val("municipio")
            mun_norm, mun_ref = normalizar_municipio(mun_original)
            if "municipio" in col_roles and mun_norm:
                ws.cell(r, col_roles["municipio"]).value = mun_norm

            parroquia = get_val("parroquia").title() if get_val("parroquia") else ""
            comunidad = get_val("comunidad")
            responsable = get_val("responsable").title() if get_val("responsable") else ""
            telefono = get_val("telefono")
            sector_celda = get_val("sector")
            sector_final = normalizar_sector(sector_celda, fallback=sector_hoja) if sector_celda else sector_hoja
            if sector_final in {"General", "Instituciones"} and nombre_inst:
                sector_final = normalizar_sector(nombre_inst, fallback=sector_final)

            lat_raw = ws.cell(r, col_roles["latitud"]).value if "latitud" in col_roles else None
            lon_raw = ws.cell(r, col_roles["longitud"]).value if "longitud" in col_roles else None
            comb_raw = ws.cell(r, col_roles["coordenadas"]).value if "coordenadas" in col_roles else None

            lat, lon, notas = parsear_par_coordenadas(
                texto_combinado=comb_raw,
                texto_lat=lat_raw,
                texto_lon=lon_raw,
                mun_ref=mun_ref,
            )

            coincide, diagnostico, dist_km, mun_detectado = validar_coordenada(
                lat=lat,
                lon=lon,
                mun_ref=mun_ref,
                mun_bruto=mun_original,
                notas=notas,
            )

            ws.cell(r, col_lat_dec).value = round(lat, 6) if lat is not None else None
            ws.cell(r, col_lon_dec).value = round(lon, 6) if lon is not None else None
            ws.cell(r, col_coincide).value = coincide
            ws.cell(r, col_diag).value = diagnostico

            registros_archivo.append(
                {
                    "id": f"{ruta_xlsx.stem}_{sheet_name}_{r}",
                    "archivo_origen": ruta_xlsx.name,
                    "hoja": sheet_name,
                    "fila": r,
                    "sector": sector_final,
                    "nombre": nombre_inst,
                    "municipio": mun_norm or mun_original or "Sin especificar",
                    "municipio_original": mun_original,
                    "municipio_detectado": mun_detectado,
                    "parroquia": parroquia or "Sin especificar",
                    "comunidad": comunidad,
                    "responsable": responsable,
                    "telefono": telefono,
                    "lat": round(lat, 6) if lat is not None else None,
                    "lon": round(lon, 6) if lon is not None else None,
                    "distancia_km": dist_km,
                    "coincide_municipio": coincide,
                    "diagnostico": diagnostico,
                }
            )

        if last_data_row > header_row:
            estilizar_hoja_auditada(
                ws=ws,
                header_row=header_row,
                last_col=col_diag,
                last_row=last_data_row,
                col_coincide=col_coincide,
                col_diag=col_diag,
            )
            hojas_procesadas += 1

    salida_xlsx = SALIDAS_DIR / f"{ruta_xlsx.stem}_auditado.xlsx"
    if hojas_procesadas > 0:
        wb.save(salida_xlsx)
    return (registros_archivo, salida_xlsx)


def _kml_color_a_hex(kml_color: str) -> Optional[str]:
    """Convierte color KML (aabbggrr) a #rrggbb."""
    c = (kml_color or "").strip().lstrip("#")
    if len(c) == 8:
        bb, gg, rr = c[2:4], c[4:6], c[6:8]
        return f"#{rr}{gg}{bb}".lower()
    if len(c) == 6:
        bb, gg, rr = c[0:2], c[2:4], c[4:6]
        return f"#{rr}{gg}{bb}".lower()
    return None


def _parsear_coords_kml(texto: str) -> List[Tuple[float, float]]:
    """Convierte texto de <coordinates> KML ('lon,lat[,alt] ...') en lista [(lon, lat)]."""
    coords: List[Tuple[float, float]] = []
    for token in (texto or "").strip().split():
        partes = token.split(",")
        if len(partes) >= 2:
            try:
                lon = float(partes[0])
                lat = float(partes[1])
                if -180.0 <= lon <= 180.0 and -90.0 <= lat <= 90.0:
                    coords.append((lon, lat))
            except ValueError:
                continue
    return coords


def _extraer_geometria_kml(
    elem: ET.Element, kml_ns: str
) -> Tuple[Optional[float], Optional[float], Optional[Dict[str, Any]]]:
    """
    Extrae (lat, lon) representativo y geometría GeoJSON (si es Polygon/LineString/MultiPolygon)
    de un Placemark o MultiGeometry KML.
    """
    tag_pt = f"{{{kml_ns}}}Point"
    tag_poly = f"{{{kml_ns}}}Polygon"
    tag_line = f"{{{kml_ns}}}LineString"
    tag_mg = f"{{{kml_ns}}}MultiGeometry"
    tag_coords = f"{{{kml_ns}}}coordinates"
    tag_outer = f"{{{kml_ns}}}outerBoundaryIs"
    tag_inner = f"{{{kml_ns}}}innerBoundaryIs"
    tag_ring = f"{{{kml_ns}}}LinearRing"

    def _leer_polygon(poly_el: ET.Element) -> Optional[List[List[List[float]]]]:
        anillos: List[List[List[float]]] = []
        outer = poly_el.find(f"{tag_outer}/{tag_ring}/{tag_coords}")
        if outer is None or not outer.text:
            return None
        ext_pts = _parsear_coords_kml(outer.text)
        if len(ext_pts) < 3:
            return None
        if ext_pts[0] != ext_pts[-1]:
            ext_pts.append(ext_pts[0])
        anillos.append([[round(x, 6), round(y, 6)] for x, y in ext_pts])
        for inner_el in poly_el.findall(f"{tag_inner}/{tag_ring}/{tag_coords}"):
            if inner_el.text:
                in_pts = _parsear_coords_kml(inner_el.text)
                if len(in_pts) >= 3:
                    if in_pts[0] != in_pts[-1]:
                        in_pts.append(in_pts[0])
                    anillos.append([[round(x, 6), round(y, 6)] for x, y in in_pts])
        return anillos

    def _centroide_anillo(ring: List[List[float]]) -> Tuple[float, float]:
        pts = ring[:-1] if len(ring) > 1 and ring[0] == ring[-1] else ring
        lon = sum(p[0] for p in pts) / len(pts)
        lat = sum(p[1] for p in pts) / len(pts)
        return lat, lon

    # 1. Point directo
    pt_el = elem.find(tag_pt)
    if pt_el is not None:
        c_el = pt_el.find(tag_coords)
        if c_el is not None and c_el.text:
            pts = _parsear_coords_kml(c_el.text)
            if pts:
                return pts[0][1], pts[0][0], None

    # 2. Polygon directo
    poly_el = elem.find(tag_poly)
    if poly_el is not None:
        anillos = _leer_polygon(poly_el)
        if anillos:
            lat, lon = _centroide_anillo(anillos[0])
            return lat, lon, {"type": "Polygon", "coordinates": anillos}

    # 3. LineString directo
    line_el = elem.find(tag_line)
    if line_el is not None:
        c_el = line_el.find(tag_coords)
        if c_el is not None and c_el.text:
            pts = _parsear_coords_kml(c_el.text)
            if pts:
                mid = pts[len(pts) // 2]
                return mid[1], mid[0], {
                    "type": "LineString",
                    "coordinates": [[round(x, 6), round(y, 6)] for x, y in pts],
                }

    # 4. MultiGeometry
    mg_el = elem.find(tag_mg)
    if mg_el is not None:
        polys = []
        for sub_poly in mg_el.findall(f".//{tag_poly}"):
            anillos = _leer_polygon(sub_poly)
            if anillos:
                polys.append(anillos)
        if polys:
            lat, lon = _centroide_anillo(polys[0][0])
            geom = (
                {"type": "Polygon", "coordinates": polys[0]}
                if len(polys) == 1
                else {"type": "MultiPolygon", "coordinates": polys}
            )
            return lat, lon, geom

        sub_line = mg_el.find(f".//{tag_line}/{tag_coords}")
        if sub_line is not None and sub_line.text:
            pts = _parsear_coords_kml(sub_line.text)
            if pts:
                mid = pts[len(pts) // 2]
                return mid[1], mid[0], {
                    "type": "LineString",
                    "coordinates": [[round(x, 6), round(y, 6)] for x, y in pts],
                }

        sub_pt = mg_el.find(f".//{tag_pt}/{tag_coords}")
        if sub_pt is not None and sub_pt.text:
            pts = _parsear_coords_kml(sub_pt.text)
            if pts:
                return pts[0][1], pts[0][0], None

    return None, None, None


def procesar_archivo_kml(ruta_kml: Path) -> Tuple[List[Dict[str, Any]], Optional[Path]]:
    """
    Lee un archivo .kml (o .kmz) desde entradas/, extrae todos los Placemark
    (puntos, polígonos y líneas), audita cada coordenada contra los municipios
    de Guárico y devuelve (registros, ruta_excel_auditado).
    """
    if ruta_kml.suffix.lower() == ".kmz":
        with zipfile.ZipFile(ruta_kml, "r") as zf:
            kml_names = [n for n in zf.namelist() if n.lower().endswith(".kml")]
            if not kml_names:
                return [], None
            target = "doc.kml" if "doc.kml" in kml_names else kml_names[0]
            xml_bytes = zf.read(target)
        root = ET.fromstring(xml_bytes)
    else:
        tree = ET.parse(ruta_kml)
        root = tree.getroot()

    # Detectar namespace KML (2.2 u otro)
    kml_ns = "http://www.opengis.net/kml/2.2"
    if root.tag.startswith("{"):
        kml_ns = root.tag[1:].split("}")[0]

    def q(tag: str) -> str:
        return f"{{{kml_ns}}}{tag}"

    doc = root.find(q("Document"))
    contenedor = doc if doc is not None else root

    # Mapas de Schema (COLxxx -> displayName)
    schema_fields: Dict[str, str] = {}
    for sf in contenedor.findall(f".//{q('SimpleField')}"):
        fname = sf.attrib.get("name", "")
        dn = sf.findtext(q("displayName")) or fname
        if fname:
            schema_fields[fname] = dn

    # Mapas de estilos -> color hex
    style_colors: Dict[str, str] = {}
    for st in contenedor.findall(f".//{q('Style')}"):
        sid = st.attrib.get("id", "")
        if not sid:
            continue
        col_txt = (
            st.findtext(f"{q('LineStyle')}/{q('color')}")
            or st.findtext(f"{q('PolyStyle')}/{q('color')}")
            or st.findtext(f"{q('IconStyle')}/{q('color')}")
        )
        hex_c = _kml_color_a_hex(col_txt or "")
        if hex_c:
            style_colors[sid] = hex_c

    stylemap_colors: Dict[str, str] = {}
    for sm in contenedor.findall(f".//{q('StyleMap')}"):
        sm_id = sm.attrib.get("id", "")
        if not sm_id:
            continue
        for pair in sm.findall(q("Pair")):
            if pair.findtext(q("key")) == "normal":
                target_id = (pair.findtext(q("styleUrl")) or "").lstrip("#")
                if target_id in style_colors:
                    stylemap_colors[sm_id] = style_colors[target_id]
                    break

    registros: List[Dict[str, Any]] = []
    idx_pm = 0

    def recorrer(nodo: ET.Element, carpeta_actual: str) -> None:
        nonlocal idx_pm
        for sub in nodo.findall(q("Folder")):
            sub_nombre = (sub.findtext(q("name")) or "").strip()
            siguiente = sub_nombre or carpeta_actual
            recorrer(sub, siguiente)

        for pm in nodo.findall(q("Placemark")):
            idx_pm += 1
            nombre = limpiar_texto(pm.findtext(q("name")) or "")
            desc = (pm.findtext(q("description")) or "").strip()

            # ExtendedData (SimpleData y Data)
            meta: Dict[str, str] = {}
            for sd in pm.findall(f".//{q('SimpleData')}"):
                k = sd.attrib.get("name", "")
                label = schema_fields.get(k, k)
                if sd.text:
                    meta[label] = sd.text.strip()
                    meta[k] = sd.text.strip()
            for dt in pm.findall(f".//{q('Data')}"):
                k = dt.attrib.get("name", "")
                v = dt.findtext(q("value")) or ""
                if k and v.strip():
                    meta[k] = v.strip()

            def _pick(*keys: str) -> str:
                for k in keys:
                    for mk, mv in meta.items():
                        if mk.lower() == k.lower() and mv:
                            return mv
                return ""

            mun_orig = _pick("MUNICIPIO", "nom_munici", "Municipio")
            mun_norm, mun_ref = normalizar_municipio(mun_orig)
            parroquia = _pick("PARROQUIA", "nom_parroq", "Parroquia (PDF)", "Parroquia")
            comunidad = _pick(
                "CoMUNA Y CIRCUITO",
                "Comuna y Circuito (Excel)",
                "comuna",
                "COMUNA",
                "circuito",
                "CIRCUITO",
            )
            responsable = _pick("VOCERO", "NOM VOC", "nombre", "Responsable")
            telefono = _pick("TLF_VOCERO", "TEL VOC", "telefono", "Telefono")
            sector_bruto = _pick("sector", "SECTOR", "Tipo CC (Excel)", "TIPO CONSEJO COMUNAL")
            if not sector_bruto:
                sector_bruto = carpeta_actual or "Comunas"
            sector_final = normalizar_sector(sector_bruto, fallback="Comunas" if "comun" in (carpeta_actual + nombre).lower() else "Instituciones")

            lat, lon, geometria = _extraer_geometria_kml(pm, kml_ns)
            coincide, diagnostico, dist_km, mun_detectado = validar_coordenada(
                lat=lat,
                lon=lon,
                mun_ref=mun_ref,
                mun_bruto=mun_orig,
                notas=["KML"],
            )

            style_id = (pm.findtext(q("styleUrl")) or "").lstrip("#")
            color_hex = stylemap_colors.get(style_id) or style_colors.get(style_id)

            reg: Dict[str, Any] = {
                "id": f"{ruta_kml.stem}_kml_{idx_pm}",
                "archivo_origen": ruta_kml.name,
                "hoja": carpeta_actual or "KML",
                "fila": idx_pm,
                "sector": sector_final,
                "nombre": nombre or f"Elemento KML #{idx_pm}",
                "municipio": mun_norm or mun_orig or "Sin especificar",
                "municipio_original": mun_orig,
                "municipio_detectado": mun_detectado,
                "parroquia": parroquia.title() if parroquia else "Sin especificar",
                "comunidad": comunidad,
                "responsable": responsable.title() if responsable else "",
                "telefono": telefono,
                "lat": round(lat, 6) if lat is not None else None,
                "lon": round(lon, 6) if lon is not None else None,
                "distancia_km": dist_km,
                "coincide_municipio": coincide,
                "diagnostico": diagnostico,
            }
            if color_hex:
                reg["color_hex"] = color_hex
            if geometria is not None:
                reg["geometria"] = geometria
            if desc:
                reg["descripcion_html"] = desc
            registros.append(reg)

    recorrer(contenedor, ruta_kml.stem)

    salida_xlsx: Optional[Path] = None
    if registros:
        salida_xlsx = SALIDAS_DIR / f"{ruta_kml.stem}_auditado.xlsx"
        generar_excel_consolidado(registros, salida_xlsx)
    return registros, salida_xlsx


def generar_excel_consolidado(registros: List[Dict[str, Any]], destino: Path) -> None:
    """Genera un Excel maestro consolidado con todos los registros y formato condicional."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Consolidado_Guarico"

    columnas = [
        "SECTOR",
        "NOMBRE_INSTITUCION",
        "MUNICIPIO",
        "PARROQUIA",
        "COMUNIDAD",
        "RESPONSABLE",
        "TELEFONO",
        "LAT_AUDITADA",
        "LON_AUDITADA",
        "DISTANCIA_KM",
        "COINCIDE_MUNICIPIO",
        "DIAGNOSTICO_COORDENADA",
        "ARCHIVO_ORIGEN",
        "HOJA",
    ]
    ws.append(columnas)

    for reg in registros:
        ws.append(
            [
                reg["sector"],
                reg["nombre"],
                reg["municipio"],
                reg["parroquia"],
                reg["comunidad"],
                reg["responsable"],
                reg["telefono"],
                reg["lat"],
                reg["lon"],
                reg["distancia_km"],
                reg["coincide_municipio"],
                reg["diagnostico"],
                reg["archivo_origen"],
                reg["hoja"],
            ]
        )

    last_row = max(2, len(registros) + 1)
    estilizar_hoja_auditada(
        ws=ws,
        header_row=1,
        last_col=len(columnas),
        last_row=last_row,
        col_coincide=11,
        col_diag=12,
    )
    wb.save(destino)


def _construir_descripcion_html(reg: Dict[str, Any]) -> str:
    """Genera la ficha HTML para el globo de Google Earth."""
    color_sector = SECTOR_ESTILOS.get(reg["sector"], SECTOR_ESTILOS["General"])["color_hex"]
    coord_str = f"{reg['lat']:.6f}, {reg['lon']:.6f}" if reg["lat"] is not None else "N/D"
    dist_str = f"{reg['distancia_km']} km" if reg["distancia_km"] is not None else "N/D"
    filas = [
        ("Sector", reg["sector"]),
        ("Municipio", reg["municipio"]),
        ("Parroquia", reg["parroquia"] or "Sin especificar"),
        ("Comunidad", reg["comunidad"] or "Sin especificar"),
        ("Responsable", reg["responsable"] or "Sin especificar"),
        ("Teléfono", reg["telefono"] or "Sin especificar"),
        ("Coordenadas", coord_str),
        ("Dist. al centro", dist_str),
        ("Validación", f"{reg['coincide_municipio']} — {reg['diagnostico']}"),
    ]
    trs = "".join(
        f"<tr><td style='padding:4px 8px;font-weight:bold;color:#cbd5e1;background:#1e293b;'>{xml_escape(k)}</td>"
        f"<td style='padding:4px 8px;color:#f8fafc;background:#0f172a;'>{xml_escape(str(v))}</td></tr>"
        for k, v in filas
    )
    return (
        f"<div style='font-family:Segoe UI,Arial,sans-serif;width:320px;background:#0f172a;color:#f8fafc;"
        f"border:1px solid {color_sector};border-radius:6px;overflow:hidden;'>"
        f"<div style='background:{color_sector};color:#0f172a;padding:8px 10px;font-weight:bold;font-size:14px;'>"
        f"{xml_escape(reg['nombre'])}</div>"
        f"<table style='width:100%;border-collapse:collapse;font-size:12px;'>{trs}</table></div>"
    ).replace("]]>", "]]&gt;")


def generar_kmz(registros: List[Dict[str, Any]], destino: Path, titulo_doc: str) -> int:
    """
    Genera un archivo .kmz (conteniendo doc.kml) solo con los registros
    donde COINCIDE_MUNICIPIO == 'SÍ', agrupados por Sector y Municipio.
    """
    verificados = [
        r
        for r in registros
        if r["coincide_municipio"] == "SÍ" and r["lat"] is not None and r["lon"] is not None
    ]

    # Estilos por sector
    sectores_presentes = sorted({r["sector"] for r in verificados} | set(SECTOR_ESTILOS.keys()))
    styles_xml: List[str] = []
    for sec in sectores_presentes:
        estilo = SECTOR_ESTILOS.get(sec, SECTOR_ESTILOS["General"])
        style_id = f"style_{re.sub(r'[^a-z0-9]+', '_', normalizar_clave(sec))}"
        styles_xml.append(
            f"""  <Style id="{style_id}">
    <IconStyle>
      <color>{estilo['kml_color']}</color>
      <scale>1.1</scale>
      <Icon><href>{estilo['kml_icon']}</href></Icon>
    </IconStyle>
    <LabelStyle><scale>0.85</scale></LabelStyle>
  </Style>"""
        )

    # Agrupar por Sector -> Municipio
    arbol: Dict[str, Dict[str, List[Dict[str, Any]]]] = {}
    for reg in verificados:
        arbol.setdefault(reg["sector"], {}).setdefault(reg["municipio"], []).append(reg)

    folders_xml: List[str] = []
    for sector in sorted(arbol.keys()):
        style_id = f"style_{re.sub(r'[^a-z0-9]+', '_', normalizar_clave(sector))}"
        mun_folders: List[str] = []
        for mun in sorted(arbol[sector].keys()):
            placemarks: List[str] = []
            for reg in arbol[sector][mun]:
                desc_html = _construir_descripcion_html(reg)
                placemarks.append(
                    f"""      <Placemark>
        <name>{xml_escape(reg['nombre'])}</name>
        <styleUrl>#{style_id}</styleUrl>
        <description><![CDATA[{desc_html}]]></description>
        <Point>
          <coordinates>{reg['lon']:.6f},{reg['lat']:.6f},0</coordinates>
        </Point>
      </Placemark>"""
                )
            mun_folders.append(
                f"""    <Folder>
      <name>{xml_escape(mun)} ({len(arbol[sector][mun])})</name>
{chr(10).join(placemarks)}
    </Folder>"""
            )
        total_sec = sum(len(v) for v in arbol[sector].values())
        folders_xml.append(
            f"""  <Folder>
    <name>{xml_escape(sector)} ({total_sec})</name>
{chr(10).join(mun_folders)}
  </Folder>"""
        )

    kml_content = f"""<?xml version="1.0" encoding="UTF-8"?>
<kml xmlns="http://www.opengis.net/kml/2.2">
<Document>
  <name>{xml_escape(titulo_doc)}</name>
  <description>Datos georreferenciados verificados del Estado Guárico, Venezuela.</description>
{chr(10).join(styles_xml)}
{chr(10).join(folders_xml)}
</Document>
</kml>
"""
    with zipfile.ZipFile(destino, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("doc.kml", kml_content.encode("utf-8"))

    return len(verificados)


def marcar_duplicados(registros: List[Dict[str, Any]]) -> int:
    """
    Detecta posibles registros duplicados por (nombre + municipio) o por
    coordenadas a menos de 50 metros entre registros distintos.
    """
    grupos_nombre: Dict[str, List[int]] = {}
    for idx, r in enumerate(registros):
        r["es_duplicado"] = False
        r["duplicado_info"] = ""
        clave_n = f"{normalizar_clave(r['nombre'])}|{normalizar_clave(r['municipio'])}"
        if len(normalizar_clave(r["nombre"])) >= 4:
            grupos_nombre.setdefault(clave_n, []).append(idx)

    for indices in grupos_nombre.values():
        if len(indices) > 1:
            for idx in indices:
                registros[idx]["es_duplicado"] = True
                registros[idx]["duplicado_info"] = f"Nombre repetido en {registros[idx]['municipio']} ({len(indices)} veces)"

    # Cercanía espacial (< 0.05 km = 50 m)
    con_coord = [(idx, r) for idx, r in enumerate(registros) if r.get("lat") is not None and r.get("lon") is not None]
    for i in range(len(con_coord)):
        idx_a, ra = con_coord[i]
        for j in range(i + 1, len(con_coord)):
            idx_b, rb = con_coord[j]
            if abs(ra["lat"] - rb["lat"]) > 0.001 or abs(ra["lon"] - rb["lon"]) > 0.001:
                continue
            d_km = haversine_km(ra["lat"], ra["lon"], rb["lat"], rb["lon"])
            if d_km < 0.05:
                for idx_x, otro in ((idx_a, rb), (idx_b, ra)):
                    registros[idx_x]["es_duplicado"] = True
                    nota_dist = f"Coordenada a <50 m de '{otro['nombre']}'"
                    prev = registros[idx_x]["duplicado_info"]
                    registros[idx_x]["duplicado_info"] = f"{prev}; {nota_dist}" if prev else nota_dist

    return sum(1 for r in registros if r["es_duplicado"])


def generar_datos_json(
    registros: List[Dict[str, Any]],
    archivos_excel_salida: List[str],
    archivos_kmz_salida: List[str],
    destino: Path,
) -> Dict[str, Any]:
    """Construye y guarda salidas/datos_guarico.json para el visor web."""
    n_duplicados = marcar_duplicados(registros)
    total = len(registros)
    coinciden = sum(1 for r in registros if r["coincide_municipio"] == "SÍ")
    no_coinciden = total - coinciden

    sectores = sorted({r["sector"] for r in registros})
    municipios_con_datos = sorted({r["municipio"] for r in registros})

    resumen_municipios = [
        {
            "nombre": m.nombre,
            "capital": m.capital,
            "lat": m.centro_lat,
            "lon": m.centro_lon,
            "radio_km": m.radio_km,
        }
        for m in MUNICIPIOS_GUARICO
    ]

    payload = {
        "generado_en": datetime.now().isoformat(timespec="seconds"),
        "resumen": {
            "total": total,
            "coinciden": coinciden,
            "no_coinciden": no_coinciden,
            "duplicados": n_duplicados,
            "porcentaje_valido": round((coinciden / total) * 100, 1) if total else 0.0,
        },
        "sectores": sectores,
        "estilos_sectores": {
            s: SECTOR_ESTILOS.get(s, SECTOR_ESTILOS["General"])["color_hex"]
            for s in sectores
        },
        "municipios_con_datos": municipios_con_datos,
        "municipios_referencia": resumen_municipios,
        "archivos_salida": {
            "xlsx": archivos_excel_salida,
            "kmz": archivos_kmz_salida,
        },
        "registros": registros,
    }

    destino.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return payload


def procesar_todo() -> Dict[str, Any]:
    """Ejecuta el pipeline completo sobre todos los .xlsx, .kml y .kmz de entradas/."""
    ENTRADAS_DIR.mkdir(parents=True, exist_ok=True)
    SALIDAS_DIR.mkdir(parents=True, exist_ok=True)

    archivos_entrada = sorted(
        p
        for p in ENTRADAS_DIR.iterdir()
        if p.is_file()
        and not p.name.startswith("~$")
        and p.suffix.lower() in {".xlsx", ".kml", ".kmz"}
    )

    todos_registros: List[Dict[str, Any]] = []
    excel_salidas: List[str] = []
    kmz_salidas: List[str] = []

    for ruta in archivos_entrada:
        print(f"Procesando {ruta.name}...")
        if ruta.suffix.lower() in {".kml", ".kmz"}:
            regs, ruta_auditado = procesar_archivo_kml(ruta)
        else:
            regs, ruta_auditado = procesar_archivo_excel(ruta)
        todos_registros.extend(regs)
        if ruta_auditado is not None and ruta_auditado.exists():
            excel_salidas.append(ruta_auditado.name)

    # Excel consolidado
    ruta_consolidado_xlsx = SALIDAS_DIR / "guarico_consolidado_auditado.xlsx"
    generar_excel_consolidado(todos_registros, ruta_consolidado_xlsx)
    if ruta_consolidado_xlsx.name not in excel_salidas:
        excel_salidas.insert(0, ruta_consolidado_xlsx.name)

    # KMZ consolidado
    ruta_consolidado_kmz = SALIDAS_DIR / "guarico_verificado.kmz"
    n_kmz = generar_kmz(
        todos_registros,
        ruta_consolidado_kmz,
        "Estado Guárico — Infraestructura Verificada",
    )
    kmz_salidas.append(ruta_consolidado_kmz.name)

    # KMZ individuales por sector
    sectores = sorted({r["sector"] for r in todos_registros})
    for sector in sectores:
        regs_sec = [r for r in todos_registros if r["sector"] == sector]
        if any(r["coincide_municipio"] == "SÍ" for r in regs_sec):
            slug = re.sub(r"[^a-z0-9]+", "_", normalizar_clave(sector)).strip("_")
            nombre_kmz = f"{slug}_verificado.kmz"
            generar_kmz(regs_sec, SALIDAS_DIR / nombre_kmz, f"Guárico — Sector {sector}")
            kmz_salidas.append(nombre_kmz)

    # JSON para visor web
    payload = generar_datos_json(
        registros=todos_registros,
        archivos_excel_salida=excel_salidas,
        archivos_kmz_salida=kmz_salidas,
        destino=SALIDAS_DIR / "datos_guarico.json",
    )

    print(
        f"Auditoría completada: {payload['resumen']['total']} registros | "
        f"SÍ: {payload['resumen']['coinciden']} | "
        f"NO: {payload['resumen']['no_coinciden']} | "
        f"KMZ exportados: {n_kmz} puntos."
    )
    return payload


if __name__ == "__main__":
    procesar_todo()
