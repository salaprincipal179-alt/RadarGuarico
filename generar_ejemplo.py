#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
generar_ejemplo.py — Script opcional para crear archivos Excel de prueba en entradas/
con encabezados desplazados, celdas combinadas, múltiples hojas y distintos formatos
de coordenadas (DMS, comas decimales, etiquetas, longitud positiva y errores intencionales).
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Alignment, Font

ENTRADAS_DIR = Path(__file__).resolve().parent / "entradas"


def crear_excels_prueba() -> None:
    ENTRADAS_DIR.mkdir(parents=True, exist_ok=True)

    # 1. Archivo Aguas.xlsx con encabezado desplazado (fila 4), celdas combinadas y 2 hojas
    wb1 = openpyxl.Workbook()
    ws1 = wb1.active
    ws1.title = "Pozos_y_Plantas"

    ws1.merge_cells("A1:H1")
    ws1["A1"] = "GOBERNACIÓN DEL ESTADO GUÁRICO — HIDROPÁEZ"
    ws1["A1"].font = Font(bold=True, size=13)
    ws1["A1"].alignment = Alignment(horizontal="center")

    ws1.merge_cells("A2:H2")
    ws1["A2"] = "REPORTE DE INFRAESTRUCTURA HÍDRICA 2026"

    encabezados = [
        "NOMBRE DE LA OBRA",
        "MUNICIPIO",
        "PARROQUIA",
        "COMUNIDAD",
        "RESPONSABLE",
        "TELEFONO",
        "COORDENADAS",
        "ESTATUS",
    ]
    for c, h in enumerate(encabezados, start=1):
        ws1.cell(4, c).value = h

    filas_aguas = [
        ["Planta Potabilizadora El Castrero", "JUAN GERMAN ROSCIO", "San Juan de los Morros", "El Castrero", "Carlos Pérez", "0414-5551101", "9°55'52.8\"N 67°20'38.0\"O", "Operativa"],
        ["Pozo Profundo Valle Verde", "san juan de los morros", "San Juan de los Morros", "Valle Verde", "María Gómez", "0412-5552202", "9,905400, -67,351200", "Operativa"],
        ["Estación de Bombeo Tamanaco", "LEONARDO INFANTE", "Valle de la Pascua", "Tamanaco", "Luis Rodríguez", "0424-5553303", "Lat. 9,215300 / Long. 66,007200", "En revisión"],
        ["Pozo Error Ubicación (en SJLM)", "Infante", "Valle de la Pascua", "Centro", "Ana Díaz", "0416-5554404", "9.911700, -67.353600", "Error GPS"],
        ["Sistema Hídrico Calabozo Sur", "Francisco de Miranda", "Calabozo", "Vicario III", "Pedro Rojas", "0414-5555505", "8°55'27.0\"N 67°25'45.0\"O", "Operativa"],
        ["Pozo Sin Coordenada", "Ortiz", "Ortiz", "La Esperanza", "José Silva", "0412-5556606", "PENDIENTE", "Por levantar"],
    ]
    for idx, fila in enumerate(filas_aguas, start=5):
        for c, val in enumerate(fila, start=1):
            ws1.cell(idx, c).value = val

    # Celdas combinadas verticales en Municipio (filas 5 y 6 comparten Roscio)
    ws1.merge_cells("B5:B6")

    # Segunda hoja en el mismo libro
    ws2 = wb1.create_sheet("Acueductos_Rurales")
    ws2.append(["INSTALACION", "MUNICIPIO", "PARROQUIA", "COMUNIDAD", "RESPONSABLE", "TELEFONO", "LATITUD", "LONGITUD"])
    ws2.append(["Acueducto Cabruta", "Las Mercedes del Llano", "Cabruta", "Casco Central", "Elena Lara", "0414-7778899", "7,648100", "66,246400"])
    ws2.append(["Tanque El Sombrero", "JULIAN MELLADO", "El Sombrero", "Banco Obrero", "Raúl Méndez", "0424-8889900", "9.386700", "-67.058300"])

    wb1.save(ENTRADAS_DIR / "Aguas_Guarico.xlsx")

    # 2. Archivo Educacion_Deportes.xlsx con varias hojas y sectores
    wb2 = openpyxl.Workbook()
    ws_edu = wb2.active
    ws_edu.title = "Educacion"
    ws_edu.merge_cells("A1:G1")
    ws_edu["A1"] = "MINISTERIO DE EDUCACIÓN — GUÁRICO"
    ws_edu.append([])
    ws_edu.append(["PLANTEL EDUCATIVO", "MUNICIPIO", "PARROQUIA", "COMUNIDAD", "DIRECTOR", "TLF", "LATITUD", "LONGITUD"])
    ws_edu.append(["Liceo Rómulo Gallegos", "Roscio", "San Juan de los Morros", "Av. Bolívar", "Prof. Carmen Ruiz", "0414-1112233", "9.9085", "-67.3578"])
    ws_edu.append(["U.E. José Félix Ribas", "Tucupido", "Tucupido", "Centro", "Prof. Juan Morales", "0412-2223344", "9°16'55.0\"N", "65°46'18.0\"O"])
    ws_edu.append(["Escuela Altagracia", "Altagracia de Orituco", "Altagracia", "Paural", "Prof. Rosa Vera", "0416-3334455", "9,8603", "-66,3814"])
    ws_edu.append(["Escuela Fuera de Guárico", "Zaraza", "Zaraza", "Unare", "Prof. Luis Tovar", "0424-4445566", "11.5000", "-65.3247"])

    ws_dep = wb2.create_sheet("Deportes")
    ws_dep.append(["CANCHA / ESTADIO", "MUNICIPIO", "PARROQUIA", "COMUNIDAD", "ENCARGADO", "TELEFONO", "COORDENADAS"])
    ws_dep.append(["Estadio Polideportivo Camaguán", "Esteros de Camaguán", "Camaguán", "Sector Centro", "Miguel Ángel", "0414-9990011", "8.1094, -67.6064"])
    ws_dep.append(["Cancha Techada El Socorro", "El Socorro", "El Socorro", "La Manga", "Sofía Castillo", "0412-6667788", "8°59'43.0\"N 65°44'30.8\"O"])

    wb2.save(ENTRADAS_DIR / "Educacion_y_Deportes.xlsx")
    print(f"Archivos de prueba generados en: {ENTRADAS_DIR}")


if __name__ == "__main__":
    crear_excels_prueba()

