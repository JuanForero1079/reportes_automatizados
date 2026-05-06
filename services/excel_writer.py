"""
Módulo encargado de generar archivos Excel a partir del template.

VERSIÓN FINAL:
- Información general
- Contacto
- Amenazas
- Afectaciones (completo)
- Efectos adicionales
- Limpieza de datos

Incluye manejo seguro de celdas combinadas.
"""

import os
from datetime import datetime
from openpyxl import load_workbook

# Mappings
from mappings.mapping import mapping_info
from mappings.mapping_contacto import mapping_contacto
from mappings.mapping_amenazas import mapping_amenazas
from mappings.mapping_afectaciones import (
    mapping_afectaciones_simple,
    mapping_afectaciones_bloque
)
from mappings.mapping_efectos import (
    mapping_efectos,
    mapping_efectos_texto
)


# =========================
# LIMPIEZA
# =========================
def limpiar_valor(valor):
    if valor is None:
        return ""

    valor = str(valor).strip()

    if valor.lower() == "nan":
        return ""

    return valor


# =========================
# CELDAS COMBINADAS
# =========================
def escribir_en_celda(ws, cell, valor):
    for merged_range in ws.merged_cells.ranges:
        if cell in merged_range:
            cell = merged_range.start_cell.coordinate
            break

    ws[cell] = valor


# =========================
# SECCIONES
# =========================
def procesar_info_general(ws, data):
    for field, config in mapping_info.items():
        valor = limpiar_valor(data.get(field))
        escribir_en_celda(ws, config["cell"], valor)


def procesar_contacto(ws, data):
    for field, config in mapping_contacto.items():
        valor = limpiar_valor(data.get(field))
        escribir_en_celda(ws, config["cell"], valor)


def procesar_amenazas(ws, data):
    for field, config in mapping_amenazas.items():
        valor = limpiar_valor(data.get(field))
        escribir_en_celda(ws, config["cell"], valor)


# =========================
# AFECTACIONES
# =========================
def procesar_afectaciones(ws, data):

    # --- FILAS NORMALES
    for field, config in mapping_afectaciones_simple.items():

        valor = limpiar_valor(data.get(field)).lower()
        texto = limpiar_valor(data.get(field + "_txt"))

        escribir_en_celda(
            ws,
            config["check_cell"],
            "X" if valor == "si" else ""
        )

        if "text_cell" in config:
            escribir_en_celda(ws, config["text_cell"], texto)

    # --- BLOQUE GRANDE
    descripcion = []

    for field, config in mapping_afectaciones_bloque.items():

        valor = limpiar_valor(data.get(field)).lower()
        texto = limpiar_valor(data.get(config["text_field"]))

        escribir_en_celda(
            ws,
            config["check_cell"],
            "X" if valor == "si" else ""
        )

        if valor == "si" and texto:
            descripcion.append(f"{config['label']}: {texto}")

    escribir_en_celda(ws, "C32", "\n".join(descripcion))


# =========================
# EFECTOS ADICIONALES
# =========================
def procesar_efectos(ws, data):

    # --- SI / NO + TEXTO
    for field, config in mapping_efectos.items():

        valor = limpiar_valor(data.get(field)).lower()
        texto = limpiar_valor(data.get(field + "_txt"))

        # escribir "si" o "no"
        escribir_en_celda(ws, config["value_cell"], valor)

        # comentario
        escribir_en_celda(ws, config["text_cell"], texto)

    # --- TEXTO LARGO
    for field, config in mapping_efectos_texto.items():

        texto = limpiar_valor(data.get(field))
        escribir_en_celda(ws, config["cell"], texto)


# =========================
# GENERADOR
# =========================
def generar_excel(data):

    os.makedirs("output", exist_ok=True)

    wb = load_workbook("templates/template.xlsx")
    ws = wb.active

    procesar_info_general(ws, data)
    procesar_contacto(ws, data)
    procesar_amenazas(ws, data)
    procesar_afectaciones(ws, data)
    procesar_efectos(ws, data)

    id_record = limpiar_valor(data.get("id_record", "sin_id"))
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    filename = f"output/reporte_{id_record}_{timestamp}.xlsx"

    try:
        wb.save(filename)
        print(f"✔ Archivo generado: {filename}")

    except PermissionError:
        print("Error: cierra el archivo si está abierto")