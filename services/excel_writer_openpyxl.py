"""
Módulo encargado de generar archivos Excel
a partir del template base del proyecto.

Responsabilidades:
- cargar el template Excel
- procesar información por secciones
- escribir datos en celdas normales y combinadas
- limpiar valores inválidos
- generar archivos Excel finales
- manejar errores de generación

Secciones implementadas:
- información general
- contacto
- amenazasdond?
- afectaciones
- efectos adicionales
- vulnerabilidades
- capacidades

Características:
- soporte para merged cells
- limpieza automática de datos
- arquitectura modular
- manejo controlado de errores
- generación automática de archivos
"""

# =========================================
# IMPORTACIONES
# =========================================

import os
import re

from datetime import datetime

from openpyxl import load_workbook

from utils.logger import logger


# =========================================
# MAPPINGS
# =========================================

from mappings.mapping import (
    mapping_info
)

from mappings.mapping_contacto import (
    mapping_contacto
)

from mappings.mapping_amenazas import (
    mapping_amenazas
)

from mappings.mapping_afectaciones import (
    mapping_afectaciones_simple,
    mapping_afectaciones_bloque
)

from mappings.mapping_efectos import (
    mapping_efectos,
    mapping_efectos_texto
)

from mappings.mapping_vulnerabilidades import (
    mapping_vulnerabilidades
)

from mappings.mapping_capacidades import (
    mapping_capacidades,
    mapping_capacidades_educativas
)

from config.config import (
    RUTA_TEMPLATE,
    RUTA_OUTPUT
)

# =========================================
# LIMPIEZA DE DATOS
# =========================================
def limpiar_valor(valor):

    """
    Limpia valores provenientes
    del Excel origen.

    Reglas aplicadas:
    - None -> ""
    - nan -> ""
    - elimina espacios innecesarios

    Args:
        valor:
            Valor original.

    Returns:
        str:
            Valor limpio.
    """

    if valor is None:

        return ""

    valor = str(valor).strip()

    if valor.lower() == "nan":

        return ""

    return valor


# =========================================
# LIMPIAR TEXTO PARA NOMBRES DE ARCHIVO
# =========================================
def limpiar_texto_archivo(texto):

    """
    Limpia caracteres inválidos
    para nombres de archivos.

    Reemplaza:
    - espacios por "_"
    - elimina caracteres especiales

    Args:
        texto (str):
            Texto original.

    Returns:
        str:
            Texto seguro para archivos.
    """

    texto = limpiar_valor(texto)

    texto = texto.replace(" ", "_")

    texto = re.sub(
        r'[^A-Za-z0-9_\-]',
        '',
        texto
    )

    return texto


# =========================================
# ESCRITURA SEGURA EN CELDAS
# =========================================
def escribir_en_celda(
    ws,
    cell,
    valor
):

    """
    Escribe valores respetando
    celdas combinadas.

    Si la celda pertenece a un
    merged cell, automáticamente
    se utiliza la celda superior
    izquierda del rango.

    Esto evita el error:
    'MergedCell' object attribute
    'value' is read-only

    Args:
        ws:
            Worksheet activa.

        cell (str):
            Celda destino.

        valor:
            Valor a escribir.
    """

    try:

        for merged_range in ws.merged_cells.ranges:

            if cell in merged_range:

                cell = (
                    merged_range
                    .start_cell
                    .coordinate
                )

                break

        ws[cell] = valor

    except Exception as error_escritura:

        logger.error(
            f"Error escribiendo en "
            f"la celda {cell}: "
            f"{error_escritura}"
        )

        raise


# =========================================
# INFORMACIÓN GENERAL
# =========================================
def procesar_info_general(
    ws,
    data
):

    """
    Procesa la sección:
    información general.
    """

    for field, config in mapping_info.items():

        valor = limpiar_valor(
            data.get(field)
        )

        escribir_en_celda(
            ws,
            config["cell"],
            valor
        )


# =========================================
# CONTACTO
# =========================================
def procesar_contacto(
    ws,
    data
):

    """
    Procesa la sección:
    contacto.
    """

    for field, config in mapping_contacto.items():

        valor = limpiar_valor(
            data.get(field)
        )

        escribir_en_celda(
            ws,
            config["cell"],
            valor
        )


# =========================================
# AMENAZAS
# =========================================
def procesar_amenazas(
    ws,
    data
):

    """
    Procesa la sección:
    amenazas.
    """

    for field, config in mapping_amenazas.items():

        valor = limpiar_valor(
            data.get(field)
        )

        escribir_en_celda(
            ws,
            config["cell"],
            valor
        )


# =========================================
# AFECTACIONES
# =========================================
def procesar_afectaciones(
    ws,
    data
):

    """
    Procesa la sección:
    afectaciones.

    Incluye:
    - checks automáticos
    - comentarios
    - bloque especial
    - detalle general del evento
    """

    # =====================================
    # AFECTACIONES SIMPLES
    # =====================================

    for field, config in (
        mapping_afectaciones_simple.items()
    ):

        valor = limpiar_valor(
            data.get(field)
        ).lower()

        texto = limpiar_valor(
            data.get(field + "_txt")
        )

        escribir_en_celda(
            ws,
            config["check_cell"],
            "X" if valor == "si" else ""
        )

        if "text_cell" in config:

            escribir_en_celda(
                ws,
                config["text_cell"],
                texto
            )

    # =====================================
    # BLOQUE ESPECIAL
    # =====================================

    for field, config in (
        mapping_afectaciones_bloque.items()
    ):

        valor = limpiar_valor(
            data.get(field)
        ).lower()

        escribir_en_celda(
            ws,
            config["check_cell"],
            "X" if valor == "si" else ""
        )

    # =====================================
    # DETALLE GENERAL DEL EVENTO
    # =====================================

    detalle_evento = limpiar_valor(
        data.get("detalle_evento")
    )

    escribir_en_celda(
        ws,
        "C32",
        detalle_evento
    )


# =========================================
# EFECTOS ADICIONALES
# =========================================
def procesar_efectos(
    ws,
    data
):

    """
    Procesa la sección:
    efectos adicionales.
    """

    # =====================================
    # RESPUESTAS SI / NO
    # =====================================

    for field, config in mapping_efectos.items():

        valor = limpiar_valor(
            data.get(field)
        ).lower()

        texto = limpiar_valor(
            data.get(field + "_txt")
        )

        escribir_en_celda(
            ws,
            config["value_cell"],
            valor
        )

        escribir_en_celda(
            ws,
            config["text_cell"],
            texto
        )

    # =====================================
    # TEXTOS LARGOS
    # =====================================

    for field, config in (
        mapping_efectos_texto.items()
    ):

        texto = limpiar_valor(
            data.get(field)
        )

        escribir_en_celda(
            ws,
            config["cell"],
            texto
        )


# =========================================
# VULNERABILIDADES
# =========================================
def procesar_vulnerabilidades(
    ws,
    data
):

    """
    Procesa la sección:
    vulnerabilidades.

    IMPORTANTE:
    - no modificar preguntas
    - no modificar títulos
    - solo escribir respuestas
    """

    for field, config in (
        mapping_vulnerabilidades.items()
    ):

        texto = limpiar_valor(
            data.get(field)
        )

        escribir_en_celda(
            ws,
            config["cell"],
            texto
        )


# =========================================
# CAPACIDADES
# =========================================
def procesar_capacidades(
    ws,
    data
):

    """
    Procesa la sección:
    capacidades.

    Incluye:
    - capacidades institucionales
    - capacidades escolares
    - instituciones educativas
    """

    # =====================================
    # CAPACIDADES GENERALES
    # =====================================

    for field, config in (
        mapping_capacidades.items()
    ):

        valor = limpiar_valor(
            data.get(field)
        ).lower()

        texto = limpiar_valor(
            data.get(field + "_txt")
        )

        escribir_en_celda(
            ws,
            config["value_cell"],
            valor
        )

        escribir_en_celda(
            ws,
            config["text_cell"],
            texto
        )

    # =====================================
    # INSTITUCIONES EDUCATIVAS
    # =====================================

    for field, config in (
        mapping_capacidades_educativas.items()
    ):

        valor = limpiar_valor(
            data.get(field)
        ).lower()

        escribir_en_celda(
            ws,
            config["value_cell"],
            valor
        )

    # =====================================
    # NOTA
    # =====================================
    #
    # La celda consolidada E62-F66
    # permanece vacía temporalmente.
    #
    # Actualmente el formulario
    # origen no incluye un campo
    # asociado a esta sección.
    #
    # La estructura queda preparada
    # para futuras ampliaciones.
    #
    # =====================================


# =========================================
# GENERADOR PRINCIPAL
# =========================================
def generar_excel(data):

    """
    Genera un archivo Excel individual
    utilizando el template base.

    Args:
        data (dict):
            Registro individual.

    Returns:
        str:
            Ruta del archivo generado.
    """

    logger.info(
        "Iniciando generación "
        "del archivo Excel"
    )

    # =====================================
    # CREAR CARPETA OUTPUT
    # =====================================

    os.makedirs(
        RUTA_OUTPUT,
        exist_ok=True
    )

    try:

        # =================================
        # CARGAR TEMPLATE
        # =================================

        logger.info(
            "Cargando template Excel"
        )

        wb = load_workbook(
            RUTA_TEMPLATE
        )

        ws = wb.active

        # =================================
        # PROCESAR SECCIONES
        # =================================

        logger.info(
            "Procesando información general"
        )

        procesar_info_general(
            ws,
            data
        )

        logger.info(
            "Procesando contacto"
        )

        procesar_contacto(
            ws,
            data
        )

        logger.info(
            "Procesando amenazas"
        )

        procesar_amenazas(
            ws,
            data
        )

        logger.info(
            "Procesando afectaciones"
        )

        procesar_afectaciones(
            ws,
            data
        )

        logger.info(
            "Procesando efectos adicionales"
        )

        procesar_efectos(
            ws,
            data
        )

        logger.info(
            "Procesando vulnerabilidades"
        )

        procesar_vulnerabilidades(
            ws,
            data
        )

        logger.info(
            "Procesando capacidades"
        )

        procesar_capacidades(
            ws,
            data
        )

        # =================================
        # DATOS PARA NOMBRE DEL ARCHIVO
        # =================================

        id_record = limpiar_texto_archivo(
            data.get(
                "id_record",
                "sin_id"
            )
        )

        fecha_diligencia = limpiar_texto_archivo(
            data.get(
                "fecha_diligencia",
                "sin_fecha"
            )
        )

        contacto = limpiar_texto_archivo(
            data.get(
                "contacto",
                "sin_contacto"
            )
        )

        timestamp = datetime.now().strftime(
            "%Y%m%d_%H%M%S"
        )

        # =================================
        # GENERAR NOMBRE FINAL
        # =================================

        filename = os.path.join (
            RUTA_OUTPUT,
            f"reporte_"
            f"{id_record}_"
            f"{fecha_diligencia}_"
            f"{contacto}_"
            f"{timestamp}.xlsx"
        )

        # =================================
        # GUARDAR ARCHIVO
        # =================================

        logger.info(
            f"Guardando archivo: "
            f"{filename}"
        )

        wb.save(filename)

        logger.info(
            f"Archivo generado "
            f"correctamente: "
            f"{filename}"
        )

        print(
            f"✔ Archivo generado: "
            f"{filename}"
        )

        return filename

    except FileNotFoundError:

        logger.error(
            "No se encontró "
            "el template Excel"
        )

        print(
            "\n[ERROR] No se encontró "
            "el template.xlsx"
        )

        raise

    except PermissionError:

        logger.error(
            "El archivo Excel "
            "está abierto"
        )

        print(
            "\n[ERROR] Cierra el archivo "
            "Excel si está abierto"
        )

        raise

    except Exception as error_excel:

        logger.error(
            f"Error generando Excel: "
            f"{error_excel}"
        )

        print(
            "\n[ERROR] Ocurrió un error "
            "durante la generación "
            "del Excel"
        )

        raise

