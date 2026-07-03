"""
Módulo encargado de cargar
y administrar la configuración
global del sistema.
"""

# =========================================
# IMPORTACIONES
# =========================================

import json
import os


# =========================================
# RUTA BASE
# =========================================

import sys

BASE_DIR = (
    os.path.dirname(sys.executable)
    if getattr(sys, "frozen", False)
    else os.path.dirname(
        os.path.dirname(__file__)
    )
)


# =========================================
# RUTA DEL ARCHIVO DE CONFIGURACIÓN
# =========================================

RUTA_CONFIG = os.path.join(
    BASE_DIR,
    "config",
    "config.json"
)


# =========================================
# CARGAR CONFIGURACIÓN
# =========================================

with open(
    RUTA_CONFIG,
    "r",
    encoding="utf-8"
) as archivo_config:

    CONFIG = json.load(archivo_config)


# =========================================
# VARIABLES GLOBALES
# =========================================

RUTA_EXCEL = os.path.join(
    BASE_DIR,
    CONFIG["ruta_excel"]
)

RUTA_TEMPLATE = os.path.join(
    BASE_DIR,
    CONFIG["template_excel"]
)

RUTA_OUTPUT = os.path.join(
    BASE_DIR,
    CONFIG["output_dir"]
)

#print(f"BASE_DIR: {BASE_DIR}")
#print(f"RUTA_CONFIG: {RUTA_CONFIG}")
#print(f"RUTA_EXCEL: {RUTA_EXCEL}")
#print(f"RUTA_TEMPLATE: {RUTA_TEMPLATE}")
#print(f"RUTA_OUTPUT: {RUTA_OUTPUT}") 


# =========================================
# VALIDAR ARCHIVO EXCEL
# =========================================
def validar_archivo_excel():

    """
    Valida que el archivo Excel
    exista en la ruta configurada.
    """

    if not os.path.exists(RUTA_EXCEL):

        raise FileNotFoundError(
            f"No existe el archivo Excel: "
            f"{RUTA_EXCEL}"
        )


# =========================================
# VALIDAR TEMPLATE
# =========================================
def validar_template_excel():

    """
    Valida que el template Excel
    exista en la ruta configurada.
    """

    if not os.path.exists(RUTA_TEMPLATE):

        raise FileNotFoundError(
            f"No existe el template Excel: "
            f"{RUTA_TEMPLATE}"
        )


# =========================================
# CREAR DIRECTORIO OUTPUT
# =========================================
def crear_directorio_output():

    """
    Crea el directorio de salida
    si no existe.
    """

    os.makedirs(
        RUTA_OUTPUT,
        exist_ok=True
    )

    