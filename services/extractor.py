"""
Módulo encargado de extraer registros
desde el archivo Excel origen.

Actualmente el sistema trabaja
con un archivo Excel exportado
desde PostgreSQL vía ODBC.

Responsabilidades:
- leer archivo Excel origen
- convertir información a registros
- retornar estructura utilizable
  por el sistema

Flujo:
Excel origen
→ pandas
→ lista de diccionarios
→ main.py
"""

import pandas as pd

from utils.logger import logger
from services.excel_refresh import (
    actualizar_excel_odbc
)


# =========================================
# EXTRACCIÓN DE REGISTROS
# =========================================
def obtener_registros_desde_excel(
    ruta: str
) -> list:

    """
    Lee un archivo Excel origen
    y convierte los registros
    en una lista de diccionarios.

    Args:
        ruta (str):
            Ruta del archivo Excel.

    Returns:
        list:
            Lista de registros.
    """

    try:

        logger.info(
            f"Iniciando lectura del archivo: "
            f"{ruta}"
        )

        # =================================
        # ACTUALIZAR EXCEL ODBC
        # =================================
        

        actualizar_excel_odbc(ruta)

        logger.info(
            "Excel actualizado correctamente"
        )

        # =================================
        # LEER ARCHIVO EXCEL
        # =================================

        df = pd.read_excel(ruta)

        logger.info(
            "Archivo Excel leído "
            "correctamente"
        )

        # =================================
        # CONVERTIR A REGISTROS
        # =================================

        registros = df.to_dict(
            orient="records"
        )

        logger.info(
            f"Registros convertidos "
            f"correctamente: "
            f"{len(registros)}"
        )

        return registros

    except FileNotFoundError:

        logger.error(
            f"Archivo no encontrado: "
            f"{ruta}"
        )

        raise FileNotFoundError(
            f"No se encontró el archivo: {ruta}"
        )

    except Exception as error:

        logger.error(
            f"Error leyendo archivo Excel: "
            f"{error}"
        )

        raise Exception(
            f"Error procesando archivo Excel: "
            f"{error}"
        )