"""
Módulo encargado de actualizar
archivos Excel conectados mediante
ODBC o consultas externas.

Responsabilidades:
- abrir archivo Excel
- ejecutar RefreshAll()
- esperar finalización de consultas
- guardar cambios
- cerrar Excel correctamente

Flujo:

Excel origen
→ RefreshAll()
→ Esperar consultas
→ Guardar
→ Cerrar
→ Retornar control
"""

import os
import time

import pythoncom
import win32com.client

from utils.logger import logger


# =========================================
# ACTUALIZACIÓN DE EXCEL ODBC
# =========================================


def actualizar_excel_odbc(
    ruta_excel: str
) -> None:
    """
    Actualiza un archivo Excel con
    conexiones externas (ODBC).

    Args:
        ruta_excel (str):
            Ruta del archivo Excel.

    Returns:
        None
    """

    pythoncom.CoInitialize()

    excel = None
    workbook = None

    try:

        ruta_absoluta = os.path.abspath(
            ruta_excel
        )

        logger.info(
            "Iniciando actualización "
            f"del Excel: {ruta_absoluta}"
        )

        # ==============================
        # ABRIR EXCEL
        # ==============================

        excel = win32com.client.DispatchEx(
            "Excel.Application"
        )

        excel.Visible = False

        excel.DisplayAlerts = False

        print(ruta_absoluta)
        print("Existe:", os.path.exists(ruta_absoluta))

        workbook = excel.Workbooks.Open(
            ruta_absoluta
        )

        
        

        logger.info(
            "Archivo Excel abierto "
            "correctamente"
        )

        # ==============================
        # REFRESCAR CONSULTAS
        # ==============================

        logger.info(
            "Ejecutando RefreshAll()"
        )

        workbook.RefreshAll()

        # ==============================
        # ESPERAR CONSULTAS ASÍNCRONAS
        # ==============================

        try:

            excel.CalculateUntilAsyncQueriesDone()

        except Exception:

            logger.warning(
                "No fue posible utilizar "
                "CalculateUntilAsyncQueriesDone(). "
                "Se utilizará espera manual."
            )

            time.sleep(10)

        logger.info(
            "Actualización finalizada"
        )

        # ==============================
        # GUARDAR CAMBIOS
        # ==============================

        workbook.Save()

        logger.info(
            "Archivo Excel guardado"
        )

    except Exception as error:

        logger.error(
            "Error actualizando Excel "
            f"ODBC: {error}"
        )

        raise Exception(
            "Error durante la actualización "
            f"del Excel: {error}"
        )

    finally:

        # ==============================
        # CERRAR ARCHIVO
        # ==============================

        try:

            if workbook is not None:

                workbook.Close(
                    SaveChanges=True
                )

                logger.info(
                    "Workbook cerrado"
                )

        except Exception as error:

            logger.warning(
                "Error cerrando workbook: "
                f"{error}"
            )

        # ==============================
        # CERRAR EXCEL
        # ==============================

        try:

            if excel is not None:

                excel.Quit()

                logger.info(
                    "Excel cerrado"
                )

        except Exception as error:

            logger.warning(
                "Error cerrando Excel: "
                f"{error}"
            )


        # ==============================
        # LIBERAR COM
        # ==============================            
        pythoncom.CoUninitialize()    