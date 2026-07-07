"""
Módulo encargado de generar archivos Excel
a partir del template base del proyecto.

Responsabilidades:
- copiar el template base
- abrir el archivo mediante Microsoft Excel
- procesar información por secciones
- escribir datos utilizando COM
- conservar formatos, listas y validaciones
- generar archivos Excel finales
- manejar errores de generación

Secciones implementadas:
- información general
- contacto
- amenazas
- afectaciones
- efectos adicionales
- vulnerabilidades
- capacidades

Características:
- automatización mediante COM
- conservación de validaciones
- conservación de listas desplegables
- conservación de formatos
- arquitectura modular
- manejo controlado de errores
"""

# =========================================
# IMPORTACIONES
# =========================================

import os
import re
import shutil

from datetime import datetime

import pythoncom
import win32com.client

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
    Escribe un valor en una celda
    utilizando Microsoft Excel
    mediante COM.

    Args:
        ws:
            Hoja activa de Excel.

        cell (str):
            Celda destino.

        valor:
            Valor a escribir.
    """

    try:

        ws.Range(cell).Value = valor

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

        if field != "departamento_name":
            continue

        valor = "Antioquia"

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
    
    print("================================")
    print("Archivo:", __file__)
    print("================================")
    
    excel = None
    workbook = None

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
        # PREPARAR MICROSOFT EXCEL
        # =================================

        logger.info(
            "Preparando Microsoft Excel"
        )

        pythoncom.CoInitialize()

        excel = win32com.client.DispatchEx(
            "Excel.Application"
        )

        excel.Visible = False

        excel.DisplayAlerts = False

        logger.info(
            "Instancia de Excel creada "
            "correctamente"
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

        filename = os.path.join(
            RUTA_OUTPUT,
            f"reporte_"
            f"{id_record}_"
            f"{fecha_diligencia}_"
            f"{contacto}_"
            f"{timestamp}.xlsx"
        )

        # =================================
        # VALIDAR TEMPLATE
        # =================================

        if not os.path.exists(
            RUTA_TEMPLATE
        ):

            raise FileNotFoundError(
                f"No se encontró el "
                f"template: {RUTA_TEMPLATE}"
            )

        # =================================
        # COPIAR TEMPLATE
        # =================================

        logger.info(
            "Copiando template "
            "al archivo de salida"
        )

        logger.info(f"RUTA_TEMPLATE: {RUTA_TEMPLATE}")
        logger.info(f"DESTINO: {filename}")
        
        shutil.copy2(
            RUTA_TEMPLATE,
            filename
        )

        logger.info(
            "Template copiado "
            "correctamente"
        )

        print(os.path.abspath(RUTA_TEMPLATE))

        # =================================
        # ABRIR COPIA DEL TEMPLATE
        # =================================

        logger.info(
            "Abriendo archivo Excel"
        )

        workbook = excel.Workbooks.Open(
            os.path.abspath(filename)
        )

        ws = workbook.Worksheets(1)

        print("================================")
        print("Workbook:", workbook.FullName)
        print("FileFormat:", workbook.FileFormat)
        print("ReadOnly:", workbook.ReadOnly)
        print("Sheets:", workbook.Worksheets.Count)
        print("Shapes:", ws.Shapes.Count)

        try:
           print("Validation B6:", ws.Range("B6").Validation.Type)
        except Exception as e:
            print("Validation Error:", e)

        print("================================")

        logger.info(
            "Archivo Excel abierto "
            "correctamente"
        )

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

        """logger.info(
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
        )"""

        # =================================
        # GUARDAR ARCHIVO
        # =================================

        logger.info(
            f"Guardando archivo: "
            f"{filename}"
        )

        print("----- ANTES DE SAVE -----")
        print("Shapes:", ws.Shapes.Count)
        print("Validation:", ws.Range("B6").Validation.Type)

        workbook.Save()

        print("----- DESPUÉS DE SAVE -----")
        print("Shapes:", ws.Shapes.Count)
        print("Validation:", ws.Range("B6").Validation.Type)

        print("Saved:", workbook.Saved)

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
            f"No se encontró el "
            f"template: {RUTA_TEMPLATE}"
        )

        print(
            "\n[ERROR] No se encontró "
            "el archivo template."
        )

        raise

    except PermissionError:

        logger.error(
            "No fue posible guardar "
            "el archivo Excel"
        )

        print(
            "\n[ERROR] No fue posible "
            "guardar el archivo Excel."
        )

        raise

    except Exception as error_excel:

        logger.error(
            f"Error generando Excel: "
            f"{error_excel}"
        )

        print(
            f"\n[ERROR] {error_excel}"
        )

        raise

    finally:

        # ==============================
        # CERRAR WORKBOOK
        # ==============================

        try:

            if workbook is not None:

                workbook.Close(
                    SaveChanges=False
                )

                logger.info(
                    "Workbook cerrado"
                )

        except Exception as error:

            logger.warning(
                f"Error cerrando workbook: "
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
                f"Error cerrando Excel: "
                f"{error}"
            )

        # ==============================
        # FINALIZAR COM
        # ==============================

        try:

            pythoncom.CoUninitialize()

        except Exception:

            pass
        