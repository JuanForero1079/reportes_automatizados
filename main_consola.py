"""
Punto de entrada del sistema de automatización
de reportes Excel.

Responsabilidades:
- validar existencia del archivo origen
- validar configuración inicial
- leer registros desde el Excel fuente
- permitir generar uno o todos los registros
- generar reportes Excel automáticamente
- manejar errores de forma controlada

Flujo general:
main.py
→ config.py
→ extractor.py
→ excel_writer.py
→ template.xlsx
→ output/
"""

# =========================================
# IMPORTACIONES
# =========================================


from services.extractor import (
    obtener_registros_desde_excel
)

from services.excel_writer_openpyxl import (
    generar_excel
)

from utils.logger import logger

from config.config import (
    RUTA_EXCEL,
    validar_archivo_excel,
    validar_template_excel,
    crear_directorio_output
)

from tqdm import tqdm

from services.extractor import (
    obtener_registros_desde_excel
)


# =========================================
# UTILIDADES
# =========================================
def mostrar_menu():

    """
    Muestra el menú principal
    del sistema.
    """

    print("\nSeleccione una opción:")
    print("1. Generar un solo registro")
    print("2. Generar todos los registros")


def obtener_registros_municipio(
    registros,
    municipio
):

    """
    Filtra registros utilizando
    el municipio ingresado
    por el usuario.

    Args:
        registros (list):
            Lista de registros cargados.

        municipio (str):
            Municipio a buscar.

    Returns:
        list:
            Registros encontrados.
    """

    resultado = []

    for registro in registros:

        municipio_registro = str(
            registro.get(
                "municipio_name",
                ""
            )
        ).strip().lower()

        if municipio_registro == municipio:

            resultado.append(registro)

    return resultado


def mostrar_error(mensaje):

    """
    Muestra errores de forma
    estandarizada.
    """

    print(f"\n[ERROR] {mensaje}")


def mostrar_info(mensaje):

    """
    Muestra mensajes informativos
    de forma estandarizada.
    """

    print(f"\n[INFO] {mensaje}")


def mostrar_success(mensaje):

    """
    Muestra mensajes de éxito
    de forma estandarizada.
    """

    print(f"\n[SUCCESS] {mensaje}")


# =========================================
# FUNCIÓN PRINCIPAL
# =========================================
def main():

    """
    Ejecuta el flujo principal
    del sistema.
    """

    print("\n" + "=" * 50)
    print("SISTEMA DE AUTOMATIZACIÓN DE REPORTES")
    print("=" * 50)

    logger.info("Inicio del sistema")

    # =====================================
    # VALIDAR ARCHIVO ORIGEN
    # =====================================

    while True:

        try:

            validar_archivo_excel()

            logger.info(
                f"Archivo origen encontrado: "
                f"{RUTA_EXCEL}"
            )

            break

        except FileNotFoundError as error:

            logger.error(str(error))

            mostrar_error(
                "No se encontró el archivo origen"
            )

            print(
                f"\nVerifique la existencia del archivo "
                f"en la ruta:\n{RUTA_EXCEL}"
            )

            input(
                "\nPresione ENTER después "
                "de corregir el problema..."
            )

    # =====================================
    # VALIDAR TEMPLATE
    # =====================================

    try:

        validar_template_excel()

        logger.info(
            "Template Excel validado "
            "correctamente"
        )

    except FileNotFoundError as error:

        logger.error(str(error))

        mostrar_error(
            "No se encontró el template Excel"
        )

        print(error)

        return

    # =====================================
    # CREAR DIRECTORIO OUTPUT
    # =====================================

    crear_directorio_output()

    logger.info(
        "Directorio output verificado"
    )

    try:

        # =================================
        # LEER REGISTROS
        # =================================

        logger.info(
            "Iniciando lectura de registros"
        )

        registros = obtener_registros_desde_excel(
            RUTA_EXCEL
        )

        # =================================
        # VALIDAR REGISTROS
        # =================================

        if not registros:

            logger.warning(
                "No se encontraron registros "
                "para procesar"
            )

            mostrar_info(
                "No se encontraron registros "
                "para procesar"
            )

            return

        total = len(registros)

        logger.info(
            f"Registros cargados correctamente: "
            f"{total}"
        )

        mostrar_info(
            f"Registros encontrados: {total}"
        )

        # =================================
        # SELECCIÓN DEL MODO DE GENERACIÓN
        # =================================

        mostrar_menu()

        opcion = input(
            "\nIngrese una opción: "
        ).strip()

        # =================================
        # VALIDAR OPCIÓN VACÍA
        # =================================

        if not opcion:

            logger.warning(
                "El usuario no ingresó "
                "una opción válida"
            )

            mostrar_error(
                "Debe ingresar una opción válida"
            )

            return

        # =================================
        # GENERACIÓN MASIVA
        # =================================

        if opcion == "2":

            logger.info(
                "Modo seleccionado: "
                "generación masiva"
            )

            for indice, registro in enumerate(
                tqdm(
                registros,
                desc="Generando reportes",
                unit="reporte"
                ),
                start=1
            ):

                logger.info(
                    f"Procesando registro "
                    f"{indice}/{total}"
                )

                print(
                    f"\n[PROCESO] Procesando "
                    f"registro {indice}/{total}"
                )

                try:

                    generar_excel(registro)

                    logger.info(
                        f"Registro {indice} "
                        f"procesado correctamente"
                    )

                except Exception as error_registro:

                    logger.error(
                        f"Error en registro "
                        f"{indice}: "
                        f"{error_registro}"
                    )

                    mostrar_error(
                        f"Error en registro "
                        f"{indice}"
                    )

                    print(error_registro)

            logger.info(
                "Proceso masivo finalizado "
                "correctamente"
            )

            mostrar_success(
                "Proceso finalizado correctamente"
            )

        # =================================
        # GENERACIÓN INDIVIDUAL
        # =================================

        elif opcion == "1":

            logger.info(
                "Modo seleccionado: "
                "generación individual"
            )

            # =============================
            # INGRESAR MUNICIPIO
            # =============================

            while True:

                municipio = input(
                    "\nIngrese el municipio: "
                ).strip().lower()

                # =========================
                # VALIDAR MUNICIPIO VACÍO
                # =========================

                if not municipio:

                    logger.warning(
                        "El usuario no ingresó "
                        "un municipio"
                    )

                    mostrar_error(
                        "Debe ingresar un municipio"
                    )

                    continue

                logger.info(
                    f"Municipio seleccionado: "
                    f"{municipio}"
                )

                # =========================
                # FILTRAR REGISTROS
                # =========================

                registros_filtrados = (
                    obtener_registros_municipio(
                        registros,
                        municipio
                    )
                )

                # =========================
                # VALIDAR RESULTADOS
                # =========================

                if not registros_filtrados:

                    logger.warning(
                        f"No se encontraron registros "
                        f"para el municipio: "
                        f"{municipio}"
                    )

                    mostrar_error(
                        "Del municipio que busca "
                        "no hay coincidencias"
                    )

                    print(
                        "Ingrese nuevamente "
                        "el municipio."
                    )

                    continue

                break

            # =============================
            # MOSTRAR REGISTROS
            # =============================

            mostrar_info(
                "Registros encontrados:"
            )

            for indice, registro in enumerate(
                registros_filtrados,
                start=1
            ):

                identificador = str(
                    registro.get(
                        "id_record",
                        "sin_id"
                    )
                )

                fecha = str(
                    registro.get(
                        "fecha_diligencia",
                        "sin_fecha"
                    )
                )

                contacto = str(
                    registro.get(
                        "contacto",
                        "sin_contacto"
                    )
                )

                cargo = str(
                    registro.get(
                        "cargo",
                        "sin_cargo"
                    )
                )

                print(
                    f"{indice}. "
                    f"ID: {identificador} | "
                    f"Fecha: {fecha} | "
                    f"Contacto: {contacto} | "
                    f"Cargo: {cargo}"
                )

            # =============================
            # SELECCIONAR REGISTRO
            # =============================

            seleccion = input(
                "\nSeleccione el número "
                "del registro: "
            ).strip()

            # =============================
            # VALIDAR SELECCIÓN NUMÉRICA
            # =============================

            if not seleccion.isdigit():

                logger.warning(
                    "Selección inválida "
                    "ingresada por el usuario"
                )

                mostrar_error(
                    "Selección inválida"
                )

                return

            seleccion = int(seleccion)

            # =============================
            # VALIDAR RANGO
            # =============================

            if (
                seleccion < 1
                or seleccion > len(registros_filtrados)
            ):

                logger.warning(
                    "El usuario seleccionó "
                    "un registro inexistente"
                )

                mostrar_error(
                    "El registro seleccionado "
                    "no existe"
                )

                return

            registro = registros_filtrados[
                seleccion - 1
            ]

            # =============================
            # GENERAR REPORTE
            # =============================

            try:

                logger.info(
                    "Iniciando generación "
                    "del reporte individual"
                )

                print(
                    "\n[PROCESO] Generando reporte..."
                )

                generar_excel(registro)

                logger.info(
                    "Reporte generado "
                    "correctamente"
                )

                mostrar_success(
                    "Reporte generado correctamente"
                )

            except Exception as error_registro:

                logger.error(
                    f"Error generando reporte: "
                    f"{error_registro}"
                )

                mostrar_error(
                    "Error generando el reporte"
                )

                print(error_registro)

        # =================================
        # OPCIÓN INVÁLIDA
        # =================================

        else:

            logger.warning(
                f"Opción inválida ingresada: "
                f"{opcion}"
            )

            mostrar_error(
                "Opción inválida"
            )

    except Exception as error_general:

        # =================================
        # ERROR GENERAL
        # =================================

        logger.error(
            f"Error general del sistema: "
            f"{error_general}"
        )

        mostrar_error(
            "Error general del sistema"
        )

        print(error_general)


# =========================================
# ENTRY POINT
# =========================================
if __name__ == "__main__":

    main()