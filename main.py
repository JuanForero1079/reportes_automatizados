"""
Punto de entrada del sistema de automatización de reportes.

Responsabilidades:
- Leer datos desde el Excel origen
- Iterar registros
- Generar un archivo Excel por cada registro
- Manejar errores de ejecución de forma controlada
"""

import os
from services.extractor import obtener_registros_desde_excel
from services.excel_writer import generar_excel


def main():
    """
    Flujo principal del sistema:

    1. Validar existencia del archivo de entrada
    2. Leer registros desde Excel
    3. Generar un reporte por cada registro
    """

    ruta_excel = "input/datos_origen.xlsx"

    # 1. Validar que el archivo exista
    if not os.path.exists(ruta_excel):
        print(f"Error: No se encontró el archivo {ruta_excel}")
        print("Verifica que el archivo esté en la carpeta 'input'")
        return

    try:
        # 2. Leer datos
        registros = obtener_registros_desde_excel(ruta_excel)

        if not registros:
            print("No se encontraron registros para procesar")
            return

        print(f"Registros encontrados: {len(registros)}")

        # 3. Generar reportes
        for i, registro in enumerate(registros, start=1):
            print(f"Procesando registro {i}...")
            generar_excel(registro)

        print("Proceso finalizado correctamente")

    except Exception as e:
        # 4. Manejo de errores global
        print("Error inesperado durante la ejecución")
        print(f"Detalle: {str(e)}")


if __name__ == "__main__":
    main()