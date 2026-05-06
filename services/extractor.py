"""
Extrae datos desde un archivo Excel origen
(simula lo que luego será la BD)
"""

import pandas as pd


def obtener_registros_desde_excel(ruta: str) -> list:
    """
    Lee un Excel y lo convierte en lista de diccionarios

    :param ruta: Ruta del archivo Excel origen
    :return: Lista de registros (dict)
    """

    # Leer Excel
    df = pd.read_excel(ruta)

    # Convertir a lista de diccionarios
    registros = df.to_dict(orient="records")

    return registros