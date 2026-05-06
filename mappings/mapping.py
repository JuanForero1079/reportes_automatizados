"""
Mapping de campos BD → Excel
Define en qué celda se escribe cada dato y su tipo
"""

mapping_info = {
    "departamento_name": {
        "cell": "B6",
        "type": "dropdown"
    },
    "municipio_name": {
        "cell": "B7",
        "type": "dropdown"
    },
    "zona_asignada": {
        "cell": "B8",
        "type": "text"
    },
    "fecha_asignada": {
        "cell": "B9",
        "type": "date"
    },
    "operador_dh": {
        "cell": "B10",
        "type": "dropdown"
    },
    "operador_erae": {
        "cell": "B11",
        "type": "text"
    },
    "lider_erae": {
        "cell": "B12",
        "type": "text"
    },
    "facilitator": {
        "cell": "B13",
        "type": "text"
    },
    "fecha_diligencia": {
        "cell": "B14",
        "type": "date"
    }
}