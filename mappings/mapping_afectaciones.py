"""
Mapping para la sección AFECTACIONES
"""

# FILAS NORMALES (29–31)
mapping_afectaciones_simple = {
    "escuelas": {
        "check_cell": "B29",
        "text_cell": "C29"
    },
    "centro_de_salud": {
        "check_cell": "B30",
        "text_cell": "C30"
    },
    "centro_encuentro_humanitario": {
        "check_cell": "B31"
        # NO escribir texto aquí
    }
}


# BLOQUE ESPECIAL (32–37)
mapping_afectaciones_bloque = {
    "caminos_interveredales": {
        "check_cell": "B32",
        "text_field": "caminos_interveredales_txt",
        "label": "Caminos interveredales"
    },
    "caminos_acceso_privado": {
        "check_cell": "B33",
        "text_field": "caminos_acceso_privado_txt",
        "label": "Caminos acceso privado"
    },
    "vivienda": {
        "check_cell": "B34",
        "text_field": "vivienda_txt",
        "label": "Vivienda"
    },
    "fuentes_agua": {
        "check_cell": "B35",
        "text_field": "fuentes_agua_txt",
        "label": "Fuentes de agua"
    },
    "zonas_trabajo": {
        "check_cell": "B36",
        "text_field": "zonas_trabajo_txt",
        "label": "Zonas de trabajo"
    },
    "otros": {
        "check_cell": "B37",
        "text_field": "otros_txt",
        "label": "Otros"
    }
}