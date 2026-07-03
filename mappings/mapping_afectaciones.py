"""
Mapping para la sección:
4. AFECTACIONES

La sección se divide en:

1. Filas simples
   - check individual
   - algunas con comentario independiente

2. Bloque especial
   - únicamente checks individuales
   - descripción general tomada desde:
     detalle_evento

IMPORTANTE:
La celda unificada C32-F37 ya NO concatena
textos individuales.
"""

# =========================================
# FILAS SIMPLES
# =========================================

mapping_afectaciones_simple = {

    # =====================================
    # Escuelas afectadas
    #
    # B29 -> check
    # C29 -> descripción
    # =====================================
    "escuelas": {
        "check_cell": "B29",
        "text_cell": "C29"
    },

    # =====================================
    # Centros de salud afectados
    #
    # B30 -> check
    # C30 -> descripción
    # =====================================
    "centro_de_salud": {
        "check_cell": "B30",
        "text_cell": "C30"
    },

    # =====================================
    # Centros de encuentro humanitario
    #
    # B31 -> check
    # No tiene comentario individual
    # =====================================
    "centro_encuentro_humanitario": {
        "check_cell": "B31"
    }
}


# =========================================
# BLOQUE ESPECIAL
# =========================================

mapping_afectaciones_bloque = {

    # =====================================
    # Caminos interveredales
    #
    # B32 -> check
    # =====================================
    "caminos_interveredales": {
        "check_cell": "B32"
    },

    # =====================================
    # Caminos de acceso privado
    #
    # B33 -> check
    # =====================================
    "caminos_acceso_privado": {
        "check_cell": "B33"
    },

    # =====================================
    # Vivienda
    #
    # B34 -> check
    # =====================================
    "vivienda": {
        "check_cell": "B34"
    },

    # =====================================
    # Fuentes de agua
    #
    # B35 -> check
    # =====================================
    "fuentes_agua": {
        "check_cell": "B35"
    },

    # =====================================
    # Zonas de trabajo
    #
    # B36 -> check
    # =====================================
    "zonas_trabajo": {
        "check_cell": "B36"
    },

    # =====================================
    # Otros
    #
    # B37 -> check
    # =====================================
    "otros": {
        "check_cell": "B37"
    }
}