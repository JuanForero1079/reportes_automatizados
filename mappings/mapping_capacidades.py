"""
Mapping de la sección:
6. CAPACIDADES

La sección se divide en:

1. Capacidades institucionales y comunitarias
   - respuesta si/no
   - comentario individual

2. Capacidades escolares del municipio
   - respuesta si/no
   - comentario individual

3. Instituciones educativas
   - únicamente respuestas si/no

IMPORTANTE:
La celda E62-F66 permanece vacía
porque actualmente la encuesta
no contiene campos de descripción
para esta subsección.
"""

# =========================================
# CAPACIDADES INSTITUCIONALES
# Y COMUNITARIAS
# =========================================

mapping_capacidades = {

    # =====================================
    # ¿Existen facilitadores ERAE?
    #
    # C52-D52 -> si/no
    # E52-F52 -> descripción
    # =====================================
    "facilitadores_erae": {
        "value_cell": "C52",
        "text_cell": "E52"
    },

    # =====================================
    # ¿Existen instancias municipales?
    #
    # C53-D53 -> si/no
    # E53-F53 -> descripción
    # =====================================
    "instancias_municipales": {
        "value_cell": "C53",
        "text_cell": "E53"
    },

    # =====================================
    # ¿Existen acciones ERAE
    # en planeación?
    #
    # C54-D54 -> si/no
    # E54-F54 -> descripción
    # =====================================
    "acciones_erae_planeacion": {
        "value_cell": "C54",
        "text_cell": "E54"
    },

    # =====================================
    # ¿Existen recursos ERAE?
    #
    # C55-D55 -> si/no
    # E55-F55 -> descripción
    # =====================================
    "recursos_erae": {
        "value_cell": "C55",
        "text_cell": "E55"
    },

    # =====================================
    # ¿Existen instancias
    # de monitoreo?
    #
    # C56-D56 -> si/no
    # E56-F56 -> descripción
    # =====================================
    "instancias_monitoreo": {
        "value_cell": "C56",
        "text_cell": "E56"
    },

    # =====================================
    # ¿Existen comunidades ERAE?
    #
    # C57-D57 -> si/no
    # E57-F57 -> descripción
    # =====================================
    "comunidades_erae": {
        "value_cell": "C57",
        "text_cell": "E57"
    },

    # =====================================
    # ¿La secretaría de educación
    # implementa ERAE?
    #
    # C59-D59 -> si/no
    # E59-F59 -> descripción
    # =====================================
    "secretaria_educacion_erae": {
        "value_cell": "C59",
        "text_cell": "E59"
    },

    # =====================================
    # ¿Existe presupuesto
    # para ERAE?
    #
    # C60-D60 -> si/no
    # E60-F60 -> descripción
    # =====================================
    "presupuesto_secretaria_erae": {
        "value_cell": "C60",
        "text_cell": "E60"
    }
}


# =========================================
# INSTITUCIONES EDUCATIVAS
# =========================================

mapping_capacidades_educativas = {

    # =====================================
    # ¿Profesores capacitados en ERAE?
    #
    # C62-D62 -> si/no
    # =====================================
    "profesores_erae": {
        "value_cell": "C62"
    },

    # =====================================
    # ¿Existe material educativo ERAE?
    #
    # C63-D63 -> si/no
    # =====================================
    "material_educativo_erae": {
        "value_cell": "C63"
    },

    # =====================================
    # ¿Existe proyecto institucional ERAE?
    #
    # C64-D64 -> si/no
    # =====================================
    "proyecto_institucional_erae": {
        "value_cell": "C64"
    },

    # =====================================
    # ¿Existe capacitación ERAE
    # para jóvenes?
    #
    # C65-D65 -> si/no
    # =====================================
    "capacitacion_erae_jovenes": {
        "value_cell": "C65"
    },

    # =====================================
    # ¿Han participado padres y madres
    # en actividades ERAE?
    #
    # C66-D66 -> si/no
    # =====================================
    "padres_erae": {
        "value_cell": "C66"
    }
}