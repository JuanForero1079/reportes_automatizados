import threading
import customtkinter as ctk
import os


# =========================================
# IMPORTACIONES BACKEND
# =========================================

from datetime import datetime
from tkinter import filedialog

from services.extractor import (
    obtener_registros_desde_excel
)

from services.excel_writer import (
    generar_excel
)

from config.config import (
    RUTA_EXCEL,
    RUTA_OUTPUT
)


# =========================================
# CONFIGURACIÓN GENERAL
# =========================================

ctk.set_appearance_mode("dark")

ctk.set_default_color_theme("blue")


# =========================================
# REGISTROS FILTRADOS
# =========================================

registros_filtrados_global = []



# =========================================
# LOG VISUAL
# =========================================

def agregar_log(mensaje):

    textbox_logs.insert(
        "end",
        f"{mensaje}\n"
    )

    textbox_logs.see("end")

    app.update_idletasks()




# =========================================
# GENERACIÓN MASIVA
# =========================================

def generar_reportes_masivos():

    try:

        agregar_log(
            "[INFO] Leyendo registros..."
        )

        registros = obtener_registros_desde_excel(
            RUTA_EXCEL
        )

        total = len(registros)

        agregar_log(
            f"[INFO] Registros encontrados: {total}"
        )

        progressbar.set(0)

        for indice, registro in enumerate(
            registros,
            start=1
        ):

            agregar_log(
                f"[INFO] Generando reporte "
                f"{indice}/{total}"
            )

            generar_excel(registro)

            progreso = indice / total

            progressbar.set(progreso)

            app.update_idletasks()

        agregar_log(
            "[SUCCESS] Proceso finalizado"
        )

    except Exception as error:

        agregar_log(
            f"[ERROR] Falló la generación masiva: "
            f"{error}"
        )

# =========================================
# THREAD GENERACIÓN MASIVA
# =========================================

def iniciar_generacion_masiva():

    hilo = threading.Thread(
        target=generar_reportes_masivos
    )

    hilo.start()

# =========================================
# BUSCAR REGISTROS
# =========================================



def buscar_registros():

    global registros_filtrados_global

    municipio = input_municipio.get().strip().lower()

    if not municipio:

        agregar_log(
            "[ERROR] Debe ingresar un municipio"
        )

        return

    agregar_log(
        f"[INFO] Buscando municipio: {municipio}"
    )

    registros = obtener_registros_desde_excel(
        RUTA_EXCEL
    )

    registros_filtrados = []

    for registro in registros:

        municipio_registro = str(
            registro.get(
                "municipio_name",
                ""
            )
        ).strip().lower()

        if municipio in municipio_registro:

            registros_filtrados.append(registro)

    if not registros_filtrados:

        agregar_log(
            "[ERROR] No se encontraron registros"
        )

        return

    registros_filtrados_global = registros_filtrados

    opciones = []

    for registro in registros_filtrados:

        identificador = str(
            registro.get(
                "id_record",
                "sin_id"
            )
        )

        opciones.append(identificador)

    combobox_registros.configure(
        values=opciones
    )
    

    combobox_registros.configure(
        state="normal"
    )

    
    
   # combobox_registros.pack(pady=10)



    combobox_registros.set(
        opciones[0]
    )

    agregar_log(
        f"[INFO] Coincidencias encontradas: "
        f"{len(opciones)}"
    )


# =========================================
# ACTUALIZAR DATOS
# =========================================

def actualizar_datos():

    try:

        registros = obtener_registros_desde_excel(
            RUTA_EXCEL
        )

        total = len(registros)

        agregar_log(
            f"[SUCCESS] Datos actualizados correctamente. "
            f"Registros disponibles: {total}"
        )

    except Exception as error:

        agregar_log(
            f"[ERROR] Error actualizando datos: "
            f"{error}"
        )

# =========================================
# GENERAR REGISTRO SELECCIONADO
# =========================================

def generar_reporte_individual():

    try:

        seleccion = combobox_registros.get()

        if not seleccion:

            agregar_log(
                "[ERROR] No hay registro seleccionado"
            )

            return

        registro_seleccionado = None

        for registro in registros_filtrados_global:

            identificador = str(
                registro.get(
                    "id_record",
                    ""
                )
            )

            if identificador == seleccion:

                registro_seleccionado = registro

                break

        if not registro_seleccionado:

            agregar_log(
                "[ERROR] Registro no encontrado"
            )

            return

        agregar_log(
            f"[INFO] Generando reporte: "
            f"{seleccion}"
        )

        # =========================================
        # Nombre Sugerido
        # =========================================

        id_record = str(
            registro_seleccionado.get(
                "id_record",
                "sin_id"
            )
        )

        fecha_diligencia = str(
            registro_seleccionado.get(
                "fecha_diligencia",
                "sin_fecha"
            )
        )

        contacto = str(
            registro_seleccionado.get(
                "contacto",
                "sin_contacto"
            )
        )

        timestamp = datetime.now().strftime(
            "%Y%m%d_%H%M%S"
        )

        nombre_sugerido = (
            f"reporte_"
            f"{id_record}_"
            f"{fecha_diligencia}_"
            f"{contacto}_"
            f"{timestamp}.xlsx"
        )
        
        # =========================================
        # Guardar como...
        # =========================================

        filename = filedialog.asksaveasfilename(
            title="Guardar reporte Excel",
            initialdir=RUTA_OUTPUT,
            initialfile=nombre_sugerido,
            defaultextension=".xlsx",
            filetypes=[
                ("Archivos Excel", "*.xlsx")
            ]
        )

        if not filename:

            agregar_log(
                "[INFO] Generación canccelada por el usuario."
            )

            return
        ruta = generar_excel(
            registro_seleccionado,
            filename
        )


        # El usuario canceló el cuadro "Guardar como..."
        if ruta is None:
            
            agregar_log(
                "[INFO] Generación cancelada por el usuario."
            )

            return
        agregar_log(
        
            f"[SUCCESS] Reporte generado correctamente:\n{ruta}"
        )

    except Exception as error:

        agregar_log(
            f"[ERROR] Error generando reporte: "
            f"{error}"
        )

# =========================================
# THREAD BÚSQUEDA
# =========================================

def iniciar_busqueda():

    hilo = threading.Thread(
        target=buscar_registros
    )

    hilo.start()


# =========================================
# VENTANA PRINCIPAL
# =========================================

app = ctk.CTk()

app.title(
    "Sistema de Automatización de Reportes"
)

app.geometry("700x500")


# =========================================
# TÍTULO
# =========================================

titulo = ctk.CTkLabel(
    app,
    text="Sistema de Automatización de Reportes",
    font=("Arial", 24, "bold")
)

titulo.pack(pady=30)


# =========================================
# INPUT MUNICIPIO
# =========================================

input_municipio = ctk.CTkEntry(
    app,
    width=300,
    placeholder_text="Ingrese municipio"
)

input_municipio.pack(pady=10)


# =========================================
# BOTÓN BUSCAR
# =========================================

btn_buscar = ctk.CTkButton(
    app,
    text="Buscar Registros",
    width=250,
    height=40,
    command=iniciar_busqueda
)

btn_buscar.pack(pady=10)

# =========================================
# BOTÓN ACTUALIZAR DATOS
# =========================================

btn_actualizar = ctk.CTkButton(
    app,
    text="Actualizar Datos",
    width=250,
    height=40,
    command=actualizar_datos
)

btn_actualizar.pack(pady=10)


# =========================================
# COMBOBOX REGISTROS
# =========================================

combobox_registros = ctk.CTkComboBox(
    app,
    width=500,
    values=["Sin resultados"]
)

combobox_registros.pack(pady=10)

combobox_registros.set(
    "Buscar registros primero"
)

combobox_registros.configure(
    state="disabled"
)

# =========================================
# BOTÓN GENERACIÓN INDIVIDUAL
# =========================================


btn_individual = ctk.CTkButton(
    app,
    text="Generación Individual",
    width=250,
    height=40,
    command=generar_reporte_individual
)

btn_individual.pack(pady=20)


# =========================================
# BOTÓN GENERACIÓN MASIVA
# =========================================

btn_masiva = ctk.CTkButton(
    app,
    text="Generación Masiva",
    width=250,
    height=40,
    command=iniciar_generacion_masiva
)

btn_masiva.pack(pady=20)


# =========================================
# BARRA DE PROGRESO
# =========================================

progressbar = ctk.CTkProgressBar(
    app,
    width=400
)

progressbar.pack(pady=40)

progressbar.set(0)


# =========================================
# LOGS VISUALES
# =========================================

textbox_logs = ctk.CTkTextbox(
    app,
    width=600,
    height=150
)

textbox_logs.pack(pady=20)



# =========================================
# EJECUTAR APP
# =========================================

app.mainloop()