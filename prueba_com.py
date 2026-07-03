import shutil
import os

import pythoncom
import win32com.client

# Ruta del template
TEMPLATE = r"templates\template.xlsx"

# Ruta del archivo de prueba
SALIDA = r"output\prueba.xlsx"

# Crear carpeta de salida
os.makedirs("output", exist_ok=True)

# Copiar el template
shutil.copy2(TEMPLATE, SALIDA)

pythoncom.CoInitialize()

excel = win32com.client.DispatchEx("Excel.Application")
excel.Visible = False
excel.DisplayAlerts = False

workbook = None

try:

    workbook = excel.Workbooks.Open(
        os.path.abspath(SALIDA)
    )

    ws = workbook.Worksheets(1)

    # ============================
    # ESCRIBIR SOLO UNA CELDA
    # ============================

    ws.Range("B6").Value = "Antioquia"

    workbook.Save()

finally:

    if workbook is not None:
        workbook.Close(SaveChanges=False)

    excel.Quit()
    pythoncom.CoUninitialize()

print("Prueba finalizada.")