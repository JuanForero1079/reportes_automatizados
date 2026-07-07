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

    # ============================
    # ESCRIBIR SOLO UNA CELDA
    # ============================

    ws.Range("B6").Value = "Antioquia"

    print("----- ANTES DE SAVE -----")
    print("Shapes:", ws.Shapes.Count)
    print("Validation:", ws.Range("B6").Validation.Type)

    workbook.Save()

    print("----- DESPUÉS DE SAVE -----")
    print("Shapes:", ws.Shapes.Count)
    print("Validation:", ws.Range("B6").Validation.Type)          

    print("Saved:", workbook.Saved)
    print("CompatibilityMode:", workbook.CompatibilityMode)

finally:

    if workbook is not None:
        workbook.Close(SaveChanges=False)

    excel.Quit()
    pythoncom.CoUninitialize()

print(os.path.abspath(TEMPLATE))
print("Prueba finalizada.")
print(workbook.FullName)