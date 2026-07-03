from openpyxl import load_workbook

# Cargar el template original
wb = load_workbook("templates/template.xlsx")

# Guardarlo sin modificar absolutamente nada
wb.save("output/prueba.xlsx")

print("Archivo generado correctamente.")