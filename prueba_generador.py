from services.excel_writer import generar_excel

data = {
    "id_record": "1",
    "fecha_diligencia": "2026-07-06",
    "contacto": "Prueba"
}

archivo = generar_excel(data)

print(f"Archivo generado: {archivo}")