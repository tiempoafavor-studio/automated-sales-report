from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

AZUL = PatternFill("solid", start_color="1F4E78")
ROJO = PatternFill("solid", start_color="F8CBAD")
AMARILLO = PatternFill("solid", start_color="FFE699")
VERDE = PatternFill("solid", start_color="C6EFCE")
FORMATO_PESOS = '"$"#,##0.00'
COLUMNAS_DINERO = {"ingreso", "utilidad"}


def dar_formato(ruta):
    libro = load_workbook(ruta)

    for hoja in libro.worksheets:
        # Encabezados: fondo azul, letra blanca en negritas, centrados
        for celda in hoja[1]:
            celda.fill = AZUL
            celda.font = Font(bold=True, color="FFFFFF")
            celda.alignment = Alignment(horizontal="center")

        # Columnas de dinero con formato de pesos
        encabezados = [celda.value for celda in hoja[1]]
        for numero, nombre in enumerate(encabezados, start=1):
            if nombre in COLUMNAS_DINERO:
                for (celda,) in hoja.iter_rows(min_row=2, min_col=numero, max_col=numero):
                    celda.number_format = FORMATO_PESOS

        # Ancho de columna según el texto más largo
        for columna in hoja.columns:
            largo = max(len(str(celda.value)) if celda.value is not None else 0 for celda in columna)
            hoja.column_dimensions[columna[0].column_letter].width = largo + 4

        # La fila de encabezados queda fija al bajar
        hoja.freeze_panes = "A2"

    # Hoja Resumen: formato de pesos solo en los indicadores de dinero
    for indicador, valor in libro["Resumen"].iter_rows(min_row=2):
        if "Ingreso" in indicador.value or "Utilidad" in indicador.value:
            valor.number_format = FORMATO_PESOS

    # Hoja Inventario: semáforo según la alerta
    inventario = libro["Inventario"]
    columna_alerta = [celda.value for celda in inventario[1]].index("alerta")
    for fila in inventario.iter_rows(min_row=2):
        alerta = fila[columna_alerta].value
        if alerta.startswith("URGENTE"):
            color = ROJO
        elif alerta.startswith("Reabastecer"):
            color = AMARILLO
        else:
            color = VERDE
        for celda in fila:
            celda.fill = color

    libro.save(ruta)