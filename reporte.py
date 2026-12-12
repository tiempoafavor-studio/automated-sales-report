import pandas as pd
from formato import dar_formato
from pathlib import Path

CARPETA = Path(__file__).parent

# --- 1. Leer los datos ---
productos = pd.read_excel(CARPETA / "productos.xlsx")
ventas = pd.read_excel(CARPETA / "ventas.xlsx")
ventas["fecha"] = pd.to_datetime(ventas["fecha"])

# --- 2. Unir ventas con productos para tener precio y costo en cada venta ---
datos = ventas.merge(productos, on="sku", how="left")
datos["ingreso"] = datos["cantidad"] * datos["precio"]
datos["utilidad"] = datos["cantidad"] * (datos["precio"] - datos["costo"])

# --- 3. Resumen ---
ultimo_dia = datos["fecha"].max()
del_dia = datos[datos["fecha"] == ultimo_dia]
dias_con_datos = datos["fecha"].nunique()

resumen = pd.DataFrame(
    {
        "indicador": [
            "Fecha del reporte",
            "Ingreso del día",
            "Utilidad del día",
            "Unidades vendidas del día",
            "Ingreso de los últimos 30 días",
            "Utilidad de los últimos 30 días",
            "Ingreso diario promedio",
        ],
        "valor": [
            ultimo_dia.strftime("%d/%m/%Y"),
            del_dia["ingreso"].sum(),
            del_dia["utilidad"].sum(),
            del_dia["cantidad"].sum(),
            datos["ingreso"].sum(),
            datos["utilidad"].sum(),
            round(datos["ingreso"].sum() / dias_con_datos, 2),
        ],
    }
)

# --- 4. Top productos ---
top_productos = (
    datos.groupby(["sku", "nombre"], as_index=False)
    .agg(
        unidades=("cantidad", "sum"),
        ingreso=("ingreso", "sum"),
        utilidad=("utilidad", "sum"),
    )
    .sort_values("ingreso", ascending=False)
)

# --- 5. Ventas por canal ---
por_canal = (
    datos.groupby("canal", as_index=False)
    .agg(pedidos=("sku", "count"), ingreso=("ingreso", "sum"))
    .sort_values("ingreso", ascending=False)
)

# --- 6. Inventario: días de stock y alertas ---
venta_diaria = datos.groupby("sku")["cantidad"].sum() / dias_con_datos

inventario = productos[["sku", "nombre", "stock_actual", "stock_minimo"]].copy()
inventario["venta_diaria_promedio"] = inventario["sku"].map(venta_diaria).fillna(0).round(2)
inventario["dias_de_inventario"] = (
    inventario["stock_actual"] / inventario["venta_diaria_promedio"].replace(0, pd.NA)
).round(1)

DIAS_MINIMOS = 7
inventario["alerta"] = "OK"
inventario.loc[inventario["dias_de_inventario"] < DIAS_MINIMOS, "alerta"] = "Reabastecer pronto"
inventario.loc[inventario["stock_actual"] <= inventario["stock_minimo"], "alerta"] = "URGENTE: bajo el mínimo"
inventario = inventario.sort_values("dias_de_inventario")

carpeta_reportes = CARPETA / "reportes"
carpeta_reportes.mkdir(exist_ok=True)
ruta_reporte = carpeta_reportes / f"reporte_ventas_{ultimo_dia:%Y-%m-%d}.xlsx"

# --- 7. Guardar el reporte en un Excel con varias hojas ---
with pd.ExcelWriter(ruta_reporte, engine="openpyxl") as writer:
    resumen.to_excel(writer, sheet_name="Resumen", index=False)
    top_productos.to_excel(writer, sheet_name="Top productos", index=False)
    por_canal.to_excel(writer, sheet_name="Por canal", index=False)
    inventario.to_excel(writer, sheet_name="Inventario", index=False)

dar_formato(ruta_reporte)

# --- 8. Mostrar lo importante en la terminal ---
alertas = inventario[inventario["alerta"] != "OK"]
print(f"Reporte generado para el {ultimo_dia.strftime('%d/%m/%Y')}")
print(f"Ingreso del día: ${del_dia['ingreso'].sum():,.2f}")
print(f"Productos con alerta: {len(alertas)}")
for _, fila in alertas.iterrows():
    print(f"  - {fila['nombre']}: {fila['alerta']} ({fila['dias_de_inventario']} días)")