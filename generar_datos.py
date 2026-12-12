import random
from datetime import date, timedelta

import pandas as pd

# Semilla fija: siempre se generan los mismos datos, así el reporte es reproducible
random.seed(42)

# --- Catálogo de productos ---
productos = [
    # sku, nombre, categoría, costo, precio, stock actual, stock mínimo
    ("AUD-001", "Audífonos Bluetooth", "Audio", 180, 399, 25, 10),
    ("AUD-002", "Bocina portátil", "Audio", 350, 749, 8, 5),
    ("CAB-001", "Cable USB-C 1 m", "Cables", 25, 89, 120, 30),
    ("CAB-002", "Cable HDMI 2 m", "Cables", 45, 149, 40, 15),
    ("CAR-001", "Cargador rápido 20 W", "Cargadores", 90, 249, 6, 20),
    ("CAR-002", "Power bank 10000 mAh", "Cargadores", 220, 499, 15, 10),
    ("ACC-001", "Soporte para celular", "Accesorios", 40, 129, 60, 20),
    ("ACC-002", "Mouse inalámbrico", "Accesorios", 110, 279, 3, 8),
    ("ACC-003", "Teclado inalámbrico", "Accesorios", 260, 599, 12, 5),
    ("JUE-001", "Control para consola", "Videojuegos", 450, 999, 9, 4),
]

df_productos = pd.DataFrame(
    productos,
    columns=["sku", "nombre", "categoria", "costo", "precio", "stock_actual", "stock_minimo"],
)

# --- Ventas de los últimos 30 días ---
canales = ["Tienda en línea", "Marketplace", "WhatsApp"]
hoy = date(2026, 12, 9)
ventas = []

for dias_atras in range(30, 0, -1):
    fecha = hoy - timedelta(days=dias_atras)
    # Entre 5 y 15 ventas por día
    for _ in range(random.randint(5, 15)):
        producto = random.choice(productos)
        ventas.append(
            {
                "fecha": fecha,
                "sku": producto[0],
                "cantidad": random.randint(1, 3),
                "canal": random.choice(canales),
            }
        )

df_ventas = pd.DataFrame(ventas)

# --- Guardar en Excel ---
df_productos.to_excel("productos.xlsx", index=False)
df_ventas.to_excel("ventas.xlsx", index=False)

print(f"Productos generados: {len(df_productos)}")
print(f"Ventas generadas: {len(df_ventas)}")