"""Genera datos de ventas FICTICIOS (2025-2026) para el dashboard.

Salida:
  data/ventas.csv   -> datos crudos
  data/ventas.js    -> los mismos datos para la página web (index.html)
Uso: python3 scripts/generar_datos.py
"""
import csv, json, random, datetime, pathlib

random.seed(2213)
RAIZ = pathlib.Path(__file__).resolve().parent.parent

REGIONES = {"Norte": 1.15, "Centro": 1.35, "Occidente": 0.95, "Sur": 0.70}
VENDEDORES = {
    "Norte": ["Laura Méndez", "Jorge Ríos"],
    "Centro": ["Ana Torres", "Luis Herrera"],
    "Occidente": ["Sofía Castro", "Diego Navarro"],
    "Sur": ["Carmen Ruiz", "Pablo Ortega"],
}
PRODUCTOS = {
    "Electrónica": [("Audífonos inalámbricos", 899), ("Smartwatch", 2499), ("Bocina Bluetooth", 1299)],
    "Hogar": [("Cafetera", 1599), ("Juego de sartenes", 1199), ("Lámpara LED", 449)],
    "Ropa": [("Chamarra", 1099), ("Tenis urbanos", 1399), ("Playera básica", 249)],
    "Deportes": [("Tapete de yoga", 399), ("Mancuernas 5 kg", 699), ("Bicicleta estática", 5999)],
}
PESO_CATEGORIA = {"Electrónica": 1.2, "Hogar": 1.0, "Ropa": 1.1, "Deportes": 0.8}
# Estacionalidad por mes (ene..dic): repunte en mayo, julio y fin de año
ESTACION = [0.85, 0.80, 0.95, 0.95, 1.10, 0.95, 1.05, 1.00, 0.95, 1.00, 1.30, 1.55]
CRECIMIENTO = {2025: 1.0, 2026: 1.12}

filas = []
pedido = 10000
for anio in (2025, 2026):
    for mes in range(1, 13):
        n_pedidos = int(95 * ESTACION[mes - 1] * CRECIMIENTO[anio] * random.uniform(0.92, 1.08))
        dias = (datetime.date(anio + (mes == 12), mes % 12 + 1, 1) - datetime.date(anio, mes, 1)).days
        for _ in range(n_pedidos):
            region = random.choices(list(REGIONES), weights=REGIONES.values())[0]
            categoria = random.choices(list(PRODUCTOS), weights=PESO_CATEGORIA.values())[0]
            producto, precio = random.choice(PRODUCTOS[categoria])
            unidades = random.choices([1, 2, 3, 4, 5], weights=[50, 25, 12, 8, 5])[0]
            descuento = random.choice([0, 0, 0, 0.05, 0.10])
            pedido += 1
            filas.append({
                "Pedido": pedido,
                "Fecha": datetime.date(anio, mes, random.randint(1, dias)).isoformat(),
                "Región": region,
                "Vendedor": random.choice(VENDEDORES[region]),
                "Categoría": categoria,
                "Producto": producto,
                "Unidades": unidades,
                "Precio": precio,
                "Descuento": descuento,
                "Total": round(unidades * precio * (1 - descuento), 2),
            })

filas.sort(key=lambda f: (f["Fecha"], f["Pedido"]))
(RAIZ / "data").mkdir(exist_ok=True)
with open(RAIZ / "data" / "ventas.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.DictWriter(f, fieldnames=list(filas[0]))
    w.writeheader()
    w.writerows(filas)

cols = list(filas[0])
with open(RAIZ / "data" / "ventas.js", "w", encoding="utf-8") as f:
    f.write("// Datos FICTICIOS generados por scripts/generar_datos.py\n")
    f.write("window.VENTAS = " + json.dumps({"columnas": cols, "filas": [[r[c] for c in cols] for r in filas]},
                                            ensure_ascii=False, separators=(",", ":")) + ";\n")
print(f"{len(filas)} filas generadas")
