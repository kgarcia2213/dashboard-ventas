# Dashboard de Ventas

Proyecto de portafolio: un dashboard de ventas en **dos versiones**, con datos ficticios.

| Versión | Archivo | Qué muestra |
|---|---|---|
| Web (interactiva) | `index.html` | KPIs con variación vs año anterior, ventas por mes, categoría, región, ranking de vendedores, top 5 productos, filtros, tema claro/oscuro, vista de tabla y descarga de CSV |
| Excel | `dashboard_ventas.xlsx` | Listas desplegables (Año, Región, Categoría) que recalculan KPIs y gráficas con `SUMIFS` / `COUNTIFS` |

> Todos los datos son **ficticios**, generados con `scripts/generar_datos.py`.

## Ver la versión web
Abre `index.html` en el navegador (no necesita servidor ni librerías).

## Publicar en GitHub Pages
1. Sube esta carpeta a un repositorio (por ejemplo `dashboard-ventas`).
2. En GitHub: **Settings → Pages → Build and deployment → Deploy from a branch**, rama `main`, carpeta `/ (root)`.
3. En 1–2 minutos queda en `https://TU-USUARIO.github.io/dashboard-ventas/`.

## Regenerar datos y Excel
```bash
python3 scripts/generar_datos.py   # crea data/ventas.csv y data/ventas.js
pip install openpyxl
python3 scripts/generar_excel.py   # crea dashboard_ventas.xlsx
```

## Estructura
```
index.html               Dashboard web (HTML + CSS + JavaScript puro)
dashboard_ventas.xlsx    Dashboard en Excel
data/ventas.csv          Datos crudos
data/ventas.js           Datos para la página web
scripts/                 Generadores de datos y del Excel
```
