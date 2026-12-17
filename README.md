# Dashboard de ingresos del colegio

Página web que muestra los ingresos del colegio a partir del Excel **"Registro de Ventas"** exportado de SieWeb Tesorería.

- El archivo se procesa **solo en tu navegador**: ningún dato se envía a ningún lado.
- Funciona sin servidor; se publica gratis con GitHub Pages.

## Archivos

| Archivo | Para qué sirve |
|---|---|
| `index.html` | La página del dashboard. |
| `config.js` | Las reglas que puedes cambiar: nombres de canales, qué fecha define el mes, títulos de columnas, colores. |
| `ejemplo/registro-ventas-ejemplo.xlsx` | Excel de ejemplo con datos ficticios ("Colegio San Martín de Prueba"). |
| `ejemplo/generar_ejemplo.py` | Programa que creó el Excel de ejemplo (solo por si hay que regenerarlo). |

## Cómo se usa

1. Abre la página publicada en GitHub Pages.
2. Pulsa **"Cargar archivo"** y elige el Excel exportado de SieWeb, o **"Ver con datos de ejemplo"**.

## Reglas principales (en `config.js`)

- Mes del ingreso = FECHA PAGO; si está vacía, FECHA EMISIÓN.
- Categoría = el concepto sin mes ni año (si hay varios conceptos, el primero).
- Canal vacío = "Sin canal".
- Las notas de crédito (tipo 07) restan.
- Cobro promedio = total de boletas y facturas ÷ cantidad de boletas y facturas (sin notas de crédito).
