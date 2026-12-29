# Dashboard de Ventas Web — VGM (Alternativa ligera a Power BI)

Dashboard web estático y rápido que replica (y mejora) el libro `Reporte de Venta VGM.xlsx`, con actualización automática cada vez que subes un archivo mensual `.csv` o `.xlsx` a GitHub.

## ¿Qué viene ya cargado?
- **`data/dashboard_data.json`** ya incluye los datos reconciliados de `historial de ventas 30.11.26.csv` / `BBDD.xlsx`:
  - **82.520 filas** (21-02-2018 al 30-11-2026)
  - **Total neto histórico:** `$7.154.790.419` CLP
  - Corrige automáticamente el error de orden de `SEP` antes de `AGO` de la hoja `Detalle x Vendedor` y el doble signo negativo de las Notas de Crédito (`Total Detalle` siempre manda).

## Puesta en marcha en GitHub (5 minutos)

1. Crea un repositorio nuevo en GitHub (público o privado según tu plan), por ejemplo: `dashboard-ventas-vgm`.
2. Sube todo el contenido de esta carpeta (incluyendo la carpeta oculta `.github/workflows/actualizar_dashboard.yml`) a la rama `main`.
3. En GitHub, ve a **Settings → Pages → Build and deployment → Source** y selecciona **GitHub Actions**.
4. En **Settings → Actions → General → Workflow permissions**, marca **Read and write permissions** y guarda.
5. **Paso clave antes de subir el primer cierre mensual:** coloca tu archivo histórico (`historial de ventas 30.11.26.csv` o `BBDD.xlsx`) dentro de la carpeta `datos_base/`. Así, cuando subas diciembre 2026, el script combina todo el histórico + los archivos mensuales sin perder meses anteriores.
   *(Si tu repositorio ya superara límites o prefieres subir siempre el acumulado completo del ERP, también puedes dejar solo ese archivo actualizado en `datos_base/` y reemplazarlo cada mes).*

## Rutina mensual (30 segundos)

1. Entra a la carpeta `datos_mensuales/` en GitHub.
2. Haz clic en **Add file → Upload files** y arrastra el archivo del mes (ejemplo: `ventas_2026_12.csv` o `.xlsx`).
3. Haz clic en **Commit changes**.
4. En ~1 minuto, GitHub Actions ejecuta `scripts/procesar_ventas.py`, actualiza `data/dashboard_data.json` y republica la web.

## Reglas del ETL (`scripts/procesar_ventas.py`)

- Detecta automáticamente codificación (`UTF-8`, `UTF-8-BOM`, `CP1252`, `Latin-1`) y separador (`;` o `,`).
- En archivos Excel lee la hoja `BBDD VENTA` (o la primera hoja disponible).
- Respeta siempre la columna `Total Detalle` para no invertir el signo en las Notas de Crédito (que traen `Cantidad` y `Precio Unitario` negativos).
- Deduplica por llave compuesta **`(Nombre Doc, Número del Documento, Línea)`** — conservando el archivo más reciente si re-subes un mes corregido.

## Columnas esperadas del ERP

`AÑO`, `MES`, `Código del Cliente`, `Nombre del Cliente`, `Nombre Doc`, `Número del Documento`, `Fecha`, `Nombre del Vendedor`, `Cond. Pago`, `Línea`, `Cod. Producto`, `Desc. Producto`, `Cantidad`, `Precio Unitario`, `Descuento`, `Total Detalle`.
