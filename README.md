# Plantilla HTML5 – Informe y Acta de Evaluación de TFG

Conversión funcional basada en las 2 páginas del PDF original de la EPSI / Universidad de La Laguna.

## Funciones

- Formulario HTML5 en dos páginas A4.
- Cálculo automático de subtotales y totales del Director y del Tribunal.
- Cálculo inicial de la nota del acta como 20% Director + 80% Tribunal (el campo queda editable).
- Botón **Guardar entrada**: almacena el registro en SQLite y regenera `registros_tfg.xlsx`.
- Botón **Descargar Excel**: descarga el histórico completo.
- Botón **Imprimir / Guardar PDF**: abre el diálogo de impresión del navegador; seleccione “Guardar como PDF”.
- Diseño de impresión A4 sin barras de navegación.

## Requisitos

- Python 3.10 o superior recomendado.
- Paquete `xlsxwriter`.

Instalación si fuera necesario:

```bash
pip install xlsxwriter
```

## Ejecución

Desde esta carpeta:

```bash
python server.py
```

Abra después:

```text
http://127.0.0.1:8000
```

## Archivos de datos

- `registros_tfg.sqlite3`: base de datos de respaldo.
- `registros_tfg.xlsx`: Excel regenerado con todas las entradas.

No borre `registros_tfg.sqlite3` si desea conservar el histórico.

## Nota sobre PDF

La creación del PDF se realiza mediante el motor de impresión del navegador, usando CSS de impresión A4. Chrome/Edge/Firefox permiten seleccionar **Guardar como PDF**.
