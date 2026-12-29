# pdf-a-excel

Dos herramientas de línea de comandos en Python para trabajos de carga y limpieza de datos:

- **`pdf_a_excel.py`**: pasa las tablas de un PDF (facturas, listados, reportes) a un Excel ordenado.
- **`limpiar_datos.py`**: toma una lista desordenada (CSV o Excel) y la deja prolija: sin duplicados ni filas vacías, con nombres, emails, teléfonos y fechas en un mismo formato, y una hoja con todos los cambios hechos.


## Instalación

Hace falta tener Python 3.9 o más nuevo. Después:

```
pip install -r requirements.txt
```

Si solo vas a usar `pdf_a_excel.py`, alcanza con:

```
pip install pdfplumber openpyxl
```

(`pandas` y `python-dateutil` son únicamente para `limpiar_datos.py`.)

## Uso

```
python pdf_a_excel.py facturas.pdf facturas.xlsx --campo "Invoice No" --campo "Date"
python limpiar_datos.py lista.csv lista_limpia.xlsx
```

Opciones de `pdf_a_excel.py`:

- `--campo "Nombre"` agrega a cada fila un dato del tipo `Nombre: valor` que aparece en la
  **misma página** que la tabla (por ejemplo el número de factura). Si el campo está en otra
  página, la columna queda vacía.
- `--decimal coma` para números como `1.234,50`.

### Qué sale en el Excel

- Una hoja por cada encabezado de tabla distinto: `Tablas`, `Tablas 2`, `Tablas 3`...
  Las páginas que repiten el mismo encabezado se juntan en una sola hoja, así cada columna
  queda siempre debajo del nombre que le corresponde. Al final del proceso se avisa qué
  páginas fueron a cada hoja.
- Una hoja `Datos por pagina` con una fila por página y los datos del tipo `Clave: valor`.
- Cada hoja viene con encabezado resaltado, panel congelado, filtros y anchos de columna.

### Qué se convierte a número y qué no

Solo se convierte lo que es un número de verdad: entero o decimal, con un signo, un símbolo
de moneda o una unidad corta como mucho (`0,0285 s`, `USD 1.234,50`, `45 %`).

Queda como texto, tal cual está en el PDF:

- las fórmulas y expresiones (`2n − 2`, `s = √[(s² + s²) / 2]`),
- la notación científica (`1,0 × 10⁻¹³`),
- las fechas (`23 / 11 / 2026` se normaliza a `23/11/2026`, no a un número).

Esto es a propósito: antes de este criterio, un valor p de `1,0 × 10⁻¹³` se convertía en
`131,01` y `2n − 2` en `22`, que es peor que no convertir nada.

## Límites

- Funciona con PDF que tienen texto. Si el PDF es un escaneo o una foto, primero hay que pasarlo por OCR.
- Cuando una celda del PDF trae subíndices o el exponente en otro renglón, el texto se junta
  en una sola línea y puede quedar en un orden raro (`x̄ − x̄ B A`). El dato no se pierde,
  pero conviene mirarlo.
- Las líneas que arrancan con una viñeta no se leen como `Clave: valor`.
- Siempre conviene revisar el resultado contra el original antes de entregarlo.

## Privacidad

El archivo `.gitignore` evita que se suban PDF, Excel o CSV: los archivos de trabajo quedan solo en la computadora.

## Autor

Maximiliano Roca, técnico en informática con experiencia en control de calidad.

## Licencia

[MIT](LICENSE): se puede usar, modificar y compartir libremente, conservando el aviso de autoría.
