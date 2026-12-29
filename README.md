# pdf-a-excel

Dos herramientas de línea de comandos en Python para trabajos de carga y limpieza de datos:

- **`pdf_a_excel.py`**: pasa las tablas de un PDF (facturas, listados, reportes) a un Excel ordenado.
- **`limpiar_datos.py`**: toma una lista desordenada (CSV o Excel) y la deja prolija: sin filas repetidas ni vacías, con nombres, emails y fechas en un mismo formato, y una hoja con todos los cambios hechos.

Los dos siguen el mismo criterio: **ante la duda, no transformar**. Si un dato no coincide con un
formato que el script reconozca con certeza, lo deja tal cual y lo anota para que lo revise una
persona, en vez de inventar un valor.


## Instalación

Hace falta tener Python 3.9 o más nuevo. Después:

```
pip install -r requirements.txt
```

Son solo dos paquetes, `pdfplumber` y `openpyxl`, y los usan los dos scripts.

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
- las fechas (`23 / 11 / 2026` se normaliza a `23/11/2026`, no a un número),
- **lo que empieza con cero**: `0001`, `0023`, `00700`. Un cero a la izquierda es parte del
  código, no del número. Afecta a números de factura, códigos de artículo, legajos y CUIT
  sin guiones. (`0,0285` sí se convierte: ahí el cero es del número.)
- **lo que empieza con `+`** sin parte decimal, como `+54`: casi siempre es un prefijo
  telefónico o un código, y convertirlo se come el signo.
- **lo que no cierra con el `--decimal` declarado.** Con `--decimal punto`, `12,5` no puede
  ser doce mil quinientos: un grupo de miles tiene que tener tres cifras (`12,500`). Ante esa
  incoherencia el valor queda como texto en vez de convertirse en `125`.

Esto es a propósito. Sin estos criterios, un valor p de `1,0 × 10⁻¹³` se convertía en
`131,01`, `2n − 2` en `22`, el código `0001` en `1` y `12,5` con el `--decimal` equivocado en
`125`. Un número inventado es peor que un dato sin convertir: el que lee el Excel no tiene
cómo darse cuenta.

### Opciones de `limpiar_datos.py`

- `--fecha dia-primero` para fechas como `05/11/2026` (5 de noviembre). Si no se indica, usa mes
  primero y anota cada fecha ambigua en la columna de notas. Las fechas `AAAA-MM-DD` no dependen de
  esta opción: siempre se leen como año-mes-día.
- `--dup-email borrar` para borrar las filas que repiten el email aunque el resto de los datos sea
  distinto. Por defecto sólo se marcan como posible duplicado.
- `--ingles` para que las hojas y notas del resultado salgan en inglés.

### Qué hace `limpiar_datos.py` con cada columna

Según el nombre de la columna:

| Columna | Qué hace | Qué **no** hace |
| --- | --- | --- |
| nombre, apellido, ciudad, provincia, país, plan | Mayúscula inicial, respetando siglas (`S.A.`, `SRL`, `DNI`) y partículas (`de los`) | No "arregla" las siglas |
| email, correo | Pasa a minúsculas y marca los que parecen mal escritos | No los corrige ni los borra |
| teléfono, celular | Limpia la presentación (espacios de más, símbolos raros) y marca los que no tienen entre 8 y 15 dígitos | **No reagrupa los dígitos ni borra prefijos**: de un número suelto no se puede saber el país |
| fecha | Pasa a fecha real de Excel sólo las que reconoce enteras (día, mes y año) | No completa lo que falta: `2026`, `11` o `5 de noviembre` quedan como texto y se marcan |
| cualquier otra | Saca espacios de más | No convierte a número: códigos postales, CUIT y legajos conservan los ceros a la izquierda |

Duplicados: se borra una fila **sólo si es idéntica a otra** (sin mirar mayúsculas, tildes ni
símbolos). Si únicamente se repite el email, la fila se conserva y se anota como posible duplicado,
porque dos personas distintas pueden compartir un email familiar o de trabajo.

Entrada: CSV (detecta solo la codificación —UTF-8, UTF-8 con BOM o latin-1— y el separador —coma,
punto y coma, tabulación o barra—) y Excel `.xlsx` / `.xlsm`. De un Excel se conserva el tipo y el
formato de cada celda, así que un legajo guardado con formato `000` sigue mostrándose `007`.

## Límites

- Funciona con PDF que tienen texto. Si el PDF es un escaneo o una foto, primero hay que pasarlo por OCR.
- Cuando una celda del PDF trae subíndices o el exponente en otro renglón, el texto se junta
  en una sola línea y puede quedar en un orden raro (`x̄ − x̄ B A`). El dato no se pierde,
  pero conviene mirarlo.
- Las líneas que arrancan con una viñeta no se leen como `Clave: valor`.
- `limpiar_datos.py` no lee el formato `.xls` viejo: hay que abrirlo en Excel y guardarlo como `.xlsx`.
- La columna de notas de `limpiar_datos.py` marca lo que quedó sin resolver. Conviene filtrarla y
  revisar esas filas a mano.
- Siempre conviene revisar el resultado contra el original antes de entregarlo.

## Privacidad

El archivo `.gitignore` evita que se suban PDF, Excel o CSV: los archivos de trabajo quedan solo en la computadora.

## Autor

Maximiliano Roca, técnico en informática con experiencia en control de calidad.

## Licencia

[MIT](LICENSE): se puede usar, modificar y compartir libremente, conservando el aviso de autoría.
