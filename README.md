# pdf-a-excel

Dos herramientas de línea de comandos en Python para trabajos de carga y limpieza de datos:

- **`pdf_a_excel.py`**: pasa las tablas de un PDF (facturas, listados, reportes) a un Excel ordenado, juntando todas las páginas en una sola hoja.
- **`limpiar_datos.py`**: toma una lista desordenada (CSV o Excel) y la deja prolija: sin duplicados ni filas vacías, con nombres, emails, teléfonos y fechas en un mismo formato, y una hoja con todos los cambios hechos.


## Instalación

```
pip install -r requirements.txt
```

## Uso

```
python pdf_a_excel.py facturas.pdf facturas.xlsx --campo "Invoice No" --campo "Date"
python limpiar_datos.py lista.csv lista_limpia.xlsx
```

Opciones de `pdf_a_excel.py`:

- `--campo "Nombre"` agrega a cada fila un dato del tipo `Nombre: valor` que aparece en la página (por ejemplo el número de factura).
- `--decimal coma` para números como `1.234,50`.

Opciones de `limpiar_datos.py`:

- `--fecha dia-primero` para fechas como `05/11/2026` (5 de noviembre).
- `--ingles` para que las hojas y notas del resultado salgan en inglés.

## Límites

- Funciona con PDF que tienen texto. Si el PDF es un escaneo o una foto, primero hay que pasarlo por OCR.
- Siempre conviene revisar el resultado contra el original antes de entregarlo.

## Privacidad

El archivo `.gitignore` evita que se suban PDF, Excel o CSV: los archivos de trabajo quedan solo en la computadora.

## Autor

Maximiliano Roca, técnico en informática con experiencia en control de calidad.

## Licencia

[MIT](LICENSE): se puede usar, modificar y compartir libremente, conservando el aviso de autoría.
