"""
pdf_a_excel.py  -  Pasa las tablas de un PDF (con texto, no escaneado) a un Excel ordenado.

Uso:
    python pdf_a_excel.py entrada.pdf salida.xlsx
    python pdf_a_excel.py facturas.pdf facturas.xlsx --campo "Invoice No" --campo "Date"
    python pdf_a_excel.py lista.pdf lista.xlsx --decimal coma      (para números como 1.234,50)

Qué hace:
  * Hoja "Tablas": junta las tablas de todas las páginas que tengan el mismo encabezado.
    Con --campo agrega, a cada fila, un dato que aparece en el texto de la página
    (por ejemplo el número de factura), para saber de dónde salió cada fila.
  * Hoja "Datos por pagina": una fila por página con los datos del tipo "Clave: valor".
  * Convierte a número lo que parece número, pone formato, filtros y anchos de columna.

Requisitos:  pip install pdfplumber openpyxl
Límite: si el PDF es una foto o un escaneo no tiene texto; ahí hace falta OCR antes.
"""
import argparse, re, sys
import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

KV = re.compile(r"^\s*([A-Za-zÁÉÍÓÚáéíóúñÑ][\w ./%#°ºÁÉÍÓÚáéíóúñÑ-]{1,40}?)\s*:\s*(.+?)\s*$")

def a_numero(txt, decimal):
    if txt is None:
        return None
    s = str(txt).strip()
    limpio = re.sub(r"[^\d.,\-]", "", s)
    if not limpio or not re.search(r"\d", limpio) or re.search(r"[A-Za-z]{2,}", s.replace("USD", "").replace("ARS", "")):
        return s
    if decimal == "coma":
        limpio = limpio.replace(".", "").replace(",", ".")
    else:
        limpio = limpio.replace(",", "")
    try:
        n = float(limpio)
        return int(n) if n.is_integer() and "." not in limpio else n
    except ValueError:
        return s

def leer_pdf(ruta, decimal):
    paginas = []
    with pdfplumber.open(ruta) as pdf:
        for i, pag in enumerate(pdf.pages, start=1):
            texto = pag.extract_text() or ""
            datos = {}
            for linea in texto.splitlines():
                m = KV.match(linea)
                if m and m.group(1) not in datos:
                    datos[m.group(1).strip()] = a_numero(m.group(2), decimal)
            tablas = []
            for t in pag.extract_tables():
                filas = [[(c or "").replace("\n", " ").strip() for c in fila] for fila in t if any(fila)]
                if len(filas) >= 2:
                    tablas.append(filas)
            paginas.append({"pagina": i, "datos": datos, "tablas": tablas, "texto": texto})
    return paginas

def estilo_hoja(ws):
    gris = PatternFill("solid", fgColor="DDE4EE")
    for c in ws[1]:
        c.font = Font(name="Arial", bold=True)
        c.fill = gris
        c.alignment = Alignment(vertical="center")
    for fila in ws.iter_rows(min_row=2):
        for c in fila:
            c.font = Font(name="Arial")
            if isinstance(c.value, float):
                c.number_format = "#,##0.00"
    for col in ws.columns:
        ancho = max(len(str(c.value)) if c.value is not None else 0 for c in col)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(ancho + 2, 8), 50)
    ws.freeze_panes = "A2"
    if ws.max_row > 1:
        ws.auto_filter.ref = ws.dimensions

def main():
    ap = argparse.ArgumentParser(description="Pasa tablas de PDF a Excel")
    ap.add_argument("entrada")
    ap.add_argument("salida")
    ap.add_argument("--campo", action="append", default=[], help="dato de la página a sumar a cada fila (ej. 'Invoice No')")
    ap.add_argument("--decimal", choices=["punto", "coma"], default="punto")
    a = ap.parse_args()

    paginas = leer_pdf(a.entrada, a.decimal)
    wb = Workbook()
    ws = wb.active
    ws.title = "Tablas"
    encabezado, filas = None, []
    for p in paginas:
        for t in p["tablas"]:
            enc = t[0]
            if encabezado is None:
                encabezado = enc
            if enc != encabezado:
                print(f"Aviso: la página {p['pagina']} tiene una tabla con otro encabezado; va igual a la hoja Tablas.")
            for fila in t[1:]:
                extra = [p["datos"].get(c) for c in a.campo]
                filas.append(extra + [p["pagina"]] + [a_numero(c, a.decimal) for c in fila])
    if encabezado is None:
        print("No encontré tablas. Puede ser un PDF escaneado (necesita OCR).")
        encabezado = []
    ws.append(a.campo + ["Pagina"] + encabezado)
    for f in filas:
        ws.append(f)
    estilo_hoja(ws)

    ws2 = wb.create_sheet("Datos por pagina")
    claves = []
    for p in paginas:
        for k in p["datos"]:
            if k not in claves:
                claves.append(k)
    ws2.append(["Pagina"] + claves)
    for p in paginas:
        ws2.append([p["pagina"]] + [p["datos"].get(k) for k in claves])
    estilo_hoja(ws2)

    wb.save(a.salida)
    print(f"Listo: {len(filas)} filas de tablas y {len(paginas)} páginas -> {a.salida}")

if __name__ == "__main__":
    main()
