"""
pdf_a_excel.py  -  Pasa las tablas de un PDF (con texto, no escaneado) a un Excel ordenado.

Uso:
    python pdf_a_excel.py entrada.pdf salida.xlsx
    python pdf_a_excel.py facturas.pdf facturas.xlsx --campo "Invoice No" --campo "Date"
    python pdf_a_excel.py lista.pdf lista.xlsx --decimal coma      (para números como 1.234,50)

Qué hace:
  * Una hoja por cada encabezado de tabla distinto: "Tablas", "Tablas 2", "Tablas 3"...
    Las páginas que repiten el mismo encabezado se juntan en una sola hoja, así cada
    columna queda debajo del nombre que le corresponde.
    Con --campo agrega, a cada fila, un dato que aparece en el texto de la página
    (por ejemplo el número de factura), para saber de dónde salió cada fila.
  * Hoja "Datos por pagina": una fila por página con los datos del tipo "Clave: valor".
  * Convierte a número solo lo que es un número de verdad. Las fórmulas, la notación
    científica y las fechas quedan como texto, igual que en el PDF.

Requisitos:  Python 3.9 o más nuevo, y  pip install pdfplumber openpyxl
Límite: si el PDF es una foto o un escaneo no tiene texto; ahí hace falta OCR antes.
"""
import argparse, os, re, sys
import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

MAY = "A-ZÁÉÍÓÚÜÑ"
MIN = "a-záéíóúüñ"

# "Clave: valor". La clave arranca en mayúscula y tiene al menos 3 letras, para no
# confundir una hipótesis ("H : μ ≤ μ") o el medio de una oración con un campo real.
KV = re.compile(rf"^\s*([{MAY}][\w ./%#°º{MAY}{MIN}-]{{2,40}}?)\s*:\s*(.+?)\s*$")
PIE = re.compile(r"P[áa]gina\s*\d+\s*$")          # pie de página
LARGO_MAX_VALOR = 120                              # más que esto ya es un párrafo

# Fechas: quedan como texto para que 23 / 11 / 2026 no termine siendo 23112026.
FECHA = re.compile(r"^\s*\d{1,4}\s*[/.-]\s*\d{1,2}\s*[/.-]\s*\d{1,4}\s*$")

# Solo se convierte a número lo que es un número entero o decimal, con un signo,
# un símbolo de moneda o una unidad corta como mucho. Todo lo demás queda como texto:
# así una fórmula como "2n − 2" o un valor p como "1,0 × 10⁻¹³" no se transforma
# en un número inventado.
UNIDADES = r"%|s|ms|min|hs?|kg|g|mg|t|km|m|cm|mm|u|un|USD|ARS|pts?"
NUMERO = re.compile(rf"""^
    (?P<signo>[+\-−])?\s*
    (?:[$€£]|USD|ARS|U\$S)?\s*
    (?P<num>\d[\d.,]*\d|\d)
    \s*(?:{UNIDADES})?
    \s*$""", re.X)

# pdfplumber a veces pone el exponente en una línea aparte: "−13\n1,0 × 10".
# Se rearma como "1,0 × 10^-13" para que se entienda al leerlo.
EXP_SUELTO = re.compile(r"^\s*([−\-]?\d{1,3})\s*\n\s*(.*?10)\s*$", re.S)


def texto_celda(celda):
    """Deja el contenido de una celda en una sola línea, legible."""
    s = "" if celda is None else str(celda)
    m = EXP_SUELTO.match(s)
    if m:
        s = f"{m.group(2)} ^ {m.group(1).replace('−', '-')}"
    return re.sub(r"\s*\n\s*", " ", s).strip()


def _normalizar(crudo, decimal):
    """Pasa el número a la forma que entiende float(), o devuelve None si la
    puntuación no cierra con el --decimal declarado.

    Sirve para no inventar números cuando el --decimal está equivocado: con
    --decimal punto, "12,5" no puede ser doce mil quinientos, porque un grupo
    de miles tiene que tener tres cifras ("12,500"). Ante esa incoherencia es
    mejor dejar el texto como está que multiplicar por diez en silencio.
    """
    miles, dec = (".", ",") if decimal == "coma" else (",", ".")
    if crudo.count(dec) > 1:
        return None
    entero, _, decimales = crudo.partition(dec)
    if miles in decimales:                 # p. ej. "1,234.50" leído como coma
        return None
    grupos = entero.split(miles)
    if len(grupos) > 1:                    # dice tener separador de miles
        if not grupos[0] or len(grupos[0]) > 3:
            return None
        if any(len(g) != 3 for g in grupos[1:]):
            return None
    entero = "".join(grupos)
    if not entero.isdigit() or (decimales and not decimales.isdigit()):
        return None
    return entero + ("." + decimales if decimales else "")


def a_numero(txt, decimal):
    if txt is None:
        return None
    s = texto_celda(txt)
    if not s:
        return s
    if FECHA.match(s):
        return re.sub(r"\s*([/.-])\s*", r"\1", s)      # 23 / 11 / 2026 -> 23/11/2026
    m = NUMERO.match(s)
    if not m:
        return s
    crudo, signo = m.group("num"), m.group("signo")
    dec = "," if decimal == "coma" else "."
    # Un "+" adelante sin parte decimal es casi siempre un prefijo telefónico o
    # un código (+54): convertirlo a número se come el signo.
    if signo == "+" and dec not in crudo:
        return s
    limpio = _normalizar(crudo, decimal)
    if limpio is None:
        return s
    entero, _, decimales = limpio.partition(".")
    # Un cero a la izquierda es parte del código, no del número: 0001 no es 1.
    # Rompe números de factura, códigos de artículo, legajos y CUIT sin guiones.
    if len(entero) > 1 and entero.startswith("0") and not decimales:
        return s
    try:
        n = float(limpio)
    except ValueError:
        return s
    if signo in ("-", "−"):
        n = -n
    return int(n) if n.is_integer() and not decimales else n


def datos_de_texto(texto, decimal):
    """Saca los campos del tipo 'Clave: valor' del texto de una página."""
    datos = {}
    for linea in texto.splitlines():
        if linea.count(": ") > 1 or PIE.search(linea):
            continue                                   # dos campos en una línea, o el pie
        m = KV.match(linea)
        if not m:
            continue
        clave, valor = m.group(1).strip(), m.group(2).strip()
        if not valor or len(valor) > LARGO_MAX_VALOR or clave in datos:
            continue
        datos[clave] = a_numero(valor, decimal)
    return datos


def leer_pdf(ruta, decimal):
    paginas = []
    try:
        pdf = pdfplumber.open(ruta)
    except Exception as e:
        sys.exit(f"No pude abrir el PDF '{ruta}': {e}")
    with pdf:
        for i, pag in enumerate(pdf.pages, start=1):
            texto = pag.extract_text() or ""
            tablas = []
            for t in pag.extract_tables():
                filas = [[texto_celda(c) for c in fila] for fila in t if any(fila)]
                if len(filas) >= 2:
                    tablas.append(filas)
            paginas.append({
                "pagina": i,
                "datos": datos_de_texto(texto, decimal),
                "tablas": tablas,
            })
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


def agrupar_tablas(paginas, campos, decimal):
    """Junta las tablas que comparten encabezado; cada encabezado distinto es un grupo."""
    grupos, indice = [], {}
    for p in paginas:
        for t in p["tablas"]:
            enc = t[0]
            firma = tuple(c.strip().lower() for c in enc)
            if firma not in indice:
                indice[firma] = len(grupos)
                grupos.append({"encabezado": enc, "filas": [], "paginas": []})
            g = grupos[indice[firma]]
            if p["pagina"] not in g["paginas"]:
                g["paginas"].append(p["pagina"])
            for fila in t[1:]:
                extra = [p["datos"].get(c) for c in campos]
                g["filas"].append(extra + [p["pagina"]] + [a_numero(c, decimal) for c in fila])
    return grupos


def main():
    ap = argparse.ArgumentParser(description="Pasa tablas de PDF a Excel")
    ap.add_argument("entrada")
    ap.add_argument("salida")
    ap.add_argument("--campo", action="append", default=[], help="dato de la página a sumar a cada fila (ej. 'Invoice No')")
    ap.add_argument("--decimal", choices=["punto", "coma"], default="punto")
    a = ap.parse_args()

    if not os.path.isfile(a.entrada):
        sys.exit(f"No encontré el archivo: {a.entrada}")
    if not a.salida.lower().endswith((".xlsx", ".xlsm")):
        a.salida += ".xlsx"
        print(f"Aviso: a la salida le faltaba la extensión; guardo en {a.salida}")

    paginas = leer_pdf(a.entrada, a.decimal)
    grupos = agrupar_tablas(paginas, a.campo, a.decimal)

    faltantes = [c for c in a.campo if not any(c in p["datos"] for p in paginas)]
    if faltantes:
        print("Aviso: estos campos no aparecen en ninguna página y van a quedar vacíos: "
              + ", ".join(faltantes))

    wb = Workbook()
    if not grupos:
        print("No encontré tablas. Puede ser un PDF escaneado (necesita OCR).")
        grupos = [{"encabezado": [], "filas": [], "paginas": []}]
    for i, g in enumerate(grupos):
        nombre = "Tablas" if i == 0 else f"Tablas {i + 1}"
        ws = wb.active if i == 0 else wb.create_sheet()
        ws.title = nombre
        fijas = len(a.campo) + 1                                   # campos + "Pagina"
        ancho = max([len(g["encabezado"])] + [len(f) - fijas for f in g["filas"]] or [0])
        enc = [c or f"Columna {j + 1}" for j, c in enumerate(g["encabezado"])]
        enc += [f"Columna {j + 1}" for j in range(len(enc), ancho)]
        ws.append(a.campo + ["Pagina"] + enc)
        for f in g["filas"]:
            ws.append(f)
        estilo_hoja(ws)
        if i > 0:
            print(f"Aviso: las tablas de la/s página/s {', '.join(map(str, g['paginas']))} "
                  f"tienen otro encabezado; van a la hoja '{nombre}'.")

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

    try:
        wb.save(a.salida)
    except PermissionError:
        sys.exit(f"No pude guardar '{a.salida}'. ¿Está abierto en Excel? Cerralo y probá de nuevo.")
    total = sum(len(g["filas"]) for g in grupos)
    hojas = len([g for g in grupos if g["filas"]]) or 1
    print(f"Listo: {total} filas de tablas en {hojas} hoja/s y {len(paginas)} páginas -> {a.salida}")


if __name__ == "__main__":
    main()
