"""
limpiar_datos.py  -  Limpia una lista desordenada (CSV o Excel) y la deja en un Excel prolijo.

Uso:
    python limpiar_datos.py lista.csv lista_limpia.xlsx
    python limpiar_datos.py clientes.xlsx clientes_limpio.xlsx --fecha dia-primero   (05/11/2026 = 5 de noviembre)
    python limpiar_datos.py list.csv clean.xlsx --ingles     (hojas y notas en inglés, para clientes de Fiverr)

Criterio general: ante la duda, NO transformar.
Si un dato no coincide con un formato que el script reconozca con certeza, lo deja
tal cual vino y lo anota en la columna de notas para que lo revise una persona.
Nunca completa partes que faltan ni reagrupa dígitos por su cuenta.

Qué hace (según el nombre de cada columna):
  * Saca espacios de más y filas totalmente vacías.
  * Nombres, ciudades y planes: Mayúscula Inicial, respetando siglas (S.A., SRL)
    y partículas (de, del, la, los).
  * Emails: minúsculas y marca los que parecen mal escritos.
  * Teléfonos: unifica los separadores, sin tocar los dígitos (no reagrupa ni borra prefijos).
  * Fechas: pasa a fecha real de Excel sólo las que reconoce entera (día, mes y año).
    Las ambiguas quedan convertidas pero anotadas; las incompletas quedan como texto.
  * Duplicados: borra la fila sólo si es idéntica a otra. Si sólo se repite el email,
    la deja y la anota como posible duplicado.
  * Hoja "Cambios": todo lo que se modificó o sacó, para mostrarle al cliente.

Requisitos:  pip install openpyxl
"""
import argparse, csv, datetime, io, os, re, sys, unicodedata
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------- utilidades

def sin_tildes(s):
    return "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")

def palabras_clave(col):
    """Parte el nombre de la columna en palabras sueltas, sin tildes ni símbolos."""
    return set(re.findall(r"[a-z]+", sin_tildes(str(col)).lower()))

CLAVES_EMAIL = {"mail", "email", "correo"}
CLAVES_TEL = {"phone", "telephone", "telefono", "tel", "celular", "cel", "movil", "mobile", "whatsapp"}
CLAVES_FECHA = {"fecha", "date", "alta", "nacimiento", "vencimiento", "birthday"}
CLAVES_TITULO = {"name", "names", "nombre", "nombres", "apellido", "apellidos", "city", "ciudad",
                 "plan", "country", "pais", "provincia", "state", "localidad", "barrio"}

def tipo(col):
    p = palabras_clave(col)
    if p & CLAVES_EMAIL: return "email"
    if p & CLAVES_TEL: return "telefono"
    if "fecha" in p or "date" in p: return "fecha"
    if p & CLAVES_TITULO: return "titulo"
    return "texto"

# Palabras que no llevan mayúscula dentro de un nombre compuesto.
PARTICULAS = {"de", "del", "la", "las", "los", "y", "e", "da", "das", "do", "dos",
              "van", "von", "der", "di", "du", "le", "al", "bin", "ibn"}
# Siglas frecuentes que no hay que "arreglar".
RE_SIGLA_PUNTOS = re.compile(r"^(?:[A-ZÁÉÍÓÚÑÜ]\.){2,}$")

SIGLAS = {"SA", "SRL", "SAS", "SH", "SAIC", "SACIF", "SAICF", "SCA", "SAU", "SL", "SLU",
          "LLC", "INC", "LTD", "LTDA", "PLC", "UTE", "ONG", "DNI", "CUIT", "CUIL", "IVA"}

def es_sigla(p):
    """Palabra en mayúsculas que conviene dejar como está (SA, SRL, S.A., DNI)."""
    if not p or any(c.islower() for c in p): return False
    if RE_SIGLA_PUNTOS.match(p): return True
    letras = re.sub(r"[^A-Za-zÁÉÍÓÚÑÜ]", "", p)
    if not letras: return False
    if letras.upper() in SIGLAS: return True
    # sin ninguna vocal no puede ser una palabra (SRL, PBX); con vocales podría ser un nombre
    return len(letras) > 1 and not re.search(r"[aeiouáéíóú]", letras.lower())

def titulo(s):
    partes = s.split()
    salida = []
    for i, p in enumerate(partes):
        if es_sigla(p):
            salida.append(p)
        elif "'" in p or "-" in p:
            salida.append(re.sub(r"(^|['\-])(\w)", lambda m: m.group(1) + m.group(2).upper(), p.lower()))
        else:
            base = p[:1].upper() + p[1:].lower()
            if i > 0 and sin_tildes(p).lower() in PARTICULAS:
                base = p.lower()
            salida.append(base)
    return " ".join(salida)

EMAIL_OK = re.compile(r"^[\w.+-]+@[\w-]+(\.[\w-]+)+$")

def telefono(s):
    """Limpia la presentación sin tocar los dígitos ni su agrupación.

    No reagrupa ni borra prefijos: no hay forma de saber el país de un número suelto,
    y cortarlo por donde se cortaría en EE.UU. inventa un número distinto.
    """
    v = re.sub(r"[^\d+()\- ]+", " ", s)            # deja dígitos y separadores usuales
    v = re.sub(r"\s+", " ", v).strip(" -")
    digitos = re.sub(r"\D", "", v)
    if not digitos: return s, False
    return (v or s), 8 <= len(digitos) <= 15

# ------------------------------------------------------------------- fechas

MESES = {}
for _i, _nombres in enumerate([
    ("enero", "ene", "january", "jan"), ("febrero", "feb", "february"),
    ("marzo", "mar", "march"), ("abril", "abr", "april", "apr"),
    ("mayo", "may"), ("junio", "jun", "june"), ("julio", "jul", "july"),
    ("agosto", "ago", "august", "aug"), ("septiembre", "setiembre", "sep", "set", "sept", "september"),
    ("octubre", "oct", "october"), ("noviembre", "nov", "november"),
    ("diciembre", "dic", "december", "dec")], start=1):
    for _n in _nombres: MESES[_n] = _i

RE_ISO = re.compile(r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$")
RE_NUM = re.compile(r"^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2}|\d{4})$")
RE_TXT_DMA = re.compile(r"^(\d{1,2})\s+(?:de\s+)?([a-z]+)\.?\s+(?:de\s+)?(\d{4})$")
RE_TXT_MDA = re.compile(r"^([a-z]+)\.?\s+(\d{1,2})\s+(\d{4})$")

def _armar(y, m, d):
    try:
        return datetime.date(y, m, d)
    except ValueError:
        return None

def fecha(s, dia_primero):
    """Devuelve (valor, estado). estado: 'ok', 'ambigua', 'siglo' o 'no'.

    Sólo convierte lo que reconoce con día, mes y año. Nunca completa lo que falta:
    '2026', '11' o '5 de noviembre' quedan como texto, porque inventar el resto
    de la fecha es peor que dejarla para revisar.
    """
    t = re.sub(r"\s+", " ", sin_tildes(s).strip().lower()).replace(",", " ")
    t = re.sub(r"\s+", " ", t)

    m = RE_ISO.match(t)
    if m:                                        # AAAA-MM-DD: no hay ambigüedad posible
        f = _armar(int(m[1]), int(m[2]), int(m[3]))
        return (f, "ok") if f else (s, "no")

    m = RE_NUM.match(t)
    if m:
        a, b, y = int(m[1]), int(m[2]), int(m[3])
        siglo = len(m[3]) == 2
        if siglo: y += 2000 if y < 70 else 1900
        if a > 12 and b <= 12: f, est = _armar(y, b, a), "ok"       # sólo puede ser día/mes
        elif b > 12 and a <= 12: f, est = _armar(y, a, b), "ok"      # sólo puede ser mes/día
        else:
            d, mes = (a, b) if dia_primero else (b, a)
            f, est = _armar(y, mes, d), "ambigua"
        if f and est == "ok" and siglo: est = "siglo"
        return (f, est) if f else (s, "no")

    m = RE_TXT_DMA.match(t) or RE_TXT_DMA.match(t.replace("-", " ").replace(".", " "))
    if m and m[2] in MESES:
        f = _armar(int(m[3]), MESES[m[2]], int(m[1]))
        return (f, "ok") if f else (s, "no")

    m = RE_TXT_MDA.match(t) or RE_TXT_MDA.match(t.replace("-", " ").replace(".", " "))
    if m and m[1] in MESES:
        f = _armar(int(m[3]), MESES[m[1]], int(m[2]))
        return (f, "ok") if f else (s, "no")

    return s, "no"

# ------------------------------------------------------------------ idiomas

ES = {"hoja": "Lista limpia", "cambios": "Cambios", "notas": "Notas", "revisar": "Revisar",
      "vacia": "Fila vacía", "eliminada": "Eliminada", "dup": "Duplicado de la fila",
      "dup_mail": "Posible duplicado de la fila", "mismo_mail": "mismo email",
      "amb": "Fecha ambigua (día/mes) en", "siglo": "Año de 2 dígitos en",
      "enc": ["Fila original", "Columna", "Antes", "Después"]}
EN = {"hoja": "Clean list", "cambios": "Change log", "notas": "Notes", "revisar": "Check",
      "vacia": "Empty row", "eliminada": "Removed", "dup": "Duplicate of row",
      "dup_mail": "Possible duplicate of row", "mismo_mail": "same email",
      "amb": "Ambiguous date (day/month) in", "siglo": "Two-digit year in",
      "enc": ["Original row", "Column", "Before", "After"]}

# ------------------------------------------------------------------ lectura

def salir(msg):
    print(f"Error: {msg}", file=sys.stderr)
    sys.exit(1)

def leer_csv(ruta):
    """Lee un CSV probando codificaciones y separadores. Devuelve (encabezados, filas, aviso)."""
    texto = None
    for enc in ("utf-8-sig", "utf-8", "latin-1"):
        try:
            with open(ruta, encoding=enc, newline="") as f:
                texto = f.read()
            usado = enc
            break
        except UnicodeDecodeError:
            continue
    if texto is None:
        salir(f"no pude leer «{ruta}»: la codificación no es UTF-8 ni latin-1.")
    if not texto.strip():
        salir(f"«{ruta}» está vacío.")

    muestra = "\n".join(texto.splitlines()[:30])
    mejor, mejor_n = ",", 0
    for sep in (",", ";", "\t", "|"):
        try:
            filas = list(csv.reader(io.StringIO(muestra), delimiter=sep))
        except csv.Error:
            continue
        if not filas: continue
        n = len(filas[0])
        # un buen separador parte el encabezado en varias columnas y lo hace parejo
        parejas = sum(1 for f in filas[1:] if len(f) == n)
        if n > mejor_n and (len(filas) == 1 or parejas >= (len(filas) - 1) * 0.6):
            mejor, mejor_n = sep, n

    filas = [f for f in csv.reader(io.StringIO(texto), delimiter=mejor)]
    filas = [f for f in filas if f]
    if not filas:
        salir(f"«{ruta}» no tiene filas.")
    enc_nombre = {",": "coma", ";": "punto y coma", "\t": "tabulación", "|": "barra"}[mejor]
    aviso = f"CSV leído como {usado}, separado por {enc_nombre} ({mejor_n} columnas)."
    ancho = max(len(f) for f in filas)
    filas = [f + [""] * (ancho - len(f)) for f in filas]
    return filas[0], [[(v, None) for v in f] for f in filas[1:]], aviso

def leer_excel(ruta):
    """Lee un Excel conservando el tipo y el formato de cada celda."""
    try:
        wb = load_workbook(ruta, data_only=True, read_only=True)
    except Exception as e:
        salir(f"no pude abrir «{ruta}» como Excel ({e.__class__.__name__}). "
              f"Si es un .xls viejo, abrilo y guardalo como .xlsx.")
    ws = wb.worksheets[0]
    filas = [list(f) for f in ws.iter_rows()]
    if not filas:
        salir(f"la hoja «{ws.title}» de «{ruta}» está vacía.")
    cab = ["" if c.value is None else str(c.value).strip() for c in filas[0]]
    datos = [[(c.value, c.number_format) for c in f] for f in filas[1:]]
    ancho = len(cab)
    datos = [f[:ancho] + [(None, None)] * (ancho - len(f)) for f in datos]
    aviso = f"Excel leído de la hoja «{ws.title}» ({ancho} columnas)."
    wb.close()
    return cab, datos, aviso

def nombre_libre(base, usados):
    if base not in usados: return base
    i = 2
    while f"{base} {i}" in usados: i += 1
    return f"{base} {i}"

def comparable(v):
    """Texto para comparar filas entre sí: sin mayúsculas, tildes ni símbolos."""
    if isinstance(v, (datetime.date, datetime.datetime)): return v.isoformat()[:10]
    if isinstance(v, float) and v.is_integer(): v = int(v)
    return re.sub(r"[^a-z0-9]", "", sin_tildes(str(v)).lower())

# --------------------------------------------------------------------- main

def main():
    ap = argparse.ArgumentParser(description="Limpia una lista (CSV o Excel) y la deja en un Excel prolijo.")
    ap.add_argument("entrada"); ap.add_argument("salida")
    ap.add_argument("--fecha", choices=["mes-primero", "dia-primero"], default=None,
                    help="cómo leer fechas como 05/11/2026. Si no se indica, usa mes-primero y las anota como ambiguas.")
    ap.add_argument("--dup-email", choices=["marcar", "borrar"], default="marcar",
                    help="qué hacer cuando dos filas distintas comparten el email (por defecto: marcar, no borrar).")
    ap.add_argument("--ingles", action="store_true")
    a = ap.parse_args()
    L = EN if a.ingles else ES
    dia_primero = a.fecha == "dia-primero"
    avisar_ambiguas = a.fecha is None

    if not os.path.exists(a.entrada):
        salir(f"no existe el archivo «{a.entrada}».")
    if os.path.isdir(a.entrada):
        salir(f"«{a.entrada}» es una carpeta, no un archivo.")

    ext = os.path.splitext(a.entrada)[1].lower()
    if ext in (".csv", ".txt", ".tsv"):
        cab, datos, aviso = leer_csv(a.entrada)
    elif ext in (".xlsx", ".xlsm"):
        cab, datos, aviso = leer_excel(a.entrada)
    elif ext == ".xls":
        salir("el formato .xls viejo no se puede leer: abrilo en Excel y guardalo como .xlsx.")
    else:
        salir(f"no sé leer archivos «{ext or 'sin extensión'}». Esperaba .csv, .txt, .tsv, .xlsx o .xlsm.")

    if not datos:
        salir(f"«{a.entrada}» no tiene filas de datos debajo del encabezado "
              f"({len(cab)} columna(s) detectada(s): {', '.join(map(repr, cab[:5]))}).")

    salida = a.salida
    if os.path.splitext(salida)[1].lower() != ".xlsx":
        salida = os.path.splitext(salida)[0] + ".xlsx"
        print(f"Aviso: la salida se guarda como «{salida}» (el resultado es un Excel).")
    if os.path.abspath(salida) == os.path.abspath(a.entrada):
        salir("el archivo de salida no puede ser el mismo que el de entrada.")

    print(aviso)
    tipos = [tipo(c) for c in cab]
    i_mail = next((i for i, t in enumerate(tipos) if t == "email"), None)
    if cab and all(t == "texto" for t in tipos):
        print("Aviso: ningún encabezado se reconoció como email, teléfono, fecha o nombre; "
              "sólo se sacan espacios de más y filas repetidas.")

    cambios, limpias, vistas, mails = [], [], {}, {}
    for idx, fila in enumerate(datos):
        nro = idx + 2
        valores, nota = [], []
        for v, _fmt in fila:
            if v is None: v = ""
            # número o fecha real de Excel: se deja tal cual, no se convierte a texto
            valores.append(re.sub(r"\s+", " ", v).strip() if isinstance(v, str) else v)
        if not any(str(v).strip() for v in valores):
            cambios.append([nro, "", L["vacia"], L["eliminada"]]); continue

        for j, (c, t) in enumerate(zip(cab, tipos)):
            v, orig = valores[j], fila[j][0]
            if not isinstance(v, str) or not v: continue
            if t == "titulo":
                v = titulo(v)
            elif t == "email":
                v = v.lower()
                if not EMAIL_OK.match(v): nota.append(f"{L['revisar']} {c}")
            elif t == "telefono":
                v, ok = telefono(v)
                if not ok: nota.append(f"{L['revisar']} {c}")
            elif t == "fecha":
                v, est = fecha(v, dia_primero)
                if est == "no": nota.append(f"{L['revisar']} {c}")
                elif est == "ambigua" and avisar_ambiguas: nota.append(f"{L['amb']} {c}")
                elif est == "siglo": nota.append(f"{L['siglo']} {c}")
            if str(v) != ("" if orig is None else str(orig)):
                cambios.append([nro, c, "" if orig is None else str(orig), str(v)])
            valores[j] = v

        clave = tuple(comparable(v) for v in valores)
        if clave in vistas:
            cambios.append([nro, "", f"{L['dup']} {vistas[clave]}", L["eliminada"]]); continue
        vistas[clave] = nro

        if i_mail is not None and isinstance(valores[i_mail], str) and EMAIL_OK.match(valores[i_mail]):
            m = valores[i_mail]
            if m in mails:
                if a.dup_email == "borrar":
                    cambios.append([nro, "", f"{L['dup']} {mails[m]} ({L['mismo_mail']})", L["eliminada"]]); continue
                nota.append(f"{L['dup_mail']} {mails[m]} ({L['mismo_mail']})")
            else:
                mails[m] = nro

        limpias.append((valores, "; ".join(nota), fila))

    col_notas = nombre_libre(L["notas"], set(cab))
    wb = Workbook(); ws = wb.active; ws.title = L["hoja"]
    ws.append(list(cab) + [col_notas])
    for valores, nota, fila in limpias:
        ws.append(list(valores) + [nota])
        for j, (_v, fmt) in enumerate(fila, start=1):
            celda = ws.cell(row=ws.max_row, column=j)
            if isinstance(celda.value, (datetime.date, datetime.datetime)):
                celda.number_format = "yyyy-mm-dd"
            elif fmt and fmt != "General":
                celda.number_format = fmt            # conserva ceros a la izquierda, moneda, etc.
    ws2 = wb.create_sheet(L["cambios"]); ws2.append(L["enc"])
    for c in cambios: ws2.append(c)

    azul = PatternFill("solid", fgColor="1F4E79")
    for h in (ws, ws2):
        for c in h[1]:
            c.font = Font(name="Arial", bold=True, color="FFFFFF"); c.fill = azul
        for fila in h.iter_rows(min_row=2):
            for c in fila: c.font = Font(name="Arial")
        for col in h.columns:
            ancho = max(len(str(c.value)) if c.value is not None else 0 for c in col)
            h.column_dimensions[get_column_letter(col[0].column)].width = min(max(ancho + 2, 10), 45)
        h.freeze_panes = "A2"; h.auto_filter.ref = h.dimensions

    try:
        wb.save(salida)
    except PermissionError:
        salir(f"no pude escribir «{salida}»: cerralo en Excel y volvé a intentar.")
    except OSError as e:
        salir(f"no pude escribir «{salida}»: {e.strerror or e}.")
    revisar = sum(1 for _v, n, _f in limpias if n)
    print(f"Listo: {len(datos)} filas leídas, {len(limpias)} quedaron, "
          f"{len(cambios)} cambios anotados, {revisar} filas con nota para revisar -> {salida}")

if __name__ == "__main__":
    main()
