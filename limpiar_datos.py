"""
limpiar_datos.py  -  Limpia una lista desordenada (CSV o Excel) y la deja en un Excel prolijo.

Uso:
    python limpiar_datos.py lista.csv lista_limpia.xlsx
    python limpiar_datos.py clientes.xlsx clientes_limpio.xlsx --fecha dia-primero   (fechas 05/11/2026 = 5 de noviembre)
    python limpiar_datos.py list.csv clean.xlsx --ingles     (hojas y notas en inglés, para clientes de Fiverr)

Qué hace (según el nombre de cada columna):
  * Saca espacios de más y filas vacías en todas las columnas.
  * Nombres, ciudades y planes: Mayúscula Inicial.   (columnas con name, nombre, city, ciudad, plan...)
  * Emails: minúsculas y marca los que parecen mal escritos.
  * Teléfonos: deja un mismo formato.
  * Fechas: las pasa todas a fecha real de Excel.
  * Duplicados: si se repite el email (o la fila entera), deja el primero y anota el resto.
  * Hoja "Cambios": todo lo que se modificó o sacó, para mostrarle al cliente.

Requisitos:  pip install pandas openpyxl python-dateutil
"""
import argparse, re, datetime
import pandas as pd
from dateutil import parser as dparser
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

def tipo(col):
    c = col.lower()
    if "mail" in c: return "email"
    if any(k in c for k in ("phone", "tel", "cel", "movil", "móvil")): return "telefono"
    if any(k in c for k in ("date", "fecha")): return "fecha"
    if any(k in c for k in ("name", "nombre", "apellido", "city", "ciudad", "plan", "country", "pais", "país", "provincia", "state")): return "titulo"
    return "texto"

def titulo(s):
    return " ".join(p[:1].upper() + p[1:].lower() if "'" not in p else p.title() for p in s.split())

EMAIL_OK = re.compile(r"^[\w.+-]+@[\w-]+(\.[\w-]+)+$")

def telefono(s):
    d = re.sub(r"\D", "", s)
    if len(d) == 11 and d.startswith("1"): d = d[1:]
    if len(d) == 10: return f"({d[:3]}) {d[3:6]}-{d[6:]}", True
    return s, len(d) >= 8

def fecha(s, dia_primero):
    try:
        return dparser.parse(s, dayfirst=dia_primero).date(), True
    except (ValueError, OverflowError):
        return s, False

ES = {"hoja": "Lista limpia", "cambios": "Cambios", "notas": "Notas", "revisar": "Revisar", "vacia": "Fila vacía", "eliminada": "Eliminada",
      "dup": "Duplicado de la fila", "enc": ["Fila original", "Columna", "Antes", "Después"]}
EN = {"hoja": "Clean list", "cambios": "Change log", "notas": "Notes", "revisar": "Check", "vacia": "Empty row", "eliminada": "Removed",
      "dup": "Duplicate of row", "enc": ["Original row", "Column", "Before", "After"]}

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("entrada"); ap.add_argument("salida")
    ap.add_argument("--fecha", choices=["mes-primero", "dia-primero"], default="mes-primero")
    ap.add_argument("--ingles", action="store_true")
    a = ap.parse_args()
    L = EN if a.ingles else ES
    df = pd.read_csv(a.entrada, dtype=str) if a.entrada.lower().endswith(".csv") else pd.read_excel(a.entrada, dtype=str)
    df = df.fillna("")
    cambios, limpias, vistos = [], [], {}
    tipos = {c: tipo(c) for c in df.columns}
    col_mail = next((c for c, t in tipos.items() if t == "email"), None)
    for i, fila in df.iterrows():
        nro = i + 2
        valores = {c: re.sub(r"\s+", " ", str(v)).strip() for c, v in fila.items()}
        if not any(valores.values()):
            cambios.append([nro, "", L["vacia"], L["eliminada"]]); continue
        nota = []
        for c, v in valores.items():
            orig = str(fila[c]); t = tipos[c]
            if t == "titulo": v = titulo(v)
            elif t == "email":
                v = v.lower()
                if v and not EMAIL_OK.match(v): nota.append(f"{L['revisar']} {c}")
            elif t == "telefono" and v:
                v, ok = telefono(v)
                if not ok: nota.append(f"{L['revisar']} {c}")
            elif t == "fecha" and v:
                v, ok = fecha(v, a.fecha == "dia-primero")
                if not ok: nota.append(f"{L['revisar']} {c}")
            if str(v) != orig: cambios.append([nro, c, orig, str(v)])
            valores[c] = v
        clave = valores[col_mail] if col_mail and valores[col_mail] else tuple(map(str, valores.values()))
        if clave in vistos:
            cambios.append([nro, "", f"{L['dup']} {vistos[clave]}", L["eliminada"]]); continue
        vistos[clave] = nro
        valores[L["notas"]] = "; ".join(nota)
        limpias.append(valores)

    wb = Workbook(); ws = wb.active; ws.title = L["hoja"]
    cols = list(df.columns) + [L["notas"]]
    ws.append(cols)
    for f in limpias: ws.append([f[c] for c in cols])
    ws2 = wb.create_sheet(L["cambios"]); ws2.append(L["enc"])
    for c in cambios: ws2.append(c)
    azul = PatternFill("solid", fgColor="1F4E79")
    for h in (ws, ws2):
        for c in h[1]:
            c.font = Font(name="Arial", bold=True, color="FFFFFF"); c.fill = azul
        for fila in h.iter_rows(min_row=2):
            for c in fila:
                c.font = Font(name="Arial")
                if isinstance(c.value, datetime.date): c.number_format = "yyyy-mm-dd"
        for col in h.columns:
            ancho = max(len(str(c.value)) if c.value is not None else 0 for c in col)
            h.column_dimensions[get_column_letter(col[0].column)].width = min(max(ancho + 2, 10), 45)
        h.freeze_panes = "A2"; h.auto_filter.ref = h.dimensions
    wb.save(a.salida)
    print(f"Listo: {len(df)} filas leídas, {len(limpias)} quedaron, {len(cambios)} cambios anotados -> {a.salida}")

if __name__ == "__main__":
    main()
