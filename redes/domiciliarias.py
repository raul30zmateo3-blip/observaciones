"""Lee el Excel «V. CONTROL DOMICILIARIAS - PASCO.xlsx»: hojas DOMICILIARIAS ALCANTARILLADO,
DOMICILIARIAS AGUA y DASHBOARD ALCANTARILLADO. Lo usa extraer.py (clave "domiciliarias" de datos.json).

Prueba suelta: python3 domiciliarias.py archivo.xlsx
"""
import json
import re
import sys
import warnings
from datetime import datetime, date

import openpyxl

warnings.filterwarnings("ignore")

HOJA_ALC = "DOMICILIARIAS ALCANTARILLADO"
HOJA_AGUA = "DOMICILIARIAS AGUA"
HOJA_DASH = "DASHBOARD ALCANTARILLADO"
# Encabezados (fila 2) que deben estar en estas columnas; si el Excel cambia, se detiene con un error claro
COLUMNAS = {0: "FRENTE", 1: "SECTOR", 2: "CUADRANTE", 3: "LOTE", 5: "CALLE", 6: "C.RED", 7: "C.CONEXION",
            10: "TIPO DE CONEXIÓN", 11: "LONGITUD TUBERIA", 14: "APROBACION", 15: "FECHA DE VERIFICACION",
            16: "TIPO DE TERRENO", 17: "REEMPLAZO DE MATERIAL", 18: "PROTOCOLO DE EXCAVACION", 19: "OBSERVACION",
            20: "INSTALACION DE CAJA", 23: "PRUEBA HIDRAULICA", 25: "PROTOCOLO DE PH", 27: "ESTADO GIS"}


def txt(v):
    if v is None:
        return ""
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def fecha(v):
    return v.strftime("%Y-%m-%d") if isinstance(v, (datetime, date)) else ""


def num(v):
    try:
        return round(float(v), 3)
    except (TypeError, ValueError):
        return None


def estado(v):
    s = txt(v).upper()
    return s if s and s != "0" else "PENDIENTE"


def _columna(j):
    s = ""
    j += 1
    while j:
        j, r = divmod(j - 1, 26)
        s = chr(65 + r) + s
    return s


def revisar_encabezados(ws, hoja):
    fila2 = [txt(c).upper() for c in next(ws.iter_rows(min_row=2, max_row=2, values_only=True))]
    for j, esperado in COLUMNAS.items():
        real = fila2[j] if j < len(fila2) else ""
        if not real.startswith(esperado):
            sys.exit(f"Domiciliarias: en la hoja {hoja}, celda {_columna(j)}2 dice «{real}» y se esperaba «{esperado}…»; se conservan "
                     "los datos anteriores de domiciliarias")


def leer_conexiones(wb, hoja):
    """Una fila por lote con dato en LOTE (columna D)."""
    if hoja not in wb.sheetnames:
        return []
    ws = wb[hoja]
    revisar_encabezados(ws, hoja)
    out = []
    for i, r in enumerate(ws.iter_rows(min_row=3, values_only=True), start=3):
        r = tuple(r) + (None,) * max(0, 28 - len(r))
        lote = txt(r[3])
        if not lote or lote == "-":
            continue
        c = {"f": i, "lote": lote, "frente": txt(r[0]), "sector": txt(r[1]), "cuadrante": txt(r[2]),
             "calle": txt(r[5]), "cred": txt(r[6]) if txt(r[6]) != "0" else "", "ccon": txt(r[7]).upper(),
             "ini": txt(r[8]), "fin": txt(r[9]), "tipo": txt(r[10]).upper(),
             "lt": num(r[11]), "le": num(r[12]), "h": num(r[13]), "terreno": txt(r[16]).upper(),
             "et": {
                 "exc": {k: v for k, v in (("e", estado(r[14])), ("f", fecha(r[15])), ("p", txt(r[18])),
                                           ("rem", txt(r[17]).upper() if txt(r[17]) != "0" else "")) if v},
                 "ins": {k: v for k, v in (("e", estado(r[20])), ("f", fecha(r[21])), ("p", txt(r[22]))) if v},
                 "ph": {k: v for k, v in (("e", estado(r[23])), ("f", fecha(r[24])), ("p", txt(r[25]))) if v},
             },
             "obs": " · ".join(x for x in (txt(r[19]), txt(r[26])) if x and x != "0"),
             "gis": txt(r[27]) if txt(r[27]) != "0" else ""}
        out.append({k: v for k, v in c.items() if v not in ("", None)})
    return out


# ===== DASHBOARD ALCANTARILLADO (domiciliarias) =====
def _valor(v):
    if v is None:
        return None
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float):
        return int(v) if v.is_integer() else round(v, 6)
    if isinstance(v, str):
        v = v.strip()
        return v or None
    return v


def _texto_suelto(t):
    if re.match(r"^\d+\.\s", t) or t.upper().startswith("DASHBOARD"):
        return {"k": "h", "t": t}
    return {"k": "p", "t": t}


def _tabla(filas):
    """filas: lista de [(col, valor)]. Encabezado de 1 o 2 filas de texto y luego filas de datos."""
    cab_filas = []
    for f in filas:
        if all(isinstance(v, str) for _, v in f) and not (cab_filas and f[0][1].upper().startswith("TOTAL")):
            if len(cab_filas) < 2 and not any(isinstance(v, (int, float)) for _, v in f):
                # una fila de texto después de datos ya es otra cosa; solo se aceptan antes de los datos
                cab_filas.append(f)
                continue
        break
    datos = filas[len(cab_filas):]
    if not cab_filas or not datos:
        return None
    if len(cab_filas) == 1:
        cols = [(j, v) for j, v in cab_filas[0]]
    else:
        arriba, abajo = cab_filas
        cols_ab = dict(abajo)
        cols = []
        for n, (j, v) in enumerate(arriba):
            sig = arriba[n + 1][0] if n + 1 < len(arriba) else 10 ** 6
            subs = [(c, s) for c, s in abajo if j <= c < sig]
            if subs:
                cols += [(c, f"{v} – {s}") for c, s in subs]
            else:
                cols.append((j, v))
        cols += [(c, s) for c, s in cols_ab.items() if c < arriba[0][0]]
        cols.sort()
    js = [j for j, _ in cols]
    out = []
    for f in datos:
        d = dict(f)
        fuera = [j for j in d if j not in js]
        if fuera:  # un dato bajo una columna sin encabezado: se asigna a la columna de la izquierda más cercana
            for j in fuera:
                izq = max((c for c in js if c < j), default=None)
                if izq is not None and izq not in d:
                    d[izq] = d[j]
        out.append([d.get(j) for j in js])
    return {"k": "tabla", "cab": [v for _, v in cols], "filas": out}


def _banda(filas):
    """Una columna del tablero: título, y debajo una tabla o una cifra (KPI) con su subtítulo."""
    items = []
    if filas and len(filas[0]) == 1 and isinstance(filas[0][0][1], str):
        titulo = filas[0][0][1]
        resto = filas[1:]
        nums = [f for f in resto if len(f) == 1 and not isinstance(f[0][1], str)]
        if len(resto) <= 2 and all(len(f) == 1 for f in resto):
            textos = [f[0][1] for f in resto if isinstance(f[0][1], str)]
            return [{"k": "kpi", "l": titulo, "v": nums[0][0][1] if nums else None, "s": " ".join(textos)}]
        items.append({"k": "h", "t": titulo})
        filas = resto
    t = _tabla(filas) if filas else None
    if t:
        items.append(t)
    return items


def leer_dashboard_dom(wb):
    if HOJA_DASH not in wb.sheetnames:
        return []
    ws = wb[HOJA_DASH]
    bloques, actual = [], []
    for r in ws.iter_rows(values_only=True):
        celdas = [(j, _valor(v)) for j, v in enumerate(r)]
        celdas = [(j, v) for j, v in celdas if v is not None]
        if not celdas:
            if actual:
                bloques.append(actual)
            actual = []
            continue
        actual.append(celdas)
    if actual:
        bloques.append(actual)
    items = []
    for b in bloques:
        primera = b[0]
        if isinstance(primera[0][1], str) and primera[0][1].upper().startswith("FRENTE:"):
            continue  # el selector de frente del Excel
        if all(len(f) == 1 for f in b) and all(isinstance(f[0][1], str) for f in b):
            items.extend(_texto_suelto(f[0][1]) for f in b)
            continue
        # columnas lado a lado: la primera fila trae varios títulos y cada uno tiene datos debajo en su columna
        cols = [j for j, _ in primera]
        debajo = {j for f in b[1:3] for j, _ in f}
        if (len(primera) >= 2 and all(isinstance(v, str) for _, v in primera)
                and all(j in debajo for j in cols) and min(cols[k + 1] - cols[k] for k in range(len(cols) - 1)) > 2):
            bandas = []
            for n, j in enumerate(cols):
                sig = cols[n + 1] if n + 1 < len(cols) else 10 ** 6
                filas = [[(c, v) for c, v in f if j <= c < sig] for f in b]
                bandas.append(_banda([f for f in filas if f]))
            if all(len(x) == 1 and x[0]["k"] == "kpi" for x in bandas):
                items.append({"k": "kpis", "items": [x[0] for x in bandas]})
            else:
                items.append({"k": "grupo", "bandas": bandas})
            continue
        items.extend(_banda(b))
    return items


def leer(entrada):
    wb = openpyxl.load_workbook(entrada, data_only=True, read_only=True)
    if HOJA_ALC not in wb.sheetnames:
        sys.exit(f"Domiciliarias: no está la hoja {HOJA_ALC}; se conservan los datos anteriores de domiciliarias")
    alc = leer_conexiones(wb, HOJA_ALC)
    if not alc:
        sys.exit(f"Domiciliarias: la hoja {HOJA_ALC} no tiene lotes; se conservan los datos anteriores de domiciliarias")
    agua = leer_conexiones(wb, HOJA_AGUA)
    dash = leer_dashboard_dom(wb)
    return {"alc": alc, "agua": agua, "dashboard": dash}


if __name__ == "__main__":
    d = leer(sys.argv[1])
    print(len(d["alc"]), "conexiones de alcantarillado,", len(d["agua"]), "de agua")
    print(json.dumps(d["dashboard"], ensure_ascii=False, indent=1))
