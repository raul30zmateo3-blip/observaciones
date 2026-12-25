"""Extrae del Excel «V. CONTROL REDES ALCANTARILLADO - PASCO.xlsx» los datos por tramo de las
hojas TOPOGRAFIA, MECANICA DE SUELOS y ALCANTARILLADO, y los guarda en datos.json para la página.

Uso: python3 extraer.py archivo.xlsx datos.json [domiciliarias.xlsx]

Con el tercer archivo («V. CONTROL DOMICILIARIAS - PASCO.xlsx») agrega la clave "domiciliarias"
(ver domiciliarias.py). Sin él, o si ese archivo da error, se conservan los datos de domiciliarias
que ya tenía datos.json.
"""
import base64
import html
import json
import os
import re
import uuid
import zipfile
from urllib.parse import unquote
import sys
import warnings
from datetime import datetime, date, time, timezone

import openpyxl

warnings.filterwarnings("ignore")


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
    return s if s else "SIN APROBAR"


def terreno(m):
    """Metros de excavación por tipo de terreno (MECANICA DE SUELOS): TIPO DE SUELO 1 / LONG EXCA 1 (I/J)
    y TIPO DE SUELO 2 / LONG EXCA 2 (O/P). TN = terreno normal ("tn"), TR = terreno rocoso ("tr")."""
    out = {}
    for ct, cl in ((8, 9), (14, 15)):
        tipo, lon = txt(m[ct]).upper(), num(m[cl])
        if tipo in ("TN", "TR") and lon:
            out[tipo.lower()] = round(out.get(tipo.lower(), 0) + lon, 3)
    return out


def filas(wb, hoja, col_nombre):
    """Filas con tramo; cada una lleva al final su número de fila en Excel (r[-1])."""
    ws = wb[hoja]
    out = []
    for i, r in enumerate(ws.iter_rows(min_row=3, values_only=True), start=3):
        nombre = txt(r[col_nombre]) if len(r) > col_nombre else ""
        if nombre and nombre != "- al -":
            out.append(tuple(r) + (i,))
    return out


EMOJIS = ("⚠", "💰", "⏳", "✅", "❗", "🔴", "🟡", "🟢", "📌", "ℹ")


def valor(v):
    if v is None:
        return None
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, time):  # celda de fecha en cero se lee como 00:00
        return None if v == time(0, 0) else v.strftime("%H:%M")
    if isinstance(v, float):
        return int(v) if v.is_integer() else round(v, 6)
    if isinstance(v, str):
        v = v.strip()
        return v or None
    return v


class _Bloques:
    """Arma títulos, párrafos, alertas y tablas a partir de filas (lista de (columna, valor))."""

    def __init__(self):
        self.items, self.tabla, self.ultima = [], None, None

    def cerrar(self):
        if self.tabla and self.tabla["filas"]:
            self.items.append(self.tabla)
            if not (self.ultima and self.tabla["cab"] is self.ultima["cab"]):  # una tabla con encabezado propio lo reemplaza
                self.ultima = None
        elif self.tabla:
            self.ultima = self.tabla  # encabezado sin filas: sus datos vienen bajo los subtítulos siguientes
        self.tabla = None

    def fila(self, celdas):
        if not celdas:
            self.cerrar()
            return
        items = self.items
        j0, v0 = celdas[0]
        if len(celdas) == 1:
            if not isinstance(v0, str):
                return
            self.cerrar()
            if v0.startswith(EMOJIS):
                items.append({"k": "alerta", "t": v0})
            elif (v0[:2].rstrip(")").isdigit() or v0.startswith("Fuente") or v0.endswith(".") or re.search(r"\.\s+[A-ZÁÉÍÓÚÑ]", v0)
                  or len(v0) > 170):
                items.append({"k": "p", "t": v0})
            else:
                items.append({"k": "h", "t": v0})
            return
        if isinstance(v0, str) and v0.startswith("Filtro estado"):
            if self.tabla is not None:
                self.tabla["filtro"] = " ".join(str(v) for _, v in celdas[1:])
            return
        if isinstance(v0, str) and v0.startswith("Criterios"):
            self.cerrar()
            items.append({"k": "p", "t": "Criterios: " + " ".join(str(v) for _, v in celdas[1:])})
            return
        if self.tabla is None:
            if all(isinstance(v, str) for _, v in celdas):
                self.tabla = {"k": "tabla", "cols": [j for j, _ in celdas], "cab": [v for _, v in celdas], "filas": []}
                return
            # filas de datos bajo un subtítulo, sin encabezado propio (p. ej. MEDIAS CAÑAS / DADOS DE ANCLAJE
            # en DASHBOARD BUZONES): usan el último encabezado que quedó sin filas, si caen en sus mismas columnas
            u = self.ultima
            if not (u and items and items[-1]["k"] == "h" and set(j for j, _ in celdas) <= set(u["cols"])):
                return
            self.tabla = {"k": "tabla", "cols": u["cols"], "cab": u["cab"], "filas": []}
        fila = dict(celdas)
        self.tabla["filas"].append([fila.get(j) for j in self.tabla["cols"]])


def leer_dashboard(wb, hoja):
    """Convierte una hoja DASHBOARD en una lista de bloques: títulos, párrafos, alertas y tablas.

    Si una fila de título trae un segundo título más a la derecha (separado por columnas vacías),
    lo que está desde esa columna se lee como una tabla lateral aparte y se coloca a continuación
    del bloque principal, hasta la siguiente fila vacía."""
    ws = wb[hoja]
    principal, lateral, col_lat = _Bloques(), None, None

    def cerrar_lateral():
        nonlocal lateral, col_lat
        if lateral is not None:
            principal.cerrar()
            lateral.cerrar()
            principal.items.extend(lateral.items)
        lateral, col_lat = None, None

    for r in ws.iter_rows(values_only=True):
        celdas = [(j, valor(v)) for j, v in enumerate(r)]
        celdas = [(j, v) for j, v in celdas if v is not None]
        if not celdas:
            cerrar_lateral()
            principal.cerrar()
            continue
        if (col_lat is None and len(celdas) == 2 and all(isinstance(v, str) for _, v in celdas)
                and celdas[0][0] <= 1 and celdas[1][0] - celdas[0][0] > 2
                and not celdas[0][1].startswith(("Filtro", "Criterios"))):
            lateral, col_lat = _Bloques(), celdas[1][0]
        # filas de una sola celda fuera de las dos primeras columnas no se leen (notas sueltas)
        if col_lat is None:
            if len(celdas) == 1 and celdas[0][0] > 1:
                continue
            principal.fila(celdas)
            continue
        izq = [(j, v) for j, v in celdas if j < col_lat]
        der = [(j, v) for j, v in celdas if j >= col_lat]
        if izq and not (len(izq) == 1 and izq[0][0] > 1):
            principal.fila(izq)
        if der:
            lateral.fila(der)
    cerrar_lateral()
    principal.cerrar()
    for t in principal.items:
        t.pop("cols", None)
    return principal.items


def hipervinculos(entrada, hoja):
    """{(columna, fila): (carpeta, archivo)} de los hipervínculos a PDF de una hoja."""
    out = {}
    with zipfile.ZipFile(entrada) as z:
        wbx = z.read("xl/workbook.xml").decode("utf-8")
        rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
        m = re.search(r'<sheet name="%s" sheetId="\d+" r:id="(rId\d+)"' % re.escape(html.escape(hoja, quote=True)), wbx)
        if not m:
            return out
        destino = re.search(r'Id="%s"[^>]*Target="([^"]+)"' % m.group(1), rels).group(1).split("/")[-1]
        xml = z.read("xl/worksheets/" + destino).decode("utf-8")
        try:
            srels = z.read("xl/worksheets/_rels/%s.rels" % destino).decode("utf-8")
        except KeyError:
            return out
        tg = dict(re.findall(r'Id="(rId\d+)"[^>]*Target="([^"]+)"', srels))
        for col, fila, rid in re.findall(r'<hyperlink ref="([A-Z]+)(\d+)" r:id="(rId\d+)"', xml):
            t = unquote(html.unescape(tg.get(rid, "")))
            if t.lower().endswith(".pdf"):
                partes = t.replace("\\", "/").split("/")
                out[(col, int(fila))] = (partes[-2] if len(partes) > 1 else "", partes[-1])
    return out


def enlace_pdf(compartida):
    """Plantilla del enlace que abre un PDF de la carpeta compartida en el visor de OneDrive ({id} = id del archivo)."""
    m = re.match(r"https://1drv\.ms/f/c/([0-9a-fA-F]+)/([A-Za-z0-9_-]+)", compartida or "")
    if not m:
        return ""
    cid, token = m.group(1).upper(), m.group(2)
    try:
        b = base64.urlsafe_b64decode(token + "=" * (-len(token) % 4))
        carpeta = uuid.UUID(bytes_le=b[2:18]).hex
    except Exception:
        return ""
    redeem = base64.b64encode(compartida.encode()).decode().rstrip("=")
    return (f"https://onedrive.live.com/?ls=true&redeem={redeem}&cid={cid}&id={cid}%21s{{id}}"
            f"&parId={cid}%21s{carpeta}&o=OneUp")


# Enlace "cualquiera con el vínculo puede ver" de PROTOCOLOS A COMPARTIR/DENSIDAD Y RELLENO (no está en el Excel)
ENLACE_DENSIDAD_RELLENO = "https://1drv.ms/f/c/3aed8c8ca8235053/IgD3SnXG8H8UQ6-msj67v-TFAZlp-Y8vBJIWEk_ej44bWTw?e=jNTQxa"


def carpeta_compartida(entrada):
    """Enlace público (1drv.ms) de la carpeta de protocolos, tomado de los hipervínculos de las hojas."""
    try:
        with zipfile.ZipFile(entrada) as z:
            for n in sorted(z.namelist()):
                if n.startswith("xl/worksheets/_rels/"):
                    m = re.search(r'Target="(https://1drv\.ms/[^"]+)"', z.read(n).decode("utf-8", "ignore"))
                    if m:
                        return html.unescape(m.group(1))
    except zipfile.BadZipFile:
        pass
    return ""


def leer_buzones(wb):
    """Buzones de la hoja DATA BUZONES que tienen ESTADO DE BUZON (proyectada, rehabilitada, adicional, existente, peritaje)."""
    if "DATA BUZONES" not in wb.sheetnames:
        return []
    out = []
    for r in wb["DATA BUZONES"].iter_rows(min_row=3, values_only=True):
        r = tuple(r) + (None,) * max(0, 66 - len(r))
        bz, est_bz = txt(r[0]), txt(r[8]).upper()
        if not bz or bz == "-" or not est_bz or est_bz == "0":
            continue
        e = lambda c, cf=None, cp=None, cv=None: {k: v for k, v in (("e", estado(r[c])), ("f", fecha(r[cf]) if cf is not None else ""),
                                                                     ("p", txt(r[cp]) if cp is not None else ""),
                                                                     ("v", fecha(r[cv]) if cv is not None else "")) if v}
        et = {
            "topo": e(15, 16, 17),
            "suelo": e(18, 19),
            "exc": e(25, 26, 23, 24),
            "sol": e(27, 28), "losa": e(29, 30), "cuerpo": e(31, 32), "techo": e(33, 34), "torta": e(35, 36),
            "tapa": e(37, 38, 42, 44), "solaq": e(39, 40),
            "mc": e(45, 46, 48, 49),
            "dado": e(50, 53, 57, 59),
        }
        if num(r[47]):
            et["mc"]["n"] = num(r[47])
        dp, d1, d2 = num(r[51]), num(r[52]) or 0, num(r[54]) or 0
        if dp or d1 or d2:
            et["dado"]["n"] = round(d1 + d2, 3)
            if dp:
                et["dado"]["proy"] = dp
        if txt(r[60]) or txt(r[62]):
            et["dem"] = e(60, 61, 62)
        out.append({
            "bz": bz, "frente": txt(r[1]), "sector": txt(r[2]), "cuadrante": txt(r[3]), "estado": est_bz,
            "ct": num(r[12]), "cf": num(r[13]), "alt": num(r[14]),
            "terreno": txt(r[20]).upper(), "h_exc": num(r[21]), "cod": txt(r[22]),
            "caida": txt(r[41]).replace("\xa0", "").strip(),
            "obs": " · ".join(x for x in (txt(r[5]) if txt(r[5]).lower() != "ok" else "", txt(r[43])) if x),
            "et": et,
        })
    return out


def leer_domiciliarias(archivo, salida):
    """Datos de domiciliarias nuevos; si no hay archivo o falla, los que ya estaban en datos.json."""
    previo = None
    try:
        with open(salida, encoding="utf-8") as f:
            previo = json.load(f).get("domiciliarias")
    except (OSError, ValueError):
        pass
    if not archivo:
        return previo, "sin archivo de domiciliarias; se conservan los datos anteriores"
    try:
        import domiciliarias
        d = domiciliarias.leer(archivo)
    except SystemExit as e:
        return previo, f"ERROR {e}"
    except Exception as e:  # noqa: BLE001 - cualquier fallo de ese Excel no debe frenar la actualización de redes
        return previo, f"ERROR al leer domiciliarias: {type(e).__name__}: {e}"
    d["actualizado"] = datetime.now(timezone.utc).isoformat(timespec="seconds")
    return d, f"{len(d['alc'])} conexiones de alcantarillado, {len(d['agua'])} de agua"


def main(entrada, salida, archivo_dom=None):
    wb = openpyxl.load_workbook(entrada, data_only=True, read_only=True)
    T = filas(wb, "TOPOGRAFIA", 0)
    M = filas(wb, "MECANICA DE SUELOS", 4)
    A = filas(wb, "ALCANTARILLADO", 4)
    if not (len(T) == len(M) == len(A)) or not T:
        sys.exit(f"Las hojas no tienen la misma cantidad de tramos (T={len(T)}, M={len(M)}, A={len(A)}); no se cambia datos.json")
    tramos = []
    for i, (t, m, a) in enumerate(zip(T, M, A)):
        if txt(t[0]) != txt(m[4]) or txt(t[0]) != txt(a[4]):
            sys.exit(f"El tramo {i + 1} no coincide entre hojas ({t[0]} / {m[4]} / {a[4]}); no se cambia datos.json")
        tramos.append({
            "n": i + 1,
            "tramo": txt(t[0]),
            "frente": txt(t[2]),
            "sector": txt(t[3]),
            "cuadrante": txt(t[4]),
            "tipo": txt(t[6]).upper(),
            "lh": num(t[25]),
            "li": num(t[26]),
            "alt": num(t[28]),
            "material": txt(a[8]),
            "dn": txt(a[9]),
            "topo_obs": txt(t[11]),
            "et": {
                "trazo": {"e": estado(t[8]), "f": fecha(t[9]), "p": txt(t[10]), "v": fecha(t[12]), "lib": txt(t[29]).upper()},
                "exc": {"e": estado(m[20]), "f": fecha(m[21]), "p": txt(m[23]), "v": fecha(m[24]), "lib": txt(m[22]).upper(),
                        "suelo": " + ".join(x for x in (txt(m[8]), txt(m[14])) if x), "h": num(m[12]),
                        **terreno(m)},
                "den": {"e": estado(m[27]), "f": fecha(m[28]), "p": txt(m[31]), "v": fecha(m[32]), "res": num(m[29])},
                "rel": {"e": estado(m[33]), "f": "", "p": txt(m[34]), "v": fecha(m[35])},
                "ins": {"e": estado(a[12]), "f": fecha(a[13]), "p": txt(a[15]), "v": fecha(a[16]), "lib": txt(a[14]).upper(),
                        "long": num(a[10])},
                "pza": {"e": estado(a[18]), "f": fecha(a[19]), "p": txt(a[20]), "v": fecha(a[21]), "lib": txt(a[17]).upper()},
                "pzt": {"e": estado(a[22]), "f": fecha(a[23]), "p": txt(a[24]), "v": fecha(a[25])},
                "des": {"e": estado(a[26]), "f": fecha(a[27]), "p": txt(a[29]), "v": fecha(a[30]), "long": num(a[28])},
            },
            "obs_ms": " ".join(x for x in (txt(m[25]), txt(m[36])) if x),
            "obs_alc": txt(a[11]),
        })
    # Enlace directo al PDF de cada protocolo: solo carpetas compartidas con "cualquiera con el vínculo" y con su id en el .tsv
    compartida = carpeta_compartida(entrada)
    carpetas = {"REDES": ("r", compartida, "pdf_ids.tsv"),
                "DENSIDAD Y RELLENO": ("d", ENLACE_DENSIDAD_RELLENO, "pdf_ids_dyr.tsv")}
    aqui = os.path.dirname(os.path.abspath(__file__))
    ids = {}
    for nombre, (clave, _, archivo) in carpetas.items():
        ids[nombre] = {}
        try:
            with open(os.path.join(aqui, archivo), encoding="utf-8") as f:
                for linea in f:
                    partes = linea.rstrip("\n").split("\t")
                    if len(partes) == 2 and re.fullmatch(r"[0-9a-f]{32}", partes[1]):
                        ids[nombre][partes[0].lower()] = partes[1]
        except FileNotFoundError:
            pass

    def buscar(carpeta, archivo):
        tabla = ids.get(carpeta, {})
        a = archivo.lower()
        if a in tabla:
            return tabla[a]
        base = a[:-4]  # PDF con dos protocolos, p. ej. "DN-PRO-0001 Y DN-PRO-0002.pdf"
        for n, pid in tabla.items():
            if base in [x.strip() for x in n[:-4].split(" y ")]:
                return pid
        return None

    HL = {"ms": hipervinculos(entrada, "MECANICA DE SUELOS"), "alc": hipervinculos(entrada, "ALCANTARILLADO")}
    COLS = {"exc": ("ms", "AO", M), "den": ("ms", "AP", M), "rel": ("ms", "AQ", M),
            "ins": ("alc", "AG", A), "pza": ("alc", "AH", A), "pzt": ("alc", "AI", A), "des": ("alc", "AJ", A)}
    faltan, con_pdf = set(), 0
    for i, tr in enumerate(tramos):
        for k, s in tr["et"].items():
            if not s.get("p"):
                continue
            # 1) el hipervínculo de la celda "VER PROTOCOLO" del Excel; 2) si no hay o no se encuentra,
            #    el N° de protocolo + ".pdf" en la carpeta de esa etapa
            refs = []
            if k != "trazo":
                hoja, col, filas_h = COLS[k]
                r = HL[hoja].get((col, filas_h[i][-1]))
                if r:
                    refs.append((r[0].upper(), r[1]))
            nombre = re.sub(r'[\\/:*?"<>|]', "", s["p"]).strip() + ".pdf"
            refs.append(("DENSIDAD Y RELLENO" if k in ("den", "rel") else "REDES", nombre))
            pid = None
            for carpeta, archivo in refs:
                if carpeta in carpetas and carpetas[carpeta][1]:
                    pid = buscar(carpeta, archivo)
                    if pid:
                        s["u"] = carpetas[carpeta][0] + ":" + pid
                        con_pdf += 1
                        break
            if not pid:
                carpeta, archivo = next(((c, a) for c, a in refs if c in carpetas), refs[-1])
                faltan.add(carpeta + "/" + archivo)
    with open(os.path.join(aqui, "pdf_faltantes.txt"), "w", encoding="utf-8") as f:
        f.write("".join(n + "\n" for n in sorted(faltan)))
    pdf_url = {clave: enlace_pdf(enl) for clave, enl, _ in carpetas.values() if enlace_pdf(enl)}
    dashboards = {
        "topo": leer_dashboard(wb, "DASHBOARD TOPOGRAFÍA"),
        "ms": leer_dashboard(wb, "DASHBOARD MECANICA DE SUELOS"),
        "alc": leer_dashboard(wb, "DASHBOARD ALCANTARILLADO"),
    }
    if "DASHBOARD BUZONES" in wb.sheetnames:
        dashboards["bz"] = leer_dashboard(wb, "DASHBOARD BUZONES")
    buzones = leer_buzones(wb)
    dom, msg_dom = leer_domiciliarias(archivo_dom, salida)
    datos = {"actualizado": datetime.now(timezone.utc).isoformat(timespec="seconds"), "carpeta_protocolos": compartida, "pdf_url": pdf_url,
             "dashboards": dashboards, "tramos": tramos, "buzones": buzones}
    if dom:
        datos["domiciliarias"] = dom
    contenido = json.dumps(datos, ensure_ascii=False, separators=(",", ":"))  # si falla, no toca datos.json
    with open(salida, "w", encoding="utf-8") as f:
        f.write(contenido)
    print("OK", len(tramos), "tramos")
    print("Buzones:", len(buzones))
    print(f"PDF enlazados: {con_pdf}; PDF sin id en pdf_ids.tsv / pdf_ids_dyr.tsv: {len(faltan)} (ver pdf_faltantes.txt)")
    print("Domiciliarias:", msg_dom)


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else None)
