"""
Lee capturas de pantalla de Strava (iPhone, en inglés) con OCR LOCAL y actualiza
tu libro Strava_actividades.xlsx:

  * Hoja "Running": inserta la actividad en su lugar por fecha (la más nueva queda
    en la fila 2, como espera la hoja Progress) y ajusta los hipervínculos.
  * Hoja "Best Marks": actualiza la fila de la distancia si batiste la marca guardada.

El resto del libro (gráficos, imágenes, fórmulas, formatos) queda intacto: el
script edita el XML del .xlsx directamente en vez de regrabarlo con openpyxl.
Antes de escribir deja una copia  <archivo>_respaldo.xlsx.

INSTALACIÓN (una sola vez)
    Tesseract:  Windows: instalador UB-Mannheim | Mac: brew install tesseract
                Linux/WSL: sudo apt install tesseract-ocr
    Python:     pip install pytesseract opencv-python-headless lxml

USO  (cierra el Excel antes de ejecutar)
    python strava_a_excel.py IMG_1328.png IMG_1329.png
    python strava_a_excel.py capturas/ --una-por-imagen
    --xlsx RUTA.xlsx      (por defecto Strava_actividades.xlsx)
    --fecha 2026-12-17    fecha real si la captura dice "Today"/"Yesterday"
    --tesseract RUTA      si Tesseract no está en el PATH (solo Windows nativo)
    --sin-respaldo        no crear la copia de seguridad
"""
import argparse
import posixpath
import re
import shutil
import sys
import zipfile
from datetime import date, datetime, timedelta
from pathlib import Path

import cv2
import pytesseract
from lxml import etree

EXTENSIONES = {".png", ".jpg", ".jpeg", ".webp"}

# =============================================================================
# 1. OCR
# =============================================================================
def preparar(gris, invertir, factor=3, umbral=True):
    c = cv2.resize(gris, None, fx=factor, fy=factor, interpolation=cv2.INTER_CUBIC)
    if invertir:
        c = 255 - c
    if umbral:
        c = cv2.GaussianBlur(c, (3, 3), 0)
        _, c = cv2.threshold(c, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
    return cv2.copyMakeBorder(c, 20, 20, 20, 20, cv2.BORDER_CONSTANT, value=255)


def leer_lineas(gris):
    """Devuelve (líneas de texto de arriba a abajo, tema_oscuro, datos_ocr)."""
    H, W = gris.shape
    invertir = gris.mean() < 128  # tema oscuro de Strava
    d = pytesseract.image_to_data(preparar(gris, invertir, 2), config="--psm 6",
                                  output_type=pytesseract.Output.DICT)
    cajas = {}
    for i, t in enumerate(d["text"]):
        if not t.strip() or float(d["conf"][i]) < 0:
            continue
        k = (d["block_num"][i], d["par_num"][i], d["line_num"][i])
        top, bot = (d["top"][i] - 20) / 2, (d["top"][i] - 20 + d["height"][i]) / 2
        b = cajas.setdefault(k, [top, d["left"][i], [], bot])
        b[0], b[3] = min(b[0], top), max(b[3], bot)
        b[2].append(t)
    lineas = []
    for top, left, palabras, bot in sorted(cajas.values(), key=lambda b: (b[0], b[1])):
        texto = " ".join(palabras)
        if re.search(r"/\s*km", texto):  # línea de esfuerzo: relee la insignia verde (-1m28s, -37s)
            zona = gris[max(0, int(top) - 8):min(H, int(bot) + 8), int(W * 0.72):]
            for factor in (3, 5):  # insignia verde: mejor SIN binarizar
                b = pytesseract.image_to_string(
                    preparar(zona, invertir, factor, umbral=False),
                    config="--psm 7 -c tessedit_char_whitelist=0123456789ms").strip()
                if re.fullmatch(r"\d+m\d+s|\d+s", b):
                    texto = re.sub(r"(/\s*km).*", r"\1", texto) + " " + b
                    break
        lineas.append(texto)
    return lineas, invertir, d


def leer_parciales(gris, invertir, d):
    """Tabla 'Splits': lee SOLO la columna Pace (dígitos y ':'); el km es el orden."""
    H, W = gris.shape
    y_km = x_pace = None
    for i, t in enumerate(d["text"]):
        if t.strip() == "Km" and (d["top"][i] - 20) / 2 > H * 0.5:
            y_km = (d["top"][i] - 20 + d["height"][i]) / 2
        if t.strip() == "Pace" and (d["top"][i] - 20) / 2 > H * 0.5:
            x_pace = (d["left"][i] - 20) / 2
    if y_km is None:
        return []
    x1 = int(x_pace + 95) if x_pace else int(W * 0.22)
    zona = gris[int(y_km) + 15:H, 0:x1]
    for factor in (3, 2, 4):
        txt = pytesseract.image_to_string(
            preparar(zona, invertir, factor),
            config="--psm 6 -c tessedit_char_whitelist=0123456789:")
        filas = [re.match(r"^\s*(\d{1,3})\s+(\d{1,2}:\d{2})\s*$", ln) for ln in txt.splitlines() if ln.strip()]
        if filas and all(filas) and [int(m.group(1)) for m in filas] == list(range(1, len(filas) + 1)):
            return [m.group(2) for m in filas]
    return []


# =============================================================================
# 2. Interpretación del texto
# =============================================================================
ETIQUETAS = ["Distance", "Avg Pace", "Moving Time", "Elapsed Time", "Elevation Gain",
             "Calories", "Max Elevation", "Avg Heart Rate", "Max Heart Rate", "Avg Cadence"]
CLAVE_ETIQ = {"Distance": "distancia_km", "Avg Pace": "ritmo_promedio",
              "Moving Time": "tiempo_movimiento", "Elevation Gain": "desnivel_m",
              "Calories": "calorias", "Max Elevation": "elevacion_max_m"}
ETIQ_RE = "|".join(re.escape(e) for e in ETIQUETAS)
NOMBRE_ESFUERZO = re.compile(r"^(?:1/2 mile|1 mile|2 mile|\d+K|\d+ ?km|\d+ ?m|Half-Marathon|Marathon)$", re.I)


def resolver_fecha(txt, hoy):
    t = txt.lower()
    if t in ("today", "hoy"):
        return hoy
    if t in ("yesterday", "ayer"):
        return hoy - timedelta(days=1)
    for fmt in ("%B %d, %Y", "%b %d, %Y", "%d %B %Y"):
        try:
            return datetime.strptime(txt, fmt).date()
        except ValueError:
            pass
    return None


def hora_24(h, ampm):
    hh, mm = h.split(":")
    hh = int(hh) % 12 + (12 if ampm.upper() == "PM" else 0)
    return f"{hh:02d}:{mm}"


def interpretar(lineas, parciales, hoy):
    r = {}
    texto = "\n".join(lineas)

    # --- cabecera: atleta, fecha, hora, lugar, título --------------------------
    for i, ln in enumerate(lineas):
        m = re.search(r"(Today|Yesterday|Hoy|Ayer|[A-Z][a-z]+ \d{1,2}, \d{4})\s+(?:at|a las)\s+"
                      r"(\d{1,2}:\d{2})\s*([AP]M)\s*[·•\-–.,]*\s*(.*)", ln, re.I)
        if m:
            f = resolver_fecha(m.group(1), hoy)
            r["fecha"] = f.isoformat() if f else None
            r["hora"] = hora_24(m.group(2), m.group(3))
            r["ubicacion"] = m.group(4).strip() or None
            if i > 0:
                r["atleta"] = re.sub(r"[^\w\sÁÉÍÓÚÜÑáéíóúüñ.'-]", "", lineas[i - 1]).strip()
            for sig in lineas[i + 1:i + 6]:
                letras = len(re.findall(r"[A-Za-zÁÉÍÓÚáéíóúñÑ]", sig))
                if letras >= 4 and letras >= 0.6 * len(sig.strip()) and "ever" not in sig.lower() \
                        and not re.search(ETIQ_RE, sig, re.I):
                    r["nombre"] = sig.strip()
                    break
            break

    # --- cuadrícula de estadísticas (etiquetas arriba, valores abajo) ----------
    patron_etq = "|".join(re.escape(e) for e in ETIQUETAS)
    for i, ln in enumerate(lineas[:-1]):
        etqs = re.findall(patron_etq, ln, re.I)
        if not etqs:
            continue
        vals = re.findall(r"\d+(?:[:.,]\d+)*\s*(?:/km|km|Cal|bpm|spm|m\b)?", lineas[i + 1])
        for e, v in zip(etqs, vals):
            k = CLAVE_ETIQ.get(next((x for x in CLAVE_ETIQ if x.lower() == e.lower()), None))
            if not k:
                continue
            num = re.match(r"\d+(?:[:.,]\d+)*", v).group(0)
            if k in ("distancia_km",):
                r[k] = float(num.replace(",", "."))
            elif k in ("desnivel_m", "elevacion_max_m", "calorias"):
                r[k] = int(float(num.replace(",", ".")))
            else:
                r[k] = num

    # --- conteo de logros ("Best Efforts 6 / Achievements 4") ---------------------
    for i, ln in enumerate(lineas[:-1]):
        if "achievements" in ln.lower():
            nums = re.findall(r"\b\d+\b", lineas[i + 1])
            if len(nums) >= 2:
                r["logros_n"] = int(nums[1])
            break

    # --- mejores esfuerzos ----------------------------------------------------
    esfuerzos, prs, estructurados = [], [], []
    for i, ln in enumerate(lineas):
        if NOMBRE_ESFUERZO.match(ln.strip()) and i + 1 < len(lineas):
            m = re.search(r"(\d{1,2}:\d{2}(?::\d{2})?)\s+(\d:\d{2})\s*/\s*km(?:\s+(\d+m\d+s|\d+s))?",
                          lineas[i + 1])
            if not m:
                continue
            nombre = ln.strip()
            rank, ambito = None, None
            if i + 2 < len(lineas):
                sl = lineas[i + 2]
                mm = re.search(r"(\d)(?:st|nd|rd|th)\s+best of (all-?time|\d{4})", sl, re.I)
                if mm:
                    rank, ambito = int(mm.group(1)), mm.group(2).lower()
                else:
                    mm = re.search(r"best of (all-?time|\d{4})", sl, re.I)
                    if mm:
                        rank, ambito = 1, mm.group(1).lower()
            es_pr = rank == 1 and ambito is not None and ambito.startswith("all")
            if es_pr:
                prs.append(nombre)
            estado = ""
            if rank:
                estado = ("PR histórico" if es_pr else
                          f"{rank}.º mejor de {'todos los tiempos' if ambito.startswith('all') else ambito}")
            delta = m.group(3) or ""
            estructurados.append({"nombre": nombre, "tiempo": m.group(1), "ritmo": m.group(2),
                                  "rank": rank, "ambito": ambito, "delta": delta})
            extra = ", ".join(x for x in (estado, f"-{delta}" if delta else "") if x)
            esfuerzos.append(f"{nombre} {m.group(1)} ({m.group(2)}/km{', ' + extra if extra else ''})")
    if esfuerzos:
        r["mejores_esfuerzos"] = "; ".join(esfuerzos)
        r["_esf"] = estructurados

    # --- logros: PR de los esfuerzos + etiquetas del mapa / banner ---------------
    def norm(d):
        d = re.sub(r"\s+", " ", d).strip()
        return re.sub(r"(?i)miles", "mile", d).replace(" K", "K")
    dists = [norm(x) for x in prs]
    dists += [norm(x) for x in re.findall(r"F\w*stest\s+(\d+\s*K|\d+\s*miles?)", texto, re.I)]
    dists += [norm(x) for x in re.findall(r"(\d+\s*K)\s+ever", texto, re.I)]
    unicos = []
    for x in dists:
        if x.lower() not in [u.lower() for u in unicos]:
            unicos.append(x)
    if unicos:
        r["_prs"] = unicos

    if parciales:
        r["parciales"] = " | ".join(parciales)
    return r


def procesar_imagen(ruta: Path, hoy: date) -> dict:
    gris = cv2.imread(str(ruta), cv2.IMREAD_GRAYSCALE)
    if gris is None:
        raise ValueError(f"No pude abrir {ruta}")
    lineas, invertir, datos = leer_lineas(gris)
    return interpretar(lineas, leer_parciales(gris, invertir, datos), hoy)


def combinar(partes: list[dict]) -> dict:
    """Une los datos de varias capturas de la misma carrera."""
    out = {}
    for p in partes:
        for k, v in p.items():
            if v in (None, "", []):
                continue
            if k == "_prs":
                for x in v:
                    if x.lower() not in [u.lower() for u in out.setdefault("_prs", [])]:
                        out["_prs"].append(x)
            elif k == "_esf":
                for e in v:
                    if e["nombre"] not in [u["nombre"] for u in out.setdefault("_esf", [])]:
                        out["_esf"].append(e)
            else:
                out.setdefault(k, v)
    return out


# =============================================================================
# 3. Edición directa del .xlsx (XML) — no toca gráficos, imágenes ni otras hojas
# =============================================================================
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
EPOCA = date(1899, 12, 30)
TOKEN = re.compile(r"(?<![A-Za-z0-9_.])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\w(])")


def q(tag):
    return f"{{{NS}}}{tag}"


def col2n(c):
    n = 0
    for ch in c:
        n = n * 26 + ord(ch) - 64
    return n


def n2col(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def dividir_ref(ref):
    m = re.match(r"^([A-Z]+)(\d+)$", ref)
    return m.group(1), int(m.group(2))


def shift_texto(texto, fn):
    """Aplica fn(col_n, fila, col_abs, fila_abs) -> (col_n, fila) a cada referencia A1."""
    def rep(m):
        c, f = fn(col2n(m.group(2)), int(m.group(4)), m.group(1), m.group(3))
        return f"{m.group(1)}{n2col(c)}{m.group(3)}{f}"
    return TOKEN.sub(rep, texto)


def mapa_hojas(files):
    wb = etree.fromstring(files["xl/workbook.xml"])
    rels = etree.fromstring(files["xl/_rels/workbook.xml.rels"])
    destino = {r.get("Id"): r.get("Target") for r in rels}
    out = {}
    for sh in wb.find(q("sheets")):
        t = destino[sh.get(f"{{{RNS}}}id")]
        out[sh.get("name")] = t.lstrip("/") if t.startswith("/") else posixpath.normpath("xl/" + t)
    return out


def serializar(root):
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


# ---------- utilidades de celdas ---------------------------------------------
def valor_num(row, col):
    for c in row:
        if re.match(rf"^{col}\d+$", c.get("r", "")):
            v = c.find(q("v"))
            if v is not None and c.get("t") in (None, "n"):
                try:
                    return float(v.text)
                except (TypeError, ValueError):
                    return None
    return None


def poner(c, valor=None, formula=None):
    """Vacía la celda (conservando estilo) y escribe número, texto o fórmula con valor en caché."""
    for h in list(c):
        c.remove(h)
    if "t" in c.attrib:
        del c.attrib["t"]
    if formula is not None:
        f = etree.SubElement(c, q("f"))
        f.text = formula
        if valor is not None:
            v = etree.SubElement(c, q("v"))
            if isinstance(valor, str):
                c.set("t", "str")
                v.text = valor
            else:
                v.text = repr(float(valor))
    elif isinstance(valor, str):
        c.set("t", "inlineStr")
        is_ = etree.SubElement(c, q("is"))
        t = etree.SubElement(is_, q("t"))
        t.text = valor
        if valor != valor.strip():
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    elif valor is not None:
        v = etree.SubElement(c, q("v"))
        v.text = repr(float(valor)) if isinstance(valor, float) else str(valor)


def expandir_compartidas(sheet_data):
    """Convierte fórmulas compartidas en fórmulas normales (necesario para mover filas)."""
    maestras = {}
    for c in sheet_data.iter(q("c")):
        f = c.find(q("f"))
        if f is not None and f.get("t") == "shared" and f.text:
            col, fila = dividir_ref(c.get("r"))
            maestras[f.get("si")] = (col2n(col), fila, f.text)
    for c in sheet_data.iter(q("c")):
        f = c.find(q("f"))
        if f is None or f.get("t") != "shared":
            continue
        mc, mf, texto = maestras[f.get("si")]
        col, fila = dividir_ref(c.get("r"))
        dc, dr = col2n(col) - mc, fila - mf
        f.text = shift_texto(
            texto, lambda cn, fn_, ca, fa: (cn if ca else cn + dc, fn_ if fa else fn_ + dr))
        for atr in ("t", "ref", "si"):
            f.attrib.pop(atr, None)


# ---------- hoja Running ----------------------------------------------------
def insertar_en_running(root, fila_nueva):
    """fila_nueva: dict columna->valor (A..U). Devuelve la fila donde quedó, o None si duplicada."""
    sd = root.find(q("sheetData"))
    expandir_compartidas(sd)
    filas = {int(r.get("r")): r for r in sd}
    datos = [(rn, valor_num(filas[rn], "A"), valor_num(filas[rn], "B") or 0.0, valor_num(filas[rn], "F"))
             for rn in sorted(filas) if rn >= 2 and valor_num(filas[rn], "A") is not None]
    nd, nb, nf = fila_nueva["A"], fila_nueva["B"], fila_nueva["F"]
    for rn, a, b, f in datos:
        if a == nd and abs(b - nb) < 1e-5 and f is not None and abs(f - nf) < 1e-9:
            return None
    ultimo = max(rn for rn, *_ in datos)
    p = next((rn for rn, a, b, _ in datos if (a, b) < (nd, nb)), ultimo + 1)
    plantilla = filas[p] if p <= ultimo else filas[ultimo]

    # 1) desplazar filas >= p (+1), sus celdas y las referencias dentro de fórmulas
    def mover(cn, f, ca, fa):
        return cn, (f + 1 if f >= p else f)
    for row in sd:
        rn = int(row.get("r"))
        if rn >= p:
            row.set("r", str(rn + 1))
        for c in row:
            col, fila = dividir_ref(c.get("r"))
            if fila >= p:
                c.set("r", f"{col}{fila + 1}")
            f = c.find(q("f"))
            if f is not None and f.text:
                f.text = shift_texto(f.text, mover)

    # 2) fila nueva con los estilos de la plantilla
    nueva = etree.Element(q("row"))
    for k, v in plantilla.attrib.items():
        if k != "r":
            nueva.set(k, v)
    nueva.set("r", str(p))
    for cp in plantilla:
        col, _ = dividir_ref(cp.get("r"))
        c = etree.SubElement(nueva, q("c"))
        c.set("r", f"{col}{p}")
        if cp.get("s"):
            c.set("s", cp.get("s"))
        v = fila_nueva.get(col)
        if col == "L":
            h = fila_nueva.get("H")
            poner(c, h if h is not None else "",
                  f'IF(H{p}<>"",H{p},IF(AND(F{p}<>"",G{p}<>""),F{p}*G{p},""))')
        elif col == "M":
            poner(c, (EPOCA + timedelta(days=int(nd))).year, f'IF(A{p}="","",YEAR(A{p}))')
        elif col == "N":
            poner(c, (EPOCA + timedelta(days=int(nd))).month, f'IF(A{p}="","",MONTH(A{p}))')
        elif v is not None:
            poner(c, v)
    idx = next((i for i, r in enumerate(sd) if int(r.get("r")) > p), len(sd))
    sd.insert(idx, nueva)

    # 3) hipervínculos de esta hoja y autofiltro
    hl = root.find(q("hyperlinks"))
    if hl is not None:
        for h in hl:
            col, fila = dividir_ref(h.get("ref"))
            if fila >= p:
                h.set("ref", f"{col}{fila + 1}")
    af = root.find(q("autoFilter"))
    if af is not None and af.get("ref"):
        af.set("ref", re.sub(r"(\$?[A-Z]+\$?)(\d+)$", lambda m: f"{m.group(1)}{int(m.group(2)) + 1}", af.get("ref")))
    return p


# ---------- hoja Best Marks -------------------------------------------------
KM = {"400m": 0.4, "1K": 1.0, "1/2 mile": 0.804672, "1 mile": 1.609344, "2 mile": 3.218688,
      "5K": 5.0, "10K": 10.0, "15K": 15.0, "10 mile": 16.09344}
ORD_M = {2: "segundo", 3: "tercer", 4: "cuarto", 5: "quinto"}


def a_seg(t):
    p = [int(x) for x in t.split(":")]
    return p[0] * 3600 + p[1] * 60 + p[2] if len(p) == 3 else p[0] * 60 + p[1]


def delta_txt(d, largo=False):
    if not d:
        return None
    m = re.fullmatch(r"(?:(\d+)m)?(\d+)s", d)
    mins, segs = m.group(1), m.group(2)
    if mins:
        return f"-{mins} {'min' if largo else 'm'} {segs} s"
    return f"-{segs} s"


def mensaje_strava(e):
    rank, amb = e["rank"], e["ambito"]
    if not rank:
        return None
    todos = amb.startswith("all")
    if rank == 1:
        return "Nuevo mejor de todos los tiempos (PR)" if todos else f"Nuevo mejor de {amb}"
    return f"Nuevo {ORD_M.get(rank, str(rank) + '.º')} mejor de {'todos los tiempos' if todos else amb}"


def actualizar_best_marks(root, esfuerzos, serial_fecha):
    sd = root.find(q("sheetData"))
    out = []
    for e in esfuerzos:
        km = KM.get(e["nombre"])
        fila = None
        for row in sd:
            c_km = valor_num(row, "C")
            if km is not None and c_km is not None and abs(c_km - km) < 1e-6 and int(row.get("r")) >= 3:
                fila = row
                break
        if fila is None:
            out.append(f"  – Best Marks: no hay fila para {e['nombre']}; no se agrega.")
            continue
        seg_nuevo = a_seg(e["tiempo"])
        viejo = valor_num(fila, "D")
        if viejo is not None and seg_nuevo >= round(viejo * 86400):
            out.append(f"  – Best Marks: {e['nombre']} {e['tiempo']} no mejora la marca guardada.")
            continue
        celdas = {dividir_ref(c.get("r"))[0]: c for c in fila}
        r = fila.get("r")
        for col, val in (("A", float(serial_fecha)), ("D", seg_nuevo / 86400),
                         ("F", delta_txt(e["delta"])), ("G", mensaje_strava(e))):
            if col not in celdas:
                celdas[col] = etree.SubElement(fila, q("c"))
                celdas[col].set("r", f"{col}{r}")
            poner(celdas[col], val)
        # reordenar celdas por columna
        for c in sorted(list(fila), key=lambda c: col2n(dividir_ref(c.get("r"))[0])):
            fila.remove(c)
            fila.append(c)
        out.append(f"  ✓ Best Marks: fila {r} ({e['nombre']}) actualizada a {e['tiempo']}.")
    return out


# ---------- armado de la fila de Running ------------------------------------
ES_NOMBRE = {"1/2 mile": "1/2 milla", "1 mile": "1 milla", "2 mile": "2 millas", "10 mile": "10 millas",
             "400m": "400 m"}


def texto_destacado(esfuerzos):
    partes = []
    for e in esfuerzos:
        if not e["rank"]:
            continue
        n = ES_NOMBRE.get(e["nombre"], e["nombre"])
        todos = e["ambito"].startswith("all")
        det = f"{e['tiempo']}, {e['ritmo']}/km" + (f", {delta_txt(e['delta'], True)}" if e["delta"] else "")
        if e["rank"] == 1 and todos:
            partes.append(f"PR: mejor {n} de todos los tiempos ({det})")
        else:
            ordinal = {1: "", 2: "2.º ", 3: "3.er "}.get(e["rank"], f"{e['rank']}.º ")
            ambito = "todos los tiempos" if todos else e["ambito"]
            partes.append(f"{ordinal}mejor {n} de {ambito} ({det})".lstrip())
    return "; ".join(partes) or None


def fila_running(act):
    f = datetime.strptime(act["fecha"], "%Y-%m-%d").date()
    hh, mm = map(int, act["hora"].split(":"))
    nombre = act.get("nombre") or ""
    tipo = ("Bicicleta" if re.search(r"ride|bici", nombre, re.I)
            else "Caminata" if re.search(r"walk|camin", nombre, re.I) else "Carrera")
    fila = {
        "A": float((f - EPOCA).days), "B": (hh * 60 + mm) / 1440, "C": tipo, "D": nombre or None,
        "E": (act.get("ubicacion") or "").split(",")[0].strip() or None,
        "F": act.get("distancia_km"),
        "G": a_seg(act["ritmo_promedio"]) / 86400 if act.get("ritmo_promedio") else None,
        "H": a_seg(act["tiempo_movimiento"]) / 86400 if act.get("tiempo_movimiento") else None,
        "I": act.get("desnivel_m"), "J": act.get("logros_n"),
        "K": texto_destacado(act.get("_esf", [])),
        "P": act.get("elevacion_max_m"), "S": act.get("calorias"),
    }
    return {k: v for k, v in fila.items() if v is not None}


def registrar(files, act):
    """Agrega la actividad a los bytes del libro (dict nombre->bytes). Devuelve líneas de informe."""
    hojas = mapa_hojas(files)
    for h in ("Running",):
        if h not in hojas:
            sys.exit(f'El libro no tiene la hoja "{h}".')
    informe = []

    ruta_run = hojas["Running"]
    root = etree.fromstring(files[ruta_run])
    p = insertar_en_running(root, fila_running(act))
    if p is None:
        return ["  – Ya estaba en la hoja Running (misma fecha, hora y distancia); se omite."]
    files[ruta_run] = serializar(root)
    informe.append(f"  ✓ Running: insertada en la fila {p}.")

    # hipervínculos de otras hojas que apuntan a filas de Running (p. ej. la galería "Capturas")
    def corregir_loc(m):
        loc = m.group(1)
        if "Running" not in loc:
            return m.group(0)
        pre, _, post = loc.partition("!")
        post = shift_texto(post, lambda cn, f, ca, fa: (cn, f + 1 if f >= p else f))
        return f'location="{pre}!{post}"'
    for nombre, ruta in hojas.items():
        if nombre == "Running":
            continue
        txt = files[ruta].decode("utf-8")
        nuevo = re.sub(r'location="([^"]*)"', corregir_loc, txt)
        if nuevo != txt:
            files[ruta] = nuevo.encode("utf-8")

    # filtro oculto, recálculo al abrir
    wbx = files["xl/workbook.xml"].decode("utf-8")
    wbx = re.sub(r"(Running!\$A\$1:\$U\$)(\d+)", lambda m: f"{m.group(1)}{int(m.group(2)) + 1}", wbx)
    wbx = re.sub(r"<calcPr[^>]*/>", '<calcPr fullCalcOnLoad="1"/>', wbx)
    files["xl/workbook.xml"] = wbx.encode("utf-8")

    if "Best Marks" in hojas and act.get("_esf"):
        rb = etree.fromstring(files[hojas["Best Marks"]])
        serial = (datetime.strptime(act["fecha"], "%Y-%m-%d").date() - EPOCA).days
        informe += actualizar_best_marks(rb, act["_esf"], serial)
        files[hojas["Best Marks"]] = serializar(rb)
    return informe


def leer_zip(ruta):
    with zipfile.ZipFile(ruta) as z:
        return [i for i in z.infolist()], {i.filename: z.read(i.filename) for i in z.infolist()}


def guardar_zip(ruta, infos, files):
    tmp = ruta.with_suffix(".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for i in infos:
            z.writestr(i.filename, files[i.filename])
    tmp.replace(ruta)


# =============================================================================
def reunir(entradas):
    rutas = []
    for e in entradas:
        p = Path(e)
        if p.is_dir():
            rutas += sorted(x for x in p.iterdir() if x.suffix.lower() in EXTENSIONES)
        elif p.is_file():
            rutas.append(p)
        else:
            sys.exit(f"No encontré: {e}")
    if not rutas:
        sys.exit("No se encontraron imágenes.")
    return rutas


def main():
    ap = argparse.ArgumentParser(description="Capturas de Strava -> Strava_actividades.xlsx (OCR local)")
    ap.add_argument("entradas", nargs="+")
    ap.add_argument("--xlsx", default="Strava_actividades.xlsx")
    ap.add_argument("--una-por-imagen", action="store_true")
    ap.add_argument("--fecha", help="YYYY-MM-DD (para capturas que dicen Today/Yesterday)")
    ap.add_argument("--tesseract", help="ruta a tesseract.exe si no lo encuentra")
    ap.add_argument("--sin-respaldo", action="store_true")
    a = ap.parse_args()

    if a.tesseract:
        pytesseract.pytesseract.tesseract_cmd = a.tesseract
    try:
        pytesseract.get_tesseract_version()
    except Exception:
        sys.exit("No encuentro Tesseract. Instálalo (ver instrucciones arriba) o usa --tesseract RUTA")

    ruta = Path(a.xlsx)
    if not ruta.exists():
        sys.exit(f"No existe {ruta}. Ponlo en esta carpeta o indica la ruta con --xlsx")

    hoy = datetime.strptime(a.fecha, "%Y-%m-%d").date() if a.fecha else date.today()
    imgs = reunir(a.entradas)
    grupos = [[i] for i in imgs] if a.una_por_imagen else [imgs]

    infos, files = leer_zip(ruta)
    n = 0
    for g in grupos:
        print("Procesando:", ", ".join(p.name for p in g))
        act = combinar([procesar_imagen(p, hoy) for p in g])
        if not act.get("distancia_km") or not act.get("fecha") or not act.get("hora"):
            print("  ✗ No pude leer fecha/hora/distancia; se omite (¿captura de Strava en inglés?)")
            continue
        print(f"    {act.get('nombre')} | {act['distancia_km']} km | {act.get('ritmo_promedio')} /km | "
              f"{act['fecha']} {act['hora']}")
        for linea in registrar(files, act):
            print(linea)
            n += linea.lstrip().startswith("✓ Running")

    if n:
        if not a.sin_respaldo:
            resp = ruta.with_name(ruta.stem + "_respaldo.xlsx")
            shutil.copy2(ruta, resp)
            print(f"\nRespaldo: {resp}")
        try:
            guardar_zip(ruta, infos, files)
        except PermissionError:
            sys.exit("No pude escribir el archivo: ciérralo en Excel y vuelve a ejecutar.")
    print(f"\nListo: {n} actividad(es) agregada(s) a {ruta}")


if __name__ == "__main__":
    main()