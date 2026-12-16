# Embebe en el tablero las Novedades de Calidad del formulario de hallazgos PT-MP.
# Misma logica que novParseHallazgos del tablero:
#  - del historico (NOVEDADES_DATA ya embebido) se dejan solo las fechas <= CORTE (2026-12-06);
#  - de los hallazgos solo fechas > CORTE; se reemplazan los hallazgos embebidos dentro del rango Desde-Hasta del archivo.
# Uso: python -I scripts/build_novedades_hallazgos.py <hallazgos.xlsx> <tablero.html> [novedades_extract.json]
# (el 3er argumento, opcional, reemplaza el historico embebido por el que genera scripts/extract_novedades.py)
import sys, json, re, unicodedata, datetime, openpyxl
hall_xlsx, html = sys.argv[1:3]
CORTE = "2026-12-06"

def norm(s):
    if s is None: return ""
    s = unicodedata.normalize("NFD", str(s))
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    return re.sub(r"\s+", " ", s.lower().strip())

def parse_fecha(v):
    if isinstance(v, datetime.datetime): return v.date()
    if isinstance(v, datetime.date): return v
    s = str(v or "").strip()
    m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m: return datetime.date(int(m[1]), int(m[2]), int(m[3]))
    m = re.match(r"^(\d{1,2})[/-](\d{1,2})[/-](\d{4})", s)
    if m: return datetime.date(int(m[3]), int(m[2]), int(m[1]))
    return None

# ── hallazgos ──
wb = openpyxl.load_workbook(hall_xlsx, read_only=True, data_only=True)
rows, h = None, -1
for ws in wb.worksheets:
    rs = [list(r) for r in ws.iter_rows(values_only=True)]
    for i, r in enumerate(rs[:10]):
        n = [norm(c) for c in r]
        if "enviado" in n and "sede" in n and "reporte" in n:
            rows, h = rs, i; break
    if rows: break
if rows is None: raise SystemExit("No se encontro la hoja de hallazgos")
H = [norm(c) for c in rows[h]]
ci = lambda n: H.index(n) if n in H else -1
cCod, cEnv, cSede, cRep, cEst = ci("codigo"), ci("enviado"), ci("sede"), ci("reporte"), ci("estado")
new = []
for r in rows[h+1:]:
    if not r or r[cRep] is None: continue
    f = parse_fecha(r[cEnv])
    if not f: continue
    iso = f.isoformat()
    if iso <= CORTE: continue
    o = {}
    for p in re.split(r"\s+·\s+", str(r[cRep])):
        k = p.find(":")
        if k < 0: continue
        key = re.sub(r"^[^a-z0-9]+", "", norm(p[:k])); val = p[k+1:].strip()
        if key.startswith("este hallazgo es considerado"): o["tipo"] = val
        elif key.startswith("cual es la categoria"): o["cat"] = val
        elif re.match(r"^(pt|mp)\s*-", key): o["prod"] = val
        elif key.startswith("cual fue la novedad"): o["nov"] = val
        elif key.startswith("cual es la cantidad"): o["cant"] = val
        elif key.startswith("tipo de medida"): o["um"] = val
        elif key.startswith("lote"): o["lote"] = val
        elif key.startswith("fecha de vencimiento"): o["venc"] = val
        elif key.startswith("observaciones"): o["obs"] = val
    if not o.get("prod") or not o.get("nov"): continue
    try: cant = float(re.sub(r"\s", "", str(o.get("cant", ""))).replace(",", "."))
    except ValueError: cant = 0
    if cant == int(cant): cant = int(cant)
    cat = o.get("cat", "").strip().lower()
    clasif = "MP" if cat.startswith("mp") else "PT" if cat.startswith("pt") else ""
    sede = str(r[cSede]).strip() if r[cSede] is not None else ""
    new.append([iso, o["prod"], o.get("um", ""), o.get("lote", ""), o["nov"], cant, sede, clasif, None, "", "H",
                str(r[cCod]).strip() if cCod >= 0 and r[cCod] is not None else "", o.get("tipo", ""),
                str(r[cEst]).strip() if cEst >= 0 and r[cEst] is not None else "", sede, o.get("obs", ""), o.get("venc", "")])
desde = hasta = None
for ws in wb.worksheets:
    for r in ws.iter_rows(values_only=True):
        if not r or len(r) < 2: continue
        d = parse_fecha(r[1])
        if d and norm(r[0]) == "desde": desde = d.isoformat()
        if d and norm(r[0]) == "hasta": hasta = d.isoformat()
for x in new:
    if not desde or x[0] < desde: desde = x[0]
    if not hasta or x[0] > hasta: hasta = x[0]

# ── escribir en el tablero ──
c = open(html, encoding="utf-8").read()
i = c.find("var NOVEDADES_DATA="); j = c.find("\n", i)
old = json.loads(c[i+19:j].rstrip()[:-1])
if len(sys.argv) > 3:  # historico nuevo: salida de scripts/extract_novedades.py (novedades_extract.json)
    old = [d for d in old if len(d) > 10 and d[10] == "H"] + json.load(open(sys.argv[3], encoding="utf-8"))
hist = [d for d in old if not (len(d) > 10 and d[10] == "H") and d[0] and d[0] <= CORTE]
oldH = [d for d in old if len(d) > 10 and d[10] == "H" and d[0] > CORTE and not (desde <= d[0] <= hasta)]
porcod = {}
sincod = []
for d in oldH + new:
    if d[11]: porcod[d[11]] = d
    else: sincod.append(d)
allrows = sorted(hist + list(porcod.values()) + sincod, key=lambda d: d[0])
for d in allrows:
    if len(d) > 8: d[8] = None  # la semana la calcula el navegador
c = c[:i] + "var NOVEDADES_DATA=" + json.dumps(allrows, ensure_ascii=False, separators=(",", ":")) + ";" + c[j:]
open(html, "w", encoding="utf-8").write(c)
print("historico (<= %s): %d | hallazgos nuevos %d (%s a %s) | hallazgos conservados %d | total %d"
      % (CORTE, len(hist), len(new), desde, hasta, len(oldH), len(allrows)))
