# Arma ENVIOS_DATA (Envios a PDV vs Pedidos) desde "dif picking.xlsx" (Siesa, formato con "Bodega entrada"),
# con la misma logica que actualizarParsePedidosSiesa del tablero. Las filas ya embebidas fuera del rango
# de fechas del archivo se conservan; las de dentro del rango se reemplazan.
# Uso: python -I scripts/build_envios_dif_picking.py <xlsx> <html> <salida.json>
import sys, json, re, datetime, openpyxl
xlsx, html, out = sys.argv[1:4]
MESES = ["","enero","febrero","marzo","abril","mayo","junio","julio","agosto","septiembre","octubre","noviembre","diciembre"]
RE_AN = re.compile(r"anulad[oa]s?|anulaci[oó]n|cancelad[oa]s?", re.I)
c = open(html, encoding="utf-8").read()
i = c.find("let ENVIOS_DATA="); j = c.find("\n", i)
old = json.loads(c[i+16:j].rstrip()[:-1])
desc_por_ref = {d[4]: d[5] for d in old if d[4] and d[5]}
def n(v):
    try: v = float(v or 0)
    except: v = 0.0
    return int(v) if v == int(v) else v
wb = openpyxl.load_workbook(xlsx, read_only=True, data_only=True)
ws = wb.worksheets[0]
rows = ws.iter_rows(values_only=True)
hdr = [str(x or "").strip().lower() for x in next(rows)]
col = lambda k: hdr.index(k) if k in hdr else -1
iRes, iDesc, iItem = col("item resumen"), col("desc. item"), col("item")
iEst = col("estado movto.") if col("estado movto.") >= 0 else next(k for k, h in enumerate(hdr) if h.startswith("estado"))
iUM, iComp, iCons, iPend, iF, iBod = col("u.m."), col("cant. comprometida"), col("cant. consumida"), col("cant. pendiente"), col("fecha docto"), col("bodega entrada")
new = []
for r in rows:
    if not r: continue
    if str(r[iEst] or "").strip().lower() != "cumplida": continue
    if any(isinstance(x, str) and RE_AN.search(x) for x in r): continue
    f = r[iF]
    if isinstance(f, datetime.datetime): f = f.date()
    if not isinstance(f, datetime.date): continue
    m = re.search(r"(\d+)", str(r[iBod] if r[iBod] is not None else ""))
    pdv = m.group(1).zfill(3) if m else ""
    ref = str(r[iRes]).strip().split()[0] if r[iRes] is not None and str(r[iRes]).strip() else ""
    if not pdv or not ref: continue
    desc = desc_por_ref.get(ref) or ((str(r[iDesc]).strip() if r[iDesc] is not None else "") + " (" + ref + ")")
    comp = n(r[iComp]) if iComp >= 0 else 0
    cons, pend = n(r[iCons]), n(r[iPend])
    item = r[iItem] if iItem >= 0 else None
    if isinstance(item, float) and item == int(item): item = int(item)
    new.append([pdv, f.year, MESES[f.month], f.isoformat(), ref, desc, n(cons + pend + comp), cons, pend, comp,
                None, None, None, (str(r[iUM]).strip() if r[iUM] is not None else None), item, "PV" + pdv])
desde = min(x[3] for x in new); hasta = max(x[3] for x in new)
# Solo lo que la pestana muestra (mismo filtro que ENVIOS_BASE): sin 097/101/099 y solo referencias de Compras
def es_compras(ref):
    return ref in ("PT0110", "PT0111") or ref[:2].upper() in ("MP", "AC", "EE", "PP", "MJ", "GM")
total_archivo = len(new)
new = [x for x in new if x[0] not in ("097", "101", "099") and es_compras(x[4])]
print("lineas cumplidas del archivo", total_archivo, "-> de Compras en PDV", len(new))
keep = [d[:16] for d in old if not (desde <= d[3] <= hasta)]
allrows = keep + new
s = json.dumps(allrows, ensure_ascii=False, separators=(",", ":"))
open(out, "w", encoding="utf-8").write(s)
print("nuevas", len(new), "conservadas", len(keep), "desde", desde, "hasta", hasta, "MB", round(len(s.encode())/1048576, 1))
import collections
print("por pdv (top)", collections.Counter(x[0] for x in new).most_common(6))
print("097/101/099:", sum(1 for x in new if x[0] in ("097","101","099")))
