#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""medicoes.py - Le o DWG/DXF (layers TT-*) e produz o ficheiro Excel (.xls) de medicoes."""
from shapely.ops import nearest_points
import argparse, collections, json, math, os, re, subprocess, sys
import ezdxf
from ezdxf.enums import TextEntityAlignment
import shapely
from shapely import affinity
from shapely.geometry import LineString, Point, Polygon, box
from shapely.ops import polygonize, unary_union

# ======================================================================================= leitura DWG
READ_MJS = """import { LibreDwg, Dwg_File_Type } from "@mlightcad/libredwg-web";
import fs from "fs";
const buf = fs.readFileSync(process.argv[2]);
const lib = await LibreDwg.create();
const ptr = lib.dwg_read_data(buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength), Dwg_File_Type.DWG);
const db = lib.convert(ptr);
fs.writeFileSync(process.argv[3], JSON.stringify(db, (k, v) => typeof v === "bigint" ? Number(v) : v));
"""
FROZEN = getattr(sys, "frozen", False)
BASE = os.path.dirname(sys.executable) if FROZEN else os.path.dirname(os.path.abspath(__file__))
CACHE = os.path.join(__import__("tempfile").gettempdir(), "gerar_plantas_cache") if FROZEN else os.path.expanduser("~/.cache/gerar_plantas")
def load_entities(path):
    if path.lower().endswith(".json"):
        return json.load(open(path))["entities"]
    os.makedirs(CACHE, exist_ok=True)
    out = os.path.join(CACHE, os.path.basename(path) + ".json")
    if not os.path.exists(path): raise SystemExit(f"Ficheiro nao encontrado: {path}")
    if not os.path.exists(out) or os.path.getmtime(out) < os.path.getmtime(path):
        if FROZEN:      # node.exe e node_modules vao embutidos no executavel
            pasta = sys._MEIPASS; node = os.path.join(pasta, "node.exe")
        else:
            pasta = CACHE; node = "node"
            if not os.path.isdir(os.path.join(CACHE, "node_modules", "@mlightcad")):
                subprocess.run(["npm", "install", "@mlightcad/libredwg-web"], cwd=CACHE, check=True, stdout=subprocess.DEVNULL, shell=(os.name == "nt"))
        mjs = os.path.join(pasta, "read.mjs"); open(mjs, "w").write(READ_MJS)
        subprocess.run([node, mjs, os.path.abspath(path), out], cwd=pasta, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    return json.load(open(out))["entities"]

# ======================================================================================= respostas (perguntas ao utilizador)
RESP = {}; RESP_PATH = "respostas.json"
RING = ["N", "NE", "E", "SE", "S", "SO", "O", "NO"]
ALIAS = {"NW": "NO", "SW": "SO", "W": "O", "L": "E", "NORTE": "N", "SUL": "S", "ESTE": "E", "OESTE": "O"}
def norm_ori(s):
    s = str(s).upper().strip().replace("Ó", "O"); s = ALIAS.get(s, s); return s if s in RING else None
def ori_de(nx, ny, topo):           # orientacao (8) de uma normal exterior, dado a orientacao do "topo" do desenho
    k = int(round((90 - math.degrees(math.atan2(ny, nx))) / 45.0)) % 8
    return RING[(RING.index(topo) + k) % 8]
def guardar():
    try: json.dump(RESP, open(RESP_PATH, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    except Exception: pass
def perg(chave, texto, defeito=None, tipo="s", validos=None):
    if chave in RESP: return RESP[chave]
    while True:
        try: s = input(texto + (f" [{defeito}]" if defeito not in (None, "") else "") + ": ").strip().strip('"')
        except EOFError: raise SystemExit(f"Falta a resposta '{chave}' (execucao sem teclado).")
        if s == "":
            if defeito is None: continue
            v = defeito
        else:
            try: v = float(s.replace(",", ".")) if tipo == "f" else int(s) if tipo == "i" else s
            except ValueError: print("   valor invalido"); continue
        if tipo == "o":
            v = norm_ori(v)
            if v is None: print("   use N, NE, E, SE, S, SO, O ou NO"); continue
        if validos is not None and v not in validos: print("   opcoes:", validos); continue
        RESP[chave] = v; guardar(); return v


def _dist(a, b): return math.hypot(a[0] - b[0], a[1] - b[1])
def runs_de(src):
    """Agrupa troços (a, b, ori, chave) alinhados e a menos de 0.9 m numa 'parede'. Devolve lista de dict(ori, key, t0, t1, off, u, n, L)."""
    grupos = collections.defaultdict(list)
    for it in src:
        a_, b_, o_, key = it[:4]; pay = it[4] if len(it) > 4 else None
        Lg = _dist(a_, b_)
        if Lg < 1e-6: continue
        ux, uy = (b_[0] - a_[0]) / Lg, (b_[1] - a_[1]) / Lg
        if ux < -1e-9 or (abs(ux) < 1e-9 and uy < 0): ux, uy = -ux, -uy
        n_ = (-uy, ux); t0, t1 = sorted((a_[0] * ux + a_[1] * uy, b_[0] * ux + b_[1] * uy))
        grupos[(o_, key)].append(dict(t0=t0, t1=t1, off=a_[0] * n_[0] + a_[1] * n_[1], u=(ux, uy), n=n_, L=Lg, m=[pay]))
    runs = []
    for (o_, key), ss in grupos.items():
        ss.sort(key=lambda s_: (round(s_["off"] / 0.4), s_["t0"])); cur = None
        for s_ in ss:
            if cur and abs(s_["off"] - cur["off"]) <= 0.4 and s_["t0"] - cur["t1"] <= 0.9 and abs(s_["u"][0] - cur["u"][0]) < 0.05 and abs(s_["u"][1] - cur["u"][1]) < 0.05:
                cur["t1"] = max(cur["t1"], s_["t1"]); cur["L"] += s_["L"]; cur["m"] += s_["m"]
            else:
                if cur: runs.append(cur)
                cur = dict(s_, ori=o_, key=key)
        if cur: runs.append(cur)
    return runs


# ======================================================================================= leitura do desenho (layers TT-*)
def area_poly(pts):
    return abs(sum(pts[i][0] * pts[(i + 1) % len(pts)][1] - pts[(i + 1) % len(pts)][0] * pts[i][1] for i in range(len(pts)))) / 2

def _xd(xdata):
    d = {}
    for it in xdata or []:
        v = it.get("value") if isinstance(it, dict) else getattr(it, "value", None)
        if isinstance(v, str) and "=" in v: k, _, val = v.partition("="); d[k] = val
    return d

def _hatch_pts(e):
    """Contorno exterior de um HATCH (ezdxf): polilinhas e arestas de linhas encadeadas."""
    best = []
    try:
        for path in e.paths:
            pts = []
            if path.type.name == "POLYLINE_PATH" or hasattr(path, "vertices"): pts = [tuple(v[:2]) for v in path.vertices]
            else:
                for ed in path.edges:
                    if ed.type == "LineEdge": pts.append(tuple(ed.start)[:2])
                    elif ed.type == "ArcEdge":
                        c = ed.center; r = ed.radius; a0, a1 = math.radians(ed.start_angle), math.radians(ed.end_angle)
                        if a1 < a0: a1 += 2 * math.pi
                        pts += [(c[0] + r * math.cos(a0 + (a1 - a0) * t / 8), c[1] + r * math.sin(a0 + (a1 - a0) * t / 8)) for t in range(8)]
            if len(pts) >= 3 and (not best or area_poly(pts) > area_poly(best)): best = pts
    except Exception: pass
    return best

def ler_desenho(path):
    """Entidades normalizadas: dict(type L/P/T/H, layer, color, pts, closed, text, pos, xd). H = hatch (pts, ang, padrao)."""
    out = []
    if path.lower().endswith(".dxf"):
        doc = ezdxf.readfile(path)
        for e in doc.modelspace():
            t = e.dxftype(); ly = e.dxf.layer; co = e.dxf.get("color", 256)
            try: xd_ = _xd(e.get_xdata("TT"))
            except Exception: xd_ = {}
            if t == "LINE": out.append(dict(type="L", layer=ly, color=co, pts=[tuple(e.dxf.start)[:2], tuple(e.dxf.end)[:2]], closed=False, xd=xd_))
            elif t == "LWPOLYLINE": out.append(dict(type="P", layer=ly, color=co, pts=[tuple(p[:2]) for p in e.get_points()], closed=bool(e.closed), xd=xd_))
            elif t == "TEXT":
                p = e.dxf.align_point if e.dxf.halign or e.dxf.valign else e.dxf.insert
                out.append(dict(type="T", layer=ly, color=co, text=e.dxf.text.strip(), pos=(p[0], p[1]), xd=xd_))
            elif t == "MTEXT":
                p = e.dxf.insert; out.append(dict(type="T", layer=ly, color=co, text=e.plain_text().replace("\n", " ").strip(), pos=(p[0], p[1]), xd=xd_))
            elif t == "HATCH":
                pts = _hatch_pts(e)
                if len(pts) >= 3: out.append(dict(type="H", layer=ly, color=co, pts=pts, closed=True, ang=float(e.dxf.get("pattern_angle", 0) or 0), padrao=e.dxf.get("pattern_name", ""), xd=xd_))
        return out
    for e in load_entities(path):
        t = e["type"]; ly = e.get("layer", "0"); co = e.get("colorIndex", 256); xd_ = _xd(e.get("xdata"))
        if t == "LINE": out.append(dict(type="L", layer=ly, color=co, pts=[(e["startPoint"]["x"], e["startPoint"]["y"]), (e["endPoint"]["x"], e["endPoint"]["y"])], closed=False, xd=xd_))
        elif t == "LWPOLYLINE": out.append(dict(type="P", layer=ly, color=co, pts=[(v["x"], v["y"]) for v in e["vertices"]], closed=bool(e["flag"] & 512), xd=xd_))
        elif t == "POLYLINE" and e.get("vertices"): out.append(dict(type="P", layer=ly, color=co, pts=[(v["x"], v["y"]) for v in e["vertices"]], closed=bool(e.get("flag", 0) & 1), xd=xd_))
        elif t == "TEXT":
            p = e["endPoint"] if (e.get("halign") or e.get("valign")) else e["startPoint"]
            out.append(dict(type="T", layer=ly, color=co, text=e["text"].strip(), pos=(p["x"], p["y"]), xd=xd_))
        elif t == "MTEXT":
            p = e.get("insertionPoint") or e.get("startPoint")
            if p: out.append(dict(type="T", layer=ly, color=co, text=re.sub(r"\\[A-Za-z][^;]*;|[{}]", "", str(e.get("text", ""))).replace("\\P", " ").strip(), pos=(p["x"], p["y"]), xd=xd_))
        elif t == "HATCH":
            for pth in e.get("boundaryPaths") or e.get("definitionLines") and [] or []:
                try:
                    pts = [(v["x"], v["y"]) for v in (pth.get("vertices") or pth.get("polylineVertices") or [])]
                    if len(pts) >= 3: out.append(dict(type="H", layer=ly, color=co, pts=pts, closed=True, ang=float(e.get("patternAngle", 0) or 0), padrao=e.get("patternName", ""), xd=xd_)); break
                except Exception: pass
    return out

def comprimento(e): return sum(_dist(e["pts"][i + 1], e["pts"][i]) for i in range(len(e["pts"]) - 1)) + (_dist(e["pts"][0], e["pts"][-1]) if e["closed"] else 0)
LY = lambda e: str(e["layer"]).upper()
EXTENSO = {"N": "Norte", "NE": "Nordeste", "E": "Este", "SE": "Sudeste", "S": "Sul", "SO": "Sudoeste", "O": "Oeste", "NO": "Noroeste"}
OPC = ["Terr", "Cob", "Var", "Int", "Pav"]
def num_cod(c): m = re.search(r"(\d+)$", c); return int(m.group(1)) if m else 0
cen = lambda e: (sum(p[0] for p in e["pts"]) / len(e["pts"]), sum(p[1] for p in e["pts"]) / len(e["pts"]))

def medicoes():
    import xlwt
    from shapely.ops import nearest_points
    print("\n=== MEDICOES (a partir do DWG/DXF com layers TT-*) ===\n")
    fich = perg("dwg", "Ficheiro DWG (ou DXF) a medir (arraste-o para aqui)")
    ents = ler_desenho(fich)
    areas_pl = [e for e in ents if e["type"] == "P" and LY(e) == "TT-AREAS" and e["closed"] and len(e["pts"]) >= 3]
    if not areas_pl: raise SystemExit("Nao encontrei espacos (polilinhas fechadas no layer TT-Areas).")
    bbs = sorted([(min(p[0] for p in e["pts"]), min(p[1] for p in e["pts"]), max(p[0] for p in e["pts"]), max(p[1] for p in e["pts"])) for e in areas_pl])
    pisos = []
    for b_ in bbs:
        if pisos and b_[0] - pisos[-1]["b"][2] <= 8.0: pisos[-1]["b"] = (min(pisos[-1]["b"][0], b_[0]), min(pisos[-1]["b"][1], b_[1]), max(pisos[-1]["b"][2], b_[2]), max(pisos[-1]["b"][3], b_[3]))
        else: pisos.append(dict(b=b_))
    topo0 = perg("topo", "Orientacao da parede do TOPO do desenho (N, NE, E, SE, S, SO, O, NO)", "N", "o")
    def piso_de(x, y):
        for pf in pisos:
            if pf["b"][0] - 4 <= x <= pf["b"][2] + 4 and pf["b"][1] - 4 <= y <= pf["b"][3] + 4: return pf
    for i, pf in enumerate(pisos, 1):
        pf["i"] = i; pf["nome"] = f"PISO {perg(f'p{i}_nome', f'Piso {i} do desenho - nome/numero do piso', i - 1)}"; pf["topo"] = topo0
        pf["pd"] = perg(f"p{i}_pd", f"{pf['nome']} - pe-direito habitual (m) (cada espaco pode alterar)", 2.7, "f")
    # ---------------------------------------------------------------- 1.o passo: espacos
    for pf in pisos:
        pf["esp"] = []; pf["segs"] = []; pf["ext"] = []; pf["enu"] = []
        ae = [e for e in areas_pl if piso_de(*cen(e)) is pf]
        ae.sort(key=lambda e: (-round(Polygon(e["pts"]).centroid.y / 3.0), Polygon(e["pts"]).centroid.x))
        for j, e in enumerate(ae, 1):
            pg = Polygon(e["pts"]).buffer(0)
            tx = [t for t in ents if t["type"] == "T" and not re.match(r"^[\d.,]+$", t["text"]) and (LY(t) in ("0", "TT-AREAS") or t["xd"].get("ESP") == "nome") and pg.contains(Point(*t["pos"]))]
            tx.sort(key=lambda t: t["xd"].get("ESP") != "nome")
            nm = perg(f"e{pf['i']}_{j}_nome", f"{pf['nome']} - espaco {j} ({pg.area:.2f} m2) - nome", tx[0]["text"] if tx else f"ESPACO {j}")
            pdv = perg(f"e{pf['i']}_{j}_pd", f"{pf['nome']} - {nm} - pe-direito (m)", pf["pd"], "f")
            pf["esp"].append(dict(nome=nm, poly=pg, area=pg.area, pd=pdv))
        pf["union"] = unary_union([s["poly"] for s in pf["esp"]])
        print(f"  {pf['nome']}: {len(pf['esp'])} espacos, topo = {pf['topo']}")
    def esp_de(pf, p, perto=True):
        c = min(pf["esp"], key=lambda s: s["poly"].distance(Point(*p)), default=None); return c
    def ori_seg(pf, p, q):
        Lg = _dist(p, q) or 1.0; n = (-(q[1] - p[1]) / Lg, (q[0] - p[0]) / Lg); mx, my = (p[0] + q[0]) / 2, (p[1] + q[1]) / 2
        d1 = pf["union"].distance(Point(mx + n[0] * 0.8, my + n[1] * 0.8)); d2 = pf["union"].distance(Point(mx - n[0] * 0.8, my - n[1] * 0.8))
        if d2 > d1: n = (-n[0], -n[1])
        return ori_de(n[0], n[1], pf["topo"])
    # ---------------------------------------------------------------- elementos por layer
    solo_len = collections.defaultdict(float); polys = collections.defaultdict(list); vistos = set(); enu_pl = collections.defaultdict(list)
    for e in ents:
        if e["type"] in ("T", "L"): continue
        pf = piso_de(*cen(e)); ly = LY(e)
        if pf is None: continue
        if e["type"] == "P" and ly == "TT-EXT-P":
            for i in range(len(e["pts"]) - 1 + (1 if e["closed"] else 0)):
                a, b = e["pts"][i], e["pts"][(i + 1) % len(e["pts"])]; pf["ext"].append((a, b, ori_seg(pf, a, b), None)); pf["segs"].append((a, b))
        elif e["type"] == "P" and ly == "TT-ENU-P": enu_pl[pf["i"]].append(e)
        elif e["type"] == "P" and ly == "TT-ESR-P":
            if e["color"] == 4: solo_len[pf["nome"]] += comprimento(e)
        elif e["type"] in ("P", "H") and e["closed"] and len(e["pts"]) >= 3:
            m2 = re.match(r"TT-(EXT|ENU|ESR)-(PV|COB)$", ly)
            if m2:
                pg = Polygon(e["pts"]).buffer(0); k = (ly, round(pg.area, 1), round(pg.centroid.x, 1), round(pg.centroid.y, 1))
                if k in vistos: continue          # polilinha e hatch do mesmo contorno contam uma vez
                vistos.add(k); polys[(m2.group(1), m2.group(2), pf["nome"])].append((pg, e))
    # ---------------------------------------------------------------- ENU: reconhecer, confirmar nome e >0,7
    alto = set(); enu_nomes = []
    for pf in pisos:
        pf["enu_comp"] = []
        es = enu_pl.get(pf["i"], [])
        if es:
            U = unary_union([LineString(e["pts"]).buffer(0.8) for e in es])
            for k, comp in enumerate(U.geoms if U.geom_type == "MultiPolygon" else [U], 1):
                mem = [e for e in es if comp.contains(Point(*cen(e)))]
                nm0 = next((e["xd"]["ENU"] for e in mem if e["xd"].get("ENU")), "")
                if not nm0:
                    tx = [t for t in ents if t["type"] == "T" and not re.match(r"^[\d.,]+$", t["text"]) and LY(t) in ("0", "TT-AREAS") and comp.convex_hull.contains(Point(*t["pos"]))]
                    nm0 = tx[0]["text"] if tx else f"ENU{k}"
                nm = perg(f"enu_{pf['i']}_{k}_nome", f"{pf['nome']} - ENU reconhecido {k} (linhas azuis/amarelas) - nome", nm0).upper()
                hi = any(e["color"] == 2 for e in mem)
                if hi: alto.add(nm)
                pf["enu_comp"].append(dict(nome=nm, comp=comp, alto=hi)); enu_nomes.append(nm)
                for e in mem:
                    for i in range(len(e["pts"]) - 1 + (1 if e["closed"] else 0)):
                        a, b = e["pts"][i], e["pts"][(i + 1) % len(e["pts"])]; pf["enu"].append((a, b, ori_seg(pf, a, b), nm))
    extra = []
    for pos_, txt in (("abaixo", "abaixo"), ("acima", "acima")):
        s_ = str(perg(f"enu_{pos_}", f"Ha ENU's {txt} do piso (nao desenhados)? Nomes separados por virgulas (Enter = nao)", "nao")).strip()
        if s_.lower() not in ("nao", "n", "", "0"):
            for n_ in [x.strip().upper() for x in s_.split(",") if x.strip()]:
                if str(perg(f"enu_{pos_}_{n_}_alto", f"{n_} ({pos_}): ENU > 0,7 (amarelo)? s/n", "n")).lower().startswith("s"): alto.add(n_)
                extra.append((n_, pos_))
    def enu_proximo(pf, p, tol=2.5):
        c = [(x["comp"].distance(Point(*p)), x["nome"]) for x in pf["enu_comp"]]
        c = [t for t in c if t[0] <= tol]; return min(c)[1] if c else None
    # ---------------------------------------------------------------- pavimentos / coberturas: areas
    areas = collections.defaultdict(float); lista_pc = collections.defaultdict(list)
    for (fam_ly, tipo, pn), pl in polys.items():
        pf = next(p for p in pisos if p["nome"] == pn)
        for pg, e in pl:
            if fam_ly == "EXT": suf = "EXT"
            elif fam_ly == "ENU": suf = "ENU-" + (e["xd"].get("ENU") or enu_proximo(pf, (pg.centroid.x, pg.centroid.y)) or "ENU")
            else: suf = "SOLO" if e["color"] == 4 else "ESR"
            if suf.startswith("ENU-") and e["color"] == 2: alto.add(suf[4:])
            lista_pc[("Pav" if tipo == "PV" else "Cob", suf, pn)].append(pg)
    for k, pl in lista_pc.items():
        pl.sort(key=lambda p: -p.area); tot = 0.0
        for i, p in enumerate(pl): tot += -p.area if any(q.buffer(0.01).contains(p) for q in pl[:i]) else p.area
        areas[k] = tot
    # ---------------------------------------------------------------- envidracados e portas (layer TT-Env)
    wins, doors = [], []
    CD = re.compile(r"^([EP][A-Z]*\d+)\s+(\d+(?:[.,]\d+)?)\s*[xX]\s*(\d+(?:[.,]\d+)?)$"); C_ = re.compile(r"^([EP][A-Z]*\d+)$"); D_ = re.compile(r"^(\d+(?:[.,]\d+)?)\s*[xX]\s*(\d+(?:[.,]\d+)?)$")
    f_ = lambda s: float(s.replace(",", "."))
    for pf in pisos:
        T = [e for e in ents if e["type"] == "T" and LY(e) == "TT-ENV" and piso_de(*e["pos"]) is pf]
        dims = [e for e in T if D_.match(e["text"])]; usados = set(); its = []
        for c in T:
            m = CD.match(c["text"]); m1 = C_.match(c["text"])
            if m: its.append(dict(cod=m.group(1), w=f_(m.group(2)) / 100, h=f_(m.group(3)) / 100, pos=c["pos"], xd=c["xd"]))
            elif m1:
                d = min([d for d in dims if id(d) not in usados], key=lambda d: _dist(d["pos"], c["pos"]), default=None)
                if d is None or _dist(d["pos"], c["pos"]) > 1.0: continue
                usados.add(id(d)); mm = D_.match(d["text"]); its.append(dict(cod=m1.group(1), w=f_(mm.group(1)) / 100, h=f_(mm.group(2)) / 100, pos=c["pos"], xd=c["xd"]))
        portas_ = [i for i in its if i["cod"][0] == "P"]
        for it in its:
            if it["cod"][0] != "P": continue
        for it in [i for i in its if i["cod"][0] == "P"]:
            x_ = it["xd"]; pt = tuple(float(v) for v in x_["PT"].split(",")) if x_.get("PT") else it["pos"]
            if x_.get("ORI"): ori = norm_ori(x_["ORI"]) or "N"
            else:
                ori = ori_proximo(pf, pt)
                if ori is None:
                    pnt = Point(*pt); q = nearest_points(pf["union"].boundary, pnt)[0]; ori = ori_de(pnt.x - q.x, pnt.y - q.y, pf["topo"])
            enu = None
            d_ = x_.get("DEST")
            if d_ and d_.startswith("ENU:"): enu = d_[4:]
            elif not d_ and it["cod"].startswith("PENU"): enu = enu_proximo(pf, pt) or "ENU"
            elif not d_:
                de = min([_dist_seg(pt, s) for s in pf["segs"]] or [9e9]); dn = min([_dist_seg(pt, (a, b)) for a, b, _, _ in pf["enu"]] or [9e9])
                if dn < 0.8 and dn < de: enu = enu_proximo(pf, pt, 1.0)
            room = esp_de(pf, pt)
            it.update(piso=pf, ori=ori, pt=pt, enu=enu, room=x_.get("ROOM") or (room["nome"] if room else "?"), glz=[])
            doors.append(it)
        for it in [i for i in its if i["cod"][0] == "E"]:
            x_ = it["xd"]; pt = tuple(float(v) for v in x_["PT"].split(",")) if x_.get("PT") else it["pos"]
            pr = min(doors, key=lambda d: _dist(d["pos"], it["pos"]) if d["piso"] is pf else 9e9, default=None)
            em_porta = pr["cod"] if pr is not None and pr["piso"] is pf and abs(pr["pos"][0] - it["pos"][0]) <= 0.15 and 0.2 <= pr["pos"][1] - it["pos"][1] <= 0.75 and not x_.get("TIPO") else None
            if x_.get("ORI"): ori = norm_ori(x_["ORI"]) or "N"
            else:
                ori = ori_proximo(pf, pt)
                if ori is None:
                    pnt = Point(*pt); q = nearest_points(pf["union"].boundary, pnt)[0]; ori = ori_de(pnt.x - q.x, pnt.y - q.y, pf["topo"])
            enu = None; d_ = x_.get("DEST")
            if d_ and d_.startswith("ENU:"): enu = d_[4:]
            elif not d_ and it["cod"].startswith("EENU"): enu = enu_proximo(pf, pt) or "ENU"
            elif not d_:
                de = min([_dist_seg(pt, s) for s in pf["segs"]] or [9e9]); dn = min([_dist_seg(pt, (a, b)) for a, b, _, _ in pf["enu"]] or [9e9])
                if dn < 0.8 and dn < de: enu = enu_proximo(pf, pt, 1.0)
            room = esp_de(pf, pt)
            w = dict(cod=it["cod"], ori=ori, piso=pf, w=it["w"], h=it["h"], area=it["w"] * it["h"], room=x_.get("ROOM") or (room["nome"] if room else "?"), pt=pt, enu=enu, em_porta=em_porta)
            wins.append(w)
            if em_porta: pr["glz"].append(w); w["enu"] = pr["enu"]; w["ori"] = pr["ori"]; w["pt"] = pr["pt"]
    for d in doors: d["bruta"] = d["w"] * d["h"]; d["liq"] = max(0.0, d["bruta"] - sum(g["area"] for g in d["glz"]))
    wins.sort(key=lambda w: (w["cod"][0], num_cod(w["cod"]))); doors.sort(key=lambda d: num_cod(d["cod"]))
    print(f"\n  {len(wins)} envidracados e {len(doors)} portas lidos.")
    # ---------------------------------------------------------------- paredes exteriores: troços clockwise
    def atrib(it, runs, tol=0.9):
        c = [(abs(it["pt"][0] * r["n"][0] + it["pt"][1] * r["n"][1] - r["off"]), i) for i, r in enumerate(runs) if (r.get("ori") == it["ori"] or r.get("key")) and r["t0"] - 0.3 <= it["pt"][0] * r["u"][0] + it["pt"][1] * r["u"][1] <= r["t1"] + 0.3]
        c = [x for x in c if x[0] <= tol]
        return min(c)[1] if c else None
    for pf in pisos:
        runs = runs_de(pf["ext"]); cx, cy = pf["union"].centroid.x, pf["union"].centroid.y
        for r_ in runs:
            tm = (r_["t0"] + r_["t1"]) / 2; r_["mid"] = (r_["u"][0] * tm + r_["n"][0] * r_["off"], r_["u"][1] * tm + r_["n"][1] * r_["off"])
            r_["ang"] = math.degrees(math.atan2(r_["mid"][0] - cx, r_["mid"][1] - cy)) % 360
        pf["runs"] = sorted(runs, key=lambda r_: (r_["ang"] + 45) % 360)
        for k, r_ in enumerate(pf["runs"], 1):
            e_ = esp_de(pf, r_["mid"]); r_["pd"] = e_["pd"] if e_ else pf["pd"]; r_["gross"] = r_["L"] * r_["pd"]
            r_["aber"] = sum(w["area"] for w in wins if w["piso"] is pf and w["em_porta"] is None and w["enu"] is None and atrib(w, pf["runs"]) == k - 1) + sum(d["bruta"] for d in doors if d["piso"] is pf and d["enu"] is None and atrib(d, pf["runs"]) == k - 1)
    wext = [w for w in wins if w["enu"] is None]; went = [w for w in wins if w["enu"] is not None]
    # ---------------------------------------------------------------- terreno
    solo_pisos = sorted({k[2] for k in areas if k[0] == "Pav" and k[1] == "SOLO"}); terreo = {}
    for nome in solo_pisos: terreo[nome] = str(perg(f"solo_{nome.split()[-1]}", f"{nome} - pavimento (trama ciano) em contacto com o terreno e: T=terreo ou E=enterrado", "T")).upper().startswith("T")
    h_ent = 0.0
    if any(v > 0 for v in solo_len.values()): h_ent = perg("h_enterrada", "Altura da parede enterrada (linhas ciano 0.5) (m)", 2.0, "f")
    # ---------------------------------------------------------------- PTL exteriores
    nao_est = str(perg("sem_estore", "Quais os envidracados exteriores SEM caixa de estore? Codigos separados por virgulas (Enter = nenhum)", "nenhum")).upper()
    sem = set(re.findall(r"E[A-Z]*\d+", nao_est))
    cxe = sum(w["w"] + 0.30 for w in wext if w["cod"] not in sem); caix = sum(2 * (w["w"] + w["h"]) for w in wext)
    def dois_pv(segs, pd_):
        pts = collections.defaultdict(list)
        for a, b in segs:
            Lg = _dist(a, b)
            if Lg < 1e-6: continue
            pts[(round(a[0] / 0.05), round(a[1] / 0.05))].append(((b[0] - a[0]) / Lg, (b[1] - a[1]) / Lg)); pts[(round(b[0] / 0.05), round(b[1] / 0.05))].append(((a[0] - b[0]) / Lg, (a[1] - b[1]) / Lg))
        return sum(1 for k, v in pts.items() if len(v) >= 2 and any(abs(v[i][0] * v[j][1] - v[i][1] * v[j][0]) > 0.3 for i in range(len(v)) for j in range(i + 1, len(v))))
    tot_2pv = sum(dois_pv(pf["segs"], pf["pd"]) * pf["pd"] for pf in pisos)
    soma_ext = {"abaixo": collections.Counter(), "acima": collections.Counter()}
    for pf in pisos:
        for k, r_ in enumerate(pf["runs"], 1):
            for pos_, dflt in (("abaixo", 1), ("acima", 4)):
                o = perg(f"ptl_{pf['i']}_{k}_{pos_}", f"{pf['nome']} - parede exterior {k} ({EXTENSO[r_['ori']]}, {r_['L']:.2f} m) - o que esta {pos_}? 1=Terr 2=Cob 3=Var 4=Int 5=Pav", dflt, "i", [1, 2, 3, 4, 5])
                soma_ext[pos_][OPC[o - 1]] += r_["L"]
    # ---------------------------------------------------------------- ENU
    enus = sorted(set(enu_nomes) | {n for n, _ in extra})
    rows_w = []; runs_enu = []
    for pf in pisos:
        rs = runs_de(pf["enu"])
        for i, r_ in enumerate(rs):
            e_ = esp_de(pf, ((r_["u"][0] * (r_["t0"] + r_["t1"]) / 2 + r_["n"][0] * r_["off"]), (r_["u"][1] * (r_["t0"] + r_["t1"]) / 2 + r_["n"][1] * r_["off"])))
            pd_ = e_["pd"] if e_ else pf["pd"]
            sel_ = lambda it: it["piso"] is pf and it["enu"] == r_["key"] and atrib(dict(it, ori=None), [dict(x, ori=None) for x in rs], 0.6) == i
            aber = sum(w["area"] for w in went if w["em_porta"] is None and sel_(w)) + sum(d["bruta"] for d in doors if sel_(d))
            rows_w.append([f"{r_['key']}" + (" (ENU>0,7)" if r_["key"] in alto else ""), r_["L"] * pd_, aber]); runs_enu.append((pf, r_))
    nm_enu = lambda n: f"{n} (ENU>0,7)" if n in alto else n
    ptl_enu = {"abaixo": collections.Counter(), "acima": collections.Counter()}; cxe_e = caix_e = 0.0; pv2_e = 0.0
    went_alto = [w for w in went if w["enu"] in alto]
    if went_alto:
        nao_e = str(perg("sem_estore_enu", "Quais os envidracados ENU>0,7 SEM caixa de estore? Codigos (Enter = nenhum)", "nenhum")).upper(); sem_e = set(re.findall(r"E[A-Z]*\d+", nao_e))
        cxe_e = sum(w["w"] + 0.30 for w in went_alto if w["cod"] not in sem_e); caix_e = sum(2 * (w["w"] + w["h"]) for w in went_alto)
    for j, (pf, r_) in enumerate(runs_enu, 1):
        if r_["key"] not in alto: continue
        for pos_, dflt in (("abaixo", 1), ("acima", 4)):
            o = perg(f"ptle_{j}_{pos_}", f"ENU {r_['key']} - troco de parede {j} ({r_['L']:.2f} m) - o que esta {pos_}? 1=Terr 2=Cob 3=Var 4=Int 5=Pav", dflt, "i", [1, 2, 3, 4, 5])
            ptl_enu[pos_][OPC[o - 1]] += r_["L"]
    for pf in pisos:
        segs = [(a, b) for a, b, _, n_ in pf["enu"] if n_ in alto]
        pv2_e += dois_pv(segs, pf["pd"]) * pf["pd"]
    # ---------------------------------------------------------------- Excel
    wb = xlwt.Workbook(encoding="utf-8"); ws = wb.add_sheet("Medicoes"); linha = [1]
    st_t = xlwt.easyxf("font: bold on, height 240"); st_c = xlwt.easyxf("font: bold on; pattern: pattern solid, fore_colour gray25; alignment: wrap on, vert top"); st_n = xlwt.easyxf("", "0.00")
    def sec(titulo, cab, linhas):
        linha[0] += 1; ws.write(linha[0] - 1, 0, titulo, st_t); linha[0] += 1
        for j, c in enumerate(cab): ws.write(linha[0] - 1, j, c, st_c)
        for r in linhas:
            linha[0] += 1
            for j, v in enumerate(r):
                if isinstance(v, float): ws.write(linha[0] - 1, j, round(v, 2), st_n)
                else: ws.write(linha[0] - 1, j, v)
        linha[0] += 1
    multi = len(pisos) > 1; pn = lambda pf: (f"{pf['nome']} - " if multi else "")
    sec("1 - Espacos e pe-direito", ["Espaco", "Area (m2)", "Pe-direito (m)"], [[pn(pf) + s["nome"], float(s["area"]), float(s["pd"])] for pf in pisos for s in pf["esp"]])
    sec("2 - Paredes exteriores (sentido dos ponteiros do relogio, a partir do topo do desenho)", ["Troco", "Orientacao", "Comprimento (m)", "Pe-direito (m)", "Area da parede (m2)", "Area a deduzir: envidracados + portas (m2)"],
        [[pn(pf) + str(k), EXTENSO[r_["ori"]], r_["L"], float(r_["pd"]), r_["gross"], r_["aber"]] for pf in pisos for k, r_ in enumerate(pf["runs"], 1)])
    sec("3 - Envidracados exteriores", ["Espaco", "Orientacao", "Codigo", "Area (m2)"], [[w["room"], EXTENSO[w["ori"]], w["cod"] + (f" (em {w['em_porta']})" if w["em_porta"] else ""), w["area"]] for w in wext])
    cob = lambda fam, suf: sum(v for k, v in areas.items() if k[0] == fam and k[1] == suf)
    sec("4 - Pavimentos exteriores", ["Piso", "Area (m2)"], [[k[2], v] for k, v in sorted(areas.items(), key=lambda kv: kv[0][2]) if k[0] == "Pav" and k[1] == "EXT"] + [["Total", cob("Pav", "EXT")]])
    sec("5 - Coberturas exteriores", ["Piso", "Area (m2)"], [[k[2], v] for k, v in sorted(areas.items(), key=lambda kv: kv[0][2]) if k[0] == "Cob" and k[1] == "EXT"] + [["Total", cob("Cob", "EXT")]])
    sec("6 - Portas exteriores", ["Orientacao", "Codigo", "Area a deduzir (m2)", "Area da porta sem envidracado (m2)"], [[EXTENSO[d["ori"]], d["cod"], d["bruta"], d["liq"]] for d in doors if d["enu"] is None])
    sol = {k[2]: v for k, v in areas.items() if k[0] == "Pav" and k[1] == "SOLO"}
    sec("7 - Pavimentos terreos", ["Piso", "Area (m2)"], [[p, v] for p, v in sol.items() if terreo.get(p)] + [["Total", sum(v for p, v in sol.items() if terreo.get(p))]])
    sec("8 - Pavimentos enterrados", ["Piso", "Area (m2)"], [[p, v] for p, v in sol.items() if not terreo.get(p)] + [["Total", sum(v for p, v in sol.items() if not terreo.get(p))]])
    sec("9 - Paredes enterradas", ["Piso", "Comprimento (m)", "Altura (m)", "Area (m2)"], [[p, l, float(h_ent), l * h_ent] for p, l in solo_len.items()] + [["Total", sum(solo_len.values()), float(h_ent), sum(solo_len.values()) * h_ent]])
    sec("10 - PTL exteriores", ["Item", "Valor"], [["10.1 - 2PV (m)", tot_2pv], ["10.2 - Caix (m)", caix], ["10.3 - CE (m)", cxe]])
    sec("10.4 - PTL exteriores: Terr / Cob / Var / Int / Pav (comprimento de parede, m)", ["Tipo", "Abaixo (m)", "Acima (m)"], [[o, soma_ext["abaixo"][o], soma_ext["acima"][o]] for o in OPC])
    sec("11 - ENU's", ["ENU", "Posicao", "ENU>0,7"], [[n, "planta", "sim" if n in alto else "nao"] for n in sorted(set(enu_nomes))] + [[n, p, "sim" if n in alto else "nao"] for n, p in extra])
    sec("12 - Paredes ENU", ["ENU", "Area da parede sem deducoes (m2)", "Area a deduzir: portas + envidracados (m2)"], rows_w)
    sec("12 - Portas ENU", ["ENU", "Codigo", "Area da porta (m2)"], [[nm_enu(d["enu"]), d["cod"], d["bruta"]] for d in doors if d["enu"]])
    sec("13 - Pavimentos ENU", ["ENU", "Area (m2)"], [[nm_enu(k[1][4:]), v] for k, v in sorted(areas.items(), key=lambda kv: kv[0][1]) if k[0] == "Pav" and k[1].startswith("ENU-")])
    sec("14 - Coberturas ENU", ["ENU", "Area (m2)"], [[nm_enu(k[1][4:]), v] for k, v in sorted(areas.items(), key=lambda kv: kv[0][1]) if k[0] == "Cob" and k[1].startswith("ENU-")])
    sec("15 - Envidracados ENU", ["ENU", "Espaco", "Codigo", "Area (m2)"], [[nm_enu(w["enu"]), w["room"], w["cod"], w["area"]] for w in went])
    sec("16 - PTL ENU (so ENU>0,7)", ["Item", "Valor"], [["16.1 - 2PV (m)", pv2_e], ["16.2 - Caix (m)", caix_e], ["16.3 - CE (m)", cxe_e]])
    sec("16.4 - PTL ENU>0,7: Terr / Cob / Var / Int / Pav (comprimento de parede, m)", ["Tipo", "Abaixo (m)", "Acima (m)"], [[o, ptl_enu["abaixo"][o], ptl_enu["acima"][o]] for o in OPC])
    ws.col(0).width = 38 * 256
    for c_ in range(1, 7): ws.col(c_).width = 22 * 256
    sal = perg("saida", "Nome do ficheiro Excel a criar", "Medicoes.xls"); sal = sal if sal.lower().endswith(".xls") else os.path.splitext(sal)[0] + ".xls"; wb.save(sal); guardar()
    print(f"\nExcel criado: {os.path.abspath(sal)}")

def ori_proximo(pf, pt, maxd=1.2):
    c = [(_dist_seg(pt, (a, b)), o) for a, b, o, _ in pf["ext"] + pf["enu"]]
    c = [t for t in c if t[0] <= maxd]
    return min(c)[1] if c else None

def _dist_seg(p, s):
    return Point(*p).distance(LineString(s))

def main():
    args = sys.argv[1:]
    global RESP_PATH
    if "--respostas" in args:
        RESP_PATH = args[args.index("--respostas") + 1]
        if os.path.exists(RESP_PATH): RESP.update(json.load(open(RESP_PATH, encoding="utf-8")))
    elif os.path.exists(RESP_PATH):
        r = input("Encontrei respostas anteriores (respostas.json). Reutiliza-las? (S/n) [S]: ").strip().lower()
        if r in ("", "s", "sim"): RESP.update(json.load(open(RESP_PATH, encoding="utf-8")))
    try: medicoes()
    except SystemExit as e: print(e)
    except Exception:
        import traceback; traceback.print_exc()
    if FROZEN and "--respostas" not in args: input("\nPrima Enter para fechar...")

if __name__ == "__main__": main()
