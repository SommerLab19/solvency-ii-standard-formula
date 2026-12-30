"""Unabhaengige Nachrechnung des Gesamtmodells direkt nach der Delegierten VO (EU) 2015/35, Stand 30.01.2027.

Importiert keinen Projektcode. Liest nur Eingaben aus der Testdatei, bildet Varianten mit Grenzfaellen, laesst Excel
rechnen und vergleicht jede Kennzahl in allen fuenf Szenarien. Dauer: unter einer Minute.
Aufruf: python build_model.py --testdaten && python verify_unabhaengig.py
"""
import json
import math
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook

HERE = Path(__file__).resolve().parent
QUELLE = HERE / "SolvII_SF_Modell_Testdaten.xlsx"

# Tabellen Art. 166(2)(d)(ii), 167(2)(d)(ii): maschinell aus dem Verordnungstext gelesen (Laufzeit 1-50)
UP = [(61, 2.14), (53, 1.86), (49, 1.72), (46, 1.61), (45, 1.58), (41, 1.44), (37, 1.3), (34, 1.19), (32, 1.12), (30,
      1.05), (30, 1.05), (30, 1.05), (30, 1.05), (29, 1.02), (28, 0.98), (28, 0.98), (27, 0.95), (26, 0.91), (26,
      0.91), (25, 0.88), (25, 0.87), (24, 0.85), (24, 0.82), (23, 0.8), (22, 0.78), (22, 0.76), (21, 0.74), (21,
      0.72), (20, 0.7), (20, 0.69), (20, 0.7), (20, 0.71), (20, 0.71), (20, 0.71), (20, 0.71), (20, 0.72), (21, 0.72),
      (21, 0.72), (21, 0.73), (21, 0.73), (21, 0.74), (21, 0.74), (21, 0.75), (21, 0.75), (21, 0.75), (21, 0.75), (21,
      0.75), (21, 0.74), (21, 0.74), (21, 0.73)]
DOWN = [(58, 1.16), (51, 0.99), (44, 0.83), (40, 0.74), (40, 0.71), (38, 0.67), (37, 0.63), (38, 0.62), (39, 0.61),
      (40, 0.61), (41, 0.6), (42, 0.6), (43, 0.59), (44, 0.58), (45, 0.57), (47, 0.56), (48, 0.55), (49, 0.54), (49,
      0.52), (50, 0.5), (49, 0.49), (50, 0.49), (51, 0.48), (51, 0.48), (52, 0.47), (52, 0.46), (53, 0.45), (53,
      0.44), (53, 0.42), (53, 0.41), (53, 0.4), (53, 0.39), (54, 0.37), (54, 0.36), (54, 0.35), (54, 0.34), (55,
      0.33), (55, 0.32), (56, 0.31), (57, 0.3), (57, 0.29), (58, 0.28), (59, 0.27), (61, 0.26), (62, 0.25), (62,
      0.23), (63, 0.22), (64, 0.21), (64, 0.19), (65, 0.18)]


def lin(x, x0, y0, x1, y1):
    return y0 + (y1 - y0) * (x - x0) / (x1 - x0)


def stress(m, tab):
    if m <= 50:
        return tab[m - 1][0] / 100, tab[m - 1][1] / 100
    s50, b50 = tab[49]
    return lin(min(m, 90), 50, s50, 90, 20) / 100, lin(min(m, 60), 50, b50, 60, 0) / 100


def floor(m):
    return -0.0125 if m <= 7 else -0.00893 if m >= 20 else lin(m, 7, -0.0125, 20, -0.00893)


def spread(cqs, d, alt=False):
    """Art. 176(3), (4) woertlich als Fallunterscheidung; cqs None = ohne Rating."""
    d = max(d, 1)
    if cqs in ("P0", "P1"):   # Art. 180(1), Tabelle der Ursprungsfassung
        if d <= 5:
            return {"P0": .007, "P1": .009}[cqs] * d
        return min({"P0": .035, "P1": .045}[cqs] + .005 * (d - 5), 1)
    if cqs is None:
        return .03 * d if d <= 5 else .15 + .017 * (d - 5) if d <= 10 else .235 + .012 * (d - 10) if d <= 20 \
            else min(.355 + .005 * (d - 20), 1)
    t = {0: (.9, 4.5, .5, 7, .5, 9.5, .5, 12, .5), 1: (1.1, 5.5, .6, 8.5, .5, 11, .5, 13.5, .5),
         2: (1.4, 7, .7, 10.5, .5, 13, .5, 15.5, .5), 3: (2.5, 12.5, 1.5, 20, 1, 25, 1, 30, .5),
         4: (4.5, 22.5, 2.5, 35, 1.8, 44, .5, 46.6, .5), 5: (7.5, 37.5, 4.2, 58.5, .5, 61, .5, 63.5, .5)}[min(cqs, 5)]
    if d <= 5:
        return t[0] * d / 100
    if d <= 10:
        return (t[1] + t[2] * (d - 5)) / 100
    if d <= 15:
        return (t[3] + t[4] * (d - 10)) / 100
    if d < 20 or (d == 20 and not alt):
        return (t[5] + t[6] * (d - 15)) / 100
    return min((t[7] + t[8] * (d - 20)) / 100, 1)


def quad(v, corr):
    return math.sqrt(sum(corr[i][j] * v[i] * v[j] for i in range(len(v)) for j in range(len(v))))


KL = [[1, -.25, .25, .25, 0, 0, .25], [-.25, 1, 0, .25, .25, .25, 0], [.25, 0, 1, .5, 0, 0, .25],
      [.25, .25, .5, 1, .5, .5, .25], [0, .25, 0, .5, 1, 0, 0], [0, .25, 0, .5, 0, 1, .25], [.25, 0, .25, .25, 0, .25, 1]]


class Eingabe:
    def __init__(self, wb):
        self.wb = wb

    def liste(self, name):
        sheet, ref = next(iter(self.wb.defined_names[name].destinations))
        got = self.wb[sheet][ref.replace("$", "")]
        got = got if isinstance(got, tuple) else ((got,),)
        return [c.value for row in got for c in row]

    def __call__(self, name, k=0):
        v = self.liste(name)[k]
        return v if isinstance(v, (int, float)) else 0.0

    def zahl(self, name, k=0):
        v = self.liste(name)[k]
        return v if isinstance(v, (int, float)) else None


def rechne(e, i, alt=()):
    """alt: Menge alter Verhaltensweisen (Modellversion 0.5), um die Wirkung jeder Korrektur zu messen."""
    o = {}
    hz, ha, hi, hs, hb = (e("in_hebel_" + x, i) for x in ("Zins", "Aktien", "Immo", "Spread", "BE"))
    hz /= 10000
    # ---- Zins, Art. 46, 166, 167
    r = [x + hz if x is not None else hz for x in (e.zahl("in_Spot", k) for k in range(100))]
    fsp, vor, al, ufr = int(e("in_FSP")), int(e("in_llfr_start")), e("in_alpha"), e.zahl("in_UFR")
    gew = [(m, e("in_llfr_1", k), e.zahl("in_llfr_2", k)) for k, m in enumerate((25, 30, 40, 50))]

    def kurve(up):
        def punkt(m, x):
            s, b = stress(m, UP if up else DOWN)
            return x * (1 + s) + b if up else max(x * (1 - s) - b, floor(m))
        c = [punkt(m, r[m - 1]) for m in range(1, 101)]
        if ufr is not None and "extrapolation" not in alt:
            rf = c[fsp - 1]
            fw = lambda a, ra, b, rb: math.log((1 + rb) ** b / (1 + ra) ** a) / (b - a)
            llfr = (1 - sum(g for _, g, _ in gew)) * fw(vor, c[vor - 1], fsp, rf)
            for m, g, beob in gew:
                if g:
                    llfr += g * fw(fsp, rf, m, punkt(m, beob + hz if beob is not None else r[m - 1]))
            u = math.log(1 + ufr + hz + (.0015 if up else -.0015))
            for h in range(1, 101 - fsp):
                f = u + (llfr - u) * (1 - math.exp(-al * h)) / (al * h)
                c[fsp + h - 1] = ((1 + rf) ** fsp * math.exp(h * f)) ** (1 / (fsp + h)) - 1
        for m in range(fsp + 1, 101):
            x = e.zahl("in_Spot_up_ext" if up else "in_Spot_down_ext", m - 1)
            if x is not None:
                c[m - 1] = x + hz
            if not up:
                c[m - 1] = max(c[m - 1], floor(m))
        return c
    A, P = ([e(n, k) for k in range(100)] for n in ("in_CF_Aktiva", "in_CF_Passiva"))
    pv = lambda cf, c: sum(x / (1 + y) ** (k + 1) for k, (x, y) in enumerate(zip(cf, c)))
    nav = lambda c: pv(A, c) - pv(P, c) * (1 + hb)
    zup, zdn = max(0, nav(r) - nav(kurve(True))), max(0, nav(r) - nav(kurve(False)))
    o["scr_zins_up"], o["scr_zins_down"] = zup, zdn
    # ---- Aktien, Art. 168, 169
    mv, fw_ = (lambda k: e("in_mv_" + k)), (lambda k: e("in_fw_" + k))
    sa, fa = e("in_symadj"), 1 + ha
    t1 = mv("typ1") * fa * (.39 + sa) + (mv("strat") + mv("lte")) * fa * .22
    t2 = (mv("typ2") * fa + (0 if "sonstige" in alt else mv("sonst"))) * (.49 + sa)
    ti = mv("infra") * fa * (.30 + .77 * sa)
    akt = lambda a, b: math.sqrt(a * a + 1.5 * a * b + b * b)
    o["scr_aktien1"], o["scr_aktien2"], o["scr_aktien_infra"], o["scr_aktien"] = t1, t2, ti, akt(t1, t2 + ti)
    o["scr_immo"] = .25 * mv("immo") * (1 + hi)
    # ---- Spread, Art. 176
    o["scr_spread"] = sum(e("in_spread_1", n) * (1 + hs) * spread(k, e("in_spread_2", n), "spread" in alt)
                          for n, k in enumerate((0, 1, 2, 3, 4, 5, 6, None, "P0", "P1")))
    # ---- Konzentration, Art. 182-187
    basis = (sum(mv(k) for k in ("typ1", "typ2", "infra", "strat", "lte")) * fa + mv("immo") * (1 + hi)
             + (mv("corp") + mv("darl")) * (1 + hs) + mv("staat") + mv("verbr") + mv("sonst"))
    q = 0
    for k in range(15):
        c, art = e.zahl("in_konz_3", k), e.liste("in_konz_4")[k]
        c = 5 if c is None else math.ceil(c)
        ct, g = (.03 if c <= 2 else .015), (.12, .12, .21, .27, .73, .73, .73)[c]
        if art == "Pfandbrief" and c <= 1:
            ct = .15
        if art == "Immobilie":
            ct, g = .10, .12
        q += (max(0, e("in_konz_2", k) - ct * basis) * g) ** 2
    o["scr_konz"] = math.sqrt(q)
    o["scr_fx"] = .25 * (sum(fw_(k) for k in ("typ1", "typ2", "infra", "strat", "lte")) * fa + fw_("immo") * (1 + hi)
                         + (fw_("corp") + fw_("darl")) * (1 + hs)
                         + sum(fw_(k) for k in ("staat", "verbr", "cash", "sonst", "hypo")))

    def netto(zeile, basiswert):
        if i:
            x = e.zahl("in_netto_sz", zeile * 4 + i - 1)
            if x is not None:
                return x
        return basiswert
    nm = [netto(9 + k, e.zahl("in_netto_markt", k) if e.zahl("in_netto_markt", k) is not None else b)
          for k, b in enumerate((zup, zdn, t1, t2, ti, o["scr_immo"], o["scr_spread"], o["scr_fx"], o["scr_konz"]))]
    hoch = nm[0] > nm[1] or (nm[0] == nm[1] and zup > zdn)      # Art. 165(2)
    a, b = (0, 0) if hoch else (.5, .25)                       # Art. 164(3)
    KM = [[1, a, a, b, 0, .25], [a, 1, .75, .75, 0, .25], [a, .75, 1, .5, 0, .25], [b, .75, .5, 1, 0, .25],
          [0, 0, 0, 0, 1, 0], [.25, .25, .25, .25, 0, 1]]
    o["scr_zins"] = zup if hoch else zdn
    o["scr_markt"] = quad([o[k] for k in ("scr_zins", "scr_aktien", "scr_immo", "scr_spread", "scr_konz", "scr_fx")], KM)
    o["scr_markt_n"] = quad([nm[0] if hoch else nm[1], akt(nm[2], nm[3] + nm[4]), nm[5], nm[6], nm[8], nm[7]], KM)
    # ---- Leben, Art. 91-96, 136-143
    f, ext = 1 + hb, e.liste("in_MethodeLeben")[0] == "Extern"
    q_, n = e("in_q_mort"), int(math.floor(e("in_dur_mort") + .5))
    v = [.15 * q_ * sum(e("in_CAR", k - 1) * (1 - q_) ** (k - 1) / (1 + r[k - 1]) ** (k - .5) for k in range(1, n + 1))]
    n = e("in_dur_long"); v.append(.2 * e("in_q_long") * n * 1.1 ** ((n - 1) / 2) * e("in_BE_long") * f)
    n = e("in_dur_dis")
    v.append(.35 * e("in_CAR1") * e("in_d1") + .25 * 1.1 ** ((n - 3) / 2) * (n - 1) * e("in_CAR2") * e("in_d2")
             + .2 * 1.1 ** ((n - 1) / 2) * e("in_t_dis") * n * e("in_BE_dis") * f)
    v += [.5 * max(e("in_lapse_up"), .67) * e("in_n_up") * e("in_S_up"),
          .5 * max(e("in_lapse_down"), .40) * e("in_n_down") * e("in_S_down"),
          .4 * (e("in_S_up") - e("in_S_up_gruppe")) + .7 * e("in_S_up_gruppe")]
    n, inf, ei = e("in_dur_exp"), e("in_infl"), e("in_EI")
    v.append(.1 * ei * n + ei * (((1 + inf + .01) ** n - 1) / (inf + .01) - (((1 + inf) ** n - 1) / inf if inf else n)))
    v += [.03 * e("in_BE_rev") * f, .0015 * e("in_CAR_cat")]
    if ext:
        v = [max(0, e("in_extern_1", k) - e("in_BE_basis")) * f for k in range(9)]
    vn = []
    for k in range(9):
        x = e.zahl("in_extern_2", k) if ext else e.zahl("in_vnetto", k)
        x = v[k] if x is None else max(0, x - e("in_BE_basis")) * f if ext else x
        vn.append(netto(k, x))
    lb = max(v[k] for k in (3, 4, 5) if vn[k] == max(vn[3:6]))   # Art. 142(7)
    vek = lambda w, st: [w[0], w[1], w[2], w[6], w[7], st, w[8]]
    o["scr_leben"], o["scr_leben_n"] = quad(vek(v, lb), KL), quad(vek(vn, max(vn[3:6])), KL)
    # ---- Gegenpartei, Art. 189, 199-202
    pdt = {0: .00002, 1: .0001, 2: .0005, 3: .0024, 4: .012, 5: .042, 6: .042, 7: .005, None: .042}
    ex = [(pdt[e.zahl("in_cpty1_3", k)], e("in_cpty1_2", k)) for k in range(10) if e("in_cpty1_2", k)]
    T = sum(l for _, l in ex)
    tl = {p: sum(l for p2, l in ex if p2 == p) for p, _ in ex}
    var = sum(p * (1 - p) * s * (1 - s) / (1.25 * (p + s) - p * s) * tl[p] * tl[s] for p in tl for s in tl)
    var += sum(1.5 * p * (1 - p) / (2.5 - p) * l * l for p, l in ex)
    sg = math.sqrt(var)
    d1 = 0 if not T else 3 * sg if sg <= .07 * T else 5 * sg if sg <= .2 * T else T
    d2 = .9 * e("in_cpty2_alt") + e("in_cpty2_default") + .15 * e("in_cpty2_sonst")
    o["scr_cpty"] = math.sqrt(d1 * d1 + 1.5 * d1 * d2 + d2 * d2)
    x = e.zahl("in_netto_cpty")
    o["scr_cpty_n"] = netto(18, o["scr_cpty"] if x is None else x)
    # ---- BSCR, OpRisk, Verlustausgleich, Art. 203-207
    KB = [[1, .25, .25], [.25, 1, .25], [.25, .25, 1]]
    im = .8 * max(0, e("in_bilanz_1", 0) + e("in_bilanz_2", 0))
    B = quad([o["scr_markt"], o["scr_cpty"], o["scr_leben"]], KB) + im
    N = quad([o["scr_markt_n"], o["scr_cpty_n"], o["scr_leben_n"]], KB) + im
    pr, pv_, fl, flv = (e("in_op_" + k) for k in ("Praemie", "PraemieVj", "PraemieFLV", "PraemieFLVVj"))
    op = max(.04 * (pr - fl) + max(0, .04 * (pr - 1.2 * pv_ - (fl - 1.2 * flv))),
             .0045 * max(0, e("in_op_TP") - e("in_op_TPFLV")) * f)
    op = min(.3 * B, op) + .25 * e("in_op_KostenFLV")
    tp = max(min(B - N, sum(e("in_bestand_3", k) for k in range(5)) * f), 0) if e.liste("in_SchalterLACTP")[0] == "Ja" else 0
    L = B - tp + op
    dt = max(0, min(e("in_Steuersatz") * L, e("in_DTL") + e("in_DTA_werthaltig"))) if e.liste("in_SchalterLACDT")[0] == "Ja" else 0
    o.update(bscr=B, nbscr=N, scr_op=op, adj_tp=tp, adj_dt=dt, scr=L - dt)
    # ---- Eigenmittel, Art. 69-76, 82
    sii = [e("in_bilanz_1", k) + e("in_bilanz_2", k) for k in range(9)]
    r0 = [r_ - hz for r_ in r]
    hbx = 0 if "ef" in alt else hb
    dz = pv(A, r) - pv(A, r0) - (1 + hbx) * (pv(P, r) - pv(P, r0))
    dm = (sum(mv(k) for k in ("typ1", "typ2", "infra", "strat", "lte")) * ha + mv("immo") * hi + (mv("corp") + mv("darl")) * hs)
    ue = sum(sii[:4]) - sum(sii[4:]) + dm + dz - sii[4] * hb
    om = [e("in_om_1", k) for k in range(8)]
    dta = max(0, sii[2] - sii[6])
    t1u = ue - om[2] - dta - om[7]
    ra = min(om[3], .25 * max(0, t1u))
    a2 = min(om[4] + om[6] + om[3] - ra, .5 * o["scr"])
    a3 = max(0, min(om[5] + dta, .15 * o["scr"], .5 * o["scr"] - a2))
    o["om_anrechenbar"] = t1u + ra + a2 + a3
    o["quote"] = o["om_anrechenbar"] / o["scr"]
    return o


def setze(wb, name, werte):
    sheet, ref = next(iter(wb.defined_names[name].destinations))
    got = wb[sheet][ref.replace("$", "")]
    zellen = [c for row in (got if isinstance(got, tuple) else ((got,),)) for c in row]
    for c, v in zip(zellen, werte):
        c.value = v


VARIANTEN = {
    "Testdaten": {},
    "Grenzfaelle": {  # Bandgrenzen, Rundung 3,82, Pfandbrief/Immobilie, Bank ohne Rating, ohne Rating, LLFR-Gewichte
        "in_spread_1": [3000, 7000, 12000, 8000, 2000, 1000, 500, 1500, 6000, 4000],
        "in_spread_2": [5, 10, 15, 20, 20, 20, 5, 20, 5, 12], "in_konz_1": list("ABCDEF"), "in_konz_2": [20000, 9000, 15000, 5000, 4000, 20000],
        "in_konz_3": [1, 3.82, None, 2.1, None, 2], "in_konz_4": ["Pfandbrief", None, "Immobilie", "Standard", None, "Pfandbrief"],
        "in_cpty1_2": [1500, 1200, 800, 900, 700], "in_cpty1_3": [1, 7, None, 6, 5],
        "in_llfr_1": [.1, .2, 0, .3], "in_llfr_2": [.0291, None, None, .03]},
    "Pfandbriefe": {"in_spread_1": [0] * 8 + [25000, 20000], "in_spread_2": [None] * 8 + [23.5, .4]},
    "Zinsanstieg": {  # lange Aktiva, kurze Passiva, alles ohne Netto-Angaben, Alpha der Einfuehrungsphase
        "in_CF_Aktiva": [0] * 25 + [9000] * 30, "in_CF_Passiva": [6000] * 15 + [0] * 60, "in_alpha": [.2],
        "in_netto_markt": [None] * 9, "in_netto_sz": [None] * 76, "in_vnetto": [None] * 9, "in_netto_cpty": [None]},
    "Negativzins Extern": {  # Floor greift, gelieferte Kurve unter dem Floor, Methode Extern
        "in_Spot": [-.009 + .0001 * m for m in range(1, 101)], "in_UFR": [.0], "in_MethodeLeben": ["Extern"],
        "in_Spot_down_ext": [None] * 30 + [-.02] * 20, "in_Spot_up_ext": [None] * 30 + [.012] * 20},
}
NAMEN = list("scr_zins_up scr_zins_down scr_zins scr_aktien1 scr_aktien2 scr_aktien_infra scr_aktien scr_immo scr_spread "
             "scr_konz scr_fx scr_markt scr_markt_n scr_leben scr_leben_n scr_cpty scr_cpty_n bscr nbscr scr_op adj_tp adj_dt "
             "scr om_anrechenbar quote".split())


def main():
    with tempfile.TemporaryDirectory() as tmp:
        dateien, eingaben = [], []
        for k, (nm, aend) in enumerate(VARIANTEN.items()):
            wb = load_workbook(QUELLE)
            for n, w in aend.items():
                setze(wb, n, w)
            p = Path(tmp) / f"v{k}.xlsx"
            wb.save(p)
            dateien.append(str(p))
            eingaben.append(Eingabe(wb))
        man, out = Path(tmp) / "m.json", Path(tmp) / "o.json"
        man.write_text(json.dumps({"files": dateien, "names": NAMEN}), encoding="utf-8")
        subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(HERE / "export_werte.ps1"),
                        "-Manifest", str(man), "-Out", str(out)], check=True, timeout=100)
        xl = json.loads(out.read_text(encoding="utf-8-sig"))
    fehler = anzahl = 0
    for nm, d, e in zip(VARIANTEN, dateien, eingaben):
        groesste = 0
        for i in range(5):
            soll = rechne(e, i)
            for n in NAMEN:
                ist = xl[d][n][i]
                ab = abs(ist - soll[n]) if isinstance(ist, (int, float)) else math.inf
                anzahl += 1
                groesste = max(groesste, ab)
                if ab > 1e-6:
                    fehler += 1
                    print(f"ABWEICHUNG {nm} Szenario {i + 1} {n}: Excel {ist} / Nachrechnung {soll[n]}")
        print(f"{nm}: groesste Abweichung {groesste:.1e}")
    print(f"{anzahl} Vergleiche, {fehler} Abweichungen")
    return 1 if fehler else 0


if __name__ == "__main__":
    sys.exit(main())
