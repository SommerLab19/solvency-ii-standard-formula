"""Unabhaengige Nachrechnung des Marktrisikos gegen die von Excel berechneten Werte.

Liest nur die Eingaben aus der Testdatei. Parameter und Formeln sind hier eigenstaendig
implementiert (nicht aus params_markt.py importiert), mit Ausnahme der langen
Zinstabelle, die als Zahlenreihe uebernommen wird und daher NICHT unabhaengig geprueft ist.

Aufruf:  python build_model.py --testdaten && python verify_markt.py
"""
import json
import math
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook

from params_markt import ZINS

HERE = Path(__file__).resolve().parent
TESTFILE = HERE / "SolvII_SF_Modell_Testdaten.xlsx"
MK = ["scr_zins", "scr_aktien", "scr_immo", "scr_spread", "scr_konz", "scr_fx"]
NAMES = MK + ["scr_zins_up", "scr_zins_down", "scr_aktien1", "scr_aktien2", "scr_aktien_infra",
              "scr_markt", "scr_markt_summe", "scr_markt_n"]


def cells(wb, name):
    sheet, ref = next(iter(wb.defined_names[name].destinations))
    got = wb[sheet][ref.replace("$", "")]
    if not isinstance(got, tuple):
        return [got]
    return [c for row in got for c in row]


def values(wb, name):
    return [c.value for c in cells(wb, name)]


def num(x):
    return x if isinstance(x, (int, float)) else 0.0


def netz_sz(wb, zeile, i):
    """Netto-Eingabe fuer Szenario i (0 = Basis); Zeile ab 0. None = keine Eingabe."""
    return None if i == 0 else cells(wb, "in_netto_sz")[zeile * 4 + i - 1].value


def leere_netto_sz(wb):
    for c in cells(wb, "in_netto_sz"):
        c.value = None


# ------------------------------------------------------------------ Nachrechnung
def zins_params(m):
    rows = {int(a): [float(b) / 100 for b in rest] for a, *rest in
            (z.split() for z in ZINS.split("\n") if z.strip())}
    if m <= 50:
        return rows[m]
    su, bu, sd, bd = rows[50]

    def lin(x, x0, y0, x1, y1):
        return y0 + (y1 - y0) * (x - x0) / (x1 - x0)

    s = lambda s50: lin(min(m, 90), 50, s50, 90, 0.20)
    b = lambda b50: lin(min(m, 60), 50, b50, 60, 0.0)
    return [s(su), b(bu), s(sd), b(bd)]


def floor(m):
    if m <= 7:
        return -0.0125
    if m >= 20:
        return -0.00893
    return -0.0125 + (m - 7) / 13 * (0.0125 - 0.00893)


def spread_factor(cqs, d):
    d = max(d, 1.0)
    if cqs > 7:   # Pfandbrief CQS 0/1, Art. 180(1) Ursprungsfassung
        x = 0.007 if cqs == 8 else 0.009
        return x * d if d <= 5 else min(x * 5 + 0.005 * (d - 5), 1)
    if cqs == 7:  # ohne Rating, Art. 176(4)
        if d <= 5:
            return 0.03 * d
        if d <= 10:
            return 0.15 + 0.017 * (d - 5)
        if d <= 20:
            return 0.235 + 0.012 * (d - 10)
        return min(0.355 + 0.005 * (d - 20), 1)
    up5 = [0.9, 1.1, 1.4, 2.5, 4.5, 7.5, 7.5][cqs]
    a = [[4.5, 5.5, 7.0, 12.5, 22.5, 37.5, 37.5], [7.0, 8.5, 10.5, 20.0, 35.0, 58.5, 58.5],
         [9.5, 11.0, 13.0, 25.0, 44.0, 61.0, 61.0], [12.0, 13.5, 15.5, 30.0, 46.6, 63.5, 63.5]]
    b = [[0.5, 0.6, 0.7, 1.5, 2.5, 4.2, 4.2], [0.5, 0.5, 0.5, 1.0, 1.8, 0.5, 0.5],
         [0.5, 0.5, 0.5, 1.0, 0.5, 0.5, 0.5], [0.5, 0.5, 0.5, 0.5, 0.5, 0.5, 0.5]]
    if d <= 5:
        return up5 * d / 100
    k = 0 if d <= 10 else 1 if d <= 15 else 2 if d <= 20 else 3
    return min((a[k][cqs] + b[k][cqs] * (d - [5, 10, 15, 20][k])) / 100, 1)


def expected(wb, i):
    v = lambda n: values(wb, n)
    one = lambda n: num(v(n)[0])
    mv = lambda k: one(f"in_mv_{k}")
    fw = lambda k: one(f"in_fw_{k}")
    hz, ha, hi, hs, hb = (num(v(f"in_hebel_{x}")[i]) for x in ["Zins", "Aktien", "Immo", "Spread", "BE"])
    A, I, S = 1 + ha, 1 + hi, 1 + hs
    sa, fsp = one("in_symadj"), one("in_FSP")

    spot = [num(x) + hz / 1e4 for x in v("in_Spot")]
    ca, cp = [num(x) for x in v("in_CF_Aktiva")], [num(x) for x in v("in_CF_Passiva")]
    ext_u, ext_d = v("in_Spot_up_ext"), v("in_Spot_down_ext")
    up, down = [], []
    for m, r in enumerate(spot, 1):
        su, bu, sd, bd = zins_params(m)
        u, d = r * (1 + su) + bu, max(r * (1 - sd) - bd, floor(m))
        if fsp and m > fsp and ext_u[m - 1] is not None:
            u = ext_u[m - 1] + hz / 1e4
        if fsp and m > fsp and ext_d[m - 1] is not None:
            d = ext_d[m - 1] + hz / 1e4
        up.append(u)
        down.append(d)

    if fsp and v("in_UFR")[0] is not None:   # Extrapolation, Art. 46, 166(2a), 167(2a)
        f0, vor, al, ufr = int(fsp), int(one("in_llfr_start")), one("in_alpha"), one("in_UFR") + hz / 1e4
        for kurve, ext, dufr in ((up, ext_u, 0.0015), (down, ext_d, -0.0015)):
            zf = f0 * math.log(1 + kurve[f0 - 1])
            llfr, u = (zf - vor * math.log(1 + kurve[vor - 1])) / (f0 - vor), math.log(1 + ufr + dufr)
            for m in range(f0 + 1, 101):
                if ext[m - 1] is None:
                    h = m - f0
                    kurve[m - 1] = math.exp((zf + h * u + (llfr - u) * (1 - math.exp(-al * h)) / al) / m) - 1
        down = [max(d, floor(m)) for m, d in enumerate(down, 1)]

    def nav(curve):
        return sum((a - p * (1 + hb)) / (1 + r) ** m for m, (a, p, r) in enumerate(zip(ca, cp, curve), 1))

    e = {}
    e["scr_zins_up"] = max(0, nav(spot) - nav(up))
    e["scr_zins_down"] = max(0, nav(spot) - nav(down))
    # Art. 165(2): die Richtung mit dem groessten Netto-Wert entscheidet, bei Gleichstand der Brutto-Wert
    netz = [x if (y := netz_sz(wb, 9 + k, i)) is None else y for k, x in enumerate(v("in_netto_markt"))]
    nu = netz[0] if netz[0] is not None else e["scr_zins_up"]
    nd = netz[1] if netz[1] is not None else e["scr_zins_down"]
    up_binds = nu > nd or (nu == nd and e["scr_zins_up"] > e["scr_zins_down"])
    e["scr_zins"] = e["scr_zins_up"] if up_binds else e["scr_zins_down"]
    s1 = mv("typ1") * A * (0.39 + sa) + (mv("strat") + mv("lte")) * A * 0.22
    s2 = (mv("typ2") * A + mv("sonst")) * (0.49 + sa)   # Sonstige: Art. 168(3)
    s3 = mv("infra") * A * (0.30 + 0.77 * sa)
    e["scr_aktien1"], e["scr_aktien2"], e["scr_aktien_infra"] = s1, s2, s3
    o = s2 + s3
    e["scr_aktien"] = math.sqrt(s1 * s1 + 2 * 0.75 * s1 * o + o * o)
    e["scr_immo"] = mv("immo") * I * 0.25
    e["scr_spread"] = sum(num(m) * S * spread_factor(k, num(d))
                          for k, (m, d) in enumerate(zip(v("in_spread_1"), v("in_spread_2"))))
    e["scr_fx"] = 0.25 * ((fw("typ1") + fw("typ2") + fw("infra") + fw("strat") + fw("lte")) * A + fw("immo") * I
                          + (fw("corp") + fw("darl")) * S + fw("staat") + fw("verbr") + fw("cash") + fw("sonst") + fw("hypo"))
    assets = ((mv("typ1") + mv("typ2") + mv("infra") + mv("strat") + mv("lte")) * A + mv("immo") * I
              + (mv("corp") + mv("darl")) * S + mv("staat") + mv("verbr") + mv("sonst"))
    ct, g = [3, 3, 3, 1.5, 1.5, 1.5, 1.5], [12, 12, 21, 27, 73, 73, 73]
    conc = []
    for exp, cqs, art in zip(v("in_konz_2"), v("in_konz_3"), v("in_konz_4")):
        q = 5 if cqs is None else math.ceil(cqs)
        schwelle, faktor = ct[q], g[q]
        if art == "Pfandbrief" and q <= 1:      # Art. 187(1)
            schwelle = 15
        elif art == "Immobilie":                # Art. 187(2)
            schwelle, faktor = 10, 12
        conc.append(max(0, num(exp) - schwelle / 100 * assets) * faktor / 100)
    e["scr_konz"] = math.sqrt(sum(c * c for c in conc))
    vec = [e[n] for n in MK]
    e["scr_markt_summe"] = sum(vec)
    a_, b_ = (0, 0) if up_binds else (0.5, 0.25)
    corr = [[1, a_, a_, b_, 0, .25], [a_, 1, .75, .75, 0, .25], [a_, .75, 1, .5, 0, .25],
            [b_, .75, .5, 1, 0, .25], [0, 0, 0, 0, 1, 0], [.25, .25, .25, .25, 0, 1]]
    e["scr_markt"] = math.sqrt(sum(vec[x] * corr[x][y] * vec[y] for x in range(6) for y in range(6)))
    netto = lambda k, brutto: netz[k] if netz[k] is not None else brutto
    y1, y2, y3 = netto(2, e["scr_aktien1"]), netto(3, e["scr_aktien2"]), netto(4, e["scr_aktien_infra"])
    w = [nu if up_binds else nd, math.sqrt(y1 * y1 + 2 * 0.75 * y1 * (y2 + y3) + (y2 + y3) ** 2),
         netto(5, e["scr_immo"]), netto(6, e["scr_spread"]), netto(8, e["scr_konz"]), netto(7, e["scr_fx"])]
    e["scr_markt_n"] = math.sqrt(sum(w[x] * corr[x][y] * w[y] for x in range(6) for y in range(6)))
    e["_richtung"] = "up" if up_binds else "down"
    return e


# ------------------------------------------------------------------- Grenzfaelle
def variant(tmp, name, change):
    wb = load_workbook(TESTFILE)
    change(wb)
    path = tmp / f"{name}.xlsx"
    wb.save(path)
    return path


def set_corr(value):
    def change(wb):
        for nm in ["corr_Markt_up", "corr_Markt_down"]:
            for k, c in enumerate(cells(wb, nm)):
                row, col = divmod(k, 6)
                c.value = 1 if row == col else value
    return change


def rand_faelle(wb):
    """Zinsanstieg massgeblich (CF getauscht), negative Zinsen (Floor), gelieferte Kurve ueber FSP."""
    ohne_netto_markt(wb)
    a, p = cells(wb, "in_CF_Aktiva"), cells(wb, "in_CF_Passiva")
    for x, y in zip(a, p):
        x.value, y.value = y.value, x.value
    for m, c in enumerate(cells(wb, "in_Spot"), 1):
        c.value = -0.012 + 0.0008 * m
    for m in range(21, 41):
        cells(wb, "in_Spot_up_ext")[m - 1].value = 0.03
        cells(wb, "in_Spot_down_ext")[m - 1].value = 0.005


def netto_entscheidet(wb):
    """Brutto ist der Anstieg groesser, netto der Rueckgang."""
    rand_faelle(wb)
    for c, x in zip(cells(wb, "in_netto_markt"), [10, 50]):
        c.value = x


def ohne_netto_markt(wb):
    leere_netto_sz(wb)
    for c in cells(wb, "in_netto_markt"):
        c.value = None


def shocks_zero(wb):
    for nm in ["p_eq_typ1", "p_eq_typ2", "p_eq_infra", "p_eq_infra_sa", "p_eq_strat", "p_eq_lte", "p_immo", "p_fx",
               "p_s_up", "p_b_up", "p_s_down", "p_b_down", "p_spread_a", "p_spread_b", "p_konz_g"]:
        for c in cells(wb, nm):
            c.value = 0
    cells(wb, "in_symadj")[0].value = 0
    cells(wb, "in_UFR")[0].value = None   # ohne Extrapolation, sonst bleibt der Rundungsrest der Eingabekurve
    ohne_netto_markt(wb)


def main():
    with tempfile.TemporaryDirectory() as d:
        tmp = Path(d)
        files = {"basis": TESTFILE,
                 "korr1": variant(tmp, "korr1", set_corr(1)),
                 "korr0": variant(tmp, "korr0", set_corr(0)),
                 "null": variant(tmp, "null", shocks_zero),
                 "rand": variant(tmp, "rand", rand_faelle),
                 "wahl": variant(tmp, "wahl", netto_entscheidet)}
        manifest = tmp / "manifest.json"
        manifest.write_text(json.dumps({"files": [str(p) for p in files.values()], "names": NAMES}), "utf-8")
        out = tmp / "werte.json"
        subprocess.run(["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                        str(HERE / "export_werte.ps1"), "-Manifest", str(manifest), "-Out", str(out)], check=True)
        res = json.loads(out.read_text("utf-8-sig"))
        wb_rand = load_workbook(files["rand"])
        wb_wahl = load_workbook(files["wahl"])
    got = {k: res[str(p)] for k, p in files.items()}

    wb = load_workbook(TESTFILE)
    worst, fails = 0.0, []

    def check(label, excel, soll):
        nonlocal worst
        diff = abs(excel - soll)
        worst = max(worst, diff)
        if not diff <= 1e-6 * max(1, abs(soll)):
            fails.append(f"{label}: Excel {excel} / Soll {soll}")

    print(f"{'Kennzahl':18}" + "".join(f"{'Szen. ' + str(i + 1):>12}" for i in range(5)))
    exp = [expected(wb, i) for i in range(5)]
    for nm in NAMES:
        print(f"{nm:18}" + "".join(f"{got['basis'][nm][i]:12.2f}" for i in range(5)))
        for i in range(5):
            check(f"{nm} S{i + 1}", got["basis"][nm][i], exp[i][nm])
    print("massgebliche Zinsrichtung:", [e["_richtung"] for e in exp])
    n_einzel = len(NAMES) * 5 * 3
    exp_wahl = [expected(wb_wahl, i) for i in range(5)]
    for nm in NAMES:
        for i in range(5):
            check(f"Auswahlregel {nm} S{i + 1}", got["wahl"][nm][i], exp_wahl[i][nm])
    print("Auswahlregel, massgebliche Zinsrichtung:", [e["_richtung"] for e in exp_wahl])
    exp_rand = [expected(wb_rand, i) for i in range(5)]
    for nm in NAMES:
        for i in range(5):
            check(f"Randfaelle {nm} S{i + 1}", got["rand"][nm][i], exp_rand[i][nm])
    print("Randfaelle, massgebliche Zinsrichtung:", [e["_richtung"] for e in exp_rand])
    print("Randfaelle, Zins up/down S1:", round(got["rand"]["scr_zins_up"][0], 2),
          round(got["rand"]["scr_zins_down"][0], 2))
    for i in range(5):
        vec = [got["korr1"][n][i] for n in MK]
        check(f"Korrelation 1 = lineare Summe S{i + 1}", got["korr1"]["scr_markt"][i], sum(vec))
        vec = [got["korr0"][n][i] for n in MK]
        check(f"Korrelation 0 = Wurzel Quadratsumme S{i + 1}", got["korr0"]["scr_markt"][i],
              math.sqrt(sum(x * x for x in vec)))
        check(f"alle Schocks 0 -> SCR Markt 0, S{i + 1}", got["null"]["scr_markt"][i], 0)
    print(f"\nEinzelvergleiche: {n_einzel}, Grenzfaelle: 15, groesste Abweichung: {worst:.2e} TEUR")
    if fails:
        print("ABWEICHUNGEN:", *fails, sep="\n  ")
        sys.exit(1)
    print("Alle Vergleiche bestanden.")


if __name__ == "__main__":
    main()
