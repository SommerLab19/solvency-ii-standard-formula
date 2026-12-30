"""Unabhaengige Nachrechnung des Lebensmoduls gegen Excel. Aufruf: python verify_leben.py"""
import json
import math
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook

from verify_markt import HERE, TESTFILE, cells, leere_netto_sz, netz_sz, num, values, variant

K = ["mort", "long", "dis", "lapse_up", "lapse_down", "lapse_mass", "exp", "rev", "cat"]
AGG = ["mort", "long", "dis", "exp", "rev", "lapse", "cat"]
C = [[1, -.25, .25, .25, 0, 0, .25], [-.25, 1, 0, .25, .25, .25, 0], [.25, 0, 1, .5, 0, 0, .25],
     [.25, .25, .5, 1, .5, .5, .25], [0, .25, 0, .5, 1, 0, 0], [0, .25, 0, .5, 0, 1, .25],
     [.25, 0, .25, .25, 0, .25, 1]]
NAMES = [f"scr_{k}{s}" for k in K + ["lapse", "leben"] for s in ["", "_n"]]


def expected(wb, i):
    one = lambda n: num(values(wb, n)[0])
    hb = 1 + num(values(wb, "in_hebel_BE")[i])
    hz = num(values(wb, "in_hebel_Zins")[i]) / 1e4
    spot = [num(x) + hz for x in values(wb, "in_Spot")]
    car = [num(x) for x in values(wb, "in_CAR")]
    q, n = one("in_q_mort"), round(one("in_dur_mort"))
    v = {}
    v["mort"] = 0.15 * q * sum(car[k - 1] * (1 - q) ** (k - 1) / (1 + spot[k - 1]) ** (k - .5) for k in range(1, n + 1))
    n = one("in_dur_long")
    v["long"] = 0.2 * one("in_q_long") * n * 1.1 ** ((n - 1) / 2) * one("in_BE_long") * hb
    n = one("in_dur_dis")
    v["dis"] = (0.35 * one("in_CAR1") * one("in_d1") + 0.25 * 1.1 ** ((n - 3) / 2) * (n - 1) * one("in_CAR2") * one("in_d2")
                + 0.2 * 1.1 ** ((n - 1) / 2) * one("in_t_dis") * n * one("in_BE_dis") * hb)
    ei, n, inf = one("in_EI"), one("in_dur_exp"), one("in_infl")
    # Annuitaet numerisch: Integral-freie geschlossene Form mit i != 0
    ann = lambda r: n if r == 0 else ((1 + r) ** n - 1) / r
    v["exp"] = 0.1 * ei * n + ei * (ann(inf + 0.01) - ann(inf))
    v["lapse_up"] = 0.5 * max(one("in_lapse_up"), 0.67) * one("in_n_up") * one("in_S_up")
    v["lapse_down"] = 0.5 * max(one("in_lapse_down"), 0.40) * one("in_n_down") * one("in_S_down")
    v["lapse_mass"] = 0.4 * (one("in_S_up") - one("in_S_up_gruppe")) + 0.7 * one("in_S_up_gruppe")
    v["rev"] = 0.03 * one("in_BE_rev") * hb
    v["cat"] = 0.0015 * one("in_CAR_cat")

    extern = values(wb, "in_MethodeLeben")[0] == "Extern"
    base = one("in_BE_basis")
    g, netto = {}, {}
    for k, nm in enumerate(K):
        if extern:
            a, b = values(wb, "in_extern_1")[k], values(wb, "in_extern_2")[k]
            g[nm] = max(0, a - base) * hb if a is not None else 0
            netto[nm] = max(0, b - base) * hb if b is not None else g[nm]
        else:
            b = values(wb, "in_vnetto")[k]
            g[nm] = v[nm]
            netto[nm] = b if b is not None else g[nm]
        y = netz_sz(wb, k, i)
        if y is not None:
            netto[nm] = y
    drei = ["lapse_up", "lapse_down", "lapse_mass"]
    netto["lapse"] = max(netto[k] for k in drei)
    g["lapse"] = max(g[k] for k in drei if netto[k] == netto["lapse"])
    out = {}
    for suffix, d in [("", g), ("_n", netto)]:
        vec = [d[k] for k in AGG]
        out.update({f"scr_{k}{suffix}": d[k] for k in K + ["lapse"]})
        out[f"scr_leben{suffix}"] = math.sqrt(sum(vec[x] * C[x][y] * vec[y] for x in range(7) for y in range(7)))
    return out


def extern(wb):
    cells(wb, "in_MethodeLeben")[0].value = "Extern"


def ohne_netto(wb):
    leere_netto_sz(wb)
    for c in cells(wb, "in_vnetto"):
        c.value = None


def korr(value):
    def change(wb):
        for k, c in enumerate(cells(wb, "corr_Leben")):
            r, s = divmod(k, 7)
            c.value = 1 if r == s else value
    return change


def shocks_zero(wb):
    for nm in ["p_mort", "p_long", "p_dis_j1", "p_dis_folge", "p_dis_reakt", "p_lapse_up", "p_lapse_down",
               "p_lapse_mass", "p_lapse_mass_gruppe", "p_exp_niveau", "p_exp_infl", "p_rev", "p_cat"]:
        cells(wb, nm)[0].value = 0
    ohne_netto(wb)


def main():
    with tempfile.TemporaryDirectory() as d:
        tmp = Path(d)
        files = {"vereinfacht": TESTFILE, "extern": variant(tmp, "extern", extern),
                 "ohne_netto": variant(tmp, "ohne", ohne_netto), "korr1": variant(tmp, "korr1", korr(1)),
                 "korr0": variant(tmp, "korr0", korr(0)), "null": variant(tmp, "null", shocks_zero)}
        manifest, out = tmp / "m.json", tmp / "w.json"
        manifest.write_text(json.dumps({"files": [str(p) for p in files.values()], "names": NAMES}), "utf-8")
        subprocess.run(["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                        str(HERE / "export_werte.ps1"), "-Manifest", str(manifest), "-Out", str(out)], check=True)
        res = json.loads(out.read_text("utf-8-sig"))
        got = {k: res[str(p)] for k, p in files.items()}
        books = {k: load_workbook(files[k]) for k in ["vereinfacht", "extern", "ohne_netto"]}

    worst, fails, n_cmp, n_edge = 0.0, [], 0, 0

    def check(label, excel, soll):
        nonlocal worst
        worst = max(worst, abs(excel - soll))
        if not abs(excel - soll) <= 1e-6 * max(1, abs(soll)):
            fails.append(f"{label}: Excel {excel} / Soll {soll}")

    for case, wb in books.items():
        print(f"\n[{case}]  Werte Szenario 1 (brutto / netto)")
        for i in range(5):
            exp_ = expected(wb, i)
            for nm in NAMES:
                check(f"{case} {nm} S{i + 1}", got[case][nm][i], exp_[nm])
                n_cmp += 1
        for k in K + ["lapse", "leben"]:
            print(f"  {k:12}{got[case]['scr_' + k][0]:12.2f}{got[case]['scr_' + k + '_n'][0]:12.2f}")
    for i in range(5):
        for s in ["", "_n"]:
            for case, fn in [("korr1", sum), ("korr0", lambda v: math.sqrt(sum(x * x for x in v)))]:
                vec = [got[case][f"scr_{k}{s}"][i] for k in AGG]
                check(f"{case}{s} S{i + 1}", got[case][f"scr_leben{s}"][i], fn(vec))
                n_edge += 1
            check(f"Schocks 0{s} S{i + 1}", got["null"][f"scr_leben{s}"][i], 0)
            n_edge += 1
    print(f"\nEinzelvergleiche: {n_cmp}, Grenzfaelle: {n_edge}, groesste Abweichung: {worst:.2e} TEUR")
    if fails:
        print("ABWEICHUNGEN:", *fails[:30], sep="\n  ")
        sys.exit(1)
    print("Alle Vergleiche bestanden.")


if __name__ == "__main__":
    main()
