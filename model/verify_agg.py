"""Unabhaengige Nachrechnung von Gegenpartei, OpRisk und Aggregation gegen Excel.

Die Modulwerte Markt und Leben kommen aus den Nachrechnungen in verify_markt / verify_leben,
nicht aus Excel. Aufruf: python verify_agg.py
"""
import json
import math
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook

import verify_leben
import verify_markt
from verify_markt import HERE, TESTFILE, cells, leere_netto_sz, netz_sz, num, values, variant

NAMES = ["scr_cpty1", "scr_cpty2", "scr_cpty", "scr_cpty_n", "scr_op", "bscr", "nbscr", "agg_fdb", "adj_tp",
         "adj_dt", "scr_vor_steuer", "scr"]
C = [[1, .25, .25, .25, .25], [.25, 1, .25, .25, .5], [.25, .25, 1, .25, 0], [.25, .25, .25, 1, 0],
     [.25, .5, 0, 0, 1]]
PD = [0.00002, 0.0001, 0.0005, 0.0024, 0.012, 0.042, 0.042]


def expected(wb, i):
    one = lambda n: num(values(wb, n)[0])
    hb = 1 + num(values(wb, "in_hebel_BE")[i])
    names = [(num(lgd), int(q)) for lgd, q in zip(values(wb, "in_cpty1_2"), values(wb, "in_cpty1_3")) if lgd]
    T = sum(lgd for lgd, _ in names)
    # Doppelsumme ueber einzelne Adressen (gleichwertig zur Gruppierung nach PD)
    v_inter = sum(PD[a] * (1 - PD[a]) * PD[b] * (1 - PD[b]) / (1.25 * (PD[a] + PD[b]) - PD[a] * PD[b]) * x * y
                  for x, a in names for y, b in names)
    v_intra = sum(1.5 * PD[a] * (1 - PD[a]) / (2.5 - PD[a]) * x * x for x, a in names)
    sig = math.sqrt(v_inter + v_intra)
    d1 = 0 if T == 0 else 3 * sig if sig <= .07 * T else 5 * sig if sig <= .20 * T else T
    d2 = 0.9 * one("in_cpty2_alt") + one("in_cpty2_default") + 0.15 * one("in_cpty2_sonst")
    cp = math.sqrt(d1 * d1 + 1.5 * d1 * d2 + d2 * d2)
    cp_n = values(wb, "in_netto_cpty")[0]
    cp_n = cp if cp_n is None else cp_n
    y = netz_sz(wb, 18, i)
    cp_n = cp_n if y is None else y

    m = verify_markt.expected(wb, i)
    l = verify_leben.expected(wb, i)
    intang = 0.8 * max(0, num(values(wb, "in_bilanz_1")[0]) + num(values(wb, "in_bilanz_2")[0]))

    def bscr(vec):
        return math.sqrt(sum(vec[a] * C[a][b] * vec[b] for a in range(5) for b in range(5))) + intang

    B = bscr([m["scr_markt"], cp, l["scr_leben"], 0, 0])
    NB = bscr([m["scr_markt_n"], cp_n, l["scr_leben_n"], 0, 0])
    fdb = sum(num(x) for x in values(wb, "in_bestand_3")) * hb
    tp = max(min(B - NB, fdb), 0) if values(wb, "in_SchalterLACTP")[0] == "Ja" else 0
    E, pE, Eu, pEu = (one(f"in_op_{k}") for k in ["Praemie", "PraemieVj", "PraemieFLV", "PraemieFLVVj"])
    prem = 0.04 * (E - Eu) + max(0, 0.04 * (E - 1.2 * pE - (Eu - 1.2 * pEu)))
    prov = 0.0045 * max(0, (one("in_op_TP") - one("in_op_TPFLV")) * hb)
    op = min(0.3 * B, max(prem, prov)) + 0.25 * one("in_op_KostenFLV")
    verlust = B - tp + op
    dt = 0
    if values(wb, "in_SchalterLACDT")[0] == "Ja":
        dt = max(0, min(one("in_Steuersatz") * verlust, one("in_DTL") + one("in_DTA_werthaltig")))
    return {"scr_cpty1": d1, "scr_cpty2": d2, "scr_cpty": cp, "scr_cpty_n": cp_n, "scr_op": op, "bscr": B,
            "nbscr": NB, "agg_fdb": fdb, "adj_tp": tp, "adj_dt": dt, "scr_vor_steuer": verlust, "scr": verlust - dt,
            "_sig": sig / T if T else 0}


def put(name, *vals):
    def change(wb):
        for c, v in zip(cells(wb, name), vals):
            c.value = v
    return change


def many(*changes):
    def change(wb):
        for f in changes:
            f(wb)
    return change


def korr(value):
    def change(wb):
        for k, c in enumerate(cells(wb, "corr_BSCR")):
            r, s = divmod(k, 5)
            c.value = 1 if r == s else value
    return change


def main():
    cases = {
        "basis": None,
        # Szenario 2-5 ohne eigene Netto-Werte: Rueckfall auf den Basiswert
        "ohne_sz": leere_netto_sz,
        "extern_ohne_lac": many(put("in_MethodeLeben", "Extern"), put("in_SchalterLACTP", "Nein"),
                                put("in_SchalterLACDT", "Nein")),
        # FDB und latente Steuern als bindende Grenze, Typ 1 im 5-sigma-Bereich
        "grenzen": many(put("in_bestand_3", 500, 0, 0, 0, 0), put("in_DTL", 100), put("in_DTA_werthaltig", 0),
                        put("in_cpty1_3", 4, 4, 4)),
        # Typ 1: sigma > 20 %, Praemienwachstum ueber 20 % nicht bindend
        "cpty_voll": many(put("in_cpty1_3", 5, None, None), put("in_cpty1_2", 1500, None, None),
                          put("in_op_PraemieVj", 9000)),
    }
    with tempfile.TemporaryDirectory() as d:
        tmp = Path(d)
        files = {k: (TESTFILE if f is None else variant(tmp, k, f)) for k, f in cases.items()}
        edge = {"korr1": variant(tmp, "korr1", korr(1)), "korr0": variant(tmp, "korr0", korr(0))}
        manifest, out = tmp / "m.json", tmp / "w.json"
        allf = {**files, **edge}
        extra = ["scr_markt", "scr_leben", "scr_markt_n", "scr_leben_n", "agg_intang"]
        manifest.write_text(json.dumps({"files": [str(p) for p in allf.values()], "names": NAMES + extra}), "utf-8")
        subprocess.run(["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                        str(HERE / "export_werte.ps1"), "-Manifest", str(manifest), "-Out", str(out)], check=True)
        res = json.loads(out.read_text("utf-8-sig"))
        got = {k: res[str(p)] for k, p in allf.items()}
        books = {k: load_workbook(p) for k, p in files.items()}

    worst, fails, n_cmp, n_edge = 0.0, [], 0, 0

    def check(label, excel, soll):
        nonlocal worst
        worst = max(worst, abs(excel - soll))
        if not abs(excel - soll) <= 1e-6 * max(1, abs(soll)):
            fails.append(f"{label}: Excel {excel} / Soll {soll}")

    exps = {k: [expected(wb, i) for i in range(5)] for k, wb in books.items()}
    for case in cases:
        for i in range(5):
            for nm in NAMES:
                check(f"{case} {nm} S{i + 1}", got[case][nm][i], exps[case][i][nm])
                n_cmp += 1
    print(f"{'Szenario 1':16}" + "".join(f"{c:>17}" for c in cases))
    for nm in NAMES:
        print(f"{nm:16}" + "".join(f"{got[c][nm][0]:17.2f}" for c in cases))
    print("sigma/LGD:", {c: round(exps[c][0]["_sig"], 3) for c in cases})
    for i in range(5):
        for case, fn in [("korr1", sum), ("korr0", lambda v: math.sqrt(sum(x * x for x in v)))]:
            g = got[case]
            for b, s in [("bscr", ""), ("nbscr", "_n")]:
                vec = [g["scr_markt" + s][i], g["scr_cpty" + s][i], g["scr_leben" + s][i]]
                check(f"{case} {b} S{i + 1}", g[b][i] - g["agg_intang"][i], fn(vec))
                n_edge += 1
    print(f"\nEinzelvergleiche: {n_cmp}, Grenzfaelle: {n_edge}, groesste Abweichung: {worst:.2e} TEUR")
    if fails:
        print("ABWEICHUNGEN:", *fails[:30], sep="\n  ")
        sys.exit(1)
    print("Alle Vergleiche bestanden.")


if __name__ == "__main__":
    main()
