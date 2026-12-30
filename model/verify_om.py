"""Unabhaengige Nachrechnung von Eigenmitteln und Solvenzquote gegen Excel. Aufruf: python verify_om.py"""
import json
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook

import verify_agg
from verify_markt import HERE, TESTFILE, num, values, variant

NAMES = ["om_aktiva", "om_passiva", "om_ueberschuss", "om_ausgleich", "om_t1u", "om_t1r", "om_t2", "om_t3",
         "om_t1r_a", "om_t1_a", "om_t2_a", "om_t3_a", "om_anrechenbar", "quote"]


def expected(wb, i):
    v = lambda n: [num(x) for x in values(wb, n)]
    mv = lambda k: num(values(wb, f"in_mv_{k}")[0])
    h = lambda x: v(f"in_hebel_{x}")[i]
    bil = [a + b for a, b in zip(v("in_bilanz_1"), v("in_bilanz_2"))]
    cap, surplus, div, t1r, t2n, t3n, anc, abzug = v("in_om_1")
    spot = v("in_Spot")

    def nav(shift):   # Verpflichtungen inkl. Hebel Best Estimate, wie im Zinsmodul
        return sum((a - p * (1 + h("BE"))) / (1 + r + shift) ** m
                   for m, (a, p, r) in enumerate(zip(v("in_CF_Aktiva"), v("in_CF_Passiva"), spot), 1))

    dm = ((mv("typ1") + mv("typ2") + mv("infra") + mv("strat") + mv("lte")) * h("Aktien") + mv("immo") * h("Immo")
          + (mv("corp") + mv("darl")) * h("Spread"))
    aktiva = sum(bil[:4]) + dm + nav(h("Zins") / 1e4) - nav(0)
    passiva = sum(bil[4:]) + bil[4] * h("BE")
    ueber = aktiva - passiva
    dta = max(0, bil[2] - bil[6])
    ar = ueber - div - cap - surplus - dta
    u, t2, t3 = cap + surplus + ar - abzug, t2n + anc, t3n + dta
    scr = verify_agg.expected(wb, i)["scr"]
    ra = min(t1r, 0.25 * max(0, u))
    a2 = min(t2 + t1r - ra, 0.5 * scr)
    a3 = max(0, min(t3, 0.15 * scr, 0.5 * scr - a2))
    e = u + ra + a2 + a3
    return dict(zip(NAMES, [aktiva, passiva, ueber, ar, u, t1r, t2, t3, ra, u + ra, a2, a3, e, e / scr]))


def put(name, *vals):
    def change(wb):
        sheet, ref = next(iter(wb.defined_names[name].destinations))
        got = wb[sheet][ref.replace("$", "")]
        cs = [got] if not isinstance(got, tuple) else [c for row in got for c in row]
        for c, x in zip(cs, vals):
            c.value = x
    return change


def many(*changes):
    def change(wb):
        for f in changes:
            f(wb)
    return change


def main():
    cases = {
        "basis": None,
        # alle Grenzen binden: viel Nachrang T1, T2 und T3 sowie latente Steueransprueche
        "grenzen": many(put("in_om_1", 5000, 2000, 300, 9000, 8000, 4000, 400, 100),
                        put("in_bilanz_1", 200, 105000, 6000, 1500, 95000, 0, 0, 21000, 6000)),
        # T3 wird durch die 15-%-Grenze begrenzt, T2 klein
        "t3": many(put("in_om_1", 5000, 2000, 300, 0, 0, 9000, 0, 0)),
    }
    with tempfile.TemporaryDirectory() as d:
        tmp = Path(d)
        files = {k: (TESTFILE if f is None else variant(tmp, k, f)) for k, f in cases.items()}
        manifest, out = tmp / "m.json", tmp / "w.json"
        manifest.write_text(json.dumps({"files": [str(p) for p in files.values()], "names": NAMES}), "utf-8")
        subprocess.run(["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                        str(HERE / "export_werte.ps1"), "-Manifest", str(manifest), "-Out", str(out)], check=True)
        res = json.loads(out.read_text("utf-8-sig"))
        got = {k: res[str(p)] for k, p in files.items()}
        books = {k: load_workbook(p) for k, p in files.items()}

    worst, fails, n = 0.0, [], 0
    for case, wb in books.items():
        for i in range(5):
            soll = expected(wb, i)
            for nm in NAMES:
                diff = abs(got[case][nm][i] - soll[nm])
                worst, n = max(worst, diff), n + 1
                if not diff <= 1e-6 * max(1, abs(soll[nm])):
                    fails.append(f"{case} {nm} S{i + 1}: Excel {got[case][nm][i]} / Soll {soll[nm]}")
    print(f"{'Szenario 1':16}" + "".join(f"{c:>14}" for c in cases))
    for nm in NAMES:
        print(f"{nm:16}" + "".join(f"{got[c][nm][0]:14.3f}" for c in cases))
    print("Basisdatei, Quote je Szenario:", [round(x, 3) for x in got["basis"]["quote"]])
    print(f"\nEinzelvergleiche: {n}, groesste Abweichung: {worst:.2e}")
    if fails:
        print("ABWEICHUNGEN:", *fails[:30], sep="\n  ")
        sys.exit(1)
    print("Alle Vergleiche bestanden.")


if __name__ == "__main__":
    main()
