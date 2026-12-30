# ERFUNDENE Testwerte, nur um die Formeln zu pruefen. Keine Markt- oder Unternehmensdaten.
# Wird von build_model.py --testdaten per exec eingebunden.
s = ws["Input"]
ws["Readme"]["A3"] = "TESTDATEI: alle Eingaben sind erfunden und dienen nur der Formelpruefung."
ws["Readme"]["A3"].font = Font(name=F, size=11, bold=True, color="C00000")


def cells(nm):
    ref = wb.defined_names[nm].attr_text.split("!")[1].replace("$", "")
    got = s[ref]
    if not isinstance(got, tuple):
        return [got]
    return [c for row in got for c in row]


def fill(nm, values):
    for c, v in zip(cells(nm), values):
        c.value = v


fill("in_symadj", [0.02])
fill("in_FSP", [20])
fill("in_UFR", [0.033])
import math
_z = [round(0.02 + 0.012 * (1 - 0.9 ** m), 6) for m in range(1, 21)]
# ueber dem FSP (20) Extrapolation nach Art. 46 mit LLFR = Terminzins 15-20, UFR 3,3 %, Alpha 11 %
_l, _u = math.log((1 + _z[19]) ** 20 / (1 + _z[14]) ** 15) / 5, math.log(1.033)
for _h in range(1, 81):
    _f = _u + (_l - _u) * (1 - math.exp(-0.11 * _h)) / (0.11 * _h)
    _z.append(round(((1 + _z[19]) ** 20 * math.exp(_h * _f)) ** (1 / (20 + _h)) - 1, 6))
fill("in_Spot", _z)
fill("in_CF_Aktiva", [round(9000 * 0.94 ** m) for m in range(1, 41)])
fill("in_CF_Passiva", [round(6000 * 0.97 ** m) for m in range(1, 61)])
for key, mv, fw in [("staat", 30000, 0), ("corp", 40000, 4000), ("darl", 5000, 0), ("typ1", 8000, 2000),
                    ("typ2", 3000, 1500), ("infra", 1000, 0), ("strat", 1500, 0), ("lte", 500, 0),
                    ("immo", 9000, 500), ("cash", 2000, 200), ("flv", 12000, 3000), ("sonst", 700, 0)]:
    fill(f"in_mv_{key}", [mv])
    fill(f"in_fw_{key}", [fw])
# CQS 0-6, ohne Rating, Pfandbrief CQS 0 und 1 (Summe = Unternehmensanleihen und Pfandbriefe + Darlehen)
fill("in_spread_1", [1000, 7000, 15000, 10000, 2000, 1000, 500, 1500, 4000, 3000])
fill("in_spread_2", [3.5, 7, 12.5, 18, 25, 0.5, 6, 11, 6, 4])
fill("in_konz_1", ["Emittent A", "Emittent B", "Emittent C", "Emittent D", "Pfandbriefbank E"])
fill("in_konz_2", [6000, 2500, 4000, 1000, 4000])
fill("in_konz_3", [1, 2, 3, None, 0])
fill("in_konz_4", ["Standard"] * 4 + ["Pfandbrief"])
# Szenarien: Zeilenweise Hebel, Spalte 1 = Basis
for nm, vals in [("in_hebel_Zins", [0, 100, 0, 0, -100]), ("in_hebel_Aktien", [0, 0, -0.3, 0, 0]),
                 ("in_hebel_Immo", [0, 0, -0.1, 0, 0]), ("in_hebel_Spread", [0, 0, 0, -0.05, 0]),
                 ("in_hebel_BE", [0, 0, 0, 0, 0.05])]:
    fill(nm, vals)
for c, v in zip(cells("in_SzenarioNamen"), ["Basis", "Zins +100bp", "Aktien/Immo Crash", "Spreadausweitung",
                                            "Zins -100bp, BE +5%"]):
    c.value = v

# ---- Leben
fill("in_CAR", [round(50000 * 0.9 ** m) for m in range(1, 41)])
for nm, val in [("in_q_mort", 0.004), ("in_dur_mort", 11.4), ("in_q_long", 0.012), ("in_dur_long", 14),
                ("in_BE_long", 25000), ("in_CAR1", 20000), ("in_CAR2", 19000), ("in_d1", 0.003), ("in_d2", 0.0032),
                ("in_dur_dis", 9), ("in_t_dis", 0.08), ("in_BE_dis", 4000), ("in_EI", 800), ("in_dur_exp", 12),
                ("in_infl", 0.02), ("in_lapse_up", 0.04), ("in_n_up", 8), ("in_S_up", 3000),
                ("in_S_up_gruppe", 500), ("in_lapse_down", 0.04), ("in_n_down", 6), ("in_S_down", 1200),
                ("in_BE_rev", 2000), ("in_CAR_cat", 45000), ("in_BE_basis", 90000)]:
    fill(nm, [val])
fill("in_vnetto", [20, 300, 100, 900, 200, 500, 400, 60, 30])
# Reihenfolge SHOCKS; Massenstorno hat brutto nicht den groessten, netto aber den groessten Wert
fill("in_extern_1", [90200, 91500, 90600, 92400, 90300, 92000, 91200, 90060, 90100])
fill("in_extern_2", [90080, 90600, 90250, 90500, 90120, 90900, 90500, 90030, 90040])

# ---- Gegenpartei, OpRisk, Steuern, Bilanz, Netto Markt
fill("in_cpty1_1", ["Rueckversicherer A", "Bank B", "Bank C"])
fill("in_cpty1_2", [1500, 1200, 800])
fill("in_cpty1_3", [1, 2, 3])
fill("in_cpty2_alt", [100])
fill("in_cpty2_default", [50])
fill("in_cpty2_sonst", [400])
for nm, val in [("in_op_Praemie", 9000), ("in_op_PraemieVj", 7000), ("in_op_PraemieFLV", 2000),
                ("in_op_PraemieFLVVj", 1800), ("in_op_TP", 90000), ("in_op_TPFLV", 12000), ("in_op_KostenFLV", 120),
                ("in_Steuersatz", 0.30), ("in_DTL", 2500), ("in_DTA_werthaltig", 500)]:
    fill(nm, [val])
fill("in_bestand_3", [18000, 1000, 5000, 500, 0])
fill("in_bilanz_1", [200])
fill("in_bilanz_2", [-100])
fill("in_netto_markt", [0, 9000, 2500, 1100, 250, 1400, 4500, 1500, 600])
fill("in_netto_cpty", [200])

# ---- Bilanz und Eigenmittel (ueberschreibt die Bilanzwerte oben)
fill("in_bestand_2", [55000, 3000, 18000, 2000, 12000])
# Immat, Kapitalanlagen, DTA, uebrige Aktiva, BE, Risikomarge, DTL, Nachrang, uebrige Verb.
fill("in_bilanz_1", [200, 105000, 0, 1500, 95000, 0, 0, 3000, 6000])
fill("in_bilanz_2", [-100, 7700, 0, 0, -5000, 2000, 2500, 0, -500])
# Grundkapital, Ueberschussfonds, Dividenden, T1r, T2, T3, ergaenzend, Abzug
fill("in_om_1", [5000, 2000, 300, 1000, 1500, 500, 400, 100])

# ---- Netto je Szenario 2-5 (erfunden): Basiswerte mit Faktoren skaliert
_netto = [20, 300, 100, 900, 200, 500, 400, 60, 30] + [0, 9000, 2500, 1100, 250, 1400, 4500, 1500, 600] + [200]
for _k, _f in enumerate([0.90, 0.80, 1.05, 1.15]):
    fill(f"in_nsz_{_k + 1}", [round(x * _f) for x in _netto])
