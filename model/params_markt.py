"""Marktrisiko-Parameter.

Quelle: Delegierte Verordnung (EU) 2015/35, konsolidierte Fassung mit Stand 30.01.2027
(CELEX 02015R0035-20270130, inkl. Delegierter VO (EU) 2026/269), abgerufen am 22.12.2026.
Alle Werte in Prozent, wie im Verordnungstext; build_model.py teilt durch 100.
"""

# Art. 166(2)(d), 167(2)(d): Laufzeit, s_up, b_up, s_down, b_down
ZINS = """
1 61 2.14 58 1.16
2 53 1.86 51 0.99
3 49 1.72 44 0.83
4 46 1.61 40 0.74
5 45 1.58 40 0.71
6 41 1.44 38 0.67
7 37 1.30 37 0.63
8 34 1.19 38 0.62
9 32 1.12 39 0.61
10 30 1.05 40 0.61
11 30 1.05 41 0.60
12 30 1.05 42 0.60
13 30 1.05 43 0.59
14 29 1.02 44 0.58
15 28 0.98 45 0.57
16 28 0.98 47 0.56
17 27 0.95 48 0.55
18 26 0.91 49 0.54
19 26 0.91 49 0.52
20 25 0.88 50 0.50
21 25 0.87 49 0.49
22 24 0.85 50 0.49
23 24 0.82 51 0.48
24 23 0.80 51 0.48
25 22 0.78 52 0.47
26 22 0.76 52 0.46
27 21 0.74 53 0.45
28 21 0.72 53 0.44
29 20 0.70 53 0.42
30 20 0.69 53 0.41
31 20 0.70 53 0.40
32 20 0.71 53 0.39
33 20 0.71 54 0.37
34 20 0.71 54 0.36
35 20 0.71 54 0.35
36 20 0.72 54 0.34
37 21 0.72 55 0.33
38 21 0.72 55 0.32
39 21 0.73 56 0.31
40 21 0.73 57 0.30
41 21 0.74 57 0.29
42 21 0.74 58 0.28
43 21 0.75 59 0.27
44 21 0.75 61 0.26
45 21 0.75 62 0.25
46 21 0.75 62 0.23
47 21 0.75 63 0.22
48 21 0.74 64 0.21
49 21 0.74 64 0.19
50 21 0.73 65 0.18
"""
ZINS_B_AB_60 = 0      # b fuer Laufzeiten >= 60 (up und down)
ZINS_S_AB_90 = 20     # s fuer Laufzeiten >= 90 (up und down)

# Art. 167(1): Untergrenze fuer gesenkte Zinsen (Laufzeit, Floor); dazwischen linear
ZINS_FLOOR = [(1, -1.25), (7, -1.25), (20, -0.893)]

# Art. 176(3)/(4): (a, b) je Durationsband [bis 5, 5-10, 10-15, 15-20, ueber 20]
SPREAD_BAENDER = [0, 5, 10, 15, 20]
SPREAD = {
    "CQS 0": [(0, 0.9), (4.5, 0.5), (7.0, 0.5), (9.5, 0.5), (12.0, 0.5)],
    "CQS 1": [(0, 1.1), (5.5, 0.6), (8.5, 0.5), (11.0, 0.5), (13.5, 0.5)],
    "CQS 2": [(0, 1.4), (7.0, 0.7), (10.5, 0.5), (13.0, 0.5), (15.5, 0.5)],
    "CQS 3": [(0, 2.5), (12.5, 1.5), (20.0, 1.0), (25.0, 1.0), (30.0, 0.5)],
    "CQS 4": [(0, 4.5), (22.5, 2.5), (35.0, 1.8), (44.0, 0.5), (46.6, 0.5)],
    "CQS 5": [(0, 7.5), (37.5, 4.2), (58.5, 0.5), (61.0, 0.5), (63.5, 0.5)],
    "CQS 6": [(0, 7.5), (37.5, 4.2), (58.5, 0.5), (61.0, 0.5), (63.5, 0.5)],
    # Art. 176(4) kennt ein Band 10-20: a(15) = 23,5 + 1,2 * 5 = 29,5
    "Ohne Rating": [(0, 3.0), (15.0, 1.7), (23.5, 1.2), (29.5, 1.2), (35.5, 0.5)],
    # Art. 180(1) in der Ursprungsfassung (CELEX 32015R0035): bis 5 Jahre 0,7 % bzw. 0,9 % x dur, darueber
    # min(3,5 % bzw. 4,5 % + 0,5 % x (dur - 5); 1). Die Fassung 30.01.2027 verweist auf eine Tabelle, die im Text fehlt.
    "Pfandbrief CQS 0": [(0, 0.7), (3.5, 0.5), (6.0, 0.5), (8.5, 0.5), (11.0, 0.5)],
    "Pfandbrief CQS 1": [(0, 0.9), (4.5, 0.5), (7.0, 0.5), (9.5, 0.5), (12.0, 0.5)],
}

# Art. 185 (Schwelle CT) und Art. 186 (Faktor g), Bonitaetsstufe 0..6
KONZ = [(3, 12), (3, 12), (3, 21), (1.5, 27), (1.5, 73), (1.5, 73), (1.5, 73)]

# Name: (Wert, Quelle, Zahlenformat); Prozentwerte als Dezimalzahl
SKALARE = {
    "p_eq_typ1": (0.39, "Art. 169(1)(c)", "0%"),
    "p_eq_typ2": (0.49, "Art. 169(2)(c)", "0%"),
    "p_eq_infra": (0.30, "Art. 169(3)(c)", "0%"),
    "p_eq_infra_sa": (0.77, "Art. 169(3)(c): Anteil der symmetrischen Anpassung", "0%"),
    "p_eq_strat": (0.22, "Art. 169(1)(a), (2)(a)", "0%"),
    "p_eq_lte": (0.22, "Art. 169(1)(b), (2)(b)", "0%"),
    "p_eq_corr": (0.75, "Art. 168(4)", "0.00"),
    "p_eq_symadj_max": (0.13, "Art. 172(4): Betragsgrenze", "0%"),
    "p_immo": (0.25, "Art. 174", "0%"),
    "p_fx": (0.25, "Art. 188(3), (4)", "0%"),
    "p_ufr_schock": (0.0015, "Art. 166(2a)(a), 167(2a)(a): 15 Basispunkte", "0.00%"),
    "p_konz_ct_pfand": (0.15, "Art. 187(1): Pfandbriefe mit CQS 0 oder 1", "0%"),
    "p_konz_ct_immo": (0.10, "Art. 187(2): einzelne Immobilie", "0%"),
    "p_konz_g_immo": (0.12, "Art. 187(2): einzelne Immobilie", "0%"),
    "p_spread_dur_min": (1, "Art. 176(2): Mindestduration (Jahre)", "0"),
    "p_konz_ohne": (5, "Art. 182(11): Stufe ohne Rating", "0"),
}

# Art. 164(3): Zins, Aktien, Immobilien, Spread, Konzentration, Waehrung; A/B je Zinsrichtung
def korr_markt(A, B):
    return [[1, A, A, B, 0, 0.25],
            [A, 1, 0.75, 0.75, 0, 0.25],
            [A, 0.75, 1, 0.5, 0, 0.25],
            [B, 0.75, 0.5, 1, 0, 0.25],
            [0, 0, 0, 0, 1, 0],
            [0.25, 0.25, 0.25, 0.25, 0, 1]]


KORR_MARKT_UP = korr_markt(0, 0)
KORR_MARKT_DOWN = korr_markt(0.5, 0.25)


# ----------------------------------------------------------------- Lebensversicherung
# Gleiche Quelle. Name: (Wert, Quelle, Zahlenformat)
SKALARE.update({
    "p_mort": (0.15, "Art. 137(1), Art. 91", "0%"),
    "p_long": (0.20, "Art. 138(1), Art. 92", "0%"),
    "p_dis_j1": (0.35, "Art. 139(a), Art. 93", "0%"),
    "p_dis_folge": (0.25, "Art. 139(b), Art. 93", "0%"),
    "p_dis_reakt": (0.20, "Art. 139(c), Art. 93", "0%"),
    "p_lapse_up": (0.50, "Art. 142(2), Art. 95(1)", "0%"),
    "p_lapse_down": (0.50, "Art. 142(3), Art. 95(2)", "0%"),
    "p_lapse_mass": (0.40, "Art. 142(6)(b)", "0%"),
    "p_lapse_mass_gruppe": (0.70, "Art. 142(6)(a)", "0%"),
    "p_exp_niveau": (0.10, "Art. 140(a), Art. 94", "0%"),
    "p_exp_infl": (0.01, "Art. 140(b), Art. 94", "0.0%"),
    "p_rev": (0.03, "Art. 141", "0%"),
    "p_cat": (0.0015, "Art. 143(1), Art. 96", "0.00%"),
    "p_simpl_wachstum": (1.1, "Art. 92, 93: Faktor 1,1", "0.00"),
    "p_simpl_lapse_min_up": (0.67, "Art. 95(1): Mindeststornorate", "0%"),
    "p_simpl_lapse_min_down": (0.40, "Art. 95(2): Mindeststornorate", "0%"),
})

# Art. 136(3), Reihenfolge wie in der Verordnung
LEBEN = ["Sterblichkeit", "Langlebigkeit", "Invaliditaet", "Kosten", "Revision", "Storno", "Katastrophe"]
KORR_LEBEN = [[1, -0.25, 0.25, 0.25, 0, 0, 0.25],
              [-0.25, 1, 0, 0.25, 0.25, 0.25, 0],
              [0.25, 0, 1, 0.5, 0, 0, 0.25],
              [0.25, 0.25, 0.5, 1, 0.5, 0.5, 0.25],
              [0, 0.25, 0, 0.5, 1, 0, 0],
              [0, 0.25, 0, 0.5, 0, 1, 0.25],
              [0.25, 0, 0.25, 0.25, 0, 0.25, 1]]


# ------------------------------------------- Gegenpartei, OpRisk, Aggregation
SKALARE.update({
    "p_op_praem_leben": (0.04, "Art. 204(3)", "0.0%"),
    "p_op_tp_leben": (0.0045, "Art. 204(4)", "0.00%"),
    "p_op_wachstum": (1.2, "Art. 204(3): Wachstumsschwelle", "0.00"),
    "p_op_flv": (0.25, "Art. 204(1)", "0%"),
    "p_op_cap": (0.30, "Art. 204(1)", "0%"),
    "p_cpty2_alt": (0.90, "Art. 202", "0%"),
    "p_cpty2_def": (1.00, "Art. 202", "0%"),
    "p_cpty2_sonst": (0.15, "Art. 202", "0%"),
    "p_cpty_corr": (0.75, "Art. 189(1): 1,5 = 2 x 0,75", "0.00"),
    "p_cpty_q_low": (3, "Art. 200(1)", "0"),
    "p_cpty_q_high": (5, "Art. 200(2)", "0"),
    "p_cpty_s_low": (0.07, "Art. 200(1)", "0%"),
    "p_cpty_s_high": (0.20, "Art. 200(2)", "0%"),
    "p_cpty_v_inter": (1.25, "Art. 201(2)", "0.00"),
    "p_cpty_v_intra": (1.5, "Art. 201(3)", "0.00"),
    "p_cpty_v_intra_n": (2.5, "Art. 201(3)", "0.00"),
    "p_intang": (0.80, "Art. 203", "0%"),
})
# Art. 199(2), Prozent, CQS 0..6; Stufe 7 = Bank oder VU aus gleichwertigem Drittstaat ohne Rating, Art. 199(6), (7)
PD = [0.002, 0.01, 0.05, 0.24, 1.2, 4.2, 4.2, 0.5]

# Richtlinie 2009/138/EG, Anhang IV Nr. 1: Markt, Gegenpartei, Leben, Kranken, Nichtleben
KORR_BSCR = [[1, 0.25, 0.25, 0.25, 0.25],
             [0.25, 1, 0.25, 0.25, 0.5],
             [0.25, 0.25, 1, 0.25, 0],
             [0.25, 0.25, 0.25, 1, 0],
             [0.25, 0.5, 0, 0, 1]]


# ------------------------------------------------------------------- Eigenmittel
SKALARE.update({
    "p_t1_min": (0.50, "Art. 82(1)(a)", "0%"),
    "p_t3_max": (0.15, "Art. 82(1)(b)", "0%"),
    "p_t23_max": (0.50, "Art. 82(1)(c)", "0%"),
    "p_t1r_max": (0.20, "Art. 82(3)", "0%"),
})
