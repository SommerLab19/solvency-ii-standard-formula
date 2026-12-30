def je_szenario(zeile, basis):
    """Netto-Wert: Szenario 2-5 aus in_netto_sz, sonst bzw. bei leerer Zelle der Wert des Basisszenarios."""
    zelle = f"INDEX(in_netto_sz,{zeile},MAX(1,{{i}}-1))"
    return f"IF({{i}}=1,{basis},IF(ISNUMBER({zelle}),{zelle},{basis}))"


# Modul Marktrisiko; wird von build_model.py per exec eingebunden (nutzt dessen Helfer).

# --------------------------------------------------- Blatt Zinskurven (Hilfsrechnung)
s = ws["Zinskurven"]
title(s, "Zinskurven je Szenario",
      "Basis = Spot + Parallelverschiebung. Schock: r x (1+s_up) + b_up bzw. MAX(r x (1-s_down) - b_down; Floor). "
      "Ueber dem FSP: Extrapolation nach Art. 46 mit den gestressten Groessen von Zins_Extrapolation (oder gelieferte Kurve).")
widths(s, 9, 10, 10, 10, 10, 10, 10, 13)
ZCOLS = ["Laufzeit", "s_up", "b_up", "s_down", "b_down", "Floor", "h = Jahre ueber FSP", "Gewicht LLFR (1-e^-ah)/(ah)"]
for i in range(1, N_SCEN + 1):
    ZCOLS += [f"Basis {i}", f"Up {i}", f"Down {i}"]
ZCOLS += ["Kontrolle: Basis 1 extrapoliert", "Abweichung (Basispunkte)"]
header(s, 4, ZCOLS)
FIRST_IN = int(wb.defined_names["in_Laufzeit"].attr_text.split("$")[2].rstrip(":"))


def interp(col, m):
    # lineare Interpolation in p_zins (Laufzeiten 1..50, 60, 90); ab 90 konstant
    k = f"MATCH({m},p_zins_lz,1)"
    return (f"=IF({m}>=INDEX(p_zins_lz,ROWS(p_zins_lz)),INDEX({col},ROWS(p_zins_lz)),"
            f"INDEX({col},{k})+(INDEX({col},{k}+1)-INDEX({col},{k}))*({m}-INDEX(p_zins_lz,{k}))"
            f"/(INDEX(p_zins_lz,{k}+1)-INDEX(p_zins_lz,{k})))")


for z in range(100):
    r_, ri = 5 + z, FIRST_IN + z
    m = f"A{r_}"
    put(s, m, f"=Input!A{ri}", fmt="0")
    for col, rng in zip("BCDE", ["p_s_up", "p_b_up", "p_s_down", "p_b_down"]):
        put(s, f"{col}{r_}", interp(rng, m), fmt="0.00%")
    put(s, f"F{r_}", f"=IF({m}<=p_floor_lz2,p_floor_w2,IF({m}>=p_floor_lz3,p_floor_w3,"
                     f"p_floor_w2+(p_floor_w3-p_floor_w2)*({m}-p_floor_lz2)/(p_floor_lz3-p_floor_lz2)))", fmt="0.000%")
    put(s, f"G{r_}", f"=IF(MIN(ze_aktiv)=1,MAX(0,{m}-in_FSP),0)", fmt="0")
    put(s, f"H{r_}", f'=IF(G{r_}>0,(1-EXP(-in_alpha*G{r_}))/(in_alpha*G{r_}),"")', fmt="0.0000")
    for i in range(N_SCEN):
        base, up, down = (get_column_letter(9 + 3 * i + k) for k in range(3))
        shift = f"INDEX(in_hebel_Zins,{i + 1})/10000"
        ueber_fsp = f"AND(G{r_}>0"

        def extra(c):
            """Art. 46(1a), (1b): r = ((1+r_FSP)^FSP * exp(h*f_h))^(1/m) - 1"""
            u, l = f"INDEX(ze_ufr_{c},{i + 1})", f"INDEX(ze_llfr_{c},{i + 1})"
            return (f"((1+INDEX(ze_rfsp_{c},{i + 1}))^in_FSP*EXP(G{r_}*({u}+({l}-{u})*H{r_})))^(1/{m})-1")

        put(s, f"{base}{r_}", f"=N(Input!B{ri})+{shift}", fmt="0.000%")
        put(s, f"{up}{r_}", f"=IF({ueber_fsp},ISNUMBER(Input!E{ri})),Input!E{ri}+{shift},IF(G{r_}>0,{extra('up')},{base}{r_}*(1+B{r_})+C{r_}))",
            fmt="0.000%")
        put(s, f"{down}{r_}", f"=IF({ueber_fsp},ISNUMBER(Input!F{ri})),MAX(Input!F{ri}+{shift},F{r_}),"
                              f"MAX(IF(G{r_}>0,{extra('down')},{base}{r_}*(1-D{r_})-E{r_}),F{r_}))", fmt="0.000%")
        if i == 0:
            put(s, f"X{r_}", f'=IF(G{r_}>0,{extra("base")},"")', fmt="0.000%")
            put(s, f"Y{r_}", f'=IF(AND(G{r_}>0,ISNUMBER(Input!B{ri})),(X{r_}-{base}{r_})*10000,"")', fmt="0.00")
for i in range(N_SCEN):
    for k, nm in enumerate(["r_base", "r_up", "r_down"]):
        col = get_column_letter(9 + 3 * i + k)
        name(f"{nm}_{i + 1}", "Zinskurven", f"{col}5:{col}104")
s.freeze_panes = "B5"
for nm, col in [("z_s_up", "B"), ("z_b_up", "C"), ("z_s_down", "D"), ("z_b_down", "E"), ("z_floor", "F"),
                ("z_kontrolle", "Y")]:
    name(nm, "Zinskurven", f"{col}5:{col}104")

# ------------------------------------------- Blatt Zins_Extrapolation (Art. 46, 166(2a), 167(2a))
P_ = "0.000%;-0.000%;0.000%"


def ze_block(titel, c, vz):
    """c: base/up/down. Stufe 1: Nullkuponzins je Stuetzstelle, Stufe 2: Terminzinsen, Stufe 3: LLFR und UFR."""
    def rate(m, basis):
        if c == "base":
            return basis
        if c == "up":
            return f"{basis}*(1+INDEX(z_s_up,{m}))+INDEX(z_b_up,{m})"
        return f"MAX({basis}*(1-INDEX(z_s_down,{m}))-INDEX(z_b_down,{m}),INDEX(z_floor,{m}))"

    def wenn(f):
        return f"=IF({{akt}}=1,{f},0)"
    art = {"base": "Eingabekurve", "up": "r x (1+s) + b, Art. 166(2)", "down": "r x (1-s) - b, mindestens Floor, Art. 167(1), (2)"}[c]
    rows = [("Nullkuponzins letzte liquide Laufzeit vor dem FSP", None, art,
             wenn(rate("in_llfr_start", "INDEX(r_base_{i},in_llfr_start)")), f"r0{c}", P_),
            ("Nullkuponzins am FSP", f"ze_rfsp_{c}", art, wenn(rate("in_FSP", "INDEX(r_base_{i},in_FSP)")), f"rF{c}", P_),
            ("Terminzins bis zum FSP (stetig)", None, "ln[ (1+r_FSP)^FSP / (1+r_vor)^vor ] / (FSP - vor), Art. 46(1c)(a)",
             wenn(f"LN((1+{{rF{c}}})^in_FSP/(1+{{r0{c}}})^in_llfr_start)/(in_FSP-in_llfr_start)"), f"f0{c}", P_)]
    for k, lz in enumerate([25, 30, 40, 50], 1):
        mk = f"INDEX(in_llfr_Label,{k})"
        beob = (f"IF(ISNUMBER(INDEX(in_llfr_2,{k})),INDEX(in_llfr_2,{k})+INDEX(in_hebel_Zins,{{i}})/10000,INDEX(r_base_{{i}},{mk}))")
        rows.append((f"Terminzins FSP bis {lz} Jahre (nur bei Gewicht > 0)", None, "wie oben, ab FSP; Art. 46(1c)(b)",
                     f"=IF(AND({{akt}}=1,N(INDEX(in_llfr_1,{k}))>0),LN((1+{rate(mk, beob)})^{mk}/(1+{{rF{c}}})^in_FSP)"
                     f"/({mk}-in_FSP),0)", f"f{k}{c}", P_))
    rows += [("Letzter liquider Terminzins LLFR", f"ze_llfr_{c}", "gewichtetes Mittel der Terminzinsen, Art. 46(1c)",
              f"=(1-SUM(in_llfr_1))*{{f0{c}}}+" + "+".join(f"N(INDEX(in_llfr_1,{k}))*{{f{k}{c}}}" for k in range(1, 5)),
              f"L{c}", P_),
             ("Ultimate Forward Rate, stetig", f"ze_ufr_{c}",
              {"base": "ln(1 + UFR), Art. 46(1b)", "up": "ln(1 + UFR + 0,15 %), Art. 166(2a)(a)",
               "down": "ln(1 + UFR - 0,15 %), Art. 167(2a)(a)"}[c],
              wenn(f"LN(1+in_UFR+INDEX(in_hebel_Zins,{{i}})/10000{vz})"), f"U{c}", P_)]
    return (titel, rows)


calc_sheet("Zins_Extrapolation", "Extrapolation der Zinskurve ueber den First Smoothing Point", [
    ("Steuerung", [("Extrapolation aktiv (1 = ja, 0 = Eingaben UFR, FSP, Alpha oder letzte liquide Laufzeit fehlen)", "ze_aktiv",
                    "Ohne diese Eingaben gilt naeherungsweise die Formel fuer Laufzeiten bis zum FSP",
                    "=IF(AND(ISNUMBER(in_UFR),N(in_FSP)>N(in_llfr_start),N(in_llfr_start)>=1,N(in_alpha)>0),1,0)", "akt", "0")]),
    ze_block("Basis", "base", ""),
    ze_block("Zinsanstieg", "up", "+p_ufr_schock"),
    ze_block("Zinsrueckgang", "down", "-p_ufr_schock"),
])


# --------------------------------------------------------------- Blatt SCR_Markt
def h(x):
    return f"(1+N(INDEX(in_hebel_{x},{{i}})))"


HA, HI, HS, HB = h("Aktien"), h("Immo"), h("Spread"), h("BE")
SA = "N(in_symadj)"


def pv(cf, curve):
    return f"SUMPRODUCT({cf},(1+{curve}_{{i}})^(-in_Laufzeit))"


def zinsblock(label, curve, key, expl):
    return (label, [
        ("Barwert zinssensitive Anlagen", None, "Summe CF / (1+r)^t", "=" + pv("in_CF_Aktiva", curve), f"{key}A"),
        ("Barwert Verpflichtungen", None, "inkl. Hebel Best Estimate", "=" + pv("in_CF_Passiva", curve) + "*" + HB,
         f"{key}P"),
        ("Basiseigenmittel aus Cashflows", None, "Anlagen minus Verpflichtungen", f"={{{key}A}}-{{{key}P}}",
         f"{key}N"),
    ] + ([("Kapitalanforderung", f"scr_zins_{key}", expl, f"=MAX(0,{{baseN}}-{{{key}N}})", f"z{key}")]
         if key != "base" else []))


spread_rows = []
for k, lab in enumerate(SPREAD_ROWS):
    mv = f"N(INDEX(in_spread_1,{k + 1}))*{HS}"
    d = f"MAX(p_spread_dur_min,N(INDEX(in_spread_2,{k + 1})))"
    band = f"MAX(1,SUMPRODUCT((p_spread_band<{d})*1))"   # Baender: "mehr als x bis y", Obergrenze inklusive
    spread_rows += [
        (f"{lab}: Faktor stress", None, "a + b x (Duration - Bandgrenze), hoechstens 100 %; " + (
            "Art. 180(1), Faktoren der Ursprungsfassung" if "Pfandbrief" in lab else "Art. 176"),
         f"=MIN(1,INDEX(p_spread_a,{k + 1},{band})+INDEX(p_spread_b,{k + 1},{band})*({d}-INDEX(p_spread_band,{band})))",
         f"sf{k}", "0.00%"),
        (f"{lab}: Kapitalanforderung", None, "Marktwert x Faktor; Art. 180" if "Pfandbrief" in lab else "Marktwert x Faktor", f"={mv}*{{sf{k}}}", f"sk{k}"),
    ]
spread_mv = "+".join(f"N(INDEX(in_spread_1,{k + 1}))" for k in range(len(SPREAD_ROWS)))

# Berechnungsbasis Konzentration: ohne fondsgebundene Anlagen (Art. 184(2)(a)) und ohne
# Einlagen (Gegenparteimodul, Art. 184(2)(d))
assets = (f"(N(in_mv_typ1)+N(in_mv_typ2)+N(in_mv_infra)+N(in_mv_strat)+N(in_mv_lte))*{HA}+N(in_mv_immo)*{HI}"
          f"+(N(in_mv_corp)+N(in_mv_darl))*{HS}+N(in_mv_staat)+N(in_mv_verbr)+N(in_mv_sonst)")   # ohne Hypotheken Art. 191
konz_rows = [("Berechnungsbasis Assets", None, "ohne fondsgebundene Anlagen und Einlagen, Art. 184(2)",
              "=" + assets, "kA")]
for k in range(15):
    cqs = f"IF(ISNUMBER(INDEX(in_konz_3,{k + 1})),ROUNDUP(INDEX(in_konz_3,{k + 1}),0),p_konz_ohne)"   # Art. 182(4)
    typ = f"INDEX(in_konz_4,{k + 1})"
    ct = (f'IF({typ}="Immobilie",p_konz_ct_immo,IF(AND({typ}="Pfandbrief",{cqs}<=1),p_konz_ct_pfand,'
          f'INDEX(p_konz_ct,{cqs}+1)))')
    g = f'IF({typ}="Immobilie",p_konz_g_immo,INDEX(p_konz_g,{cqs}+1))'
    konz_rows.append((f"Adresse {k + 1}: Conc", None, "MAX(0; Exposure - CT x Assets) x g; Art. 183-187",
                      f"=MAX(0,N(INDEX(in_konz_2,{k + 1}))-{ct}*{{kA}})*{g}",
                      f"k{k}"))
konz_sum = "=SQRT(SUMSQ(" + ",".join(f"{{k{k}}}" for k in range(15)) + "))"

fx = (f"=(N(in_fw_typ1)+N(in_fw_typ2)+N(in_fw_infra)+N(in_fw_strat)+N(in_fw_lte))*{HA}+N(in_fw_immo)*{HI}"
      f"+(N(in_fw_corp)+N(in_fw_darl))*{HS}+N(in_fw_staat)+N(in_fw_verbr)+N(in_fw_cash)+N(in_fw_sonst)+N(in_fw_hypo)")

VEK = "{v1}:{v6}"
markt = (f"=IF({{dir}}=1,SQRT(SUMPRODUCT(MMULT(corr_Markt_up,{VEK}),{VEK})),"
         f"SQRT(SUMPRODUCT(MMULT(corr_Markt_down,{VEK}),{VEK})))")

pos = calc_sheet("SCR_Markt", "Marktrisiko", [
    zinsblock("Zinsrisiko: Basis", "r_base", "base", ""),
    zinsblock("Zinsrisiko: Anstieg", "r_up", "up", "Verlust an Basiseigenmitteln, Art. 166"),
    zinsblock("Zinsrisiko: Rueckgang", "r_down", "down", "Verlust an Basiseigenmitteln mit Floor, Art. 167"),
    ("Aktienrisiko", [
        ("Marktwert Typ 1 (ohne strategisch/langfristig)", None, "inkl. Hebel", f"=N(in_mv_typ1)*{HA}", "a1"),
        ("Marktwert strategisch und langfristig (als Typ 1)", None, "Annahme: beide Typ 1",
         f"=(N(in_mv_strat)+N(in_mv_lte))*{HA}", "a1s"),
        ("Marktwert Typ 2 und sonstige Anlagen", None, "inkl. Hebel; Sonstige ohne Hebel, Art. 168(3)",
         f"=N(in_mv_typ2)*{HA}+N(in_mv_sonst)", "a2"),
        ("Marktwert qualifizierte Infrastruktur", None, "inkl. Hebel", f"=N(in_mv_infra)*{HA}", "a3"),
        ("Kapitalanforderung Typ 1", "scr_aktien1", "MW x (39 % + SA) + strategisch/langfristig x 22 %",
         f"={{a1}}*(p_eq_typ1+{SA})+N(in_mv_strat)*{HA}*p_eq_strat+N(in_mv_lte)*{HA}*p_eq_lte", "s1"),
        ("Kapitalanforderung Typ 2", "scr_aktien2", "MW x (49 % + SA)", f"={{a2}}*(p_eq_typ2+{SA})", "s2"),
        ("Kapitalanforderung Infrastruktur", "scr_aktien_infra", "MW x (30 % + 77 % x SA)",
         f"={{a3}}*(p_eq_infra+p_eq_infra_sa*{SA})", "s3"),
        ("Aktienrisiko aggregiert", "scr_aktien", "Art. 168(4): Korrelation 0,75 zwischen Typ 1 und uebrigen",
         "=SQRT({s1}^2+2*p_eq_corr*{s1}*({s2}+{s3})+({s2}+{s3})^2)", "sa"),
    ]),
    ("Immobilienrisiko", [
        ("Marktwert vor Schock", None, "inkl. Hebel", f"=N(in_mv_immo)*{HI}", "i0"),
        ("Marktwert nach Schock", None, "Art. 174", "={i0}*(1-p_immo)", "i1"),
        ("Kapitalanforderung", "scr_immo", "Differenz", "={i0}-{i1}", "si"),
    ]),
    ("Spreadrisiko (Anleihen und Darlehen, Art. 176)", spread_rows + [
        ("Kapitalanforderung Spread", "scr_spread", "Summe ueber alle Bonitaetsstufen",
         "=" + "+".join(f"{{sk{k}}}" for k in range(len(SPREAD_ROWS))), "sp"),
    ]),
    ("Waehrungsrisiko", [
        ("Fremdwaehrungsexposure", None, "ohne fondsgebundene Anlagen; keine Passiva in Fremdwaehrung", fx, "f0"),
        ("Kapitalanforderung", "scr_fx", "Exposure x 25 %, Art. 188", "={f0}*p_fx", "sfx"),
    ]),
    ("Konzentrationsrisiko", konz_rows + [
        ("Kapitalanforderung Konzentration", "scr_konz", "Wurzel der Quadratsumme, Art. 183", konz_sum, "sko"),
    ]),
    ("Aggregation Marktrisiko (Vektor in der Reihenfolge der Korrelationsmatrix)", [
        ("Massgebliche Zinsrichtung (1 = Anstieg, 0 = Rueckgang)", None, "nach Netto-Wert, Art. 165(2); bei Gleichstand nach Brutto",
         "=IF({yup}>{ydown},1,IF({yup}<{ydown},0,IF({zup}>{zdown},1,0)))", "dir", "0"),
        ("Zinsrisiko massgeblich", "scr_zins", "Brutto-Wert der massgeblichen Richtung, Art. 165", "=IF({dir}=1,{zup},{zdown})",
         "v1"),
        ("Aktienrisiko", None, "", "={sa}", "v2"),
        ("Immobilienrisiko", None, "", "={si}", "v3"),
        ("Spreadrisiko", None, "", "={sp}", "v4"),
        ("Konzentrationsrisiko", None, "", "={sko}", "v5"),
        ("Waehrungsrisiko", None, "", "={sfx}", "v6"),
        ("Summe ohne Diversifikation", "scr_markt_summe", "Vergleichsgroesse", "=SUM({v1}:{v6})", "vs"),
        ("SCR Markt", "scr_markt",
         "Wurzel aus v' x Korr x v; Matrix je nachdem, ob Anstieg oder Rueckgang massgeblich ist (Art. 164(3))",
         markt, "vm"),
    ]),
    ("Netto: Ueberschuesse reagieren (Art. 206); ohne Eingabe auf Input = brutto", [
        (f"{lab} netto", None, "", "=" + je_szenario(9 + k, f"IF(ISNUMBER(INDEX(in_netto_markt,{k})),INDEX(in_netto_markt,{k}),{{{ref}}})"), key)
        for k, (lab, ref, key) in enumerate([
            ("Zins Anstieg", "zup", "yup"), ("Zins Rueckgang", "zdown", "ydown"), ("Aktien Typ 1", "s1", "y1"),
            ("Aktien Typ 2", "s2", "y2"), ("Infrastrukturaktien", "s3", "y3"), ("Immobilien", "si", "x3"),
            ("Spread", "sp", "x4"), ("Waehrung", "sfx", "x6"), ("Konzentration", "sko", "x5")], 1)
    ] + [
        ("Zinsrisiko netto (Vektor)", None, "", "=IF({dir}=1,{yup},{ydown})", "w1"),
        ("Aktienrisiko netto (Vektor)", None, "Art. 168(4)", "=SQRT({y1}^2+2*p_eq_corr*{y1}*({y2}+{y3})+({y2}+{y3})^2)", "w2"),
        ("Immobilien netto (Vektor)", None, "", "={x3}", "w3"),
        ("Spread netto (Vektor)", None, "", "={x4}", "w4"),
        ("Konzentration netto (Vektor)", None, "", "={x5}", "w5"),
        ("Waehrung netto (Vektor)", None, "", "={x6}", "w6"),
        ("SCR Markt netto", "scr_markt_n", "gleiche Matrix wie brutto",
         "=IF({dir}=1,SQRT(SUMPRODUCT(MMULT(corr_Markt_up,{w1}:{w6}),{w1}:{w6})),"
         "SQRT(SUMPRODUCT(MMULT(corr_Markt_down,{w1}:{w6}),{w1}:{w6})))"),
    ]),
])

# ------------------------------------------------------------------------ Checks
CHECKS_MARKT = [
    ("Zinskurve fuer alle Cashflow-Jahre vorhanden",
     '=IF(COUNT(in_CF_Aktiva)+COUNT(in_CF_Passiva)=0,"OFFEN",IF(SUMPRODUCT((((in_CF_Aktiva<>"")+(in_CF_Passiva<>""))>0)'
     '*(in_Spot=""))=0,"OK","FEHLER"))'),
    ("Zins ueber dem FSP: Eingaben fuer die Extrapolation vorhanden (sonst Naeherung)",
     '=IF(MIN(ze_aktiv)=1,"OK","OFFEN")'),
    ("Zins ueber dem FSP: Extrapolation trifft die eingegebene Basiskurve auf 1 Basispunkt",
     '=IF(COUNT(z_kontrolle)=0,"OFFEN",IF(MAX(MAX(z_kontrolle),-MIN(z_kontrolle))<=1,"OK","WARNUNG"))'),
    ("LLFR-Gewichte zwischen 0 und 100 %",
     '=IF(AND(MIN(in_llfr_1)>=0,SUM(in_llfr_1)<=1),"OK","FEHLER")'),
    ("Symmetrische Anpassung vorhanden und innerhalb der Grenze",
     '=IF(NOT(ISNUMBER(in_symadj)),"OFFEN",IF(ABS(in_symadj)<=p_eq_symadj_max,"OK","FEHLER"))'),
    ("Spread-Marktwerte = Unternehmensanleihen + Darlehen",
     f'=IF(COUNT(in_spread_1)=0,"OFFEN",IF(ABS({spread_mv}-N(in_mv_corp)-N(in_mv_darl))<1,"OK","FEHLER"))'),
    ("Keine Verbriefungen (nicht modelliert)",
     '=IF(N(in_mv_verbr)+SUM(in_spread_3)=0,"OK","FEHLER")'),
    ("Fremdwaehrung je Klasse <= Marktwert",
     '=IF(SUMPRODUCT((in_anlagen_2>in_anlagen_1)*1)=0,"OK","FEHLER")'),
    ("Aktienaggregation zwischen Maximum und Summe",
     '=IF(SUM(scr_aktien)=0,"OFFEN",IF(AND(scr_aktien_akt<=scr_aktien1_akt+scr_aktien2_akt+scr_aktien_infra_akt+0.001,'
     'scr_aktien_akt>=MAX(scr_aktien1_akt,scr_aktien2_akt,scr_aktien_infra_akt)-0.001),"OK","FEHLER"))'),
    ("SCR Markt <= Summe der Untermodule",
     '=IF(SUM(scr_markt)=0,"OFFEN",IF(SUMPRODUCT((scr_markt>scr_markt_summe+0.001)*1)=0,"OK","FEHLER"))'),
]

OFFEN_MARKT = [
    ("Methodik", "LLFR-Gewichte: EIOPA fuehrt fuer EUR 100 % auf den Terminzins 15-20 Jahre, ausdruecklich vorlaeufig "
                 "(EIOPA-BoS-26-198, Tabelle 2). Nach der endgueltigen Festlegung auf Input anpassen."),
    ("Quelle", "Pfandbriefe im Spreadrisiko (Art. 180(1)): Die Fassung vom 30.01.2027 verweist auf eine Tabelle, die im "
               "Text fehlt. Das Modell nutzt die Faktoren der Ursprungsfassung (0,7 % bzw. 0,9 % je Jahr bis 5 Jahre, danach "
               "3,5 % bzw. 4,5 % + 0,5 % je Jahr). Bei einer Berichtigung im Amtsblatt auf Parameter anpassen. Pfandbriefe ab "
               "CQS 2 gehoeren in die normalen Zeilen."),
    ("Umfang", "Kein Look-through fuer Fonds (Art. 84); Fonds muessen vor der Eingabe zerlegt werden."),
    ("Annahme", "Konzentration: Exposures werden nicht mit den Szenariohebeln veraendert, die Berechnungsbasis schon."),
    ("Annahme", "Zins-Cashflows sind unabhaengig vom Zinsniveau (keine Optionen, keine Ueberschussanpassung)."),
    ("Annahme", "Szenariohebel Aktien, Immobilien und Spread veraendern Marktwerte, nicht die Zins-Cashflows."),
    ("Annahme", "Strategische und langfristige Aktienanlagen zaehlen zu Typ 1; die Voraussetzungen (Art. 105a, 171) "
                "werden nicht geprueft."),
    ("Annahme", "Spread: eine Duration je Bonitaetsstufe (statt je Anleihe)."),
    ("Umfang", "Nicht modelliert: Verbriefungen, Kreditderivate, Infrastruktur-Unternehmensaktien (Art. 169(4): 36 % + 92 % x SA), "
               "qualifizierte Infrastrukturanleihen."),
    ("Annahme", "Konzentration: Staatsadressen mit Faktor 0 (Art. 187(3)) nicht in die Adressliste eintragen."),
    ("Annahme", "Waehrung: alle Fremdwaehrungen zusammengefasst, nur Aktivseite (Long-Positionen)."),
    ("Annahme", "Fondsgebundene Anlagen werden nicht geschockt (Gegenlauf in den Verpflichtungen)."),
]
