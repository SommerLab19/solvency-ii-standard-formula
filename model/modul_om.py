# Eigenmittel und Solvenzquote; von build_model.py per exec eingebunden.
# Bilanzpositionen (Zeile in in_bilanz_*): 1 Immat., 2 Kapitalanlagen, 3 DTA, 4 uebrige Aktiva,
#   5 Best Estimate, 6 Risikomarge, 7 DTL, 8 Nachrang, 9 uebrige Verbindlichkeiten
# Eigenmittelbestandteile (in_om_1): 1 Grundkapital, 2 Ueberschussfonds, 3 Dividenden, 4 Nachrang T1,
#   5 Nachrang T2, 6 Tier 3, 7 ergaenzende Eigenmittel T2, 8 nicht verfuegbar
sii = lambda k: f"(N(INDEX(in_bilanz_1,{k}))+N(INDEX(in_bilanz_2,{k})))"
om = lambda k: f"N(INDEX(in_om_1,{k}))"
hv = lambda x: f"N(INDEX(in_hebel_{x},{{i}}))"
d_markt = (f"(N(in_mv_typ1)+N(in_mv_typ2)+N(in_mv_infra)+N(in_mv_strat)+N(in_mv_lte))*{hv('Aktien')}"
           f"+N(in_mv_immo)*{hv('Immo')}+(N(in_mv_corp)+N(in_mv_darl))*{hv('Spread')}")

calc_sheet("Own_Funds", "Eigenmittel und Solvenzquote", [
    ("Veraenderung durch die Szenariohebel (Basis = 0)", [
        ("Marktwerte Aktien, Immobilien, Spread-Anleihen", None, "Hebel x Marktwert", "=" + d_markt, "dm"),
        ("Zinsverschiebung (Barwert Anlagen minus Verpflichtungen)", None, "Cashflows aus Input; Verpflichtungen inkl. Hebel Best Estimate wie in SCR_Markt",
         "=SUMPRODUCT(in_CF_Aktiva,(1+r_base_{i})^(-in_Laufzeit)-(1+in_Spot)^(-in_Laufzeit))-(1+" + hv("BE")
         + ")*SUMPRODUCT(in_CF_Passiva,(1+r_base_{i})^(-in_Laufzeit)-(1+in_Spot)^(-in_Laufzeit))", "dz"),
        ("Best Estimate", None, "Hebel x Best Estimate der Bilanz (mindert den Ueberschuss)",
         f"=-{sii(5)}*{hv('BE')}", "db"),
    ]),
    ("Ueberleitung auf Solvency II (HGB + Umbewertung + Szenario)", [
        ("Aktiva Solvency II", "om_aktiva", "Positionen 1-4",
         "=" + "+".join(sii(k) for k in range(1, 5)) + "+{dm}+{dz}", "A"),
        ("Verbindlichkeiten Solvency II", "om_passiva", "Positionen 5-9",
         "=" + "+".join(sii(k) for k in range(5, 10)) + "-{db}", "P"),
        ("Ueberschuss Aktiva ueber Passiva", "om_ueberschuss", "", "={A}-{P}", "U"),
        ("Netto latente Steueransprueche", "om_dta_netto", "Art. 76(a)(iii)", f"=MAX(0,{sii(3)}-{sii(7)})", "dta"),
        ("Ausgleichsruecklage", "om_ausgleich",
         "Ueberschuss - Dividenden - Grundkapital - Ueberschussfonds - Netto-DTA, Art. 70(1)",
         f"={{U}}-{om(3)}-{om(1)}-{om(2)}-{{dta}}", "AR"),
    ]),
    ("Verfuegbare Eigenmittel", [
        ("Tier 1 unbeschraenkt", "om_t1u", "Grundkapital + Ueberschussfonds + Ausgleichsruecklage - Abzug, Art. 69",
         f"={om(1)}+{om(2)}+{{AR}}-{om(8)}", "u"),
        ("Tier 1 beschraenkt", "om_t1r", "Nachrangkapital, Art. 69(b)", "=" + om(4), "tr"),
        ("Tier 2", "om_t2", "Nachrang + ergaenzende Eigenmittel, Art. 72, 74", f"={om(5)}+{om(7)}", "t2"),
        ("Tier 3", "om_t3", "Nachrang/sonstiges + Netto-DTA, Art. 76", f"={om(6)}+{{dta}}", "t3"),
    ]),
    ("Anrechnung auf das SCR (Art. 82)", [
        ("SCR", None, "aus Aggregation", "=INDEX(scr,{i})", "S"),
        ("Tier 1 beschraenkt anrechenbar", "om_t1r_a", "weniger als 20 % des gesamten Tier 1, Art. 82(3)",
         "=MIN({tr},p_t1r_max/(1-p_t1r_max)*MAX(0,{u}))", "ra"),
        ("Tier 1 anrechenbar", "om_t1_a", "", "={u}+{ra}", "T1"),
        ("Tier 2 anrechenbar", "om_t2_a", "inkl. Ueberhang Tier 1 beschraenkt; max. 50 % SCR",
         "=MIN({t2}+{tr}-{ra},p_t23_max*{S})", "a2"),
        ("Tier 3 anrechenbar", "om_t3_a", "max. 15 % SCR und zusammen mit Tier 2 max. 50 % SCR",
         "=MAX(0,MIN({t3},p_t3_max*{S},p_t23_max*{S}-{a2}))", "a3"),
        ("Anrechnungsfaehige Eigenmittel SCR", "om_anrechenbar", "", "={T1}+{a2}+{a3}", "E"),
        ("Solvenzquote", "quote", "Anrechnungsfaehige Eigenmittel / SCR", '=IF({S}>0,{E}/{S},"")', None, "0.0%"),
    ]),
])

BIL = lambda k: f"(N(INDEX(in_bilanz_1,{k}))+N(INDEX(in_bilanz_2,{k})))"
offen = "COUNT(in_bilanz_1)=0"
CHECKS_OM = [
    ("Bilanz: Nachrang = Summe der Nachrangbestandteile",
     f'=IF({offen},"OFFEN",IF(ABS({BIL(8)}-{om(4)}-{om(5)}-{om(6)})<1,"OK","FEHLER"))'),
    ("Bilanz: Kapitalanlagen = Summe je Klasse",
     f'=IF({offen},"OFFEN",IF(ABS({BIL(2)}-SUM(in_anlagen_1))<1,"OK","FEHLER"))'),
    ("Bilanz: Best Estimate = Summe je Sparte",
     f'=IF({offen},"OFFEN",IF(ABS({BIL(5)}-SUM(in_bestand_2))<1,"OK","FEHLER"))'),
    ("Latente Steuerschulden (Input) = Netto laut Bilanz",
     f'=IF({offen},"OFFEN",IF(ABS(N(in_DTL)-MAX(0,{BIL(7)}-{BIL(3)}))<1,"OK","FEHLER"))'),
    ("Tier 1 mindestens 50 % des SCR (Art. 82(1)(a))",
     '=IF(SUM(scr)=0,"OFFEN",IF(SUMPRODUCT((om_t1_a<p_t1_min*scr)*1)=0,"OK","WARNUNG"))'),
]
OFFEN_OM = [
    ("Umfang", "Risikomarge ist eine Eingabe und bleibt in allen Szenarien konstant; keine Berechnung (Art. 37 ff.)."),
    ("Umfang", "MCR und die Anrechnungsgrenzen fuer das MCR (Art. 82(2)) sind nicht modelliert."),
    ("Annahme", "Ueberhang an beschraenktem Tier 1 wird als Tier 2 angerechnet (nicht am Verordnungstext belegt)."),
    ("Annahme", "Szenarien: Eigenmittel aendern sich um Marktwert-, Zins- und Best-Estimate-Effekte, ohne latente "
                "Steuern und ohne Reaktion der Ueberschuesse."),
    ("Umfang", "Keine Ring-Fenced Funds, eigenen Aktien oder Beteiligungsabzuege."),
]
