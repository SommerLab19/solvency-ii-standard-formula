# Gegenpartei, operationelles Risiko, Aggregation; von build_model.py per exec eingebunden.

# --------------------------------------------------------------- Gegenpartei
ST = range(8)   # Bonitaetsstufen 0-6 und Stufe 7 (Bank ohne Rating)
PDR = [f"INDEX(p_pd,{a + 1},1)" for a in ST]
tl_rows, vi_rows, va_rows = [], [], []
for a in ST:
    crit = f'(in_cpty1_3={a})*(in_cpty1_3<>"")'
    if a == 6:   # ohne Angabe: PD 4,2 % nach Art. 199(9)
        crit = '((in_cpty1_3=6)+(in_cpty1_3=""))'
    tl_rows.append((f"CQS {a}: Summe LGD", None, "Art. 201(2)", f"=SUMPRODUCT({crit}*1,in_cpty1_2)", f"t{a}"))
    va_rows.append((f"CQS {a}: V_intra", None, "1,5 x PD x (1-PD) / (2,5-PD) x Summe LGD^2, Art. 201(3)",
                    f"=p_cpty_v_intra*{PDR[a]}*(1-{PDR[a]})/(p_cpty_v_intra_n-{PDR[a]})"
                    f"*SUMPRODUCT({crit}*1,in_cpty1_2,in_cpty1_2)", f"va{a}"))
    terme = "+".join(
        f"{PDR[b]}*(1-{PDR[b]})*{PDR[a]}*(1-{PDR[a]})/(p_cpty_v_inter*({PDR[b]}+{PDR[a]})-{PDR[b]}*{PDR[a]})*{{t{b}}}"
        for b in ST)
    vi_rows.append((f"CQS {a}: V_inter", None, "Zeile der Doppelsumme ueber alle Ausfallwahrscheinlichkeiten, Art. 201(2)",
                    f"={{t{a}}}*({terme})", f"vi{a}"))
summe = lambda p: "+".join(f"{{{p}{a}}}" for a in ST)

calc_sheet("SCR_Gegenpartei", "Gegenparteiausfallrisiko", [
    ("Typ 1: Verlust bei Ausfall je Bonitaetsstufe", tl_rows),
    ("Typ 1: Varianz zwischen den Ausfallwahrscheinlichkeiten", vi_rows),
    ("Typ 1: Varianz innerhalb", va_rows),
    ("Typ 1: Ergebnis", [
        ("Summe LGD", None, "", "=" + summe("t"), "T"),
        ("Standardabweichung", None, "Wurzel aus V_inter + V_intra, Art. 200(4)",
         f"=SQRT({summe('vi')}+{summe('va')})", "sig"),
        ("SCR Typ 1", "scr_cpty1", "3 x sigma, 5 x sigma oder Summe LGD, Art. 200",
         "=IF({T}=0,0,IF({sig}<=p_cpty_s_low*{T},p_cpty_q_low*{sig},IF({sig}<=p_cpty_s_high*{T},"
         "p_cpty_q_high*{sig},{T})))", "d1"),
    ]),
    ("Typ 2", [("SCR Typ 2", "scr_cpty2", "90 % / 100 % / 15 % der LGD, Art. 202",
                "=p_cpty2_alt*N(in_cpty2_alt)+p_cpty2_def*N(in_cpty2_default)+p_cpty2_sonst*N(in_cpty2_sonst)", "d2")]),
    ("Aggregation", [
        ("SCR Gegenpartei brutto", "scr_cpty", "Art. 189(1)", "=SQRT({d1}^2+2*p_cpty_corr*{d1}*{d2}+{d2}^2)", "g"),
        ("SCR Gegenpartei netto", "scr_cpty_n", "Eingabe nach Art. 206(2)(c); ohne Angabe = brutto",
         "=IF({i}=1,IF(ISNUMBER(in_netto_cpty),in_netto_cpty,{g}),IF(ISNUMBER(INDEX(in_netto_sz,19,MAX(1,{i}-1))),"
         "INDEX(in_netto_sz,19,MAX(1,{i}-1)),IF(ISNUMBER(in_netto_cpty),in_netto_cpty,{g})))"),
    ]),
])

# ------------------------------------------------------- Operationelles Risiko
HBE = "(1+N(INDEX(in_hebel_BE,{i})))"
calc_sheet("SCR_OpRisk", "Operationelles Risiko", [
    ("Komponenten", [
        ("Praemienbasierte Komponente", None, "4 % ohne FLV plus 4 % auf Wachstum ueber 20 %, Art. 204(3)",
         "=p_op_praem_leben*(N(in_op_Praemie)-N(in_op_PraemieFLV))+MAX(0,p_op_praem_leben*(N(in_op_Praemie)"
         "-p_op_wachstum*N(in_op_PraemieVj)-(N(in_op_PraemieFLV)-p_op_wachstum*N(in_op_PraemieFLVVj))))", "op"),
        ("Rueckstellungsbasierte Komponente", None, "0,45 % der Rueckstellungen ohne FLV, Art. 204(4)",
         f"=p_op_tp_leben*MAX(0,(N(in_op_TP)-N(in_op_TPFLV))*{HBE})", "ov"),
        ("Basisrisiko (Maximum)", None, "Art. 204(2)", "=MAX({op},{ov})", "o"),
        ("Zuschlag fondsgebundenes Geschaeft", None, "25 % der Kosten, Art. 204(1)", "=p_op_flv*N(in_op_KostenFLV)", "ou"),
        ("Obergrenze (30 % der BSCR)", None, "Art. 204(1)", "=p_op_cap*INDEX(bscr,{i})", "oc"),
        ("SCR Operationelles Risiko", "scr_op", "MIN(Obergrenze; Basisrisiko) + Zuschlag, Art. 204(1)",
         "=MIN({oc},{o})+{ou}"),
    ]),
])

# ----------------------------------------------------------------- Aggregation
MODS = [("Markt", "markt"), ("Gegenpartei", "cpty"), ("Leben", "leben")]


def modul_zeilen(prefix, suffix, label):
    rows = []
    for k, (lab, key) in enumerate(MODS, 1):
        rows.append((f"SCR {lab} {label}", f"agg_{key}{suffix}", "Ergebnis des Moduls",
                     f"=INDEX(scr_{key}{suffix},{{i}})", f"{prefix}{k}"))
    rows += [(f"SCR Kranken {label}", None, "nicht modelliert", "=0", f"{prefix}4"),
             (f"SCR Nichtleben {label}", None, "nicht modelliert", "=0", f"{prefix}5")]
    return rows


def wurzel(p):
    v = f"{{{p}1}}:{{{p}5}}"
    return f"SQRT(SUMPRODUCT(MMULT(corr_BSCR,{v}),{v}))"


intang = "p_intang*MAX(0,N(INDEX(in_bilanz_1,1))+N(INDEX(in_bilanz_2,1)))"
calc_sheet("Aggregation", "Aggregation bis zum SCR", [
    ("Module brutto (Reihenfolge wie Korrelationsmatrix)", modul_zeilen("m", "", "brutto") + [
        ("Summe ohne Diversifikation", "agg_summe", "", "=SUM({m1}:{m5})", "ms"),
        ("Diversifikationseffekt", "agg_divers", "Wurzelformel minus Summe", "=" + wurzel("m") + "-{ms}"),
        ("Risiko immaterieller Vermoegenswerte", "agg_intang", "80 % des Solvency-II-Werts, Art. 203",
         "=" + intang, "ia"),
    ]),
    ("Module netto (Ueberschuesse reagieren, Art. 206(2))", modul_zeilen("n", "_n", "netto")),
    ("BSCR", [
        ("BSCR brutto", "bscr", "Wurzel aus v' x corr_BSCR x v, plus immaterielles Risiko", f"={wurzel('m')}+{{ia}}", "B"),
        ("BSCR netto (nBSCR)", "nbscr", "dieselbe Formel mit den Netto-Werten", f"={wurzel('n')}+{{ia}}", "NB"),
    ]),
    ("Verlustausgleich vt. Rueckstellungen (Art. 206(1))", [
        ("Zukuenftige Ueberschuesse (FDB)", "agg_fdb", "Summe aus Input, Bestand je Sparte",
         "=SUM(in_bestand_3)*(1+N(INDEX(in_hebel_BE,{i})))", "F"),
        ("Verlustausgleich LAC TP (wird abgezogen)", "adj_tp", "MAX(MIN(BSCR - nBSCR; FDB); 0)",
         '=IF(in_SchalterLACTP="Ja",MAX(MIN({B}-{NB},{F}),0),0)', "TP"),
    ]),
    ("Operationelles Risiko", [("SCR Operationelles Risiko", "agg_op", "aus SCR_OpRisk", "=INDEX(scr_op,{i})", "OP")]),
    ("Latente Steuern und SCR", [
        ("Verlust fuer latente Steuern", "agg_verlust", "BSCR - LAC TP + OpRisk, Art. 207(1)", "={B}-{TP}+{OP}", "L"),
        ("SCR vor latenten Steuern", "scr_vor_steuer", "", "={L}", "V"),
        ("Verlustausgleich LAC DT (wird abgezogen)", "adj_dt",
         "MIN(Steuersatz x Verlust; DTL + belegte DTA), Art. 207",
         '=IF(in_SchalterLACDT="Ja",MAX(0,MIN(N(in_Steuersatz)*{L},N(in_DTL)+N(in_DTA_werthaltig))),0)', "DT"),
        ("SCR", "scr", "Art. 103 Richtlinie 2009/138/EG", "={V}-{DT}"),
    ]),
])

CHECKS_AGG = [
    ("Netto-Werte fuer Szenario 2-5 gepflegt (sonst Werte des Basisszenarios)",
     '=IF(COUNT(in_netto_sz)=ROWS(in_netto_sz)*COLUMNS(in_netto_sz),"OK","OFFEN")'),
    ("Gegenpartei Typ 1: Bonitaetsstufe ganzzahlig 0-7 (leer = PD 4,2 %)",
     '=IF(COUNT(in_cpty1_2)=0,"OFFEN",IF(SUMPRODUCT((in_cpty1_2<>"")*(in_cpty1_3<>"")*(((in_cpty1_3<0)'
     '+(in_cpty1_3>7)+(INT(in_cpty1_3)<>in_cpty1_3*1))>0))=0,"OK","FEHLER"))'),
    ("Netto-Angaben Marktrisiko vorhanden (sonst kein Verlustausgleich)",
     '=IF(COUNT(in_netto_markt)=ROWS(in_netto_markt),"OK","OFFEN")'),
    ("BSCR <= Summe der Module + immaterielles Risiko",
     '=IF(SUM(bscr)=0,"OFFEN",IF(SUMPRODUCT((bscr>agg_summe+agg_intang+0.001)*1)=0,"OK","FEHLER"))'),
    ("Netto-BSCR <= Brutto-BSCR", '=IF(SUM(bscr)=0,"OFFEN",IF(SUMPRODUCT((nbscr>bscr+0.001)*1)=0,"OK","FEHLER"))'),
    ("LAC TP <= zukuenftige Ueberschuesse",
     '=IF(SUM(bscr)=0,"OFFEN",IF(SUMPRODUCT((adj_tp>agg_fdb+0.001)*1)=0,"OK","FEHLER"))'),
    ("Hypotheken nach Art. 191: LGD bei Gegenpartei Typ 2 eingegeben",
     '=IF(N(in_mv_hypo)=0,"OK",IF(N(in_cpty2_sonst)+N(in_cpty2_default)>0,"OK","FEHLER"))'),
    ("Eingaben latente Steuern vorhanden",
     '=IF(COUNT(in_Steuersatz,in_DTL,in_DTA_werthaltig)=3,"OK","OFFEN")'),
]

OFFEN_AGG = [
    ("Annahme", "LAC DT: Steuersatz x Verlust, begrenzt auf latente Steuerschulden plus als werthaltig belegte "
                "latente Steueransprueche (Eingabe). Der Nachweis nach Art. 207(2a-2c) wird nicht gefuehrt."),
    ("Annahme", "Netto-Werte je Szenario 2-5 stehen auf Input; leere Zellen uebernehmen den Wert des "
                "Basisszenarios. Gestresste Best Estimates (Methode Extern) gelten fuer das Basisszenario."),
    ("Umfang", "Kranken- und Nichtlebensmodul sind in der BSCR auf 0 gesetzt."),
    ("Annahme", "Gegenpartei: jede Zeile ist eine eigene Adresse; Bankguthaben sind als Typ 1 einzutragen. "
                "Ohne Rating: Stufe 7 fuer Banken (0,5 %, Art. 199(7)), sonst leer lassen (4,2 %, Art. 199(9)). "
                "Die Staffel nach Solvenzquote (Art. 199(3)) ist nicht abgebildet."),
]
