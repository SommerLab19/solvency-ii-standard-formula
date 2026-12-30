# Modul Lebensversicherung; wird von build_model.py per exec eingebunden.
# Je Schock: vereinfachte Berechnung, Wert aus dem Projektionsmodell, massgeblich brutto und netto.
# brutto: zukuenftige Ueberschuesse unveraendert (BSCR); netto: Ueberschuesse reagieren (nBSCR, Art. 206).

BE_H = "(1+N(INDEX(in_hebel_BE,{i})))"
P11 = "p_simpl_wachstum"


def je_szenario(zeile, basis):
    """Netto-Wert: Szenario 2-5 aus in_netto_sz, sonst bzw. bei leerer Zelle der Wert des Basisszenarios."""
    zelle = f"INDEX(in_netto_sz,{zeile},MAX(1,{{i}}-1))"
    return f"IF({{i}}=1,{basis},IF(ISNUMBER({zelle}),{zelle},{basis}))"


def zeilen(k, nm, label, art, vereinfacht):
    """k: Position in SHOCKS (Eingabetabellen), nm: Kurzname."""
    ex_b = f"MAX(0,N(INDEX(in_extern_1,{k}))-N(in_BE_basis))*{BE_H}"
    ex_n = (f"IF(ISNUMBER(INDEX(in_extern_2,{k})),MAX(0,INDEX(in_extern_2,{k})-N(in_BE_basis))*{BE_H},"
            f"{{b{nm}}})")
    return (label, [
        ("Vereinfachte Berechnung", None, art, "=" + vereinfacht, f"v{nm}"),
        ("Aus Projektionsmodell (BE gestresst - BE Basis)", None, "mindestens 0",
         f'=IF(ISNUMBER(INDEX(in_extern_1,{k})),{ex_b},0)', f"x{nm}"),
        ("Kapitalanforderung brutto", f"scr_{nm}", "gemaess Methode auf Input",
         f'=IF(in_MethodeLeben="Extern",{{x{nm}}},{{v{nm}}})', f"b{nm}"),
        ("Kapitalanforderung netto", f"scr_{nm}_n",
         "mit Reaktion der Ueberschuesse; ohne Angabe = brutto (kein Verlustausgleich)",
         "=" + je_szenario(k, f'IF(in_MethodeLeben="Extern",{ex_n},IF(ISNUMBER(INDEX(in_vnetto,{k})),INDEX(in_vnetto,{k}),{{b{nm}}}))'),
         f"n{nm}"),
    ])


mort = ("p_mort*N(in_q_mort)*SUMPRODUCT((in_Laufzeit<=ROUND(N(in_dur_mort),0))*in_CAR"
        "*(1-N(in_q_mort))^(in_Laufzeit-1)/(1+r_base_{i})^(in_Laufzeit-0.5))")
longv = f"p_long*N(in_q_long)*N(in_dur_long)*{P11}^((N(in_dur_long)-1)/2)*N(in_BE_long)*{BE_H}"
dis = (f"p_dis_j1*N(in_CAR1)*N(in_d1)"
       f"+p_dis_folge*{P11}^((N(in_dur_dis)-3)/2)*(N(in_dur_dis)-1)*N(in_CAR2)*N(in_d2)"
       f"+p_dis_reakt*{P11}^((N(in_dur_dis)-1)/2)*N(in_t_dis)*N(in_dur_dis)*N(in_BE_dis)*{BE_H}")
N_ = "N(in_dur_exp)"
I_ = "N(in_infl)"
exp = (f"N(in_EI)*(p_exp_niveau*{N_}"
       f"+IF({I_}+p_exp_infl=0,{N_},((1+{I_}+p_exp_infl)^{N_}-1)/({I_}+p_exp_infl))"
       f"-IF({I_}=0,{N_},((1+{I_})^{N_}-1)/{I_}))")
lup = "p_lapse_up*MAX(N(in_lapse_up),p_simpl_lapse_min_up)*N(in_n_up)*N(in_S_up)"
ldn = "p_lapse_down*MAX(N(in_lapse_down),p_simpl_lapse_min_down)*N(in_n_down)*N(in_S_down)"
mass = "p_lapse_mass*(N(in_S_up)-N(in_S_up_gruppe))+p_lapse_mass_gruppe*N(in_S_up_gruppe)"
rev = f"p_rev*N(in_BE_rev)*{BE_H}"
cat = "p_cat*N(in_CAR_cat)"

mx = "MAX({nlapse_up},{nlapse_down},{nlapse_mass})"
lapse_b = ("=MAX(({nlapse_up}=" + mx + ")*{blapse_up},({nlapse_down}=" + mx + ")*{blapse_down},"
           "({nlapse_mass}=" + mx + ")*{blapse_mass})")


def vektor(p):
    return "{%s1}:{%s7}" % (p, p)


def agg(p):
    return f"=SQRT(SUMPRODUCT(MMULT(corr_Leben,{vektor(p)}),{vektor(p)}))"


teile = ["mort", "long", "dis", "exp", "rev", "lapse", "cat"]
vek_zeilen = []
for p, zusatz in [("b", "brutto"), ("n", "netto")]:
    rows = []
    for k, (t, lab) in enumerate(zip(teile, PM.LEBEN), 1):
        rows.append((f"{lab} ({zusatz})", None, "", f"={{{p}{t}}}", f"{'p' if p == 'b' else 'q'}{k}"))
    q = "p" if p == "b" else "q"
    suffix = "" if p == "b" else "_n"
    rows += [(f"Summe ohne Diversifikation ({zusatz})", f"scr_leben_summe{suffix}", "Vergleichsgroesse",
              f"=SUM({{{q}1}}:{{{q}7}})", f"{q}s"),
             (f"SCR Leben {zusatz}", f"scr_leben{suffix}", "Wurzel aus v' x corr_Leben x v, Art. 136",
              agg(q), f"{q}m")]
    vek_zeilen.append((f"Aggregation Leben {zusatz} (Reihenfolge wie Korrelationsmatrix)", rows))

calc_sheet("SCR_Leben", "Lebensversicherungstechnisches Risiko", [
    zeilen(1, "mort", "Sterblichkeit (+15 % Sterberaten)",
           "0,15 x q x Summe CAR_k x (1-q)^(k-1) / (1+i_k)^(k-0,5), Art. 91", mort),
    zeilen(2, "long", "Langlebigkeit (-20 % Sterberaten)", "0,2 x q x n x 1,1^((n-1)/2) x BE, Art. 92", longv),
    zeilen(3, "dis", "Invaliditaet / Krankheit", "Art. 93 (Jahr 1, Folgejahre, Reaktivierung)", dis),
    zeilen(4, "lapse_up", "Storno: Anstieg +50 %", "0,5 x max(Stornorate; 67 %) x n x S, Art. 95(1)", lup),
    zeilen(5, "lapse_down", "Storno: Rueckgang -50 %", "0,5 x max(Stornorate; 40 %) x n x S, Art. 95(2)", ldn),
    zeilen(6, "lapse_mass", "Massenstorno", "40 % bzw. 70 % der positiven Surrender Strains, Art. 142(6)", mass),
    zeilen(7, "exp", "Kosten (+10 %, Inflation +1 Punkt)", "Art. 94", exp),
    zeilen(8, "rev", "Revision (+3 % Rentenleistungen)", "Naeherung: 3 % x betroffener BE, Art. 141", rev),
    zeilen(9, "cat", "Katastrophe (+0,15 Punkte Sterberate)", "0,0015 x Summe CAR, Art. 96", cat),
    ("Storno massgeblich (Art. 142(1) und (7))", [
        ("Stornorisiko netto", "scr_lapse_n", "Maximum der drei Netto-Werte", "=" + mx, "nlapse"),
        ("Stornorisiko brutto", "scr_lapse", "Brutto-Wert des Szenarios mit dem groessten Netto-Wert", lapse_b,
         "blapse"),
    ]),
] + vek_zeilen)

CHECKS_LEBEN = [
    ("Leben: Eingaben zur gewaehlten Methode vorhanden",
     '=IF(in_MethodeLeben="Extern",IF(AND(ISNUMBER(in_BE_basis),COUNT(in_extern_1)=ROWS(in_extern_1)),"OK","OFFEN"),'
     'IF(COUNT(in_q_mort,in_dur_mort,in_q_long,in_dur_long,in_EI,in_dur_exp,in_S_up,in_CAR_cat)=8,"OK","OFFEN"))'),
    ("Leben: Netto-Angaben vorhanden (sonst kein Verlustausgleich)",
     '=IF(COUNT(IF(in_MethodeLeben="Extern",in_extern_2,in_vnetto))=9,"OK","OFFEN")'),
    ("Leben: netto <= brutto",
     '=IF(SUM(scr_leben)=0,"OFFEN",IF(SUMPRODUCT((scr_leben_n>scr_leben+0.001)*1)=0,"OK","FEHLER"))'),
    ("SCR Leben <= Summe der Untermodule",
     '=IF(SUM(scr_leben)=0,"OFFEN",IF(SUMPRODUCT((scr_leben>scr_leben_summe+0.001)*1)=0,"OK","FEHLER"))'),
]

OFFEN_LEBEN = [
    ("Methodik", "Keine stochastische Simulation in der Mappe. Brutto/netto (Art. 206) kommt aus dem "
                 "Projektionsmodell; ohne Netto-Angabe gilt netto = brutto."),
    ("Annahme", "Vereinfachte Berechnungen (Art. 91-96) sind nur zulaessig, wenn Art. 88 erfuellt ist. "
                "Nicht geprueft."),
    ("Annahme", "Sterblichkeit: Duration n auf ganze Jahre gerundet."),
    ("Annahme", "Revision: Naeherung 3 % x betroffener Best Estimate (Verordnung: 3 % der Leistungen)."),
    ("Annahme", "Szenariohebel Best Estimate wirkt auf BE-basierte Groessen, nicht auf CAR, Kosten und "
                "Surrender Strains."),
    ("Methodik", "Art. 206(2)(d): Bei vereinfachten Berechnungen ist netto der Effekt eines sofortigen Verlusts "
                 "in Hoehe des Werts; er ist als Eingabe zu liefern."),
]
