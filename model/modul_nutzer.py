# Nutzerfuehrung: Rechenweg, Readme, Eingabehinweise, Links, Umlaute; von build_model.py per exec vor dem Speichern eingebunden.
import re

from openpyxl.chart import LineChart

VO_URL = "http://publications.europa.eu/resource/cellar/f437fc5b-7aa8-11f1-bf5e-01aa75ed71a1.0006.02/DOC_1"
LINK = Font(name=F, size=10, color="0563C1", underline="single")
GRAU = Font(name=F, size=9, italic=True, color="595959")
WRAP = Alignment(wrap_text=True, vertical="top")


def verweis(s, ref, text, ziel, border=False):
    """ziel: 'art:166' fuer die Verordnung, sonst 'Blatt!Zelle'."""
    c = put(s, ref, text, LINK, border=border)
    if ziel.startswith("art:"):
        c.hyperlink = f"{VO_URL}#art_{ziel[4:]}"
    else:
        blatt, zelle = ziel.split("!")
        c.hyperlink = f"#{quote_sheetname(blatt)}!{zelle}"
    c.font = LINK
    return c


def ort(nm):
    blatt, ref = wb.defined_names[nm].attr_text.split("!")
    return blatt.strip("'"), ref.replace("$", "")


# ---------------------------------------------------------------- Rechenblaetter: Artikel-Link und sichtbare Formel
for blatt in ["Zins_Extrapolation", "SCR_Markt", "SCR_Leben", "SCR_Gegenpartei", "SCR_OpRisk", "Aggregation", "Own_Funds"]:
    s = ws[blatt]
    header(s, 4, ["Artikel", "Formel in Excel (Szenario Spalte C)"], col=10)
    s.column_dimensions["J"].width, s.column_dimensions["K"].width = 11, 90
    kopf = None
    for z in range(5, s.max_row + 1):
        if s[f"A{z}"].fill == SFILL:
            kopf = s[f"A{z}"].value
            continue
        if s[f"C{z}"].value is None:
            continue
        m = re.search(r"Art\. ?(\d+)", str(s[f"I{z}"].value or "")) or re.search(r"Art\. ?(\d+)", kopf or "")
        if m:
            verweis(s, f"J{z}", f"Art. {m[1]}", f"art:{m[1]}")
        put(s, f"K{z}", f"=_xlfn.FORMULATEXT(C{z})", Font(name=F, size=9, color="595959"))
        for sp in "AI":
            s[f"{sp}{z}"].alignment = WRAP
    s.print_area = f"A1:J{s.max_row}"

# ---------------------------------------------------------------- Zinskurven: Diagramm der drei Kurven
s = ws["Zinskurven"]
c = LineChart()
c.title, c.height, c.width, c.roundedCorners = "Basis- und gestresste Kurven, Szenario 1", 9, 20, False
c.add_data(Reference(s, min_col=9, max_col=11, min_row=4, max_row=64), titles_from_data=True)
c.set_categories(Reference(s, min_col=1, min_row=5, max_row=64))
for reihe, farbe in zip(c.series, ["1F3864", "C55A11", "2E75B6"]):
    reihe.graphicalProperties.line.solidFill, reihe.graphicalProperties.line.width, reihe.smooth = farbe, 22000, False
c.title.overlay = c.legend.overlay = False
c.legend.position = "b"
c.x_axis.title, c.y_axis.title = "Laufzeit (Jahre)", "Spot-Zins"
c.x_axis.title.overlay = c.y_axis.title.overlay = False
c.x_axis.delete = c.y_axis.delete = False
c.x_axis.tickLblSkip, c.y_axis.number_format, c.x_axis.tickLblPos = 5, "0.0%", "low"
s.add_chart(c, "AA4")

# ---------------------------------------------------------------- Eingabehinweise
HINWEISE = {
    "in_Szenario": "Waehlt nur die angezeigte Spalte (Spalte H, Dashboard, Rechenweg). Gerechnet werden immer alle fuenf.",
    "in_MethodeLeben": "Extern = gestresste Best Estimates aus dem Projektionsmodell; Vereinfacht = Art. 91-96 (nur bei Verhaeltnismaessigkeit, Art. 88).",
    "in_SchalterLACDT": "Nein zeigt das SCR ohne Verlustausgleich latenter Steuern.",
    "in_SchalterLACTP": "Nein zeigt das SCR ohne Verlustausgleich der Rueckstellungen.",
    "in_symadj": "Von EIOPA monatlich veroeffentlicht; zulaessig sind -13 % bis +13 % (Art. 172(4)).",
    "in_UFR": "Von EIOPA jaehrlich veroeffentlicht. Fehlt sie, wird ueber dem FSP nur genaehert.",
    "in_FSP": "20 Jahre fuer EUR.",
    "in_alpha": "11 % (EUR). Mit genehmigter Einfuehrungsphase: 2027 20 %, 2028 18,2 %, 2029 16,4 %, 2030 14,6 %, 2031 12,8 %.",
    "in_llfr_start": "15 fuer EUR: Der letzte Terminzins vor dem FSP laeuft von 15 bis 20 Jahre.",
    "in_cpty2_sonst": "Einschliesslich LGD der Hypotheken nach Art. 191 (LGD-Formel: Art. 192(4)).",
    "in_infl": "Inflationsannahme der Kosten im Best Estimate.",
    "in_S_up": "Surrender Strain = Rueckkaufswert minus Rueckstellung ohne Risikomarge (Art. 95(3)).",
    "in_DTL": "Muss zur Solvency-II-Bilanz passen (Blatt Checks prueft das).",
    "in_netto_cpty": "Leer = brutto, dann ohne Verlustausgleich.",
    "in_op_TP": "Best Estimate vor Rueckversicherung.",
}
s = ws["Input"]
for nm, text in HINWEISE.items():
    put(s, f"C{ort(nm)[1][1:]}", text, GRAU)
put(s, "K3", "Sprungmarken", BOLD)
s.column_dimensions["K"].width = 62
marken = [(z, s[f"A{z}"].value) for z in range(4, s.max_row + 1) if s[f"A{z}"].fill == SFILL and s[f"A{z}"].value]
for k, (z, text) in enumerate(marken):
    verweis(s, f"K{4 + k}", text, f"Input!A{z}")

# ---------------------------------------------------------------- Rechenweg
s = ws["Rechenweg"]
title(s, "Rechenweg: vom einzelnen Risiko zur Solvenzquote", "")
s["A2"] = '="Aktives Szenario: "&in_Szenario&". Betraege in TEUR. Von oben nach unten lesen; die Links fuehren zum Artikel und zur Berechnung."'
widths(s, 44, 15, 60, 66, 11, 20)
header(s, 4, ["Groesse", "Betrag (aktiv)", "Was wird gemessen?", "Formel", "Artikel", "Berechnung"])
WEG = [
    ("1  Marktrisiko", [
        ("Zins", "scr_zins", "Verlust an Eigenmitteln, wenn die Zinskurve steigt oder faellt. Es zaehlt die Richtung mit dem groesseren Netto-Verlust.",
         "bis FSP: r x (1 + s) + b bzw. r x (1 - s) - b (mit Floor); danach Extrapolation mit UFR +/- 15 bp", 165),
        ("Aktien", "scr_aktien", "Kurssturz bei Aktien und sonstigen, nicht anders erfassten Anlagen.",
         "Typ 1: 39 % + SA; Typ 2: 49 % + SA; Infrastruktur: 30 % + 77 % SA; strategisch/langfristig: 22 %", 169),
        ("Immobilien", "scr_immo", "Sofortiger Wertverlust aller Immobilien.", "Marktwert x 25 %", 174),
        ("Spread", "scr_spread", "Wertverlust von Anleihen und Darlehen durch hoehere Risikoaufschlaege.",
         "Marktwert x (a + b x (Duration - Bandgrenze)), je Bonitaetsstufe; Pfandbriefe mit niedrigeren Faktoren (Art. 180(1))", 176),
        ("Konzentration", "scr_konz", "Zusatzrisiko grosser Einzeladressen.", "Wurzel aus Summe [ max(0; Exposure - CT x Assets) x g ]^2", 184),
        ("Waehrung", "scr_fx", "Fremdwaehrungen verlieren 25 % gegen die Berichtswaehrung.", "Exposure x 25 %", 188),
        ("Diversifikation Markt", ("scr_markt", "scr_markt_summe"), "Die Schocks treffen nicht alle gleichzeitig ein.",
         "Ergebnis der Wurzelformel minus einfache Summe", 164),
        ("= SCR Markt", "scr_markt", "Ergebnis des Marktmoduls.", "Wurzel( v' x Korrelation x v ); Matrix haengt von der Zinsrichtung ab", 164)]),
    ("2  Lebensversicherungstechnisches Risiko", [
        ("Sterblichkeit", "scr_mort", "Mehr Todesfaelle als kalkuliert.", "Sterberaten +15 %", 137),
        ("Langlebigkeit", "scr_long", "Renten laufen laenger als kalkuliert.", "Sterberaten -20 %", 138),
        ("Invaliditaet", "scr_dis", "Mehr Leistungsfaelle, weniger Reaktivierungen.", "+35 % im ersten Jahr, danach +25 %; Reaktivierung -20 %", 139),
        ("Kosten", "scr_exp", "Hoehere Verwaltungskosten und Kosteninflation.", "Kosten +10 %, Inflation +1 Prozentpunkt", 140),
        ("Revision", "scr_rev", "Bestehende Renten werden nachtraeglich erhoeht.", "Rentenleistungen +3 %", 141),
        ("Storno", "scr_lapse", "Kunden kuendigen mehr, weniger oder massenhaft. Es zaehlt nur das schlimmste der drei Szenarien.",
         "groesster Netto-Wert aus: Stornoraten +50 %, -50 %, Massenstorno 40 % (Gruppen 70 %)", 142),
        ("Katastrophe", "scr_cat", "Einmaliges Extremereignis, z. B. Pandemie.", "Sterberate im naechsten Jahr +0,15 Prozentpunkte", 143),
        ("Diversifikation Leben", ("scr_leben", "scr_leben_summe"), "Zum Beispiel wirken Sterblichkeit und Langlebigkeit gegeneinander (Korrelation -0,25).",
         "Ergebnis der Wurzelformel minus einfache Summe", 136),
        ("= SCR Leben", "scr_leben", "Ergebnis des Lebensmoduls.", "Wurzel( v' x Korrelation x v )", 136)]),
    ("3  Gegenparteiausfallrisiko", [
        ("Typ 1 (Rueckversicherer, Banken)", "scr_cpty1", "Wenige, meist bewertete Adressen; Ergebnis aus der Verlustverteilung.",
         "3 x sigma, 5 x sigma oder gesamter LGD, je nach sigma / LGD (7 %, 20 %)", 200),
        ("Typ 2 (viele kleine Schuldner)", "scr_cpty2", "Forderungen an Vermittler, Hypotheken, Uebriges.", "90 % ueberfaellig, 100 % ausgefallen, 15 % sonstige", 202),
        ("= SCR Gegenpartei", "scr_cpty", "Ergebnis des Ausfallmoduls.", "Wurzel( T1^2 + 1,5 x T1 x T2 + T2^2 )", 189)]),
    ("4  Zusammenfuehrung zur BSCR", [
        ("Diversifikation zwischen den Modulen", "agg_divers", "Markt, Leben und Ausfall korrelieren mit je 0,25.", "Wurzelformel minus Summe (Richtlinie, Anhang IV)", None),
        ("Immaterielle Vermoegenswerte", "agg_intang", "Wird ohne Diversifikation addiert.", "80 % des Solvency-II-Werts", 203),
        ("= BSCR brutto", "bscr", "Kuenftige Ueberschuesse bleiben unveraendert.", "SCR Markt + Gegenpartei + Leben + Diversifikation + Immaterielle", None),
        ("nBSCR (netto)", "nbscr", "Dieselbe Rechnung, aber die Ueberschussbeteiligung darf im Schock sinken.", "BSCR-Formel mit den Netto-Werten", 206)]),
    ("5  Vom BSCR zum SCR", [
        ("- Verlustausgleich Rueckstellungen", "-adj_tp", "Versicherungsnehmer tragen Verluste ueber sinkende Ueberschuesse mit.", "max( min( BSCR - nBSCR ; FDB ) ; 0 )", 206),
        ("+ Operationelles Risiko", "scr_op", "Fehler in Prozessen, Systemen, durch Menschen; ohne Diversifikation.", "min( 30 % BSCR ; max( Praemien-, Rueckstellungskomponente ) ) + 25 % Kosten FLV", 204),
        ("- Verlustausgleich latente Steuern", "-adj_dt", "Der Verlust mindert kuenftige Steuern.", "min( Steuersatz x Verlust ; latente Steuerschulden + belegte Ansprueche )", 207),
        ("= SCR", "scr", "Eigenmittelbedarf fuer ein 1-in-200-Jahre-Ereignis.", "BSCR - LAC TP + OpRisk - LAC DT", 205)]),
    ("6  Solvenzquote", [
        ("Tier 1 anrechenbar", "om_t1_a", "Beste Qualitaet; Nachrang hoechstens 20 % des Tier 1.", "Grundkapital + Ueberschussfonds + Ausgleichsruecklage - Abzug + Nachrang T1", 82),
        ("Tier 2 anrechenbar", "om_t2_a", "Nachrang und ergaenzende Eigenmittel.", "hoechstens 50 % des SCR (zusammen mit Tier 3)", 82),
        ("Tier 3 anrechenbar", "om_t3_a", "Vor allem latente Steueransprueche.", "hoechstens 15 % des SCR", 82),
        ("= Anrechnungsfaehige Eigenmittel", "om_anrechenbar", "Vorhandenes, anrechenbares Kapital.", "Tier 1 + Tier 2 + Tier 3", 82),
        ("= Solvenzquote", "quote", "Mindestens 100 % erforderlich.", "Eigenmittel / SCR", None)]),
]
z = 5
for kopf, zeilen_ in WEG:
    section(s, z, kopf, 6)
    z += 1
    for lab, nm, was, wie, artikel in zeilen_:
        summe_ = lab.startswith("=")
        fnt = BOLD if summe_ else BASE
        if isinstance(nm, tuple):
            f, basis = f"={nm[0]}_akt-{nm[1]}_akt", nm[0]
        else:
            basis = nm.lstrip("-")
            f = ("=-" if nm[0] == "-" else "=") + basis + "_akt"
        put(s, f"A{z}", lab, fnt, border=True).data_type = "s"
        put(s, f"B{z}", f, fnt, fmt="0.0%" if nm == "quote" else "#,##0;-#,##0;-", border=True)
        put(s, f"C{z}", was, border=True)
        put(s, f"D{z}", wie, border=True).data_type = "s"
        if artikel:
            verweis(s, f"E{z}", f"Art. {artikel}", f"art:{artikel}", True)
        blatt, ref = ort(basis + "_akt")
        verweis(s, f"F{z}", f"{blatt}!{ref}", f"{blatt}!{ref}", True)
        for sp in "ABCDEF":
            s[f"{sp}{z}"].alignment = WRAP
        z += 1
    z += 1
s.freeze_panes = "A5"

# ---------------------------------------------------------------- Checks: naechster Schritt
s = ws["Checks"]
header(s, 5, ["Pruefung", "Status", "Was tun, wenn nicht OK?"])
s.column_dimensions["A"].width, s.column_dimensions["C"].width = 82, 100
TIPPS = [
    ("Zinskurve fuer alle", "Spot-Zins fuer jedes Jahr mit Cashflow eintragen (Input, letzter Block)."),
    ("Eingaben fuer die Extrapolation", "UFR, FSP und Alpha auf Input eintragen. Ohne sie wird das Zinsrisiko langer Laufzeiten nur genaehert."),
    ("Extrapolation trifft", "UFR, Alpha und LLFR-Gewichte passen nicht zur eingegebenen EIOPA-Kurve. Abweichung je Laufzeit: Zinskurven, Spalte Y."),
    ("LLFR-Gewichte", "Summe der Gewichte nach dem FSP darf 100 % nicht uebersteigen; der Rest gilt fuer den Terminzins vor dem FSP."),
    ("Symmetrische Anpassung", "Wert von EIOPA zum Stichtag eintragen, zwischen -13 % und +13 %."),
    ("Spread-Marktwerte", "Tabelle nach Bonitaet (einschliesslich Pfandbriefe) muss Unternehmensanleihen und Pfandbriefe + Darlehen ergeben."),
    ("Keine Verbriefungen", "Verbriefungen (Art. 178) rechnet das Modell nicht. Werte entfernen und Risiko getrennt ermitteln."),
    ("Leben: Eingaben", "Eingaben zur gewaehlten Methode ergaenzen oder Methode auf Input wechseln."),
    ("Netto-Angaben", "Netto-Werte aus dem Projektionsmodell eintragen. Ohne sie gilt netto = brutto und LAC TP ist zu klein."),
    ("netto <= brutto", "Netto-Eingaben pruefen: Der Verlustausgleich kann das Risiko nicht vergroessern."),
    ("Netto-Werte fuer Szenario", "Ohne eigene Netto-Werte reagiert das SCR kaum auf die Szenarien."),
    ("Gegenpartei Typ 1", "Nur ganze Stufen 0 bis 7 eintragen; andere Werte fallen aus der Rechnung."),
    ("Hypotheken", "LGD der Hypotheken (Art. 192(4)) bei 'Sonstige Typ-2-Forderungen' eintragen."),
    ("latente Steuern vorhanden", "Steuersatz, Steuerschulden und belegte Ansprueche eintragen (0 ist erlaubt)."),
    ("Bilanz:", "Bilanz und Detailtabelle auf Input abstimmen."),
    ("Latente Steuerschulden", "Netto-Steuerschuld auf Input an die Bilanz anpassen."),
    ("Tier 1 mindestens", "Kein Rechenfehler: Das Tier-1-Kapital deckt weniger als die Haelfte des SCR. Aufsichtliche Anforderung verletzt."),
    ("Referenzwerten", "Offen, bis Werte aus dem Produktivmodell oder QRT vorliegen."),
    ("Parameter", "Fehlende Konstante auf Parameter oder Korrelation ergaenzen."),
]
for z in range(6, s.max_row + 1):
    lab = str(s[f"A{z}"].value or "")
    tipp = next((t for schluessel, t in TIPPS if schluessel in lab), "Eingaben und Formeln des genannten Bausteins pruefen; OFFEN heisst: Es fehlen Daten.")
    put(s, f"C{z}", tipp)

# ---------------------------------------------------------------- Readme
s = ws["Readme"]
alt_a3 = s["A3"].value
for reihe in s["A4:B40"]:
    for c in reihe:
        c.value, c.fill, c.border = None, PatternFill(), Border()
title(s, "Solvency-II-Standardformel zum Nachvollziehen (Leben)", "Lern- und Pruefmodell. Ersetzt kein Produktivmodell.")
widths(s, 26, 120)
z = 5


def absatz(kopf, zeilen_):
    global z
    section(s, z, kopf, 2)
    z += 1
    for a, b, ziel in zeilen_:
        if ziel:
            verweis(s, f"A{z}", a, ziel)
        else:
            put(s, f"A{z}", a, BOLD)
        put(s, f"B{z}", b).alignment = WRAP
        z += 1
    z += 1


absatz("So lernst du die Methodik kennen", [
    ("1. Testdaten oeffnen", "Mit SolvII_SF_Modell_Testdaten.xlsx beginnen. Dort sind alle Eingaben (erfunden) gefuellt; die leere Mappe zeigt ueberall 0.", None),
    ("2. Rechenweg", "Von oben nach unten lesen: jede Groesse mit Betrag, Bedeutung, Formel, Artikel und Sprung zur Berechnung.", "Rechenweg!A1"),
    ("3. Szenario wechseln", "Oben auf Input waehlen. Rechenweg, Dashboard und Spalte H zeigen dann dieses Szenario.", ort("in_Szenario")[0] + "!" + ort("in_Szenario")[1]),
    ("4. Rechenblatt lesen", "Spalten C-G je ein Szenario, H das aktive, I Erlaeuterung, J Artikel, K die Excel-Formel im Klartext.", "SCR_Markt!A1"),
    ("5. Selbst ausprobieren", "Eine Eingabe aendern (z. B. Duration oder Verlustausgleich auf Nein) und die Wirkung im Rechenweg verfolgen.", "Input!A1"),
    ("6. Checks ansehen", "Zeigt fehlende oder widerspruechliche Eingaben und was zu tun ist.", "Checks!A1"),
])
absatz("Blaetter", [
    ("Input", "Alle Eingaben (gelb, blaue Schrift). Sprungmarken in Spalte K.", "Input!A1"),
    ("Parameter", "Konstanten der Verordnung mit Artikel. Aendern nur fuer Was-waere-wenn-Rechnungen.", "Parameter!A1"),
    ("Korrelation", "Korrelationsmatrizen.", "Korrelation!A1"),
    ("Zins_Extrapolation", "Terminzinsen, LLFR und UFR fuer Laufzeiten ueber dem First Smoothing Point.", "Zins_Extrapolation!A1"),
    ("Zinskurven", "Basis- und gestresste Kurven je Laufzeit, mit Diagramm.", "Zinskurven!A1"),
    ("SCR_Markt", "Marktrisiko mit allen Untermodulen.", "SCR_Markt!A1"),
    ("SCR_Leben", "Lebensversicherungstechnisches Risiko, brutto und netto.", "SCR_Leben!A1"),
    ("SCR_Gegenpartei", "Ausfallrisiko Typ 1 und Typ 2.", "SCR_Gegenpartei!A1"),
    ("SCR_OpRisk", "Operationelles Risiko.", "SCR_OpRisk!A1"),
    ("Aggregation", "BSCR, Verlustausgleich, SCR.", "Aggregation!A1"),
    ("Own_Funds", "Eigenmittel, Anrechnungsgrenzen, Solvenzquote.", "Own_Funds!A1"),
    ("Szenarien", "Alle Szenarien nebeneinander.", "Szenarien!A1"),
    ("Dashboard", "Kennzahlen und Diagramme.", "Dashboard!A1"),
    ("Offene_Punkte", "Annahmen, Vereinfachungen und nicht modellierte Teile. Vor jeder Interpretation lesen.", "Offene_Punkte!A1"),
])
absatz("Begriffe", [
    ("brutto / netto", "brutto: kuenftige Ueberschuesse bleiben im Schock gleich; netto: sie duerfen sinken und fangen Verluste ab (Art. 206).", None),
    ("FDB", "Kuenftige Ueberschussbeteiligung (future discretionary benefits) im Best Estimate.", None),
    ("SA", "Symmetrische Anpassung des Aktienschocks: nach Kursanstieg hoeher, nach Kursverlust niedriger (Art. 172).", None),
    ("FSP / LLFR / UFR", "First Smoothing Point / letzter liquider Terminzins / langfristiger Zielzins der Extrapolation (Art. 46).", None),
    ("CQS", "Bonitaetsstufe (credit quality step) 0 = beste bis 6 = schlechteste.", None),
    ("LGD", "Verlust bei Ausfall (loss given default).", None),
])
absatz("Technisches", [
    ("Version", "0.6 (gegen den Verordnungstext geprueft, siehe Pruefbericht_DelVO.md)", None),
    ("Rechtsstand", STAND, None),
    ("Einheit", "TEUR; Prozentwerte als Prozent", None),
    ("Farben", "Gelb mit blauer Schrift = Eingabe; schwarz auf weiss = Formel oder Konstante", None),
    ("Namen", "in_ Eingabe, p_ Parameter, corr_ Korrelation, scr_/agg_/om_ Ergebnis, Endung _akt = aktives Szenario, _n = netto", None),
    ("Artikel-Links", "Oeffnen die konsolidierte Verordnung (englisch, rund 50 MB, laedt langsam).", None),
    ("Aenderungen", "Die Mappe entsteht aus build_model.py. Dauerhafte Formelaenderungen dort vornehmen.", None),
])
if alt_a3:
    s["A3"].value = alt_a3


# ---------------------------------------------------------------- Umlaute in allen sichtbaren Texten
SZ = [("ulaessig", "ulässig"), ("massnahm", "maßnahm"), ("Massgeblich", "Maßgeblich"), ("massgeblich", "maßgeblich"), ("roess", "röß"), ("emaess", "emäß"), ("weiss", "weiß"),
      ("aessig", "äßig"), ("heisst", "heißt"), ("grosse", "große"), ("chliess", "chließ"), ("anspruege", "ansprüche")]


def umlaute(t):
    for a, b in SZ:
        t = t.replace(a, b)
    for a, b in [("ae", "ä"), ("oe", "ö"), ("Ae", "Ä"), ("Oe", "Ö"), ("Ue", "Ü")]:
        t = t.replace(a, b)
    return re.sub(r"(?<![aeqAEQ])ue", "ü", t)


def nutzer_umlaute():
    for blatt in wb.worksheets:
        for reihe in blatt.iter_rows():
            for c in reihe:
                v = c.value
                if not isinstance(v, str) or re.fullmatch(r"(in|p|corr|scr|agg|om)_\w+", v):
                    continue
                if v.startswith("=") and c.data_type == "f":
                    if '"' in v and blatt.title in ("Rechenweg", "Dashboard"):
                        c.value = re.sub(r'"[^"]*"', lambda m: umlaute(m[0]), v)
                elif not v.startswith("http"):
                    typ = c.data_type
                    c.value = umlaute(v)
                    c.data_type = typ
        for dv in blatt.data_validations.dataValidation:
            dv.error, dv.errorTitle = umlaute(dv.error or ""), umlaute(dv.errorTitle or "")
