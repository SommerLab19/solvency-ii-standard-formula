"""Erzeugt Dokumentation_SolvII_SF_Modell.docx. Aufruf: python make_doku.py"""
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

BASE = "http://publications.europa.eu/resource/cellar/f437fc5b-7aa8-11f1-bf5e-01aa75ed71a1.0006.02/DOC_1"
VO_AEND = "https://eur-lex.europa.eu/legal-content/EN/TXT/?uri=OJ:L_202600269"
RL = "https://eur-lex.europa.eu/legal-content/EN/TXT/?uri=CELEX:32009L0138"

doc = Document()
sec = doc.sections[0]
sec.page_height, sec.page_width = Cm(29.7), Cm(21)
sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = Cm(2)
st = doc.styles["Normal"]
st.font.name, st.font.size = "Arial", Pt(10.5)
for name, size in [("Title", 18), ("Heading 1", 14), ("Heading 2", 12)]:
    h = doc.styles[name]
    h.font.name, h.font.size = "Arial", Pt(size)
    h.font.color.rgb = RGBColor(0x1F, 0x38, 0x64)
    rf = h.element.rPr.find(qn("w:rFonts"))
    for k in list(rf.attrib):
        if k.endswith("Theme"):
            del rf.attrib[k]


def link(par, text, url):
    rid = par.part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
                             is_external=True)
    h = OxmlElement("w:hyperlink")
    h.set(qn("r:id"), rid)
    r = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rpr.append(color)
    rpr.append(u)
    r.append(rpr)
    t = OxmlElement("w:t")
    t.text = text
    r.append(t)
    h.append(r)
    par._p.append(h)


def art(par, *nums):
    for k, n in enumerate(nums):
        if k:
            par.add_run(", ")
        link(par, f"Art. {n}", f"{BASE}#art_{n}")


def h1(t):
    doc.add_heading(t, 1)


def h2(t):
    doc.add_heading(t, 2)


def p(text):
    return doc.add_paragraph(text)


def quelle(*nums, blatt):
    par = doc.add_paragraph()
    par.add_run("Blatt: ").bold = True
    par.add_run(blatt + "     ")
    par.add_run("Rechtsgrundlage: ").bold = True
    art(par, *nums)


def formel(*lines):
    for line in lines:
        par = doc.add_paragraph()
        par.paragraph_format.left_indent = Cm(0.8)
        par.paragraph_format.space_after = Pt(2)
        r = par.add_run(line)
        r.font.name, r.font.size = "Consolas", Pt(9.5)


def bullet(text):
    doc.add_paragraph(text, style="List Bullet")


def table(header, rows, widths):
    t = doc.add_table(rows=1, cols=len(header))
    t.style = "Light Grid Accent 1"
    for i, h in enumerate(header):
        t.rows[0].cells[i].text = h
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            if isinstance(v, tuple):
                cells[i].text = ""
                art(cells[i].paragraphs[0], *v)
            else:
                cells[i].text = v
    for row in t.rows:
        for i, c in enumerate(row.cells):
            c.width = Cm(widths[i])
            for par in c.paragraphs:
                par.paragraph_format.space_after = Pt(0)
                for r in par.runs:
                    r.font.size = Pt(9)
    tr = t.rows[0]._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader")
    tr.append(th)
    doc.add_paragraph()


# ------------------------------------------------------------------------------
doc.add_heading("Solvency-II-Standardformel: Berechnungslogik des Excel-Modells", 0)
p("Prototyp für ein Lebensversicherungsunternehmen. Modellversion 0.6, Stand 22.12.2026. "
  "Das Modell ist ein Lern- und Prüfwerkzeug und ersetzt kein Produktivmodell.")
par = p("Rechtsstand ab 30.01.2027: ")
link(par, "Delegierte Verordnung (EU) 2015/35, konsolidierte Fassung (englisch)", BASE)
par.add_run(", geändert durch ")
link(par, "Delegierte Verordnung (EU) 2026/269", VO_AEND)
par.add_run("; Basiskorrelationen aus der ")
link(par, "Richtlinie 2009/138/EG, Anhang IV", RL)
par.add_run(". Die Artikel-Links springen in die konsolidierte Fassung. Die Datei ist groß (rund 48 MB laut EUR-Lex) "
            "und lädt entsprechend langsam.")
p("Offen: MCR und Berechnung der Risikomarge sind nicht modelliert. Ein Vergleich mit "
  "Referenzwerten steht aus, weil keine vorliegen.").runs[0].bold = True

h1("1  Aufbau und Rechenfluss")
formel("1. Input            Daten und Szenarien",
       "2. Module           Zinskurven -> SCR_Markt, SCR_Leben, SCR_Gegenpartei",
       "3. Aggregation      BSCR und nBSCR, Verlustausgleich Rueckstellungen",
       "4. SCR_OpRisk       braucht die BSCR",
       "5. Aggregation      latente Steuern, SCR")
table(["Blatt", "Inhalt"], [
    ["Input", "Alle Daten des Nutzers (gelb, blaue Schrift), Szenarioauswahl und Schalter"],
    ["Parameter, Korrelation", "Konstanten aus der Verordnung mit Quelle je Zeile"],
    ["Rechenweg", "Einstieg: jede Größe mit Betrag, Bedeutung, Formel, Artikel und Link zur Berechnung"],
    ["Zins_Extrapolation", "LLFR und UFR für Laufzeiten über dem First Smoothing Point"],
    ["Zinskurven", "Basiskurve und gestresste Kurven je Laufzeit und Szenario"],
    ["SCR_*", "Module; Spalten C–G je ein Szenario, H aktives Szenario, I Erläuterung, J Artikel, K Excel-Formel"],
    ["Aggregation", "BSCR, Verlustausgleich, operationelles Risiko, SCR"],
    ["Szenarien, Dashboard", "Vergleich der Szenarien und Kennzahlen mit Diagrammen"],
    ["Checks, Offene_Punkte", "Automatische Prüfungen; Annahmen und Lücken"],
], [4.2, 12.8])
p("Ein Szenario ist eine Kombination von Hebeln auf die Basisdaten: Parallelverschiebung der Zinskurve sowie "
  "prozentuale Änderungen von Aktien, Immobilien, Spread-Anleihen und Best Estimate. Alle fünf Szenarien werden "
  "gleichzeitig gerechnet; das Dropdown in Input wählt nur die angezeigte Spalte.")
p("Grundprinzip jedes Schocks: Die Kapitalanforderung ist der Verlust an Basiseigenmitteln durch ein sofortiges "
  "Ereignis, mindestens null.")

h1("2  Marktrisiko")
h2("2.1  Zins")
quelle(46, 165, 166, 167, blatt="Zins_Extrapolation, Zinskurven, SCR_Markt")
formel("r_up(m)   = r(m) x (1 + s_up(m)) + b_up(m)",
       "r_down(m) = max( r(m) x (1 - s_down(m)) - b_down(m) ; Floor(m) )",
       "NAV(r)    = Summe_t [ CF_Anlagen(t) - CF_Verpflichtungen(t) ] / (1 + r(t))^t",
       "SCR_up    = max(0 ; NAV(r) - NAV(r_up));   SCR_down entsprechend")
p("Floor: −1,25 % bis Laufzeit 7, −0,893 % ab Laufzeit 20, dazwischen linear. Maßgeblich ist die Richtung mit "
  "dem größeren Netto-Wert (Art. 165(2)); ohne Netto-Angaben die mit dem größeren Brutto-Wert.")
p("Über dem First Smoothing Point (FSP, EUR 20 Jahre) wird die gestresste Kurve extrapoliert (Blatt "
  "Zins_Extrapolation). Der letzte liquide Terminzins (LLFR) entsteht aus den gestressten Zinsen, die Ultimate "
  "Forward Rate (UFR) steigt oder fällt um 15 Basispunkte:")
formel("f_h       = ln(1+UFR) + [LLFR - ln(1+UFR)] x (1 - exp(-a h)) / (a h);   a = 11 %",
       "r(FSP+h)  = [ (1+r_FSP)^FSP x exp(h x f_h) ]^(1/(FSP+h)) - 1",
       "LLFR      = ln[ (1+r_20)^20 / (1+r_15)^15 ] / 5   (EUR, derzeitige Gewichte)")
p("Eine auf Input gelieferte gestresste Kurve hat Vorrang. Der Floor gilt für jede gesenkte Kurve.")
h2("2.2  Aktien")
quelle(168, 169, 172, blatt="SCR_Markt")
formel("Typ 1          = MW x (39 % + SA) + (strategisch + langfristig) x 22 %",
       "Typ 2          = (MW Typ 2 + sonstige Anlagen) x (49 % + SA)",
       "Infrastruktur  = MW x (30 % + 77 % x SA)",
       "SCR_Aktien     = Wurzel( T1^2 + 2 x 0,75 x T1 x (T2 + Infra) + (T2 + Infra)^2 )")
p("SA ist die symmetrische Anpassung zum Stichtag (Eingabe, höchstens ±13 %).")
h2("2.3  Immobilien, Spread, Währung, Konzentration")
quelle(174, 176, 180, 182, 183, 185, 186, 187, 188, blatt="SCR_Markt")
formel("Immobilien     = MW x 25 %",
       "Spread         = Summe_CQS MW x min(1 ; a + b x (Duration - Bandgrenze))",
       "Waehrung       = Fremdwaehrungsexposure x 25 %",
       "Conc_i         = max(0 ; Exposure_i - CT x Assets) x g",
       "Konzentration  = Wurzel( Summe_i Conc_i^2 )")
p("Staatsanleihen des EWR in eigener Währung erhalten keinen Spread- und Konzentrationsschock. Vereinfacht: eine "
  "Duration je Bonitätsstufe; Fremdwährungen zusammengefasst; Verbriefungen und Kreditderivate "
  "fehlen. Pfandbriefe (CQS 0–1) haben im Spreadrisiko eigene Faktoren: 0,7 % bzw. 0,9 % je Jahr bis 5 Jahre, danach "
  "3,5 % bzw. 4,5 % + 0,5 % je Jahr. Sie stammen aus der Ursprungsfassung von Art. 180(1), weil die Tabelle in der "
  "Fassung vom 30.01.2027 fehlt. Konzentration: Pfandbriefe (CQS 0–1) haben die Schwelle 15 %, "
  "einzelne Immobilien 10 % mit g = 12 %.")
h2("2.4  Aggregation Markt")
quelle(164, blatt="SCR_Markt, Korrelation")
formel("SCR_Markt = Wurzel( v' x Korr x v )",
       "v = (Zins, Aktien, Immobilien, Spread, Konzentration, Waehrung)")
p("Zwei Matrizen: Ist der Zinsanstieg maßgeblich, sind die Parameter A und B null; sonst A = 0,5 (Zins zu Aktien "
  "und Immobilien) und B = 0,25 (Zins zu Spread).")

h1("3  Lebensversicherungstechnisches Risiko")
quelle(136, 137, 138, 139, 140, 141, 142, 143, blatt="SCR_Leben")
p("Umschalter auf Input: „Extern“ rechnet SCR = max(0; BE gestresst − BE Basis) mit Werten aus dem "
  "Projektionsmodell. „Vereinfacht“ nutzt Aggregatdaten:")
table(["Schock", "Vorschrift", "Vereinfachte Formel", "Quelle"], [
    ["Sterblichkeit", "+15 % Sterberaten", "0,15·q·Σ CAR_k·(1−q)^(k−1)/(1+i_k)^(k−0,5)", (137, 91)],
    ["Langlebigkeit", "−20 % Sterberaten", "0,2·q·n·1,1^((n−1)/2)·BE", (138, 92)],
    ["Invalidität", "+35 % / +25 %, −20 % Reaktivierung",
     "0,35·CAR1·d1 + 0,25·1,1^((n−3)/2)·(n−1)·CAR2·d2 + 0,2·1,1^((n−1)/2)·t·n·BE", (139, 93)],
    ["Kosten", "+10 %, Inflation +1 Punkt",
     "0,1·EI·n + EI·[((1+i+0,01)^n−1)/(i+0,01) − ((1+i)^n−1)/i]", (140, 94)],
    ["Revision", "+3 % Rentenleistungen", "3 %·BE der betroffenen Renten (Näherung)", (141,)],
    ["Storno Anstieg", "+50 %", "0,5·max(Rate; 67 %)·n·S_up", (142, 95)],
    ["Storno Rückgang", "−50 %", "0,5·max(Rate; 40 %)·n·S_down", (142, 95)],
    ["Massenstorno", "40 % (Gruppen 70 %)", "40 % bzw. 70 % der positiven Surrender Strains", (142,)],
    ["Katastrophe", "+0,15 Prozentpunkte", "0,0015·Σ CAR", (143, 96)],
], [2.7, 3.0, 7.4, 3.9])
p("Storno = größter der drei Stornowerte netto; der Brutto-Wert ist der desselben Szenarios (Art. 142(7)).")
formel("SCR_Leben = Wurzel( v' x Korr_Leben x v )",
       "v = (Sterblichkeit, Langlebigkeit, Invaliditaet, Kosten, Revision, Storno, Katastrophe)")
par = p("Vereinfachte Berechnungen sind nur zulässig, wenn die Verhältnismäßigkeit nach ")
art(par, 88)
par.add_run(" gegeben ist. Das prüft die Mappe nicht.")

h1("4  Gegenparteiausfallrisiko")
quelle(189, 199, 200, 201, 202, blatt="SCR_Gegenpartei")
formel("V_inter = Summe_j,k  PD_k(1-PD_k) PD_j(1-PD_j) / (1,25(PD_k+PD_j) - PD_k PD_j) x TLGD_j x TLGD_k",
       "V_intra = Summe_j  1,5 PD_j(1-PD_j) / (2,5-PD_j) x Summe LGD_i^2",
       "sigma   = Wurzel(V_inter + V_intra)",
       "Typ 1   = 3 sigma   (sigma <= 7 % der Summe LGD)",
       "          5 sigma   (7 % < sigma <= 20 %)",
       "          Summe LGD (sigma > 20 %)",
       "Typ 2   = 90 % Forderungen > 3 Monate + 100 % ausgefallene Darlehen + 15 % sonstige",
       "SCR     = Wurzel( T1^2 + 1,5 x T1 x T2 + T2^2 )")
p("Ohne Rating: Banken Stufe 7 (PD 0,5 %), alle übrigen Adressen 4,2 %.")
p("Die Verlusthöhen (LGD) werden als Eingabe erwartet; ihre Ermittlung (Art. 192 ff.) ist nicht modelliert.")

h1("5  Operationelles Risiko")
quelle(204, blatt="SCR_OpRisk")
formel("Op_Praemien = 4 % x (Earn - Earn_FLV)",
       "            + max(0 ; 4 % x (Earn - 1,2 pEarn - (Earn_FLV - 1,2 pEarn_FLV)))",
       "Op_Rueckst  = 0,45 % x max(0 ; TP - TP_FLV)",
       "SCR_Op      = min(30 % x BSCR ; max(Op_Praemien ; Op_Rueckst)) + 25 % x Kosten_FLV")

h1("6  Aggregation, Verlustausgleich und SCR")
quelle(203, 205, 206, 207, blatt="Aggregation")
formel("BSCR   = Wurzel( m' x Korr_BSCR x m ) + 80 % x immaterielle Vermoegenswerte",
       "m      = (Markt, Gegenpartei, Leben, Kranken = 0, Nichtleben = 0)",
       "nBSCR  = dieselbe Formel mit den Netto-Werten der Module",
       "LAC_TP = max( min(BSCR - nBSCR ; FDB) ; 0 )",
       "Verlust= BSCR - LAC_TP + SCR_Op",
       "LAC_DT = max(0 ; min(Steuersatz x Verlust ; DTL + belegte DTA))",
       "SCR    = Verlust - LAC_DT")
h2("6.1  Überschussbeteiligung: brutto und netto")
p("Brutto bedeutet: Die künftigen Überschüsse (FDB) bleiben unter dem Schock unverändert. Netto bedeutet: Sie "
  "reagieren nach den Regeln für künftige Maßnahmen des Managements. Die Mappe simuliert diese Wechselwirkung nicht. "
  "Netto-Werte sind Eingaben aus dem Projektionsmodell (für Markt, Leben und Gegenpartei). Ohne Eingabe gilt "
  "netto = brutto, dann entsteht kein Verlustausgleich.")
par = p("Grundlage sind die Vorschriften zu künftigen Managementmaßnahmen (")
art(par, 23)
par.add_run(") und zum Verlustausgleich (")
art(par, 206)
par.add_run(").")
p("Netto-Werte gibt es für das Basisszenario und als eigene Tabelle auf Input für die Szenarien 2 bis 5. Eine "
  "leere Zelle übernimmt den Basiswert; dann meldet das Blatt Checks „OFFEN“. Der Nachweis der "
  "Werthaltigkeit latenter Steueransprüche (Art. 207(2a–2c)) ist nicht Teil der Mappe.")

h1("7  Eigenmittel und Solvenzquote")
quelle(69, 70, 72, 74, 76, 82, blatt="Own_Funds, Dashboard")
formel("Ueberschuss        = Aktiva SII - Verbindlichkeiten SII",
       "Ausgleichsruecklage= Ueberschuss - Dividenden - Grundkapital - Ueberschussfonds - Netto-DTA",
       "Tier 1             = Grundkapital + Ueberschussfonds + Ausgleichsruecklage - Abzuege",
       "Tier 1 beschraenkt = min(Nachrang T1 ; 20/80 x max(0 ; Tier 1 unbeschraenkt))",
       "Tier 2 anrechenbar = min(Tier 2 + Ueberhang T1 beschraenkt ; 50 % x SCR)",
       "Tier 3 anrechenbar = max(0 ; min(Tier 3 ; 15 % x SCR ; 50 % x SCR - Tier 2 anrechenbar))",
       "Solvenzquote       = anrechnungsfaehige Eigenmittel / SCR")
p("SII-Werte = HGB-Bilanz plus Umbewertungsspalte, beide auf Input. Tier 3 enthält auch die Netto-Ansprüche "
  "aus latenten Steuern. Die Anrechnung des Überhangs an beschränktem Tier 1 als Tier 2 ist eine Annahme und "
  "nicht am Verordnungstext belegt. Unterschreitet Tier 1 die Hälfte des SCR, meldet das Blatt Checks „WARNUNG“.")
p("In den Szenarien ändern sich die Eigenmittel um die Effekte auf Marktwerte, Zinsbarwerte und Best Estimate. "
  "Latente Steuern und Überschussbeteiligung reagieren dabei nicht; die Risikomarge bleibt konstant.")
p("Wichtig für den Szenariovergleich: Das SCR reagiert nur dann richtig auf ein Szenario, wenn dessen "
  "Netto-Werte aus dem Projektionsmodell eingetragen sind. Sonst fängt der Verlustausgleich die Änderung "
  "der BSCR weitgehend auf.").runs[0].bold = True

h1("8  Durchgerechnetes Beispiel")
p("Aus SolvII_SF_Modell_Testdaten.xlsx, Szenario Basis. Alle Eingaben sind erfunden und nur zum Nachvollziehen "
  "gedacht. Beträge in TEUR.")
table(["Schritt", "Brutto", "Netto"], [
    ["SCR Markt", "20.400,48", "15.384,75"],
    ["SCR Gegenpartei", "354,00", "200,00"],
    ["SCR Leben (vereinfacht)", "9.650,77", "1.313,85"],
    ["BSCR", "24.842,90", "15.898,76"],
    ["Verlustausgleich Rückstellungen (FDB 24.500)", "8.944,14", ""],
    ["Operationelles Risiko", "381,00", ""],
    ["Verlustausgleich latente Steuern (Grenze DTL + DTA)", "3.000,00", ""],
    ["SCR = 24.842,90 − 8.944,14 + 381,00 − 3.000,00", "13.279,76", ""],
    ["Anrechnungsfähige Eigenmittel (Tier 1 11.900, Tier 2 1.900, Tier 3 500)", "14.300,00", ""],
    ["Solvenzquote = 14.300,00 / 13.279,76", "107,7 %", ""],
], [9.5, 3.2, 4.3])

h1("9  Prüfung und Grenzen")
table(["Prüfskript", "Umfang", "Ergebnis"], [
    ["verify_unabhaengig.py", "625 Einzelvergleiche, Gesamtmodell, ohne Projektcode", "bestanden"],
    ["verify_markt.py", "210 Einzelvergleiche, 15 Grenzfälle", "bestanden"],
    ["verify_leben.py", "330 Einzelvergleiche, 30 Grenzfälle", "bestanden"],
    ["verify_agg.py", "300 Einzelvergleiche, 20 Grenzfälle", "bestanden"],
    ["verify_om.py", "210 Einzelvergleiche, 3 Datensätze", "bestanden"],
    ["Referenzwerte", "Vergleich mit Produktivmodell oder QRT", "offen"],
], [4.0, 9.0, 4.0])
p("Formeln und Prüfskripte haben denselben Autor. Die Skripte finden Rechenfehler, aber keine gemeinsame "
  "Fehlinterpretation der Verordnung. Eine Durchsicht "
  "gegen den Verordnungstext mit allen Abweichungen steht in Pruefbericht_DelVO.md. Die vollständige Liste der Annahmen steht "
  "auf dem Blatt Offene_Punkte.")

foot = sec.footer.paragraphs[0]
foot.text = "SolvII_SF_Modell – Berechnungslogik – Seite "
fld = OxmlElement("w:fldSimple")
fld.set(qn("w:instr"), "PAGE")
foot._p.append(fld)

doc.save("../docs/Dokumentation_SolvII_SF_Modell.docx")
print("ok")
