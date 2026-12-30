"""Erzeugt SolvII_SF_Modell.xlsx. Stand dieses Skripts: alle Module bis Solvenzquote und Dashboard.

Aufruf:  python build_model.py            (leere Eingaben)
         python build_model.py --testdaten (erfundene Testwerte, eigene Datei)
         python build_model.py [--testdaten] --en (dieselbe Mappe auf Englisch)
"""
import sys

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter, quote_sheetname
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import ArrayFormula

import params_markt as PM

TEST = "--testdaten" in sys.argv
EN = "--en" in sys.argv
OUT = "SolvII_SF_Modell_Testdaten.xlsx" if TEST else "SolvII_SF_Modell.xlsx"
if EN:
    OUT = "SolvencyII_SF_Model_Testdata.xlsx" if TEST else "SolvencyII_SF_Model.xlsx"
STAND = "Delegierte VO (EU) 2015/35 i.d.F. der Delegierten VO (EU) 2026/269 (Anwendung ab 30.01.2027)"

SHEETS = ["Readme", "Rechenweg", "Input", "Parameter", "Korrelation", "Zins_Extrapolation", "Zinskurven", "SCR_Markt", "SCR_Leben",
          "SCR_Gegenpartei", "SCR_OpRisk", "Aggregation", "Own_Funds", "Szenarien",
          "Dashboard", "Checks", "Offene_Punkte"]
N_SCEN = 5

F = "Arial"
BASE = Font(name=F, size=10)
BOLD = Font(name=F, size=10, bold=True)
TITLE = Font(name=F, size=14, bold=True)
H = Font(name=F, size=10, bold=True, color="FFFFFF")
BLUE = Font(name=F, size=10, color="0000FF")
HFILL = PatternFill("solid", fgColor="1F3864")
SFILL = PatternFill("solid", fgColor="D9E1F2")
INFILL = PatternFill("solid", fgColor="FFF2CC")
thin = Side(style="thin", color="BFBFBF")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)

wb = Workbook()
wb.remove(wb.active)
ws = {n: wb.create_sheet(n) for n in SHEETS}


def name(n, sheet, ref):
    cells = ":".join("$" + "".join(filter(str.isalpha, p)) + "$" + "".join(filter(str.isdigit, p))
                     for p in ref.split(":"))
    assert n not in wb.defined_names, n
    wb.defined_names[n] = DefinedName(n, attr_text=f"{quote_sheetname(sheet)}!{cells}")


def put(s, ref, value, font=BASE, fill=None, fmt=None, border=False):
    c = s[ref]
    c.value = value
    c.font = font
    if fill:
        c.fill = fill
    if fmt:
        c.number_format = fmt
    if border:
        c.border = BOX
    return c


def inp(s, ref, value=None, fmt="#,##0"):
    return put(s, ref, value, BLUE, INFILL, fmt, True)


def title(s, text, sub):
    put(s, "A1", text, TITLE)
    put(s, "A2", sub)


def header(s, row, labels, col=1):
    for i, lab in enumerate(labels):
        c = put(s, f"{get_column_letter(col + i)}{row}", lab, H, HFILL, border=True)
        c.alignment = Alignment(wrap_text=True, vertical="center")


def section(s, row, text, ncol):
    for i in range(ncol):
        put(s, f"{get_column_letter(i + 1)}{row}", text if i == 0 else None, BOLD, SFILL)


def widths(s, *w):
    for i, x in enumerate(w, 1):
        s.column_dimensions[get_column_letter(i)].width = x


def dropdown(s, ref, source):
    dv = DataValidation(type="list", formula1=source, allow_blank=False,
                        showErrorMessage=True, errorTitle="Ungueltig",
                        error="Bitte einen Wert aus der Liste waehlen.")
    s.add_data_validation(dv)
    dv.add(ref)


# --------------------------------------------------------------------- Input
s = ws["Input"]
title(s, "Eingaben", "Nur gelbe Zellen mit blauer Schrift sind Eingaben. Betraege in TEUR.")
widths(s, 62, 16, 16, 16, 16, 16, 16, 16, 40)
r = 4


def inblock(label, items):
    """items: (Beschriftung, Name, Format, Vorgabewert, Liste)"""
    global r
    section(s, r, label, 9)
    r += 1
    for text, nm, fmt, val, lst in items:
        put(s, f"A{r}", text)
        inp(s, f"B{r}", val, fmt)
        name(nm, "Input", f"B{r}")
        if lst:
            dropdown(s, f"B{r}", lst)
        r += 1
    r += 1


def intable(label, cols, rows, fmts, nm):
    """Tabelle mit fester Zeilenbeschriftung; jede Eingabespalte bekommt einen Namen."""
    global r
    section(s, r, label, 9)
    r += 1
    header(s, r, cols)
    r += 1
    first = r
    for lab in rows:
        put(s, f"A{r}", lab, border=True)
        for i, fm in enumerate(fmts):
            inp(s, f"{get_column_letter(2 + i)}{r}", None, fm)
        r += 1
    for i in range(len(fmts)):
        col = get_column_letter(2 + i)
        name(f"{nm}_{i + 1}", "Input", f"{col}{first}:{col}{r - 1}")
    name(f"{nm}_Label", "Input", f"A{first}:A{r - 1}")
    r += 1


SCEN_NAMES = ["Basis", "Szenario 2", "Szenario 3", "Szenario 4", "Szenario 5"]

# Szenarien zuerst, damit die Auswahl oben steht
section(s, r, "Steuerung", 9)
r += 1
put(s, f"A{r}", "Aktives Szenario")
inp(s, f"B{r}", "Basis", "@")
name("in_Szenario", "Input", f"B{r}")
scen_cell = f"B{r}"
r += 2
inblock("Allgemein", [
    ("Stichtag", "in_Stichtag", "DD.MM.YYYY", None, None),
    ("Berichtswaehrung", "in_Waehrung", "@", "EUR", None),
    ("Methode Lebensschocks", "in_MethodeLeben", "@", "Vereinfacht", '"Extern,Vereinfacht"'),
    ("Verlustausgleich latente Steuern anwenden", "in_SchalterLACDT", "@", "Ja", '"Ja,Nein"'),
    ("Verlustausgleich vt. Rueckstellungen anwenden", "in_SchalterLACTP", "@", "Ja", '"Ja,Nein"'),
    ("Symmetrische Anpassung Aktien zum Stichtag (EIOPA, Art. 172)", "in_symadj", "0.00%", None, None),
])

section(s, r, "Szenariodefinition (Hebel auf die Basisdaten; Basis = alle Null)", 9)
r += 1
header(s, r, ["Hebel"] + [f"Spalte {i}" for i in range(1, N_SCEN + 1)])
r += 1
put(s, f"A{r}", "Name des Szenarios", border=True)
for i, n in enumerate(SCEN_NAMES):
    inp(s, f"{get_column_letter(2 + i)}{r}", n, "@")
name("in_SzenarioNamen", "Input", f"B{r}:F{r}")
r += 1
for text, nm, fm in [("Parallelverschiebung Zinskurve (Basispunkte)", "in_hebel_Zins", "0"),
                     ("Aenderung Marktwert Aktien (%)", "in_hebel_Aktien", "0.0%"),
                     ("Aenderung Marktwert Immobilien (%)", "in_hebel_Immo", "0.0%"),
                     ("Aenderung Marktwert Anleihen Kreditspread (%)", "in_hebel_Spread", "0.0%"),
                     ("Aenderung Best Estimate (%)", "in_hebel_BE", "0.0%")]:
    put(s, f"A{r}", text, border=True)
    for i in range(N_SCEN):
        inp(s, f"{get_column_letter(2 + i)}{r}", 0 if i == 0 else None, fm)
    name(nm, "Input", f"B{r}:F{r}")
    r += 1
r += 1
dropdown(s, scen_cell, "in_SzenarioNamen")

SPARTEN = ["Kapitalbildende Versicherung", "Risikoversicherung", "Rentenversicherung",
           "Berufsunfaehigkeit / Invaliditaet", "Fondsgebundene Versicherung"]
intable("Bestand je Sparte", ["Sparte", "Deckungsrueckstellung (HGB)", "Best Estimate brutto",
                              "davon zukuenftige Ueberschuesse", "Risikokapital", "Jahresbeitrag",
                              "Jaehrliche Kosten", "Modifizierte Duration"],
        SPARTEN, ["#,##0"] * 6 + ["0.00"], "in_bestand")

SHOCKS = ["Sterblichkeit", "Langlebigkeit", "Invaliditaet", "Storno Anstieg", "Storno Rueckgang",
          "Massenstorno", "Kosten", "Revision", "Katastrophe"]
inblock("Methode 'Extern': Basiswert aus dem Projektionsmodell", [
    ("Best Estimate Leben, Basislauf", "in_BE_basis", "#,##0", None, None),
])
intable("Methode 'Extern': gestresster Best Estimate aus dem Projektionsmodell",
        ["Schock", "BE gestresst brutto (Ueberschuesse wie Basis)", "BE gestresst netto (Ueberschuesse reagieren)"],
        SHOCKS, ["#,##0"] * 2, "in_extern")
inblock("Methode 'Vereinfacht': Aggregatdaten (Art. 91-96)", [
    ("Sterblichkeit: erwartete Sterberate q (Art. 91)", "in_q_mort", "0.0000", None, None),
    ("Sterblichkeit: mod. Duration n der Todesfallleistungen", "in_dur_mort", "0.00", None, None),
    ("Langlebigkeit: Sterberate q naechste 12 Monate (Art. 92)", "in_q_long", "0.0000", None, None),
    ("Langlebigkeit: mod. Duration n der Leistungen", "in_dur_long", "0.00", None, None),
    ("Langlebigkeit: Best Estimate betroffener Vertraege", "in_BE_long", "#,##0", None, None),
    ("Invaliditaet: CAR heute (Art. 93)", "in_CAR1", "#,##0", None, None),
    ("Invaliditaet: CAR nach 12 Monaten", "in_CAR2", "#,##0", None, None),
    ("Invaliditaet: Rate d1 (naechste 12 Monate)", "in_d1", "0.0000", None, None),
    ("Invaliditaet: Rate d2 (Monate 13-24)", "in_d2", "0.0000", None, None),
    ("Invaliditaet: mod. Duration n", "in_dur_dis", "0.00", None, None),
    ("Invaliditaet: erwartete Beendigungsrate t", "in_t_dis", "0.0000", None, None),
    ("Invaliditaet: Best Estimate", "in_BE_dis", "#,##0", None, None),
    ("Kosten: Verwaltungskosten letztes Jahr EI (Art. 94)", "in_EI", "#,##0", None, None),
    ("Kosten: mod. Duration n der Cashflows", "in_dur_exp", "0.00", None, None),
    ("Kosten: Inflationsrate i", "in_infl", "0.00%", None, None),
    ("Storno Anstieg: mittlere Stornorate (Art. 95)", "in_lapse_up", "0.00%", None, None),
    ("Storno Anstieg: Abwicklungsdauer n (Jahre)", "in_n_up", "0.00", None, None),
    ("Summe positiver Surrender Strains", "in_S_up", "#,##0", None, None),
    ("davon Gruppen-Altersvorsorge (Art. 142(6)(a))", "in_S_up_gruppe", "#,##0", None, None),
    ("Storno Rueckgang: mittlere Stornorate", "in_lapse_down", "0.00%", None, None),
    ("Storno Rueckgang: Abwicklungsdauer n (Jahre)", "in_n_down", "0.00", None, None),
    ("Summe negativer Surrender Strains (positiv eingeben)", "in_S_down", "#,##0", None, None),
    ("Revision: Best Estimate betroffener Renten", "in_BE_rev", "#,##0", None, None),
    ("Katastrophe: Summe CAR heute (Art. 96)", "in_CAR_cat", "#,##0", None, None),
])
intable("Methode 'Vereinfacht': Netto-Kapitalanforderung mit Ueberschussreaktion (optional, Art. 206(2)(d))",
        ["Schock", "Netto-Kapitalanforderung"], SHOCKS, ["#,##0"], "in_vnetto")
name("in_vnetto", "Input", wb.defined_names["in_vnetto_1"].attr_text.split("!")[1].replace("$", ""))

ASSETS = ["Staatsanleihen EWR", "Unternehmensanleihen und Pfandbriefe", "Verbriefungen",
          "Darlehen (ohne Hypotheken nach Art. 191)", "Aktien Typ 1", "Aktien Typ 2", "Aktien qualifizierte Infrastruktur",
          "Strategische Beteiligungen", "Langfristige Aktienanlagen", "Immobilien",
          "Einlagen / Zahlungsmittel", "Anlagen fondsgebunden", "Sonstige (Schock wie Aktien Typ 2, Art. 168(3))",
          "Hypotheken nach Art. 191 (LGD bei Gegenpartei Typ 2 eingeben)"]
intable("Kapitalanlagen je Klasse", ["Klasse", "Marktwert", "davon Fremdwaehrung", "Modifizierte Duration"],
        ASSETS, ["#,##0", "#,##0", "0.00"], "in_anlagen")
ASSET_KEYS = ["staat", "corp", "verbr", "darl", "typ1", "typ2", "infra", "strat", "lte", "immo",
              "cash", "flv", "sonst", "hypo"]
first_asset = r - 1 - len(ASSETS)
for k, key in enumerate(ASSET_KEYS):
    name(f"in_mv_{key}", "Input", f"B{first_asset + k}")
    name(f"in_fw_{key}", "Input", f"C{first_asset + k}")

intable("Anleihen und Darlehen nach Bonitaet (Spreadrisiko)",
        ["Bonitaetsstufe (CQS)", "Marktwert Anleihen und Darlehen", "Spread-Duration",
         "Marktwert Verbriefungen", "Spread-Duration"],
        [f"CQS {i}" for i in range(7)] + ["Ohne Rating", "Pfandbrief CQS 0", "Pfandbrief CQS 1"], ["#,##0", "0.00", "#,##0", "0.00"], "in_spread")

intable("Einzeladressen (Konzentrationsrisiko)", ["Nr.", "Name", "Exposure", "Bonitaetsstufe (0-6)", "Art der Adresse"],
        [f"Adresse {i}" for i in range(1, 16)], ["@", "#,##0", "0.00", "@"], "in_konz")
dropdown(s, wb.defined_names["in_konz_4"].attr_text.split("!")[1].replace("$", ""), '"Standard,Pfandbrief,Immobilie"')

intable("Gegenparteien Typ 1", ["Nr.", "Name", "Verlust bei Ausfall (LGD)", "Bonitaetsstufe (0-6; 7 = Bank ohne Rating)"],
        [f"Gegenpartei {i}" for i in range(1, 11)], ["@", "#,##0", "0"], "in_cpty1")

inblock("Gegenparteien Typ 2", [
    ("Forderungen an Vermittler, ueberfaellig > 3 Monate", "in_cpty2_alt", "#,##0", None, None),
    ("LGD ausgefallene / gestundete Darlehen", "in_cpty2_default", "#,##0", None, None),
    ("Sonstige Typ-2-Forderungen", "in_cpty2_sonst", "#,##0", None, None),
])
MARKT_NETTO = ["Zins Anstieg", "Zins Rueckgang", "Aktien Typ 1", "Aktien Typ 2", "Infrastrukturaktien",
               "Immobilien", "Spread", "Waehrung", "Konzentration"]
intable("Netto-Kapitalanforderungen mit Ueberschussreaktion: Markt (optional, Art. 206)",
        ["Untermodul", "Netto-Kapitalanforderung"], MARKT_NETTO, ["#,##0"], "in_nm")
name("in_netto_markt", "Input", wb.defined_names["in_nm_1"].attr_text.split("!")[1].replace("$", ""))
inblock("Netto-Kapitalanforderung Gegenpartei (optional, Art. 206(2)(c))", [
    ("Gegenparteiausfallrisiko netto", "in_netto_cpty", "#,##0", None, None),
])
intable("Netto-Kapitalanforderungen je Szenario 2-5 (optional; leer = Wert des Basisszenarios)",
        ["Netto-Kapitalanforderung"] + [f"=INDEX(in_SzenarioNamen,{i})" for i in range(2, 6)],
        [f"Leben: {x}" for x in SHOCKS] + [f"Markt: {x}" for x in MARKT_NETTO] + ["Gegenpartei"],
        ["#,##0"] * 4, "in_nsz")
name("in_netto_sz", "Input", wb.defined_names["in_nsz_1"].attr_text.split("!")[1].replace("$", "").split(":")[0]
     + ":" + wb.defined_names["in_nsz_4"].attr_text.split(":")[-1].replace("$", ""))
inblock("Operationelles Risiko", [
    ("Verdiente Bruttopraemien Leben, letzte 12 Monate", "in_op_Praemie", "#,##0", None, None),
    ("Verdiente Bruttopraemien Leben, 12 Monate davor", "in_op_PraemieVj", "#,##0", None, None),
    ("davon fondsgebunden, letzte 12 Monate", "in_op_PraemieFLV", "#,##0", None, None),
    ("davon fondsgebunden, 12 Monate davor", "in_op_PraemieFLVVj", "#,##0", None, None),
    ("Vt. Rueckstellungen Leben brutto (ohne Risikomarge)", "in_op_TP", "#,##0", None, None),
    ("davon fondsgebunden", "in_op_TPFLV", "#,##0", None, None),
    ("Kosten fondsgebundenes Geschaeft, 12 Monate", "in_op_KostenFLV", "#,##0", None, None),
])
inblock("Latente Steuern", [
    ("Unternehmenssteuersatz", "in_Steuersatz", "0.0%", None, None),
    ("Latente Steuerverbindlichkeiten (netto)", "in_DTL", "#,##0", None, None),
    ("Zusaetzlich werthaltige latente Steueranspruege (belegt)", "in_DTA_werthaltig", "#,##0", None, None),
])
intable("Solvency-II-Bilanz (Ueberleitung)", ["Position", "HGB", "Umbewertung Solvency II"],
        ["Immaterielle Vermoegenswerte", "Kapitalanlagen", "Latente Steueranspruege", "Uebrige Aktiva",
         "Vt. Rueckstellungen (Best Estimate)", "Risikomarge", "Latente Steuerschulden",
         "Nachrangige Verbindlichkeiten", "Uebrige Verbindlichkeiten"], ["#,##0"] * 2, "in_bilanz")
intable("Eigenmittelbestandteile", ["Bestandteil", "Betrag"],
        ["Grundkapital inkl. Agio", "Ueberschussfonds", "Vorhersehbare Dividenden",
         "Nachrang Tier 1 (beschraenkt)", "Nachrang Tier 2", "Nachrang / Sonstiges Tier 3",
         "Ergaenzende Eigenmittel Tier 2", "Nicht verfuegbare Eigenmittel (Abzug)"], ["#,##0"], "in_om")
inblock("Zinskurve: Stammdaten", [
    ("Ultimate Forward Rate (UFR)", "in_UFR", "0.00%", None, None),
    ("First Smoothing Point (Jahre)", "in_FSP", "0", 20, None),
    ("Konvergenzparameter Alpha (Art. 46(1b), 46a)", "in_alpha", "0.0%", 0.11, None),
    ("Letzte liquide Laufzeit vor dem FSP (Jahre)", "in_llfr_start", "0", 15, None),
])
intable("Letzter liquider Terminzins (LLFR): Laufzeiten nach dem FSP, Art. 46(1c)",
        ["Laufzeit (Jahre)", "Gewicht", "Beobachteter Zins (optional)"], [25, 30, 40, 50], ["0.0%", "0.000%"], "in_llfr")
for c, in s[wb.defined_names["in_llfr_1"].attr_text.split("!")[1].replace("$", "")]:
    c.value = 0

section(s, r, "Risikofreie Zinskurve (EIOPA, Spot, ohne VA) und Cashflows je Laufzeitjahr", 9)
r += 1
header(s, r, ["Laufzeit (Jahre)", "Spot-Zins", "Cashflow zinssensitive Anlagen",
              "Cashflow Verpflichtungen", "Stressed Spot up (> FSP, optional)",
              "Stressed Spot down (> FSP, optional)", "Risikokapital CAR_k (Art. 91)"])
r += 1
first = r
for m in range(1, 101):
    put(s, f"A{r}", m, fmt="0", border=True)
    inp(s, f"B{r}", None, "0.000%")
    inp(s, f"C{r}", None, "#,##0")
    inp(s, f"D{r}", None, "#,##0")
    inp(s, f"E{r}", None, "0.000%")
    inp(s, f"F{r}", None, "0.000%")
    inp(s, f"G{r}", None, "#,##0")
    r += 1
for nm, col in [("in_Laufzeit", "A"), ("in_Spot", "B"), ("in_CF_Aktiva", "C"),
                ("in_CF_Passiva", "D"), ("in_Spot_up_ext", "E"), ("in_Spot_down_ext", "F"), ("in_CAR", "G")]:
    name(nm, "Input", f"{col}{first}:{col}{r - 1}")
s.freeze_panes = "A4"

# ----------------------------------------------------------------- Parameter
s = ws["Parameter"]
title(s, "Parameter der Standardformel", f"Rechtsstand: {STAND}. Befuellt.")
widths(s, 26, 58, 14, 14, 14, 14, 48, 12)
r = 4


MARKT_STATUS = []


def pblock(label, items):
    global r
    section(s, r, label, 8)
    r += 1
    header(s, r, ["Name", "Beschreibung", "Wert", "", "", "", "Quelle", "Status"])
    r += 1
    for nm, desc, src in items:
        put(s, f"A{r}", nm, border=True)
        put(s, f"B{r}", desc, border=True)
        val, quelle, fm = PM.SKALARE.get(nm, (None, src + " (noch zu pruefen)", "0.00%"))
        put(s, f"C{r}", val, fmt=fm, border=True)
        put(s, f"G{r}", quelle, border=True)
        if val is not None:
            MARKT_STATUS.append(f"H{r}")
        put(s, f"H{r}", f'=IF(ISNUMBER(C{r}),"OK","OFFEN")', border=True)
        name(nm, "Parameter", f"C{r}")
        r += 1
    r += 1


pblock("Aktienrisiko", [
    ("p_eq_typ1", "Schock Aktien Typ 1 (Basis)", "Art. 169"),
    ("p_eq_typ2", "Schock Aktien Typ 2 (Basis)", "Art. 169"),
    ("p_eq_infra", "Schock qualifizierte Infrastrukturaktien", "Art. 169"),
    ("p_eq_strat", "Schock strategische Beteiligungen", "Art. 169"),
    ("p_eq_lte", "Schock langfristige Aktienanlagen", "Art. 169, 171a-171d"),
    ("p_eq_infra_sa", "Infrastrukturaktien: Anteil symmetrische Anpassung", "Art. 169"),
    ("p_eq_symadj_max", "Grenze der symmetrischen Anpassung (+/-)", "Art. 172"),
    ("p_eq_corr", "Korrelation Typ 1 / Typ 2", "Art. 168"),
])
pblock("Zinsrisiko", [
    ("p_ufr_schock", "Schock auf die Ultimate Forward Rate (+/-)", "Art. 166, 167"),
])
pblock("Immobilien- und Waehrungsrisiko", [
    ("p_immo", "Schock Immobilien", "Art. 174"),
    ("p_fx", "Schock Fremdwaehrung", "Art. 188"),
])
pblock("Spread- und Konzentrationsrisiko", [
    ("p_spread_dur_min", "Mindestduration Spreadrisiko", "Art. 176"),
    ("p_konz_ct_pfand", "Konzentration: Schwelle Pfandbriefe (CQS 0-1)", "Art. 187"),
    ("p_konz_ct_immo", "Konzentration: Schwelle einzelne Immobilie", "Art. 187"),
    ("p_konz_g_immo", "Konzentration: Faktor g einzelne Immobilie", "Art. 187"),
    ("p_konz_ohne", "Bonitaetsstufe fuer Adressen ohne Angabe", "Art. 182"),
])
pblock("Lebensversicherung", [
    ("p_mort", "Anstieg der Sterberaten", "Art. 137"),
    ("p_long", "Rueckgang der Sterberaten", "Art. 138"),
    ("p_dis_j1", "Invaliditaet: Anstieg Jahr 1", "Art. 139"),
    ("p_dis_folge", "Invaliditaet: Anstieg Folgejahre", "Art. 139"),
    ("p_dis_reakt", "Invaliditaet: Rueckgang Reaktivierung", "Art. 139"),
    ("p_lapse_up", "Storno: Anstieg der Optionsausuebung", "Art. 142"),
    ("p_lapse_down", "Storno: Rueckgang der Optionsausuebung", "Art. 142"),
    ("p_lapse_mass", "Massenstorno (Privatkunden)", "Art. 142"),
    ("p_exp_niveau", "Kosten: Anstieg Niveau", "Art. 140"),
    ("p_exp_infl", "Kosten: Zuschlag Inflation (Prozentpunkte)", "Art. 140"),
    ("p_rev", "Revision: Anstieg Rentenleistungen", "Art. 141"),
    ("p_cat", "Katastrophe: absoluter Anstieg Sterberate", "Art. 143"),
    ("p_lapse_mass_gruppe", "Massenstorno Gruppen-Altersvorsorge", "Art. 142"),
    ("p_simpl_wachstum", "Vereinfachung: Wachstumsfaktor", "Art. 92"),
    ("p_simpl_lapse_min_up", "Vereinfachung: Mindeststornorate Anstieg", "Art. 95"),
    ("p_simpl_lapse_min_down", "Vereinfachung: Mindeststornorate Rueckgang", "Art. 95"),
])
pblock("Operationelles Risiko", [
    ("p_op_praem_leben", "Faktor verdiente Praemien Leben", "Art. 204"),
    ("p_op_tp_leben", "Faktor vt. Rueckstellungen Leben", "Art. 204"),
    ("p_op_wachstum", "Wachstumsschwelle Praemien", "Art. 204"),
    ("p_op_flv", "Faktor Kosten fondsgebunden", "Art. 204"),
    ("p_op_cap", "Obergrenze in Prozent der BSCR", "Art. 204"),
])
pblock("Gegenparteiausfall", [
    ("p_cpty2_alt", "Faktor Typ 2, ueberfaellig > 3 Monate", "Art. 202"),
    ("p_cpty2_def", "Faktor Typ 2, ausgefallene Darlehen", "Art. 202"),
    ("p_cpty_v_inter", "Typ 1: Konstante V_inter", "Art. 201"),
    ("p_cpty_v_intra", "Typ 1: Zaehlerkonstante V_intra", "Art. 201"),
    ("p_cpty_v_intra_n", "Typ 1: Nennerkonstante V_intra", "Art. 201"),
    ("p_intang", "Schock immaterielle Vermoegenswerte", "Art. 203"),
    ("p_cpty2_sonst", "Faktor Typ 2, sonstige", "Art. 202"),
    ("p_cpty_corr", "Aggregation Typ 1 / Typ 2", "Art. 189"),
    ("p_cpty_q_low", "Typ 1: Multiplikator niedrige Verlustvarianz", "Art. 200"),
    ("p_cpty_q_high", "Typ 1: Multiplikator mittlere Verlustvarianz", "Art. 200"),
    ("p_cpty_s_low", "Typ 1: Schwelle 1 (Std.abw. / LGD)", "Art. 200"),
    ("p_cpty_s_high", "Typ 1: Schwelle 2 (Std.abw. / LGD)", "Art. 200"),
])
pblock("Eigenmittel: Anrechnungsgrenzen (in Prozent des SCR)", [
    ("p_t1_min", "Mindestanteil Tier 1", "Art. 82"),
    ("p_t3_max", "Hoechstanteil Tier 3", "Art. 82"),
    ("p_t23_max", "Hoechstanteil Tier 2 und 3", "Art. 82"),
    ("p_t1r_max", "Hoechstanteil beschraenktes Tier 1 an Tier 1", "Art. 82"),
])


def ptable(label, cols, rows, fmt, nm, src, data=None):
    global r
    section(s, r, f"{label}  [Quelle: {src}]", 11)
    r += 1
    header(s, r, cols)
    r += 1
    first = r
    for k, lab in enumerate(rows):
        put(s, f"A{r}", lab, border=True)
        for i in range(len(cols) - 1):
            val = None if data is None else data[k][i]
            put(s, f"{get_column_letter(2 + i)}{r}", val, fmt=fmt, border=True)
        r += 1
    last = get_column_letter(len(cols))
    name(nm, "Parameter", f"B{first}:{last}{r - 1}")
    name(f"{nm}_Zeile", "Parameter", f"A{first}:A{r - 1}")
    r += 1
    return first


# Zinsschocks: 1..50 aus der Tabelle, 60 und 90 nach Art. 166/167 (s bei 60 linear zwischen 50 und 90)
zins = [[float(x) for x in z.split()] for z in PM.ZINS.split("\n") if z.strip()]
zdata = [[v / 100 for v in z[1:]] for z in zins]
laufzeiten = [int(z[0]) for z in zins] + [60, 90]
r50 = r + 2 + 49
r90 = r + 2 + 51
zdata.append([f"=B{r50}+(B{r90}-B{r50})*(A{r50 + 1}-A{r50})/(A{r90}-A{r50})", PM.ZINS_B_AB_60 / 100,
              f"=D{r50}+(D{r90}-D{r50})*(A{r50 + 1}-A{r50})/(A{r90}-A{r50})", PM.ZINS_B_AB_60 / 100])
zdata.append([PM.ZINS_S_AB_90 / 100, PM.ZINS_B_AB_60 / 100, PM.ZINS_S_AB_90 / 100, PM.ZINS_B_AB_60 / 100])
zfirst = ptable("Zinsschocks je Laufzeit", ["Laufzeit", "s_up", "b_up", "s_down", "b_down"],
                laufzeiten, "0.00%", "p_zins", "Art. 166(2), 167(2)", zdata)
for k, nm in enumerate(["p_zins_lz", "p_s_up", "p_b_up", "p_s_down", "p_b_down"]):
    col = get_column_letter(1 + k)
    name(nm, "Parameter", f"{col}{zfirst}:{col}{zfirst + len(laufzeiten) - 1}")
ffirst = ptable("Untergrenze Zinsschock down", ["Laufzeit", "Floor"], [a for a, _ in PM.ZINS_FLOOR], "0.000%",
                "p_zinsfloor", "Art. 167(1)", [[b / 100] for _, b in PM.ZINS_FLOOR])
for k, nm in enumerate(["p_floor_lz1", "p_floor_lz2", "p_floor_lz3"]):
    name(nm, "Parameter", f"A{ffirst + k}")
    name(nm.replace("lz", "w"), "Parameter", f"B{ffirst + k}")

bfirst = r + 2
section(s, r, "Spreadrisiko: untere Grenze der Durationsbaender  [Quelle: Art. 176(3)]", 11)
header(s, r + 1, ["", "bis 5", "5-10", "10-15", "15-20", "ueber 20"])
put(s, f"A{bfirst}", "Untergrenze (Jahre)", border=True)
for i, v in enumerate(PM.SPREAD_BAENDER):
    put(s, f"{get_column_letter(2 + i)}{bfirst}", v, fmt="0", border=True)
name("p_spread_band", "Parameter", f"B{bfirst}:F{bfirst}")
r = bfirst + 2
SPREAD_ROWS = list(PM.SPREAD)
BAND_COLS = ["CQS", "bis 5", "5-10", "10-15", "15-20", "ueber 20"]
ptable("Spreadrisiko: Faktor a", BAND_COLS, SPREAD_ROWS, "0.0%", "p_spread_a", "Art. 176(3), (4); Pfandbriefe Art. 180(1), Tabelle der Ursprungsfassung",
       [[a / 100 for a, _ in PM.SPREAD[k]] for k in SPREAD_ROWS])
ptable("Spreadrisiko: Faktor b je Durationsjahr", BAND_COLS, SPREAD_ROWS, "0.0%", "p_spread_b", "Art. 176(3), (4); Pfandbriefe Art. 180(1), Tabelle der Ursprungsfassung",
       [[b / 100 for _, b in PM.SPREAD[k]] for k in SPREAD_ROWS])
kfirst = ptable("Konzentrationsrisiko je Bonitaetsstufe", ["CQS", "Schwelle CT", "Faktor g"],
                ["0", "1", "2", "3", "4", "5", "6"], "0.0%", "p_konz", "Art. 185, 186",
                [[a / 100, b / 100] for a, b in PM.KONZ])
name("p_konz_ct", "Parameter", f"B{kfirst}:B{kfirst + 6}")
name("p_konz_g", "Parameter", f"C{kfirst}:C{kfirst + 6}")
ptable("Ausfallwahrscheinlichkeit je Bonitaetsstufe", ["CQS", "PD"],
       ["0", "1", "2", "3", "4", "5", "6", "7 (Bank ohne Rating)"], "0.000%", "p_pd", "Art. 199(2), (6), (7)", [[x / 100] for x in PM.PD])

# --------------------------------------------------------------- Korrelation
s = ws["Korrelation"]
title(s, "Korrelationsmatrizen", "Alle Matrizen befuellt. Pruefergebnis steht unter jeder Matrix.")
widths(s, 26, 14, 14, 14, 14, 14, 14, 14, 40)
r = 4
CHECKREFS = []


def matrix(label, items, nm, src, data=None):
    global r
    n = len(items)
    section(s, r, f"{label}  [Quelle: {src}]", 9)
    r += 1
    header(s, r, [""] + items)
    r += 1
    first = r
    for z, lab in enumerate(items):
        put(s, f"A{r}", lab, BOLD, border=True)
        for i in range(n):
            put(s, f"{get_column_letter(2 + i)}{r}", None if data is None else data[z][i], fmt="0.00", border=True)
        r += 1
    rng = f"B{first}:{get_column_letter(1 + n)}{r - 1}"
    name(nm, "Korrelation", rng)
    put(s, f"A{r}", "Symmetrie und Diagonale")
    put(s, f"B{r}", f'=IF(COUNT({nm})<{n * n},"OFFEN",IF(AND(SUMPRODUCT(ABS({nm}-TRANSPOSE({nm})))=0,'
                    f'SUMPRODUCT(({nm}=1)*(ROW({nm})-{first}=COLUMN({nm})-2))={n}),"OK","FEHLER"))', BOLD)
    s.formula_attributes = getattr(s, "formula_attributes", {})
    CHECKREFS.append((f"Korrelation {label}: Symmetrie/Diagonale", f"Korrelation!B{r}"))
    ARRAYS.append(f"B{r}")
    r += 2


ARRAYS = []
MK = ["Zins", "Aktien", "Immobilien", "Spread", "Konzentration", "Waehrung"]
matrix("Marktrisiko, Zinsanstieg massgeblich", MK, "corr_Markt_up", "Art. 164(3), A = B = 0", PM.KORR_MARKT_UP)
matrix("Marktrisiko, Zinsrueckgang massgeblich", MK, "corr_Markt_down", "Art. 164(3), A = 0,5, B = 0,25",
       PM.KORR_MARKT_DOWN)
matrix("Lebensversicherung", PM.LEBEN, "corr_Leben", "Art. 136(3)", PM.KORR_LEBEN)
matrix("Basis-SCR", ["Markt", "Gegenpartei", "Leben", "Kranken", "Nichtleben"], "corr_BSCR",
       "Richtlinie 2009/138/EG, Anhang IV", PM.KORR_BSCR)

# TRANSPOSE muss als Matrixformel gespeichert werden, sonst liefert Excel #WERT!
for ref in ARRAYS:
    s[ref] = ArrayFormula(ref, s[ref].value)

# --------------------------------------------------------------- Rechenblaetter
SC = [get_column_letter(3 + i) for i in range(N_SCEN)]   # C..G
AKT = get_column_letter(3 + N_SCEN)                      # H


def calc_sheet(sheet, text, blocks):
    """blocks: (Ueberschrift, [Zeile]).

    Zeile: (Beschriftung, Ergebnisname|None, Erlaeuterung[, Formel[, Schluessel[, Format]]]).
    In der Formel steht {i} fuer die Szenarionummer und {schluessel} fuer die Zelle einer
    anderen Zeile in derselben Szenariospalte.
    """
    s = ws[sheet]
    title(s, text, "Spalten C-G: je ein Szenario. Spalte H: aktives Szenario.")
    widths(s, 48, 10, 15, 15, 15, 15, 15, 17, 70)
    header(s, 4, ["Schritt", "Einheit"] + [None] * N_SCEN + ["Aktiv", "Erlaeuterung"])
    for i, col in enumerate(SC):
        put(s, f"{col}4", f"=INDEX(in_SzenarioNamen,{i + 1})", H, HFILL, border=True)
    # erst Zeilennummern vergeben, dann Formeln schreiben
    pos, r = {}, 5
    for label, rows in blocks:
        r += 1
        for row in rows:
            if len(row) > 4 and row[4]:
                assert row[4] not in pos, row[4]
                pos[row[4]] = r
            r += 1
        r += 1
    r = 5
    for label, rows in blocks:
        section(s, r, label, 9)
        r += 1
        for row in rows:
            text_, nm, expl = row[:3]
            formula = row[3] if len(row) > 3 else None
            fm = row[5] if len(row) > 5 else "#,##0;-#,##0;-"
            put(s, f"A{r}", text_, border=True)
            put(s, f"B{r}", "%" if "%" in fm else "TEUR", border=True)
            for i, col in enumerate(SC):
                f = None
                if formula:
                    f = formula.format(i=i + 1, **{k: f"{col}{v}" for k, v in pos.items()})
                put(s, f"{col}{r}", f, fmt=fm, border=True)
            put(s, f"{AKT}{r}", f'=IF(COUNT(C{r}:G{r})=0,"",INDEX(C{r}:G{r},idx_Szenario))', BOLD,
                fmt=fm, border=True)
            put(s, f"I{r}", expl, border=True)
            if nm:
                name(nm, sheet, f"C{r}:G{r}")
                name(f"{nm}_akt", sheet, f"H{r}")
            r += 1
        r += 1
    s.freeze_panes = "C5"
    return pos


def sub(label, nm, expl_schock):
    return (label, [("Basiswert (Basiseigenmittel bzw. Exposure vor Schock)", None, "Ausgangsgroesse des Untermoduls"),
                    ("Wert nach Schock", None, expl_schock),
                    ("Kapitalanforderung", nm, "Verlust an Basiseigenmitteln, mindestens 0")])


exec(open("modul_markt.py", encoding="utf-8").read())
exec(open("modul_leben.py", encoding="utf-8").read())
exec(open("modul_agg.py", encoding="utf-8").read())
exec(open("modul_om.py", encoding="utf-8").read())

# ------------------------------------------------- Szenarien, Dashboard, Checks
s = ws["Szenarien"]
title(s, "Szenariovergleich", "Ergebnisse aller Szenarien nebeneinander; Definition auf dem Blatt Input.")
widths(s, 40, 16, 16, 16, 16, 16)
header(s, 4, ["Kennzahl"] + [None] * N_SCEN)
for i in range(N_SCEN):
    put(s, f"{get_column_letter(2 + i)}4", f"=INDEX(in_SzenarioNamen,{i + 1})", H, HFILL)
for k, (lab, nm) in enumerate([("SCR Markt", "scr_markt"), ("SCR Leben", "scr_leben"),
                               ("SCR Gegenpartei", "scr_cpty"), ("Operationelles Risiko", "scr_op"),
                               ("BSCR", "bscr"), ("Verlustausgleich Rueckstellungen", "adj_tp"),
                               ("Verlustausgleich latente Steuern", "adj_dt"), ("SCR", "scr"),
                               ("Anrechnungsfaehige Eigenmittel", "om_anrechenbar"),
                               ("Solvenzquote", "quote")]):
    put(s, f"A{5 + k}", lab, border=True)
    for i in range(N_SCEN):
        ref = f"INDEX({nm},{i + 1})"
        put(s, f"{get_column_letter(2 + i)}{5 + k}", f'=IF(ISNUMBER({ref}),{ref},"-")',
            fmt="0.0%" if nm == "quote" else "#,##0", border=True)

s = ws["Dashboard"]
title(s, "Dashboard", "")
widths(s, 40, 18)
put(s, "A4", "Aktives Szenario", BOLD)
put(s, "B4", "=in_Szenario")
for k, (lab, nm, fm) in enumerate([("Solvenzquote", "quote_akt", "0.0%"), ("SCR", "scr_akt", "#,##0"),
                                   ("Anrechnungsfaehige Eigenmittel", "om_anrechenbar_akt", "#,##0")]):
    put(s, f"A{5 + k}", lab, BOLD, border=True)
    put(s, f"B{5 + k}", f'=IF(ISNUMBER({nm}),{nm},"-")', fmt=fm, border=True)

s = ws["Checks"]
title(s, "Automatische Pruefungen", "OK = bestanden, FEHLER = verletzt, WARNUNG = aufsichtliche Grenze unterschritten, OFFEN = noch keine Daten.")
widths(s, 62, 14)
put(s, "A3", "Gesamtstatus", BOLD)
header(s, 5, ["Pruefung", "Status"])
r = 6
checks = [(lab, f"={ref}") for lab, ref in CHECKREFS] + [
    ("Parameter bis Aggregation vollstaendig", "=IF(AND(" + ",".join(f'Parameter!{c}="OK"' for c in MARKT_STATUS)
     + ',COUNT(p_zins)=ROWS(p_zins)*COLUMNS(p_zins),COUNT(p_spread_a)+COUNT(p_spread_b)=ROWS(p_spread_a)*COLUMNS(p_spread_a)*2),"OK","OFFEN")'),
    ("Parameter Eigenmittel vollstaendig", '=IF(COUNTIF(Parameter!H:H,"OFFEN")=0,"OK","OFFEN")'),
    *CHECKS_MARKT,
    *CHECKS_LEBEN,
    *CHECKS_AGG,
    *CHECKS_OM,
    ("Szenarioauswahl gueltig", '=IF(ISNUMBER(idx_Szenario),"OK","FEHLER")'),
    ("Szenarionamen eindeutig", f'=IF(SUMPRODUCT(1/COUNTIF(in_SzenarioNamen,in_SzenarioNamen))={N_SCEN},"OK","FEHLER")'),
    ("Basisdaten nicht negativ", '=IF(COUNT(in_anlagen_1)+COUNT(in_bestand_1)=0,"OFFEN",'
                                 'IF(COUNTIF(in_anlagen_1,"<0")+COUNTIF(in_bestand_1,"<0")+COUNTIF(in_bestand_2,"<0")=0,"OK","FEHLER"))'),
    ("Kapitalanforderungen nicht negativ", '=IF(NOT(ISNUMBER(scr_akt)),"OFFEN",IF(COUNTIF(scr,"<0")=0,"OK","FEHLER"))'),
    ("Eigenmittel >= 0", '=IF(NOT(ISNUMBER(om_anrechenbar_akt)),"OFFEN",IF(COUNTIF(om_anrechenbar,"<0")=0,"OK","FEHLER"))'),
    ("Vergleich mit Referenzwerten", "OFFEN"),
]
for lab, formula in checks:
    put(s, f"A{r}", lab, border=True)
    put(s, f"B{r}", formula, border=True)
    r += 1
name("chk_Status", "Checks", f"B6:B{r - 1}")
put(s, "B3", '=IF(COUNTIF(chk_Status,"FEHLER")>0,"FEHLER",IF(COUNTIF(chk_Status,"OFFEN")>0,"OFFEN",IF(COUNTIF(chk_Status,"WARNUNG")>0,"WARNUNG","OK")))', BOLD)


def status_format(sheet, rng):
    for val, color in [("OK", "C6EFCE"), ("FEHLER", "FFC7CE"), ("OFFEN", "FFEB9C"), ("WARNUNG", "F4B183")]:
        ws[sheet].conditional_formatting.add(
            rng, CellIsRule(operator="equal", formula=[f'"{val}"'],
                            fill=PatternFill("solid", bgColor=color)))


status_format("Checks", f"B3:B{r - 1}")
status_format("Parameter", "H4:H200")
status_format("Korrelation", "B4:B80")

name_idx_cell = "D4"
put(ws["Dashboard"], "C4", "Spalte:")
put(ws["Dashboard"], name_idx_cell, "=MATCH(in_Szenario,in_SzenarioNamen,0)", fmt="0")
name("idx_Szenario", "Dashboard", name_idx_cell)
exec(open("modul_dash.py", encoding="utf-8").read())

# ---------------------------------------------------------------- Readme / OP
s = ws["Readme"]
title(s, "Solvency II Standardformel - Prototyp Leben", "Lern- und Pruefmodell. Ersetzt kein Produktivmodell.")
widths(s, 26, 100)
for k, (a, b) in enumerate([
    ("Version", "0.5 (bis Solvenzquote und Dashboard)"),
    ("Stand der Parameter", STAND), ("Einheit", "TEUR"),
    ("Makros", "keine"),
    ("Namenskonvention", "in_ Eingabe, p_ Parameter, corr_ Korrelation, scr_/agg_/om_ Ergebnis je Szenario, *_akt aktives Szenario"),
    ("Eingaben", "Nur Blatt Input. Parameter und Korrelation enthalten Konstanten aus der Verordnung mit Quelle."),
]):
    put(s, f"A{4 + k}", a, BOLD)
    put(s, f"B{4 + k}", b).alignment = Alignment(wrap_text=True, vertical="top")
put(s, "A11", "Farblegende", BOLD)
inp(s, "A12", "Eingabe", "@")
put(s, "B12", "gelb hinterlegt, blaue Schrift")
put(s, "A13", "Formel / Konstante", border=True)
put(s, "B13", "schwarz auf weiss")
for k, n in enumerate(SHEETS):
    put(s, f"A{15 + k}", n)
put(s, "A14", "Blaetter", BOLD)

s = ws["Offene_Punkte"]
title(s, "Offene Punkte, Annahmen, Platzhalter", "Wird je Modul fortgeschrieben.")
widths(s, 6, 22, 100, 14)
header(s, 4, ["Nr.", "Art", "Beschreibung", "Status"])
for k, (art, text) in enumerate([
    ("Referenzwerte", "Es liegen keine Referenzwerte vor. Test der Gesamtrechnung bleibt offen."),
    ("Quelle", "Symmetrische Anpassung Aktien und Zinskurve zum Stichtag (EIOPA) muss der Nutzer liefern."),
    *OFFEN_MARKT,
    *OFFEN_LEBEN,
    *OFFEN_AGG,
    *OFFEN_OM,
    ("Methodik", "Verlustausgleich vt. Rueckstellungen (LAC TP) ergaenzt; fuer Lebensversicherer wesentlich."),
    ("Umfang", "Kranken- und Nichtlebensmodul sind nicht modelliert."),
    ("Annahme", "Keine USP, keine Uebergangsmassnahmen, kein internes Modell."),
], 1):
    for col, v in zip("ABCD", (k, art, text, "offen")):
        put(s, f"{col}{4 + k}", v, border=True).alignment = Alignment(wrap_text=True, vertical="top")

exec(open("modul_nutzer.py", encoding="utf-8").read())

for s in wb.worksheets:
    s.sheet_view.showGridLines = False
    s.page_setup.orientation = "landscape"
    s.page_setup.fitToWidth = 1
    s.page_setup.fitToHeight = 0
    s.sheet_properties.pageSetUpPr.fitToPage = True

if TEST:
    exec(open("testdaten.py", encoding="utf-8").read())

nutzer_umlaute()
if EN:
    exec(open("modul_en.py", encoding="utf-8").read())
    mappe_en()
wb.save(OUT)
print(f"{OUT}: {len(wb.sheetnames)} Blaetter, {len(wb.defined_names)} Namen")
