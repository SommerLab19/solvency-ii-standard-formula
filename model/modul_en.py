"""English version of the workbook; included by build_model.py --en after the German workbook is complete.

Translates texts, sheet names, defined names, dropdowns, links and charts. The formulas themselves stay the same.
Stops if a text or name part has no translation, so nothing German can slip through.
"""
from translation_en import SHEETS_EN, TEXTS_EN

# String constants inside formulas (also used by dropdowns and conditional formats)
STRINGS_EN = {
    "Aktives Szenario: ": "Active scenario: ",
    ". Beträge in TEUR. Von oben nach unten lesen; die Links führen zum Artikel und zur Berechnung.":
        ". Amounts in EUR thousand. Read from top to bottom; the links lead to the article and to the calculation.",
    "OK": "OK", "OFFEN": "OPEN", "FEHLER": "ERROR", "WARNUNG": "WARNING", "": "", "-": "-", "<0": "<0",
    "Immobilie": "Property", "Pfandbrief": "Covered bond", "Extern": "External", "Ja": "Yes",
    "Achtung: Netto-Werte je Szenario unvollständig (Basiswert verwendet).":
        "Note: net values by scenario are incomplete (base value used).",
    "Das SCR reagiert dann kaum auf die Szenarien.": "The SCR then hardly reacts to the scenarios.",
}
EXTRA_EN = {
    "Extern,Vereinfacht": "External,Simplified", "Ja,Nein": "Yes,No",
    "Standard,Pfandbrief,Immobilie": "Standard,Covered bond,Property",
    "Bitte einen Wert aus der Liste wählen.": "Please choose a value from the list.", "Ungültig": "Invalid",
    "SCR-Aufteilung, TEUR": "SCR breakdown, EUR thousand", "Solvenzquote je Szenario": "Solvency ratio by scenario",
    "Basis- und gestresste Kurven, Szenario 1": "Base and stressed curves, scenario 1",
    "Laufzeit (Jahre)": "Maturity (years)", "Spot-Zins": "Spot rate",
}
# Parts of defined names; parts not listed here must be in NAME_KEEP
NAME_PART = {
    "akt": "act", "Szenario": "Scenario", "SzenarioNamen": "ScenarioNames", "MethodeLeben": "LifeMethod",
    "SchalterLACDT": "SwitchLACDT", "SchalterLACTP": "SwitchLACTP", "Stichtag": "ValuationDate", "Waehrung": "Currency",
    "Steuersatz": "TaxRate", "werthaltig": "recoverable", "Aktiva": "Assets", "Passiva": "Liabilities", "Laufzeit": "Maturity",
    "anlagen": "assets", "bestand": "portfolio", "bilanz": "balance", "extern": "external", "fw": "fc", "darl": "loans",
    "flv": "ul", "hypo": "mortgage", "immo": "property", "sonst": "other", "staat": "govt", "typ1": "type1", "typ2": "type2",
    "verbr": "securit", "hebel": "shift", "Aktien": "Equity", "Immo": "Property", "Zins": "Rates", "konz": "conc",
    "netto": "net", "markt": "market", "sz": "scen", "nsz": "nscen", "om": "of", "KostenFLV": "ExpensesUL",
    "Praemie": "Premium", "PraemieFLV": "PremiumUL", "PraemieFLVVj": "PremiumULPrior", "PraemieVj": "PremiumPrior",
    "TPFLV": "TPUL", "gruppe": "group", "vnetto": "vnet", "alt": "overdue", "leben": "life", "verlust": "loss",
    "summe": "sum", "Leben": "Life", "Markt": "Market", "aktiva": "assets", "anrechenbar": "eligible",
    "ausgleich": "reconciliation", "passiva": "liabilities", "ueberschuss": "excess", "folge": "later", "j1": "y1",
    "reakt": "recovery", "niveau": "level", "lz1": "mat1", "lz2": "mat2", "lz3": "mat3", "w1": "v1", "w2": "v2", "w3": "v3",
    "Zeile": "row", "pfand": "covered", "ohne": "unrated", "praem": "prem", "wachstum": "growth", "schock": "shock",
    "zins": "rate", "lz": "mat", "zinsfloor": "ratefloor", "quote": "ratio", "vor": "pre", "steuer": "tax",
    "aktien": "equity", "aktien1": "equity1", "aktien2": "equity2", "kontrolle": "check", "aktiv": "active",
}
NAME_KEEP = set("""adj dt tp TP agg cpty n divers fdb intang op bscr chk Status corr BSCR down up idx in BE basis dis long rev CAR
CAR1 CAR2 cat CF DTA DTL EI FSP S Spot ext UFR alpha 1 2 3 4 5 6 7 8 Label cpty1 cpty2 default d1 d2 dur exp mort cash corp infra
lte strat Spread infl lapse llfr start mv nm q spread symadj t nbscr dta t1 a t1r t1u t2 t3 p b def high low s v inter intra eq
corr sa max floor fx ct g mass cap pd simpl min band t23 ufr r base scr z ze rfsp""".split())


def name_en(n):
    teile = n.split("_")
    fehlt = [t for t in teile if t not in NAME_PART and t not in NAME_KEEP]
    assert not fehlt, f"defined name {n}: no translation for {fehlt}"
    return "_".join(NAME_PART.get(t, t) for t in teile)


NAMES_EN = {n: name_en(n) for n in wb.defined_names}
assert len(set(NAMES_EN.values())) == len(NAMES_EN), "translated names are not unique"


def formel_en(f):
    """Translate sheet names, defined names and string constants in a formula or reference."""
    teile = re.split(r'("(?:[^"]|"")*")', f)
    for i, t in enumerate(teile):
        if t.startswith('"') and len(t) > 1:
            teile[i] = '"' + STRINGS_EN[t[1:-1]] + '"'
            continue
        t = re.sub(r"'?\b(\w+)'?!", lambda m: quote_sheetname(SHEETS_EN.get(m[1], m[1])) + "!", t)
        teile[i] = re.sub(r"\b[A-Za-z]\w*\b(?![(!])", lambda m: NAMES_EN.get(m[0], m[0]), t)
    return "".join(teile)


def text_en(t):
    if t.startswith("= "):
        return "= " + text_en(t[2:])
    if t in NAMES_EN:
        return NAMES_EN[t]
    if t in TEXTS_EN:
        return TEXTS_EN[t]
    if t in UNCHANGED_EN or re.fullmatch(r"(Art\. [\d(),a-z .\-/]+(, Art\. [\d(),a-z]+)?|CQS \d(: V_\w+)?|(Up|Down) \d|\d|Bank [A-Z])", t):
        return t
    raise SystemExit(f"No English text for: {t!r}")


UNCHANGED_EN = {
    "", *SHEETS, "s_up", "s_down", "b_up", "b_down", "FDB", "SA", "FSP / LLFR / UFR", "CQS", "LGD", "Version", "EUR", "Exposure", "Status", "PD", "%", "BSCR", "SCR",
    "Tier 2", "Tier 3", "Standard", "max( min( BSCR - nBSCR ; FDB ) ; 0 )", "MAX(MIN(BSCR - nBSCR; FDB); 0)",
    "BSCR - LAC TP + OpRisk - LAC DT", "BSCR - LAC TP + OpRisk, Art. 207(1)", "Tier 1 + Tier 2 + Tier 3",
    "ln(1 + UFR), Art. 46(1b)", "Stressed Spot up (> FSP, optional)", "Stressed Spot down (> FSP, optional)",
}


def titel_en(t):
    for absatz in t.tx.rich.p if t and t.tx and t.tx.rich else []:
        for lauf in absatz.r or []:
            lauf.t = EXTRA_EN[lauf.t]


def mappe_en():
    for blatt in wb.worksheets:
        for reihe in blatt.iter_rows():
            for c in reihe:
                v = c.value
                if isinstance(v, ArrayFormula):
                    v.text = formel_en(v.text)
                elif isinstance(v, str) and c.data_type == "f":
                    c.value = formel_en(v)
                elif isinstance(v, str):
                    typ, c.value = c.data_type, text_en(v)
                    c.data_type = typ
                if "yyyy" in c.number_format.lower():
                    c.number_format = "yyyy-mm-dd"
                if c.hyperlink:
                    for feld in ("target", "location"):
                        ziel = getattr(c.hyperlink, feld)
                        if ziel and "!" in ziel:
                            setattr(c.hyperlink, feld, ("#" if ziel.startswith("#") else "") + formel_en(ziel.lstrip("#")))
        for dv in blatt.data_validations.dataValidation:
            roh = dv.formula1.strip('"')
            dv.formula1 = f'"{EXTRA_EN[roh]}"' if roh in EXTRA_EN else formel_en(dv.formula1)
            dv.error, dv.errorTitle = EXTRA_EN.get(dv.error, dv.error), EXTRA_EN.get(dv.errorTitle, dv.errorTitle)
        for bereich in blatt.conditional_formatting:
            for regel in bereich.rules:
                regel.formula = [formel_en(f) for f in regel.formula]
        for c in blatt._charts:
            for t in (c.title, c.x_axis.title, c.y_axis.title):
                titel_en(t)
            for reihe in c.series:
                for q in (reihe.tx and reihe.tx.strRef, reihe.cat and reihe.cat.numRef, reihe.cat and reihe.cat.strRef,
                          reihe.val and reihe.val.numRef):
                    if q:
                        q.f = formel_en(q.f)
    alt = dict(wb.defined_names)
    wb.defined_names.clear()
    for n, d in alt.items():
        wb.defined_names[NAMES_EN[n]] = DefinedName(NAMES_EN[n], attr_text=formel_en(d.attr_text))
    # English labels are wrapped differently: room for two-line headers and longer sheet names
    for n in ["Zins_Extrapolation", "SCR_Markt", "SCR_Leben", "SCR_Gegenpartei", "SCR_OpRisk", "Aggregation", "Own_Funds", "Szenarien"]:
        ws[n].row_dimensions[4].height = 28
    ws["Zinskurven"].row_dimensions[4].height = 56
    ws["Rechenweg"].column_dimensions["F"].width = 24
    for blatt in wb.worksheets:
        blatt.title = SHEETS_EN.get(blatt.title, blatt.title)
