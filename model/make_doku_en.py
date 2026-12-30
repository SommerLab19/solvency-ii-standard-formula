"""Builds the English documentation, Documentation_SolvencyII_SF_Model.docx. Run: python make_doku_en.py

Layout and helper functions come from make_doku.py; when the German text changes, change it here as well.
"""
with open("make_doku.py", encoding="utf-8") as f:
    exec(f.read().split("# " + "-" * 78)[0])


def quelle(*nums, blatt):
    par = doc.add_paragraph()
    par.add_run("Sheet: ").bold = True
    par.add_run(blatt + "     ")
    par.add_run("Legal basis: ").bold = True
    art(par, *nums)


# ------------------------------------------------------------------------------
doc.core_properties.title = "Solvency II standard formula: how the Excel model calculates"
doc.core_properties.language = "en-GB"
lang = OxmlElement("w:lang")
lang.set(qn("w:val"), "en-GB")
st.element.get_or_add_rPr().append(lang)

doc.add_heading("Solvency II standard formula: how the Excel model calculates", 0)
p("Prototype for a life insurance undertaking. Model version 0.6, as of 22 December 2026. "
  "The model is a tool for learning and review and does not replace a production model.")
par = p("Legal basis from 30 January 2027: ")
link(par, "Delegated Regulation (EU) 2015/35, consolidated version (English)", BASE)
par.add_run(", as amended by ")
link(par, "Delegated Regulation (EU) 2026/269", VO_AEND)
par.add_run("; correlations of the Basic SCR from ")
link(par, "Directive 2009/138/EC, Annex IV", RL)
par.add_run(". The article links jump to the consolidated version. The file is large (about 48 MB according to EUR-Lex) "
            "and loads slowly.")
p("Open: the MCR and the calculation of the risk margin are not modelled. A comparison with reference values is "
  "still outstanding, because none are available.").runs[0].bold = True

h1("1  Structure and calculation flow")
formel("1. Input            data and scenarios",
       "2. Modules          Yield_Curves -> SCR_Market, SCR_Life, SCR_Counterparty",
       "3. Aggregation      BSCR and nBSCR, loss absorption by technical provisions",
       "4. SCR_OpRisk       needs the BSCR",
       "5. Aggregation      deferred taxes, SCR")
table(["Sheet", "Content"], [
    ["Input", "All user data (yellow, blue font), scenario selection and switches"],
    ["Parameters, Correlation", "Constants from the regulation, with the source in each row"],
    ["Calculation_Path", "Starting point: every figure with amount, meaning, formula, article and link to the calculation"],
    ["Rate_Extrapolation", "LLFR and UFR for maturities beyond the first smoothing point"],
    ["Yield_Curves", "Base curve and stressed curves by maturity and scenario"],
    ["SCR_*", "Modules; columns C–G one scenario each, H active scenario, I explanation, J article, K Excel formula"],
    ["Aggregation", "BSCR, loss-absorbing capacity, operational risk, SCR"],
    ["Scenarios, Dashboard", "Comparison of the scenarios and key figures with charts"],
    ["Checks, Open_Points", "Automatic checks; assumptions and gaps"],
], [4.2, 12.8])
p("A scenario is a combination of shifts applied to the base data: a parallel shift of the yield curve and percentage "
  "changes in equities, property, spread bonds and the best estimate. All five scenarios are calculated at the same "
  "time; the dropdown on Input only selects the column shown.")
p("Basic principle of every shock: the capital requirement is the loss of basic own funds caused by an instantaneous "
  "event, and at least zero.")

h1("2  Market risk")
h2("2.1  Interest rate")
quelle(46, 165, 166, 167, blatt="Rate_Extrapolation, Yield_Curves, SCR_Market")
formel("r_up(m)   = r(m) x (1 + s_up(m)) + b_up(m)",
       "r_down(m) = max( r(m) x (1 - s_down(m)) - b_down(m) ; Floor(m) )",
       "NAV(r)    = Sum_t [ CF_assets(t) - CF_liabilities(t) ] / (1 + r(t))^t",
       "SCR_up    = max(0 ; NAV(r) - NAV(r_up));   SCR_down accordingly")
p("Floor: −1.25% up to maturity 7, −0.893% from maturity 20, linear in between. The direction with the larger net "
  "value is binding (Art. 165(2)); without net values, the one with the larger gross value.")
p("Beyond the first smoothing point (FSP, 20 years for EUR) the stressed curve is extrapolated (sheet "
  "Rate_Extrapolation). The last liquid forward rate (LLFR) is derived from the stressed rates; the ultimate "
  "forward rate (UFR) rises or falls by 15 basis points:")
formel("f_h       = ln(1+UFR) + [LLFR - ln(1+UFR)] x (1 - exp(-a h)) / (a h);   a = 11%",
       "r(FSP+h)  = [ (1+r_FSP)^FSP x exp(h x f_h) ]^(1/(FSP+h)) - 1",
       "LLFR      = ln[ (1+r_20)^20 / (1+r_15)^15 ] / 5   (EUR, current weights)")
p("A stressed curve supplied on Input takes precedence. The floor applies to every downward curve.")
h2("2.2  Equity")
quelle(168, 169, 172, blatt="SCR_Market")
formel("Type 1          = MV x (39% + SA) + (strategic + long-term) x 22%",
       "Type 2          = (MV type 2 + other assets) x (49% + SA)",
       "Infrastructure  = MV x (30% + 77% x SA)",
       "SCR_equity      = sqrt( T1^2 + 2 x 0.75 x T1 x (T2 + Infra) + (T2 + Infra)^2 )")
p("SA is the symmetric adjustment at the valuation date (input, at most ±13%).")
h2("2.3  Property, spread, currency, concentration")
quelle(174, 176, 180, 182, 183, 185, 186, 187, 188, blatt="SCR_Market")
formel("Property       = MV x 25%",
       "Spread         = Sum_CQS MV x min(1 ; a + b x (duration - lower band limit))",
       "Currency       = foreign currency exposure x 25%",
       "Conc_i         = max(0 ; Exposure_i - CT x assets) x g",
       "Concentration  = sqrt( Sum_i Conc_i^2 )")
p("EEA government bonds in the issuer's own currency receive no spread or concentration shock. Simplified: one duration "
  "per credit quality step; foreign currencies combined; securitisations and credit derivatives are missing. Covered "
  "bonds (CQS 0–1) have their own factors in spread risk: 0.7% or 0.9% per year up to 5 years, then 3.5% or "
  "4.5% + 0.5% per year. They come from the original version of Art. 180(1), because the table is missing from the "
  "version of 30 January 2027. Concentration: covered bonds (CQS 0–1) have a threshold of 15%, single properties 10% "
  "with g = 12%.")
h2("2.4  Aggregation of market risk")
quelle(164, blatt="SCR_Market, Correlation")
formel("SCR_market = sqrt( v' x Corr x v )",
       "v = (interest rate, equity, property, spread, concentration, currency)")
p("Two matrices: if the upward interest rate shock is binding, the parameters A and B are zero; otherwise A = 0.5 "
  "(interest rate with equity and property) and B = 0.25 (interest rate with spread).")

h1("3  Life underwriting risk")
quelle(136, 137, 138, 139, 140, 141, 142, 143, blatt="SCR_Life")
p("Switch on Input: “External” calculates SCR = max(0; stressed BE − base BE) with values from the projection model. "
  "“Simplified” uses aggregate data:")
table(["Shock", "Rule", "Simplified formula", "Source"], [
    ["Mortality", "+15% mortality rates", "0.15·q·Σ CAR_k·(1−q)^(k−1)/(1+i_k)^(k−0.5)", (137, 91)],
    ["Longevity", "−20% mortality rates", "0.2·q·n·1.1^((n−1)/2)·BE", (138, 92)],
    ["Disability-morbidity", "+35% / +25%, −20% recovery",
     "0.35·CAR1·d1 + 0.25·1.1^((n−3)/2)·(n−1)·CAR2·d2 + 0.2·1.1^((n−1)/2)·t·n·BE", (139, 93)],
    ["Expenses", "+10%, inflation +1 point",
     "0.1·EI·n + EI·[((1+i+0.01)^n−1)/(i+0.01) − ((1+i)^n−1)/i]", (140, 94)],
    ["Revision", "+3% annuity benefits", "3%·BE of the annuities affected (approximation)", (141,)],
    ["Lapse up", "+50%", "0.5·max(rate; 67%)·n·S_up", (142, 95)],
    ["Lapse down", "−50%", "0.5·max(rate; 40%)·n·S_down", (142, 95)],
    ["Mass lapse", "40% (group pensions 70%)", "40% or 70% of the positive surrender strains", (142,)],
    ["Catastrophe", "+0.15 percentage points", "0.0015·Σ CAR", (143, 96)],
], [2.9, 3.2, 7.0, 3.9])
p("Lapse = the largest of the three net lapse values; the gross value is that of the same scenario (Art. 142(7)).")
formel("SCR_life = sqrt( v' x Corr_life x v )",
       "v = (mortality, longevity, disability-morbidity, expenses, revision,",
       "     lapse, catastrophe)")
par = p("Simplified calculations are only permitted if they are proportionate under ")
art(par, 88)
par.add_run(". The workbook does not check this.")

h1("4  Counterparty default risk")
quelle(189, 199, 200, 201, 202, blatt="SCR_Counterparty")
formel("V_inter = Sum_j,k  PD_k(1-PD_k) PD_j(1-PD_j) / (1.25(PD_k+PD_j) - PD_k PD_j)",
       "                   x TLGD_j x TLGD_k",
       "V_intra = Sum_j  1.5 PD_j(1-PD_j) / (2.5-PD_j) x Sum LGD_i^2",
       "sigma   = sqrt(V_inter + V_intra)",
       "Type 1  = 3 sigma   (sigma <= 7% of the sum of LGD)",
       "          5 sigma   (7% < sigma <= 20%)",
       "          sum of LGD (sigma > 20%)",
       "Type 2  = 90% receivables > 3 months + 100% loans in default + 15% other",
       "SCR     = sqrt( T1^2 + 1.5 x T1 x T2 + T2^2 )")
p("Unrated: banks step 7 (PD 0.5%), all other counterparties 4.2%.")
p("The loss amounts (LGD) are expected as inputs; how they are determined (Art. 192 ff.) is not modelled.")

h1("5  Operational risk")
quelle(204, blatt="SCR_OpRisk")
formel("Op_premiums   = 4% x (Earn - Earn_UL)",
       "              + max(0 ; 4% x (Earn - 1.2 pEarn - (Earn_UL - 1.2 pEarn_UL)))",
       "Op_provisions = 0.45% x max(0 ; TP - TP_UL)",
       "SCR_Op        = min(30% x BSCR ; max(Op_premiums ; Op_provisions)) + 25% x Expenses_UL")
p("UL = unit-linked business; Earn = earned gross premiums of the last 12 months, pEarn = of the 12 months before.")

h1("6  Aggregation, loss-absorbing capacity and SCR")
quelle(203, 205, 206, 207, blatt="Aggregation")
formel("BSCR   = sqrt( m' x Corr_BSCR x m ) + 80% x intangible assets",
       "m      = (market, counterparty, life, health = 0, non-life = 0)",
       "nBSCR  = same formula with the net values of the modules",
       "LAC_TP = max( min(BSCR - nBSCR ; FDB) ; 0 )",
       "Loss   = BSCR - LAC_TP + SCR_Op",
       "LAC_DT = max(0 ; min(tax rate x Loss ; DTL + demonstrated DTA))",
       "SCR    = Loss - LAC_DT")
h2("6.1  Profit participation: gross and net")
p("Gross means that future discretionary benefits (FDB) stay unchanged in the shock. Net means that they react under "
  "the rules for future management actions. The workbook does not simulate this interaction. Net values are inputs "
  "from the projection model (for market, life and counterparty). Without an input, net = gross, and there is no "
  "loss-absorbing effect.")
par = p("The basis is the provisions on future management actions (")
art(par, 23)
par.add_run(") and on the loss-absorbing capacity (")
art(par, 206)
par.add_run(").")
p("Net values can be entered for the base scenario and, in a separate table on Input, for scenarios 2 to 5. An empty "
  "cell takes the base value; the Checks sheet then shows “OPEN”. The demonstration that deferred tax assets are "
  "recoverable (Art. 207(2a–2c)) is not part of the workbook.")

h1("7  Own funds and solvency ratio")
quelle(69, 70, 72, 74, 76, 82, blatt="Own_Funds, Dashboard")
formel("Excess                 = assets SII - liabilities SII",
       "Reconciliation reserve = excess - dividends - share capital - surplus funds - net DTA",
       "Tier 1                 = share capital + surplus funds + reconciliation reserve",
       "                         - deductions",
       "Tier 1 restricted      = min(subordinated T1 ; 20/80 x max(0 ; Tier 1 unrestricted))",
       "Tier 2 eligible        = min(Tier 2 + excess restricted T1 ; 50% x SCR)",
       "Tier 3 eligible        = max(0 ; min(Tier 3 ; 15% x SCR ; 50% x SCR - Tier 2 eligible))",
       "Solvency ratio         = eligible own funds / SCR")
p("SII values = balance sheet under HGB (German GAAP) plus a revaluation column, both on Input. Tier 3 also contains net "
  "deferred tax assets. Counting excess restricted Tier 1 as Tier 2 is an assumption and has not been traced to the text "
  "of the regulation. If Tier 1 falls below half of the SCR, the Checks sheet shows “WARNING”.")
p("In the scenarios, own funds change through the effects on market values, present values of the interest rate cash flows "
  "and the best estimate. Deferred taxes and profit participation do not react; the risk margin stays constant.")
p("Important for the scenario comparison: the SCR only reacts properly to a scenario if the net values for that scenario "
  "have been entered from the projection model. Otherwise the loss-absorbing capacity largely offsets the change in the "
  "BSCR.").runs[0].bold = True

h1("8  Worked example")
p("From SolvencyII_SF_Model_Testdata.xlsx, scenario Base. All inputs are invented and only meant for following the "
  "calculation. Amounts in EUR thousand.").paragraph_format.keep_with_next = True
table(["Step", "Gross", "Net"], [
    ["SCR market", "20,400.48", "15,384.75"],
    ["SCR counterparty", "354.00", "200.00"],
    ["SCR life (simplified)", "9,650.77", "1,313.85"],
    ["BSCR", "24,842.90", "15,898.76"],
    ["Loss-absorbing capacity of technical provisions (FDB 24,500)", "8,944.14", ""],
    ["Operational risk", "381.00", ""],
    ["Loss-absorbing capacity of deferred taxes (limit DTL + DTA)", "3,000.00", ""],
    ["SCR = 24,842.90 − 8,944.14 + 381.00 − 3,000.00", "13,279.76", ""],
    ["Eligible own funds (Tier 1 11,900, Tier 2 1,900, Tier 3 500)", "14,300.00", ""],
    ["Solvency ratio = 14,300.00 / 13,279.76", "107.7%", ""],
], [9.5, 3.2, 4.3])

h1("9  Checks and limits")
table(["Check script", "Scope", "Result"], [
    ["verify_unabhaengig.py", "625 single comparisons, whole model, without project code", "passed"],
    ["verify_markt.py", "210 single comparisons, 15 edge cases", "passed"],
    ["verify_leben.py", "330 single comparisons, 30 edge cases", "passed"],
    ["verify_agg.py", "300 single comparisons, 20 edge cases", "passed"],
    ["verify_om.py", "210 single comparisons, 3 data sets", "passed"],
    ["English workbook", "47,583 values in nine settings compared with the German workbook", "no differences"],
    ["Reference values", "Comparison with a production model or QRT", "open"],
], [4.0, 9.0, 4.0])
p("The check scripts run on the German workbook. Formulas and check scripts have the same author. The scripts find "
  "calculation errors, but not a shared misreading of the regulation. A review against the text of the regulation with all "
  "deviations is in Pruefbericht_DelVO.md (German). The full list of assumptions is on the sheet Open_Points.")

foot = sec.footer.paragraphs[0]
foot.text = "SolvencyII_SF_Model – how the model calculates – page "
fld = OxmlElement("w:fldSimple")
fld.set(qn("w:instr"), "PAGE")
foot._p.append(fld)

doc.save("../docs/Documentation_SolvencyII_SF_Model.docx")
print("ok")
