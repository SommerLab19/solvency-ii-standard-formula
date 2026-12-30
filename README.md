# Solvency II Standard Formula, step by step in Excel

The workbook is available in **English** and **German**. [Deutsche Fassung dieser Seite](README.de.md)

A transparent Excel model of the Solvency II standard formula for a **life insurer**. It leads from single risks to the SCR and the solvency ratio. Every step is an ordinary Excel formula you can click on, with a short explanation and the article it comes from. No macros, no hidden sheets, no locked cells.

It is made for people who use the standard formula and want to see how it works: junior risk managers, actuaries in training, auditors, controllers and students.

> **For learning only.** All example data are invented. This is not a production model, not regulatory advice and not a basis for reporting. It has not been compared with a production system or QRT figures.

![Calculation path from single risks to the solvency ratio](docs/images/calculation-path.png)

## Get started

1. Download the workbook filled with invented data: [SolvencyII_SF_Model_Testdata.xlsx](model/SolvencyII_SF_Model_Testdata.xlsx).
2. Open the sheet **Calculation_Path** and read it from top to bottom. Each line shows the amount, what it measures, the formula, the article and a link to the calculation.
3. Pick another scenario at the top of the sheet **Input**, or change one yellow cell, such as a duration, and follow the effect.

| | English | German |
|---|---|---|
| With invented data (start here) | [SolvencyII_SF_Model_Testdata.xlsx](model/SolvencyII_SF_Model_Testdata.xlsx) | [SolvII_SF_Modell_Testdaten.xlsx](model/SolvII_SF_Modell_Testdaten.xlsx) |
| Empty inputs | [SolvencyII_SF_Model.xlsx](model/SolvencyII_SF_Model.xlsx) | [SolvII_SF_Modell.xlsx](model/SolvII_SF_Modell.xlsx) |

Both languages contain the same formulas and give the same figures.

| Sheet | German name | Content |
|---|---|---|
| Readme, Calculation_Path | Readme, Rechenweg | Introduction and the calculation path from risk to ratio |
| Input | Input | All inputs (yellow cells), scenarios and switches |
| Parameters, Correlation | Parameter, Korrelation | Shocks, factors, limits and correlation matrices, with articles |
| Rate_Extrapolation, Yield_Curves | Zins_Extrapolation, Zinskurven | Extrapolation beyond the first smoothing point; base and stressed yield curves |
| SCR_Market | SCR_Markt | Interest rate, equity, property, spread, concentration, currency |
| SCR_Life | SCR_Leben | Life underwriting risk, gross and net |
| SCR_Counterparty | SCR_Gegenpartei | Counterparty default risk, type 1 and type 2 |
| SCR_OpRisk | SCR_OpRisk | Operational risk |
| Aggregation | Aggregation | BSCR, loss absorption by technical provisions and deferred taxes, SCR |
| Own_Funds | Own_Funds | Own funds, tier limits, solvency ratio |
| Scenarios, Dashboard | Szenarien, Dashboard | Five scenarios side by side, key figures and charts |
| Checks, Open_Points | Checks, Offene_Punkte | Automatic checks; assumptions and gaps |

## Questions you can explore

- Why is the total far smaller than the sum of the risks?
- Which interest rate direction hurts, and why?
- How much of a loss do policyholders absorb through lower future bonuses?
- What happens to the ratio when equities fall, spreads widen or rates move?

![Dashboard with SCR breakdown and scenario comparison](docs/images/dashboard.png)

## Legal basis

Delegated Regulation (EU) 2015/35 in the version applying from **30 January 2027**, as amended by Delegated Regulation (EU) 2026/269. The correlations between the modules come from Directive 2009/138/EC, Annex IV. Results differ from the rules in force before that date.

## What is simplified or missing

- Not modelled: health and non-life modules, MCR, calculation of the risk margin, securitisations, credit derivatives, look-through for funds, undertaking-specific parameters, transitional measures.
- Net values (Art. 206) are inputs. The workbook does not simulate how future discretionary benefits react to a shock.
- Spread risk uses one duration per credit quality step instead of one per bond.
- Covered bonds use the factors of the original regulation, because the 2027 version refers to a table that is not printed there.
- The weights for the last liquid forward rate follow provisional EIOPA figures.

The sheet **Open_Points** has the full list. Read it before you interpret a result.

## How it was checked

- `verify_unabhaengig.py` recalculates the whole German workbook without using any of the model code: 625 comparisons across 25 figures, 5 scenarios and 5 data sets with edge cases, no deviations.
- Four further scripts check the single modules.
- The English workbook is generated from the same scripts. All its figures were compared with the German one in nine settings (five scenarios, switches, method, exposure types): 47,583 values, no differences.
- [Pruefbericht_DelVO.md](docs/Pruefbericht_DelVO.md) (German) compares the model with the text of the regulation article by article, including corrected errors and open points.

Limits: the formulas and the checks come from the same source, so a shared misreading of the regulation could go unnoticed. If you find one, please open an issue and name the article and the cell.

## Documentation

[How the model calculates (PDF)](docs/Documentation_SolvencyII_SF_Model.pdf) explains every module with formulas, links to the articles and a worked example. Also available [as a Word file](docs/Documentation_SolvencyII_SF_Model.docx) and [in German](docs/Dokumentation_SolvII_SF_Modell.pdf).

## Rebuild the workbook

The workbooks are generated by Python scripts, so every formula can also be read as text. You need Python 3 with `openpyxl` (and `python-docx` for the documentation: `make_doku_en.py` for English, `make_doku.py` for German). Recalculation and the verification scripts need Windows with Excel.

```powershell
cd model
# English
python build_model.py --testdaten --en
.\recalc_excel.ps1 -Path .\SolvencyII_SF_Model_Testdata.xlsx -Speichern
python finalize.py SolvencyII_SF_Model_Testdata.xlsx

# German
python build_model.py --testdaten
.\recalc_excel.ps1 -Path .\SolvII_SF_Modell_Testdaten.xlsx -Speichern
python finalize.py SolvII_SF_Modell_Testdaten.xlsx
python verify_unabhaengig.py
```

Leave out `--testdaten` for a workbook with empty inputs. The code comments are in German; all English texts are in `translation_en.py`.

Changes made directly in a workbook are lost when you rebuild it.

## Licence

[Apache License 2.0](LICENSE). Provided as is, without warranty. Not affiliated with EIOPA or any supervisory authority.
