# Dashboard-Tabellen und Diagramme; von build_model.py per exec eingebunden.
from openpyxl.chart import BarChart, Reference

s = ws["Dashboard"]
s["A2"] = "Kennzahlen und SCR-Aufteilung zum aktiven Szenario; darunter der Szenariovergleich."
put(s, "A9", "SCR-Aufteilung (aktives Szenario)", BOLD)
header(s, 10, ["Baustein", "TEUR"])
for k, (lab, f) in enumerate([("Markt", "scr_markt_akt"), ("Gegenpartei", "scr_cpty_akt"), ("Leben", "scr_leben_akt"),
                              ("Operationelles Risiko", "scr_op_akt"), ("Diversifikation", "agg_divers_akt"),
                              ("Immaterielle Werte", "agg_intang_akt"),
                              ("Verlustausgleich Rueckstellungen", "-adj_tp_akt"),
                              ("Verlustausgleich latente Steuern", "-adj_dt_akt")]):
    put(s, f"A{11 + k}", lab, border=True)
    put(s, f"B{11 + k}", f'=IF(ISNUMBER({f.lstrip("-")}),{f},0)', fmt="#,##0;-#,##0;-", border=True)
put(s, "A19", "SCR", BOLD, border=True)
put(s, "B19", "=SUM(B11:B18)", BOLD, fmt="#,##0", border=True)

put(s, "A22", "Szenariovergleich", BOLD)
header(s, 23, ["Szenario", "SCR", "Eigenmittel", "Solvenzquote"])
for i in range(N_SCEN):
    r_ = 24 + i
    put(s, f"A{r_}", f"=INDEX(in_SzenarioNamen,{i + 1})", border=True)
    put(s, f"B{r_}", f"=N(INDEX(scr,{i + 1}))", fmt="#,##0", border=True)
    put(s, f"C{r_}", f"=N(INDEX(om_anrechenbar,{i + 1}))", fmt="#,##0", border=True)
    put(s, f"D{r_}", f"=N(INDEX(quote,{i + 1}))", fmt="0.0%", border=True)
if True:
    cond = "COUNT(in_netto_sz)<ROWS(in_netto_sz)*COLUMNS(in_netto_sz)"
    put(s, "A30", f'=IF({cond},"Achtung: Netto-Werte je Szenario unvollständig (Basiswert verwendet).","")')
    put(s, "A31", f'=IF({cond},"Das SCR reagiert dann kaum auf die Szenarien.","")')
widths(s, 40, 18, 18, 16)


def chart(title_, data_ref, cat_ref, anchor, fmt):
    c = BarChart()
    c.type, c.title, c.roundedCorners = "bar", title_, False
    c.add_data(data_ref, titles_from_data=True)
    c.set_categories(cat_ref)
    c.legend = None
    c.title.overlay = False
    c.x_axis.delete = c.y_axis.delete = False
    c.x_axis.scaling.orientation = "maxMin"
    c.y_axis.number_format = fmt
    c.x_axis.tickLblPos = "low"
    c.width, c.height = 18, 7.5
    c.varyColors = False
    c.series[0].graphicalProperties.solidFill = "1F3864"
    c.series[0].invertIfNegative = False
    s.add_chart(c, anchor)


chart("SCR-Aufteilung, TEUR", Reference(s, min_col=2, min_row=10, max_row=18),
      Reference(s, min_col=1, min_row=11, max_row=18), "F4", "#,##0")
chart("Solvenzquote je Szenario", Reference(s, min_col=4, min_row=23, max_row=28),
      Reference(s, min_col=1, min_row=24, max_row=28), "F20", "0%")
