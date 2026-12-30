# Solvency-II-Standardformel in Excel, Schritt für Schritt

Die Mappe gibt es auf **Deutsch** und auf **Englisch**. [English version of this page](README.md)

Ein nachvollziehbares Excel-Modell der Solvency-II-Standardformel für einen **Lebensversicherer**: vom einzelnen Risiko bis zu SCR und Solvenzquote. Jeder Schritt ist eine normale Excel-Formel zum Anklicken, mit kurzer Erläuterung und dem Artikel der Verordnung. Keine Makros, keine ausgeblendeten Blätter, keine gesperrten Zellen.

Gedacht für alle, die mit der Standardformel arbeiten und sie verstehen wollen: Berufseinsteiger im Risikomanagement, angehende Aktuare, Revision, Controlling und Studierende.

> **Nur zum Lernen.** Alle Beispieldaten sind erfunden. Das Modell ist kein Produktivmodell, keine aufsichtsrechtliche Beratung und keine Grundlage für Meldungen. Ein Vergleich mit einem Produktivsystem oder QRT-Werten fehlt.

![Rechenweg vom einzelnen Risiko zur Solvenzquote](docs/images/calculation-path-de.png)

## So geht es los

1. [SolvII_SF_Modell_Testdaten.xlsx](model/SolvII_SF_Modell_Testdaten.xlsx) herunterladen, die Mappe mit erfundenen Daten.
2. Das Blatt **Rechenweg** von oben nach unten lesen. Jede Zeile zeigt Betrag, Bedeutung, Formel, Artikel und den Sprung zur Berechnung.
3. Oben auf **Input** ein anderes Szenario wählen oder eine gelbe Zelle ändern, etwa eine Duration, und die Wirkung verfolgen.

[SolvII_SF_Modell.xlsx](model/SolvII_SF_Modell.xlsx) ist dieselbe Mappe mit leeren Eingaben.

Auf Englisch: [mit erfundenen Daten](model/SolvencyII_SF_Model_Testdata.xlsx), [mit leeren Eingaben](model/SolvencyII_SF_Model.xlsx). Formeln und Ergebnisse sind in beiden Sprachen gleich.

![Dashboard mit SCR-Aufteilung und Szenariovergleich](docs/images/dashboard-de.png)

## Rechtsstand

Delegierte Verordnung (EU) 2015/35 in der ab **30.01.2027** geltenden Fassung, geändert durch die Delegierte Verordnung (EU) 2026/269. Die Korrelationen zwischen den Modulen stammen aus der Richtlinie 2009/138/EG, Anhang IV. Nach den vorher geltenden Regeln ergeben sich andere Werte.

## Grenzen

Nicht modelliert sind unter anderem Kranken- und Nichtlebensmodul, MCR, Berechnung der Risikomarge, Verbriefungen und der Look-through für Fonds. Netto-Werte (Art. 206) sind Eingaben. Die vollständige Liste steht auf dem Blatt **Offene_Punkte**; bitte vor jeder Interpretation lesen.

## Prüfung

`verify_unabhaengig.py` rechnet das Gesamtmodell ohne Modellcode nach: 625 Vergleiche, keine Abweichung. Der [Prüfbericht](docs/Pruefbericht_DelVO.md) vergleicht das Modell Artikel für Artikel mit dem Verordnungstext. Formeln und Prüfungen haben dieselbe Herkunft, eine gemeinsame Fehlinterpretation bliebe also unentdeckt. Wer eine findet: bitte ein Issue mit Artikel und Zelle eröffnen.

Weitere Unterlagen: [Berechnungslogik (PDF)](docs/Dokumentation_SolvII_SF_Modell.pdf), auch [auf Englisch](docs/Documentation_SolvencyII_SF_Model.pdf). Zum Neuaufbau der Mappe siehe die [englische Fassung](README.md#rebuild-the-workbook).

## Lizenz

[Apache License 2.0](LICENSE). Ohne Gewähr. Keine Verbindung zu EIOPA oder einer Aufsichtsbehörde.
