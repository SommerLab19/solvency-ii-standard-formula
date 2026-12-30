# Prüfung gegen die Delegierte Verordnung (EU) 2015/35, Stand 30.01.2027

Geprüft am 22.12.2026 am konsolidierten Text (CELEX 02015R0035-20270130). Formeln, die dort als Bild stehen, wurden einzeln gelesen.
Zelladressen: Szenario Basis (Spalte C), Modell v0.6; bei Abweichung steht die alte Adresse (v0.5) in Klammern.
Beträge: Testdaten, TEUR, alle Eingaben erfunden. Alle Wirkungen sind mit den Testdaten vor Aufnahme der Beispiel-Pfandbriefe
gemessen. Mit ihnen sinkt der BSCR im Basisszenario von 24.884 auf 24.843; SCR und Quote bleiben gleich.

## Korrigiert

| Nr. | Artikel | Zelle | Abweichung in v0.5 | Auswirkung |
|---|---|---|---|---|
| 1 | 166(2a), 167(2a), 46 | `Zinskurven!J25:K104` (H25:I104), neu `Zins_Extrapolation` | Über dem First Smoothing Point (20 Jahre) lief die Schockformel für kurze Laufzeiten weiter. Vorgeschrieben ist eine Extrapolation mit UFR ±15 Basispunkten. | Zinsrisiko 15.773 → 9.869; SCR Markt 25.344 → 20.445 |
| 2 | 167(1) | `Zinskurven!K25:K104` (I25:I104) | Für eine selbst gelieferte gesenkte Kurve galt der Floor nicht. Er gilt „in any case“. | Nur bei sehr niedrigen Zinsen; vorher zu hohes Risiko |
| 3 | 168(3), 169(2)(c) | `SCR_Markt!C25`, `Input!B99` | „Sonstige“ Anlagen blieben ohne Schock. Nicht anders erfasste Anlagen sind Typ-2-Aktien. | Aktien Typ 2 1.530 → 1.887; SCR Markt +279 |
| 4 | 182(4) | `SCR_Markt!C66:C80` (C62:C76) | Gemischte Bonitätsstufen wurden abgeschnitten statt aufgerundet (3,82 → 3 statt 4). | Beispiel Exposure 5.000: 950 → 2.569 |
| 5 | 187(1), (2) | `SCR_Markt!C66:C80` (C62:C76), neu `Input!E117:E131` | Pfandbriefe (Schwelle 15 %) und einzelne Immobilien (Schwelle 10 %, g = 12 %) liefen mit Standardwerten. | Beispiel Exposure 6.000: Pfandbrief 365 → 0; Immobilie 3.299 → 0 |
| 6 | 199(6), (7), (9) | `SCR_Gegenpartei!C12:C13`, `Parameter!B191` | Adressen ohne Rating fielen aus der Rechnung (nur ein Check meldete es). Jetzt: Stufe 7 = Bank ohne Rating 0,5 %, leer = 4,2 %. | Beispiel LGD 800 ohne Rating: SCR Gegenpartei 286 → 664 |
| 7 | 176(1), 191 | `Input!A90`, neu `Input!B100` | „Darlehen / Hypotheken“ lagen zusammen im Spreadrisiko. Privathypotheken nach Art. 191 gehören zu Gegenpartei Typ 2. | Testdaten ohne Hypotheken: keine |
| 8 | 176(3) | `SCR_Markt!C46` | Bei Duration genau 20 griff das Band „über 20“. Bei CQS 4 springt dort der Faktor. | 46,6 % → 46,5 % |
| 9 | Konsistenz, kein Artikel | `Own_Funds!C7` (Szenarien in D–G) | Bei Zins- **und** BE-Hebel rechneten die Eigenmittel die Zinswirkung ohne BE-Hebel, das SCR aber mit. | Szenario 5: Eigenmittel 4.108 → 3.320, Quote 26,2 % → 21,2 % |
| 10 | 180(1) | neu `Input!B112:C113`, `SCR_Markt!C54:C57` | Pfandbriefe mit CQS 0 oder 1 liefen mit den Faktoren für Unternehmensanleihen. Jetzt gelten die niedrigeren Faktoren der Ursprungsfassung (siehe unten zur Quelle). | Beispiel 10.000, CQS 0, Duration 5: 450 → 350 |

### Gesamtwirkung (Basis)

| | v0.5 | v0.6 |
|---|---|---|
| BSCR brutto | 29.227 | 24.884 |
| SCR mit den Netto-Testwerten | 13.280 | 13.280 |
| Solvenzquote mit den Netto-Testwerten | 107,7 % | 107,7 % |
| SCR ohne Netto-Eingaben (netto = brutto) | 26.608 | 22.265 |
| Solvenzquote ohne Netto-Eingaben | 53,7 % | 64,2 % |

Mit Netto-Eingaben bleibt das SCR gleich: Sie sind feste Zahlen, und der Verlustausgleich ist die Differenz dazu.
**Netto-Werte aus einem echten Projektionsmodell müssen deshalb auf denselben, neuen Schocks beruhen.**
Beide Spalten nutzen die neue Test-Zinskurve (über 20 Jahre nach Art. 46 fortgesetzt), daher BSCR 29.227 statt 29.233 im alten Bericht.

## Nicht geändert: Entscheidung oder Daten nötig

| Artikel | Punkt | Wirkung |
|---|---|---|
| 180(1) | Quelle der Pfandbrieffaktoren: Die Fassung 2027 verweist auf eine Tabelle, die weder dort noch in der Änderungsverordnung 2026/269 abgedruckt ist. Das Modell nutzt die Ursprungsfassung. | Bei einer Berichtigung im Amtsblatt `Parameter!B156:F157` und `B169:F170` anpassen |
| 46(1c) | LLFR-Gewichte: EIOPA führt für EUR 100 % auf 15–20 Jahre, ausdrücklich vorläufig. | Nach Festlegung `Input` anpassen |
| 169(4) | Infrastruktur-Unternehmensaktien (36 % + 92 % × SA) fehlen. | Bei Bestand als Typ 1 oder 2 zu hoch |
| 178 | Verbriefungen fehlen; ein Check meldet eingegebene Werte. | SCR zu niedrig, falls vorhanden |
| 180(3), (4), (8) | Staaten außerhalb der Ausnahme sowie Versicherer und Banken ohne Rating haben eigene Spreadfaktoren. | Je nach Bestand zu hoch oder zu niedrig |
| 84 | Kein Look-through für Fonds. | Fonds vor der Eingabe zerlegen |
| 165(1), 188 | Eine Zinskurve für alle Währungen; Währungsrisiko nur auf der Aktivseite. | Bei Fremdwährungspassiva ungenau |
| 176 | Eine Duration je Bonitätsstufe statt je Anleihe. | Näherung, an Bandgrenzen spürbar |
| 141 | Revision: 3 % des Best Estimate statt der Leistungen. | Gering |
| 82 | Überhang an beschränktem Tier 1 zählt als Tier 2; am Verordnungstext nicht belegt. | Nur bei Nachrang über 20 % des Tier 1 |
| 37 ff., 248 ff. | Risikomarge ist Eingabe, MCR fehlt. | Außerhalb des Umfangs |

## Ohne Befund

- Zinsschocktabellen Art. 166/167: 50 von 50 Laufzeiten, maschinell gegen den Text verglichen.
- Korrelationen Art. 136, 164, 168 und Richtlinie Anhang IV (Letztere aus Fachwissen, nicht am Richtlinientext).
- Parameter und Formeln Art. 91–96, 137–143, 169, 172, 174, 176, 185, 186, 188.
- Gegenpartei Art. 189, 199(2), 200–202; Art. 203; OpRisk Art. 204; Verlustausgleich Art. 206, 207.
- Auswahlregeln brutto/netto Art. 142(7) und 165(2); Anrechnungsgrenzen Art. 82(1), (3).

## Nachrechnung

`verify_unabhaengig.py` importiert keinen Projektcode und rechnet vom Einzelrisiko bis zur Quote.
625 Vergleiche (25 Kennzahlen, 5 Szenarien, 5 Datensätze mit Grenzfällen), größte Abweichung unter 10⁻⁹ TEUR.
Die alten Skripte enthielten die Fehler 1, 3, 4 und 9 selbst. Sie sind nachgezogen und bestehen.

Grenze: Ein Abgleich mit Referenzwerten (Produktivmodell oder QRT) fehlt weiterhin.

## Quellen

- [Delegierte Verordnung (EU) 2015/35, Fassung 30.01.2027](http://publications.europa.eu/resource/cellar/f437fc5b-7aa8-11f1-bf5e-01aa75ed71a1.0006.02/DOC_1)
- [Delegierte Verordnung (EU) 2015/35, Ursprungsfassung](http://publications.europa.eu/resource/celex/32015R0035), Tabelle zu Art. 180(1)
- [EIOPA Q&A 3564](https://www.eiopa.europa.eu/qa-regulation/questions-and-answers-database/3564_en) und [3642](https://www.eiopa.europa.eu/qa-regulation/questions-and-answers-database/3642_en) zur Extrapolation
- [EIOPA-BoS-26-198, RFR Technical Documentation](https://www.eiopa.europa.eu/document/download/7da8a1f3-e395-4789-bdc1-76984f8510b2_en?filename=EIOPA-BoS-26-198%20-%20RFR%20Technical%20Documentation%20SII%20Review.pdf), Abschnitt 8 und Tabelle 2
