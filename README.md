# Gemini PDF Invoice Analyzer

Zweistufiges Python-Werkzeug zur Auswertung deutscher Rechnungen (sowohl digitale PDFs als auch gescannte / bildbasierte PDFs). 

Stufe 1 extrahiert lokal Text per `pypdf` und OCR (`pypdfium2` + `RapidOCR`) inklusive Regex-Schnellsuche, 

Stufe 2 analysiert dieselbe PDF-Datei über die Gemini API nach einem strukturierten Unternehmens-Rechnungsschema und exportiert die Ergebnisse übersichtlich nach Excel (`.xlsx`).

## Funktionsumfang

* **Stufe 1 – Lokale Extraktion & Mustererkennung:** Liest eingebetteten PDF-Text aus oder rendert Bild-/Scan-Seiten und erkennt Text per `RapidOCR` sowie typische Rechnungsmerkmale (Rechnungsnummer, Kundennummer, USt-IdNr., Steuernummer, IBAN, BIC, Daten, Steuersätze, Beträge, Kontakte).
* **Stufe 2 – KI-Auswertung nach Unternehmensschema:** Wertet das PDF über die Gemini API aus (automatische Auswahl passender `flash`-/ `lite`-Modelle mit Retry bei `503` und anschließendem Löschen des Uploads) und strukturiert Stammdaten, Lieferant, Empfänger, Netto/Steuern/Brutto, Zahlungsdaten, Positionen und Prüfhinweise.
* **Excel-Export (`.xlsx`):** Schreibt die Ergebnisse in eine Arbeitsmappe mit getrennten Tabellenblättern (`Uebersicht_Fazit`, `Lokal_Analyse`, `KI_Schema`, `KI_Positionen`) und gibt am Ende im Terminal ein Fazit aus.
* **Interaktive Dateinamen-Eingabe:** Unterstützt CLI-Argumente, `DEFAULT_PDF_NAME` sowie die direkte Eingabe des Dateinamens (mit oder ohne `.pdf`) im Terminal.

## Projektstruktur

* `app.py` – Hauptskript für die zweistufige Rechnungsanalyse und den Excel-Export
* `.gitignore` – Schließt u. a. `.env`, `.venv/`, Test-PDFs sowie generierte `.txt`- und `.xlsx`-Dateien aus
* `.env` – Lokale Umgebungsvariablen (nicht versionieren)

PDF zum Auswerten :
* <img width="1696" height="2458" alt="Gemini_Generated_Image_10a3wk10a3wk10a3" src="https://github.com/user-attachments/assets/4cc5e6c2-3b7c-412c-aa8a-6f3f2cbafe00" />

Stufe 1: loakler Python Code Auswertung:
<img width="3406" height="1216" alt="Gemini_Generated_Image_v7ay1gv7ay1gv7ay" src="https://github.com/user-attachments/assets/e2456c75-7bed-4b88-8cde-1869c4e51393" />


Stufe 2: KI (Gemini) Auswertung über eine API Anbindung im Code:
<img width="2528" height="1621" alt="Gemini_Generated_Image_79mlce79mlce79ml" src="https://github.com/user-attachments/assets/513c07a0-0d03-486e-8707-de51eb73bfa4" />
<img width="4180" height="992" alt="Gemini_Generated_Image_v7ay1gv7ay1gv7ay (1)" src="https://github.com/user-attachments/assets/26b2e23e-c341-469a-919a-55cd8edd8c5d" />






