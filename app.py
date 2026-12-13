import io
import re
import sys
import time
from pathlib import Path
from dotenv import load_dotenv
from google import genai
from google.genai.errors import APIError, ServerError
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from pypdf import PdfReader
import pypdfium2 as pdfium
from rapidocr_onnxruntime import RapidOCR

load_dotenv()

# Standard-Dateiname ohne .pdf (wird genutzt, wenn bei der Abfrage direkt Enter gedrückt wird)
DEFAULT_PDF_NAME = "rechnung"


def _pil_to_png_bytes(pil_img) -> bytes:
    buf = io.BytesIO()
    pil_img.save(buf, format="PNG")
    return buf.getvalue()


def extract_local_text(pdf_path: Path, ocr: RapidOCR) -> tuple[str, list[int]]:
    """Extrahiert Text pro Seite lokal: direkt aus PDF oder per OCR bei Bild-/Scan-Seiten."""
    reader = PdfReader(str(pdf_path))
    pdfium_doc = pdfium.PdfDocument(str(pdf_path))

    page_blocks: list[str] = []
    ocr_pages: list[int] = []

    for idx, page in enumerate(reader.pages, start=1):
        embedded = (page.extract_text() or "").strip()

        if len(embedded) < 30:
            ocr_pages.append(idx)
            pdfium_page = pdfium_doc[idx - 1]
            bitmap = pdfium_page.render(scale=2.5)
            pil_img = bitmap.to_pil()
            img_bytes = _pil_to_png_bytes(pil_img)

            ocr_result, _ = ocr(img_bytes)
            lines: list[str] = []
            if ocr_result:
                for item in ocr_result:
                    if len(item) >= 2 and item[1]:
                        lines.append(str(item[1]).strip())
            page_text = "\n".join(lines).strip()
            source_label = "OCR (Bild/Scan)"
        else:
            page_text = embedded
            source_label = "Direkter PDF-Text"

        page_blocks.append(f"=== Seite {idx} [{source_label}] ===\n{page_text}")

    return "\n\n".join(page_blocks), ocr_pages


def extract_invoice_schema_local(raw_text: str) -> dict:
    """Regelbasierte Vorextraktion wichtiger Unternehmensfelder aus Rechnungen."""
    invoice_numbers = sorted(
        set(
            m.strip()
            for m in re.findall(
                r"(?:Rechnungs(?:nummer|nr\.?)|Beleg(?:nummer|nr\.?)|Invoice\s*(?:No\.?|Number|#)?)\s*[:#-]?\s*([A-Z0-9/_-]{3,})",
                raw_text,
                flags=re.IGNORECASE,
            )
        )
    )
    customer_numbers = sorted(
        set(
            m.strip()
            for m in re.findall(
                r"(?:Kunden(?:nummer|nr\.?)|Debitor(?:en)?-?(?:nr\.?|nummer)?)\s*[:#-]?\s*([A-Z0-9/_-]{3,})",
                raw_text,
                flags=re.IGNORECASE,
            )
        )
    )
    ust_ids = sorted(set(re.findall(r"\bDE\d{9}\b", raw_text)))
    tax_numbers = sorted(
        set(
            m.strip()
            for m in re.findall(
                r"(?:Steuernummer|St\.-?Nr\.?|Steuer-?Nr\.?)\s*[:#-]?\s*([0-9/\s-]{8,20})",
                raw_text,
                flags=re.IGNORECASE,
            )
        )
    )
    ibans = sorted(set(re.findall(r"\b[A-Z]{2}\d{2}[A-Z0-9]{11,30}\b", raw_text.replace(" ", ""))))
    bics = sorted(set(re.findall(r"\b[A-Z]{4}[A-Z]{2}[A-Z0-9]{2}(?:[A-Z0-9]{3})?\b", raw_text)))
    dates = sorted(set(re.findall(r"\b\d{1,2}\.\d{1,2}\.\d{2,4}\b", raw_text)))
    vat_rates = sorted(set(re.findall(r"\b(?:19|7)\s?%\b", raw_text)))
    amounts = sorted(
        set(
            m.strip()
            for m in re.findall(r"\b\d{1,3}(?:[.\s]\d{3})*,\d{2}\s?(?:€|EUR)?\b", raw_text)
        )
    )
    emails = sorted(set(re.findall(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", raw_text)))
    phones = sorted(
        set(
            m.strip()
            for m in re.findall(
                r"(?:\+?\d{1,3}[\s/-]?)?(?:\(?\d{2,5}\)?[\s/-]?)?\d{3,}[\s/-]?\d{2,}",
                raw_text,
            )
            if len(re.sub(r"\D", "", m)) >= 7
        )
    )

    return {
        "invoice_numbers": invoice_numbers[:10],
        "customer_numbers": customer_numbers[:10],
        "ust_ids": ust_ids[:5],
        "tax_numbers": tax_numbers[:5],
        "ibans": ibans[:5],
        "bics": bics[:5],
        "dates": dates[:20],
        "vat_rates": vat_rates,
        "amounts": amounts[:25],
        "emails": emails[:10],
        "phones": phones[:10],
    }


def pick_gemini_models(client: genai.Client) -> tuple[str, list[str]]:
    available: list[str] = []
    for m in client.models.list():
        name = m.name.removeprefix("models/")
        available.append(name)

    if not available:
        raise RuntimeError("Keine Gemini-Modelle verfügbar.")

    candidates = [
        *[n for n in available if "lite" in n.lower() and "flash" in n.lower()],
        *[n for n in available if "flash-lite" in n.lower()],
        *[n for n in available if "flash" in n.lower()],
        *available,
    ]
    ordered = list(dict.fromkeys(candidates))
    return ordered[0], ordered


def analyze_invoice_with_gemini(pdf_path: Path) -> tuple[str, str, float]:
    start = time.perf_counter()
    client = genai.Client()
    _, models_to_try = pick_gemini_models(client)

    uploaded_pdf = client.files.upload(file=pdf_path)
    prompt = (
        "Du bist ein Buchhaltungs- und Rechnungsprüfungs-Assistent für ein deutsches Unternehmen.\n"
        "Analysiere diese Rechnung und liefere eine saubere, strukturierte Auswertung genau nach diesem Schema:\n\n"
        "1. RECHNUNGSSTAMMDATEN\n"
        "- Dokumentart: ...\n"
        "- Rechnungsnummer: ...\n"
        "- Rechnungsdatum: ...\n"
        "- Leistungs-/Lieferdatum bzw. -zeitraum: ...\n"
        "- Zahlungsziel / Fälligkeit / Skonto: ...\n"
        "- Kundennummer / Bestellnummer / Referenz: ...\n\n"
        "2. RECHNUNGSSTELLER (LIEFERANT)\n"
        "- Firma / Name: ...\n"
        "- Anschrift: ...\n"
        "- USt-IdNr.: ...\n"
        "- Steuernummer: ...\n"
        "- Kontakt (E-Mail / Telefon / Web): ...\n\n"
        "3. RECHNUNGSEMPFÄNGER\n"
        "- Firma / Name & Anschrift: ...\n\n"
        "4. BETRÄGE & STEUERN\n"
        "- Währung: ...\n"
        "- Nettobetrag: ...\n"
        "- Steuersätze & Steuerbetrag (z. B. 19 %, 7 %, steuerfrei, Reverse Charge): ...\n"
        "- Bruttobetrag / Endbetrag: ...\n\n"
        "5. ZAHLUNGSDATEN\n"
        "- IBAN: ...\n"
        "- BIC / Kontoinhaber: ...\n"
        "- Verwendungszweck / Zahlungshinweis: ...\n\n"
        "6. RECHNUNGSPOSITIONEN\n"
        "Gib Positionen möglichst als Pipe-Zeilen aus (damit sie tabellarisch lesbar sind):\n"
        "POS | BEZEICHNUNG | MENGE_EINHEIT | EINZELPREIS | GESAMTPREIS | STEUERSATZ\n\n"
        "7. PRÜFHINWEISE FÜR BUCHHALTUNG\n"
        "- Auffälligkeiten, fehlende Pflichtangaben, Summenabweichungen oder unklare Stellen: ...\n\n"
        "Wichtig: Nicht erkennbare oder unsichere Werte strikt als [nicht vorhanden / unklar] markieren, statt zu raten.\n"
        "Antworte klar gegliedert auf Deutsch."
    )

    try:
        for model_name in models_to_try:
            for attempt in range(3):
                try:
                    response = client.models.generate_content(
                        model=model_name,
                        contents=[uploaded_pdf, prompt],
                    )
                    elapsed = time.perf_counter() - start
                    safe_model = model_name.replace("/", "_").replace("\\", "_")
                    return response.text or "", safe_model, elapsed
                except ServerError as e:
                    if e.code == 503 and attempt < 2:
                        time.sleep((attempt + 1) * 2)
                    else:
                        break
                except APIError:
                    break
        raise RuntimeError("Keines der verfügbaren Gemini-Modelle konnte die Anfrage abschließen.")
    finally:
        try:
            client.files.delete(name=uploaded_pdf.name)
        except Exception:
            pass


def parse_ai_sections_and_items(ai_text: str) -> tuple[list[tuple[str, str, str]], list[list[str]]]:
    """Zerlegt den KI-Text in Schema-Zeilen (Bereich, Feld, Wert) und Positionen."""
    schema_rows: list[tuple[str, str, str]] = []
    items: list[list[str]] = []
    current_section = "Allgemein"

    for raw_line in ai_text.splitlines():
        line = raw_line.strip()
        if not line:
            continue

        sec_match = re.match(r"^(?:#+\s*)?\d+\.\s+(.+)$", line)
        if sec_match:
            current_section = sec_match.group(1).strip()
            continue

        # Pipe-Zeile für Rechnungspositionen erkennen
        if "|" in line and not line.lower().startswith("pos |"):
            parts = [p.strip() for p in line.lstrip("-* ").split("|")]
            if len(parts) >= 2:
                padded = (parts + [""] * 6)[:6]
                items.append(padded)
                continue

        kv_match = re.match(r"^[-*•]\s*([^:]+):\s*(.+)$", line)
        if kv_match:
            field = kv_match.group(1).strip()
            value = kv_match.group(2).strip()
            schema_rows.append((current_section, field, value))
        else:
            schema_rows.append((current_section, "Hinweis / Text", line.lstrip("-*• ")))

    return schema_rows, items


def _style_table(ws, headers: list[str], col_widths: list[int], wrap_cols: set[int]) -> None:
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=10)
    zebra_fill = PatternFill(start_color="F4F7FA", end_color="F4F7FA", fill_type="solid")

    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    ws.row_dimensions[1].height = 24
    ws.freeze_panes = "A2"

    for row_idx in range(2, ws.max_row + 1):
        max_lines = 1
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            wrap = col_idx in wrap_cols
            cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=wrap)
            if row_idx % 2 == 1:
                cell.fill = zebra_fill

            val_str = str(cell.value or "")
            if wrap and val_str:
                width = max(col_widths[col_idx - 1] - 3, 12)
                line_count = sum(max(1, (len(p) + width - 1) // width) for p in val_str.splitlines())
                max_lines = max(max_lines, line_count)

        ws.row_dimensions[row_idx].height = min(max(20, max_lines * 15 + 4), 240)

    for idx, width in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width


def write_excel_report(
    excel_path: Path,
    pdf_name: str,
    model_safe_name: str,
    local_time: float,
    ai_time: float,
    ocr_pages: list[int],
    local_schema: dict,
    raw_local_text: str,
    ai_text: str,
) -> None:
    wb = Workbook()

    # 1. Tabellenblatt: Uebersicht_Fazit
    ws_fazit = wb.active
    ws_fazit.title = "Uebersicht_Fazit"

    fazit_rows = [
        ["Rechnungsdatei", pdf_name, "Ausgangs-PDF im Projektordner"],
        ["OCR-Seiten lokal", str(ocr_pages) if ocr_pages else "keine (direkter Text)", "Seiten mit <30 Zeichen wurden per RapidOCR gelesen"],
        ["Laufzeit Lokal (Stufe 1)", f"{local_time:.2f} s", "pypdf + pypdfium2 + RapidOCR + Regex"],
        ["Laufzeit KI-API (Stufe 2)", f"{ai_time:.2f} s", f"Modell: {model_safe_name}"],
        [
            "Stärken Python lokal",
            "Kein Cloud-Upload, keine API-Limits, schnelle Mustererkennung (Beträge, Daten, IBAN, USt-IdNr.)",
            "Gut für Datenschutz und Roh-Extraktion",
        ],
        [
            "Schwächen Python lokal",
            "Keine semantische Zuordnung (z. B. Netto vs. Steuer vs. Brutto oder Positionen) ohne komplexe Regeln",
            "Bei Layouts/Tabellen eher unstrukturiert",
        ],
        [
            "Stärken KI-API",
            "Versteht Tabellen, Belegaufbau und Buchhaltungsbegriffe; ordnet Pflichtangaben & Positionen sauber zu",
            "Deutlich bessere Strukturierung für Rechnungen",
        ],
        [
            "Schwächen KI-API",
            "Benötigt Internet/API-Key, kann bei hoher Last (503) verzögern und sendet Daten an externen Dienst",
            "Bei vertraulichen Belegen Nutzungsbedingungen prüfen",
        ],
    ]
    for r in fazit_rows:
        ws_fazit.append(r)
    _style_table(ws_fazit, ["Kriterium / Punkt", "Wert / Einschätzung", "Hinweis"], [28, 68, 38], {2, 3})

    # 2. Tabellenblatt: Lokal_Analyse
    ws_local = wb.create_sheet("Lokal_Analyse")
    local_rows = [
        ["Rechnungsnummer(n)", ", ".join(local_schema["invoice_numbers"]) or "-"],
        ["Kundennummer(n)", ", ".join(local_schema["customer_numbers"]) or "-"],
        ["USt-IdNr. (DE...)", ", ".join(local_schema["ust_ids"]) or "-"],
        ["Steuernummer(n)", ", ".join(local_schema["tax_numbers"]) or "-"],
        ["Daten", ", ".join(local_schema["dates"]) or "-"],
        ["Steuersätze", ", ".join(local_schema["vat_rates"]) or "-"],
        ["Beträge (€/Komma)", ", ".join(local_schema["amounts"]) or "-"],
        ["IBAN(s)", ", ".join(local_schema["ibans"]) or "-"],
        ["BIC(s)", ", ".join(local_schema["bics"]) or "-"],
        ["E-Mail(s)", ", ".join(local_schema["emails"]) or "-"],
        ["Telefonnummer(n)", ", ".join(local_schema["phones"]) or "-"],
        ["Vollständiger lokaler Text", raw_local_text],
    ]
    for r in local_rows:
        ws_local.append(r)
    _style_table(ws_local, ["Feld / Bereich", "Lokales Ergebnis"], [28, 95], {2})

    # 3. Tabellenblatt: KI_Schema
    ws_ai = wb.create_sheet("KI_Schema")
    schema_rows, position_rows = parse_ai_sections_and_items(ai_text)
    for sec, field, val in schema_rows:
        ws_ai.append([sec, field, val])
    ws_ai.append(["Rohantwort", "Vollständiger KI-Bericht", ai_text])
    _style_table(ws_ai, ["Schema-Bereich", "Feld", "Wert"], [32, 34, 75], {3})

    # 4. Tabellenblatt: KI_Positionen
    ws_pos = wb.create_sheet("KI_Positionen")
    if position_rows:
        for row in position_rows:
            ws_pos.append(row)
    else:
        ws_pos.append(["-", "Keine Pipe-Positionstabelle erkannt – siehe Blatt 'KI_Schema'", "", "", "", ""])
    _style_table(
        ws_pos,
        ["Pos.", "Bezeichnung", "Menge / Einheit", "Einzelpreis", "Gesamtpreis", "Steuersatz"],
        [10, 52, 20, 18, 18, 15],
        {2},
    )

    wb.save(excel_path)


def print_conclusion(
    pdf_name: str,
    excel_file: Path,
    model_safe_name: str,
    local_time: float,
    ai_time: float,
    ocr_pages: list[int],
) -> None:
    print("\n" + "=" * 72)
    print(f"FAZIT FÜR RECHNUNG: {pdf_name}")
    print("=" * 72)
    print(f"- Excel-Auswertung: {excel_file.name}")
    print(f"- Stufe 1 (Lokal):  {local_time:.2f} s | OCR-Seiten: {ocr_pages or 'keine'}")
    print(f"- Stufe 2 (KI-API): {ai_time:.2f} s | Modell: {model_safe_name}")
    print()
    print("1. Python lokal (Text/OCR + Regex-Schema):")
    print("   + Läuft lokal ohne Cloud-Upload und ohne API-Limits.")
    print("   + Findet zuverlässig Muster wie Rechnungsnummern, USt-IdNr., IBANs, Daten und Beträge.")
    print("   - Ordnet Beträge (Netto/Steuer/Brutto/Positionen) ohne Layout-/Kontextlogik nur roh zu.")
    print()
    print(f"2. KI-API ({model_safe_name}):")
    print("   + Ordnet Rechnungsstammdaten, Lieferant/Empfänger, Steuern, Zahlungsdaten und Positionen")
    print("     semantisch ins Unternehmensschema ein – auch bei Scans und Tabellen.")
    print("   - Benötigt Internet/API-Key, kann bei hoher Last (503) verzögern und übermittelt Daten")
    print("     an einen externen Dienst.")
    print("=" * 72)


def resolve_pdf_path() -> Path:
    """Ermittelt den PDF-Pfad über CLI-Argument, Terminal-Abfrage oder Standardwert."""
    if len(sys.argv) > 1 and sys.argv[1].strip():
        raw_name = sys.argv[1].strip()
    else:
        user_input = input(
            f"Rechnungs-Dateiname ohne .pdf eingeben [Enter für '{DEFAULT_PDF_NAME}']: "
        ).strip()
        raw_name = user_input if user_input else DEFAULT_PDF_NAME

    raw_name = raw_name.strip('"').strip("'")

    if not raw_name.lower().endswith(".pdf"):
        raw_name = f"{raw_name}.pdf"

    candidate = Path(raw_name)
    if not candidate.is_absolute() and not candidate.exists():
        script_relative = Path(__file__).resolve().parent / candidate
        if script_relative.exists():
            return script_relative

    return candidate


def main() -> None:
    pdf_path = resolve_pdf_path()
    if not pdf_path.exists():
        raise FileNotFoundError(f"PDF nicht gefunden: {pdf_path.resolve()}")

    # Stufe 1: Lokal (Text/OCR + Schema-Vorextraktion)
    t0 = time.perf_counter()
    ocr = RapidOCR()
    raw_local_text, ocr_pages = extract_local_text(pdf_path, ocr)
    local_time = time.perf_counter() - t0
    local_schema = extract_invoice_schema_local(raw_local_text)

    # Stufe 2: KI-API nach Unternehmens-Rechnungsschema
    ai_text, model_safe_name, ai_time = analyze_invoice_with_gemini(pdf_path)

    # Excel-Datei speichern
    excel_out_path = pdf_path.with_name(f"{pdf_path.name}.auswertung.xlsx")
    write_excel_report(
        excel_path=excel_out_path,
        pdf_name=pdf_path.name,
        model_safe_name=model_safe_name,
        local_time=local_time,
        ai_time=ai_time,
        ocr_pages=ocr_pages,
        local_schema=local_schema,
        raw_local_text=raw_local_text,
        ai_text=ai_text,
    )

    # Stufe 3: Fazit im Terminal
    print_conclusion(
        pdf_name=pdf_path.name,
        excel_file=excel_out_path,
        model_safe_name=model_safe_name,
        local_time=local_time,
        ai_time=ai_time,
        ocr_pages=ocr_pages,
    )


if __name__ == "__main__":
    main()