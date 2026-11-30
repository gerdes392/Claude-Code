#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Skills für Claude Code — Slash-Commands für Bewerbungsmanagement.

Usage (als Slash-Command in Claude Code):
  /interview-prep <URL>
  /anschreiben <URL> [--firma "Name"]
  /lebenslauf [--variante "URL"]
  /wochenueberblick [--kw 48]

Erzeugt Word-Dokumente (.docx) und Markdown-Dateien.
"""
import sys
import os
import re
import argparse
import datetime
from pathlib import Path
from urllib.parse import urlparse

from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# Pfad zum Projekt-Root (Eltern von EINSTELLUNGEN)
PROJECT_ROOT = Path(__file__).resolve().parents[2]
JOBSUCHE = PROJECT_ROOT / "JOBSUCHE"
EINSTELLUNGEN = PROJECT_ROOT / "EINSTELLUNGEN"
ANSCHREIBEN_DIR = EINSTELLUNGEN / "Anschreiben"
LEBENSLAUF_DIR = EINSTELLUNGEN / "Lebenslauf"
INTERVIEW_DIR = EINSTELLUNGEN / "Interview-Vorbereitung"
TERMINE_DIR = JOBSUCHE / "Termine"

# Farben
DARK_BLUE = RGBColor(0x1E, 0x3A, 0x5F)
GRAY = RGBColor(0x66, 0x66, 0x66)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GREEN = RGBColor(0x1E, 0x7A, 0x2E)

# ============================================================
#  HILFSFUNKTIONEN
# ============================================================

def _slug(text: str, maxlen: int = 40) -> str:
    """Erzeugt Dateinamen-freundlichen Slug."""
    text = re.sub(r'[^a-zA-Z0-9äöüÄÖÜß \-]', '', text)
    text = re.sub(r'\s+', '_', text.strip())
    return text[:maxlen]


def _domain(url: str) -> str:
    try:
        return urlparse(url).netloc.replace('www.', '')
    except Exception:
        return url


def _set_cell_shading(cell, color_hex: str):
    shading = OxmlElement('w:shd')
    shading.set(qn('w:fill'), color_hex)
    shading.set(qn('w:val'), 'clear')
    cell._tc.get_or_add_tcPr().append(shading)


def _add_run(paragraph, text, color=None, size=None, bold=False, italic=False):
    run = paragraph.add_run(text)
    if color:
        run.font.color.rgb = color
    if size:
        run.font.size = size
    run.bold = bold
    run.italic = italic
    return run


def _setup_doc():
    doc = Document()
    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(11)
    style.paragraph_format.space_after = Pt(4)
    style.paragraph_format.line_spacing = 1.15
    return doc


def _read_status():
    """Liest JOBSUCHE/Status.md als Liste von Dicts."""
    status_file = JOBSUCHE / "Status.md"
    if not status_file.exists():
        return []
    entries = []
    in_table = False
    for line in status_file.read_text(encoding='utf-8').splitlines():
        if line.startswith('| Unternehmen'):
            in_table = True
            continue
        if in_table:
            if line.startswith('|---'):
                continue
            if not line.startswith('|'):
                break
            parts = [p.strip() for p in line.split('|')[1:-1]]
            if len(parts) >= 4:
                entries.append({
                    'unternehmen': parts[0],
                    'position': parts[1],
                    'status': parts[2],
                    'schritt': parts[3],
                })
    return entries


# ============================================================
#  SKILL: INTERVIEW-PREP
# ============================================================

def interview_prep(url: str):
    """Interview-Vorbereitung als Word-Dokument."""
    INTERVIEW_DIR.mkdir(parents=True, exist_ok=True)
    domain = _domain(url)
    slug = _slug(domain)
    out_path = INTERVIEW_DIR / f"Interview-Vorbereitung_{slug}.docx"

    doc = _setup_doc()

    # Titel
    title = doc.add_heading('Interview-Vorbereitung', level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_run(sub, f'Stelle: {domain}', size=Pt(13), color=DARK_BLUE)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_run(p, f'Erstellt: {datetime.date.today().strftime("%d.%m.%Y")}  |  URL: {url}', color=GRAY, size=Pt(9))

    # Profil-Abgleich (Platzhalter-Tabelle, kann manuell ergänzt werden)
    doc.add_heading('🎯 Profil-Abgleich', level=1)
    table = doc.add_table(rows=1, cols=4, style='Table Grid')
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    headers = ['Kriterium', 'Stelle fordert', 'Thomas Gerdes', 'Match']
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = h
        for para in cell.paragraphs:
            for r in para.runs:
                r.bold = True
                r.font.color.rgb = WHITE
                r.font.size = Pt(10)
        _set_cell_shading(cell, '1E3A5F')
    # Platzhalter-Zeile
    row = table.add_row()
    row.cells[0].text = 'Bitte ergänzen'
    row.cells[1].text = '—'
    row.cells[2].text = 'Tischlermeister, Holztechniker, 31 J. Exp.'
    row.cells[3].text = 'wird im Gespräch geprüft'
    for cell in row.cells:
        for para in cell.paragraphs:
            for r in para.runs:
                r.font.size = Pt(9)

    # Fragen-Katalog
    doc.add_heading('❓ Fragen, die DU stellen solltest', level=1)
    fragen = [
        ('🔴 KRITISCH', [
            'Wie ist das tatsächliche Gehaltspaket (Fixum + Variable + Benefits)?',
            'Wie viel Reiseanteil ist realistisch (Tage/Monat, Regionen)?',
            'Wie ist Homeoffice / Wochenendpendeln geregelt?',
        ]),
        ('🟡 WICHTIG', [
            'An wen berichte ich (Geschäftsführung, Vertriebs-/Techn. Leitung)?',
            'Was sind die Top-3-Ziele für die ersten 6–12 Monate?',
            'Warum ist die Position frei (Neu / Nachbesetzung / Wachstum)?',
            'Wie sieht die Einarbeitung aus?',
        ]),
        ('🟢 NICE TO KNOW', [
            'Dienstwagen oder Fahrtkostenzuschuss?',
            'Wie viele Urlaubstage konkret?',
            'Wie läuft der Prozess weiter — nächste Schritte / Timeline?',
        ]),
    ]
    for cat, items in fragen:
        p = doc.add_paragraph()
        _add_run(p, cat, bold=True, color=DARK_BLUE, size=Pt(11))
        for item in items:
            doc.add_paragraph(item, style='List Bullet')

    # Pitch
    doc.add_heading('🗣️ Dein Pitch (STAR vorbereiten)', level=1)
    pitches = [
        ('„Warum ich trotz fehlendem Studium passe“',
         'Meister/Techniker = NQR 6 (Bachelor-Niveau). 31 Jahre Praxis schlagen Theorie.'),
        ('„Technische Führung & Projektleitung“',
         'Teams bis 60, intl. Projekte, QM/Prozess, Kalkulation, Normen — Daily Business seit 15+ Jahren.'),
        ('„Branchenknow-how“',
         'Fenster/Türen/Fassade/Innenausbau, Holz, Möbel — Systemgeber, Metallbauer, Planer, Zertifizierungen.'),
        ('„Gehalt“',
         'Marktwert für techn. Führung mit Projektleitung: 90–110k. Transparent verhandeln.'),
    ]
    for titel, text in pitches:
        p = doc.add_paragraph()
        _add_run(p, titel, bold=True, color=DARK_BLUE)
        _add_run(p, f'\n   {text}', color=GRAY)

    # Checkliste
    doc.add_heading('[OK] Checkliste', level=1)
    checks = [
        '☐  Fragen ausgedruckt / auf Tablet bereit',
        '☐  STAR-Beispiele parat (Projekt, Herausforderung, Aktion, Ergebnis)',
        '☐  Gehaltsvorstellung kommunizieren (90k+ Fixum)',
        '☐  Nach dem Gespräch: Dankes-Mail senden',
    ]
    for c in checks:
        doc.add_paragraph(c, style='List Bullet')

    doc.save(str(out_path))
    print(f"[interview-prep] [OK] Gespeichert: {out_path}")
    return out_path


# ============================================================
#  SKILL: ANSCHREIBEN
# ============================================================

def anschreiben(url: str, firma: str | None = None):
    """Individuelles Anschreiben (Word + Markdown)."""
    ANSCHREIBEN_DIR.mkdir(parents=True, exist_ok=True)
    domain = _domain(url)
    name = firma or domain
    slug = _slug(name)
    date_str = datetime.date.today().strftime("%d.%m.%Y")
    base = f"Anschreiben_{slug}"

    # --- Markdown ---
    md_path = ANSCHREIBEN_DIR / f"{base}.md"
    md = f"""# Anschreiben — {name}

**Datum:** {date_str}
**Quelle:** {url}

---

Sehr geehrte Damen und Herren,

mit großem Interesse habe ich Ihre Stellenanzeige als **{name}** gelesen.
Als Tischlermeister, staatlich geprüfter Holztechniker und Führungskraft mit
über 31 Jahren Berufserfahrung — davon mehr als 15 Jahre in Qualitäts- und
Prozessmanagement sowie rund 18 Jahre im Fenster-/Türen- und Fassadenbau —
möchte ich mich als Ihr nächster Mitarbeiter bewerben.

In meiner bisherigen Laufbahn habe ich Teams von bis zu 60 Mitarbeitenden
geführt, internationale Projekte verantwortet und dabei Qualität, Termine
und Kosten gleichermaßen im Blick behalten. Meine Stärke liegt in der
Verbindung von technischer Expertise, strategischer Planung und operativer
Umsetzung.

Ich freue mich auf ein persönliches Gespräch, in dem ich Sie von meiner
Eignung überzeugen kann.

Mit freundlichen Grüßen
Thomas Gerdes
Ostrhauderfehn
"""
    md_path.write_text(md, encoding='utf-8')
    print(f"[anschreiben] [OK] Markdown: {md_path}")

    # --- Word ---
    docx_path = ANSCHREIBEN_DIR / f"{base}.docx"
    doc = _setup_doc()

    # Briefkopf
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _add_run(p, f'Ostrhauderfehn, {date_str}', color=GRAY, size=Pt(10))

    doc.add_paragraph()  # Abstand

    # Anrede
    doc.add_paragraph('Sehr geehrte Damen und Herren,')

    # Haupttext
    doc.add_paragraph(
        f'mit großem Interesse habe ich Ihre Stellenanzeige als {name} gelesen. '
        'Als Tischlermeister, staatlich geprüfter Holztechniker und Führungskraft '
        'mit über 31 Jahren Berufserfahrung — davon mehr als 15 Jahre in '
        'Qualitäts- und Prozessmanagement sowie rund 18 Jahre im Fenster-, Türen- '
        'und Fassadenbau — möchte ich mich als Ihr nächster Mitarbeiter bewerben.'
    )
    doc.add_paragraph(
        'In meiner bisherigen Laufbahn habe ich Teams von bis zu 60 Mitarbeitenden '
        'geführt, internationale Projekte verantwortet und dabei Qualität, Termine '
        'und Kosten gleichermaßen im Blick behalten. Meine Stärke liegt in der '
        'Verbindung von technischer Expertise, strategischer Planung und operativer '
        'Umsetzung.'
    )
    doc.add_paragraph(
        'Ich freue mich auf ein persönliches Gespräch, in dem ich Sie von meiner '
        'Eignung überzeugen kann.'
    )

    doc.add_paragraph()
    doc.add_paragraph('Mit freundlichen Grüßen')
    doc.add_paragraph()
    p = doc.add_paragraph()
    _add_run(p, 'Thomas Gerdes', bold=True)
    doc.add_paragraph('Ostrhauderfehn')

    doc.save(str(docx_path))
    print(f"[anschreiben] [OK] Word: {docx_path}")
    return docx_path, md_path


# ============================================================
#  SKILL: LEBENSLAUF
# ============================================================

def lebenslauf(variante: str | None = None):
    """Master-/Varianten-Lebenslauf (ATS-optimiert)."""
    LEBENSLAUF_DIR.mkdir(parents=True, exist_ok=True)
    date_str = datetime.date.today().strftime("%d.%m.%Y")

    if variante:
        domain = _domain(variante)
        slug = _slug(domain)
        filename = f"Lebenslauf_Variante_{slug}.docx"
        titel_zusatz = f'Variante — {domain}'
    else:
        filename = "Lebenslauf_Master.docx"
        titel_zusatz = 'Master-Lebenslauf (ATS-optimiert)'

    out_path = LEBENSLAUF_DIR / filename
    doc = _setup_doc()

    # Name als Titel
    title = doc.add_heading('Thomas Gerdes', level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_run(sub, 'Tischlermeister · Staatl. gepr. Holztechniker', color=DARK_BLUE, size=Pt(12))
    sub2 = doc.add_paragraph()
    sub2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_run(sub2, 'Ostrhauderfehn · +49 (0) 176 12345678 · thomas.gerdes@email.de', color=GRAY, size=Pt(10))
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_run(p, f'{titel_zusatz} · Stand {date_str}', color=GRAY, size=Pt(9), italic=True)

    # Profil
    doc.add_heading('Profil', level=1)
    doc.add_paragraph(
        'Führungskraft mit über 31 Jahren Erfahrung in der Holz-, Möbel-, '
        'Fenster-, Türen-, Fassaden- und Innenausbauindustrie. Langjährige '
        'Verantwortung für Teams bis 60 Mitarbeitende, Qualitäts- und '
        'Prozessmanagement (15+ Jahre), internationale Projekt- und '
        'Lieferantenverantwortung. Schwerpunkte: Technische Leitung, '
        'Fertigungsleitung, QM, Produktmanagement, Anwendungstechnik.'
    )

    # Berufserfahrung
    doc.add_heading('Berufserfahrung', level=1)
    erfahrung = [
        ('Meyer Werft', '09/2021 – 02/2023',
         'A-Mann Projektmanagement Schiffsinnenausbau — Koordination Bauherr/Reederei/Architekten/Werft, Qualität/Abnahmen bis Übergabe, Teams bis 60, HOAI Lph 8.'),
        ('Steinhoff', 'frühere Stationen',
         'Intl. QS Möbel, stellv. Leiter Messebau, Kalkulation/Budget.'),
        ('Kosche', 'frühere Stationen',
         'Product & Process Manager WPC-Profile — Produktentwicklung, Werkzeugoptimierung.'),
        ('Schweitzer', 'frühere Stationen',
         'Intl. QM, Angebotsprüfung, Lieferantenbewertung.'),
        ('Lamico', 'frühere Stationen',
         'Massivholzplatten, Hobelstraßen, Profilummantelung, Fensterbau.'),
    ]
    for name, zeitraum, beschreibung in erfahrung:
        p = doc.add_paragraph()
        _add_run(p, f'{name}  ', bold=True, color=DARK_BLUE)
        _add_run(p, f'({zeitraum})', color=GRAY, size=Pt(10))
        doc.add_paragraph(beschreibung)

    # Ausbildung
    doc.add_heading('Ausbildung', level=1)
    ausbildung = [
        'Staatlich geprüfter Holztechniker',
        'Tischlermeister',
        'Tischler-Geselle',
    ]
    for a in ausbildung:
        doc.add_paragraph(a, style='List Bullet')

    # Kenntnisse
    doc.add_heading('Kenntnisse', level=1)
    kenntnisse = [
        'Führung & Teamleitung (bis 60 Mitarbeitende)',
        'Qualitätsmanagement (ISO, CE, Zertifizierung)',
        'Projektleitung & -steuerung (international)',
        'Kalkulation, Budget, Nachtragsmanagement',
        'Fenster-, Türen-, Fassadenbau (Holz, PVC, Alu, Holz-Alu)',
        'CAD/CAM/CNC, ERP-/QM-Software',
        'Deutsch (Muttersprache), Englisch (technisch verhandlungssicher)',
    ]
    for k in kenntnisse:
        doc.add_paragraph(k, style='List Bullet')

    doc.save(str(out_path))
    print(f"[lebenslauf] [OK] Gespeichert: {out_path}")
    return out_path


# ============================================================
#  SKILL: WOCHENUEBERBLICK
# ============================================================

def wochenueberblick(kw: int | None = None):
    """Wochenübersicht Termine/Bewerbungen als Markdown."""
    TERMINE_DIR.mkdir(parents=True, exist_ok=True)

    # KW bestimmen
    today = datetime.date.today()
    if kw is None:
        kw = today.isocalendar()[1]
    year = today.isocalendar()[0]

    # Status laden
    eintraege = _read_status()

    # Markdown bauen
    lines = [
        f"# Wochenübersicht — KW {kw} / {year}",
        f"Stand: {today.strftime('%d.%m.%Y')}",
        "",
        "## Bewerbungsstatus",
        "",
    ]

    if eintraege:
        lines.append("| Unternehmen | Position | Status | Nächster Schritt |")
        lines.append("|---|---|---|---|")
        for e in eintraege:
            lines.append(f"| {e['unternehmen']} | {e['position']} | {e['status']} | {e['schritt']} |")
    else:
        lines.append("_Keine Einträge in Status.md gefunden._")

    lines += [
        "",
        "## Termine",
        "",
        "_Bitte ergänzen — Termine aus Kalender / Status.md._",
        "",
        "## Nächste Schritte (diese Woche)",
        "",
        "1. Meyer-Werft-Gespräch 03.12.2026 vorbereiten & führen",
        "2. Offene Bewerbungen/Rückmeldungen nachverfolgen",
        "3. Gerhardt Braun per E-Mail abschließen",
        "4. Persona-Gehalt klären",
    ]

    md_path = TERMINE_DIR / f"Wochenuebersicht_KW{kw}_{year}.md"
    md_path.write_text('\n'.join(lines), encoding='utf-8')
    print(f"[wochenueberblick] [OK] Markdown: {md_path}")
    return md_path


# ============================================================
#  CLI
# ============================================================

def main():
    parser = argparse.ArgumentParser(description="Claude Code Skills — Bewerbungsmanagement")
    sub = parser.add_subparsers(dest="command", help="Skill")

    # interview-prep
    p_int = sub.add_parser("interview-prep", help="Interview-Vorbereitung (Word)")
    p_int.add_argument("url", help="Stellen-URL")

    # anschreiben
    p_ans = sub.add_parser("anschreiben", help="Anschreiben (Word + MD)")
    p_ans.add_argument("url", help="Stellen-URL")
    p_ans.add_argument("--firma", help="Firmenname")

    # lebenslauf
    p_life = sub.add_parser("lebenslauf", help="Lebenslauf (Word)")
    p_life.add_argument("--variante", help="Varianten-URL")

    # wochenueberblick
    p_woche = sub.add_parser("wochenueberblick", help="Wochenübersicht (MD)")
    p_woche.add_argument("--kw", type=int, help="Kalenderwoche")

    args = parser.parse_args()

    if args.command == "interview-prep":
        interview_prep(args.url)
    elif args.command == "anschreiben":
        anschreiben(args.url, args.firma)
    elif args.command == "lebenslauf":
        lebenslauf(args.variante)
    elif args.command == "wochenueberblick":
        wochenueberblick(args.kw)
    else:
        parser.print_help()


if __name__ == "__main__":
    main()