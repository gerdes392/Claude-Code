import docx
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

doc = docx.Document()

for section in doc.sections:
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.left_margin = Cm(2.2)
    section.right_margin = Cm(2.2)

DARK_BLUE = RGBColor(0x1B, 0x3A, 0x5C)
MED_BLUE = RGBColor(0x4A, 0x6F, 0x8C)
ACCENT = RGBColor(0xC0, 0x39, 0x2B)
SUCCESS = RGBColor(0x27, 0xAE, 0x60)
WARNING = RGBColor(0xE6, 0x7E, 0x22)
LIGHT_BG = 'F2F6FA'
HEADER_BG = '1B3A5C'
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
TEXT = RGBColor(0x33, 0x33, 0x33)
MUTED = RGBColor(0x66, 0x66, 0x66)

normal = doc.styles['Normal']
normal.font.name = 'Calibri'
normal.font.size = Pt(10.5)
normal.font.color.rgb = TEXT
normal.paragraph_format.space_after = Pt(4)
normal.paragraph_format.line_spacing = 1.15

for level, size, before, after in [(1, 18, 14, 8), (2, 14, 10, 6), (3, 11.5, 8, 4)]:
    h = doc.styles[f'Heading {level}']
    h.font.name = 'Calibri'
    h.font.size = Pt(size)
    h.font.bold = True
    h.font.color.rgb = DARK_BLUE
    h.paragraph_format.space_before = Pt(before)
    h.paragraph_format.space_after = Pt(after)
    h.paragraph_format.keep_with_next = True

def set_cell_bg(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_color)
    tcPr.append(shd)

def set_cell(cell, text, bold=False, size=Pt(9.5), color=TEXT, align=WD_ALIGN_PARAGRAPH.LEFT, bg=None):
    cell.text = ''
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(1.5)
    p.paragraph_format.space_after = Pt(1.5)
    p.paragraph_format.line_spacing = 1.0
    run = p.add_run(text)
    run.font.size = size
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = 'Calibri'
    if bg:
        set_cell_bg(cell, bg)

def style_table(table, color='BFC9D4'):
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        el = OxmlElement(f'w:{edge}')
        el.set(qn('w:val'), 'single')
        el.set(qn('w:sz'), '4')
        el.set(qn('w:space'), '0')
        el.set(qn('w:color'), color)
        borders.append(el)
    tblPr.append(borders)

def add_header_row(table, headers, widths=None):
    for i, h in enumerate(headers):
        set_cell(table.rows[0].cells[i], h, bold=True, size=Pt(9.5), color=WHITE, align=WD_ALIGN_PARAGRAPH.CENTER, bg=HEADER_BG)
    if widths:
        for row in table.rows:
            for i, w in enumerate(widths):
                if i < len(row.cells):
                    row.cells[i].width = Cm(w)

def add_template_box(doc, title, template_text, bg=LIGHT_BG, border_color='1B3A5C', title_color=DARK_BLUE):
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    style_table(table, border_color)
    cell = table.rows[0].cells[0]
    set_cell_bg(cell, bg)
    cell.text = ''
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.line_spacing = 1.15
    run = p.add_run(title + '\n')
    run.bold = True
    run.font.size = Pt(10.5)
    run.font.color.rgb = title_color
    run.font.name = 'Calibri'
    run2 = p.add_run(template_text)
    run2.font.size = Pt(9.5)
    run2.font.color.rgb = TEXT
    run2.font.name = 'Consolas'
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

# ============ TITLE ============
title_table = doc.add_table(rows=1, cols=1)
title_table.alignment = WD_TABLE_ALIGNMENT.CENTER
style_table(title_table, '1B3A5C')
tc = title_table.rows[0].cells[0]
set_cell_bg(tc, HEADER_BG)
tc.text = ''
p = tc.paragraphs[0]
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(16)
p.paragraph_format.space_after = Pt(16)
run = p.add_run('PROMPT MAKER – Vorlagen & Builder')
run.font.size = Pt(22)
run.font.bold = True
run.font.color.rgb = WHITE
run.font.name = 'Calibri'

doc.add_paragraph()
meta = doc.add_paragraph()
meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = meta.add_run('Stand: 01.12.2026  |  Für: Thomas Gerdes  |  Projekt: CLAUDE CODE')
run.font.size = Pt(10)
run.font.color.rgb = MUTED
run.font.name = 'Calibri'

doc.add_paragraph()

# ============ 1. PROMPT ENGINEERING BASICS ============
doc.add_heading('1. Prompt Engineering Grundlagen', level=1)

add_template_box(doc, 'STRUCTURE Framework (empfohlen)',
'''S – Situation / Kontext     (Wer bin ich? Was ist die Lage?)
T – Task / Aufgabe            (Was genau soll gemacht werden?)
R – Requirements / Regeln     (Constraints, Format, Länge, Stil)
U – Examples / Beispiele      (Few-Shot: 1–3 gute Beispiele)
C – Context / Zusatzinfo      (Dateien, Daten, Background)
T – Tone / Tonfall            (Professionell, locker, direkt, deutsch)
U – Output Format             (Markdown, JSON, Word, Tabelle, Code)
R – Review / Verifikation     ("Prüfe auf X", "Keine Halluzinationen")
E – Edge Cases                (Was wenn Daten fehlen? Fehlerbehandlung)''', bg='E3F2D4', border_color='27AE60', title_color=SUCCESS)

doc.add_heading('Kern-Prinzipien', level=2)
principles = [
    ('Spezifisch > Vage', '„Schreibe ein Anschreiben“ → „Schreibe ein Anschreiben für Key Account Manager Bauwesen bei Takenaka Europe, betone meine 31 Jahre Fenster/Türen/Fassade-Erfahrung, Gehalt 90k+“'),
    ('Kontext geben', 'Immer: Rolle, Zielgruppe, Medium, Constraints, Beispiele'),
    ('Schrittweise denken', '„Gehe Schritt für Schritt vor“ oder „Plane erst, dann ausführen“'),
    ('Format vorgeben', '„Als Tabelle mit Spalten A,B,C“, „Als JSON mit Schema“, „Als Word-Dokument“'),
    ('Iterativ verbessern', 'Erster Draft → Feedback → Verfeinern → Final'),
]
for title, desc in principles:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run(f'{title}: ')
    run.bold = True
    run.font.size = Pt(10)
    run.font.color.rgb = DARK_BLUE
    run2 = p.add_run(desc)
    run2.font.size = Pt(10)
    run2.font.color.rgb = TEXT

doc.add_page_break()

# ============ 2. BEWERBUNGS-SPEZIFISCHE TEMPLATES ============
doc.add_heading('2. Bewerbungs-Templates (Projekt-Skills)', level=1)

templates_bewerbung = [
    ('/anschreiben', '''/anschreiben <STELLEN_URL> [--firma "FIRMENNAME"]

Beispiel:
/anschreiben https://www.persona.de/jobs/key-account-manager-bauwesen --firma "Takenaka Europe"

Ergänzende Infos (optional im Prompt):
- Mein Gehaltswunsch: 90k+ Fixum + Variable + Dienstwagen
- Keine ANÜ, keine Zeitarbeit
- Wochenendpendeln ab Ostfriesland OK, 1-2 Tage Homeoffice gewünscht
- Stärken: 31 J. Fenster/Türen/Fassade, Tischlermeister, techn. Vertrieb, Projektleitung
- Ausschlüsse: Osmo, Conen, profine/Kömmerling, DULA, Gielissen, R&M/Deeken, Oldenburger, Schüller, Meyer-Werft-nah''', 'Bewerbung'),

    ('/interview-prep', '''/interview-prep <STELLEN_URL>

Beispiel:
/interview-prep https://de.linkedin.com/jobs/view/key-account-manager-bauwesen-m-w-d-at-persona-service-4494104159

Ergänzende Infos:
- Interview-Termin: 01.12.2026, 14:00 Uhr (Persona Service)
- Hypothese: Takenaka Europe (13 NL, Düsseldorf, Industrie-/Gewerbebau)
- Meine Fragen vorbereiten: Gehalt 90k+, Homeoffice, Reiseanteil, Berichtslinie
- Profil-Abgleich: Thomas Gerdes vs. Stellenanforderungen''', 'Vorbereitung'),

    ('/lebenslauf', '''/lebenslauf [--variante "STELLEN_URL"]

Varianten:
- /lebenslauf                    → Master-Lebenslauf (ATS-optimiert)
- /lebenslauf --variante "URL"   → Auf Stelle zugeschnitten (Keywords aus Anzeige)

Master enthält:
- Profil: Tischlermeister, 31 Jahre Fenster/Türen/Fassade, techn. Vertrieb, KAM
- Stationen: Schüco, Reynaers, Heroal, diverse Systemgeber/Generalunternehmer
- Skills: Vertrieb, Akquise, Projektleitung, BIM, Nachtragskalkulation, Teamführung
- Ausbildung: Tischlermeister, Techniker, diverse Zertifikate''', 'Lebenslauf'),

    ('/wochenueberblick', '''/wochenueberblick [--kw 48]

Output: Markdown + Word mit:
- Termine der Woche (Interviews, Deadlines)
- Bewerbungsstatus (offen, Interview, Absage, Angebot)
- Nächste Schritte pro Bewerbung
- To-Dos priorisiert''', 'Wochenplan'),
]

for cmd, template, cat in templates_bewerbung:
    doc.add_heading(f'{cmd}  ({cat})', level=2)
    add_template_box(doc, 'Template', template, bg='FDF2E9', border_color='E67E22', title_color=WARNING)

doc.add_page_break()

# ============ 3. UNIVERSELLE PROMPT-VORLAGEN ============
doc.add_heading('3. Universelle Prompt-Vorlagen (für alle Tasks)', level=1)

universal = [
    ('Analyse & Recherche', '''Analysiere [THEMA/DATEI/URL] und erstelle [OUTPUT-FORMAT].

Kontext: [Wer bin ich? Was ist das Ziel?]
Fokus: [Was genau soll untersucht werden?]
Tiefe: [Überblick / Detail / Tiefenanalyse]
Format: [Tabelle / Markdown / Word / JSON / Bullet-Liste]
Quellen: [Primär / Sekundär / Beides / Nur angegebene]
Sprache: Deutsch
Länge: [ca. X Wörter / Y Seiten / prägnant]

Beispiel für Ausgabe:
[1-2 Zeilen Beispiel wie das Ergebnis aussehen soll]'''),

    ('Dokument erstellen (Word/MD)', '''Erstelle ein [DOKUMENT-TYP] zu [THEMA].

Zielgruppe: [Wer liest das?]
Kernaussage: [Was soll hängen bleiben?]
Struktur: [Gliederung vorgeben oder "sinnvoll gliedern"]
Format: Word (.docx) mit python-docx / Markdown (.md)
Design: [Professionell / Clean / Modern / Corporate]
Elemente: [Tabellen, Callout-Boxen, Hyperlinks, Inhaltsverzeichnis, Deckblatt]
Farben: [Hex-Codes oder "projekt-standard"]
Länge: [ca. X Seiten / Y Wörter]
Sprache: Deutsch

Basierend auf: [Dateien, Daten, Links angeben]'''),

    ('Code / Script schreiben', '''Schreibe ein [SPRACHE]-Script für [AUFGABE].

Input: [Dateien, Daten, Parameter]
Output: [Was soll das Script produzieren? Datei, Print, Return?]
Bibliotheken: [Standard / spezifisch: pandas, docx, requests, etc.]
Fehlerbehandlung: [try/except, Logging, Validierung]
Performance: [nicht kritisch / schnell / memory-effizient]
Tests: [Ja/Nein, welche Cases?]
Kommentare: [Deutsch, ausführlich / minimal]
Style: [PEP8, Type Hints, Docstrings]'''),

    ('Review & Feedback', '''Review [CODE/DOKUMENT/KONZEPT] auf [KRITERIEN].

Fokus: [Bugs / Security / Performance / Style / Logik / Vollständigkeit]
Schweregrad: [Nur Critical / Alle Findings / Priorisiert]
Output: [Tabelle / Liste / Inline-Kommentare / Summary]
Beispiele für Findings: [Erwartetes Format]
Nicht prüfen: [Was explizit ausgeschlossen ist]'''),

    ('Entscheidung / Vergleich', '''Vergleiche [OPTION A] vs [OPTION B] vs [OPTION C] für [ENTSCHEIDUNGSKONTEXT].

Kriterien: [Gewichtete Liste: 1. Kosten (30%), 2. Zeit (25%), ...]
Constraints: [Budget, Timeline, Team-Skills, Compliance]
Output: [Entscheidungsmatrix / Pro-Con-Liste / Empfehlung mit Begründung]
Format: [Tabelle + Fazit]'''),
]

for title, template in universal:
    doc.add_heading(title, level=2)
    add_template_box(doc, 'Template', template)

doc.add_page_break()

# ============ 4. PROMPT BUILDER – INTERAKTIV (Checklisten) ============
doc.add_heading('4. Prompt Builder – Checklisten zum Zusammenstellen', level=1)

p = doc.add_paragraph('Kopiere die relevanten Bausteine und füge sie zu deinem Prompt zusammen.')
p.runs[0].font.size = Pt(10)
p.runs[0].font.color.rgb = MUTED

sections = [
    ('ROLLE & PERSONA', [
        'Du bist [Senior Recruiter / Bauingenieur / Vertriebsleiter / Technical Writer / Python-Entwickler / Architect]',
        'Du hast [X Jahre Erfahrung in Y]',
        'Du kennst [Branche, Tools, Methoden, Markt]',
        'Dein Kommunikationsstil: [professionell / direkt / empathisch / analytisch / prägnant]',
    ]),
    ('KONTEXT & SITUATION', [
        'Projekt: [Name, Ziel, Status]',
        'Aktuelle Lage: [Was ist passiert? Was liegt vor?]',
        'Stakeholder: [Wer ist involviert? Wer entscheidet?]',
        'Constraints: [Budget, Zeit, Technik, Recht, Politik]',
        'Historie: [Was wurde schon versucht? Was hat nicht geklappt?]',
    ]),
    ('AUFGABE & ZIEL', [
        'Hauptaufgabe: [Ein Satz: Was soll das Ergebnis sein?]',
        'Teilaufgaben: [1. ... 2. ... 3. ...]',
        'Erfolgsdefinition: [Wann ist die Aufgabe gut gelöst?]',
        'Nicht-Ziele: [Was explizit NICHT gemacht werden soll]',
    ]),
    ('ANFORDERUNGEN & REGELN', [
        'Format: [Word / Markdown / JSON / HTML / Tabelle / Code / Text]',
        'Länge: [ca. X Wörter / Y Seiten / Z Zeilen / "so kurz wie möglich"]',
        'Struktur: [Gliederung vorgeben / "sinnvoll gliedern"]',
        'Sprache: [Deutsch / Englisch / Gemischt]',
        'Tonfall: [Formell / Locker / Technisch / Exekutiv-Summary-Stil]',
        'Verbote: [Keine Halluzinationen / Keine Erfindungen / Keine Platzhalter / Kein "Als KI..."]',
        'Pflicht: [Quellenangaben / Hyperlinks / Checkboxen / Inhaltsverzeichnis / Deckblatt]',
    ]),
    ('BEISPIELE (Few-Shot)', [
        'Beispiel 1 (Input → Output): [Konkrektes Beispiel]',
        'Beispiel 2 (Input → Output): [Konkrektes Beispiel]',
        'Anti-Beispiel (Was NICHT gewollt): [Typischer Fehler]',
    ]),
    ('DATEN & QUELLEN', [
        'Dateien: [Pfade oder "im Context"]',
        'URLs: [Links die gecrawlt werden sollen]',
        'Daten: [Tabellen, CSV, JSON, API-Responses]',
        'Wissen: [Internes Wissen nutzen / Nur angegebene Quellen]',
    ]),
    ('OUTPUT-SPEZIFIKATION', [
        'Dateiname: [z.B. "analyse_2026-12-01.docx"]',
        'Ablageort: [z.B. "JOBSUCHE/Stellen/"]',
        'Metadaten: [Titel, Autor, Datum, Version, Tags]',
        'Besonderheiten: [Hyperlinks klickbar / Tabellen formatiert / Callout-Boxen / Deckblatt]',
    ]),
    ('VERIFIKATION & QUALITÄT', [
        'Prüfe vor Ausgabe: [Vollständigkeit / Korrektheit / Format / Links funktionieren / Encoding]',
        'Selbstkritik: [„Wo könnte ich falsch liegen?“]',
        'Edge Cases: [Fehlende Daten / Fehler / Leere Felder / Encoding-Probleme]',
        'Iteration: [„Wenn unvollständig, frage nach / mache Annahmen transparent“]',
    ]),
]

for section_title, items in sections:
    doc.add_heading(section_title, level=2)
    table = doc.add_table(rows=len(items)+1, cols=2, style='Table Grid')
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    style_table(table)
    add_header_row(table, ['☑', 'Baustein'], [1.0, 15.0])
    for i, item in enumerate(items):
        row = table.rows[i+1]
        set_cell(row.cells[0], '☐', size=Pt(11), align=WD_ALIGN_PARAGRAPH.CENTER, bg=LIGHT_BG if i%2==0 else None)
        set_cell(row.cells[1], item, size=Pt(9.5), bg=LIGHT_BG if i%2==0 else None)
    doc.add_paragraph()

doc.add_page_break()

# ============ 5. FERTIGE PROMPTS FÜR HÄUFIGE TASKS ============
doc.add_heading('5. Fertige Prompts für häufige Tasks (Copy-Paste)', level=1)

ready_prompts = [
    ('Stellenanzeige analysieren & Arbeitgeber identifizieren', '''Analysiere die Stellenanzeige unter [URL] und identifiziere den wahrscheinlichen Endarbeitgeber.

Kontext: Persona Service ist Personalvermittler (nicht Endarbeitgeber). Die Anzeige nennt: 13 Niederlassungen, Düsseldorf, Industrie-/Gewerbebau, weltweite Reisetätigkeit, Gehalt 70-80k.

Aufgabe:
1. Extrahiere alle harten Fakten aus der Anzeige (Tabelle)
2. Recherchiere 5-7 Unternehmen, die zum Profil passen
3. Erstelle Vergleichstabelle mit Match-Score (10 Kriterien, gewichtet)
4. Nenne Top-3 mit Begründung
5. Formuliere 8 Fragen für das Interview bei Persona (priorisiert: Kritisch/Wichtig/Nice-to-know)
6. Liste alle Quellen als klickbare Hyperlinks

Output: Word-Dokument (.docx), professionell formatiert (Deckblatt, Inhaltsverzeichnis, Tabellen, Callout-Boxen, Quellenverzeichnis, Nächste-Schritte-Checkliste)
Sprache: Deutsch
Ablage: JOBSUCHE/Stellen/[Dateiname].docx'''),

    ('Anschreiben für konkrete Stelle generieren', '''Erstelle ein individuelles, ATS-optimiertes Anschreiben für die Stelle unter [URL].

Mein Profil (Master-Daten):
- Thomas Gerdes, Tischlermeister, 31 Jahre Fenster/Türen/Fassade
- Technischer Vertrieb, Key Account Management, Projektleitung
- Systemgeber-Erfahrung: Schüco, Reynaers, Heroal, Aluprof
- Generalunternehmer-Erfahrung: Industrie-/Gewerbebau, Logistik, Produktion
- Gehaltswunsch: 90k+ Fixum + Variable + Dienstwagen
- Standort: Wochenendpendeln ab Ostfriesland, 1-2 Tage Homeoffice
- Ausschlüsse: Keine ANÜ, keine Zeitarbeit, bestimmte Firmen (Liste im Context)

Anforderungen:
- Bezug auf konkrete Stellenanforderungen nehmen
- Meine passenden Erfahrungen konkret benennen (nicht allgemein)
- Gehaltsvorstellung selbstbewusst kommunizieren
- Keine Standard-Floskeln, authentisch & konkret
- ATS-Keywords aus Anzeige einbauen
- Format: Word (.docx) + Markdown (.md)
- Ablage: EINSTELLUNGEN/Anschreiben/[Firma]_[Datum].docx'''),

    ('Interview-Vorbereitung tiefgehend', '''Erstelle umfassende Interview-Vorbereitung für [FIRMA/STELLE] am [DATUM/UHRZEIT].

Input: Stellenanzeige, Arbeitgeberanalyse, mein Profil (CHATGPT-CONTEXT.md, user-thomas-gerdes.md)

Output (Word):
1. Unternehmensprofil (Deep Dive: Historie, Kultur, Zahlen, News, Ansprechpartner)
2. Stellenprofil-Abgleich (Meine Skills vs. Requirements → Gap-Analyse)
3. Elevator Pitch (3 Versionen: 30s, 60s, 90s)
4. Fragen-Katalog (kategorisiert: Fachlich, Verhaltensbasiert, Situativ, Stress, Gehalt, Kultur)
5. Meine Fragen an Arbeitgeber (priorisiert)
6. Gehaltsverhandlungs-Strategie (Marktdaten, Anker, Zonen, Argumente)
7. Checkliste: Unterlagen, Technik, Anfahrt, Outfit, Mindset
8. Nachbereitung: Dankes-Mail Template, Next Steps'''),

    ('Wochenübersicht generieren', '''Erstelle Wochenübersicht für KW [XX] 2026.

Datenquellen:
- JOBSUCHE/Termine/ (alle .md Dateien)
- JOBSUCHE/Stellen/ (Status pro Bewerbung)
- JOBSUCHE/Status.md (falls vorhanden)
- Kalender-Termine (falls .ics verfügbar)

Output (Markdown + Word):
- Montag-Sonntag: Termine mit Uhrzeit, Art (Interview, Deadline, Call, etc.)
- Bewerbungs-Pipeline: Tabelle (Firma, Position, Status, Nächster Step, Deadline)
- Top-3 Prioritäten der Woche
- To-Dos (offen, in Arbeit, erledigt)
- Zeitbudget: Stunden für Bewerbung, Recherche, Weiterbildung, Puffer'''),

    ('Lebenslauf-Variante für Stelle erstellen', '''Erstelle eine auf die Stelle unter [URL] zugeschnittene Lebenslauf-Variante.

Master-Lebenslauf: EINSTELLUNGEN/Lebenslauf/Lebenslauf_Master.docx
Stellenanforderung: [URL oder Text]

Anpassungen:
- Professional Summary: Auf Keywords der Anzeige zuschneiden
- Skills-Sektion: Priorisiere geforderte Skills (ATS)
- Berufserfahrung: Bullet-Points umformulieren → PAR-Methode (Problem-Action-Result) mit Keywords
- Projekte: Relevante Projekte hervorheben, andere kürzen
- Keywords: Mindestens 80% der Hard-Skills aus Anzeige enthalten
- Format: Word (.docx), ATS-optimiert (keine Spalten, keine Grafiken, Standard-Fonts)
- Dateiname: Lebenslauf_[Firma]_[Position]_[Datum].docx'''),

    ('Code-Review für Python-Script', '''Review das Script [DATEIPFAD] auf:
1. Korrektheit (Logik, Edge Cases, Encoding-Probleme)
2. Python-Best-Practices (Type Hints, Docstrings, PEP8, Error Handling)
3. Performance (unnötige Loops, Memory, I/O)
4. Sicherheit (Input-Validation, Path-Traversal, Injection)
5. Wartbarkeit (Modularität, DRY, Lesbarkeit, Tests)

Output: Tabelle mit Findings (Datei, Zeile, Severity: Critical/High/Medium/Low, Beschreibung, Fix-Vorschlag)
Nur echte Findings, keine Nitpicks. Sprache: Deutsch.'''),

    ('Entscheidungsvorlage: Job-Angebot vergleichen', '''Vergleiche folgende Job-Angebote für mich (Thomas Gerdes, Tischlermeister, 31 J. Fenster/Türen/Fassade):

Angebot A: [Firma, Position, Gehalt, Standort, Reiseanteil, Kultur, Entwicklung]
Angebot B: [Firma, Position, Gehalt, Standort, Reiseanteil, Kultur, Entwicklung]
Angebot C: [Firma, Position, Gehalt, Standort, Reiseanteil, Kultur, Entwicklung]

Meine Präferenzen (Gewichtung):
- Gehalt (Fixum + Variable + Auto): 30%
- Standort / Pendeln / Homeoffice: 25%
- Fachliche Passung (Fenster/Fassade/Elemente/Vertrieb): 20%
- Unternehmenskultur / Werte / Führungsstil: 15%
- Entwicklungsmöglichkeiten / Karriere: 10%

Output: Entscheidungsmatrix (Tabelle), Pro/Con pro Angebot, klare Empfehlung mit Begründung, Risiken & Mitigation.
Sprache: Deutsch.'''),
]

for title, prompt in ready_prompts:
    doc.add_heading(title, level=2)
    add_template_box(doc, 'Copy-Paste Prompt', prompt, bg='E8F5E9', border_color='27AE60', title_color=SUCCESS)

doc.add_page_break()

# ============ 6. ANTI-PATTERNS (Was NICHT tun) ============
doc.add_heading('6. Anti-Patterns – Häufige Fehler vermeiden', level=1)

anti = [
    ('Zu vage', '"Mach mal ein Anschreiben"', '„Erstelle Anschreiben für KAM Bauwesen bei Takenaka, betone meine 31J Fenster/Fassade-Erfahrung, Gehalt 90k+“'),
    ('Kein Kontext', '"Analysiere die Datei"', '„Analysiere JOBSUCHE/Stellen/Persona_KAM_Bauwesen_Arbeitgeberanalyse.docx auf Vollständigkeit der Quellen für das Interview morgen 14:00“'),
    ('Format nicht angegeben', '"Mach eine Tabelle"', '„Erstelle Markdown-Tabelle mit Spalten: Kriterium | Gewicht | Takenaka | Tholl | BREMER | HARDER | MeyerBull“'),
    ('Keine Constraints', '"Such nach Firmen"', '„Suche 5 Generalunternehmer Industrie-/Gewerbebau in NRW, Familiengeführt, 50-500 MA, Umsatz >50M€, nicht in Ausschlussliste“'),
    ('Single-Shot ohne Iteration', 'Erwartet Perfektion im ersten Versuch', '„Erster Draft → Ich gebe Feedback → Du verbesserst → Final“'),
    ('Keine Verifikation', 'Output blind vertrauen', '„Prüfe alle Links, Zahlen, Namen. Markiere Unsicherheiten. Keine Halluzinationen.“'),
    ('Zu viel auf einmal', '"Mach alles: Recherche, Analyse, Doc, Code"', '„Schritt 1: Recherche. Schritt 2: Analyse. Schritt 3: Doc. Schritt 4: Code.“'),
]

table = doc.add_table(rows=len(anti)+1, cols=3, style='Table Grid')
table.alignment = WD_TABLE_ALIGNMENT.CENTER
style_table(table)
add_header_row(table, ['Anti-Pattern', '❌ Schlecht', '✅ Besser'], [3.0, 7.0, 7.0])

for i, (pattern, bad, good) in enumerate(anti):
    row = table.rows[i+1]
    set_cell(row.cells[0], pattern, bold=True, size=Pt(9.5), color=ACCENT, bg=LIGHT_BG if i%2==0 else None)
    set_cell(row.cells[1], bad, size=Pt(9.5), color=TEXT, bg=LIGHT_BG if i%2==0 else None)
    set_cell(row.cells[2], good, size=Pt(9.5), color=SUCCESS, bg=LIGHT_BG if i%2==0 else None)

doc.add_paragraph()

# ============ 7. QUICK REFERENCE CARD ============
doc.add_heading('7. Quick Reference – Prompt Structure Cheat Sheet', level=1)

cheat = '''┌─────────────────────────────────────────────────────────────────────────────┐
│  PERFECT PROMPT STRUCTURE (Copy & Fill)                                     │
├─────────────────────────────────────────────────────────────────────────────┤
│                                                                             │
│  ROLE:        Du bist [EXPERTE] mit [X JAHRE ERFAHRUNG IN Y].              │
│                                                                             │
│  CONTEXT:     Projekt: [NAME] | Ziel: [WAS SOLL ERREICHT WERDEN]           │
│               Aktuelle Lage: [KURZ] | Constraints: [LISTE]                 │
│                                                                             │
│  TASK:        [EIN SATZ: HAUPTAUFGABE]                                     │
│               Teilschritte: 1. [A]  2. [B]  3. [C]                         │
│                                                                             │
│  REQUIREMENTS:                                                             │
│    Format:      [WORD / MD / JSON / TABELLE / CODE]                        │
│    Länge:       [CA. X WÖRTER / Y SEITEN / "PRÄGNANT"]                     │
│    Struktur:    [GLIEDERUNG ODER "SINNVOLL GLIEDERN"]                      │
│    Sprache:     Deutsch                                                    │
│    Tonfall:     [PROFESSIONELL / DIREKT / EXEKUTIV]                        │
│    Verbote:     Keine Halluzinationen, keine Erfindungen, keine Platzhalter│
│    Pflicht:     [QUELLENANGABEN / HYPERLINKS / CHECKBOXEN / INHALTSVERZ.]  │
│                                                                             │
│  EXAMPLES:    Input: [BEISPIEL]  →  Output: [GEWÜNSCHTES ERGEBNIS]         │
│               (1-2 Beispiele reichen meist)                                │
│                                                                             │
│  DATA:        Dateien: [PFAD/LISTE] | URLs: [LINKS] | Wissen: [INTERN/EXT] │
│                                                                             │
│  OUTPUT:      Dateiname: [NAME] | Ablage: [PFAD] | Meta: [TITEL, AUTOR...] │
│                                                                             │
│  VERIFY:      Prüfe: [VOLLSTÄNDIGKEIT / KORREKTHEIT / LINKS / ENCODING]    │
│               Edge Cases: [FEHLENDE DATEN / FEHLER / LEERE FELDER]         │
│               „Wenn unklar: Frage nach / Annahmen transparent machen“      │
│                                                                             │
└─────────────────────────────────────────────────────────────────────────────┘'''

add_template_box(doc, 'Cheat Sheet (Copy & Paste)', cheat, bg='E8EEF4', border_color='1B3A5C', title_color=DARK_BLUE)

doc.add_paragraph()

# Footer
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run('─' * 70)
run.font.size = Pt(8)
run.font.color.rgb = MUTED

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run('Prompt Maker – Erstellt am 01.12.2026 für Thomas Gerdes – CLAUDE CODE Projekt')
run.font.size = Pt(9)
run.font.italic = True
run.font.color.rgb = MUTED
run.font.name = 'Calibri'

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run('Datei: EINSTELLUNGEN/Scripts/prompt_maker.docx')
run.font.size = Pt(9)
run.font.italic = True
run.font.color.rgb = MUTED
run.font.name = 'Calibri'

# Save
output_path = r'EINSTELLUNGEN\Scripts\prompt_maker.docx'
doc.save(output_path)
print(f'Saved to {output_path}')