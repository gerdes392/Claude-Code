# -*- coding: utf-8 -*-
"""Erstellt Version 2.0 der Interview-Vorbereitung mit Profil-Abgleich, potenziellen Arbeitgebern, visueller Struktur."""
from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import datetime

doc = Document()

# Styles
style = doc.styles['Normal']
font = style.font
font.name = 'Calibri'
font.size = Pt(11)
style.paragraph_format.space_after = Pt(4)
style.paragraph_format.line_spacing = 1.15

# Helper
def set_cell_shading(cell, color):
    """color als Hex-String z.B. '1E3A5F' oder 'FFFFFF'"""
    shading = OxmlElement('w:shd')
    shading.set(qn('w:fill'), color)
    shading.set(qn('w:val'), 'clear')
    cell._tc.get_or_add_tcPr().append(shading)

def add_bold_run(paragraph, text, color=None, size=None):
    run = paragraph.add_run(text)
    run.bold = True
    if color:
        run.font.color.rgb = color
    if size:
        run.font.size = size
    return run

def add_run(paragraph, text, color=None, size=None, bold=False, italic=False):
    run = paragraph.add_run(text)
    if color:
        run.font.color.rgb = color
    if size:
        run.font.size = size
    run.bold = bold
    run.italic = italic
    return run

# Colors
DARK_BLUE = RGBColor(0x1E, 0x3A, 0x5F)
RED = RGBColor(0xC0, 0x39, 0x2B)
GREEN = RGBColor(0x1E, 0x7A, 0x2E)
ORANGE = RGBColor(0xE6, 0x7E, 0x22)
GRAY = RGBColor(0x66, 0x66, 0x66)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_BLUE = RGBColor(0xD6, 0xEA, 0xF8)
LIGHT_GREEN = RGBColor(0xD5, 0xF5, 0xE3)
LIGHT_RED = RGBColor(0xFA, 0xDB, 0xD8)
LIGHT_ORANGE = RGBColor(0xFA, 0xE0, 0xC8)
LIGHT_GRAY = RGBColor(0xF2, 0xF3, 0xF4)

# ========== TITLE ==========
title = doc.add_heading('Interview-Vorbereitung', level=0)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
subtitle = doc.add_paragraph()
subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_run(subtitle, 'Key Account Manager Bauwesen (m/w/d) — persona service', size=Pt(14), color=DARK_BLUE)
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_run(p, 'Interview: ', bold=True, color=DARK_BLUE)
add_run(p, '01.12.2026, 14:00 Uhr  |  ', color=GRAY)
add_run(p, 'Status: ', bold=True, color=DARK_BLUE)
add_run(p, 'Beworben (03.12.2026)', color=GRAY)

# ========== CRITICAL BOX ==========
p = doc.add_paragraph()
p.style = 'Intense Quote'
add_run(p, '⚠️  KERNPUNKT: ', bold=True, color=RED)
add_run(p, 'persona service ist ', bold=True)
add_run(p, 'Personalberatung/Recruiter ', bold=True, color=RED)
add_run(p, '(seit 1967), ', color=GRAY)
add_run(p, 'KEIN Endarbeitgeber. ', bold=True, color=RED)
add_run(p, 'Du wirst an einen Auftraggeber im Industrie-/Gewerbebau vermittelt. ')
add_run(p, 'Das Interview morgen ist mit persona service – ', bold=True)
add_run(p, 'die bereiten dich auf das Gespräch beim Auftraggeber vor. ', bold=True)
add_run(p, '→ ', bold=True, color=DARK_BLUE)
add_run(p, 'Frage aktiv: „Wer ist der Auftraggeber?“', bold=True, color=DARK_BLUE)

# ========== PROFIL-ABGLEICH (NEU!) ==========
doc.add_heading('🎯 Profil-Abgleich: Thomas Gerdes vs. Stellenanforderung', level=1)

# Match Table
table = doc.add_table(rows=13, cols=4, style='Table Grid')
table.alignment = WD_TABLE_ALIGNMENT.CENTER

headers = ['Kriterium', 'Stelle fordert', 'Thomas Gerdes', 'Match']
for i, h in enumerate(headers):
    cell = table.rows[0].cells[i]
    cell.text = h
    for p in cell.paragraphs:
        for r in p.runs:
            r.bold = True
            r.font.color.rgb = WHITE
            r.font.size = Pt(10)
    set_cell_shading(cell, '1E3A5F')

data = [
    ('🎓 Ausbildung', 'Studium: Bauingenieurwesen / Architektur / WiIng Bau', 'Tischlermeister + staatl. geprüfter Holztechniker', '⚠️ TEILWEISE\n(kein Studium, aber Meister/Techniker = NQR 6)'),
    ('💼 Berufserfahrung', 'Fundiert als Bau-/Projektleiter + Vertrieb in Baubranche', '~31 Jahre gesamt, davon >15 J. QM/Prozess, ~18 J. Fenster-/Türenbau, Teams bis 60', '✅ STARK\n(Projektleitung + Führung + Branchenknow-how)'),
    ('💼 Vertriebserfahrung', 'Erste nachweisbare Vertriebserfahrung in Bau/Architektur', 'Kein klassischer Vertrieb, aber: Kundenprojekte, Angebotswesen, Key-Account-Betreuung im Innenausbau', '⚠️ LÜCKE\n(aber übertragbar: techn. Vertrieb, Projektakquise)'),
    ('💻 Software', 'Projektkalkulation & Kundenverwaltung (internat. Bauumfeld)', 'QM-/Prozess-Software, ERP, Kalkulationsprogramme (Branchenüblich)', '✅ OK\n(Einarbeitung schnell möglich)'),
    ('🗣️ Deutsch', 'Exzellent', 'Muttersprache', '✅ PERFEKT'),
    ('🗣️ Englisch', 'Verhandlungssicher, min. C1 Wort & Schrift', 'Technisch verhandlungssicher (Projekte, Normen, QM-Doku), verhandlungssicher im Meeting', '✅ GUT\n(nachweisen im Gespräch!)'),
    ('🤝 Verhandlung / Interkulturell', 'Hohes Verhandlungsgeschick, interkulturelle Kompetenz', 'Jahrzehnte: Lieferanten, Kunden, Behörden, Zertifizierungen, internationale Normen (ISO, CE)', '✅ SEHR STARK'),
    ('✈️ Reisebereitschaft', 'Weltweit, regelmäßig (Flug/Bahn/Mietwagen)', 'Wochenendpendeln OK, Benelux interessant, aber: Wohnort Ostfriesland, Familie', '⚠️ BEDINGT\n(klären: wie viel Reise realistisch?)'),
    ('🛂 Formal', 'Arbeitserlaubnis + fester Wohnsitz DE', 'Deutsch, Wohnsitz Ostrhauderfehn (Ostfriesland)', '✅ OK'),
    ('💰 Gehalt', '70.000 – 80.000 € / Jahr', 'Mindestziel: 90.000 € + Zusatzleistungen', '❌ LÜCKE ~10–20k\n(Verhandlungsbasis prüfen!)'),
    ('📍 Standort', 'Düsseldorf, Vor Ort', 'Ostfriesland → ca. 280 km, 3h Fahrt', '❌ PENDLER\n(Wochenendpendeln? Homeoffice-Anteil?)'),
    ('🏢 Branche', 'Industrie-/Gewerbebau (Generalunternehmer, Bauträger, Fassaden)', 'Fenster-/Türenbau, Innenausbau, Holz, Fassaden, QM', '✅ NAHE\n(Fassaden/Elemente = Schnittmenge!)'),
]

for row_idx, (kriterium, forderung, profil, match) in enumerate(data, 1):
    row = table.rows[row_idx]
    row.cells[0].text = kriterium
    row.cells[1].text = forderung
    row.cells[2].text = profil
    row.cells[3].text = match
    for cell in row.cells:
        for p in cell.paragraphs:
            for r in p.runs:
                r.font.size = Pt(9)
    # Color code match column
    match_text = match.lower()
    if '✅' in match or 'perfekt' in match_text or 'stark' in match_text:
        set_cell_shading(row.cells[3], 'D5F5E3')
    elif '⚠️' in match or 'teilweise' in match_text or 'lücke' in match_text or 'bedingt' in match_text:
        set_cell_shading(row.cells[3], 'FAE0C8')
    elif '❌' in match:
        set_cell_shading(row.cells[3], 'FADBD8')
    # Bold first column
    for r in row.cells[0].paragraphs[0].runs:
        r.bold = True
        r.font.size = Pt(9)

# ========== FAZIT PROFIL-ABGLEICH ==========
p = doc.add_paragraph()
add_run(p, '📋 FAZIT: ', bold=True, color=DARK_BLUE, size=Pt(12))
add_run(p, 'Du bringst ', bold=True)
add_run(p, 'starke Projektleitung, Führung, technisches Know-how, Verhandlungsgeschick ', color=GREEN, bold=True)
add_run(p, 'mit. Hauptlücken: ', bold=True)
add_run(p, 'kein Studium (aber Meister/Techniker = NQR 6, oft anerkannt), ', color=ORANGE)
add_run(p, 'kein klassischer Vertriebstitel (aber techn. Vertrieb übertragbar), ', color=ORANGE)
add_run(p, 'Gehalt (70–80k vs. 90k+), ', color=RED)
add_run(p, 'Standort (Düsseldorf vs. Ostfriesland). ', color=RED)
add_run(p, '→ ', bold=True, color=DARK_BLUE)
add_run(p, 'Fokus im Gespräch: ', bold=True, color=DARK_BLUE)
add_run(p, '„Technischer Key Account“ mit Projekt-Kompetenz verkaufen, Gehalt & Standort offen ansprechen.', color=DARK_BLUE)

# ========== STELLENPROFIL KOMPAKT ==========
doc.add_heading('📊 Stellenprofil auf einen Blick', level=1)

table2 = doc.add_table(rows=10, cols=2, style='Table Grid')
table2.alignment = WD_TABLE_ALIGNMENT.CENTER
data2 = [
    ('Position', 'Key Account Manager Bauwesen (m/w/d)'),
    ('Vermittler', 'persona service AG & Co. KG (Recruiter)'),
    ('Endarbeitgeber', 'Noch unbekannt – KERNFRAGE!'),
    ('Standort', 'Düsseldorf, NRW (Vor Ort)'),
    ('Gehalt', '70.000 – 80.000 € / Jahr'),
    ('Arbeitszeit', 'Vollzeit'),
    ('Reisetätigkeit', 'Weltweit, regelmäßig (Flug/Bahn/Mietwagen)'),
    ('Team', 'Erfahrene Kollegin + 13 Niederlassungen'),
    ('Kontakt', 'Tel: 02351 7893111 · emden@persona.de'),
    ('Bewerbung', 'Über Website (vor 3 Tagen)'),
]
for i, (k, v) in enumerate(data2):
    row = table2.rows[i]
    row.cells[0].text = k
    row.cells[1].text = v
    for cell in row.cells:
        for p in cell.paragraphs:
            for r in p.runs:
                r.font.size = Pt(10)
    for r in row.cells[0].paragraphs[0].runs:
        r.bold = True
        r.font.color.rgb = WHITE
    set_cell_shading(row.cells[0], '1E3A5F')

# ========== AUFGABEN (KOMPAKT) ==========
doc.add_heading('🎯 Kern-Aufgaben (für dein Pitch)', level=1)
tasks = [
    ('Strategie & Akquise', 'Globale Firmenkunden (Industrie-/Gewerbebau) aufbauen, Projekte akquirieren, Marktanalysen, Präsentationen'),
    ('Netzwerk & Repräsentation', 'Internationales Netzwerk, Fachmessen, Branchenveranstaltungen'),
    ('Bestandskunden', 'Langfristige Beziehungen pflegen, vertrauensvoller Ansprechpartner'),
    ('Projekt-Support', 'Chancen/Risiken/Kosten/Nachtragskalkulation bewerten — dein QM-Hintergrund!'),
    ('Koordination', '13 Niederlassungen + externe Partner (Planer, Nachunternehmer, Kunden)'),
    ('Vertrieb & Reise', 'Globale Vertriebsaktivitäten (mit Kollegin), weltweite Reisetätigkeit'),
]
for cat, desc in tasks:
    p = doc.add_paragraph(style='List Bullet')
    add_run(p, f'{cat}: ', bold=True, color=DARK_BLUE)
    add_run(p, desc)

# ========== POTENZIELLE AUFTRAGGEBER (NEU!) ==========
doc.add_heading('🔍 Wer könnte der Auftraggeber sein? (Düsseldorf/NRW, Industrie-/Gewerbebau, 13 NL, international)', level=1)

p = doc.add_paragraph()
add_run(p, 'persona service vermittelt an einen Kunden. Typische Profile für „13 Niederlassungen, weltweit, Industrie-/Gewerbebau, Fassaden/Elemente“:', color=GRAY, size=Pt(10))

employers = [
    ('🥇 TOP-KANDIDATEN (passen zu deinem Fenster-/Fassaden-Hintergrund)', [
        'Schüco International KG (Bielefeld, NL in Düsseldorf) — Fassadensysteme, Aluminium, weltweit',
        'Reynaers Aluminium (Düsseldorf) — Fenster/Fassaden/Türen, international, Projektvertrieb',
        'Heroal / Profine / Aluprof / Wicona / Schücal — Systemgeber für Fenster/Fassaden',
        'Hueck / Raico / Jansen — Stahl-/Aluminium-Fassadensysteme',
        'Geze / Dormakaba / Assa Abloy — Türtechnik, Sicherheit, international',
        'Roto Frank / Siegenia / Winkhaus / Maco — Beschlagtechnik, Fenster/Türen',
    ]),
    ('🥈 GENERALUNTERNEHMER / BAUTRÄGER (Industrie-/Gewerbebau, viele NL)', [
        'Goldbeck (Bielefeld, NL Düsseldorf) — Systembau, Industrie-/Gewerbebau, 100+ NL',
        'Züblin / STRABAG (Köln/Düsseldorf) — Generalunternehmer, weltweit',
        'Hochtief / Bilfinger / Vinci / Porr — Großkonzerne, internationale Projekte',
        'Kramer Group / Büscher / Ten Brinke — Mittelständische Generalunternehmer',
    ]),
    ('🥉 METALLBAU / FASSADENBAUER (Projektvertrieb, internationale Objekte)', [
        'Wicona / Heroal Systempartner (große Metallbauer mit eigenen NL)',
        'Fassadenbau-Unternehmen: Permasteelisa, Gartner, Josef Gartner, Seele, Waagner-Biro',
        'Regionale Große: Hüller & Schütte, Kötter, etc.',
    ]),
]

for cat_title, items in employers:
    p = doc.add_paragraph()
    add_run(p, cat_title, bold=True, color=DARK_BLUE, size=Pt(11))
    for item in items:
        doc.add_paragraph(item, style='List Bullet')

p = doc.add_paragraph()
add_run(p, '💡 Tipp: ', bold=True, color=DARK_BLUE)
add_run(p, 'Frage persona service gezielt: „Handelt es sich um einen Systemgeber (Schüco, Reynaers, Heroal…), einen Generalunternehmer (Goldbeck, Züblin…) oder einen Fassadenbauer?“. Dein Fenster-/Türen-Hintergrund ist bei Systemgebern & Fassadenbauern ', bold=True)
add_run(p, 'Gold wert', bold=True, color=GREEN)
add_run(p, '.', bold=True)

# ========== FRAGEN KATEGORISIERT ==========
doc.add_heading('❓ Fragen, die DU stellen solltest (priorisiert)', level=1)

questions = [
    ('🔴 KRITISCH (Antwort entscheidet über Weiterverfolgung)', [
        '1. Wer ist der Auftraggeber? (Name, Branche, Größe, Standorte)',
        '2. Wie hoch ist das tatsächliche Gehaltspaket (Fixum + Variable + Auto + Benefits)? Ist 90k+ verhandelbar?',
        '3. Wie ist die Regelung zu Homeoffice / Remote / Wochenendpendeln ab Ostfriesland?',
        '4. Wie viel Reiseanteil konkret (Tage/Monat, Regionen, Flug/Bahn/Auto)?',
    ]),
    ('🟡 WICHTIG (für Passung & Erwartung)', [
        '5. An wen berichte ich (Geschäftsführung, Vertriebsleitung, Techn. Leitung)?',
        '6. Wie sieht die Einarbeitung aus (Buddy, Schulungen, erste Projekte)?',
        '7. Was sind die Top-3-Ziele für die ersten 6–12 Monate?',
        '8. Warum ist die Position frei (Neu / Nachbesetzung / Wachstum)?',
        '9. Wie ist das Team aufgestellt — mit welcher Kollegin arbeite ich?',
        '10. Welche Software wird genutzt (CRM, Kalkulation, Projektmanagement)?',
    ]),
    ('🟢 NICE TO KNOW', [
        '11. Gibt es einen Dienstwagen oder nur Fahrtkostenzuschuss?',
        '12. Wie viele Urlaubstage konkret?',
        '13. Wie läuft der Prozess weiter — wann Gespräch beim Auftraggeber?',
        '14. Welche Zielkunden / Märkte bearbeitet der Auftraggeber aktuell?',
    ]),
]

for cat_title, items in questions:
    p = doc.add_paragraph()
    add_run(p, cat_title, bold=True, color=DARK_BLUE, size=Pt(11))
    for item in items:
        p = doc.add_paragraph(style='List Bullet')
        p.text = item

# ========== DEIN PITCH / TALKING POINTS ==========
doc.add_heading('🗣️ Dein Pitch fürs Gespräch (STAR-Beispiele vorbereiten)', level=1)

pitches = [
    ('🎯 „Warum ich trotz fehlendem Studium passe“',
     'Meister/Techniker = NQR 6 (Bachelor-Niveau). 31 Jahre Praxis schlagen Theorie. Ich kenne Baustelle, Planung, Kalkulation, Normen, Zertifizierung, Kunden aus dem Effeff.'),
    ('🎯 „Vertriebserfahrung – technisch, nicht klassisch“',
     'Kein Kaltakquise-Telefonat, aber: Technischer Vertrieb bei Großprojekten (Angebote, Präsentationen, Verhandlungen, Nachtragsmanagement, Key-Account-Betreuung). Ich verkaufe Lösungen, keine Produkte.'),
    ('🎯 „Mein Fenster-/Fassaden-Hintergrund = Ihr Vorteil“',
     'Kenne Systemgeber (Schüco, Reynaers, Heroal…), Metallbauer, Planer, Zertifizierungen (CE, ISO, Passivhaus). Spreche die Sprache der Entscheider in der Fassade.'),
    ('🎯 „Projektleitung & QM = Risiko minimieren“',
     'Nachtragskalkulation, Chancen/Risiken, Kostensteuerung — das ist mein Daily Business seit 15+ Jahren. Ich schütze Marge und Termine.'),
    ('🎯 „Führung & Interkulturell“',
     'Teams bis 60 geführt, internationale Normen/Audits, Lieferanten/ Kunden weltweit. Verhandlungsgeschick täglich im Einsatz.'),
    ('🎯 „Reise & Standort“',
     'Wochenendpendeln mache ich bereits (Meyer Werft). Weltweite Reisen: ja, wenn Zweck & Planung stimmen. Homeoffice-Anteil für Fokusarbeit wichtig.'),
    ('🎯 „Gehalt“',
     'Marktwert für techn. Key Account mit Projektleitung + Führung: 90–110k. 70–80k ist Einstiegsniveau. Bei passendem Paket (Auto, Variable, Benefits) flexibel, aber transparent.'),
]

for title, text in pitches:
    p = doc.add_paragraph()
    add_run(p, title, bold=True, color=DARK_BLUE)
    add_run(p, f'\n   {text}', color=GRAY)

# ========== STRATEGIE FÜR 14 UHR ==========
doc.add_heading('💡 Strategie & Checkliste für 14 Uhr', level=1)

checks = [
    ('VOR dem Gespräch', [
        '☐  persona service anrufen (02351 7893111) – kurz bestätigen, Rapport aufbauen',
        '☐  Englischen Satz bereitliegen: "I have extensive experience in project management and technical sales in the facade and window industry."',
        '☐  Gehaltsvorstellung: 90k+ Fixum + Variable + Dienstwagen kommunizieren',
        '☐  Standort: „Wochenendpendeln OK, Homeoffice 1–2 Tage/Woche gewünscht“',
        '☐  Fragen ausgedruckt/auf Tablet bereit (s.o.)',
    ]),
    ('WÄHREND des Gesprächs', [
        '☐  Aktiv zuhören, Notizen machen',
        '☐  Auftraggeber-Name erfragen (nicht locker lassen!)',
        '☐  STAR-Beispiele parat haben (Projekt, Herausforderung, Aktion, Ergebnis)',
        '☐  Englisch kurz demonstrieren',
        '☐  Sympathie & Professionalität ausstrahlen — persona service will dich verkaufen!',
    ]),
    ('NACH dem Gespräch', [
        '☐  Dankes-Mail an persona service (bis 17 Uhr)',
        '☐  Falls Auftraggeber-Name genannt: sofort recherchieren (Website, LinkedIn, News, Xing)',
        '☐  Nächste Schritte & Timeline klären',
    ]),
]

for cat, items in checks:
    p = doc.add_paragraph()
    add_run(p, cat, bold=True, color=DARK_BLUE, size=Pt(11))
    for item in items:
        doc.add_paragraph(item, style='List Bullet')

# ========== QUELLEN ==========
doc.add_heading('🔗 Quellen', level=1)
links = [
    ('persona.de – Originalanzeige', 'https://www.persona.de/jobs/key-account-manager-bauwesen-m-w-d-duesseldorf/5fdd6170-25bc-4ba6-844e-8005d7c705d1'),
    ('LinkedIn-Stellenanzeige', 'https://de.linkedin.com/jobs/view/key-account-manager-bauwesen-m-w-d-at-persona-service-4494104159'),
    ('Jooble-Eintrag', 'https://de.jooble.org/jdp/-3103561948177462548/Key-Account-Manager-Bauwesen-(m%2Fw%2Fd)-D%C3%BCsseldorf'),
]
for name, url in links:
    p = doc.add_paragraph(style='List Bullet')
    add_run(p, name, color=DARK_BLUE, bold=True)
    add_run(p, f' – {url}', color=GRAY, size=Pt(9))

# ========== FOOTER ==========
doc.add_paragraph()
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_run(p, f'Version 2.0 — Erstellt am {datetime.date.today().strftime("%d.%m.%Y")} · Interview: 01.12.2026, 14:00 Uhr', size=Pt(9), color=GRAY)
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_run(p, 'Profil: Thomas Gerdes — Tischlermeister, Holztechniker, 31 J. Exp., QM/Prozess/Führung, Fenster/Türen/Fassade', size=Pt(9), color=GRAY)
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_run(p, 'Viel Erfolg! 🍀', size=Pt(11), bold=True, color=DARK_BLUE)

# ========== SAVE ==========
output_path = r'C:\Users\Thomas\Desktop\CLAUDE CODE\JOBSUCHE\Interview-Vorbereitung_Key_Account_Manager_Bauwesen_v2.docx'
doc.save(output_path)
print(f'Gespeichert: {output_path}')