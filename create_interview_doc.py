# -*- coding: utf-8 -*-
"""Erstellt eine Word-Datei mit der Interview-Vorbereitung."""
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
style.paragraph_format.space_after = Pt(6)
style.paragraph_format.line_spacing = 1.15

# Helper: cell shading
def set_cell_shading(cell, color):
    shading = OxmlElement('w:shd')
    shading.set(qn('w:fill'), color)
    shading.set(qn('w:val'), 'clear')
    cell._tc.get_or_add_tcPr().append(shading)

# ---------- TITLE ----------
title = doc.add_heading('Interview-Vorbereitung', level=0)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
subtitle = doc.add_paragraph()
subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = subtitle.add_run('Key Account Manager Bauwesen (m/w/d)')
run.font.size = Pt(14)
run.font.color.rgb = RGBColor(0x1E, 0x3A, 0x5F)
run.bold = False

# ---------- CRITICAL BOX ----------
p = doc.add_paragraph()
p.style = 'Intense Quote'
run = p.add_run('⚠️ WICHTIGSTER HINWEIS: ')
run.bold = True
run.font.color.rgb = RGBColor(0xC0, 0x39, 0x2B)
run = p.add_run(
    'persona service ist eine Personalberatung/Recruiter (seit 1967), '
    'nicht der Endarbeitgeber. Du wirst an einen Kunden im Industrie-/Gewerbebau '
    'vermittelt. Das Interview morgen (14 Uhr) ist vermutlich mit persona service – '
    'die bereiten dich auf das Gespräch beim Auftraggeber vor. Frag aktiv danach!'
)
run.bold = True

# ---------- STELLENPROFIL ----------
doc.add_heading('📊 Stellenprofil auf einen Blick', level=1)

table = doc.add_table(rows=10, cols=2, style='Table Grid')
table.alignment = WD_TABLE_ALIGNMENT.CENTER
data = [
    ('Position', 'Key Account Manager Bauwesen (m/w/d)'),
    ('Vermittler', 'persona service AG & Co. KG'),
    ('Endarbeitgeber', 'Noch unbekannt – Kernfrage für morgen!'),
    ('Standort', 'Düsseldorf, Nordrhein-Westfalen (Vor Ort)'),
    ('Gehalt', '70.000 – 80.000 € / Jahr'),
    ('Arbeitszeit', 'Vollzeit'),
    ('Reisetätigkeit', 'Weltweit, regelmäßig (Flug/Bahn/Mietwagen)'),
    ('Team', 'Enge Zusammenarbeit mit erfahrener Kollegin + 13 Niederlassungen'),
    ('Kontakt', 'Tel: 02351 7893111 · E-Mail: emden@persona.de'),
    ('Bewerbungsstatus', 'Über Website beworben (vor 3 Tagen)'),
]
for i, (key, val) in enumerate(data):
    row = table.rows[i]
    row.cells[0].text = key
    row.cells[1].text = val
    for cell in row.cells:
        for paragraph in cell.paragraphs:
            paragraph.style = doc.styles['Normal']
            for run in paragraph.runs:
                run.font.size = Pt(10)
    for run in row.cells[0].paragraphs[0].runs:
        run.bold = True
    set_cell_shading(row.cells[0], '1E3A5F')
    for run in row.cells[0].paragraphs[0].runs:
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

# ---------- AUFGABEN ----------
doc.add_heading('🎯 Deine Kern-Aufgaben', level=1)
tasks = [
    'Strategischer Aufbau & Pflege enger Geschäftsbeziehungen zu globalen Firmenkunden im anspruchsvollen Industrie- und Gewerbebau',
    'Globale Akquise lukrativer Bauprojekte, Marktanalysen, professionelle Unternehmenspräsentationen bei potenziellen Neukunden',
    'Internationales Netzwerk aufbauen, das Unternehmen auf globalen Fachmessen & Branchenveranstaltungen vertreten',
    'Ganzheitliche Betreuung & aktive Pflege langfristiger, vertrauensvoller Beziehungen zu bestehenden Firmenkunden',
    'Projektmanagement unterstützen: Chancen, Risiken, Kostensteigerungen, Nachtragskalkulation identifizieren & bewerten',
    'Länderübergreifende Koordination mit 13 Niederlassungen & externen Beteiligten (Planende, Nachunternehmer, Kunden)',
    'Globale Vertriebsaktivitäten verantworten (gemeinsam mit erfahrener Kollegin) – verbunden mit weltweiter Reisetätigkeit',
]
for task in tasks:
    p = doc.add_paragraph(style='List Number')
    p.text = task
    for run in p.runs:
        run.font.size = Pt(11)

# ---------- ANFORDERUNGEN ----------
doc.add_heading('✅ Anforderungsprofil – Was sie suchen', level=1)

doc.add_heading('Fachlich', level=2)
fachlich = [
    '🎓 Abgeschlossenes Studium: Bauingenieurwesen, Architektur oder Wirtschaftsingenieurwesen Bau',
    '💼 Fundierte Berufserfahrung als Bau- oder Projektleiter (m/w/d)',
    '💼 Erste nachweisbare Vertriebserfahrung in der Baubranche oder Architektur',
    '💻 Sichere Kenntnisse in Software für Projektkalkulation & Kundenverwaltung (internationales Bauumfeld)',
]
for item in fachlich:
    doc.add_paragraph(item, style='List Bullet')

doc.add_heading('Sprachlich', level=2)
sprachlich = [
    '🗣️ Deutsch: exzellent',
    '🗣️ Englisch: verhandlungssicher, min. C1 in Wort & Schrift',
]
for item in sprachlich:
    doc.add_paragraph(item, style='List Bullet')

doc.add_heading('Persönlich / Soft Skills', level=2)
soft = [
    '🤝 Hohes Verhandlungsgeschick & interkulturelle Kompetenz',
    '✈️ Ausgeprägte Reisebereitschaft für weltweite Dienstreisen',
    '🛂 Gültige Arbeitserlaubnis + fester Wohnsitz in Deutschland',
    '📊 Kommunikationsstark, strukturiert, zielorientiert, teamfähig in dynamischem internationalen Projektumfeld',
]
for item in soft:
    doc.add_paragraph(item, style='List Bullet')

# ---------- BENEFITS ----------
doc.add_heading('🎁 Benefits & Zusatzleistungen', level=1)

doc.add_heading('Vom Arbeitgeber (Auftraggeber)', level=2)
benefits_ag = [
    'Betriebliche Altersversorgung, Gruppenunfallversicherung, vermögenswirksame Leistungen',
    'Überdurchschnittlich viele Urlaubstage + fairer Zeitausgleich',
    'Flexible Arbeitszeiten mit Gleitzeit & Homeoffice',
    'Finanzielle Fahrtkostenzuschüsse + exklusive digitale Mitarbeiterrabatte',
    'Langfristige Karriereperspektiven & individuelle Weiterbildungsmöglichkeiten',
    'Moderne Büroausstattung inkl. kostenlose Getränke & Obst',
    'Internationale Zusammenarbeit & regelmäßige Teamevents',
]
for item in benefits_ag:
    doc.add_paragraph(item, style='List Bullet')

doc.add_heading('Über persona service (für dich als Kandidat)', level=2)
benefits_ps = [
    '🎯 Intensive Vorbereitung auf das Vorstellungsgespräch beim Auftraggeber',
    '💶 50 € monatlich Mobilitätszuschuss (z. B. Deutschlandticket)',
    '💰 Prämien + Urlaubs-/Weihnachtsgeld + attraktive Branchenzuschläge',
    '👨‍👩‍👧‍👦 Kostenlose Nachhilfe für Kinder (Ubimaster)',
    '🛍️ Shopping-Rabatte über Corporate Benefits',
    '🤝 Exzellente persönliche Betreuung & regelmäßige Feedbackgespräche',
    '📚 Vielfältige Weiterbildungsmöglichkeiten',
]
for item in benefits_ps:
    doc.add_paragraph(item, style='List Bullet')

# ---------- FRAGEN ----------
doc.add_heading('❓ Fragen, die DU morgen stellen solltest', level=1)

categories = [
    ('🔍 Über die Position / den Endarbeitgeber (WICHTIGSTE FRAGEN)', [
        ('1.', 'Welches Unternehmen ist der Auftraggeber? (Kernfrage – ohne Namen kannst du dich nicht gezielt vorbereiten)'),
        ('2.', 'Wie ist die Stelle dort eingeordnet – berichte ich an die Geschäftsführung oder Vertriebsleitung?'),
        ('3.', 'Wie sieht ein typischer Arbeitstag / eine typische Woche aus (Büro vs. unterwegs)?'),
        ('4.', 'Wie hoch ist die Reisetätigkeit konkret (Tage/Monat, Zielregionen)?'),
        ('5.', 'Wie ist das Team aufgebaut – mit welcher Kollegin arbeite ich zusammen?'),
        ('6.', 'Was sind die größten Herausforderungen in den ersten 6–12 Monaten?'),
        ('7.', 'Woran wird Erfolg gemessen (Ziele/KPIs im ersten Jahr)?'),
    ]),
    ('⚖️ Zur Erwartung / Passung', [
        ('8.', 'Sie suchen Projektleiter- UND Vertriebserfahrung – was ist wichtiger, falls nicht alles zu 100 % passt?'),
        ('9.', 'Wie sieht die Einarbeitung aus?'),
        ('10.', 'Warum ist die Position frei (neu geschaffen / Nachbesetzung)?'),
    ]),
    ('💰 Zu Konditionen', [
        ('11.', 'Wie flexibel ist der Gehaltsrahmen 70–80 k€ – gibt es variable Vergütung/Boni?'),
        ('12.', 'Gibt es einen Dienstwagen oder nur Fahrtkostenzuschüsse?'),
        ('13.', 'Wie viele Urlaubstage konkret?'),
    ]),
    ('📋 Zum Prozess', [
        ('14.', 'Wie geht es nach dem Gespräch weiter – wann findet das Gespräch beim Auftraggeber statt?'),
        ('15.', 'Was ist der Zeitplan bis zur Entscheidung?'),
    ]),
]

for cat_title, questions in categories:
    p = doc.add_paragraph()
    run = p.add_run(cat_title)
    run.bold = True
    run.font.size = Pt(12)
    run.font.color.rgb = RGBColor(0x1E, 0x3A, 0x5F)
    for num, q in questions:
        p = doc.add_paragraph(style='List Bullet')
        run = p.add_run(f'{num} ')
        run.bold = True
        p.add_run(q)

# ---------- STRATEGIE ----------
doc.add_heading('💡 Strategie & Talking Points für 14 Uhr', level=1)
strategie = [
    'Ehrlich zur Lücke: Falls Vertriebserfahrung fehlt → betone Projektleiter-Erfahrung + Lernbereitschaft + deine Menschenkenntnis im Kundenkontakt.',
    'Reisebereitschaft klar bejahen – du hast morgen Interview, also passt der Wohnort.',
    'Englisch C1 kurz demonstrieren (ein Satz auf Englisch einbauen).',
    'persona service will dich verkaufen – gib ihnen gute Argumente, warum du zum (noch unbekannten) Kunden passt.',
    'Frag aktiv nach dem Auftraggeber – zeigt echtes Interesse & Professionalität.',
    'Gehaltsrahmen kennen (70–80k) – realistisch verhandeln, variable Anteile erfragen.',
]
for item in strategie:
    doc.add_paragraph(item, style='List Bullet')

# ---------- QUELLEN ----------
doc.add_heading('🔗 Quellen & Links', level=1)
links = [
    ('persona.de – Originalanzeige', 'https://www.persona.de/jobs/key-account-manager-bauwesen-m-w-d-duesseldorf/5fdd6170-25bc-4ba6-844e-8005d7c705d1'),
    ('LinkedIn-Stellenanzeige', 'https://de.linkedin.com/jobs/view/key-account-manager-bauwesen-m-w-d-at-persona-service-4494104159'),
    ('Jooble-Eintrag', 'https://de.jooble.org/jdp/-3103561948177462548/Key-Account-Manager-Bauwesen-(m%2Fw%2Fd)-D%C3%BCsseldorf'),
]
for name, url in links:
    p = doc.add_paragraph(style='List Bullet')
    run = p.add_run(name)
    run.font.color.rgb = RGBColor(0x1E, 0x3A, 0x5F)
    run.underline = True
    p.add_run(f' – {url}').font.color.rgb = RGBColor(0x88, 0x88, 0x88)

# ---------- FOOTER ----------
doc.add_paragraph()
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run(f'Erstellt am {datetime.date.today().strftime("%d.%m.%Y")} · Interview: 01.12.2026, 14:00 Uhr · Viel Erfolg! 🍀')
run.font.size = Pt(9)
run.font.color.rgb = RGBColor(0x88, 0x88, 0x88)
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run('Tipp: Datei in Word öffnen für letzte Notizen vor dem Interview.')
run.font.size = Pt(9)
run.font.color.rgb = RGBColor(0x88, 0x88, 0x88)

# ---------- SAVE ----------
output_path = r'C:\Users\Thomas\Desktop\CLAUDE CODE\Interview-Vorbereitung_Key_Account_Manager_Bauwesen.docx'
doc.save(output_path)
print(f'Gespeichert: {output_path}')