import docx
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

doc = docx.Document()

# Page setup
for section in doc.sections:
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.left_margin = Cm(2.2)
    section.right_margin = Cm(2.2)

# Colors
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

# Styles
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

def add_callout(doc, label, text, bg=LIGHT_BG, border_color='1B3A5C', label_color=DARK_BLUE):
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    style_table(table, border_color)
    cell = table.rows[0].cells[0]
    set_cell_bg(cell, bg.replace('#','') if bg.startswith('#') else bg)
    cell.text = ''
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.15
    run = p.add_run(label + ': ')
    run.bold = True
    run.font.size = Pt(10)
    run.font.color.rgb = label_color
    run.font.name = 'Calibri'
    run2 = p.add_run(text)
    run2.font.size = Pt(10)
    run2.font.color.rgb = TEXT
    run2.font.name = 'Calibri'
    doc.add_paragraph().paragraph_format.space_after = Pt(2)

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
run = p.add_run('VERFÜGBARE SKILLS & AGENTS')
run.font.size = Pt(22)
run.font.bold = True
run.font.color.rgb = WHITE
run.font.name = 'Calibri'

doc.add_paragraph()

meta = doc.add_paragraph()
meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = meta.add_run('Stand: 01.12.2026  |  Projekt: CLAUDE CODE  |  Thomas Gerdes')
run.font.size = Pt(10)
run.font.color.rgb = MUTED
run.font.name = 'Calibri'

doc.add_paragraph()

# ============ 1. USER-INVOKABLE SKILLS (Slash Commands) ============
doc.add_heading('1. Benutzer-aufrufbare Skills (Slash-Commands)', level=1)
p = doc.add_paragraph('Diese Skills werden per `/skill-name` oder `Skill`-Tool aufgerufen. Sie sind im Projekt unter `.claude/skills/` oder global verfügbar.')
p.runs[0].font.size = Pt(10)
p.runs[0].font.color.rgb = MUTED

skills = [
    ('/anschreiben', 'Erstellt individuelles, ATS-optimiertes Anschreiben als Word + Markdown für eine konkrete Stelle',
     '`/anschreiben <URL> [--firma "Name"]`', 'Bewerbung'),
    ('/interview-prep', 'Erstellt Interview-Vorbereitung als Word-Doc: Profil-Abgleich, potenzielle Arbeitgeber, Fragen-Katalog',
     '`/interview-prep <URL>`', 'Bewerbung'),
    ('/lebenslauf', 'Erstellt/aktualisiert ATS-optimierten Master-Lebenslauf und maßgeschneiderte Varianten',
     '`/lebenslauf [--variante "URL"]`', 'Bewerbung'),
    ('/wochenueberblick', 'Erstellt Wochenübersicht aller Termine/Bewerbungen als Markdown/Word',
     '`/wochenueberblick [--kw 48]`', 'Bewerbung'),
    ('/dataviz', 'Erstellt Charts, Graphen, Dashboards, Visualisierungen (HTML/React Artifacts, SVG, Plotly, Matplotlib, D3)',
     'Automatisch bei "chart", "graph", "visualization"', 'Daten'),
    ('/artifact-design', 'Design-Guidance für Artifacts (HTML-Seiten) – lädt vor jedem Artifact-Erstellen',
     'Intern, vor Artifact-Erstellung', 'Artifacts'),
    ('/artifact-diagramming', 'Diagramm-Know-how für Artifacts – wann/wie Diagramme sinnvoll einsetzen',
     'Intern, bei Diagrammen in Artifacts', 'Artifacts'),
    ('/update-config', 'Konfiguriert Claude Code via settings.json (Permissions, Hooks, Env-Vars, Model, Theme)',
     '`/update-config` oder Beschreibe Änderung', 'Config'),
    ('/keybindings-help', 'Hilfe zu Tastenkürzel-Anpassung (keybindings.json, Chords, Rebinding)',
     'Bei Fragen zu Shortcuts', 'Config'),
    ('/code-review', 'Review von Diff/PR/Branch auf Bugs, Cleanups, CLAUDE.md-Regeln (Effort: low|medium|high|xhigh|max)',
     '`/code-review [--level medium] [target]`', 'Code'),
    ('/simplify', 'Vereinfacht Code: Wiederverwendung, Effizienz, Altitude-Cleanups (keine Bug-Suche)',
     '`/simplify [target]`', 'Code'),
    ('/ship', 'Commit + Push + PR erstellen, CI watchen, fixen bis Merge (nicht selbst mergen)',
     '`/ship` (nur User tippt)', 'Git'),
    ('/steward', 'Offenen PR überwachen: CI-Failures, Konflikte, Review-Kommentare bis Merge/Close (max 7 Tage)',
     '`/steward` (nur User tippt)', 'Git'),
    ('/fewer-permission-prompts', 'Transcripts scannen → Allowlist für read-only Tools in .claude/settings.json',
     '`/fewer-permission-prompts`', 'Config'),
    ('/claude-approvals', 'Hilfe zu Approvals-Policy (.claude/approvals.yml) & Custom Classifiers',
     'Vor Erstellung/Änderung von approvals.yml', 'Config'),
    ('/loop', 'Prompt/Slash-Command rekurrent ausführen (Intervall oder selbst-getaktet)',
     '`/loop 5m /foo` oder `/loop` für dynamisch', 'Automation'),
    ('/claude-api', 'Referenz: Claude API / Anthropic SDK (Models, Pricing, Params, Streaming, Tool Use, MCP)',
     'Bei API-Fragen', 'Reference'),
    ('/workflow-authoring', 'Referenz: Workflow-Scripts schreiben (agent(), parallel(), pipeline(), phase(), Ultracode)',
     'Vor Workflow-Erstellung', 'Workflows'),
    ('/run', 'App starten/screenshoten um Change zu verifizieren (CLI, Server, TUI, Electron, Browser)',
     '`/run` oder Beschreibe was zu tun', 'Dev'),
    ('/plugin-authoring', 'Mods für Claude Interface erstellen (Themes, Panels, Slash-Commands, Hooks, Statusline)',
     'Bei Mod-Entwicklung', 'Dev'),
    ('/init', 'Neue CLAUDE.md mit Codebase-Dokumentation initialisieren',
     '`/init` in neuem Projekt', 'Setup'),
    ('/security-review', 'Security Review der pending Changes auf aktuellem Branch',
     '`/security-review`', 'Security'),
]

table = doc.add_table(rows=len(skills)+1, cols=4, style='Table Grid')
table.alignment = WD_TABLE_ALIGNMENT.CENTER
style_table(table)
add_header_row(table, ['Befehl', 'Beschreibung', 'Syntax / Aufruf', 'Kategorie'], [2.8, 6.5, 4.0, 2.5])

for i, (cmd, desc, syntax, cat) in enumerate(skills):
    row = table.rows[i+1]
    set_cell(row.cells[0], cmd, bold=True, size=Pt(9), color=DARK_BLUE)
    set_cell(row.cells[1], desc, size=Pt(9))
    set_cell(row.cells[2], syntax, size=Pt(8.5), color=MED_BLUE)
    set_cell(row.cells[3], cat, size=Pt(9), align=WD_ALIGN_PARAGRAPH.CENTER, bg=LIGHT_BG if i%2==0 else None)
    if i % 2 == 1:
        for c in [row.cells[0], row.cells[1], row.cells[2]]:
            set_cell_bg(c, LIGHT_BG)

doc.add_paragraph()

# ============ 2. AGENT TYPES ============
doc.add_heading('2. Agent-Typen (für Agent-Tool / Subagents)', level=1)
p = doc.add_paragraph('Diese Agent-Typen stehen für das `Agent`-Tool zur Verfügung. Jeder hat spezialisierte Tools & Fokus.')
p.runs[0].font.size = Pt(10)
p.runs[0].font.color.rgb = MUTED

agents = [
    ('claude', 'Catch-all für beliebige Tasks, die in keine spezifischere Kategorie fallen. Voller Tool-Zugriff.', 'Allrounder'),
    ('claude-code-guide', 'Fragen zu: Claude Code CLI, Agent SDK, API, Claude Tag (Slack), Plugin Eval, /skill-doctor', 'Dokumentation / Help'),
    ('Explore', 'Read-only Breitensuche über viele Dateis/Dirs/Naming-Conventions. Liefert Conclusions, keine File-Dumps.', 'Recherche / Exploration'),
    ('general-purpose', 'Komplexe Recherche, Code-Suche, Multi-Step Tasks. Voller Tool-Zugriff. Standard für Delegation.', 'Allrounder / Delegation'),
    ('Plan', 'Software-Architekt: Implementierungspläne, kritische Files identifizieren, Trade-offs abwägen. Kein Write/Edit.', 'Planung / Architektur'),
    ('statusline-setup', 'Statusline-Konfiguration (settings.json) einrichten.',
     'Config'),
]

table = doc.add_table(rows=len(agents)+1, cols=3, style='Table Grid')
table.alignment = WD_TABLE_ALIGNMENT.CENTER
style_table(table)
add_header_row(table, ['Agent-Type', 'Beschreibung / Fokus', 'Typischer Einsatz'], [2.5, 9.5, 4.0])

for i, (name, desc, use) in enumerate(agents):
    row = table.rows[i+1]
    set_cell(row.cells[0], name, bold=True, size=Pt(9.5), color=DARK_BLUE)
    set_cell(row.cells[1], desc, size=Pt(9))
    set_cell(row.cells[2], use, size=Pt(9), align=WD_ALIGN_PARAGRAPH.CENTER, bg=LIGHT_BG if i%2==0 else None)
    if i % 2 == 1:
        for c in [row.cells[0], row.cells[1]]:
            set_cell_bg(c, LIGHT_BG)

doc.add_paragraph()

# ============ 3. BUILT-IN CLI COMMANDS ============
doc.add_heading('3. Eingebaute CLI-Befehle (keine Skills)', level=1)
p = doc.add_paragraph('Diese Befehle sind Teil von Claude Code selbst, keine Skills.')
p.runs[0].font.size = Pt(10)
p.runs[0].font.color.rgb = MUTED

cli_cmds = [
    ('/help', 'Hilfe & Übersicht aller Befehle'),
    ('/clear', 'Conversation zurücksetzen (Context löschen)'),
    ('/config', 'Einstellungen ändern (Theme, Model, Permissions, etc.)'),
    ('/cost', 'Token-Kosten der aktuellen Session anzeigen'),
    ('/doctor', 'Health-Check der Installation'),
    ('/login', 'Anmelden / Account wechseln'),
    ('/logout', 'Abmelden'),
    ('/mcp', 'MCP-Server verwalten'),
    ('/permissions', 'Berechtigungen anzeigen/ändern'),
    ('/status', 'Session-Status anzeigen'),
    ('/artifacts', 'Eigene Artifacts auflisten/öffnen'),
    ('/workflows', 'Workflows auflisten/anzeigen'),
    ('/skills', 'Verfügbare Skills auflisten'),
    ('/agents', 'Verfügbare Agent-Typen auflisten'),
    ('/memory', 'Memory-Dateien verwalten'),
    ('/git', 'Git-Shortcuts (commit, push, branch, etc.)'),
]

table = doc.add_table(rows=len(cli_cmds)+1, cols=2, style='Table Grid')
table.alignment = WD_TABLE_ALIGNMENT.CENTER
style_table(table)
add_header_row(table, ['Befehl', 'Funktion'], [2.5, 13.5])

for i, (cmd, desc) in enumerate(cli_cmds):
    row = table.rows[i+1]
    set_cell(row.cells[0], cmd, bold=True, size=Pt(9.5), color=DARK_BLUE)
    set_cell(row.cells[1], desc, size=Pt(9.5))
    if i % 2 == 1:
        for c in row.cells:
            set_cell_bg(c, LIGHT_BG)

doc.add_paragraph()

# ============ 4. PROJECT-SPECIFIC SKILLS (aus CLAUDE.md) ============
doc.add_heading('4. Projektspezifische Skills (aus CLAUDE.md definiert)', level=1)
p = doc.add_paragraph('Diese 4 Skills sind im Projekt-CLAUDE.md als Haupt-Workflows für das Bewerbungsmanagement definiert.')
p.runs[0].font.size = Pt(10)
p.runs[0].font.color.rgb = MUTED

proj_skills = [
    ('/interview-prep <URL>', 'Interview-Vorbereitung als Word (Profil-Abgleich, Fragen, Pitch)',
     'JOBSUCHE/Interview-Vorbereitung/', 'Vorbereitung auf Persona-Interview 01.12.'),
    ('/anschreiben <URL> [--firma "Name"]', 'Individuelles Anschreiben (Word + MD)',
     'EINSTELLUNGEN/Anschreiben/', 'Bewerbung auf konkrete Stelle'),
    ('/lebenslauf [--variante "URL"]', 'Master-/Varianten-Lebenslauf (ATS-optimiert)',
     'EINSTELLUNGEN/Lebenslauf/', 'Master + Varianten pflegen'),
    ('/wochenueberblick [--kw 48]', 'Wochenübersicht Termine/Bewerbungen',
     'JOBSUCHE/Termine/', 'Wöchentlicher Überblick'),
]

table = doc.add_table(rows=len(proj_skills)+1, cols=4, style='Table Grid')
table.alignment = WD_TABLE_ALIGNMENT.CENTER
style_table(table)
add_header_row(table, ['Befehl', 'Output', 'Ablageort', 'Beispiel'], [3.5, 4.0, 3.5, 5.0])

for i, (cmd, out, loc, ex) in enumerate(proj_skills):
    row = table.rows[i+1]
    set_cell(row.cells[0], cmd, bold=True, size=Pt(9), color=DARK_BLUE)
    set_cell(row.cells[1], out, size=Pt(9))
    set_cell(row.cells[2], loc, size=Pt(9))
    set_cell(row.cells[3], ex, size=Pt(9), color=MED_BLUE)
    if i % 2 == 1:
        for c in row.cells:
            set_cell_bg(c, LIGHT_BG)

doc.add_paragraph()

# ============ 5. KEYBOARD SHORTCUTS (WICHTIGSTE) ============
doc.add_heading('5. Wichtigste Tastenkürzel (VS Code / Terminal)', level=1)

shortcuts = [
    ('Ctrl+`', 'Terminal ein-/ausblenden'),
    ('Ctrl+Shift+P', 'Command Palette'),
    ('Ctrl+P', 'Quick Open (Datei suchen)'),
    ('Ctrl+Shift+F', 'Global Search (Inhalt suchen)'),
    ('Ctrl+K, Ctrl+S', 'Keyboard Shortcuts öffnen'),
    ('Ctrl+/', 'Zeile auskommentieren'),
    ('Alt+Shift+↓/↑', 'Zeile duplizieren'),
    ('Alt+↓/↑', 'Zeile verschieben'),
    ('F12', 'Go to Definition'),
    ('Alt+F12', 'Peek Definition'),
    ('Ctrl+K, Ctrl+F', 'Format Document'),
    ('Ctrl+S', 'Speichern (Format on Save aktiv)'),
    ('Ctrl+Shift+Z', 'Redo'),
    ('Ctrl+Z', 'Undo'),
]

table = doc.add_table(rows=len(shortcuts)+1, cols=2, style='Table Grid')
table.alignment = WD_TABLE_ALIGNMENT.CENTER
style_table(table)
add_header_row(table, ['Shortcut', 'Aktion'], [3.5, 12.5])

for i, (sc, action) in enumerate(shortcuts):
    row = table.rows[i+1]
    set_cell(row.cells[0], sc, bold=True, size=Pt(9.5), color=DARK_BLUE, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell(row.cells[1], action, size=Pt(9.5))
    if i % 2 == 1:
        for c in row.cells:
            set_cell_bg(c, LIGHT_BG)

doc.add_paragraph()

# ============ 6. QUICK REFERENCE CARD ============
doc.add_heading('6. Quick-Reference Card (zum Ausdrucken)', level=1)

add_callout(doc, 'Tägliche Workflows', '1. `/wochenueberblick` → Wochenplan prüfen\n2. `/interview-prep <URL>` → Vor Interview\n3. `/anschreiben <URL>` → Bei passender Stelle\n4. `/lebenslauf` → Master pflegen / Variante erstellen\n5. `/code-review` → Vor Commit/PR\n6. `/ship` → Wenn PR bereit (nur User tippt!)', bg='E3F2D4', border_color='27AE60', label_color=SUCCESS)

add_callout(doc, 'Config & Setup', '/update-config → Permissions, Hooks, Env, Model\n/keybindings-help → Shortcuts anpassen\n/fewer-permission-prompts → Allowlist bauen\n/init → Neues Projekt dokumentieren', bg='FDF2E9', border_color='E67E22', label_color=WARNING)

add_callout(doc, 'Debug & Help', '/help → Alles anzeigen\n/doctor → Health Check\n/cost → Token-Kosten\n/skills → Skills auflisten\n/agents → Agent-Typen auflisten', bg='E8EEF4', border_color='1B3A5C', label_color=DARK_BLUE)

add_callout(doc, 'WICHTIG: /ship & /steward', 'Diese Befehle darf NUR der User selbst tippen (nicht Claude). Sie starten Background-Prozesse die Commits/PR/CI managen.', bg='FADBD8', border_color='C0392B', label_color=ACCENT)

# Footer
doc.add_paragraph()
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run('─' * 60)
run.font.size = Pt(8)
run.font.color.rgb = MUTED

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run('Erstellt am 01.12.2026 für Thomas Gerdes – CLAUDE CODE Projekt')
run.font.size = Pt(9)
run.font.italic = True
run.font.color.rgb = MUTED
run.font.name = 'Calibri'

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run('Datei: EINSTELLUNGEN/Scripts/skills_overview.docx')
run.font.size = Pt(9)
run.font.italic = True
run.font.color.rgb = MUTED
run.font.name = 'Calibri'

# Save
output_path = r'EINSTELLUNGEN\Scripts\skills_overview.docx'
doc.save(output_path)
print(f'Saved to {output_path}')