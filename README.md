# CLAUDE CODE

Projekt-Gerüst für Bewerbungsmanagement, Wassersport-App und weitere Projekte.

## Struktur

```text
CLAUDE CODE/
├─ .vscode/              # VS Code Einstellungen & Extensions
├─ .github/              # GitHub Config (Workflows, Templates)
├─ JOBSUCHE/             # Bewerbungsmanagement
│  ├─ Status.md          # Aktueller Stand aller Bewerbungen
│  ├─ CHATGPT-CONTEXT.md # Kontext aus ChatGPT-Gesprächen
│  ├─ Stellen/           # Gespeicherte Stellenausschreibungen
│  └─ Termine/           # Interview-Termine & Notizen
├─ EINSTELLUNGEN/        # Bewerbungs-Unterlagen
│  ├─ Anschreiben/       # Vorlagen & generierte Anschreiben
│  ├─ Interview-Vorbereitung/  # Interview-Prep Dokumente
│  ├─ Lebenslauf/        # Master-Lebenslauf & Varianten
│  ├─ Profil-Infos/      # Profil-Dokumente (PDF, Word, Notizen)
│  └─ Scripts/           # Python-Skripte zur Doc-Generierung
└─ WASSERSPORT/          # Wassersport-App (Wasserstände, Wind, Wetter)
   ├─ index.html         # Hauptseite
   ├─ script.js          # Logik (Open-Meteo API)
   ├─ styles.css         # Styling
   ├─ wasserstand.html   # Wasserstand-Detailseite
   └─ wasserstand-barssel.md  # Dokumentation Barßel
```

## Quickstart

### Wassersport-App

```bash
cd WASSERSPORT
# Mit Live Server in VS Code öffnen (Rechtsklick index.html → "Open with Live Server")
# oder: npx serve .
```

### Bewerbungs-Skills (Slash-Commands in Claude Code)

| Command | Beschreibung |
|---------|--------------|
| `/interview-prep <URL>` | Interview-Vorbereitung als Word (Profil-Abgleich, Fragen, Pitch) |
| `/anschreiben <URL> [--firma "Name"]` | Individuelles Anschreiben (Word + Markdown) |
| `/lebenslauf [--variante "URL"]` | Master-/Varianten-Lebenslauf (ATS-optimiert) |
| `/wochenueberblick [--kw 48]` | Wochenübersicht Termine & Bewerbungen |

## Entwicklung

### Voraussetzungen

- Node.js 18+ (für Live Server, npm)
- Python 3.12+ (für `python-docx` Word-Generierung)
- Git

### Empfohlene VS Code Extensions

Siehe `.vscode/extensions.json`

## Lizenz

MIT License — siehe [LICENSE](LICENSE)

---

*Generiert mit [Claude Code](https://claude.com/claude-code)*