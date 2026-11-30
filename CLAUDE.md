# CLAUDE.md — Projekt-Kontext

## Sprache
- Immer auf Deutsch antworten.

## Was ist das hier?
Neutrales Projekt-Gerüst auf dem Desktop von Thomas. Basis für Bewerbungsmanagement, Wassersport-App und weitere Projekte.

## Umgebung
- OS: Windows 11 Home (10.0.22621)
- Editor: VS Code (installiert unter `%LOCALAPPDATA%\Programs\Microsoft VS Code`)
- Shell: PowerShell 7+
- Git: 2.56.1 (via winget installiert)
- Node.js: v26.13.1 LTS (via winget installiert)
- npm: 11.20.0
- Python: 3.12.10 (installiert; `python-docx` für Word-Generierung)

## Struktur

```text
CLAUDE CODE/
├─ .vscode/
│  ├─ settings.json      # Format on Save, 2 Spaces, UTF-8, LF
│  └─ extensions.json    # Empfohlene Extensions
├─ .gitignore
├─ .github/
│  ├─ workflows/         # CI/CD (optional)
│  ├─ ISSUE_TEMPLATE/    # Issue-Vorlagen (optional)
│  └─ PULL_REQUEST_TEMPLATE.md
├─ .git/                 # git repo, Branch: main
├─ LICENSE               # MIT License
├─ README.md
├─ CLAUDE.md             # diese Datei
├─ JOBSUCHE/             # Bewerbungsmanagement (Status, Termine, Stellen, Context)
│  ├─ Status.md
│  ├─ CHATGPT-CONTEXT.md
│  ├─ Stellen/
│  └─ Termine/
├─ EINSTELLUNGEN/        # Einstellungs-Unterlagen
│  ├─ Anschreiben/
│  ├─ Interview-Vorbereitung/
│  ├─ Lebenslauf/
│  ├─ Profil-Infos/
│  └─ Scripts/
└─ WASSERSPORT/          # Wassersport-App (Open-Meteo, 7 Orte, Wind)
   ├─ index.html
   ├─ script.js
   ├─ styles.css
   ├─ wasserstand.html
   └─ wasserstand-barssel.md
```

## Konventionen
- Format on Save aktiv, 2 Spaces, UTF-8, LF
- `dist/`, `build/`, `node_modules/`, `.venv/` sind gitignored
- `.vscode/settings.json` und `.vscode/extensions.json` sind getrackt (Ausnahme in .gitignore)

## Offene Punkte / TODO
- [x] Erster Git-Commit (`caa3425` auf `main`)
- [x] Sprache/Framework: Python für Dokumente, HTML/JS für Wassersport-App
- [x] Python installiert (3.12.10, python-docx)
- [x] GitHub-Ready: LICENSE, README, CLAUDE.md, extensions.json
- [x] Skills implementieren (interview-prep, anschreiben, lebenslauf, wochenueberblick) — Stub in `EINSTELLUNGEN/Scripts/skills.py`
- [x] GitHub Actions (CI/Lint) ergänzt — `.github/workflows/lint.yml`
- [ ] Extensions je nach Projekt ergänzen
- [ ] Skills: Word/MD-Generierung vollständig implementieren (python-docx)

## Git
- Branch: `main`
- Git-Identität global: Thomas <gerdes392@gmail.com>
- Co-Authored-By für Commits: `Claude Code <noreply@anthropic.com>`

## Skills
- `/interview-prep <URL>` — Interview-Vorbereitung als Word (Profil-Abgleich, Fragen, Pitch)
- `/anschreiben <URL> [--firma "Name"]` — Individuelles Anschreiben (Word + MD)
- `/lebenslauf [--variante "URL"]` — Master-/Varianten-Lebenslauf (ATS)
- `/wochenueberblick [--kw 48]` — Wochenübersicht Termine/Bewerbungen

## Für Claude
- Bei neuen Aufgaben: erst `CLAUDE.md` lesen, dann loslegen.
- Bei Projekt-Erweiterung: diese Datei aktuell halten.
- Bewerbungs-Kontext: `JOBSUCHE/CHATGPT-CONTEXT.md` + Memory (`user-thomas-gerdes`, `project-bewerbungsmanagement`).