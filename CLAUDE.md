# CLAUDE.md — Projekt-Kontext

## Was ist das hier?
Neutrales Projekt-Gerüst auf dem Desktop von Thomas. Noch kein konkretes Projekt — Basis für alles Weitere.

## Umgebung
- OS: Windows 11 Home (10.0.22621)
- Editor: VS Code (installiert unter `%LOCALAPPDATA%\Programs\Microsoft VS Code`)
- Shell: PowerShell 7+
- Git: 2.56.1 (via winget installiert)
- Node.js: v26.13.1 LTS (via winget installiert)
- npm: 11.20.0
- Python: noch nicht installiert

## Struktur
```
CLAUDE CODE/
├─ .vscode/
│  └─ settings.json      # Format on Save, 2 Spaces, UTF-8, LF
├─ .gitignore
├─ .git/                 # git repo, initialisiert (master, noch kein commit)
├─ README.md
├─ CLAUDE.md             # diese Datei
├─ JOBSUCHE/             # ( existing, Inhalt unbekannt )
└─ TEST/                 # ( existing, Inhalt unbekannt )
```

## Konventionen
- Format on Save aktiv, 2 Spaces, UTF-8, LF
- `dist/`, `build/`, `node_modules/`, `.venv/` sind gitignored
- `.vscode/settings.json` ist getrackt (Ausnahme in .gitignore)

## Offene Punkte / TODO
- [x] Erster Git-Commit (`caa3425` auf `main`)
- [ ] Sprache/Framework wählen (React, Python, statisch, CLI, …)
- [ ] `JOBSUCHE/` und `TEST/` — was soll da rein?
- [ ] Python installieren, falls gebraucht
- [ ] Extensions je nach Projekt ergänzen

## Git
- Branch: `main`, erster Commit `caa3425` ("initial scaffold")
- Git-Identität global: Thomas <gerdes392@gmail.com>

## Für Claude
- Bei neuen Aufgaben: erst `CLAUDE.md` lesen, dann loslegen.
- Bei Projekt-Erweiterung: diese Datei aktuell halten.