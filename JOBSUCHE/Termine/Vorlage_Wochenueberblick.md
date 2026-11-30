# Wochenübersicht — Vorlage

Wird erzeugt via `/wochenueberblick [--kw 48]`.
Quelle: `JOBSUCHE/Status.md` + `JOBSUCHE/Termine/`.

## Struktur (Markdown)

```markdown
# Wochenübersicht KW [XX] ([Datum Mo] – [Datum So])

## Termine diese Woche
| Datum | Zeit | Unternehmen | Art | Vorbereitung |
|-------|------|-------------|-----|--------------|
| Mo, DD.MM. | HH:MM | [Firma] | [Gespräch/Deadline] | [Was tun] |
| Di, DD.MM. | HH:MM | ... | ... | ... |

## Bewerbungsstatus (Änderungen)
| Unternehmen | Position | Status | Nächster Schritt | Deadline |
|-------------|----------|--------|------------------|----------|
| [Firma] | [Pos] | [neu/geändert] | [Action] | [Datum] |

## To-Dos
- [ ] [Aufgabe] — [Priorität]
- [ ] ...

## Notizen / Erkenntnisse
- ...
```

## Automatisierung (Skill)
Der Skill `wochenueberblick` liest:
- `JOBSUCHE/Status.md` (Tabelle)
- `JOBSUCHE/Termine/*.md` (Dateinamen = Datum)
- Generiert Markdown → optional Word

Dateiname: `JOBSUCHE/Termine/2026-KW{XX}_Wochenueberblick.md`