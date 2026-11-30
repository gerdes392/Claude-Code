#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Skills für Claude Code — Slash-Commands für Bewerbungsmanagement.

Usage (als Slash-Command in Claude Code):
  /interview-prep <URL>
  /anschreiben <URL> [--firma "Name"]
  /lebenslauf [--variante "URL"]
  /wochenueberblick [--kw 48]
"""
import sys
import os
import argparse
from pathlib import Path

# Pfad zum Projekt-Root (Eltern von EINSTELLUNGEN)
PROJECT_ROOT = Path(__file__).resolve().parents[2]
JOBSUCHE = PROJECT_ROOT / "JOBSUCHE"
EINSTELLUNGEN = PROJECT_ROOT / "EINSTELLUNGEN"


def interview_prep(url: str):
    """Interview-Vorbereitung als Word."""
    print(f"[interview-prep] Erstelle Interview-Vorbereitung für: {url}")
    print(f"[interview-prep] Zielpfad: {EINSTELLUNGEN / 'Interview-Vorbereitung'}")
    # TODO: Implementierung — siehe create_interview_doc.py als Basis
    print("[interview-prep] TODO: Word-Generierung implementieren")


def anschreiben(url: str, firma: str | None = None):
    """Individuelles Anschreiben (Word + Markdown)."""
    print(f"[anschreiben] Erstelle Anschreiben für: {url}" + (f" (Firma: {firma})" if firma else ""))
    print(f"[anschreiben] Zielpfad: {EINSTELLUNGEN / 'Anschreiben'}")
    # TODO: Implementierung
    print("[anschreiben] TODO: Word + MD Generierung implementieren")


def lebenslauf(variante: str | None = None):
    """Master-/Varianten-Lebenslauf (ATS)."""
    if variante:
        print(f"[lebenslauf] Erstelle Variante für: {variante}")
    else:
        print("[lebenslauf] Erstelle Master-Lebenslauf")
    print(f"[lebenslauf] Zielpfad: {EINSTELLUNGEN / 'Lebenslauf'}")
    # TODO: Implementierung
    print("[lebenslauf] TODO: ATS-Lebenslauf Generierung implementieren")


def wochenueberblick(kw: int | None = None):
    """Wochenübersicht Termine/Bewerbungen."""
    print(f"[wochenueberblick] Erstelle Übersicht" + (f" für KW {kw}" if kw else " für aktuelle KW"))
    print(f"[wochenueberblick] Quelle: {JOBSUCHE}")
    print(f"[wochenueberblick] Zielpfad: {JOBSUCHE / 'Termine'}")
    # TODO: Implementierung — Markdown/Word aus Status.md + Termine/
    print("[wochenueberblick] TODO: Markdown/Word Generierung implementieren")


def main():
    parser = argparse.ArgumentParser(description="Claude Code Skills")
    sub = parser.add_subparsers(dest="command", help="Skill")

    # interview-prep
    p_int = sub.add_parser("interview-prep", help="Interview-Vorbereitung")
    p_int.add_argument("url", help="Stellen-URL")

    # anschreiben
    p_ans = sub.add_parser("anschreiben", help="Anschreiben")
    p_ans.add_argument("url", help="Stellen-URL")
    p_ans.add_argument("--firma", help="Firmenname")

    # lebenslauf
    p_life = sub.add_parser("lebenslauf", help="Lebenslauf")
    p_life.add_argument("--variante", help="Varianten-URL")

    # wochenueberblick
    p_woche = sub.add_parser("wochenueberblick", help="Wochenübersicht")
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