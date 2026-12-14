"""Hilfsfunktionen für Batch-Suche und Batch-Erfassung (reines Text-Parsing)."""
import re

TRENNER = re.compile(r"[\s,;|]+")


def ids_aus_text(text):
    """Zerlegt eingefügten Text in Standort-IDs (Zeilen, Leerzeichen, Komma,
    Semikolon, Tab). Reihenfolge bleibt, Doppelte fallen weg."""
    gesehen, ids = set(), []
    for teil in TRENNER.split(text or ""):
        teil = teil.strip()
        if teil and teil.upper() not in gesehen:
            gesehen.add(teil.upper())
            ids.append(teil)
    return ids


def zeilen_aus_text(text):
    """Batch-Erfassung: je Zeile 'Standort-ID [Tab/;] Problem [Tab/;] Ticket-ID'.
    Tab kommt beim Kopieren aus Excel. Problem und Ticket-ID sind optional.
    Gibt Liste von (zeilennummer, code, problem, ticket_id) zurück."""
    ergebnis = []
    for nr, zeile in enumerate((text or "").splitlines(), start=1):
        if not zeile.strip():
            continue
        if "\t" in zeile:
            teile = zeile.split("\t")
        elif ";" in zeile:
            teile = zeile.split(";")
        else:  # nur eine ID (evtl. mit Leerzeichen dahinter = Problem)
            teile = zeile.strip().split(None, 1)
        teile = [" ".join(t.split()) for t in teile] + ["", "", ""]
        ergebnis.append((nr, teile[0], teile[1], teile[2]))
    return ergebnis
