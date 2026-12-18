"""Voltage-Tool: lokales Web-Tool zur Verfolgung von Standort-Problemen.

Start: start.bat (Windows) oder `python app.py`.
Alle Daten liegen in daten.db im selben Ordner.
"""
import json
import os
import shutil
import socket
import sqlite3
import sys
import threading
import time
import urllib.request
import webbrowser
from datetime import date, datetime

from flask import (Flask, abort, flash, g, redirect, render_template, request,
                   send_file, url_for)

import batch
import export
import importer

BASE = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE, "daten.db")
HOST, PORT = "127.0.0.1", 5055
APP_VERSION = "1.23"  # bei jeder Änderung erhöhen: alte laufende Fenster werden dann ersetzt

STATUS = ["Problem besteht", "Problem wird behoben", "Problem wurde behoben"]
OFFEN = STATUS[:2]
# Zusatzangabe, nur bei "Problem wird behoben"
ZUSATZ = ["Verzögerung", "Ohne Erfolg", "Unter Beobachtung"]
ZUSATZ_INFO = {
    "Verzögerung": "Ticket ist angelegt, kann aber nicht unmittelbar bearbeitet werden",
    "Ohne Erfolg": "Es gab bereits ein Ticket, das ohne Erfolg blieb",
    "Unter Beobachtung": "Scheint behoben, wird aber beobachtet, weil es wieder auftreten kann",
}
# Filter-Schlüssel und CSS-Klasse je Zusatz
ZUSATZ_KEY = {"Verzögerung": "verzoegerung", "Ohne Erfolg": "ohne_erfolg",
              "Unter Beobachtung": "beobachtung"}
ZUSATZ_CSS = {"Verzögerung": "z-verz", "Ohne Erfolg": "z-ohne",
              "Unter Beobachtung": "z-beob"}
STATUS_CSS = {STATUS[0]: "rot", STATUS[1]: "gelb", STATUS[2]: "gruen"}
FILTER = {
    "offen": ("Alle offenen", OFFEN),
    "besteht": ("Problem besteht", [STATUS[0]]),
    "wird": ("Wird behoben", [STATUS[1]]),
    "verzoegerung": ("Verzögerung", [STATUS[1]]),
    "ohne_erfolg": ("Ohne Erfolg", [STATUS[1]]),
    "beobachtung": ("Beobachtung", [STATUS[1]]),
    "behoben": ("Behoben", [STATUS[2]]),
    "alle": ("Alle", STATUS),
    "rueckfall": ("↻ Rückfälle", OFFEN),
}

SCHEMA = """
CREATE TABLE IF NOT EXISTS standort (
    id           INTEGER PRIMARY KEY,
    code         TEXT NOT NULL UNIQUE,
    name         TEXT NOT NULL DEFAULT '',
    kommentar    TEXT NOT NULL DEFAULT '',
    archiviert   INTEGER NOT NULL DEFAULT 0,
    archiviert_am TEXT,
    angelegt_am  TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS vorgang (
    id           INTEGER PRIMARY KEY,
    standort_id  INTEGER NOT NULL REFERENCES standort(id),
    beschreibung TEXT NOT NULL,
    ticket       TEXT NOT NULL DEFAULT '',
    ticket_id    TEXT NOT NULL DEFAULT '',
    status       TEXT NOT NULL,
    zusatz       TEXT NOT NULL DEFAULT '',
    seit         TEXT,
    angelegt_am  TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS historie (
    id           INTEGER PRIMARY KEY,
    vorgang_id   INTEGER NOT NULL REFERENCES vorgang(id),
    datum        TEXT NOT NULL,
    status_alt   TEXT,
    status_neu   TEXT NOT NULL,
    zusatz_alt   TEXT,
    zusatz_neu   TEXT NOT NULL DEFAULT '',
    kommentar    TEXT NOT NULL,
    erfasst_am   TEXT NOT NULL,
    bearbeitet_am TEXT
);
CREATE INDEX IF NOT EXISTS ix_vorgang_standort ON vorgang(standort_id);
CREATE INDEX IF NOT EXISTS ix_historie_vorgang ON historie(vorgang_id);
"""

app = Flask(__name__)
app.secret_key = "lokal-voltage-tool"


# ---------------------------------------------------------------- Datenbank
def db():
    if "db" not in g:
        g.db = sqlite3.connect(DB_PATH)
        g.db.row_factory = sqlite3.Row
        g.db.execute("PRAGMA foreign_keys = ON")
    return g.db


@app.teardown_appcontext
def close_db(_exc):
    conn = g.pop("db", None)
    if conn is not None:
        conn.close()


def init_db():
    with sqlite3.connect(DB_PATH) as conn:
        conn.executescript(SCHEMA)
        # Nachrüsten für Datenbanken aus älteren Versionen
        spalten = {r[1] for r in conn.execute("PRAGMA table_info(historie)")}
        if "bearbeitet_am" not in spalten:
            conn.execute("ALTER TABLE historie ADD COLUMN bearbeitet_am TEXT")
        if "zusatz_neu" not in spalten:
            conn.execute("ALTER TABLE historie ADD COLUMN zusatz_alt TEXT")
            conn.execute("ALTER TABLE historie ADD COLUMN zusatz_neu TEXT NOT NULL "
                         "DEFAULT ''")
        if "zusatz" not in {r[1] for r in conn.execute("PRAGMA table_info(vorgang)")}:
            conn.execute("ALTER TABLE vorgang ADD COLUMN zusatz TEXT NOT NULL "
                         "DEFAULT ''")


def jetzt():
    return datetime.now().isoformat(timespec="seconds")


def heute():
    return date.today().isoformat()


def zusatz_fuer(status, zusatz):
    """Zusatz gilt nur bei 'Problem wird behoben', sonst leer."""
    zusatz = (zusatz or "").strip()
    return zusatz if status == STATUS[1] and zusatz in ZUSATZ else ""


def status_text(status, zusatz=""):
    return f"{status} ({zusatz})" if zusatz else status


def parse_datum(text):
    """Akzeptiert JJJJ-MM-TT (Datumsfeld) oder TT.MM.JJJJ. Gibt ISO oder None."""
    text = (text or "").strip()
    for fmt in ("%Y-%m-%d", "%d.%m.%Y"):
        try:
            return datetime.strptime(text, fmt).date().isoformat()
        except ValueError:
            pass
    return None


def standort_oder_404(sid):
    row = db().execute("SELECT * FROM standort WHERE id=?", (sid,)).fetchone()
    if row is None:
        abort(404)
    return row


def vorgang_oder_404(vid):
    row = db().execute(
        "SELECT v.*, s.code, s.name, s.archiviert FROM vorgang v "
        "JOIN standort s ON s.id=v.standort_id WHERE v.id=?", (vid,)).fetchone()
    if row is None:
        abort(404)
    return row


def ist_leer():
    return db().execute("SELECT COUNT(*) FROM standort").fetchone()[0] == 0


VORGANG_LISTE_SQL = """
SELECT v.*, s.code, s.name, s.archiviert,
       (SELECT h.datum FROM historie h WHERE h.vorgang_id=v.id
         ORDER BY h.datum DESC, h.id DESC LIMIT 1) AS letzt_datum,
       (SELECT h.kommentar FROM historie h WHERE h.vorgang_id=v.id
         ORDER BY h.datum DESC, h.id DESC LIMIT 1) AS letzt_kommentar
FROM vorgang v JOIN standort s ON s.id = v.standort_id
"""
STATUS_ORDER = ("CASE v.status WHEN 'Problem besteht' THEN 0 "
                "WHEN 'Problem wird behoben' THEN 1 ELSE 2 END")


# ---------------------------------------------------------------- Jinja
@app.template_filter("datum")
def f_datum(iso):
    if not iso:
        return ""
    try:
        return datetime.fromisoformat(iso).strftime("%d.%m.%Y")
    except ValueError:
        return iso


@app.template_filter("tage")
def f_tage(iso):
    if not iso:
        return ""
    try:
        n = (date.today() - date.fromisoformat(iso[:10])).days
    except ValueError:
        return ""
    if n <= 0:
        return "heute"
    return "1 Tag" if n == 1 else f"{n} Tage"


@app.template_filter("tage_kurz")
def f_tage_kurz(iso):
    """Alter in Tagen als Zahl (für kompakte Spalten)."""
    try:
        return max(0, (date.today() - date.fromisoformat(iso[:10])).days)
    except (TypeError, ValueError):
        return None


IMPORT_HINWEIS = "(aus Excel importiert)"


@app.template_filter("ohne_import")
def f_ohne_import(text):
    return (text or "").replace(IMPORT_HINWEIS, "").strip()


@app.template_filter("kurzname")
def f_kurzname(name, code):
    """'Köln 211 - KY0563' -> 'Köln 211' (die ID steht ohnehin daneben)."""
    name = (name or "").strip()
    endung = f" - {code}".lower()
    if code and name.lower().endswith(endung):
        name = name[: -len(endung)].strip()
    return name


@app.context_processor
def globals_():
    return {"STATUS": STATUS, "STATUS_CSS": STATUS_CSS, "heute": heute(),
            "IMPORT_HINWEIS": IMPORT_HINWEIS, "APP_VERSION": APP_VERSION,
            "ZUSATZ": ZUSATZ, "ZUSATZ_INFO": ZUSATZ_INFO, "ZUSATZ_KEY": ZUSATZ_KEY,
            "ZUSATZ_CSS": ZUSATZ_CSS,
            "db_leer": ist_leer()}


def rueckfaelle():
    """Standort-ID -> Anzahl Rückfälle: ein behobener Vorgang wurde wieder geöffnet,
    oder an einem Standort kam nach einer Behebung (früherer Tag) ein neuer Vorgang."""
    sql = """
    SELECT standort_id, COUNT(*) FROM (
      SELECT v.standort_id FROM historie h JOIN vorgang v ON v.id = h.vorgang_id
       WHERE h.status_alt = :behoben AND h.status_neu <> :behoben
      UNION ALL
      SELECT v.standort_id FROM vorgang v
       WHERE EXISTS (SELECT 1 FROM vorgang w JOIN historie hw ON hw.vorgang_id = w.id
                      WHERE w.standort_id = v.standort_id AND w.id < v.id
                        AND hw.status_neu = :behoben
                        AND hw.datum < (SELECT MIN(datum) FROM historie WHERE vorgang_id = v.id))
    ) GROUP BY standort_id"""
    return dict(db().execute(sql, {"behoben": STATUS[2]}).fetchall())


# ---------------------------------------------------------------- Übersicht
@app.route("/")
def uebersicht():
    if ist_leer():
        return redirect(url_for("import_seite"))
    fkey = request.args.get("status", "offen")
    if fkey not in FILTER:
        fkey = "offen"
    q = request.args.get("q", "").strip()
    sortierung = request.args.get("sort", "")
    statuse = FILTER[fkey][1]
    rueck = rueckfaelle()

    sql = VORGANG_LISTE_SQL + " WHERE s.archiviert=0 AND v.status IN (%s)" % (
        ",".join("?" * len(statuse)))
    params = list(statuse)
    if fkey in ZUSATZ_KEY.values():
        sql += " AND v.zusatz=?"
        params.append({k: z for z, k in ZUSATZ_KEY.items()}[fkey])
    if fkey == "rueckfall":
        sql += " AND s.id IN (%s)" % ",".join(str(int(i)) for i in rueck) if rueck else " AND 0"
    if q:
        sql += (" AND (s.code LIKE ? OR s.name LIKE ? OR v.beschreibung LIKE ?"
                " OR v.ticket_id LIKE ?)")
        params += [f"%{q}%"] * 4
    if sortierung == "stand":  # am längsten nicht angefasst zuerst
        sql += " ORDER BY letzt_datum, s.code, v.id"
    else:  # Schlimmste zuerst, innerhalb eines Status die ältesten oben, unbekanntes Datum zuletzt
        sql += f" ORDER BY {STATUS_ORDER}, v.seit IS NULL, v.seit, s.code, v.id"
    vorgaenge = db().execute(sql, params).fetchall()

    zahlen = {s: 0 for s in STATUS}
    for row in db().execute(
            "SELECT v.status, COUNT(*) n FROM vorgang v JOIN standort s "
            "ON s.id=v.standort_id WHERE s.archiviert=0 GROUP BY v.status"):
        zahlen[row["status"]] = row["n"]
    zusatz_zahlen = {z: 0 for z in ZUSATZ}
    for row in db().execute(
            "SELECT v.zusatz, COUNT(*) n FROM vorgang v JOIN standort s "
            "ON s.id=v.standort_id WHERE s.archiviert=0 AND v.status=? "
            "AND v.zusatz<>'' GROUP BY v.zusatz", (STATUS[1],)):
        if row["zusatz"] in zusatz_zahlen:
            zusatz_zahlen[row["zusatz"]] = row["n"]
    zahlen_filter = {
        "offen": zahlen[STATUS[0]] + zahlen[STATUS[1]],
        "besteht": zahlen[STATUS[0]], "wird": zahlen[STATUS[1]],
        "behoben": zahlen[STATUS[2]], "alle": sum(zahlen.values()),
        **{ZUSATZ_KEY[z]: n for z, n in zusatz_zahlen.items()},
        "rueckfall": db().execute(
            "SELECT COUNT(*) FROM vorgang v JOIN standort s ON s.id=v.standort_id "
            "WHERE s.archiviert=0 AND v.status IN (?,?) AND s.id IN (%s)"
            % ",".join(str(int(i)) for i in rueck), OFFEN).fetchone()[0] if rueck else 0,
    }
    standorte_offen = len({v["standort_id"] for v in vorgaenge
                           if v["status"] in OFFEN})
    return render_template("uebersicht.html", vorgaenge=vorgaenge, fkey=fkey,
                           FILTER=FILTER, zahlen=zahlen_filter, q=q,
                           standorte_offen=standorte_offen, rueck=rueck,
                           sortierung=sortierung)


# ---------------------------------------------------------------- Standorte
@app.route("/standorte")
def standorte():
    ansicht = request.args.get("ansicht", "aktiv")
    q = request.args.get("q", "").strip()
    sql = """
    SELECT s.*,
      (SELECT COUNT(*) FROM vorgang v WHERE v.standort_id=s.id
         AND v.status IN ('Problem besteht','Problem wird behoben')) AS offen,
      (SELECT COUNT(*) FROM vorgang v WHERE v.standort_id=s.id) AS gesamt
    FROM standort s WHERE 1=1"""
    params = []
    if ansicht == "aktiv":
        sql += " AND s.archiviert=0"
    elif ansicht == "archiv":
        sql += " AND s.archiviert=1"
    if q:
        sql += " AND (s.code LIKE ? OR s.name LIKE ? OR s.kommentar LIKE ?)"
        params += [f"%{q}%"] * 3
    sql += " ORDER BY s.code"
    rows = db().execute(sql, params).fetchall()
    return render_template("standorte.html", standorte=rows, ansicht=ansicht, q=q)


def standort_formdaten():
    return {k: request.form.get(k, "").strip()
            for k in ("code", "name", "kommentar")}


@app.route("/standort/neu", methods=["GET", "POST"])
def standort_neu():
    daten = {"code": "", "name": "", "kommentar": ""}
    if request.method == "POST":
        daten = standort_formdaten()
        fehler = standort_pruefen(daten)
        if not fehler:
            cur = db().execute(
                "INSERT INTO standort(code,name,kommentar,angelegt_am) "
                "VALUES (?,?,?,?)",
                (daten["code"], daten["name"], daten["kommentar"], jetzt()))
            db().commit()
            flash(f"Standort {daten['code']} angelegt.", "ok")
            return redirect(url_for("standort_detail", sid=cur.lastrowid))
        flash(fehler, "fehler")
    return render_template("standort_neu.html", d=daten)


def standort_pruefen(daten, eigene_id=None):
    if not daten["code"]:
        return "Bitte eine Standort-ID angeben."
    row = db().execute("SELECT id FROM standort WHERE code=? COLLATE NOCASE",
                       (daten["code"],)).fetchone()
    if row and row["id"] != eigene_id:
        return f"Standort-ID {daten['code']} gibt es bereits."
    return None


@app.route("/standort/<int:sid>")
def standort_detail(sid):
    s = standort_oder_404(sid)
    vorgaenge = db().execute(
        VORGANG_LISTE_SQL + f" WHERE v.standort_id=? ORDER BY {STATUS_ORDER}, v.id DESC",
        (sid,)).fetchall()
    if len(vorgaenge) == 1:  # Normalfall: die Vorgangsseite zeigt auch die Standortdaten
        return redirect(url_for("vorgang_detail", vid=vorgaenge[0]["id"]))
    return render_template("standort.html", s=s, vorgaenge=vorgaenge)


@app.route("/standort/<int:sid>/bearbeiten", methods=["POST"])
def standort_bearbeiten(sid):
    standort_oder_404(sid)
    daten = standort_formdaten()
    fehler = standort_pruefen(daten, eigene_id=sid)
    if fehler:
        flash(fehler, "fehler")
    else:
        db().execute("UPDATE standort SET code=?, name=?, kommentar=? WHERE id=?",
                     (daten["code"], daten["name"], daten["kommentar"], sid))
        db().commit()
        flash("Standort gespeichert.", "ok")
    return redirect(url_for("standort_detail", sid=sid))


@app.route("/standort/<int:sid>/archiv", methods=["POST"])
def standort_archiv(sid):
    s = standort_oder_404(sid)
    if s["archiviert"]:
        db().execute("UPDATE standort SET archiviert=0, archiviert_am=NULL WHERE id=?",
                     (sid,))
        flash(f"Standort {s['code']} ist wieder aktiv.", "ok")
    else:
        db().execute("UPDATE standort SET archiviert=1, archiviert_am=? WHERE id=?",
                     (jetzt(), sid))
        flash(f"Standort {s['code']} archiviert. Er erscheint nicht mehr in der "
              "Übersicht, alle Daten bleiben erhalten.", "ok")
    db().commit()
    return redirect(url_for("standort_detail", sid=sid))


# ---------------------------------------------------------------- Vorgänge
def vorgang_formdaten():
    return {k: request.form.get(k, "").strip()
            for k in ("standort", "beschreibung", "ticket", "ticket_id",
                      "status", "zusatz", "seit", "kommentar")}


@app.route("/vorgang/neu", methods=["GET", "POST"])
def vorgang_neu():
    standort_liste = db().execute(
        "SELECT id, code, name FROM standort WHERE archiviert=0 ORDER BY code"
    ).fetchall()
    d = {"standort": "", "beschreibung": "", "ticket": "", "ticket_id": "",
         "status": STATUS[0], "zusatz": "", "seit": heute(), "kommentar": ""}
    sid = request.args.get("standort", type=int)
    if sid:
        s = db().execute("SELECT code FROM standort WHERE id=?", (sid,)).fetchone()
        if s:
            d["standort"] = s["code"]

    if request.method == "POST":
        d = vorgang_formdaten()
        code = d["standort"].split(" ")[0].strip()
        s = db().execute("SELECT * FROM standort WHERE code=? COLLATE NOCASE",
                         (code,)).fetchone()
        seit = parse_datum(d["seit"])
        if not s:
            flash(f"Standort „{code or '?'}“ nicht gefunden. Bitte zuerst den "
                  "Standort anlegen oder aus der Liste wählen.", "fehler")
        elif s["archiviert"]:
            flash(f"Standort {s['code']} ist archiviert. Bitte zuerst wieder "
                  "aktivieren.", "fehler")
        elif not d["beschreibung"]:
            flash("Bitte das Problem beschreiben.", "fehler")
        elif d["status"] not in STATUS:
            flash("Ungültiger Status.", "fehler")
        elif not seit:
            flash("Bitte ein gültiges Datum für „Besteht seit“ angeben.", "fehler")
        else:
            zusatz = zusatz_fuer(d["status"], d["zusatz"])
            cur = db().execute(
                "INSERT INTO vorgang(standort_id,beschreibung,ticket,ticket_id,"
                "status,zusatz,seit,angelegt_am) VALUES (?,?,?,?,?,?,?,?)",
                (s["id"], d["beschreibung"], d["ticket"], d["ticket_id"],
                 d["status"], zusatz, seit, jetzt()))
            vid = cur.lastrowid
            kommentar = "Vorgang angelegt"
            if d["kommentar"]:
                kommentar += ": " + d["kommentar"]
            db().execute(
                "INSERT INTO historie(vorgang_id,datum,status_alt,status_neu,"
                "zusatz_neu,kommentar,erfasst_am) VALUES (?,?,?,?,?,?,?)",
                (vid, seit, None, d["status"], zusatz, kommentar, jetzt()))
            db().commit()
            flash(f"Vorgang für {s['code']} angelegt.", "ok")
            if request.form.get("weiter"):
                return redirect(url_for("vorgang_neu"))
            return redirect(url_for("standort_detail", sid=s["id"]))
    return render_template("vorgang_neu.html", d=d, standort_liste=standort_liste)


def vorgang_seite(vid, status_form=None):
    v = vorgang_oder_404(vid)
    historie = db().execute(
        "SELECT * FROM historie WHERE vorgang_id=? ORDER BY datum DESC, id DESC",
        (vid,)).fetchall()
    sf = status_form or {"status": v["status"], "zusatz": v["zusatz"],
                         "datum": heute(), "kommentar": ""}
    andere = db().execute(
        "SELECT id, beschreibung, status, zusatz FROM vorgang WHERE standort_id=? AND id<>? "
        "ORDER BY id DESC", (v["standort_id"], vid)).fetchall()
    return render_template("vorgang.html", v=v, historie=historie, sf=sf, andere=andere,
                           s=standort_oder_404(v["standort_id"]))


@app.route("/vorgang/<int:vid>")
def vorgang_detail(vid):
    return vorgang_seite(vid)


@app.route("/vorgang/<int:vid>/status", methods=["POST"])
def vorgang_status(vid):
    v = vorgang_oder_404(vid)
    sf = {k: request.form.get(k, "").strip()
          for k in ("status", "zusatz", "datum", "kommentar")}
    datum = parse_datum(sf["datum"])
    fehler = None
    if sf["status"] not in STATUS:
        fehler = "Bitte einen gültigen Status wählen."
    elif not datum:
        fehler = "Bitte ein gültiges Datum angeben."
    elif not sf["kommentar"]:
        fehler = "Ein Kommentar ist Pflicht – bitte kurz festhalten, was passiert ist."
    if fehler:
        flash(fehler, "fehler")
        return vorgang_seite(vid, sf), 400

    zusatz = zusatz_fuer(sf["status"], sf["zusatz"])
    db().execute(
        "INSERT INTO historie(vorgang_id,datum,status_alt,status_neu,zusatz_alt,"
        "zusatz_neu,kommentar,erfasst_am) VALUES (?,?,?,?,?,?,?,?)",
        (vid, datum, v["status"], sf["status"], v["zusatz"], zusatz,
         sf["kommentar"], jetzt()))
    verlauf_neu_verketten(vid)  # Status folgt dem neuesten Eintrag, auch bei Nachträgen
    db().commit()
    v2 = vorgang_oder_404(vid)
    alt, neu = status_text(v["status"], v["zusatz"]), status_text(v2["status"], v2["zusatz"])
    if alt != neu:
        flash(f"Status geändert: {alt} → {neu}.", "ok")
    elif neu != status_text(sf["status"], zusatz):
        flash(f"Eintrag nachgetragen. Es gibt einen neueren Eintrag, der Status bleibt "
              f"„{neu}“.", "ok")
    else:
        flash("Neuer Stand gespeichert.", "ok")
    return redirect(url_for("vorgang_detail", vid=vid))


@app.route("/vorgang/<int:vid>/bearbeiten", methods=["POST"])
def vorgang_bearbeiten(vid):
    vorgang_oder_404(vid)
    d = {k: request.form.get(k, "").strip()
         for k in ("beschreibung", "ticket", "ticket_id", "seit")}
    seit = parse_datum(d["seit"]) if d["seit"] else None
    if not d["beschreibung"]:
        flash("Die Beschreibung darf nicht leer sein.", "fehler")
    elif d["seit"] and not seit:
        flash("Ungültiges Datum bei „Besteht seit“.", "fehler")
    else:
        db().execute(
            "UPDATE vorgang SET beschreibung=?, ticket=?, ticket_id=?, seit=? "
            "WHERE id=?",
            (d["beschreibung"], d["ticket"], d["ticket_id"], seit, vid))
        db().commit()
        flash("Vorgang gespeichert.", "ok")
    return redirect(url_for("vorgang_detail", vid=vid))


# ---------------------------------------------------------------- Verlauf bearbeiten
def eintrag_oder_404(hid):
    row = db().execute("SELECT * FROM historie WHERE id=?", (hid,)).fetchone()
    if row is None:
        abort(404)
    return row


def verlauf_neu_verketten(vid):
    """Nach Bearbeiten/Löschen: 'vorher'-Status jedes Eintrags und den aktuellen
    Status des Vorgangs aus der (zeitlich sortierten) Historie neu ableiten."""
    vorher, vorher_zusatz = None, None
    for r in db().execute("SELECT id, status_neu, zusatz_neu FROM historie "
                          "WHERE vorgang_id=? ORDER BY datum, id", (vid,)).fetchall():
        db().execute("UPDATE historie SET status_alt=?, zusatz_alt=? WHERE id=?",
                     (vorher, vorher_zusatz, r["id"]))
        vorher, vorher_zusatz = r["status_neu"], r["zusatz_neu"]
    if vorher:
        db().execute("UPDATE vorgang SET status=?, zusatz=? WHERE id=?",
                     (vorher, vorher_zusatz or "", vid))


@app.route("/verlauf/<int:hid>/bearbeiten", methods=["POST"])
def verlauf_bearbeiten(hid):
    h = eintrag_oder_404(hid)
    status = request.form.get("status", "").strip()
    datum = parse_datum(request.form.get("datum"))
    kommentar = request.form.get("kommentar", "").strip()
    if status not in STATUS:
        flash("Bitte einen gültigen Status wählen.", "fehler")
    elif not datum:
        flash("Bitte ein gültiges Datum angeben.", "fehler")
    elif not kommentar:
        flash("Der Kommentar darf nicht leer sein.", "fehler")
    else:
        db().execute("UPDATE historie SET status_neu=?, zusatz_neu=?, datum=?, "
                     "kommentar=?, bearbeitet_am=? WHERE id=?",
                     (status, zusatz_fuer(status, request.form.get("zusatz")), datum,
                      kommentar, jetzt(), hid))
        verlauf_neu_verketten(h["vorgang_id"])
        db().commit()
        flash("Eintrag im Verlauf geändert.", "ok")
    return redirect(url_for("vorgang_detail", vid=h["vorgang_id"]))


@app.route("/verlauf/<int:hid>/loeschen", methods=["POST"])
def verlauf_loeschen(hid):
    h = eintrag_oder_404(hid)
    anzahl = db().execute("SELECT COUNT(*) FROM historie WHERE vorgang_id=?",
                          (h["vorgang_id"],)).fetchone()[0]
    if anzahl <= 1:
        flash("Der einzige Eintrag eines Vorgangs kann nicht gelöscht werden – "
              "er legt den Status fest. Bearbeite ihn stattdessen.", "fehler")
    else:
        db().execute("DELETE FROM historie WHERE id=?", (hid,))
        verlauf_neu_verketten(h["vorgang_id"])
        db().commit()
        flash("Eintrag aus dem Verlauf gelöscht.", "ok")
    return redirect(url_for("vorgang_detail", vid=h["vorgang_id"]))


# ---------------------------------------------------------------- Batch
@app.route("/batch", methods=["GET", "POST"])
def batch_seite():
    modus = request.values.get("modus", "suche")
    if modus not in ("suche", "erfassen"):
        modus = "suche"
    if modus == "erfassen":
        return batch_erfassen()
    return batch_suche()


def batch_suche():
    text = request.form.get("ids", "") if request.method == "POST" else ""
    ergebnis = None
    if request.method == "POST":
        ids = batch.ids_aus_text(text)
        gefunden, fehlend, standort_ids = [], [], []
        for code in ids:
            s = db().execute("SELECT * FROM standort WHERE code=? COLLATE NOCASE",
                             (code,)).fetchone()
            if s is None:
                fehlend.append(code)
                continue
            if s["id"] in standort_ids:
                continue
            standort_ids.append(s["id"])
            vorgaenge = db().execute(
                VORGANG_LISTE_SQL + f" WHERE v.standort_id=? "
                f"ORDER BY {STATUS_ORDER}, v.seit IS NULL, v.seit, v.id",
                (s["id"],)).fetchall()
            gefunden.append({"s": s, "vorgaenge": vorgaenge,
                             "offen": sum(v["status"] in OFFEN for v in vorgaenge)})
        ergebnis = {"gesucht": len(ids), "gefunden": gefunden, "fehlend": fehlend,
                    "offen": sum(g["offen"] > 0 for g in gefunden)}
    return render_template("batch.html", modus="suche", text=text, ergebnis=ergebnis)


def batch_erfassen():
    f = request.form
    d = {
        "zeilen": f.get("zeilen", request.args.get("ids", "").replace(",", "\n")),
        "beschreibung": f.get("beschreibung", "").strip(),
        "status": f.get("status", STATUS[0]),
        "zusatz": f.get("zusatz", ""),
        "seit": f.get("seit", heute()),
        "ticket": f.get("ticket", "").strip(),
        "kommentar": f.get("kommentar", "").strip(),
        "neu_anlegen": bool(f.get("neu_anlegen")),
    }
    vorschau = None
    if request.method == "POST":
        seit = parse_datum(d["seit"])
        allg_fehler = None
        if d["status"] not in STATUS:
            allg_fehler = "Ungültiger Status."
        elif not seit:
            allg_fehler = "Bitte ein gültiges Datum für „Besteht seit“ angeben."
        vorschau = []
        codes_in_liste = set()
        for nr, code, problem, ticket_id in batch.zeilen_aus_text(d["zeilen"]):
            z = {"nr": nr, "code": code, "problem": problem or d["beschreibung"],
                 "ticket_id": ticket_id, "fehler": None, "hinweise": [],
                 "standort": None}
            s = db().execute("SELECT * FROM standort WHERE code=? COLLATE NOCASE",
                             (code,)).fetchone()
            if s is None:
                if d["neu_anlegen"]:
                    z["hinweise"].append("Standort wird neu angelegt")
                else:
                    z["fehler"] = "Standort unbekannt"
            elif s["archiviert"]:
                z["fehler"] = "Standort ist archiviert"
            else:
                z["standort"] = s
                z["code"] = s["code"]
                offen = db().execute(
                    "SELECT beschreibung FROM vorgang WHERE standort_id=? AND status IN "
                    "('Problem besteht','Problem wird behoben')", (s["id"],)).fetchall()
                if offen:
                    z["hinweise"].append(
                        ("hat schon einen offenen Vorgang: " if len(offen) == 1
                         else f"hat schon {len(offen)} offene Vorgänge: ")
                        + ", ".join(o["beschreibung"] for o in offen))
            if not z["fehler"] and not z["problem"]:
                z["fehler"] = "kein Problem angegeben"
            if not z["fehler"] and code.upper() in codes_in_liste:
                z["hinweise"].append("steht mehrfach in der Liste")
            codes_in_liste.add(code.upper())
            vorschau.append(z)

        gueltig = [z for z in vorschau if not z["fehler"]]
        if allg_fehler:
            flash(allg_fehler, "fehler")
        elif not vorschau:
            flash("Bitte mindestens eine Zeile mit Standort-ID eingeben.", "fehler")
        elif f.get("aktion") == "speichern":
            if not gueltig:
                flash("Keine gültigen Zeilen – es wurde nichts angelegt.", "fehler")
            else:
                for z in gueltig:
                    sid = z["standort"]["id"] if z["standort"] else None
                    if sid is None:
                        vorhanden = db().execute(
                            "SELECT id FROM standort WHERE code=? COLLATE NOCASE",
                            (z["code"],)).fetchone()
                        sid = vorhanden["id"] if vorhanden else db().execute(
                            "INSERT INTO standort(code,angelegt_am) VALUES (?,?)",
                            (z["code"], jetzt())).lastrowid
                    zusatz = zusatz_fuer(d["status"], d["zusatz"])
                    vid = db().execute(
                        "INSERT INTO vorgang(standort_id,beschreibung,ticket,ticket_id,"
                        "status,zusatz,seit,angelegt_am) VALUES (?,?,?,?,?,?,?,?)",
                        (sid, z["problem"], d["ticket"], z["ticket_id"], d["status"],
                         zusatz, seit, jetzt())).lastrowid
                    kommentar = "Vorgang angelegt (Batch)"
                    if d["kommentar"]:
                        kommentar += ": " + d["kommentar"]
                    db().execute(
                        "INSERT INTO historie(vorgang_id,datum,status_alt,status_neu,"
                        "zusatz_neu,kommentar,erfasst_am) VALUES (?,?,?,?,?,?,?)",
                        (vid, seit, None, d["status"], zusatz, kommentar, jetzt()))
                db().commit()
                uebersprungen = len(vorschau) - len(gueltig)
                flash(f"{len(gueltig)} Vorgänge angelegt."
                      + (f" {uebersprungen} Zeilen mit Fehler übersprungen."
                         if uebersprungen else ""), "ok")
                return redirect(url_for("uebersicht"))
    return render_template("batch.html", modus="erfassen", d=d, vorschau=vorschau)


# ---------------------------------------------------------------- Import / Export
@app.route("/import", methods=["GET", "POST"])
def import_seite():
    """Excel einlesen -> Vorschau (optional Einzelprüfung je Standort) -> speichern.
    Zwei Formate: Projekt-Liste und Alarmliste (Spalte "MO Name")."""
    if request.method == "POST" and request.form.get("aktion") == "importieren":
        try:
            karten = json.loads(request.form.get("karten_json", "[]"))
        except ValueError:
            karten = None
        if not isinstance(karten, list):
            flash("Die Vorschau ist abgelaufen – bitte die Datei erneut wählen.", "fehler")
            return redirect(url_for("import_seite"))
        if not karten:
            flash("Es wurde nichts importiert – alle Standorte wurden übersprungen.",
                  "ok")
            return redirect(url_for("import_seite"))
        st = importer.speichere_karten(db(), karten, jetzt(), heute(), STATUS,
                                       zusatz_fuer, parse_datum)
        db().commit()
        flash(f"Import fertig: {st['standorte']} neue Standorte, "
              f"{st['vorgaenge']} neue Vorgänge "
              f"({st[STATUS[0]]} besteht, {st[STATUS[1]]} wird behoben, "
              f"{st[STATUS[2]]} behoben)"
              + (f", {st['uebersprungen']} übersprungen" if st["uebersprungen"] else "")
              + ".", "ok")
        return redirect(url_for("uebersicht", status="alle"))

    ergebnis = None
    einzel = bool(request.form.get("einzelpruefung"))
    if request.method == "POST":
        datei = request.files.get("datei")
        if not datei or not datei.filename.lower().endswith((".xlsx", ".xlsm")):
            flash("Bitte eine Excel-Datei (.xlsx) auswählen.", "fehler")
        else:
            try:
                gelesen = importer.lese_datei(datei.stream, datei.filename)
            except importer.ImportFehler as e:
                flash(str(e), "fehler")
            else:
                ergebnis = {"format": gelesen["format"], "dateiname": datei.filename}
                if gelesen["format"] == "projekt":
                    plan = importer.plane(db(), gelesen["zeilen"], STATUS)
                    karten = importer.karten_projekt(plan, heute())
                else:
                    plan = importer.plane_alarm(db(), gelesen["gruppen"], STATUS)
                    karten = importer.karten_alarm(plan, datei.filename,
                                                   gelesen["listen_datum"], heute())
                    ergebnis["fehlerhaft"] = gelesen["fehlerhaft"]
                    ergebnis["listen_datum"] = gelesen["listen_datum"]
                    ergebnis["alarme"] = sum(g["anzahl"] for g in gelesen["gruppen"])
                ergebnis.update({
                    "plan": plan, "karten": karten,
                    "zeilen": len(plan),
                    "standorte": len({p["code"].upper() for p in plan
                                      if p["standort_neu"] and p["aktion"] == "vorgang"}),
                    "vorgaenge": len(karten),
                    "uebersprungen": len(plan) - len(karten),
                })
    return render_template("import.html", e=ergebnis, einzel=einzel)


@app.route("/export/<fmt>")
def export_seite(fmt):
    stempel = datetime.now().strftime("%Y-%m-%d_%H%M")
    if fmt == "xlsx":
        buf = export.excel(db())
        return send_file(buf, as_attachment=True,
                         download_name=f"Voltage_Export_{stempel}.xlsx",
                         mimetype="application/vnd.openxmlformats-officedocument"
                                  ".spreadsheetml.sheet")
    if fmt == "csv":
        buf = export.csv_datei(db())
        return send_file(buf, as_attachment=True,
                         download_name=f"Voltage_Export_{stempel}.csv",
                         mimetype="text/csv")
    abort(404)


@app.route("/sql", methods=["GET", "POST"])
def sql_seite():
    """Freie SQL-Abfragen, nur lesend: Daten können hier nicht verändert werden."""
    sql = request.form.get("sql", "").strip()
    ergebnis, fehler = None, None
    if sql:
        conn = sqlite3.connect(DB_PATH)
        try:
            conn.execute("PRAGMA query_only = ON")
            cur = conn.execute(sql)
            zeilen = cur.fetchmany(SQL_MAX + 1)
            ergebnis = {"spalten": [d[0] for d in cur.description or []],
                        "zeilen": zeilen[:SQL_MAX], "mehr": len(zeilen) > SQL_MAX}
        except sqlite3.Error as e:
            fehler = str(e)
        finally:
            conn.close()
    tabellen = {t: [c[1] for c in db().execute(f"PRAGMA table_info({t})")]
                for (t,) in db().execute(
                    "SELECT name FROM sqlite_master WHERE type='table' ORDER BY name")}
    return render_template("sql.html", sql=sql, ergebnis=ergebnis, fehler=fehler,
                           tabellen=tabellen, max=SQL_MAX)


SQL_MAX = 1000  # mehr Zeilen machen die Seite nur langsam


@app.route("/export")
def export_info():
    return render_template("export.html", db_pfad=DB_PATH)


# ---------------------------------------------------------------- Start
def laeuft_schon():
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.settimeout(0.5)
        return s.connect_ex((HOST, PORT)) == 0


@app.route("/_version")
def version_info():
    return APP_VERSION


@app.route("/_beenden", methods=["POST"])
def beenden():
    """Wird von einem neu gestarteten Tool aufgerufen, um eine ältere, noch
    laufende Version zu ersetzen. Der Kopf X-Voltage verhindert, dass eine
    fremde Webseite das auslösen kann."""
    if request.headers.get("X-Voltage") != "beenden" or \
            request.remote_addr not in ("127.0.0.1", "::1"):
        abort(403)
    threading.Timer(0.3, lambda: os._exit(0)).start()
    return "ok"


def laufende_version():
    try:
        with urllib.request.urlopen(f"http://{HOST}:{PORT}/_version", timeout=2) as r:
            return r.read().decode()
    except Exception:  # noqa: BLE001 - ältere Versionen kennen /_version nicht
        return None


def alte_instanz_beenden():
    try:
        req = urllib.request.Request(f"http://{HOST}:{PORT}/_beenden", data=b"",
                                     headers={"X-Voltage": "beenden"}, method="POST")
        urllib.request.urlopen(req, timeout=2).read()
    except Exception:  # noqa: BLE001
        pass
    for _ in range(25):
        if not laeuft_schon():
            return True
        time.sleep(0.2)
    return False


def sicherung_anlegen(anzahl=10):
    """Beim Start: eine Kopie von daten.db je Tag in backups/, die letzten 10 bleiben."""
    if not os.path.exists(DB_PATH):
        return
    ordner = os.path.join(BASE, "backups")
    os.makedirs(ordner, exist_ok=True)
    ziel = os.path.join(ordner, f"daten_{heute()}.db")
    if not os.path.exists(ziel):  # erste Kopie des Tages behalten, falls später etwas schiefgeht
        shutil.copy2(DB_PATH, ziel)
    for alt in sorted(f for f in os.listdir(ordner) if f.startswith("daten_"))[:-anzahl]:
        os.remove(os.path.join(ordner, alt))


def main():
    url = f"http://{HOST}:{PORT}/"
    if laeuft_schon():
        if laufende_version() == APP_VERSION:
            print(f"Das Tool läuft bereits – öffne {url}")
            webbrowser.open(url)
            return
        print("Eine ältere Version des Tools läuft noch – sie wird ersetzt ...")
        if not alte_instanz_beenden():
            print()
            print("Die alte Version konnte nicht automatisch beendet werden.")
            print("Bitte das ALTE schwarze Fenster des Voltage-Tools schließen")
            print("und danach start.bat erneut doppelklicken.")
            sys.exit(1)
    sicherung_anlegen()
    init_db()
    print(f"Voltage-Tool {APP_VERSION} läuft auf {url}")
    print("Zum Beenden dieses Fenster schließen (oder Strg+C).")
    if not os.environ.get("VOLTAGE_NO_BROWSER"):
        threading.Timer(1.2, lambda: webbrowser.open(url)).start()
    app.run(host=HOST, port=PORT, debug=False, use_reloader=False)


init_db()

if __name__ == "__main__":
    main()
