#!/usr/bin/env python3
"""kicktipp Auto-Tipper.

Traegt Tipps aus einer Excel-Datei automatisiert in eine kicktipp-Tipprunde ein.

Schlanker HTTP-Ansatz (kein Browser noetig):
  1. Login per requests (Felder kennung/passwort).
  2. Tippabgabe-Seite der Tipprunde laden und die Spiele auslesen.
  3. Die Spiele mit den Zeilen aus der Excel-Datei abgleichen (ueber die Teamnamen).
  4. Vorschau anzeigen -- erst nach Bestaetigung wird abgesendet.

Die Struktur der Tippabgabe-Seite (Spaltenreihenfolge, Feldnamen, Submit-Button)
ist an funktionierenden Open-Source-Bots verifiziert, u.a.
https://github.com/schwalle/kicktipp-betbot

Aufruf-Beispiele:
  python kicktipp_tipper.py --list-tipprunden        # eigene Tipprunden anzeigen
  python kicktipp_tipper.py --inspect                # erkannte Spiele anzeigen (liest nichts ein, sendet nichts)
  python kicktipp_tipper.py tipps.xlsx               # Tipps aus tipps.xlsx eintragen (mit Vorschau + Rueckfrage)
  python kicktipp_tipper.py tipps.xlsx --spieltag 5  # bestimmten Spieltag waehlen
"""

import argparse
import configparser
import re
import sys
import unicodedata
from pathlib import Path
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup
from openpyxl import load_workbook, Workbook

BASE = "https://www.kicktipp.de"
LOGIN_PAGE = BASE + "/info/profil/login"
LOGIN_ACTION = BASE + "/info/profil/loginaction"
TIPPRUNDEN_URL = BASE + "/info/profil/meinetipprunden"

# Spalten-Aliase fuer die Excel-Datei (normalisiert: klein, ohne Sonderzeichen).
HEADER_ALIASES = {
    "heim": {"heim", "heimteam", "heimmannschaft", "home", "heimat"},
    "gast": {"gast", "gastteam", "gastmannschaft", "away", "auswarts"},
    "tippheim": {"tippheim", "heimtipp", "torheim", "toreheim", "ergebnisheim", "heimtore"},
    "tippgast": {"tippgast", "gasttipp", "torgast", "toregast", "ergebnisgast", "gasttore"},
}


# ---------------------------------------------------------------------------
# Hilfsfunktionen: Text normalisieren
# ---------------------------------------------------------------------------

def _strip_accents(text):
    """Akzente/Umlaute fuer den Vergleich entfernen (ue->ue bleibt, aber a-Umlaut -> a)."""
    decomposed = unicodedata.normalize("NFKD", str(text))
    return "".join(c for c in decomposed if not unicodedata.combining(c))


def normalize_team(name):
    """Teamnamen fuer den Abgleich vereinheitlichen: klein, ohne Akzente, ohne Mehrfach-Leerzeichen."""
    if name is None:
        return ""
    s = _strip_accents(name).lower().strip()
    return re.sub(r"\s+", " ", s)


def normalize_header(name):
    """Spaltenueberschrift auf reine Kleinbuchstaben/Ziffern reduzieren ('Tipp Heim' -> 'tippheim')."""
    if name is None:
        return ""
    return re.sub(r"[^a-z0-9]", "", _strip_accents(name).lower())


def coerce_score(value):
    """Excel-Zellwert in eine saubere Tor-Zahl als String wandeln. None bei leeren Zellen."""
    if value is None:
        return None
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    s = str(value).strip()
    return s if s else None


# ---------------------------------------------------------------------------
# kicktipp: Login & Seitenzugriff
# ---------------------------------------------------------------------------

def create_session():
    session = requests.Session()
    session.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) kicktipp-tipper",
    })
    return session


def login(session, email, passwort):
    """Loggt ein. Gibt True zurueck, wenn das login-Cookie gesetzt wurde."""
    session.get(LOGIN_PAGE)  # initiale Cookies holen
    resp = session.post(
        LOGIN_ACTION,
        data={"kennung": email, "passwort": passwort, "submitbutton": "Anmelden"},
    )
    resp.raise_for_status()
    # Erfolgreiche Anmeldung setzt ein Cookie namens 'login'.
    return bool(session.cookies.get("login"))


def fetch_page(session, url):
    resp = session.get(url)
    resp.raise_for_status()
    return resp.url, resp.text


def tippabgabe_url(tipprunde, spieltag=None):
    url = "{base}/{tr}/tippabgabe".format(base=BASE, tr=tipprunde)
    if spieltag is not None:
        url += "?spieltagIndex={n}".format(n=int(spieltag))
    return url


def list_tipprunden(session):
    """Druckt Kandidaten fuer Tipprunden-Slugs aus dem Profil des Nutzers."""
    _, html = fetch_page(session, TIPPRUNDEN_URL)
    soup = BeautifulSoup(html, "html.parser")
    content = soup.find(id="kicktipp-content") or soup
    stop = {"", "info", "profil", "news", "home", "impressum", "agb",
            "datenschutz", "kontakt", "faq", "hilfe", "login", "logout"}
    seen = {}
    for a in content.find_all("a"):
        href = (a.get("href") or "").strip("/")
        if not href or "/" in href or href in stop:
            continue
        text = a.get_text(strip=True)
        seen.setdefault(href, text)
    return seen


# ---------------------------------------------------------------------------
# Tippabgabe-Seite parsen
# ---------------------------------------------------------------------------

def find_tip_form(soup):
    """Findet das Formular, das die Tippfelder (_heimTipp) enthaelt."""
    for form in soup.find_all("form"):
        if form.find("input", id=lambda x: x and x.endswith("_heimTipp")):
            return form
    return None


def parse_games(form):
    """Liest aus dem Tippformular die Spiele aus.

    Spaltenlayout pro Zeile (verifiziert an bestehenden Bots):
      Zelle 0 = Datum/Uhrzeit, Zelle 1 = Heimteam, Zelle 2 = Gastteam, Zelle 3 = Tippfelder.
    """
    games = []
    for tr in form.find_all("tr"):
        heim_inp = tr.find("input", id=lambda x: x and x.endswith("_heimTipp"))
        gast_inp = tr.find("input", id=lambda x: x and x.endswith("_gastTipp"))
        if not (heim_inp and gast_inp):
            continue
        cells = tr.find_all("td")
        heim_team = cells[1].get_text(strip=True) if len(cells) > 1 else ""
        gast_team = cells[2].get_text(strip=True) if len(cells) > 2 else ""
        # Gesperrt = Eingabefeld deaktiviert (Anstoss vorbei) -> nicht mehr tippbar.
        locked = any(inp.has_attr("disabled") or inp.has_attr("readonly")
                     for inp in (heim_inp, gast_inp))
        games.append({
            "heim_team": heim_team,
            "gast_team": gast_team,
            "heim_field": heim_inp.get("name"),
            "gast_field": gast_inp.get("name"),
            "heim_current": (heim_inp.get("value") or "").strip(),
            "gast_current": (gast_inp.get("value") or "").strip(),
            "locked": locked,
            "cells_text": [c.get_text(" ", strip=True) for c in cells],
        })
    return games


def build_form_payload(form):
    """Sammelt alle Formularfelder mit ihren aktuellen Werten (damit nichts verloren geht)."""
    payload = {}
    for inp in form.find_all("input"):
        name = inp.get("name")
        if not name:
            continue
        if inp.has_attr("disabled"):
            continue  # deaktivierte Felder (gesperrte Spiele) sendet auch ein Browser nicht
        typ = (inp.get("type") or "text").lower()
        if typ in ("submit", "button", "image", "reset", "file"):
            continue
        if typ in ("checkbox", "radio"):
            if inp.has_attr("checked"):
                payload[name] = inp.get("value", "on")
            continue
        payload[name] = inp.get("value", "") or ""
    for sel in form.find_all("select"):
        name = sel.get("name")
        if not name:
            continue
        opt = sel.find("option", selected=True) or sel.find("option")
        payload[name] = (opt.get("value", "") if opt else "")
    for ta in form.find_all("textarea"):
        name = ta.get("name")
        if name:
            payload[name] = ta.get_text()
    return payload


def find_submit_field(form):
    """Liefert (name, value) des Submit-Buttons (i.d.R. 'submitbutton')."""
    btn = form.find("input", attrs={"type": "submit"})
    if btn and btn.get("name"):
        return btn.get("name"), btn.get("value", "")
    return "submitbutton", ""


# ---------------------------------------------------------------------------
# Excel einlesen & Spiele zuordnen
# ---------------------------------------------------------------------------

def find_columns(header):
    roles = {}
    for idx, cell in enumerate(header):
        key = normalize_header(cell)
        for role, aliases in HEADER_ALIASES.items():
            if key in aliases and role not in roles:
                roles[role] = idx
    missing = [r for r in ("heim", "gast", "tippheim", "tippgast") if r not in roles]
    if missing:
        raise ValueError(
            "In der Excel-Datei fehlen Spalten fuer: {}. "
            "Erwartet werden Spaltenueberschriften wie 'Heim', 'Gast', 'TippHeim', 'TippGast'."
            .format(", ".join(missing))
        )
    return roles


def read_tips(xlsx_path):
    """Liest Tipps aus der Excel-Datei. Zeilen ohne Teamnamen oder ohne Tipp werden uebersprungen."""
    wb = load_workbook(xlsx_path, data_only=True, read_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if not rows:
        raise ValueError("Die Excel-Datei ist leer.")
    roles = find_columns(rows[0])
    tips = []
    for r in rows[1:]:
        heim = r[roles["heim"]] if roles["heim"] < len(r) else None
        gast = r[roles["gast"]] if roles["gast"] < len(r) else None
        if not heim or not gast:
            continue
        th = coerce_score(r[roles["tippheim"]] if roles["tippheim"] < len(r) else None)
        tg = coerce_score(r[roles["tippgast"]] if roles["tippgast"] < len(r) else None)
        if th is None or tg is None:
            continue  # noch kein Tipp eingetragen -> ignorieren
        tips.append({"heim": str(heim).strip(), "gast": str(gast).strip(),
                     "tippheim": th, "tippgast": tg})
    return tips


def match_games(games, tips):
    """Ordnet Excel-Tipps den kicktipp-Spielen ueber normalisierte Teamnamen zu."""
    index = {(normalize_team(g["heim_team"]), normalize_team(g["gast_team"])): g for g in games}
    matched, unmatched = [], []
    for t in tips:
        g = index.get((normalize_team(t["heim"]), normalize_team(t["gast"])))
        if g:
            matched.append((g, t))
        else:
            unmatched.append(t)
    matched_ids = {id(g) for g, _ in matched}
    untipped = [g for g in games if id(g) not in matched_ids]
    return matched, unmatched, untipped


# ---------------------------------------------------------------------------
# Ausgaben
# ---------------------------------------------------------------------------

def print_inspect(games):
    if not games:
        print("Keine Spiele mit Tippfeldern gefunden. Stimmt der Tipprunden-Slug? "
              "Ist die Tippabgabe fuer den aktuellen Spieltag schon offen?")
        return
    print("Gefundene Spiele ({}):".format(len(games)))
    for i, g in enumerate(games, 1):
        tip = ""
        if g["heim_current"] or g["gast_current"]:
            tip = "  [bereits getippt: {}:{}]".format(g["heim_current"], g["gast_current"])
        print("  {:>2}. {}  vs  {}{}".format(i, g["heim_team"], g["gast_team"], tip))
    print("\nRohdaten der ersten Zeile (zur Kontrolle der Spaltenzuordnung):")
    print("  {}".format(games[0]["cells_text"]))


# ---------------------------------------------------------------------------
# Konfiguration
# ---------------------------------------------------------------------------

def load_config(path):
    cfg = configparser.ConfigParser()
    if not Path(path).exists():
        sys.exit("Konfigurationsdatei '{}' nicht gefunden. "
                 "Kopiere config.example.ini nach config.ini und trage deine Daten ein.".format(path))
    cfg.read(path, encoding="utf-8")
    if "kicktipp" not in cfg:
        sys.exit("In '{}' fehlt der Abschnitt [kicktipp].".format(path))
    sec = cfg["kicktipp"]
    email = sec.get("email", "").strip()
    passwort = sec.get("passwort", "").strip()
    tipprunde = sec.get("tipprunde", "").strip()
    if not email or not passwort:
        sys.exit("In '{}' fehlen email und/oder passwort.".format(path))
    return email, passwort, tipprunde


# ---------------------------------------------------------------------------
# Mehrere Tipprunden: Hilfsfunktionen
# ---------------------------------------------------------------------------

def parse_tipprunden(raw):
    """Zerlegt 'runde-eins, runde-zwei' in eine Liste von Slugs (Komma/Semikolon/Leerzeichen)."""
    if not raw:
        return []
    return [p for p in re.split(r"[,;\s]+", raw.strip()) if p]


def dump_filename(base, slug, multiple):
    """Bei mehreren Runden den Slug in den Dateinamen einbauen, damit nichts ueberschrieben wird."""
    if not multiple:
        return base
    p = Path(base)
    return str(p.with_name("{stem}_{slug}{suf}".format(stem=p.stem, slug=slug, suf=p.suffix)))


def load_tippform(session, tipprunde, spieltag, dump_html=None, multiple=False):
    """Laedt die Tippabgabe-Seite einer Runde -> (url, final_url, form, games)."""
    url = tippabgabe_url(tipprunde, spieltag)
    print("Lade Tippabgabe-Seite: {}".format(url))
    final_url, html = fetch_page(session, url)
    if dump_html:
        fn = dump_filename(dump_html, tipprunde, multiple)
        Path(fn).write_text(html, encoding="utf-8")
        print("HTML gespeichert in: {}".format(fn))
    form = find_tip_form(BeautifulSoup(html, "html.parser"))
    games = parse_games(form) if form is not None else []
    return url, final_url, form, games


PLATZHALTER = {"", "unbekannt", "tbd", "nn", "n.n.", "noch offen", "spielfrei"}


def _ist_platzhalter(name):
    """True, wenn der Teamname noch ein Platzhalter ist (z.B. K.-o.-Spiel, Gegner offen)."""
    return normalize_team(name) in PLATZHALTER


def collect_all_games(session, tipprunde, max_spieltage=60):
    """Sammelt alle verfuegbaren Spiele mit echten Teamnamen ueber alle Spieltage (fuer die Vorlage).

    Geht spieltagIndex 1,2,3,... durch, ueberspringt Platzhalter-Spiele (noch offene
    Gegner) und stoppt, wenn zwei Spieltage in Folge nichts Neues mehr bringen.
    """
    alle, seen = [], set()
    leer_in_folge = 0
    letztes_datum = ""
    for idx in range(1, max_spieltage + 1):
        url = tippabgabe_url(tipprunde, idx)
        try:
            _, html = fetch_page(session, url)
        except Exception:
            break
        form = find_tip_form(BeautifulSoup(html, "html.parser"))
        games = parse_games(form) if form is not None else []
        neu = 0
        for g in games:
            if _ist_platzhalter(g["heim_team"]) or _ist_platzhalter(g["gast_team"]):
                continue
            datum = (g["cells_text"][0] if g["cells_text"] else "").strip()
            if datum:
                letztes_datum = datum
            else:
                datum = letztes_datum
            key = (normalize_team(g["heim_team"]), normalize_team(g["gast_team"]))
            if key in seen:
                continue
            seen.add(key)
            alle.append({"spieltag": idx, "datum": datum,
                         "heim": g["heim_team"], "gast": g["gast_team"]})
            neu += 1
        print("  Spieltag {:>2}: {} echte Spiele neu".format(idx, neu))
        if neu == 0:
            leer_in_folge += 1
            if leer_in_folge >= 2:
                break
        else:
            leer_in_folge = 0
    return alle


def write_vorlage(path, games):
    """Schreibt die gesammelten Spiele in eine Excel-Vorlage (Tore bleiben leer)."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Tipps"
    ws.append(["Spieltag", "Datum", "Heim", "Gast", "TippHeim", "TippGast"])
    for g in games:
        ws.append([g["spieltag"], g["datum"], g["heim"], g["gast"], None, None])
    wb.save(path)


def submit_plan(session, plan):
    """Sendet die Tipps einer Runde ab und prueft per Neuladen, wie viele gespeichert wurden."""
    form = plan["form"]
    payload = build_form_payload(form)
    for g, t in plan["to_submit"]:
        payload[g["heim_field"]] = str(t["tippheim"])
        payload[g["gast_field"]] = str(t["tippgast"])
    submit_name, submit_value = find_submit_field(form)
    payload[submit_name] = submit_value
    action = urljoin(plan["final_url"], form.get("action") or plan["final_url"])
    resp = session.post(action, data=payload)
    resp.raise_for_status()

    _, html2 = fetch_page(session, plan["url"])
    form2 = find_tip_form(BeautifulSoup(html2, "html.parser"))
    games2 = parse_games(form2) if form2 is not None else []
    by_key = {(normalize_team(x["heim_team"]), normalize_team(x["gast_team"])): x for x in games2}
    ok = 0
    for g, t in plan["to_submit"]:
        chk = by_key.get((normalize_team(g["heim_team"]), normalize_team(g["gast_team"])))
        if chk and chk["heim_current"] == str(t["tippheim"]) and chk["gast_current"] == str(t["tippgast"]):
            ok += 1
    return ok, len(plan["to_submit"])


def plan_page(session, tr, spieltag, tips, override):
    """Analysiert eine Tippabgabe-Seite und gibt eine Vorschau aus.

    Rueckgabe: (plan_oder_None, getroffene_keys: set, hat_echte_spiele: bool)
    Trennt die Treffer in eintragbar / schon getippt / gesperrt (Anstoss vorbei).
    """
    url, final_url, form, games = load_tippform(session, tr, spieltag)
    if form is None:
        return None, set(), False
    real = [g for g in games
            if not (_ist_platzhalter(g["heim_team"]) or _ist_platzhalter(g["gast_team"]))]
    matched, _unmatched, _untipped = match_games(real, tips)
    matched_keys = {(normalize_team(g["heim_team"]), normalize_team(g["gast_team"])) for g, _ in matched}

    to_submit, skipped, locked = [], [], []
    for g, t in matched:
        if g.get("locked"):
            locked.append((g, t))
        elif (g["heim_current"] or g["gast_current"]) and not override:
            skipped.append((g, t))
        else:
            to_submit.append((g, t))

    label = "aktueller Spieltag" if spieltag is None else "Spieltag {}".format(spieltag)
    if to_submit or skipped or locked:
        print("  [{}] eintragen: {} | schon getippt: {} | gesperrt: {}".format(
            label, len(to_submit), len(skipped), len(locked)))
        for g, t in to_submit:
            change = ("  (ueberschreibt {}:{})".format(g["heim_current"], g["gast_current"])
                      if (g["heim_current"] or g["gast_current"]) else "")
            print("      {} vs {}  ->  {}:{}{}".format(
                g["heim_team"], g["gast_team"], t["tippheim"], t["tippgast"], change))

    plan = None
    if to_submit:
        plan = {"tipprunde": tr, "spieltag": spieltag, "url": url,
                "final_url": final_url, "form": form, "to_submit": to_submit}
    return plan, matched_keys, bool(real)


# ---------------------------------------------------------------------------
# Hauptablauf
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(description="Traegt Tipps aus einer Excel-Datei in kicktipp ein.")
    parser.add_argument("xlsx", nargs="?", default="tipps.xlsx",
                        help="Excel-Datei mit den Tipps (Standard: tipps.xlsx)")
    parser.add_argument("--config", default="config.ini", help="Konfigurationsdatei (Standard: config.ini)")
    parser.add_argument("--tipprunde", help="Tipprunden-Slug (ueberschreibt den Wert aus der config.ini)")
    parser.add_argument("--spieltag", type=int, help="Bestimmten Spieltag waehlen (spieltagIndex)")
    parser.add_argument("--alle-spieltage", dest="alle_spieltage", action="store_true",
                        help="Tipps ueber ALLE Spieltage verteilt eintragen (gesperrte Spiele werden uebersprungen)")
    parser.add_argument("--inspect", action="store_true",
                        help="Nur die erkannten Spiele anzeigen, nichts eintragen/absenden")
    parser.add_argument("--list-tipprunden", action="store_true",
                        help="Eigene Tipprunden (Slugs) anzeigen und beenden")
    parser.add_argument("--vorlage", metavar="DATEI",
                        help="Excel-Vorlage mit ALLEN verfuegbaren Spielen erzeugen (Tore leer) und beenden")
    parser.add_argument("--dump-html", metavar="DATEI",
                        help="Roh-HTML der Tippabgabe-Seite speichern (zum Debuggen)")
    parser.add_argument("--override", action="store_true",
                        help="Bereits abgegebene Tipps ueberschreiben (Standard: solche Spiele auslassen)")
    parser.add_argument("--yes", action="store_true", help="Ohne Rueckfrage absenden")
    args = parser.parse_args()

    email, passwort, tipprunde_cfg = load_config(args.config)
    tipprunden = parse_tipprunden(args.tipprunde or tipprunde_cfg)

    session = create_session()
    print("Melde an als {} ...".format(email))
    if not login(session, email, passwort):
        sys.exit("Login fehlgeschlagen. Bitte email/passwort in der config.ini pruefen.")
    print("Login erfolgreich.")

    if args.list_tipprunden:
        runden = list_tipprunden(session)
        if not runden:
            print("Keine Tipprunden gefunden.")
        else:
            print("\nDeine Tipprunden (Slug -> Name):")
            for slug, name in runden.items():
                print("  {}  ->  {}".format(slug, name or "?"))
        return

    if not tipprunden:
        sys.exit("Kein Tipprunden-Slug angegeben. Setze 'tipprunde' in der config.ini "
                 "(mehrere durch Komma getrennt) oder nutze --tipprunde, bzw. zeige mit "
                 "--list-tipprunden deine Runden an.")

    mehrere = len(tipprunden) > 1

    # --- Excel-Vorlage mit allen Spielen erzeugen ---
    if args.vorlage:
        quelle = tipprunden[0]  # beide Runden haben dieselben Spiele -> erste reicht
        print("Sammle alle Spiele aus Tipprunde '{}' ...".format(quelle))
        games = collect_all_games(session, quelle)
        if not games:
            sys.exit("Keine Spiele gefunden -- ist die Tippabgabe schon offen?")
        if Path(args.vorlage).exists():
            print("Hinweis: '{}' wird ueberschrieben.".format(args.vorlage))
        write_vorlage(args.vorlage, games)
        print("\n{} Spiele in '{}' geschrieben (Tore noch leer -- bitte ausfuellen).".format(
            len(games), args.vorlage))
        return

    # --- Nur anschauen, nichts eintragen/absenden ---
    if args.inspect:
        for tr in tipprunden:
            print("\n=== Tipprunde: {} ===".format(tr))
            _, _, form, games = load_tippform(session, tr, args.spieltag, args.dump_html, mehrere)
            if form is None:
                print("Kein Tippformular gefunden (Slug korrekt? eingeloggt? Tippabgabe offen?).")
                continue
            print_inspect(games)
        return

    # --- Tipps einlesen (einmal -- gelten fuer alle Runden gleich) ---
    if not Path(args.xlsx).exists():
        sys.exit("Excel-Datei '{}' nicht gefunden.".format(args.xlsx))
    tips = read_tips(args.xlsx)
    print("{} Tipp-Zeilen aus '{}' gelesen.".format(len(tips), args.xlsx))

    # --- Plaene bauen: pro Tipprunde (im --alle-spieltage-Modus zusaetzlich pro Spieltag) ---
    plans = []
    matched_all = set()
    for tr in tipprunden:
        print("\n=== Tipprunde: {} ===".format(tr))
        if args.alle_spieltage:
            leer = 0
            for idx in range(1, 61):
                plan, keys, hat_spiele = plan_page(session, tr, idx, tips, args.override)
                matched_all |= keys
                if plan:
                    plans.append(plan)
                if hat_spiele:
                    leer = 0
                else:
                    leer += 1
                    if leer >= 2:
                        break
        else:
            plan, keys, _ = plan_page(session, tr, args.spieltag, tips, args.override)
            matched_all |= keys
            if plan:
                plans.append(plan)

    # --- Tipps, die nirgends ein passendes Spiel gefunden haben ---
    offen = [t for t in tips
             if (normalize_team(t["heim"]), normalize_team(t["gast"])) not in matched_all]
    if offen:
        print("\nNICHT zugeordnet (Schreibweise pruefen, oder Spiel bereits gesperrt/gestartet):")
        for t in offen:
            print("  {} vs {}".format(t["heim"], t["gast"]))

    if not plans:
        print("\nNichts einzutragen. Ende.")
        return

    # --- Eine Bestaetigung fuer alles ---
    gesamt = sum(len(p["to_submit"]) for p in plans)
    if not args.yes:
        antwort = input("\n{} Tipps in {} Tipprunde(n) jetzt absenden? [j/N] ".format(
            gesamt, len(tipprunden))).strip().lower()
        if antwort not in ("j", "ja", "y", "yes"):
            print("Abgebrochen. Es wurde nichts gesendet.")
            return

    # --- Absenden + Kontrolle pro Vorgang ---
    for plan in plans:
        ok, total = submit_plan(session, plan)
        st = "" if plan.get("spieltag") is None else " Spieltag {}".format(plan["spieltag"])
        print("[{}{}] Abgesendet. Bestaetigt gespeichert: {} von {} Tipps.".format(
            plan["tipprunde"], st, ok, total))
        if ok != total:
            print("    Achtung: Nicht alle Tipps bestaetigt -- bitte auf kicktipp nachsehen.")


if __name__ == "__main__":
    main()
