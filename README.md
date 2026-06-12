# kicktipp Auto-Tipper

Trägt Tipps aus einer Excel-Datei automatisch in eine oder mehrere kicktipp-Tipprunden ein.
Du pflegst die Tipps selbst in einer Tabelle, das Skript loggt sich ein, gleicht die
Spiele ab und trägt die Ergebnisse ein – mit Vorschau und Rückfrage, bevor etwas
abgesendet wird.

**Voraussetzungen:** Python 3.8 oder neuer und ein kicktipp-Konto.

## Einrichtung (einmalig)

1. Repo holen und Abhängigkeiten installieren:
   ```
   git clone https://github.com/campermann/kicktipp-tipper.git
   cd kicktipp-tipper
   pip install -r requirements.txt
   ```
2. Zugangsdaten hinterlegen: `config.example.ini` nach `config.ini` kopieren und
   E-Mail, Passwort und den Tipprunden-Slug eintragen.
   - Den Slug findest du in der URL deiner Tipprunde (`kicktipp.de/<slug>/`) oder per
     `python kicktipp_tipper.py --list-tipprunden`.
   - **Mehrere Tipprunden** mit Komma trennen – dieselben Tipps gehen dann in alle:
     `tipprunde = runde-eins, runde-zwei`.
   - **`config.ini` enthält dein Passwort – nicht weitergeben.**
3. Tippliste erzeugen lassen und ausfüllen (siehe „Die Excel-Datei").

## Die Excel-Datei

**Am einfachsten erzeugen lassen** – holt alle verfügbaren Spiele direkt von kicktipp
(mit exakten Teamnamen), du füllst nur noch die Tore aus:
```
python kicktipp_tipper.py --vorlage tipps.xlsx
```
Das schreibt eine Datei mit den Spalten `Spieltag, Datum, Heim, Gast, TippHeim, TippGast`.
Trage in `TippHeim`/`TippGast` deine Tore ein, die Spalten `Spieltag`/`Datum` dienen nur
der Orientierung und werden beim Eintragen ignoriert. Spiele mit noch offenem Gegner
(K.-o.-Runde) werden weggelassen.

Zum Eintragen reichen vier Spalten (Reihenfolge egal, Schreibweise flexibel):

| Heim          | Gast      | TippHeim | TippGast |
|---------------|-----------|----------|----------|
| FC Bayern     | Dortmund  | 2        | 1        |
| Leverkusen    | Stuttgart | 1        | 1        |

- Bei selbst angelegten Dateien müssen die **Teamnamen wie auf kicktipp** geschrieben
  sein (Groß-/Kleinschreibung und Umlaute werden ignoriert, der Rest muss passen).
  Wie kicktipp die Teams nennt, zeigt `--inspect`.
- Zeilen ohne Tipp werden übersprungen.

## Benutzung

**Erst die Spiele anschauen (liest nichts ein, sendet nichts):**
```
python kicktipp_tipper.py --inspect
```
Zeigt alle erkannten Spiele mit den exakten Teamnamen. Daran richtest du deine
Excel-Schreibweise aus.

**Tipps eintragen** (in alle in der `config.ini` hinterlegten Tipprunden):
```
python kicktipp_tipper.py tipps.xlsx
```
Bearbeitet den aktuell offenen Spieltag, zeigt eine Vorschau und fragt vor dem Absenden
nach. Danach lädt das Skript die Seite neu und meldet, wie viele Tipps bestätigt
gespeichert wurden.

**Alle Spieltage auf einmal:**
```
python kicktipp_tipper.py tipps.xlsx --alle-spieltage
```

> **Empfohlener erster Lauf:** zuerst ohne `--alle-spieltage` nur den aktuellen Spieltag
> eintragen und auf kicktipp gegenchecken. Wenn das passt, mit `--alle-spieltage` den Rest.

Nützliche Optionen:
- `--vorlage tipps.xlsx` – Excel mit allen verfügbaren Spielen erzeugen (Tore leer)
- `--alle-spieltage` – Tipps über **alle** Spieltage verteilt eintragen (statt nur den
  aktuellen). Bereits gestartete/gesperrte Spiele werden automatisch übersprungen.
- `--spieltag 5` – einen bestimmten Spieltag wählen
- `--override` – bereits abgegebene Tipps überschreiben (Standard: solche Spiele auslassen)
- `--yes` – ohne Rückfrage absenden
- `--tipprunde slug` – Tipprunde(n) direkt angeben und den Wert aus der `config.ini`
  überschreiben (mehrere mit Komma)
- `--config datei.ini` – andere Konfigurationsdatei nutzen (Standard: `config.ini`)
- `--dump-html seite.html` – Roh-HTML der Seite speichern (zum Debuggen)

## Fehlersuche

- **Login fehlgeschlagen:** E-Mail/Passwort in der `config.ini` prüfen.
- **„Kein Tippformular gefunden":** Stimmt der Tipprunden-Slug? Ist die Tippabgabe
  für den Spieltag schon offen? Slugs zeigt `--list-tipprunden`.
- **Tipps werden nicht zugeordnet:** Teamnamen mit `--inspect` abgleichen — die
  Schreibweise in der Excel muss zu kicktipp passen.
- Für alles Weitere: `--dump-html seite.html` speichert das Roh-HTML zum Debuggen.

## Hinweise

- Kein offizielles kicktipp-Feature; das Skript bedient die normale Webseite. Bei
  größeren HTML-Änderungen auf kicktipp kann eine Anpassung nötig werden.
- Nur für den eigenen Account / die eigenen Tipps gedacht. Bitte fair bleiben und
  die Nutzungsbedingungen von kicktipp beachten — Nutzung auf eigene Verantwortung.
- `config.ini` und deine Tippdateien (`*.xlsx`) stehen in der `.gitignore` und
  landen nicht im Repository.
- Lizenz: [MIT](LICENSE).
