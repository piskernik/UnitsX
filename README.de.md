# UnitsX – Rechnen mit physikalischen Einheiten in Excel

[English](README.md) · **Deutsch**

Office.js-Add-in für Excel (Shared Runtime), das Berechnungen mit Einheiten über [math.js](https://mathjs.org/) ermöglicht:

| A        | B     | C                         | Ergebnis    |
|----------|-------|---------------------------|-------------|
| 3 m^3/h  | 2 h   | `=UX.U("$1*$2";A1;B1)`    | `6 m³`      |
| 3 m^3/h  |       | `=UX.U("to($1, l/min)";A1)` | `50 l / min` |
| 3 m^3/h  | 2 h   | `=UX.U("$1+$2";A1;B1)`    | `#WERT!`    |

## Installation

UnitsX ist (noch) nicht im Microsoft Store. Installiert wird es über das Manifest von GitHub Pages: **[manifest.xml](https://piskernik.github.io/UnitsX/manifest.xml)** (Rechtsklick → Speichern). Die Programmdateien werden von dort geladen, Updates kommen also automatisch.

**Excel für Windows (Desktop)**

Excel für Windows lädt Add-ins aus eigenen Manifesten nur über einen **freigegebenen Ordner** (Netzwerkpfad wie `\\PC-NAME\UnitsX`) – nicht aus einem lokalen Pfad wie `C:\UnitsX` und nicht von einer Webadresse.

1. **Ordner anlegen und Manifest herunterladen.** **PowerShell** öffnen (Start → „PowerShell“ eintippen) und eingeben:
   ```powershell
   New-Item -ItemType Directory -Force C:\UnitsX
   Invoke-WebRequest https://piskernik.github.io/UnitsX/manifest.xml -OutFile C:\UnitsX\manifest.xml
   hostname
   ```
   `hostname` zeigt den Computernamen, z. B. `DESKTOP-ABC123`.
2. **Ordner freigeben.** Im Explorer Rechtsklick auf `C:\UnitsX` → *Eigenschaften* → Reiter *Freigabe* → *Freigeben…* → eigenen Benutzer belassen → *Freigeben* → *Fertig*. Angezeigt wird der Netzwerkpfad, z. B. `\\DESKTOP-ABC123\UnitsX`.
3. **Ordner in Excel als vertrauenswürdigen Katalog eintragen.** *Datei → Optionen → Trust Center → Einstellungen für das Trust Center… → Kataloge vertrauenswürdiger Add-Ins*:
   - *Katalog-URL*: der Netzwerkpfad aus Schritt 2, z. B. `\\DESKTOP-ABC123\UnitsX`
   - *Katalog hinzufügen* klicken
   - beim neuen Eintrag *Im Menü anzeigen* anhaken
   - beide Dialoge mit *OK* schließen
4. **Excel vollständig neu starten.** Alle Excel-Fenster schließen; im Zweifel verbliebene Prozesse in PowerShell beenden:
   ```powershell
   Stop-Process -Name EXCEL -Force -ErrorAction SilentlyContinue
   ```
5. **Add-in einfügen.** Mappe öffnen → *Start → Add-Ins → Weitere Add-Ins* (ältere Versionen: *Einfügen → Meine Add-Ins*) → Reiter **FREIGEGEBENER ORDNER** → **UnitsX** → *Hinzufügen*. Im Reiter *Start* erscheint die Gruppe **UnitsX**. Fehlt sie in einer anderen Mappe, auf dieselbe Weise erneut einfügen.

Wenn es nicht klappt:

- *UnitsX erscheint nicht unter „Freigegebener Ordner“:* Ist *Im Menü anzeigen* angehakt, ist der Katalog ein Netzwerkpfad (`\\…`), und war Excel wirklich ganz beendet?
- *Nach einem Update lädt weiter die alte Version:* Excel schließen und den Add-in-Cache von Office leeren:
  ```powershell
  Stop-Process -Name EXCEL -Force -ErrorAction SilentlyContinue
  Remove-Item "$env:LOCALAPPDATA\Microsoft\Office\16.0\Wef\*" -Recurse -Force
  ```
- *Deinstallieren:* Katalogeintrag im Trust Center entfernen, `C:\UnitsX` löschen und die Freigabe aufheben.

**Excel für Mac (Desktop)**

1. **Manifest in den Add-in-Ordner von Excel kopieren.** Im **Terminal** (Spotlight → „Terminal“):
   ```sh
   mkdir -p ~/Library/Containers/com.microsoft.Excel/Data/Documents/wef
   curl -o ~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/UnitsX.manifest.xml https://piskernik.github.io/UnitsX/manifest.xml
   ```
   Ohne Terminal: Manifest herunterladen, im Finder *Gehe zu → Gehe zum Ordner …* wählen, `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef` einfügen (fehlt der Ordner `wef` unter `Documents`, ihn anlegen) und die Datei hineinkopieren.
2. **Excel mit ⌘Q beenden** und neu starten (Fenster schließen reicht nicht).
3. **Add-in einfügen.** Mappe öffnen → *Start → Add-Ins* → **Entwickler-Add-Ins** → **UnitsX**. Im Reiter *Start* erscheint die Gruppe **UnitsX**.

Wenn es nicht klappt:

- *Nach einem Update lädt weiter die alte Version:* Excel mit ⌘Q beenden und den Cache leeren:
  ```sh
  rm -rf ~/Library/Containers/com.microsoft.Excel/Data/Library/Application\ Support/Microsoft/Office/16.0/Wef/*
  ```
- *Deinstallieren:* `UnitsX.manifest.xml` aus dem Ordner `wef` löschen und Excel neu starten.

**Excel im Web** (excel.cloud.microsoft, auch mit privatem Microsoft-Konto)

1. Manifest herunterladen.
2. Mappe öffnen → *Start → Add-Ins → Weitere Add-Ins* → *Meine Add-Ins* → *Mein Add-In hochladen* → Manifestdatei auswählen → *Hochladen*.
3. Hochgeladene Add-ins bleiben unter Umständen nur für die aktuelle Sitzung aktiv; fehlt UnitsX später, erneut hochladen.

**Firmen:** Ein Admin lädt das Manifest im Microsoft 365 Admin Center unter *Einstellungen → Integrierte Apps* hoch und weist es Benutzern oder Gruppen zu.

Nach der Installation: `u: 3 m^3/h * 2 h` in eine Zelle tippen → `6 m³`. Hilfe: *Start → UnitsX-Hilfe*. Damit eine Mappe UnitsX beim nächsten Öffnen automatisch lädt, sie nach der ersten Nutzung einmal speichern.

## Verwendung

### Schnelleingabe mit `u:`

Eingaben, die mit `u:` beginnen, werden beim Bestätigen automatisch umgeschrieben:

```
u: A2*B2 + C2      →   =UX.U("$1*$2 + $3";A2;B2;C2)
u: sum(A2:A10)     →   =UX.U("sum($1)";A2:A10)
u: 'Blatt 1'!A1/h  →   =UX.U("$1/h";'Blatt 1'!A1)
```

- Zellbezüge **groß** (A1, $B$2, A2:A10, Blatt1!A1, 'Blatt 1'!A1), Einheiten **klein** (`m3` ist eine Einheit, `M3` eine Zelle).
- Gleicher Bezug → gleicher Platzhalter.
- Innerhalb von `"…"` wird nichts ersetzt.
- Die Bezüge stehen als echte Excel-Argumente in der Formel – Excel verwaltet Abhängigkeiten, Kopieren und Einfügen von Zeilen selbst.

### Eingabe mit Zeigemodus: `=u(…)`

Beginnt die Eingabe mit `=`, funktioniert Excels Zeigemodus – Zellen und Bereiche lassen sich anklicken:

```
=u(A1*B1 + "2 m^3")        →   =UX.U("$1*$2 + (2 m^3)";A1;B1)
=u(to(A1; "l/min"))        →   =UX.U("to($1,(l/min))";A1)
=u(SUMME(A2:A10)*3*m^3/h)  →   =UX.U("sum($1)*3*m^3/h";A2:A10)
```

- Der Inhalt muss gültige Excel-Syntax sein: Einheiten in Anführungszeichen oder mit `*` verbunden. Ohne Anführungszeichen gehen keine Einheiten mit Ziffern (`m3` ist die Zelle M3) und nicht `c`/`r`.
- Excel-Funktionen werden übersetzt (`SUMME` → `sum`, `MITTELWERT` → `mean`, `LN` → `log`, `PI()` → `pi`, sonst Kleinschreibung), `<>` → `!=`, `50%` → `(50/100)`.
- Nicht unterstützt: `&`, Matrixkonstanten `{…}`, ganze Spalten/Zeilen (`A:A`), Formeln mit mehr als `u(…)` (`=2*u(A1)`).

### Formeleditor (Taskpane)

Ausdruck in `u:`-Syntax (Einheiten ohne Anführungszeichen) in der Taskpane eingeben, Bezüge per Klick ins Blatt:

1. Zielzelle markieren, ins Editorfeld klicken – eine vorhandene `UX.U`-/`=u(…)`-Formel wird geladen.
2. Klick bzw. Bereichsauswahl im Blatt fügt den Bezug an der Cursorposition ein (weitere Auswahl ohne Tippen ersetzt ihn, wie im Zeigemodus; andere Blätter mit Blattname).
3. Zum Weitertippen wieder ins Feld klicken (Add-ins können den Fokus nicht aus dem Blatt zurückholen).
4. Enter = übernehmen, Esc = abbrechen. Darunter steht die erzeugte Formel als Vorschau.

### Bearbeiten (Rückwandlung)

Zellen mit `UX.U`-Formeln markieren und *Start → UnitsX → u: ⇄ Formel* wählen – oder **⌘⇧U** (Mac) bzw. **Ctrl+Alt+Shift+U** (Windows/Web; in der Taskpane unter ⚙ Einstellungen änderbar), oder den Button in der Taskpane:

```
=UX.U("$1*$2 + $3";A2;B2;C2)   →   u: A2*B2 + C2
```

Text bearbeiten, mit Enter bestätigen – die Formel wird neu erzeugt. Bleibt der Text unverändert (Enter auf unverändertem Inhalt löst in Excel kein Änderungsereignis aus), wird die Zelle beim Verlassen der Auswahl wieder zur Formel. Der Befehl schaltet um: erneut auf `u:`-Text angewendet, erzeugt er sofort die Formel. Zahlen- und Textargumente werden eingesetzt (`"3 m^3/h"` → `(3 m^3/h)`). Nicht umgewandelt (mit Begründung in der Taskpane) werden Formeln, die sich nicht verlustfrei zurückschreiben lassen: verschachtelte Aufrufe (`=2*UX.U(…)`), berechnete Argumente (`SUM(A1:A3)`) oder Ausdrücke mit zellbezugartigen Namen.

### Fehlerhafte Formeln korrigieren

Normale Excel-Formeln mit UnitsX-Zellen liefern `#WERT!`, z. B. `=SUMME(C1:C3)` oder `=C1*2`. Korrektur:

- **Rechtsklick** auf die Zelle(n) → **UnitsX: Formel korrigieren**
- oder **u: ⇄ Formel** (Ribbon, Tastenkürzel, Taskpane) – wandelt Fehlerformeln in der Auswahl mit um
- oder bei offener Taskpane: Fehlerzelle auswählen bzw. Formel eingeben → oben erscheint ein **Korrekturvorschlag** mit „Übernehmen“
- oder **automatisch bei der Eingabe** – Option in der Taskpane unter ⚙ Einstellungen, Standard aus. Greift nur, wenn die Formel einen Fehler liefert, **jede** verwendete Zelle verwertbar ist – Zahl, leer, UnitsX-Ergebnis (Entity) oder Text mit gültiger Einheit wie `3 m^3/h` – und mindestens eine eine Einheit hat. Sonst (z. B. eine Zelle mit `5 Äpfel` oder ein Fehlerwert) bleibt die Formel unverändert; der Vorschlag in der Taskpane erscheint trotzdem. Die Einstellung gilt für das Add-in insgesamt, auch ohne geöffnete Taskpane.

| Excel-Formel | wird zu |
|---|---|
| `=SUMME(C1:C3)` | `=UX.U("sum($1)";C1:C3)` = `u: sum(C1:C3)` |
| `=MITTELWERT(C1:C3)` | `u: mean(C1:C3)` |
| `=MAX(C1:C3;D1)` | `u: max(C1:C3,D1)` |
| `=C1*2` | `u: C1*2` |

Umgewandelt werden nur Formeln, die einen Fehler anzeigen und Zellbezüge enthalten. Nicht übersetzbar: Textverkettung `&`, ganze Spalten `A:A`, Matrixkonstanten. `sum`, `mean`, `min`, `max`, `median` und `count` (`ANZAHL`, `ANZAHL2`) überspringen leere Zellen in Bereichen.

### Funktion `UX.U(Ausdruck; Werte…)`

- `Ausdruck`: math.js-Ausdruck mit Platzhaltern `$1`, `$2`, … für die folgenden Argumente. Innerhalb des Strings gilt math.js-Syntax (Komma als Argumenttrenner, Punkt als Dezimalzeichen), außerhalb deutsche Excel-Syntax (Semikolon).
- `Werte`: beliebig viele Zellen oder Bereiche. Zellinhalte dürfen sein:
  - Zahl
  - Text mit Einheit (`3 m^3/h`, `2 h`, `50 l/min`)
  - UnitsX-Entity (Ergebnis einer anderen `UX.U`-Formel)
  - Bereiche werden zu math.js-Matrizen (z. B. für `sum()`, `max()`)
- Fehler (z. B. unverträgliche Einheiten) → `#WERT!` mit Fehlermeldung im Tooltip.

`min` wird als Einheit Minute behandelt, außer direkt vor `(` (dann Funktion `min()`).

### Einheit des Ergebnisses

| Rechnung | Regel | Beispiel |
|---|---|---|
| `+`, `−`, `sum`, `min`, `max`, `mean`, `median` | Einheit des **ersten** Operanden | `1 km + 300 m` → `1.3 km`, `300 m + 1 km` → `1300 m` |
| `*`, `/` | Einheiten bleiben erhalten, gleichartige werden in die zuerst vorkommende umgerechnet und gekürzt | `3 m^3/h · 2 h` → `6 m³`, `50 l/min · 2 h` → `6000 l`, `10 kW · 2 h` → `20 kW·h` |
| alle | keine automatischen Präfixe, keine Umwandlung in abgeleitete Einheiten | `2 kN · 3 m` → `6 kN·m` (nicht `6 kJ`) |

Eine bestimmte Einheit mit `to()` erzwingen: `to($1*$2, kWh)` → `20 kWh`.

Ganzzahlige Exponenten werden hochgestellt ausgegeben (`m³`, `m / s²`, `s⁻¹`), zusammengesetzte Einheiten mit Malpunkt (`kW·h`, `kg·m / s²`, `W / (m²·K)`). `·` wird bei der Eingabe als Multiplikation gelesen. Bei der Eingabe gehen beide Schreibweisen: `3 m^3/h` und `3 m³/h`. In `=u(…)` Einheiten mit hochgestellten Zeichen in Anführungszeichen setzen.

### Verfügbare Einheiten

Alle Einheiten von [math.js](https://mathjs.org/docs/datatypes/units.html), dazu von UnitsX `°C`/`°F`, `cal*` (also `kcal`) und `PS`. Mit `*` markierte Einheiten akzeptieren SI-Präfixe (`km`, `mA`, `kWh`, `MPa`, `ml` …).

| Größe | Einheiten |
|---|---|
| Länge | `m*`, `in`, `ft`, `yd`, `mi`, `angstrom`, `mil`, `rod`, `chain` |
| Fläche | `m2*`, `hectare`, `acre`, `sqin`, `sqft`, `sqyd`, `sqmi` (oder `m^2`/`m²`, `km²` …) |
| Volumen | `m3*`, `l*`/`L*`, `cc`, `cuin`, `cuft`, `gal`, `qt`, `pt`, `cup`, `floz`, `teaspoon`, `tablespoon`, `bbl`, `obl` |
| Masse | `g*`, `t*`/`tonne*`, `oz`, `lb`/`lbm`, `stone`, `grain`, `cwt` |
| Zeit | `s*`, `min`, `h`, `day`, `week`, `month`, `year`, `decade`, `century` |
| Frequenz | `Hz*` |
| Winkel | `rad*`, `deg*`, `grad*`, `arcmin`, `arcsec`, `cycle` |
| Temperatur | `K*`, `°C` (= `degC*`), `°F` (= `degF*`), `degR*` |
| Kraft | `N*`, `dyn*`, `lbf`, `kgf`, `kip*` |
| Energie | `J*`, `Wh*`, `cal*` (`kcal`), `eV*`, `BTU*`, `erg*` |
| Leistung | `W*`, `PS`, `VA*`, `VAR*`, `hp` |
| Druck | `Pa*`, `bar*`, `atm`, `psi`, `torr`, `mmHg`, `mmH2O`, `cmH2O` |
| Elektrisch | `A*`, `V*`, `ohm*`, `C*`, `Ah*`, `F*`, `H*`, `S*` |
| Magnetisch | `Wb*`, `T*` |
| Stoffmenge, Licht | `mol*`, `cd*` |
| Daten | `b*`/`bit*`, `B*`/`byte*`, zusätzlich binäre Präfixe `Ki`, `Mi`, `Gi` … |

Ausgeschriebene Namen und Pluralformen gehen ebenfalls (`meter`, `hours`, `liters`, `newton` …).

**Präfixe:** `q r y z a f p n u m c d da h k M G T P E Z Y R Q`. Mikro wird als `u` geschrieben (`um`, `uF`).

Hinweise:

- **Celsius/Fahrenheit:** Eingabe als `°C` oder `degC`, Ausgabe als `°C` (`to(20 °C, °F)` → `68 °F`). In `=u(…)` in Anführungszeichen setzen: `=u("20 °C")`. Wegen der verschobenen Skala wird `°C` nicht mit anderen Temperatureinheiten gekürzt. Für Temperaturdifferenzen in Produkten wie W/(m²·K) `K` verwenden.
- **Abgeleitete Einheiten** aus Grundeinheiten zusammensetzen: `N m`, `N*m` oder `N·m` (kein `Nm`).
- **Minuten:** `min` ist die Minute. `min(…)` mit Klammer ist die Minimum-Funktion.
- **Kalorie:** `cal` = 4,184 J (thermochemisch), `kcal` = 4,184 kJ. **PS** = 735,49875 W (metrisch, `hp` ist die britische).
- **Nicht vorhanden** sind z. B. `Nm³`, `knot` und Währungen. Ergänzen lassen sie sich mit `math.createUnit` in `src/functions/units.ts`.

### Ergebnis

- Ergebnis mit Einheit → **Entity** mit Anzeige `6 m³` und den Feldern
  - `Wert` / `Value` (Zahl in der angezeigten Einheit, volle Genauigkeit) – z. B. `=C1.Wert`
  - `Einheit` / `Unit` (Text, z. B. `m³`)
  - `Formel` / `Formula` (lesbarer Ausdruck mit Zelladressen, z. B. `A1*B1`)
- Beide Namenssätze sind immer vorhanden – `=C1.Wert` und `=C1.Value` funktionieren in jeder Sprache. Auf der Karte erscheinen nur die Felder der eingestellten Sprache.
- Reine Zahl → Zahl, sonst Text.

Normale Excel-Arithmetik mit Entity-Zellen (`=C1*2`) liefert `#WERT!` – dafür `C1.Wert` oder `UX.U` verwenden.

### Sprache

UnitsX gibt es auf Englisch (Standard) und Deutsch.

- **Taskpane, Meldungen, Fehlertexte in Zellen, Diagnoseprotokoll:** folgen der Excel-Sprache; unter *⚙ Einstellungen → Sprache* fest einstellbar (gilt für alle Mappen). Fehlertexte bereits berechneter Zellen ändern sich nach *Neu berechnen*.
- **Ribbon, Kontextmenü, Add-in-Name, Beschreibung von `UX.U` im Funktionsassistenten:** folgen immer der Excel-Sprache (Manifest-Overrides für `de-DE`, `de-AT`, `de-CH`; der Build erzeugt `functions-de.json` aus den Texten in `webpack.config.js`). Der Funktionsname bleibt in jeder Sprache `UX.U`.
- **Formeln** sind sprachunabhängig: `u:`, `=u(…)`, `UX.U`, Einheiten, Funktionsnamen (`sum`, `to`) und Dezimalpunkt im Ausdruck.
- Neue Sprache: Wörterbuch in `src/i18n.ts` ergänzen, Einheitennamen in `src/taskpane/unitlist.ts`, Overrides in `manifest.xml`.

## Entwicklung

Voraussetzungen: Node (LTS, über fnm), Excel für Microsoft 365 (Desktop).

```sh
npm install
npm start          # Dev-Manifest, Build, Dev-Server auf https://localhost:3000, Sideloading
npm stop
npm run build      # Produktions-Build nach dist/
npm run validate   # Manifest prüfen
npm run icons      # Icons aus design/icons/*.svg nach assets/ rendern (macOS, ImageMagick)
```

**Dev- und veröffentlichte Version:** `manifest.xml` ist das Manifest der veröffentlichten Version (GitHub Pages / Store, ID `d50bf9af-…`). `npm start` erzeugt daraus `manifest.dev.xml` (`scripts/dev-manifest.js`) mit eigener ID und dem Namen **UnitsX Dev** (Ribbon-Gruppe „UnitsX Dev“). Beide Versionen nicht gleichzeitig in Excel laden – beide nutzen den Funktions-Namespace `UX` und schreiben `u:`-Eingaben um. Mappen, die mit einer Version gespeichert wurden, verweisen auf deren ID.

Wichtig unter macOS:

- **Ablauf beim Sideloading:** Excel zuerst starten, dann die Mappe öffnen. Das Add-in **nicht** zusätzlich unter Entwickler-Add-ins aktivieren, wenn die Mappe es bereits geladen hat – sonst laufen zwei Instanzen und Befehle kommen nicht oder falsch an. Umschalten über Ribbon oder Taskpane; das Tastenkürzel erreicht in diesem Zustand das Add-in nicht (Dialog „nicht mehr verfügbar“). Wird Excel direkt mit der Mappe gestartet, erscheint derselbe Dialog.
- Die Taskpane hat unter *⚙ Einstellungen → Diagnose* ein Protokoll aller Add-in-Instanzen (Kennung in `[…]`).

- Excel liest den Sideload-Ordner `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/` nur beim Start. Nach Änderungen am Manifest: `npm stop`, `npm start`, Excel mit ⌘Q beenden, neu öffnen, Add-in unter *Start → Add-ins → Entwickler-Add-ins* aktivieren.
- Bleiben alte Funktionen/Metadaten hängen (`#NAME?`), bei geschlossenem Excel den Cache leeren:
  `~/Library/Containers/com.microsoft.Excel/Data/Library/Application Support/Microsoft/Office/16.0/Wef/`
- Prüfen, ob noch ein alter Dev-Server läuft: `lsof -iTCP:3000 -sTCP:LISTEN`.
- Die Shared Runtime startet beim Öffnen der Mappe (`StartupBehavior.load`). Die Einstellung wird im Dokument gespeichert – Mappe nach dem ersten Aktivieren einmal speichern.

### Struktur

| Datei | Inhalt |
|-------|--------|
| `src/functions/functions.ts` | Custom Function `UX.U` (Metadaten werden aus JSDoc erzeugt) |
| `src/functions/units.ts` | Auswertung mit Einheitenregeln (erster Operand, Kürzen, keine Auto-Präfixe), ohne Office-Abhängigkeit |
| `src/rewriter/parse.ts` | Parser `u: …` ⇄ `=UX.U(...)` und `=u(…)` → `=UX.U(...)`, ohne Office-Abhängigkeit |
| `src/editor/editor.ts` | Formeleditor in der Taskpane (Bezüge per Klick) |
| `src/rewriter/rewriter.ts` | `worksheets.onChanged`-Handler, Startverhalten, Rückwandlung der Auswahl |
| `src/taskpane/` | Einstieg der Shared Runtime, Taskpane mit Reitern Werkzeuge / Hilfe / ⚙ Einstellungen; `unitlist.ts` = Einheitenliste mit Suche |
| `src/fixer/hint.ts` | Korrekturvorschlag und automatische Korrektur fehlerhafter Excel-Formeln |
| `src/i18n.ts` | Übersetzungen Englisch/Deutsch (Taskpane, Meldungen, Fehler, Diagnose), ohne Office-Abhängigkeit |
| `src/taskpane/dom-i18n.ts` | Übersetzt statische Taskpane-Texte (`data-i18n`-Attribute) |
| `design/icons/` | Icon-Quellen (SVG) und Render-Skript |
| `src/shortcuts.json` | Tastenkürzel (über `ExtendedOverrides` im Manifest) |
| `src/support.html` | Support- und Datenschutzseite (`SupportUrl`), Repository-Link wird beim Build eingesetzt |
| `.github/workflows/pages.yml` | Build und Veröffentlichung auf GitHub Pages |
| `manifest.xml` | XML-Manifest der veröffentlichten Version (Namespace `UX`), Englisch mit deutschen Overrides |
| `scripts/dev-manifest.js` | Erzeugt `manifest.dev.xml` (eigene ID, „UnitsX Dev“) für `npm start` |
| `docs/store-listing.md`, `design/store/` | Store-Texte, Testhinweise, Screenshot-Plan, Icon 300 × 300 |
| `webpack.config.js` | Build; enthält Workaround für den `functions.json`-Conflict des Metadaten-Plugins im Watch-Modus |

## Deployment

Test der zentralen Bereitstellung (vom lokalen Dev-Server, nur eigenes Konto): siehe [docs/admin-center.md](docs/admin-center.md).

Produktions-URL beim Build setzen (mit abschließendem `/`); alle `https://localhost:3000/`-URLs im Manifest werden ersetzt:

```sh
UNITSX_URL_PROD=https://unitsx.example.com/ npm run build
```

Dann `dist/` auf einen HTTPS-Server kopieren und `dist/manifest.xml` im Microsoft 365 Admin Center unter *Integrierte Apps* hochladen.

### GitHub Pages

Der Workflow [.github/workflows/pages.yml](.github/workflows/pages.yml) baut bei jedem Push auf `main` und veröffentlicht `dist/` auf GitHub Pages. Die Pages-URL wird automatisch als `UNITSX_URL_PROD` gesetzt, das Manifest wird geprüft.

Einmalig einrichten:

1. Repository auf GitHub anlegen (für Pages im Free-Tarif **öffentlich**) und das Projekt nach `main` pushen
2. *Settings → Pages → Build and deployment → Source:* **GitHub Actions**
3. Workflow unter *Actions* laufen lassen (oder erneut pushen)

Danach erreichbar (Beispiel für Benutzer `name`, Repository `UnitsX`):

| Datei | URL |
|---|---|
| Manifest | `https://name.github.io/UnitsX/manifest.xml` |
| Taskpane | `https://name.github.io/UnitsX/taskpane.html` |
| Support und Datenschutz (`SupportUrl` im Manifest) | `https://name.github.io/UnitsX/support.html` |

Das veröffentlichte Manifest hat dieselbe Add-in-ID wie das Dev-Manifest. Zum Testen der gehosteten Version daher erst `npm stop`, Wef-Cache leeren, dann das Manifest von Pages sideloaden (in den `wef`-Ordner kopieren). Für Microsoft-Store/Admin Center: Version in `manifest.xml` bei jeder Manifest-Änderung erhöhen.

## Offen

- (derzeit nichts)

## Lizenz

[MIT](LICENSE) © 2026 Piskernik Engineering
