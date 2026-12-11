# UnitsX – Store-Material (Partner Center)

Vorlagen zum Kopieren in Partner Center → *Marketplace offers → Office add-in*. Feldnamen können im Partner Center abweichen; Längenbegrenzungen und Bildformate dort prüfen.

## Packages

- Manifest: <https://piskernik.github.io/UnitsX/manifest.xml> (herunterladen und hochladen)
- ID `d50bf9af-ed4a-4236-a82c-728fa782195f` = veröffentlichte Version. Die Dev-Version hat eine eigene ID (`manifest.dev.xml`, siehe `scripts/dev-manifest.js`).
- Bei jeder Manifest-Änderung nach der Veröffentlichung `<Version>` in `manifest.xml` erhöhen und neu einreichen.

## Properties

| Feld | Wert |
|---|---|
| Kategorie | Productivity (zweite: Data + Analytics, falls angeboten) |
| Anwendung | Excel |
| Datenschutz (Privacy policy) | <https://piskernik.github.io/UnitsX/support.html#privacy> |
| Support | <https://piskernik.github.io/UnitsX/support.html> |
| Nutzungsbedingungen | Microsoft-Standardvertrag, oder Link auf <https://github.com/piskernik/UnitsX/blob/main/LICENSE> (MIT) |
| Preis | kostenlos |
| Märkte | alle |

## Store-Icon

`design/store/icon-300.png` (300 × 300 PNG, erzeugt mit `npm run icons`).

---

## Listing English (en-US)

**Name:** UnitsX

**Summary** (short description, ≤ 100 characters):

> Calculate with physical units in Excel: m³/h × h = m³, unit conversion, °C, kWh and more.

**Description:**

> UnitsX brings physical units to Excel. Type `u: A1*B1` into a cell – with `3 m³/h` in A1 and `2 h` in B1 the result is `6 m³`. UnitsX converts, cancels and checks units for you, so incompatible units are flagged instead of silently giving wrong numbers.
>
> **Features**
>
> - Quick entry: `u: A1*B1 + 2 m³` becomes a formula with real cell references
> - Point mode: `=u(A1*B1)` – click cells as usual
> - Formula editor in the task pane with click-to-insert references
> - Unit conversion: `to(A1, l/min)`, `to(20 °C, °F)`, `to(100 PS, kW)`
> - Sensible result units: the first operand's unit for `+`, `−`, `sum`, `min`, `max`; units of the same kind are cancelled (`l/min × h → l`)
> - Hundreds of units with SI prefixes: length, area, volume, mass, time, temperature, energy, power, pressure, electrical and more – searchable in the help
> - Readable output: `m³`, `kW·h`, `W / (m²·K)`
> - Results are Excel data types with `Value`, `Unit` and `Formula` fields (`=C1.Value`)
> - Fix ordinary formulas: `=SUM(C1:C3)` over unit cells returns `#VALUE!` – right-click → *UnitsX: Fix formula*, or let UnitsX fix it automatically
> - English and German user interface
>
> UnitsX calculates entirely within Excel. No sign-in, no data collection.

**Keywords:** units, unit conversion, physical units, engineering, SI units, physics, measurement, converter

**Screenshots:** see *Screenshots* below (captions in English).

---

## Listing Deutsch (de-DE)

**Name:** UnitsX

**Zusammenfassung** (Kurzbeschreibung, ≤ 100 Zeichen):

> Rechnen mit physikalischen Einheiten in Excel: m³/h × h = m³, Umrechnung, °C, kWh und mehr.

**Beschreibung:**

> UnitsX bringt physikalische Einheiten in Excel. `u: A1*B1` in eine Zelle tippen – mit `3 m³/h` in A1 und `2 h` in B1 ergibt sich `6 m³`. UnitsX rechnet um, kürzt und prüft Einheiten. Unverträgliche Einheiten werden gemeldet, statt stillschweigend falsche Zahlen zu liefern.
>
> **Funktionen**
>
> - Schnelleingabe: `u: A1*B1 + 2 m³` wird zur Formel mit echten Zellbezügen
> - Zeigemodus: `=u(A1*B1)` – Zellen wie gewohnt anklicken
> - Formeleditor in der Taskpane, Bezüge per Klick einfügen
> - Umrechnen: `to(A1, l/min)`, `to(20 °C, °F)`, `to(100 PS, kW)`
> - Sinnvolle Ergebniseinheiten: bei `+`, `−`, `sum`, `min`, `max` die des ersten Operanden; gleichartige Einheiten werden gekürzt (`l/min × h → l`)
> - Hunderte Einheiten mit SI-Präfixen: Länge, Fläche, Volumen, Masse, Zeit, Temperatur, Energie, Leistung, Druck, Elektrik und mehr – in der Hilfe durchsuchbar
> - Lesbare Ausgabe: `m³`, `kW·h`, `W / (m²·K)`
> - Ergebnisse sind Excel-Datentypen mit den Feldern `Wert`, `Einheit` und `Formel` (`=C1.Wert`)
> - Normale Formeln korrigieren: `=SUMME(C1:C3)` über Einheiten-Zellen liefert `#WERT!` – Rechtsklick → *UnitsX: Formel korrigieren* oder automatisch
> - Bedienoberfläche auf Deutsch und Englisch
>
> UnitsX rechnet vollständig in Excel. Keine Anmeldung, keine Datenerhebung.

**Stichwörter:** Einheiten, Einheitenumrechnung, physikalische Einheiten, Technik, SI-Einheiten, Physik, Umrechner

---

## Screenshots

Format nach meinem Stand 1366 × 768 px (im Partner Center prüfen), PNG. Excel im hellen Design, Fenster auf diese Größe bringen, Zoom so, dass die Zellen gut lesbar sind. Je Sprache ein Satz (englische Excel-Oberfläche für en-US, deutsche für de-DE) – oder ein englischer Satz für beide.

| # | Motiv | Inhalt | Bildunterschrift (en / de) |
|---|---|---|---|
| 1 | Quick entry | Kleine Tabelle: A2:A4 Durchfluss (`3 m^3/h` …), B2:B4 Dauer (`2 h` …), C2:C4 Ergebnis (`6 m³` …); eine Zelle mit `u: A5*B5` im Bearbeitungsmodus | Type u: and calculate with units / Mit u: tippen und mit Einheiten rechnen |
| 2 | Data type card | Klick auf das Symbol einer Ergebniszelle → Karte mit Value/Unit/Formula | Results are data types with value, unit and formula / Ergebnisse sind Datentypen mit Wert, Einheit und Formel |
| 3 | Conversion | Spalte mit `to(…, l/min)`, `to(20 °C, °F)`, `to(100 PS, kW)` und Ergebnissen | Convert between hundreds of units / Zwischen Hunderten Einheiten umrechnen |
| 4 | Task pane | Taskpane rechts mit Reiter Hilfe → Einheiten, Suche „pressure“/„druck“ | Searchable unit list and help / Durchsuchbare Einheitenliste und Hilfe |
| 5 | Fix formula | `=SUM(C2:C4)` mit `#VALUE!`, Rechtsklick-Menü mit *UnitsX: Fix formula* sichtbar | Fix ordinary Excel formulas with one click / Normale Excel-Formeln mit einem Klick korrigieren |

Ablage: `design/store/screenshot-<nr>-<sprache>.png`.

Demo-Mappe für Screenshots und Video: `design/store/demo.xlsx` (Blätter „Demo (en)“ und „Demo (de)“, Zoom 175 %). Spalten A:B sind als Text formatiert, Spalte C bleibt leer und wird live eingegeben.

---

## Video (60–90 s, ohne Sprecher)

**Vorbereitung**
- `design/store/demo.xlsx` öffnen und das passende Blatt wählen. Die Taskpane muss geschlossen sein, Zelle C2 ausgewählt.
- Excel im hellen Design. Das Fenster auf 1920 × 1080 oder 1280 × 720 bringen.
- Kontoname und E-Mail oben rechts nicht ins Bild nehmen. *Nicht stören* einschalten.
- Aufnahme mit ⌘⇧5, *Ausgewählten Bereich aufnehmen*, unter *Optionen* *Mausklicks anzeigen* aktivieren. Jede Szene als eigenen Clip aufnehmen.
- Langsam tippen und nach jedem Enter etwa 1 s warten, bis das Ergebnis erscheint.

**Szenen**

| # | Dauer | Aktion (exakte Eingaben) | Erwartet | Einblendung en | Einblendung de |
|---|---|---|---|---|---|
| 0 | 3 s | Titelkarte: Icon `design/store/icon-300.png` und Schriftzug | – | UnitsX – Calculate with physical units in Excel | UnitsX – Mit physikalischen Einheiten in Excel rechnen |
| 1 | 15 s | In C2 `u: A2*B2` eingeben und Enter drücken. Danach C3 `u: A3*B3`, C4 `u: A4*B4`, C5 `u: A5*B5` (Tippen im Schnitt beschleunigen) | C2:C5 zeigen `6 m³`, `15 m³`, `12 m³`, `8 m³` | Type u: and calculate with units | Mit u: tippen und mit Einheiten rechnen |
| 2 | 8 s | Auf das Datentyp-Symbol in C2 klicken, kurz stehen lassen, schließen | Karte mit Formula `A2*B2`, Value `6`, Unit `m³` | Results keep value, unit and formula | Ergebnisse behalten Wert, Einheit und Formel |
| 3 | 15 s | In B9 `u: to(A9, l/min)`, in B10 `u: to(A10, °F)`, in B11 `u: to(A11, kW)` | `50 l / min`, `68 °F`, ca. `73.55 kW` | Convert between hundreds of units | Zwischen Hunderten Einheiten umrechnen |
| 4 | 15 s | In C6 `=SUM(C2:C5)` (de: `=SUMME(C2:C5)`) eingeben, `#VALUE!` bzw. `#WERT!` zeigen. Rechtsklick auf C6 und *UnitsX: Fix formula* bzw. *Formel korrigieren* | C6 zeigt `41 m³` | Fix ordinary Excel formulas with one click | Normale Excel-Formeln mit einem Klick korrigieren |
| 5 | 10 s | C2 auswählen, im Menüband *u: ⇄ Formula* klicken, dann noch einmal | C2 zeigt den Text `u: A2*B2`, danach wieder `6 m³` | Switch between u: text and formula | Zwischen u:-Text und Formel umschalten |
| 6 | 12 s | *UnitsX Help* öffnen, Reiter Hilfe, Abschnitt Einheiten aufklappen, „pressure“ bzw. „druck“ in die Suche tippen | Druckeinheiten (Pa, bar, psi …) | Searchable unit list and help | Durchsuchbare Einheitenliste und Hilfe |
| 7 | 4 s | Endkarte | – | Free · piskernik.github.io/UnitsX | Kostenlos · piskernik.github.io/UnitsX |

**Schnitt (iMovie oder Clipchamp)**
- Pausen herausschneiden und Tipppassagen 1,5- bis 2-fach beschleunigen.
- Einblendungen jeweils unten oder oben als Titel setzen, die über die ganze Szene stehen bleiben.
- Optional leise lizenzfreie Musik. Export als 1080p MP4.

**Veröffentlichen**
- YouTube, Sichtbarkeit *Nicht gelistet*.
  - Titel: „UnitsX – Calculate with physical units in Excel“
  - Beschreibung: kurzer Text aus dem Listing und der Link https://piskernik.github.io/UnitsX/support.html
- Den Link im Partner Center beim Listing eintragen. Optional auch auf `support.html` einbinden.

---

## Notes for certification (Testhinweise, Englisch)

> UnitsX is a free Excel add-in for calculating with physical units. No sign-in or account is required. It uses a shared runtime with custom functions (namespace UX), ribbon commands, a context menu command and a task pane.
>
> **Test steps**
>
> 1. Open a blank workbook. On the Home tab, the group "UnitsX" appears with "UnitsX Help" and "u: ⇄ Formula". Click "UnitsX Help" – the task pane opens and shows "active" at the top right.
> 2. Enter `3 m^3/h` in A1 and `2 h` in B1 (as text).
> 3. In C1 type `u: A1*B1` and press Enter. Expected: C1 becomes `=UX.U("$1*$2",A1,B1)` and shows `6 m³`.
> 4. Click the data type icon in C1. Expected: a card with Formula `A1*B1`, Value `6` and Unit `m³`.
> 5. In C2 enter `=UX.U("to($1, l/min)",A1)`. Expected: `50 l / min`.
> 6. In C3 enter `=C1*2`. Expected: `#VALUE!` (Excel cannot calculate with data types). Right-click C3 → "UnitsX: Fix formula". Expected: C3 becomes `=UX.U("$1*2",C1)` and shows `12 m³`.
> 7. Select C1, click "u: ⇄ Formula" on the ribbon. Expected: C1 shows the text `u: A1*B1`. Click again: formula and `6 m³` are back.
> 8. Task pane → Help → Units: type "pressure" into the search field. Expected: pressure units (Pa, bar, psi …).
> 9. Task pane → ⚙ Settings → Language: switch between English and Deutsch. Expected: the task pane changes language.
> 10. Keyboard shortcut for "u: ⇄ Formula": Ctrl+Alt+Shift+U (Windows/web), Command+Shift+U (Mac).
>
> Further help and examples: https://piskernik.github.io/UnitsX/support.html
