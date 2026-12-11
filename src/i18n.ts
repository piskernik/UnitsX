/**
 * Übersetzungen (Englisch = Standard, Deutsch). Ohne Office-Abhängigkeit (testbar mit Node).
 *
 * t("key", { name: value }) ersetzt {name} im Text. Fehlt ein Schlüssel in einer Sprache,
 * gilt Englisch. Neue Sprache: Wörterbuch ergänzen, in LANGS eintragen, Manifest-Overrides ergänzen.
 */

export type Lang = "en" | "de";
export const LANGS: Lang[] = ["en", "de"];

const en = {
  // ---------------------------------------------------------------- Fehlermeldungen (Zellen, Taskpane)
  "err.tooLong": "Expression too long ({len} > {max} characters)",
  "err.formulaEmpty": "Formula is empty",
  "err.uEmpty": "u() is empty",
  "err.noRefs": "Formula contains no cell references",
  "err.parenUnclosed": "Parenthesis not closed",
  "err.uParenUnclosed": "Parenthesis of u( not closed",
  "err.quoteUnclosed": "Quotation mark not closed",
  "err.closingParen": "Closing parenthesis without opening one",
  "err.moreThanU": "Formula contains more than just u(…)",
  "err.moreThanUXU": "Formula contains more than just UX.U(…)",
  "err.concat": "Text concatenation (&) is not supported",
  "err.arrayConst": "Array constants {…} are not supported",
  "err.errorValue": "Formula contains an error value (#…)",
  "err.wholeColumn": "Whole columns/rows (A:A, 1:1) are not supported",
  "err.argRefLike": 'Argument ${n} ("{text}") contains names that look like cell references',
  "err.argComplex": "Argument ${n} ({arg}) is not a simple cell reference, number or text",
  "err.notUXU": "Not a UX.U formula",
  "err.firstArgNotLiteral": "First argument is not a text literal",
  "err.exprRefLike": "Expression contains names that look like cell references (they would be read as references when converted back)",
  "err.placeholderNoArg": "Placeholder ${n} has no argument",
  "err.noValues": "No values",
  "err.unsupportedCell": "Unsupported cell value: {value}",
  "err.selectionTooLarge": "Selection too large (> {max} cells)",
  "err.changedMeanwhile": "{address} has been changed in the meantime",

  // ---------------------------------------------------------------- Diagnoseprotokoll
  "log.runtimeStarted": "Runtime started ({platform})",
  "log.toggleTriggered": "Toggle triggered ({source})",
  "log.fixTriggered": "Fix triggered ({source})",
  "log.toggleResult": "Toggle: {toText}× → u:, {toFormula}× → formula, {fixed}× fixed, {skipped}× skipped",
  "log.toggleFailed": "Toggle failed: {msg}",
  "log.recalc": "Full recalculation",
  "log.rewriterRegistered": "Rewriter registered",
  "log.ownTextSkipped": "Rewriter: own text in {address} skipped",
  "log.rewritten": "Rewriter: {count} cell(s) in {address} → formula ({reason})",
  "log.reasonEdit": "edit",
  "log.reasonLeave": "selection left",
  "log.autoFixOn": "Automatic fix on",
  "log.autoFixOff": "Automatic fix off",
  "log.autoFixed": "Fixed automatically: {address} {formula} → {readable}",
  "log.hint": "Suggestion: {address} {formula} → {readable}",
  "log.hintApplied": "Suggestion applied: {address}",
  "log.langChanged": "Language: {lang}",
  "src.ribbon": "ribbon",
  "src.shortcut": "keyboard shortcut",
  "src.taskpane": "task pane",
  "src.contextMenu": "context menu",

  // ---------------------------------------------------------------- Taskpane: allgemein
  "ui.error": "Error: {msg}",
  "ui.status.loading": "loading",
  "ui.status.ok": "active",
  "ui.status.error": "error",
  "ui.status.okDetail": "Rewriter active – entries starting with “u:” are converted. (Instance {id})",
  "ui.status.errDetail": "Rewriter not active: {msg}",
  "ui.tab.tools": "Tools",
  "ui.tab.help": "Help",
  "ui.tab.settings": "⚙ Settings",
  "ui.tab.settingsTitle": "Settings",

  // Korrekturvorschlag
  "hint.title": "Suggested fix",
  "hint.autoTitle": "Fixed automatically:",
  "hint.for": "for",
  "hint.apply": "Apply",
  "hint.dismiss": "Dismiss",
  "hint.ok": "OK",
  "hint.notApplied": "Not applied: {msg}",
  "cell.title": "Selected cell",
  "cell.notReadable": "(no readable form: {msg})",

  // Werkzeuge
  "ed.title": "Formula editor",
  "ed.info":
    "Click into the field: the active cell becomes the target, an existing UX.U formula is loaded. Clicking in the sheet inserts the reference at the cursor; click into the field again to continue typing. Enter = apply, Esc = cancel.",
  "ed.target": "Target:",
  "ed.placeholder": "e.g. A1*B1 + 2 m³ – insert cells by clicking",
  "ed.apply": "Apply",
  "ed.load": "Load active cell",
  "ed.cancelTitle": "Cancel",
  "ed.cancelled": "Cancelled.",
  "ed.contentNotLoaded": "Content not loaded: {msg}",
  "ed.noTarget": "Choose a target cell first (click into the field or “Load active cell”).",
  "ed.empty": "Expression is empty.",
  "ed.written": "Written: {cell}",
  "ed.notWritten": "Not written: {msg}",
  "tools.selection": "Selection",
  "tools.toggle": "u: ⇄ Formula",
  "tools.toggleTitle": "UX.U formulas ⇄ u: text; faulty Excel formulas (#VALUE!) → UX.U",
  "tools.recalc": "Recalculate",
  "tools.recalcTitle": "Fully recalculate all formulas in the workbook",
  "recalc.running": "Calculating …",
  "recalc.done": "Recalculated ({time}).",
  "res.toText": "{n} cell(s) as u: for editing",
  "res.toFormula": "{n} cell(s) back to formula",
  "res.fixed": "{n} faulty formula(s) converted to UX.U",
  "res.nothing": "No UX.U formulas, u: texts or fixable faulty formulas in the selection.",
  "res.skippedHead": "{n} cell(s) not converted:",

  // Einstellungen
  "set.language": "Language",
  "set.langAuto": "Automatic (Excel language)",
  "set.langHint": "Ribbon and context menu follow the Excel language. Results already calculated change their field names after “Recalculate”.",
  "set.fix": "Fixing formulas",
  "set.autoFix": "Automatically fix faulty formulas on entry",
  "set.autoFixHint": "Only if the formula returns an error, every cell used is a number, empty, a UnitsX result or a text with a valid unit (e.g. 3 m^3/h), and at least one has a unit. Also works without the task pane open.",
  "set.shortcut": "Keyboard shortcut for u: ⇄ Formula",
  "set.current": "Current:",
  "set.shortcutPlaceholder": "e.g. Command+Shift+U",
  "set.apply": "Apply",
  "set.shortcutHint":
    "Mac: <code>Command</code>, <code>Option</code>, <code>Shift</code> (not <code>Ctrl</code> with <code>Command</code>); Windows: <code>Ctrl</code>, <code>Alt</code>, <code>Shift</code>. Free combinations (click to apply):",
  "set.checking": "checking …",
  "sc.unsupported": "not supported (KeyboardShortcuts 1.1 missing)",
  "sc.notRegistered": "Action not registered – shortcuts.json was not loaded",
  "sc.none": "none (default shortcut rejected by Excel or already in use)",
  "sc.macCtrlCmd": "On the Mac, Ctrl and Command cannot be combined.",
  "sc.alreadyOwn": "“{s}” is already the UnitsX shortcut.",
  "sc.inUse": "“{s}” is already in use (Excel or another add-in). Click “Apply” again to use it anyway.",
  "sc.applied": "Applied: {s}",
  "sc.notApplied": "Not applied (“{s}”): {msg}",
  "sc.noneFree": "none of the candidates is free",
  "sc.checkFailed": "Check failed: {msg}",
  "diag.title": "Diagnostics",
  "diag.hint": "Log of all add-in instances. The id in [ ] shows which instance acted.",
  "diag.copy": "Copy",
  "diag.clear": "Clear",
  "diag.empty": "(empty)",
  "diag.copied": "Copied ✓",
  "diag.copyFailed": "Copy not possible",

  // Einheitenliste
  "units.search": "Search unit, e.g. pressure, kcal, °C",
  "units.none": "No matches. All math.js units: mathjs.org/docs/datatypes/units.html",
  "units.prefixNote": "* = with SI prefixes (k, M, m, u …)",

  // Hilfe (HTML)
  "help.input.title": "Input",
  "help.input": `<table class="grid">
<tr><th>Input</th><th>Example</th></tr>
<tr><td>Text starting with <code>u:</code></td><td><code>u: A1*B1 + 2 m³</code></td></tr>
<tr><td>Formula <code>=u(…)</code> – cells clickable, units in "…"</td><td><code>=u(A1*B1 + "2 m³")</code></td></tr>
<tr><td>Formula editor (Tools)</td><td><code>A1*B1 + 2 m³</code></td></tr>
</table>
<p>All three become <code>=UX.U("$1*$2 + 2 m³",A1,B1)</code>. Use <b>u: ⇄ Formula</b> to edit as text again.</p>
<ul>
<li>Cell references in <b>upper case</b> (<code>A1</code>, <code>$B$2</code>, <code>A2:A10</code>, <code>'Sheet 1'!A1</code>), units as defined (<code>m3</code> ≠ <code>M3</code>)</li>
<li>In <code>=u(…)</code>: units with digits or special characters in quotes (<code>"m3"</code>, <code>"°C"</code>); Excel functions are translated (<code>SUM</code> → <code>sum</code>)</li>
<li>In the expression: point as decimal separator, comma as separator, <code>$1</code>, <code>$2</code> … = arguments</li>
<li>Functions: <code>sum mean min max median count sqrt abs round to</code> …</li>
</ul>`,
  "help.units.title": "Units",
  "help.units": `<ul>
<li><code>+ − sum min max mean median</code>: unit of the <b>first</b> operand (<code>1 km + 300 m</code> → 1.3 km)</li>
<li><code>* /</code>: units are kept, units of the same kind are cancelled (<code>50 l/min · 2 h</code> → 6000 l, <code>10 kW · 2 h</code> → 20 kW·h)</li>
<li>Other unit: <code>to(A1, kWh)</code>, <code>to(20 °C, °F)</code>, <code>to(100 PS, kW)</code></li>
<li>Output <code>m³</code>, <code>kW·h</code>; input also <code>m^3</code>, <code>kW h</code>, <code>kW*h</code></li>
<li>Prefixes: <code>n u m c d k M G</code> … (micro = <code>u</code>, e.g. <code>uF</code>)</li>
</ul>`,
  "help.fix.title": "Fixing errors (#VALUE!)",
  "help.fix": `<p>Ordinary Excel formulas with UnitsX cells (<code>=SUM(C1:C3)</code>, <code>=C1*2</code>) return <code>#VALUE!</code>. Fix by converting to a <code>UX.U</code> formula:</p>
<ul>
<li>Right-click → <b>UnitsX: Fix formula</b></li>
<li><b>u: ⇄ Formula</b> (ribbon, keyboard shortcut, Tools)</li>
<li>Suggestion at the top of the task pane → <b>Apply</b></li>
<li>automatically on entry (⚙ Settings)</li>
</ul>
<p class="hint">Empty cells in ranges are skipped by <code>sum mean min max median count</code>. Not convertible: <code>&amp;</code>, whole columns <code>A:A</code>.</p>`,
  "help.result.title": "Result",
  "help.result": `<p>Results with a unit are entities with the fields <code>Value</code>, <code>Unit</code> and <code>Formula</code>, e.g. <code>=C1.Value</code>. They can be used as arguments again. Without a unit: number.</p>
<p><code>=C1*2</code> with an entity returns <code>#VALUE!</code> – use <code>u: C1*2</code> or <code>=C1.Value*2</code> instead.</p>`,
};

export type MessageKey = keyof typeof en;

const de: Record<MessageKey, string> = {
  "err.tooLong": "Ausdruck zu lang ({len} > {max} Zeichen)",
  "err.formulaEmpty": "Formel ist leer",
  "err.uEmpty": "u() ist leer",
  "err.noRefs": "Formel enthält keine Zellbezüge",
  "err.parenUnclosed": "Klammer nicht geschlossen",
  "err.uParenUnclosed": "Klammer von u( nicht geschlossen",
  "err.quoteUnclosed": "Anführungszeichen nicht geschlossen",
  "err.closingParen": "Schließende Klammer ohne öffnende",
  "err.moreThanU": "Formel enthält mehr als nur u(…)",
  "err.moreThanUXU": "Formel enthält mehr als nur UX.U(…)",
  "err.concat": "Textverkettung (&) wird nicht unterstützt",
  "err.arrayConst": "Matrixkonstanten {…} werden nicht unterstützt",
  "err.errorValue": "Formel enthält einen Fehlerwert (#…)",
  "err.wholeColumn": "Ganze Spalten/Zeilen (A:A, 1:1) werden nicht unterstützt",
  "err.argRefLike": 'Argument ${n} ("{text}") enthält Zellbezug-ähnliche Namen',
  "err.argComplex": "Argument ${n} ({arg}) ist kein einfacher Zellbezug, keine Zahl und kein Text",
  "err.notUXU": "Keine UX.U-Formel",
  "err.firstArgNotLiteral": "Erstes Argument ist kein Textliteral",
  "err.exprRefLike": "Ausdruck enthält Zellbezug-ähnliche Namen (würden beim Zurückschreiben als Bezug gelesen)",
  "err.placeholderNoArg": "Platzhalter ${n} ohne Argument",
  "err.noValues": "Keine Werte",
  "err.unsupportedCell": "Nicht unterstützter Zellwert: {value}",
  "err.selectionTooLarge": "Auswahl zu groß (> {max} Zellen)",
  "err.changedMeanwhile": "{address} wurde inzwischen geändert",

  "log.runtimeStarted": "Runtime gestartet ({platform})",
  "log.toggleTriggered": "Umschalten ausgelöst ({source})",
  "log.fixTriggered": "Korrektur ausgelöst ({source})",
  "log.toggleResult": "Umschalten: {toText}× → u:, {toFormula}× → Formel, {fixed}× korrigiert, {skipped}× übersprungen",
  "log.toggleFailed": "Umschalten fehlgeschlagen: {msg}",
  "log.recalc": "Vollständige Neuberechnung",
  "log.rewriterRegistered": "Rewriter registriert",
  "log.ownTextSkipped": "Rewriter: eigener Text in {address} übersprungen",
  "log.rewritten": "Rewriter: {count} Zelle(n) in {address} → Formel ({reason})",
  "log.reasonEdit": "Änderung",
  "log.reasonLeave": "Auswahl verlassen",
  "log.autoFixOn": "Automatische Korrektur ein",
  "log.autoFixOff": "Automatische Korrektur aus",
  "log.autoFixed": "Automatisch korrigiert: {address} {formula} → {readable}",
  "log.hint": "Hinweis: {address} {formula} → {readable}",
  "log.hintApplied": "Hinweis übernommen: {address}",
  "log.langChanged": "Sprache: {lang}",
  "src.ribbon": "Ribbon",
  "src.shortcut": "Tastenkürzel",
  "src.taskpane": "Taskpane",
  "src.contextMenu": "Kontextmenü",

  "ui.error": "Fehler: {msg}",
  "ui.status.loading": "wird geladen",
  "ui.status.ok": "aktiv",
  "ui.status.error": "Fehler",
  "ui.status.okDetail": "Rewriter aktiv – Eingaben mit „u:“ werden umgeschrieben. (Instanz {id})",
  "ui.status.errDetail": "Rewriter nicht aktiv: {msg}",
  "ui.tab.tools": "Werkzeuge",
  "ui.tab.help": "Hilfe",
  "ui.tab.settings": "⚙ Einstellungen",
  "ui.tab.settingsTitle": "Einstellungen",

  "hint.title": "Korrekturvorschlag",
  "hint.autoTitle": "Automatisch korrigiert:",
  "hint.for": "für",
  "hint.apply": "Übernehmen",
  "hint.dismiss": "Verwerfen",
  "hint.ok": "OK",
  "hint.notApplied": "Nicht übernommen: {msg}",
  "cell.title": "Ausgewählte Zelle",
  "cell.notReadable": "(keine lesbare Form: {msg})",

  "ed.title": "Formeleditor",
  "ed.info":
    "Ins Feld klicken: die aktive Zelle wird Ziel, eine vorhandene UX.U-Formel wird geladen. Klick ins Blatt fügt den Bezug an der Cursorposition ein; danach zum Weitertippen wieder ins Feld klicken. Enter = übernehmen, Esc = abbrechen.",
  "ed.target": "Ziel:",
  "ed.placeholder": "z. B. A1*B1 + 2 m³ – Zellen per Klick einfügen",
  "ed.apply": "Übernehmen",
  "ed.load": "Aktive Zelle laden",
  "ed.cancelTitle": "Abbrechen",
  "ed.cancelled": "Abgebrochen.",
  "ed.contentNotLoaded": "Inhalt nicht übernommen: {msg}",
  "ed.noTarget": "Zuerst eine Zielzelle wählen (Feld anklicken oder „Aktive Zelle laden“).",
  "ed.empty": "Ausdruck ist leer.",
  "ed.written": "Geschrieben: {cell}",
  "ed.notWritten": "Nicht geschrieben: {msg}",
  "tools.selection": "Auswahl",
  "tools.toggle": "u: ⇄ Formel",
  "tools.toggleTitle": "UX.U-Formeln ⇄ u:-Text; fehlerhafte Excel-Formeln (#WERT!) → UX.U",
  "tools.recalc": "Neu berechnen",
  "tools.recalcTitle": "Alle Formeln der Mappe vollständig neu berechnen",
  "recalc.running": "Berechne …",
  "recalc.done": "Neu berechnet ({time}).",
  "res.toText": "{n} Zelle(n) als u: zum Bearbeiten",
  "res.toFormula": "{n} Zelle(n) wieder als Formel",
  "res.fixed": "{n} fehlerhafte Formel(n) in UX.U umgewandelt",
  "res.nothing": "Keine UX.U-Formeln, u:-Texte oder korrigierbaren Fehlerformeln in der Auswahl.",
  "res.skippedHead": "{n} Zelle(n) nicht umgewandelt:",

  "set.language": "Sprache",
  "set.langAuto": "Automatisch (Excel-Sprache)",
  "set.langHint": "Ribbon und Kontextmenü folgen der Excel-Sprache. Bereits berechnete Ergebnisse wechseln ihre Feldnamen nach „Neu berechnen“.",
  "set.fix": "Korrektur",
  "set.autoFix": "Fehlerhafte Formeln bei der Eingabe automatisch korrigieren",
  "set.autoFixHint": "Nur wenn die Formel einen Fehler liefert, jede verwendete Zelle eine Zahl, leer, ein UnitsX-Ergebnis oder ein Text mit gültiger Einheit (z. B. 3 m^3/h) ist und mindestens eine eine Einheit hat. Gilt auch ohne geöffnete Taskpane.",
  "set.shortcut": "Tastenkürzel für u: ⇄ Formel",
  "set.current": "Aktuell:",
  "set.shortcutPlaceholder": "z. B. Command+Shift+U",
  "set.apply": "Übernehmen",
  "set.shortcutHint":
    "Mac: <code>Command</code>, <code>Option</code>, <code>Shift</code> (nicht <code>Ctrl</code> mit <code>Command</code>); Windows: <code>Ctrl</code>, <code>Alt</code>, <code>Shift</code>. Freie Kombinationen (anklicken):",
  "set.checking": "wird geprüft …",
  "sc.unsupported": "nicht unterstützt (KeyboardShortcuts 1.1 fehlt)",
  "sc.notRegistered": "Aktion nicht registriert – shortcuts.json wurde nicht geladen",
  "sc.none": "keines (Standardkürzel von Excel abgelehnt oder belegt)",
  "sc.macCtrlCmd": "Auf dem Mac können Ctrl und Command nicht kombiniert werden.",
  "sc.alreadyOwn": "„{s}“ ist bereits das UnitsX-Kürzel.",
  "sc.inUse": "„{s}“ ist bereits belegt (Excel oder ein anderes Add-in). Erneut „Übernehmen“ klicken, um es trotzdem zu verwenden.",
  "sc.applied": "Übernommen: {s}",
  "sc.notApplied": "Nicht übernommen („{s}“): {msg}",
  "sc.noneFree": "keine der Kandidaten frei",
  "sc.checkFailed": "Prüfung fehlgeschlagen: {msg}",
  "diag.title": "Diagnose",
  "diag.hint": "Protokoll aller Add-in-Instanzen. Die Kennung in [ ] zeigt, welche Instanz gehandelt hat.",
  "diag.copy": "Kopieren",
  "diag.clear": "Leeren",
  "diag.empty": "(leer)",
  "diag.copied": "Kopiert ✓",
  "diag.copyFailed": "Kopieren nicht möglich",

  "units.search": "Einheit suchen, z. B. druck, kcal, °C",
  "units.none": "Keine Treffer. Alle math.js-Einheiten: mathjs.org/docs/datatypes/units.html",
  "units.prefixNote": "* = mit SI-Präfixen (k, M, m, u …)",

  "help.input.title": "Eingabe",
  "help.input": `<table class="grid">
<tr><th>Eingabe</th><th>Beispiel</th></tr>
<tr><td>Text mit <code>u:</code></td><td><code>u: A1*B1 + 2 m³</code></td></tr>
<tr><td>Formel <code>=u(…)</code> – Zellen anklickbar, Einheiten in "…"</td><td><code>=u(A1*B1 + "2 m³")</code></td></tr>
<tr><td>Formeleditor (Werkzeuge)</td><td><code>A1*B1 + 2 m³</code></td></tr>
</table>
<p>Alle drei werden zu <code>=UX.U("$1*$2 + 2 m³";A1;B1)</code>. Mit <b>u: ⇄ Formel</b> wieder als Text bearbeiten.</p>
<ul>
<li>Zellbezüge <b>groß</b> (<code>A1</code>, <code>$B$2</code>, <code>A2:A10</code>, <code>'Blatt 1'!A1</code>), Einheiten wie definiert (<code>m3</code> ≠ <code>M3</code>)</li>
<li>In <code>=u(…)</code>: Einheiten mit Ziffern oder Sonderzeichen in Anführungszeichen (<code>"m3"</code>, <code>"°C"</code>); Excel-Funktionen werden übersetzt (<code>SUMME</code> → <code>sum</code>)</li>
<li>Im Ausdruck: Punkt als Dezimalzeichen, Komma als Trenner, <code>$1</code>, <code>$2</code> … = Argumente</li>
<li>Funktionen: <code>sum mean min max median count sqrt abs round to</code> …</li>
</ul>`,
  "help.units.title": "Einheiten",
  "help.units": `<ul>
<li><code>+ − sum min max mean median</code>: Einheit des <b>ersten</b> Operanden (<code>1 km + 300 m</code> → 1.3 km)</li>
<li><code>* /</code>: Einheiten bleiben, gleichartige werden gekürzt (<code>50 l/min · 2 h</code> → 6000 l, <code>10 kW · 2 h</code> → 20 kW·h)</li>
<li>Andere Einheit: <code>to(A1, kWh)</code>, <code>to(20 °C, °F)</code>, <code>to(100 PS, kW)</code></li>
<li>Ausgabe <code>m³</code>, <code>kW·h</code>; Eingabe auch <code>m^3</code>, <code>kW h</code>, <code>kW*h</code></li>
<li>Präfixe: <code>n u m c d k M G</code> … (Mikro = <code>u</code>, z. B. <code>uF</code>)</li>
</ul>`,
  "help.fix.title": "Fehler korrigieren (#WERT!)",
  "help.fix": `<p>Normale Excel-Formeln mit UnitsX-Zellen (<code>=SUMME(C1:C3)</code>, <code>=C1*2</code>) liefern <code>#WERT!</code>. Korrektur in eine <code>UX.U</code>-Formel:</p>
<ul>
<li>Rechtsklick → <b>UnitsX: Formel korrigieren</b></li>
<li><b>u: ⇄ Formel</b> (Ribbon, Tastenkürzel, Werkzeuge)</li>
<li>Vorschlag oben in der Taskpane → <b>Übernehmen</b></li>
<li>automatisch bei der Eingabe (⚙ Einstellungen)</li>
</ul>
<p class="hint">Leere Zellen in Bereichen werden bei <code>sum mean min max median count</code> übersprungen. Nicht übersetzbar: <code>&amp;</code>, ganze Spalten <code>A:A</code>.</p>`,
  "help.result.title": "Ergebnis",
  "help.result": `<p>Ergebnisse mit Einheit sind Entities mit den Feldern <code>Wert</code>, <code>Einheit</code> und <code>Formel</code>, z. B. <code>=C1.Wert</code>. Sie können wieder als Argument verwendet werden. Ohne Einheit: Zahl.</p>
<p><code>=C1*2</code> mit einer Entity liefert <code>#WERT!</code> – dafür <code>u: C1*2</code> oder <code>=C1.Wert*2</code>.</p>`,
};

const MESSAGES: Record<Lang, Record<MessageKey, string>> = { en, de };

let current: Lang = "en";

export function getLang(): Lang {
  return current;
}

export function setLang(lang: Lang): void {
  current = lang;
}

/** Office-Sprachkennung ("de-AT", "en-US" …) → unterstützte Sprache, sonst Englisch. */
export function langFromLocale(locale: string | undefined): Lang {
  const base = (locale ?? "").toLowerCase().split(/[-_]/)[0];
  return (LANGS as string[]).includes(base) ? (base as Lang) : "en";
}

export function t(key: MessageKey, params: Record<string, string | number> = {}): string {
  const text = MESSAGES[current][key] ?? en[key] ?? key;
  return text.replace(/\{(\w+)\}/g, (m, name: string) => (name in params ? String(params[name]) : m));
}

/** Fehler mit übersetzter Meldung. */
export function err(key: MessageKey, params?: Record<string, string | number>): Error {
  return new Error(t(key, params));
}
