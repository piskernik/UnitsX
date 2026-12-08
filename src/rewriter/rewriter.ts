/* global console, Excel, Office */

import { diag } from "../diag";
import { excelFormulaToUFormula, excelToUFormula, fromUFormula, isUExcelInput, isUFormula, isUInput, toUFormula } from "./parse";

/** Größere Änderungen (z. B. ganze Spalte gelöscht/eingefügt) werden ignoriert. */
const MAX_CELLS = 10000;

let registered = false;

// ---------------------------------------------------------------------------
// Eigene Schreibvorgänge
// ---------------------------------------------------------------------------

/**
 * Von der Rückwandlung selbst geschriebene Texte: Das Schreiben löst onChanged aus,
 * diese Zellen dürfen dabei nicht sofort wieder umgeschrieben werden.
 * Schlüssel: worksheetId + Text, Wert: Anzahl Zellen + Ablaufzeitpunkt.
 */
const ownWrites = new Map<string, { count: number; until: number }>();
const OWN_WRITE_TTL_MS = 5000;

const ownKey = (worksheetId: string, text: string) => `${worksheetId}\u0000${text}`;

function markOwnWrite(worksheetId: string, text: string): void {
  const key = ownKey(worksheetId, text);
  const prev = ownWrites.get(key);
  ownWrites.set(key, { count: (prev?.count ?? 0) + 1, until: Date.now() + OWN_WRITE_TTL_MS });
}

function consumeOwnWrite(worksheetId: string, text: string): boolean {
  const key = ownKey(worksheetId, text);
  const entry = ownWrites.get(key);
  if (!entry) return false;
  if (--entry.count <= 0) ownWrites.delete(key);
  return entry.until >= Date.now();
}

/**
 * Zurückgewandelte Zellen, die noch als u:-Text dastehen (worksheetId → Zelladressen ohne Blatt).
 * Verlässt die Auswahl sie, werden sie wieder zur Formel – auch ohne Änderung, denn ein
 * Enter auf unverändertem Inhalt löst kein onChanged aus.
 */
const pending = new Map<string, Set<string>>();

function addPending(worksheetId: string, address: string): void {
  if (!pending.has(worksheetId)) pending.set(worksheetId, new Set());
  pending.get(worksheetId)!.add(address);
}

function removePending(worksheetId: string, address: string): void {
  const set = pending.get(worksheetId);
  if (!set) return;
  set.delete(address);
  if (set.size === 0) pending.delete(worksheetId);
}

const stripSheet = (address: string) => address.replace(/^.*!/, "");

// ---------------------------------------------------------------------------
// Umschreiben
// ---------------------------------------------------------------------------

/**
 * Schreibt alle u:-Texte und =u(…)-Formeln im Bereich zu UX.U-Formeln um.
 * @param skipOwn eigene, gerade geschriebene Texte überspringen (nur im onChanged-Pfad)
 */
async function rewriteRange(worksheetId: string, address: string, skipOwn: boolean): Promise<void> {
  await Excel.run(async (context) => {
    const range = context.workbook.worksheets.getItem(worksheetId).getRange(address);
    range.load("cellCount");
    await context.sync();
    if (range.cellCount > MAX_CELLS) return;

    range.load("formulas");
    await context.sync();

    const targets: { r: number; c: number; text: string; formula: string }[] = [];
    range.formulas.forEach((row, r) =>
      row.forEach((value, c) => {
        const text = isUInput(value);
        if (!text && !isUExcelInput(value)) return;
        if (text && skipOwn && consumeOwnWrite(worksheetId, value)) {
          diag(`Rewriter: eigener Text in ${address} übersprungen`);
          return;
        }
        try {
          const formula = text ? toUFormula(value) : excelToUFormula(value);
          if (formula) targets.push({ r, c, text: value, formula });
        } catch (e) {
          console.warn(`UnitsX: "${value}" nicht umgeschrieben:`, (e as Error).message);
        }
      })
    );
    if (targets.length === 0) return;

    diag(`Rewriter: ${targets.length} Zelle(n) in ${address} → Formel (${skipOwn ? "Änderung" : "Auswahl verlassen"})`);
    for (const t of targets) range.getCell(t.r, t.c).formulas = [[t.formula]];
    try {
      await context.sync();
    } catch (e) {
      // Ein ungültiger Bezug lässt den ganzen Batch scheitern → einzeln wiederholen
      console.warn("UnitsX: Batch fehlgeschlagen, einzeln wiederholen", e);
      for (const t of targets) {
        await Excel.run(async (ctx) => {
          const cell = ctx.workbook.worksheets.getItem(worksheetId).getRange(address).getCell(t.r, t.c);
          cell.formulas = [[t.formula]];
          await ctx.sync();
        }).catch((err) => console.warn(`UnitsX: "${t.text}" → ${t.formula} abgelehnt:`, err));
      }
    }
  });
}

// ---------------------------------------------------------------------------
// Befehl: Auswahl umschalten
// ---------------------------------------------------------------------------

export interface ConvertResult {
  /** UX.U-Formel → u:-Text */
  toText: number;
  /** u:-Text → UX.U-Formel */
  toFormula: number;
  /** fehlerhafte Excel-Formel (z. B. =SUM(C1:C3) mit UnitsX-Zellen) → UX.U-Formel */
  fixed: number;
  skipped: { address: string; reason: string }[];
}

/**
 * Schaltet die Auswahl um: UX.U-Formeln werden zu "u: …"-Text zum Bearbeiten,
 * u:-Texte werden wieder zu Formeln, Excel-Formeln mit Fehlerergebnis (#WERT! …) zu UX.U.
 * mode "fix": nur Letzteres (Kontextmenü „Formel korrigieren“).
 */
export async function convertSelectionToText(mode: "toggle" | "fix" = "toggle"): Promise<ConvertResult> {
  return Excel.run(async (context) => {
    const range = context.workbook.getSelectedRange();
    const sheet = range.worksheet;
    range.load("cellCount");
    sheet.load("id");
    await context.sync();
    if (range.cellCount > MAX_CELLS) throw new Error(`Auswahl zu groß (> ${MAX_CELLS} Zellen)`);

    range.load("formulas, valueTypes");
    await context.sync();

    const result: ConvertResult = { toText: 0, toFormula: 0, fixed: 0, skipped: [] };
    const failed: { cell: Excel.Range; reason: string }[] = [];
    const toText: Excel.Range[] = [];
    const toFormula: Excel.Range[] = [];
    const fixed: Excel.Range[] = [];

    range.formulas.forEach((row, r) =>
      row.forEach((formula, c) => {
        const cell = range.getCell(r, c);
        try {
          if (mode === "fix" || !(isUFormula(formula) || isUInput(formula) || isUExcelInput(formula))) {
            if (range.valueTypes[r][c] !== Excel.RangeValueType.error) return;
            const f = excelFormulaToUFormula(formula);
            if (!f) return;
            cell.formulas = [[f]];
            cell.load("address");
            fixed.push(cell);
          } else if (isUFormula(formula)) {
            const text = fromUFormula(formula);
            markOwnWrite(sheet.id, text);
            cell.values = [[text]];
            cell.load("address");
            toText.push(cell);
          } else if (isUInput(formula) || isUExcelInput(formula)) {
            const f = isUInput(formula) ? toUFormula(formula) : excelToUFormula(formula);
            if (!f) return;
            cell.formulas = [[f]];
            cell.load("address");
            toFormula.push(cell);
          }
        } catch (e) {
          cell.load("address");
          failed.push({ cell, reason: (e as Error).message });
        }
      })
    );
    await context.sync();

    for (const cell of toText) addPending(sheet.id, stripSheet(cell.address));
    for (const cell of toFormula) removePending(sheet.id, stripSheet(cell.address));
    result.toText = toText.length;
    result.toFormula = toFormula.length;
    result.fixed = fixed.length;
    result.skipped = failed.map((f) => ({ address: stripSheet(f.cell.address), reason: f.reason }));
    return result;
  });
}

// ---------------------------------------------------------------------------
// Ereignisse
// ---------------------------------------------------------------------------

/**
 * Registriert den Rewriter für alle Blätter der Arbeitsmappe (auch später hinzugefügte)
 * und sorgt dafür, dass die Shared Runtime beim Öffnen des Dokuments startet.
 */
export async function registerRewriter(): Promise<void> {
  if (registered) return;
  registered = true;

  try {
    // Wird im Dokument gespeichert → Mappe nach dem ersten Aktivieren einmal speichern
    await Office.addin.setStartupBehavior(Office.StartupBehavior.load);
  } catch (e) {
    console.warn("UnitsX: setStartupBehavior fehlgeschlagen", e);
  }

  await Excel.run(async (context) => {
    context.workbook.worksheets.onChanged.add(onChanged);
    context.workbook.worksheets.onSelectionChanged.add(onSelectionChanged);
    await context.sync();
  });
  console.log("UnitsX: Rewriter aktiv");
}

async function onChanged(event: Excel.WorksheetChangedEventArgs): Promise<void> {
  // Nur eigene Eingaben (keine Co-Authoring-Änderungen anderer), nur Inhaltsänderungen
  if (event.source !== Excel.EventSource.local) return;
  if (event.changeType !== Excel.DataChangeType.rangeEdited) return;
  try {
    await rewriteRange(event.worksheetId, event.address, true);
  } catch (e) {
    console.error("UnitsX: Rewriter-Fehler", e);
  }
}

/** Zurückgewandelte Zellen außerhalb der neuen Auswahl wieder zu Formeln machen. */
async function onSelectionChanged(event: Excel.WorksheetSelectionChangedEventArgs): Promise<void> {
  if (pending.size === 0) return;
  try {
    const leave: { worksheetId: string; address: string }[] = [];
    await Excel.run(async (context) => {
      const checks: { worksheetId: string; address: string; hit: Excel.Range }[] = [];
      // Mehrfachauswahl: nur der erste Bereich zählt als "noch ausgewählt"
      const selection = event.address.split(",")[0].trim();
      for (const [worksheetId, set] of pending) {
        for (const address of set) {
          if (worksheetId !== event.worksheetId || !selection) {
            leave.push({ worksheetId, address });
          } else {
            const hit = context.workbook.worksheets
              .getItem(worksheetId)
              .getRange(address)
              .getIntersectionOrNullObject(selection);
            hit.load("isNullObject");
            checks.push({ worksheetId, address, hit });
          }
        }
      }
      if (checks.length) await context.sync();
      for (const c of checks) if (c.hit.isNullObject) leave.push(c);
    });

    for (const { worksheetId, address } of leave) {
      removePending(worksheetId, address);
      await rewriteRange(worksheetId, address, false).catch((e) =>
        console.warn(`UnitsX: ${address} nicht zurückgeschrieben`, e)
      );
    }
  } catch (e) {
    console.error("UnitsX: Fehler bei Auswahlwechsel", e);
  }
}
