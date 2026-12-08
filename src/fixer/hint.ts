/* global console, Excel, OfficeRuntime */

import { diag } from "../diag";
import { err, t } from "../i18n";
import { excelFormulaToUFormula, fromUFormula, splitRef, uFormulaArgs } from "../rewriter/parse";

/**
 * Korrekturhinweis: Zeigt eine Excel-Formel einen Fehler (#WERT! …), z. B. =SUMME(C1:C3)
 * über UnitsX-Zellen, wird in der Taskpane die passende UX.U-Formel vorgeschlagen.
 * Geprüft wird die ausgewählte Zelle und jede bearbeitete Einzelzelle.
 *
 * Optional (Taskpane-Option, gespeichert in OfficeRuntime.storage): automatische Korrektur
 * bei der Eingabe – nur wenn mindestens eine referenzierte Zelle eine UnitsX-Entity enthält.
 */

const AUTO_FIX_KEY = "ux-autofix";
let autoFix = false;

/** Gespeicherte Einstellung laden (Standard: aus). */
export async function loadAutoFix(): Promise<boolean> {
  try {
    autoFix = (await OfficeRuntime.storage.getItem(AUTO_FIX_KEY)) === "1";
  } catch (e) {
    console.warn("UnitsX: setting not readable", e);
  }
  return autoFix;
}

export async function setAutoFix(on: boolean): Promise<void> {
  autoFix = on;
  diag(t(on ? "log.autoFixOn" : "log.autoFixOff"));
  await OfficeRuntime.storage.setItem(AUTO_FIX_KEY, on ? "1" : "0");
}

export interface Hint {
  worksheetId: string;
  /** Adresse ohne Blattname, z. B. "C4" */
  address: string;
  /** Excel-Formel, wie sie beim Prüfen in der Zelle stand (englische Syntax) */
  formula: string;
  /** angezeigter Fehler, z. B. "#VALUE!" */
  error: string;
  /** vorgeschlagene UX.U-Formel */
  suggestion: string;
  /** Vorschlag lesbar als "u: …" */
  readable: string;
  /** bereits automatisch übernommen */
  applied?: boolean;
}

let registered = false;

/**
 * Registriert die Prüfung. onHint wird mit einem Hinweis aufgerufen, sobald eine
 * korrigierbare Zelle gefunden wird (nicht mit null – der Hinweis bleibt, bis er
 * übernommen oder verworfen wird).
 */
export async function registerHint(onHint: (hint: Hint) => void): Promise<void> {
  if (registered) return;
  registered = true;

  const check = async (worksheetId: string, address: string, edited: boolean) => {
    if (!address || /[:,]/.test(address)) return; // nur Einzelzellen
    try {
      const hint = await inspect(worksheetId, address);
      if (!hint) return;
      if (edited && autoFix && (await refersToUnits(hint))) {
        await applyHint(hint);
        diag(t("log.autoFixed", { address: hint.address, formula: hint.formula, readable: hint.readable }));
        onHint({ ...hint, applied: true });
        return;
      }
      diag(t("log.hint", { address: hint.address, formula: hint.formula, readable: hint.readable }));
      onHint(hint);
    } catch (e) {
      console.warn("UnitsX: fix check failed", e);
    }
  };

  await Excel.run(async (context) => {
    context.workbook.worksheets.onSelectionChanged.add(async (e) => check(e.worksheetId, e.address, false));
    context.workbook.worksheets.onChanged.add(async (e) => {
      if (e.source !== Excel.EventSource.local || e.changeType !== Excel.DataChangeType.rangeEdited) return;
      await check(e.worksheetId, e.address, true);
    });
    await context.sync();
  });
}

/** Prüft eine Zelle; liefert einen Hinweis, wenn sie eine korrigierbare Fehlerformel enthält. */
async function inspect(worksheetId: string, address: string): Promise<Hint | null> {
  return Excel.run(async (context) => {
    const cell = context.workbook.worksheets.getItem(worksheetId).getRange(address);
    cell.load("formulas, values, valueTypes");
    await context.sync();
    if (cell.valueTypes[0][0] !== Excel.RangeValueType.error) return null;
    const formula = cell.formulas[0][0];
    let suggestion: string | null;
    try {
      suggestion = excelFormulaToUFormula(formula);
    } catch {
      return null; // nicht übersetzbar (z. B. Textverkettung) → kein Vorschlag
    }
    if (!suggestion) return null;
    let readable = suggestion;
    try {
      readable = fromUFormula(suggestion);
    } catch {
      // lesbare Form nicht möglich → UX.U-Formel anzeigen
    }
    return {
      worksheetId,
      address: address.replace(/^.*!/, ""),
      formula: String(formula),
      error: String(cell.values[0][0]),
      suggestion,
      readable,
    };
  });
}

/** Prüfung aus dem Funktionen-Bundle (src/functions/functions.ts), sofern geladen. */
function isUnitText(text: string): boolean {
  const bridge = (globalThis as any).UnitsXBridge;
  return typeof bridge?.isUnitText === "function" ? bridge.isUnitText(text) : false;
}

/**
 * Automatisch korrigieren nur, wenn die UX.U-Formel sicher rechnen kann: jede referenzierte Zelle
 * ist verwertbar (leer, Zahl, Wahrheitswert, UnitsX-Entity oder Text mit gültiger Einheit wie
 * "3 m^3/h") und mindestens eine enthält eine Einheit. "5 Äpfel" oder Fehlerwerte verhindern sie.
 */
async function refersToUnits(hint: Hint): Promise<boolean> {
  const refs = uFormulaArgs(hint.suggestion).filter((a) => !a.startsWith('"') && !/^[+-]?[\d.]/.test(a));
  if (refs.length === 0) return false;
  return Excel.run(async (context) => {
    const ranges = refs.map((ref) => {
      const { sheet, address } = splitRef(ref);
      const ws = sheet
        ? context.workbook.worksheets.getItem(sheet)
        : context.workbook.worksheets.getItem(hint.worksheetId);
      const range = ws.getRange(address);
      range.load("valuesAsJson");
      return range;
    });
    await context.sync();
    let hasUnit = false;
    for (const r of ranges) {
      for (const row of r.valuesAsJson) {
        for (const v of row) {
          switch (v.type) {
            case Excel.CellValueType.entity:
              hasUnit = true;
              break;
            case Excel.CellValueType.string: {
              const text = String(v.basicValue).trim();
              if (text === "") break;
              if (!isUnitText(text)) return false; // z. B. "5 Äpfel"
              hasUnit = true;
              break;
            }
            case Excel.CellValueType.double:
            case Excel.CellValueType.formattedNumber:
            case Excel.CellValueType.boolean:
            case Excel.CellValueType.empty:
              break;
            default:
              return false; // Fehlerwerte und andere Datentypen
          }
        }
      }
    }
    return hasUnit;
  });
}

/** Übernimmt den Vorschlag, sofern die Zelle noch die geprüfte Formel enthält. */
export async function applyHint(hint: Hint): Promise<void> {
  await Excel.run(async (context) => {
    const cell = context.workbook.worksheets.getItem(hint.worksheetId).getRange(hint.address);
    cell.load("formulas");
    await context.sync();
    if (cell.formulas[0][0] !== hint.formula) throw err("err.changedMeanwhile", { address: hint.address });
    cell.formulas = [[hint.suggestion]];
    await context.sync();
  });
  diag(t("log.hintApplied", { address: hint.address }));
}
