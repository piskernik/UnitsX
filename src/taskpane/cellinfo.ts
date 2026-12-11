/* global console, document, Excel */

import { t } from "../i18n";
import { excelToUFormula, fromUFormula, isUExcelInput, isUFormula } from "../rewriter/parse";

/**
 * Lesbare Form der ausgewählten Zelle: Enthält sie eine UX.U-Formel (oder =u(…)),
 * zeigt die Taskpane oberhalb der Reiter "C2: u: A2*B2". Sonst ist die Anzeige ausgeblendet.
 * Aktualisiert bei Auswahlwechsel und bei Eingaben in die angezeigte Zelle.
 */

let shown: { worksheetId: string; address: string } | null = null;
let lastFormula: unknown = null;

export async function setupCellInfo(): Promise<() => void> {
  const box = document.getElementById("cell-info");
  const addrEl = document.getElementById("cell-info-address");
  const textEl = document.getElementById("cell-info-text");
  if (!box || !addrEl || !textEl) return () => undefined;

  const render = () => {
    if (!shown || lastFormula == null) {
      box.hidden = true;
      return;
    }
    let text: string;
    try {
      text = isUFormula(lastFormula) ? fromUFormula(lastFormula) : fromUFormula(excelToUFormula(String(lastFormula)) ?? "");
      textEl.classList.remove("error");
    } catch (e) {
      text = t("cell.notReadable", { msg: String((e as Error).message ?? e) });
      textEl.classList.add("error");
    }
    addrEl.textContent = shown.address;
    textEl.textContent = text;
    box.hidden = false;
  };

  const check = async (worksheetId: string | null, address: string | null) => {
    try {
      await Excel.run(async (context) => {
        const cell =
          worksheetId && address
            ? context.workbook.worksheets.getItem(worksheetId).getRange(address)
            : context.workbook.getSelectedRange();
        cell.load("address, formulas, cellCount");
        cell.worksheet.load("id");
        await context.sync();
        const f = cell.cellCount === 1 ? cell.formulas[0][0] : null;
        if (isUFormula(f) || isUExcelInput(f)) {
          shown = { worksheetId: cell.worksheet.id, address: cell.address.replace(/^.*!/, "") };
          lastFormula = f;
        } else {
          shown = null;
          lastFormula = null;
        }
      });
    } catch (e) {
      console.warn("UnitsX: cell info not loaded", e);
      shown = null;
      lastFormula = null;
    }
    render();
  };

  await Excel.run(async (context) => {
    const sheets = context.workbook.worksheets;
    sheets.onSelectionChanged.add(async (e) => {
      if (!e.address || /[:,]/.test(e.address)) {
        shown = null;
        lastFormula = null;
        render();
        return;
      }
      await check(e.worksheetId, e.address);
    });
    // Eingabe/Umschalten in der angezeigten Zelle → neu lesen (Auswahl bleibt dabei oft gleich)
    sheets.onChanged.add(async (e) => {
      if (shown && e.worksheetId !== shown.worksheetId) return;
      await check(null, null);
    });
    await context.sync();
  });
  await check(null, null);
  return render; // für Sprachwechsel
}
