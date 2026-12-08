/* global console, document, Excel, HTMLTextAreaElement, KeyboardEvent */

import { t } from "../i18n";
import { fromUFormula, isUExcelInput, isUFormula, isUInput, PREFIX, toUFormula, excelToUFormula } from "../rewriter/parse";

/**
 * Formeleditor in der Taskpane: Ausdruck in u:-Syntax eingeben, Klick ins Blatt fügt den
 * Bezug an der Cursorposition ein (wie Excels Zeigemodus). Übernehmen schreibt UX.U in die Zielzelle.
 */

interface Target {
  worksheetId: string;
  sheetName: string;
  address: string; // ohne Blattname, z. B. "C1"
}

let target: Target | null = null;
let caret = { start: 0, end: 0 };
/** Zuletzt per Klick eingefügter Bezug – weitere Auswahl ohne Tippen ersetzt ihn (Ziehen, Umschalt-Klick). */
let lastInsert: { start: number; end: number } | null = null;

let input: HTMLTextAreaElement;
let targetEl: HTMLElement;
let previewEl: HTMLElement;
let msgEl: HTMLElement;

const stripSheet = (address: string) => address.replace(/^.*!/, "");

/** Blattname für Bezüge, bei Bedarf in '…' (wie Excel). */
function sheetPrefix(name: string): string {
  return /^[A-Za-z_À-ɏ][\w.À-ɏ]*$/.test(name) && !/^[A-Z]{1,3}\d+$/i.test(name)
    ? `${name}!`
    : `'${name.replace(/'/g, "''")}'!`;
}

export async function registerEditor(): Promise<void> {
  const el = (id: string) => document.getElementById(id);
  const i = el("ed-input") as HTMLTextAreaElement | null;
  const tgt = el("ed-target");
  const p = el("ed-preview");
  const m = el("ed-msg");
  const apply = el("ed-apply");
  const cancel = el("ed-cancel");
  const load = el("ed-load");
  if (!i || !tgt || !p || !m || !apply || !cancel || !load) return;
  input = i;
  targetEl = tgt;
  previewEl = p;
  msgEl = m;

  const saveCaret = () => (caret = { start: input.selectionStart, end: input.selectionEnd });
  input.addEventListener("focus", () => {
    if (!target) void start();
  });
  input.addEventListener("input", () => {
    lastInsert = null;
    saveCaret();
    updatePreview();
  });
  input.addEventListener("keydown", (e: KeyboardEvent) => {
    if (e.key === "Enter" && !e.shiftKey) {
      e.preventDefault();
      void applyEditor();
    } else if (e.key === "Escape") {
      e.preventDefault();
      reset(t("ed.cancelled"));
    } else if (e.key.startsWith("Arrow") || e.key === "Home" || e.key === "End") {
      lastInsert = null;
    }
  });
  for (const ev of ["keyup", "click", "select", "blur"]) input.addEventListener(ev, saveCaret);

  apply.onclick = () => void applyEditor();
  cancel.onclick = () => reset(t("ed.cancelled"));
  load.onclick = () => void start();

  await Excel.run(async (context) => {
    context.workbook.worksheets.onSelectionChanged.add(onSelectionChanged);
    await context.sync();
  });
}

/** Aktive Zelle als Ziel übernehmen und ihren Inhalt (UX.U, =u(…), u:) in den Editor laden. */
async function start(): Promise<void> {
  try {
    await Excel.run(async (context) => {
      const cell = context.workbook.getActiveCell();
      const sheet = cell.worksheet;
      cell.load("address, formulas");
      sheet.load("id, name");
      await context.sync();

      target = { worksheetId: sheet.id, sheetName: sheet.name, address: stripSheet(cell.address) };
      const content = cell.formulas[0][0];
      let text = "";
      msgEl.textContent = "";
      try {
        if (isUFormula(content)) text = fromUFormula(content);
        else if (isUExcelInput(content)) text = fromUFormula(excelToUFormula(content) ?? "");
        else if (isUInput(content)) text = content;
      } catch (e) {
        msgEl.textContent = t("ed.contentNotLoaded", { msg: (e as Error).message });
      }
      input.value = text.replace(PREFIX, "");
    });
    targetEl.textContent = `${target!.sheetName}!${target!.address}`;
    lastInsert = null;
    input.focus();
    input.setSelectionRange(input.value.length, input.value.length);
    caret = { start: input.value.length, end: input.value.length };
    updatePreview();
  } catch (e) {
    msgEl.textContent = t("ui.error", { msg: String((e as Error).message ?? e) });
  }
}

/** Klick/Bereichsauswahl im Blatt → Bezug an der Cursorposition einfügen. */
async function onSelectionChanged(event: Excel.WorksheetSelectionChangedEventArgs): Promise<void> {
  if (!target) return;
  const address = event.address.split(",")[0].trim();
  if (!address) return;
  // Klick auf die Zielzelle selbst ignorieren (Zirkelbezug)
  if (event.worksheetId === target.worksheetId && address === target.address) return;

  try {
    let ref = address;
    if (event.worksheetId !== target.worksheetId) {
      ref = await Excel.run(async (context) => {
        const sheet = context.workbook.worksheets.getItem(event.worksheetId);
        sheet.load("name");
        await context.sync();
        return sheetPrefix(sheet.name) + address;
      });
    }

    const v = input.value;
    const span = lastInsert ?? caret;
    // Leerzeichen-/Operatortrennung muss der Benutzer selbst setzen; Bezüge in Großbuchstaben
    input.value = v.slice(0, span.start) + ref + v.slice(span.end);
    const end = span.start + ref.length;
    lastInsert = { start: span.start, end };
    caret = { start: end, end };
    input.setSelectionRange(end, end);
    updatePreview();
  } catch (e) {
    console.warn("UnitsX editor: reference not inserted", e);
  }
}

function currentFormula(): string | null {
  const expr = input.value.trim();
  return expr ? toUFormula(`u: ${expr}`) : null;
}

function updatePreview(): void {
  try {
    const f = currentFormula();
    previewEl.textContent = f ?? "";
    previewEl.classList.remove("error");
  } catch (e) {
    previewEl.textContent = (e as Error).message;
    previewEl.classList.add("error");
  }
}

async function applyEditor(): Promise<void> {
  if (!target) {
    msgEl.textContent = t("ed.noTarget");
    return;
  }
  let formula: string | null;
  try {
    formula = currentFormula();
  } catch (e) {
    msgEl.textContent = (e as Error).message;
    return;
  }
  if (!formula) {
    msgEl.textContent = t("ed.empty");
    return;
  }
  const tg = target;
  target = null; // cell.select() löst onSelectionChanged aus – dabei nichts einfügen
  try {
    await Excel.run(async (context) => {
      const cell = context.workbook.worksheets.getItem(tg.worksheetId).getRange(tg.address);
      cell.formulas = [[formula]];
      cell.select();
      await context.sync();
    });
    reset(t("ed.written", { cell: `${tg.sheetName}!${tg.address}` }));
  } catch (e) {
    target = tg;
    msgEl.textContent = t("ed.notWritten", { msg: String((e as Error).message ?? e) });
  }
}

function reset(message: string): void {
  target = null;
  lastInsert = null;
  input.value = "";
  targetEl.textContent = "–";
  previewEl.textContent = "";
  msgEl.textContent = message;
}
