/* global console, document, Excel, HTMLDetailsElement, HTMLElement, HTMLInputElement, HTMLSelectElement, localStorage, navigator, Office, OfficeRuntime, window */

import { convertSelectionToText, registerRewriter } from "../rewriter/rewriter";
import type { ConvertResult } from "../rewriter/rewriter";
import { registerEditor } from "../editor/editor";
import { applyHint, loadAutoFix, registerHint, setAutoFix } from "../fixer/hint";
import type { Hint } from "../fixer/hint";
import { clearDiag, diag, INSTANCE, readDiag } from "../diag";
import { setupUnitList } from "./unitlist";
import { setupCellInfo } from "./cellinfo";
import { applyI18n } from "./dom-i18n";
import { langFromLocale, setLang, t } from "../i18n";
import type { Lang, MessageKey } from "../i18n";

/**
 * Einstiegspunkt der Shared Runtime (Taskpane, Custom Functions, Ribbon-Befehle und Rewriter
 * laufen hier gemeinsam). Läuft auch ohne sichtbare Taskpane, wenn die Mappe mit
 * StartupBehavior.load geöffnet wird.
 */
Office.onReady(async (info) => {
  if (info.host !== Office.HostType.Excel) return;

  await initLanguage();
  diag(t("log.runtimeStarted", { platform: String(info.platform) }));
  applyOfficeTheme();
  setupTabs();
  setupAccordion();
  renderUnits = setupUnitList();
  setupDiagUi();

  // "u: ⇄ Formel": Ribbon-Button (manifest.xml, FunctionName="EDITASTEXT")
  // und Tastenkürzel (src/shortcuts.json, Aktion "EDITASTEXT"; ohne Event-Argument)
  const editAsText = async (source: MessageKey, event?: Office.AddinCommands.Event, mode: "toggle" | "fix" = "toggle") => {
    diag(t(mode === "fix" ? "log.fixTriggered" : "log.toggleTriggered", { source: t(source) }));
    try {
      const r = await convertSelectionToText(mode);
      diag(
        t("log.toggleResult", { toText: r.toText, toFormula: r.toFormula, fixed: r.fixed, skipped: r.skipped.length })
      );
      showResult(r);
    } catch (e) {
      console.error("UnitsX: toggle failed", e);
      diag(t("log.toggleFailed", { msg: String((e as Error).message ?? e) }));
      showError(e);
    } finally {
      event?.completed?.();
    }
  };
  // Ein Name für Ribbon und Tastenkürzel: Aktionsnamen sind in Office nicht case-sensitiv –
  // zwei Registrierungen "editAsText"/"EDITASTEXT" überschrieben sich, der Ribbon-Befehl rief dann
  // event.completed() nie auf und blockierte alle weiteren Befehle ("UnitsX arbeitet an …").
  Office.actions.associate("EDITASTEXT", (event?: Office.AddinCommands.Event) =>
    editAsText(typeof event?.completed === "function" ? "src.ribbon" : "src.shortcut", event)
  );

  // Kontextmenü „UnitsX: Formel korrigieren“ (manifest.xml, FunctionName="FIXFORMULA")
  Office.actions.associate("FIXFORMULA", (event?: Office.AddinCommands.Event) =>
    editAsText("src.contextMenu", event, "fix")
  );

  const editButton = document.getElementById("edit");
  if (editButton) editButton.onclick = () => editAsText("src.taskpane");

  setupShortcutUi();

  const recalc = document.getElementById("recalc");
  const recalcOut = document.getElementById("edit-result");
  if (recalc && recalcOut) {
    recalc.onclick = async () => {
      recalcOut.textContent = t("recalc.running");
      try {
        await Excel.run(async (context) => {
          context.workbook.application.calculate(Excel.CalculationType.full);
          await context.sync();
        });
        recalcOut.textContent = t("recalc.done", { time: new Date().toLocaleTimeString() });
        autoClear(recalcOut);
        diag(t("log.recalc"));
      } catch (e) {
        recalcOut.textContent = t("ui.error", { msg: String((e as Error).message ?? e) });
      }
    };
  }

  setupHintUi();
  setupCellInfo()
    .then((render) => (renderCellInfo = render))
    .catch((e) => console.error("UnitsX: cell info not registered", e));

  registerEditor().catch((e) => console.error("UnitsX: formula editor not registered", e));

  try {
    await registerRewriter();
    diag(t("log.rewriterRegistered"));
    setStatus("ok", { id: INSTANCE });
  } catch (e) {
    console.error("UnitsX: rewriter not registered", e);
    setStatus("error", { msg: String((e as Error).message ?? e) });
  }
});

// ---------------------------------------------------------------------------
// Sprache
// ---------------------------------------------------------------------------

const LANG_KEY = "ux-lang";
let renderUnits: () => void = () => {};
let renderCellInfo: () => void = () => {};

/** Gespeicherte Sprache ("auto" | "en" | "de") → aktive Sprache. */
async function initLanguage(): Promise<void> {
  let choice = "auto";
  try {
    choice = (await OfficeRuntime.storage.getItem(LANG_KEY)) ?? "auto";
  } catch (e) {
    console.warn("UnitsX: language setting not readable", e);
  }
  setLang(resolveLang(choice));
  applyI18n();
  const select = document.getElementById("lang-select") as HTMLSelectElement | null;
  if (!select) return;
  select.value = choice;
  select.onchange = async () => {
    setLang(resolveLang(select.value));
    applyI18n();
    renderUnits();
    renderCellInfo();
    renderStatus();
    diag(t("log.langChanged", { lang: select.value }));
    try {
      await OfficeRuntime.storage.setItem(LANG_KEY, select.value);
    } catch (e) {
      console.warn("UnitsX: language setting not saved", e);
    }
  };
}

function resolveLang(choice: string): Lang {
  return choice === "en" || choice === "de" ? choice : langFromLocale(Office.context.displayLanguage);
}

/** Diagnoseprotokoll aller Instanzen anzeigen (aktualisiert sich, solange aufgeklappt). */
function setupDiagUi(): void {
  const box = document.getElementById("diag") as HTMLDetailsElement | null;
  const out = document.getElementById("diag-log");
  const clear = document.getElementById("diag-clear");
  if (!box || !out || !clear) return;
  const render = async () => {
    const lines = await readDiag();
    out.textContent = lines.length ? lines.join("\n") : t("diag.empty");
  };
  let timer: number | undefined;
  box.addEventListener("toggle", () => {
    if (box.open) {
      void render();
      timer = window.setInterval(render, 1000);
    } else if (timer) {
      window.clearInterval(timer);
    }
  });
  clear.onclick = async () => {
    await clearDiag();
    await render();
  };
  const copy = document.getElementById("diag-copy");
  if (copy) {
    copy.onclick = async () => {
      const text = (await readDiag()).join("\n");
      copy.textContent = (await copyText(text)) ? t("diag.copied") : t("diag.copyFailed");
      window.setTimeout(() => (copy.textContent = t("diag.copy")), 2000);
    };
  }
}

/** In die Zwischenablage: Clipboard-API, sonst execCommand über ein verstecktes Textfeld. */
async function copyText(text: string): Promise<boolean> {
  try {
    await navigator.clipboard.writeText(text);
    return true;
  } catch {
    const ta = document.createElement("textarea");
    ta.value = text;
    ta.style.position = "fixed";
    ta.style.opacity = "0";
    document.body.appendChild(ta);
    ta.select();
    const ok = document.execCommand("copy");
    ta.remove();
    return ok;
  }
}

const SHORTCUT_ACTION = "EDITASTEXT";
/** Anzeige und Änderung des Tastenkürzels (Office speichert die Änderung pro Benutzer). */
function setupShortcutUi(): void {
  const current = document.getElementById("shortcut-current");
  const input = document.getElementById("shortcut-input") as HTMLInputElement | null;
  const apply = document.getElementById("shortcut-apply");
  const out = document.getElementById("shortcut-result");
  if (!current || !input || !apply || !out) return;

  if (!Office.context.requirements.isSetSupported("KeyboardShortcuts", "1.1")) {
    current.textContent = t("sc.unsupported");
    input.disabled = true;
    return;
  }

  const isMac = Office.context.platform === Office.PlatformType.Mac;
  let own: string | null = null;
  let confirmPending: string | null = null;

  const refresh = async () => {
    try {
      const all = await Office.actions.getShortcuts();
      console.log("UnitsX: getShortcuts()", all);
      own = all[SHORTCUT_ACTION] ?? null;
      current.textContent = !(SHORTCUT_ACTION in all)
        ? t("sc.notRegistered")
        : (own ?? t("sc.none"));
    } catch (e) {
      current.textContent = t("ui.error", { msg: String((e as Error).message ?? e) });
    }
  };

  input.oninput = () => (confirmPending = null);

  apply.onclick = async () => {
    const shortcut = normalizeShortcut(input.value);
    if (!shortcut) return;
    input.value = shortcut;
    try {
      if (isMac && /(^|\+)Ctrl(\+|$)/.test(shortcut) && /(^|\+)Command(\+|$)/.test(shortcut)) {
        out.textContent = t("sc.macCtrlCmd");
        return;
      }
      if (own && sameShortcut(shortcut, own)) {
        out.textContent = t("sc.alreadyOwn", { s: shortcut });
        return;
      }
      if (confirmPending !== shortcut) {
        const [check] = await Office.actions.areShortcutsInUse([shortcut]);
        if (check?.inUse) {
          confirmPending = shortcut;
          out.textContent = t("sc.inUse", { s: shortcut });
          return;
        }
      }
      confirmPending = null;
      await Office.actions.replaceShortcuts({ [SHORTCUT_ACTION]: shortcut });
      out.textContent = t("sc.applied", { s: shortcut });
      await refresh();
    } catch (e) {
      out.textContent = t("sc.notApplied", { s: shortcut, msg: String((e as Error).message ?? e) });
    }
  };

  void refresh().then(() => listFreeShortcuts(isMac, (s) => {
    input.value = s;
    confirmPending = null;
    apply.click();
  }));
}

/** Gleiche Tasten unabhängig von der Reihenfolge der Modifikatoren. */
function sameShortcut(a: string, b: string): boolean {
  const norm = (s: string) => s.toLowerCase().split("+").sort().join("+");
  return norm(a) === norm(b);
}

const CANDIDATES_MAC = [
  "Command+Option+U",
  "Option+Shift+U",
  "Command+Shift+U",
  "Command+Option+E",
  "Option+Shift+E",
  "Command+Option+Shift+E",
  "Command+Option+J",
  "Option+Shift+J",
  "Ctrl+Option+Shift+U",
  "Ctrl+Shift+U",
];
const CANDIDATES_WIN = [
  "Ctrl+Alt+U",
  "Ctrl+Alt+Shift+U",
  "Alt+Shift+U",
  "Ctrl+Alt+E",
  "Ctrl+Alt+Shift+E",
  "Ctrl+Alt+J",
  "Ctrl+Shift+J",
];

/** Prüft Kandidaten mit areShortcutsInUse und zeigt die freien als anklickbare Buttons. */
async function listFreeShortcuts(isMac: boolean, pick: (s: string) => void): Promise<void> {
  const box = document.getElementById("shortcut-free");
  if (!box) return;
  box.textContent = t("set.checking");
  try {
    const result = await Office.actions.areShortcutsInUse(isMac ? CANDIDATES_MAC : CANDIDATES_WIN);
    console.log("UnitsX: areShortcutsInUse", result);
    const free = result.filter((r) => !r.inUse).map((r) => r.shortcut);
    box.textContent = free.length ? "" : t("sc.noneFree");
    for (const s of free) {
      const b = document.createElement("button");
      b.type = "button";
      b.textContent = s;
      b.onclick = () => pick(s);
      box.appendChild(b);
    }
  } catch (e) {
    box.textContent = t("sc.checkFailed", { msg: String((e as Error).message ?? e) });
  }
}

/** "command + opt+shift+u" → "Command+Option+Shift+U" (Schreibweise, wie Office.js sie erwartet). */
function normalizeShortcut(raw: string): string {
  const names: Record<string, string> = {
    command: "Command",
    cmd: "Command",
    "⌘": "Command",
    option: "Option",
    opt: "Option",
    "⌥": "Option",
    alt: "Alt",
    shift: "Shift",
    "⇧": "Shift",
    ctrl: "Ctrl",
    control: "Ctrl",
    "⌃": "Ctrl",
  };
  return raw
    .split("+")
    .map((p) => p.trim())
    .filter(Boolean)
    .map((p) => names[p.toLowerCase()] ?? (p.length === 1 ? p.toUpperCase() : p[0].toUpperCase() + p.slice(1)))
    .join("+");
}

/**
 * Office-Design übernehmen (kann vom macOS-Systemmodus abweichen). Ohne officeTheme
 * (nicht auf allen Plattformen verfügbar) gilt prefers-color-scheme aus dem CSS.
 */
function applyOfficeTheme(): void {
  try {
    const bg = Office.context.officeTheme?.bodyBackgroundColor;
    if (!bg) return;
    const hex = bg.replace("#", "");
    const [r, g, b] = [0, 2, 4].map((i) => parseInt(hex.substr(i, 2), 16));
    if ([r, g, b].some(isNaN)) return;
    const luminance = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
    document.documentElement.dataset.theme = luminance < 0.5 ? "dark" : "light";
  } catch {
    // officeTheme nicht unterstützt → CSS-Fallback
  }
}

let lastStatus: { kind: "ok" | "error"; params: Record<string, string> } | null = null;

/** Status oben rechts: kurz „aktiv“/„Fehler“, Details im Tooltip und unter ⚙ → Diagnose. */
function setStatus(kind: "ok" | "error", params: Record<string, string>): void {
  lastStatus = { kind, params };
  renderStatus();
}

function renderStatus(): void {
  const el = document.getElementById("status");
  if (!lastStatus) {
    if (el) el.textContent = t("ui.status.loading");
    return;
  }
  const { kind, params } = lastStatus;
  const text = t(kind === "ok" ? "ui.status.okDetail" : "ui.status.errDetail", params);
  if (el) {
    el.textContent = t(kind === "ok" ? "ui.status.ok" : "ui.status.error");
    el.title = text;
    el.className = `status ${kind}`;
    if (kind === "error") el.onclick = () => showTab("settings");
  }
  const detail = document.getElementById("status-detail");
  if (detail) detail.textContent = text;
}

// ---------------------------------------------------------------------------
// Reiter, Akkordeon, Meldungen
// ---------------------------------------------------------------------------

const TAB_KEY = "ux-tab";

function showTab(name: string): void {
  document.querySelectorAll<HTMLElement>(".tabs [data-tab]").forEach((b) => {
    const on = b.dataset.tab === name;
    b.classList.toggle("active", on);
    b.setAttribute("aria-selected", String(on));
  });
  document.querySelectorAll<HTMLElement>(".tab").forEach((p) => (p.hidden = p.id !== `tab-${name}`));
  try {
    localStorage.setItem(TAB_KEY, name);
  } catch {
    // localStorage nicht verfügbar → Reiter wird nicht gemerkt
  }
}

/** Reiter umschalten; der zuletzt gewählte bleibt gespeichert. */
function setupTabs(): void {
  document.querySelectorAll<HTMLElement>(".tabs [data-tab]").forEach((b) => {
    b.onclick = () => showTab(b.dataset.tab!);
  });
  let saved: string | null = null;
  try {
    saved = localStorage.getItem(TAB_KEY);
  } catch {
    // ignorieren
  }
  showTab(saved && document.getElementById(`tab-${saved}`) ? saved : "tools");
}

/** Hilfe: immer nur ein Abschnitt offen. */
function setupAccordion(): void {
  const items = Array.from(document.querySelectorAll<HTMLDetailsElement>("#tab-help details.acc"));
  for (const d of items) {
    d.addEventListener("toggle", () => {
      if (d.open) for (const other of items) if (other !== d) other.open = false;
    });
  }
}

const clearTimers = new WeakMap<HTMLElement, number>();

/** Erfolgsmeldung nach einigen Sekunden ausblenden (Fehlermeldungen bleiben stehen). */
function autoClear(el: HTMLElement, ms = 8000): void {
  const prev = clearTimers.get(el);
  if (prev) window.clearTimeout(prev);
  const text = el.textContent;
  clearTimers.set(
    el,
    window.setTimeout(() => {
      if (el.textContent === text) el.textContent = "";
    }, ms)
  );
}

/** Korrekturvorschlag oben in der Taskpane (src/fixer/hint.ts). */
function setupHintUi(): void {
  const box = document.getElementById("fix-hint");
  const text = (id: string, value: string) => {
    const el = document.getElementById(id);
    if (el) el.textContent = value;
  };
  if (!box) return;
  let current: Hint | null = null;

  const apply = document.getElementById("fix-apply");
  const show = (hint: Hint) => {
    current = hint.applied ? null : hint;
    text("fix-title", t(hint.applied ? "hint.autoTitle" : "hint.title"));
    text("fix-cell", hint.address);
    text("fix-error", hint.error);
    text("fix-formula", hint.formula);
    text("fix-suggestion", hint.readable);
    text("fix-msg", "");
    if (apply) apply.hidden = !!hint.applied;
    text("fix-dismiss", t(hint.applied ? "hint.ok" : "hint.dismiss"));
    box.hidden = false;
  };
  const hide = () => {
    current = null;
    box.hidden = true;
  };

  if (apply)
    apply.onclick = async () => {
      if (!current) return;
      try {
        await applyHint(current);
        hide();
      } catch (e) {
        text("fix-msg", t("hint.notApplied", { msg: String((e as Error).message ?? e) }));
      }
    };
  const dismiss = document.getElementById("fix-dismiss");
  if (dismiss) dismiss.onclick = hide;

  const auto = document.getElementById("fix-auto") as HTMLInputElement | null;
  loadAutoFix().then((on) => {
    if (auto) auto.checked = on;
  });
  if (auto) auto.onchange = () => setAutoFix(auto.checked).catch((e) => console.error("UnitsX: setting not saved", e));

  registerHint(show).catch((e) => console.error("UnitsX: fix suggestion not registered", e));
}

function showResult(result: ConvertResult): void {
  if (result.skipped.length) {
    console.warn("UnitsX: not converted", result.skipped);
  }
  const el = document.getElementById("edit-result");
  if (!el) return;
  el.textContent = "";
  const summary = document.createElement("div");
  const parts: string[] = [];
  if (result.toText) parts.push(t("res.toText", { n: result.toText }));
  if (result.toFormula) parts.push(t("res.toFormula", { n: result.toFormula }));
  if (result.fixed) parts.push(t("res.fixed", { n: result.fixed }));
  summary.textContent =
    parts.length === 0 && result.skipped.length === 0
      ? t("res.nothing")
      : parts.join(", ") + (parts.length ? "." : "");
  el.appendChild(summary);
  if (result.skipped.length) {
    const head = document.createElement("div");
    head.textContent = t("res.skippedHead", { n: result.skipped.length });
    const list = document.createElement("ul");
    for (const s of result.skipped) {
      const li = document.createElement("li");
      li.textContent = `${s.address}: ${s.reason}`;
      list.appendChild(li);
    }
    el.append(head, list);
  } else {
    autoClear(el);
  }
}

function showError(e: unknown): void {
  const el = document.getElementById("edit-result");
  if (el) el.textContent = t("ui.error", { msg: String((e as Error).message ?? e) });
}
