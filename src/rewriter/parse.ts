/**
 * Präprozessor: "u: A2*B2 + C2" → '=UX.U("$1*$2 + $3",A2,B2,C2)' (englische Formelsyntax).
 * Rein funktional, ohne Office-Abhängigkeiten (testbar mit Node).
 *
 * Regeln:
 * - Zellbezüge nur in Großbuchstaben (A1, $B$2, A2:A10, Blatt1!A1, 'Blatt 1'!A1:B3),
 *   Einheiten klein (m3 ≠ M3).
 * - Gleicher Bezug → gleicher Platzhalter.
 * - Innerhalb von "…"-Stringliteralen wird nichts ersetzt.
 */

export const PREFIX = /^\s*u:\s*/i;

const SHEET = String.raw`(?:'(?:[^']|'')+'|[A-Za-z_\u00C0-\u024F][\w.\u00C0-\u024F]*)!`;
const CELL = String.raw`\$?[A-Z]{1,3}\$?[1-9][0-9]{0,6}`;
const REF = new RegExp(
  String.raw`(?<![\w.$'!\u00C0-\u024F])(${SHEET})?(${CELL}(?::${CELL})?)(?![\w(\u00C0-\u024F])`,
  "g"
);

/** Max. Länge eines Stringliterals in einer Excel-Formel. */
const MAX_LITERAL = 255;

export function isUInput(text: unknown): text is string {
  return typeof text === "string" && PREFIX.test(text);
}

/** Liefert die UX.U-Formel oder null, wenn der Text keine u:-Eingabe ist. Wirft bei ungültiger Eingabe. */
export function toUFormula(text: string): string | null {
  if (!isUInput(text)) return null;
  const body = text.replace(PREFIX, "").trim();
  if (!body) return null;

  const refs: string[] = [];
  const index = new Map<string, number>();

  // Ungerade Indizes = Stringliterale "…", bleiben unverändert
  const expr = body
    .split(/("(?:[^"\\]|\\.)*")/)
    .map((part, i) =>
      i % 2
        ? part
        : part.replace(REF, (_m, sheet: string | undefined, cell: string) => {
            const ref = (sheet ?? "") + cell;
            const key = ref.toUpperCase();
            let n = index.get(key);
            if (n === undefined) {
              refs.push(ref);
              n = refs.length;
              index.set(key, n);
            }
            return `$${n}`;
          })
    )
    .join("");

  return buildUFormula(expr, refs);
}

/** Baut '=UX.U("expr",ref1,ref2,…)' (englische Formelsyntax). */
function buildUFormula(expr: string, refs: string[]): string {
  const literal = expr.replace(/"/g, '""');
  if (literal.length > MAX_LITERAL) {
    throw new Error(`Ausdruck zu lang (${literal.length} > ${MAX_LITERAL} Zeichen)`);
  }
  return `=UX.U("${literal}"${refs.map((r) => "," + r).join("")})`;
}

/** Vergibt Platzhalter: gleicher Bezug → gleiche Nummer. */
function placeholders() {
  const refs: string[] = [];
  const index = new Map<string, number>();
  return {
    refs,
    get(ref: string): string {
      const key = ref.toUpperCase();
      let n = index.get(key);
      if (n === undefined) {
        refs.push(ref);
        n = refs.length;
        index.set(key, n);
      }
      return `$${n}`;
    },
  };
}

// ---------------------------------------------------------------------------
// Excel-Syntax: '=u(A1*B1 + "2 m^3")' → '=UX.U("$1*$2 + (2 m^3)",A1,B1)'
// Beginnt mit "=", daher funktioniert Excels Zeigemodus (Klick auf Zelle fügt Bezug ein).
// ---------------------------------------------------------------------------

const EXCEL_CALL = /^\s*=\s*(?:_xludf\.)?u\s*\(/i;

/** Excel-Funktionsnamen, die in math.js anders heißen (sonst: Kleinschreibung). */
const FUNC_MAP: Record<string, string> = {
  AVERAGE: "mean",
  SUM: "sum",
  MIN: "min",
  MAX: "max",
  COUNTA: "count", // ANZAHL2
  LN: "log",
  POWER: "pow",
  MEDIAN: "median",
  STDEV: "std",
  "STDEV.S": "std",
  VAR: "variance",
  "VAR.S": "variance",
  ROUNDUP: "ceil",
  ROUNDDOWN: "floor",
  TRUNC: "fix",
};

export function isUExcelInput(formula: unknown): formula is string {
  return typeof formula === "string" && EXCEL_CALL.test(formula);
}

/**
 * Wandelt '=u(…)' (englische Formelsyntax, wie in range.formulas) in eine UX.U-Formel um.
 * - "…"-Literale werden zu (…) – darin stehen Einheiten in math.js-Syntax
 * - Zellbezüge → Platzhalter, Excel-Funktionen → math.js-Funktionen
 * - nicht in Anführungszeichen stehende Namen bleiben (z. B. 3*m^3/h)
 * Liefert null, wenn die Formel nicht die Form '=u(…)' hat. Wirft bei nicht übersetzbaren Teilen.
 */
export function excelToUFormula(formula: string): string | null {
  const m = EXCEL_CALL.exec(formula);
  if (!m) return null;
  return translateExcel(formula, m[0].length, false);
}

/**
 * Korrektur: gewöhnliche Excel-Formel (englische Syntax) → UX.U-Formel,
 * z. B. '=SUM(C1:C3)' → '=UX.U("sum($1)",C1:C3)', '=C1*2' → '=UX.U("$1*2",C1)'.
 * Liefert null für Nicht-Formeln, UX.U- und =u(…)-Formeln. Wirft bei nicht übersetzbaren Teilen.
 */
export function excelFormulaToUFormula(formula: unknown): string | null {
  if (typeof formula !== "string" || !/^\s*=/.test(formula)) return null;
  const start = formula.indexOf("=") + 1;
  if (isUFormula(formula) || isUExcelInput(formula)) return null;
  return translateExcel(formula, start, true);
}

/**
 * Übersetzt Excel-Syntax ab `start` in einen math.js-Ausdruck mit Platzhaltern.
 * whole=false: bis zur schließenden Klammer von u( … ); whole=true: bis zum Formelende.
 */
function translateExcel(formula: string, start: number, whole: boolean): string {
  const ph = placeholders();
  const finish = (out: string) => {
    const expr = out.trim();
    if (!expr) throw new Error(whole ? "Formel ist leer" : "u() ist leer");
    if (whole && ph.refs.length === 0) throw new Error("Formel enthält keine Zellbezüge");
    return buildUFormula(expr, ph.refs);
  };
  const refSticky = new RegExp(REF.source, "y");
  const numSticky = /(?:\d+\.?\d*|\.\d+)(?:E[+-]?\d+)?/iy;
  const identSticky = /[A-Za-z_À-ɏ][\w.À-ɏ]*/y;

  let out = "";
  let depth = 0;
  let i = start;
  for (;;) {
    if (i >= formula.length) {
      if (whole && depth === 0) return finish(out);
      throw new Error(whole ? "Klammer nicht geschlossen" : "Klammer von u( nicht geschlossen");
    }
    const ch = formula[i];

    if (ch === '"') {
      let j = i + 1;
      let text = "";
      for (;;) {
        if (j >= formula.length) throw new Error("Anführungszeichen nicht geschlossen");
        if (formula[j] === '"') {
          if (formula[j + 1] === '"') {
            text += '"';
            j += 2;
            continue;
          }
          break;
        }
        text += formula[j++];
      }
      out += `(${text})`;
      i = j + 1;
      continue;
    }

    refSticky.lastIndex = i;
    const ref = refSticky.exec(formula);
    if (ref) {
      out += ph.get((ref[1] ?? "") + ref[2]);
      i = refSticky.lastIndex;
      continue;
    }

    numSticky.lastIndex = i;
    const num = numSticky.exec(formula);
    if (num) {
      i = numSticky.lastIndex;
      if (formula[i] === "%") {
        out += `(${num[0]}/100)`; // Rangfolge erhalten, z. B. A1^50%
        i++;
      } else {
        out += num[0];
      }
      continue;
    }

    identSticky.lastIndex = i;
    const ident = identSticky.exec(formula);
    if (ident) {
      const name = ident[0].replace(/^_xlfn\./i, ""); // neuere Funktionen: _xlfn.STDEV.S
      const j = identSticky.lastIndex;
      if (formula[j] === "(") {
        const upper = name.toUpperCase();
        if (upper === "PI" && formula[j + 1] === ")") {
          out += "pi";
          i = j + 2;
          continue;
        }
        out += FUNC_MAP[upper] ?? name.toLowerCase();
      } else if (/^(TRUE|FALSE)$/i.test(name)) {
        out += name.toLowerCase();
      } else {
        out += name; // Einheit oder Konstante
      }
      i = j;
      continue;
    }

    switch (ch) {
      case "(":
        depth++;
        out += ch;
        break;
      case ")":
        if (depth === 0) {
          if (whole) throw new Error("Schließende Klammer ohne öffnende");
          if (formula.slice(i + 1).trim() !== "") throw new Error("Formel enthält mehr als nur u(…)");
          return finish(out);
        }
        depth--;
        out += ch;
        break;
      case "<":
        if (formula[i + 1] === ">") {
          out += "!=";
          i++;
        } else out += ch;
        break;
      case "=":
        out += formula[i - 1] === "<" || formula[i - 1] === ">" ? "=" : "==";
        break;
      case "%":
        out += "/100";
        break;
      case "&":
        throw new Error("Textverkettung (&) wird nicht unterstützt");
      case "{":
        throw new Error("Matrixkonstanten {…} werden nicht unterstützt");
      case "#":
        throw new Error("Formel enthält einen Fehlerwert (#…)");
      case ":":
        throw new Error("Ganze Spalten/Zeilen (A:A, 1:1) werden nicht unterstützt");
      default:
        out += ch;
    }
    i++;
  }
}

// ---------------------------------------------------------------------------
// Rückwandlung: '=UX.U("$1*$2 + $3",A2,B2,C2)' → "u: A2*B2 + C2"
// ---------------------------------------------------------------------------

const REF_ONLY = new RegExp(String.raw`^(?:${SHEET})?${CELL}(?::${CELL})?$`);
const NUMBER = /^[+-]?(?:\d+\.?\d*|\.\d+)(?:E[+-]?\d+)?$/i;
const STRING_LITERAL = /^"((?:[^"]|"")*)"$/;
const CALL = /^\s*=\s*UX\.U\s*\(/i;

export function isUFormula(formula: unknown): formula is string {
  return typeof formula === "string" && CALL.test(formula);
}

/** Findet Zellbezug-ähnliche Token außerhalb von Stringliteralen. */
function hasRefs(expr: string): boolean {
  return expr
    .split(/("(?:[^"\\]|\\.)*")/)
    .some((part, i) => i % 2 === 0 && new RegExp(REF.source).test(part));
}

/** Zerlegt die Argumentliste einer Formel ab Position `start` (direkt nach "("). */
function splitArgs(s: string, start: number): string[] {
  const args: string[] = [];
  let depth = 0;
  let cur = "";
  let quote: string | null = null;
  for (let i = start; i < s.length; i++) {
    const ch = s[i];
    if (quote) {
      cur += ch;
      if (ch === quote) {
        if (s[i + 1] === quote) cur += s[++i]; // verdoppeltes Anführungszeichen
        else quote = null;
      }
    } else if (ch === '"' || ch === "'") {
      quote = ch;
      cur += ch;
    } else if (ch === "(" || ch === "{") {
      depth++;
      cur += ch;
    } else if ((ch === ")" || ch === "}") && depth > 0) {
      depth--;
      cur += ch;
    } else if (ch === ")") {
      if (cur.trim() !== "" || args.length > 0) args.push(cur.trim());
      if (s.slice(i + 1).trim() !== "") throw new Error("Formel enthält mehr als nur UX.U(…)");
      return args;
    } else if (ch === "," && depth === 0) {
      args.push(cur.trim());
      cur = "";
    } else {
      cur += ch;
    }
  }
  throw new Error("Klammer nicht geschlossen");
}

/** Excel-Argument → Text im u:-Ausdruck. */
function argToText(arg: string, n: number): string {
  if (REF_ONLY.test(arg)) return arg;
  if (NUMBER.test(arg)) return arg.startsWith("-") ? `(${arg})` : arg;
  const lit = STRING_LITERAL.exec(arg);
  if (lit) {
    const text = lit[1].replace(/""/g, '"');
    if (hasRefs(text)) throw new Error(`Argument $${n} ("${text}") enthält Zellbezug-ähnliche Namen`);
    return `(${text})`;
  }
  throw new Error(`Argument $${n} (${arg}) ist kein einfacher Zellbezug, keine Zahl und kein Text`);
}

/** Argumente einer UX.U-Formel nach dem Ausdruck (Zellbezüge, Zahlen, Texte). */
export function uFormulaArgs(formula: string): string[] {
  const m = CALL.exec(formula);
  if (!m) throw new Error("Keine UX.U-Formel");
  return splitArgs(formula, m[0].length).slice(1);
}

/** Zerlegt "Blatt1!A1:B2" / "'Blatt 1'!A1" in Blattname (oder undefined) und Adresse. */
export function splitRef(ref: string): { sheet?: string; address: string } {
  const i = ref.lastIndexOf("!");
  if (i < 0) return { address: ref };
  const raw = ref.slice(0, i);
  const sheet = raw.startsWith("'") ? raw.slice(1, -1).replace(/''/g, "'") : raw;
  return { sheet, address: ref.slice(i + 1) };
}

/**
 * Wandelt eine UX.U-Formel (englische Syntax, wie in range.formulas) in "u: …" zurück.
 * Wirft, wenn das nicht verlustfrei möglich ist.
 */
export function fromUFormula(formula: string): string {
  const m = CALL.exec(formula);
  if (!m) throw new Error("Keine UX.U-Formel");
  const args = splitArgs(formula, m[0].length);
  const lit = STRING_LITERAL.exec(args[0] ?? "");
  if (!lit) throw new Error("Erstes Argument ist kein Textliteral");
  const expr = lit[1].replace(/""/g, '"');
  if (hasRefs(expr)) {
    throw new Error("Ausdruck enthält Zellbezug-ähnliche Namen (würden beim Zurückschreiben als Bezug gelesen)");
  }

  const values = args.slice(1).map((a, i) => argToText(a, i + 1));
  const body = expr
    .split(/("(?:[^"\\]|\\.)*")/)
    .map((part, i) =>
      i % 2
        ? part
        : part.replace(/\$(\d+)/g, (_m, n: string) => {
            const v = values[+n - 1];
            if (v === undefined) throw new Error(`Platzhalter $${n} ohne Argument`);
            return v;
          })
    )
    .join("");
  return `u: ${body}`;
}
