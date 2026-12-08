import { evaluateUnits, formatResult, isUnitText, math, preprocess } from "./units";
import { err, getLang } from "../i18n";

/**
 * Calculates with physical units. $1, $2 … stand for the following arguments. Example: =UX.U("$1*$2",A1,B1) with A1 = 3 m^3/h and B1 = 2 h returns 6 m³.
 * @customfunction U
 * @requiresParameterAddresses
 * @param expr Expression in math.js syntax with $1, $2 …, e.g. "$1*$2", "to($1, l/min)" or "sum($1)"
 * @param [values] Cells, ranges or values for $1, $2 …, e.g. A1, A2:A10 or "3 m^3/h"
 * @param invocation Invocation context (cell addresses)
 * @returns {any} Result with unit (entity)
 */
export function u(expr: string, values?: any[][][], invocation?: CustomFunctions.Invocation): any {
  try {
    const scope: Record<string, unknown> = {};
    (values ?? []).forEach((v, i) => (scope[`p${i + 1}`] = toMath(v)));
    const result = evaluateUnits(preprocess(expr.replace(/\$(\d+)/g, "p$1")), scope);
    return toExcel(result, formula(expr, invocation));
  } catch (e) {
    throw new CustomFunctions.Error(CustomFunctions.ErrorCode.invalidValue, (e as Error).message);
  }
}

/**
 * Brücke zur Taskpane (gleiche Shared Runtime, aber eigenes Bundle): die automatische Korrektur
 * prüft damit, ob Textzellen Einheiten enthalten, ohne math.js ein zweites Mal zu laden.
 */
(globalThis as any).UnitsXBridge = { isUnitText };

/**
 * Feldnamen der Entity je Sprache. Immer beide Sätze liefern: Formeln wie =C1.Wert oder =C1.Value
 * funktionieren dann unabhängig von der eingestellten Sprache; die Felder der anderen Sprache
 * sind auf der Karte und in der Autovervollständigung ausgeblendet.
 */
const FIELDS = {
  en: { value: "Value", unit: "Unit", formula: "Formula" },
  de: { value: "Wert", unit: "Einheit", formula: "Formel" },
} as const;

const HIDDEN = { propertyMetadata: { excludeFrom: { cardView: true, autoComplete: true, calcCompare: true } } };

/** Ergebnis → Excel: Einheit → Entity, Zahl → Zahl, sonst Text. */
function toExcel(result: unknown, formel: string): any {
  const f = formatResult(result);
  if (f.kind === "number") return f.value;
  if (f.kind === "text") return f.text;
  const lang = getLang();
  const properties: Record<string, any> = {};
  for (const [l, names] of Object.entries(FIELDS)) {
    const extra = l === lang ? {} : HIDDEN;
    properties[names.value] = { type: "Double", basicValue: f.wert, ...extra };
    properties[names.unit] = { type: "String", basicValue: f.einheit, ...extra };
    properties[names.formula] = { type: "String", basicValue: formel, ...extra };
  }
  return {
    type: "Entity",
    text: f.text,
    properties,
    layouts: { card: { title: { property: FIELDS[lang].formula } } },
  };
}

/** Einzelzelle → Wert, Bereich → Matrix (leere Zellen → null, von sum/min/max/mean/median übersprungen). */
function toMath(v: any[][]): unknown {
  if (v.length === 1 && v[0].length === 1) return conv(v[0][0]);
  return math.matrix(v.map((row) => row.map((x) => (isEmpty(x) ? null : conv(x)))) as any);
}

const isEmpty = (x: any) => x === null || x === undefined || (typeof x === "string" && x.trim() === "");

/** Zellwert → math.js: Zahl, Text mit Einheit, UnitsX-Entity oder Excel-Zellwertobjekt. */
function conv(x: any): unknown {
  if (typeof x === "number") return x;
  if (typeof x === "boolean") return x ? 1 : 0;
  if (typeof x === "string") return x.trim() === "" ? 0 : evaluateUnits(preprocess(x));
  if (x && typeof x === "object") {
    if (x.type === "Entity" && x.properties) {
      const p = x.properties;
      const wert = basic(p.Value ?? p.Wert);
      const einheit = basic(p.Unit ?? p.Einheit);
      if (typeof wert === "number") return einheit ? math.unit(wert, preprocess(String(einheit))) : wert;
      if (typeof x.text === "string") return conv(x.text);
    }
    if ("basicValue" in x) return conv(x.basicValue);
  }
  throw err("err.unsupportedCell", { value: JSON.stringify(x) });
}

/** Eigenschaft einer Entity: entweder primitiver Wert oder { type, basicValue }. */
function basic(p: any): unknown {
  return p && typeof p === "object" && "basicValue" in p ? p.basicValue : p;
}

/** Lesbare Formel: $n → Zelladresse (ohne Blattname, wenn gleiches Blatt wie die Formelzelle). */
function formula(expr: string, invocation?: CustomFunctions.Invocation): string {
  const raw: any[] = (invocation?.parameterAddresses as any[]) ?? [];
  // Index 0 = expr; wiederholbarer Parameter kann verschachtelt geliefert werden
  const addrs: string[] = raw.slice(1).flat(Infinity).map(String);
  const ownSheet = sheetOf(invocation?.address);
  const short = (a: string) => (ownSheet && sheetOf(a) === ownSheet ? a.slice(a.lastIndexOf("!") + 1) : a);
  return expr.replace(/\$(\d+)/g, (m, n) => (addrs[+n - 1] ? short(addrs[+n - 1]) : m));
}

function sheetOf(address?: string): string | undefined {
  const i = address?.lastIndexOf("!") ?? -1;
  return address && i > 0 ? address.slice(0, i) : undefined;
}
