import { evaluateUnits, formatResult, math, preprocess } from "./units";

/**
 * Rechnet mit Einheiten. $1, $2 … stehen für die folgenden Argumente.
 * @customfunction U
 * @requiresParameterAddresses
 * @param expr Ausdruck, z. B. "$1*$2"
 * @param [values] Werte oder Zellen, z. B. "3 m^3/h"
 * @param invocation Aufrufkontext (Zelladressen)
 * @returns {any} Ergebnis mit Einheit (Entity)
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

/** Ergebnis → Excel: Einheit → Entity, Zahl → Zahl, sonst Text. */
function toExcel(result: unknown, formel: string): any {
  const f = formatResult(result);
  if (f.kind === "number") return f.value;
  if (f.kind === "text") return f.text;
  return {
    type: "Entity",
    text: f.text,
    properties: {
      Wert: { type: "Double", basicValue: f.wert },
      Einheit: { type: "String", basicValue: f.einheit },
      Formel: { type: "String", basicValue: formel },
    },
    layouts: { card: { title: { property: "Formel" } } },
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
      const wert = basic(x.properties.Wert);
      const einheit = basic(x.properties.Einheit);
      if (typeof wert === "number") return einheit ? math.unit(wert, preprocess(String(einheit))) : wert;
      if (typeof x.text === "string") return conv(x.text);
    }
    if ("basicValue" in x) return conv(x.basicValue);
  }
  throw new Error(`Nicht unterstützter Zellwert: ${JSON.stringify(x)}`);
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
