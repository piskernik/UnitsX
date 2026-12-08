import { create, all } from "mathjs";
import type { MathNode, Unit } from "mathjs";
import { err } from "../i18n";

/**
 * Auswertung von Ausdrücken mit Einheiten (math.js) nach UnitsX-Regeln:
 *
 * - +, −, sum, min, max, mean, median: Ergebnis in der Einheit des ERSTEN Operanden
 *   (math.js nähme sonst die des zweiten bzw. wählte selbst).
 * - *, /: keine automatische Umwandlung in abgeleitete Einheiten (kW·h bleibt kW h, nicht J).
 *   Gleichartige Einheiten werden in die zuerst vorkommende umgerechnet und gekürzt
 *   (m^3/h · h → m^3, l/min · h → l).
 * - Keine automatischen Präfixe (6000 l statt 6 kl). Gewünschte Einheit mit to(…, Einheit).
 *
 * Ohne Office-Abhängigkeit (testbar mit Node).
 */

export const math = create(all);

// Zusätzliche Einheiten (nicht in math.js): Kalorie (mit Präfixen → kcal) und PS (metrische Pferdestärke)
math.createUnit("cal", { definition: "4.184 J", prefixes: "short", aliases: ["calorie", "calories"] });
math.createUnit("PS", "735.49875 W");

/**
 * math.js löst Symbole zuerst als Funktion auf: "min" wäre min() statt Minute.
 * Daher "min" (nicht gefolgt von "(") → "minute" vor dem Parsen, und zurück bei der Ausgabe.
 */
export const preprocess = (s: string): string =>
  fromSuperscript(s)
    .replace(/°\s*([CF])\b/g, "deg$1") // °C, °F → degC, degF
    .replace(/[·⋅]/g, "*") // Malpunkt aus der Ausgabe (kW·h) wieder als Multiplikation lesen
    .replace(/\bmin\b(?!\s*\()/g, "minute");

/**
 * Zusammengesetzte Einheit mit Malpunkt: "kW h" → "kW·h", "(kg m) / s²" → "kg·m / s²".
 * Nur für die Einheit, nicht für Zahlen/Ausdrücke.
 */
function withDots(unit: string): string {
  return unit
    .replace(/^\(([^()]+)\)(?= \/)/, "$1")
    .replace(/(?<=[\w²³¹⁰-⁹)])\s+(?=[A-Za-z_(°À-ɏ])/g, "·");
}
export const postprocess = (s: string): string =>
  toSuperscript(s.replace(/\bminute\b/g, "min").replace(/\bdeg([CF])\b/g, "°$1"));

// Hochgestellte Exponenten: m^3 ⇄ m³, s^-1 ⇄ s⁻¹ (nur ganzzahlige Exponenten)
const SUP = "⁰¹²³⁴⁵⁶⁷⁸⁹";

function toSuperscript(s: string): string {
  return s.replace(/\^(-?)(\d+)(?![\d.])/g, (_m, minus: string, digits: string) =>
    (minus ? "⁻" : "") + [...digits].map((d) => SUP[+d]).join("")
  );
}

function fromSuperscript(s: string): string {
  return s.replace(/(⁻?)([⁰¹²³⁴⁵⁶⁷⁸⁹]+)/g, (_m, minus: string, digits: string) =>
    "^" + (minus ? "-" : "") + [...digits].map((d) => SUP.indexOf(d)).join("")
  );
}

const FORMAT = { precision: 10, lowerExp: -9, upperExp: 15 };

type UnitPart = { unit: any; prefix: any; power: number };

const sameDims = (a: number[], b: number[]) => a.length === b.length && a.every((x, i) => Math.abs(x - b[i]) < 1e-12);

/**
 * Gleichartige Einheiten (gleiche Dimension) in die zuerst vorkommende umrechnen und kürzen.
 * Der Wert bleibt unverändert (math.js speichert intern SI), nur die Darstellung ändert sich.
 * Liefert eine Zahl, wenn sich alle Einheiten wegkürzen.
 */
export function tidy(u: Unit): Unit | number {
  const groups: UnitPart[] = [];
  for (const part of (u as any).units as UnitPart[]) {
    const dims: number[] = part.unit.base.dimensions;
    const g =
      part.unit.offset === 0
        ? groups.find((x) => x.unit.offset === 0 && sameDims(x.unit.base.dimensions, dims))
        : undefined;
    if (g) g.power += part.power;
    else groups.push({ unit: part.unit, prefix: part.prefix, power: part.power });
  }
  const units = groups.filter((g) => Math.abs(g.power) > 1e-12);
  if (units.length === 0) return (u as any).value as number;
  const r: any = u.clone();
  r.units = units;
  r.fixPrefix = true;
  r.skipAutomaticSimplification = true;
  return r as Unit;
}

function firstUnit(args: unknown[]): Unit | undefined {
  for (const a of args) {
    if (math.isUnit(a)) return a as Unit;
    if (math.isMatrix(a) || Array.isArray(a)) {
      const flat = math.flatten(math.isMatrix(a) ? (a as any).toArray() : a) as unknown[];
      const f = firstUnit(flat);
      if (f) return f;
    }
  }
  return undefined;
}

/** Ergebnis von fn in die Einheit des ersten Operanden umrechnen. */
function inFirstUnit(fn: (...args: any[]) => any) {
  return (...args: any[]) => {
    const r = fn(...args);
    const first = firstUnit(args);
    if (!first || !math.isUnit(r)) return r;
    const t = tidy(first);
    return math.isUnit(t) ? (r as Unit).to((t as Unit).formatUnits()) : r;
  };
}

/**
 * Aggregatfunktion wie in Excel: alle Argumente (auch Bereiche) zu einer Liste,
 * leere Zellen (null) werden übersprungen – SUMME(C1:C10) mit Lücken funktioniert.
 */
function aggregate(fn: (values: any[]) => any) {
  return (...args: any[]) => {
    const values = nonEmpty(args);
    if (values.length === 0) throw err("err.noValues");
    return fn(values);
  };
}

/** Alle Argumente (auch Bereiche) als flache Liste ohne leere Zellen. */
function nonEmpty(args: any[]): unknown[] {
  return args
    .flatMap((a) => (math.isMatrix(a) || Array.isArray(a) ? (math.flatten(math.isMatrix(a) ? (a as any).toArray() : a) as unknown[]) : [a]))
    .filter((v) => v !== null && v !== undefined);
}

const UX_FUNCTIONS: Record<string, (...args: any[]) => any> = {
  uxAdd: inFirstUnit(math.add),
  uxSubtract: inFirstUnit(math.subtract),
  uxSum: inFirstUnit(aggregate((v) => math.sum(v))),
  uxMin: inFirstUnit(aggregate((v) => math.min(v))),
  uxMax: inFirstUnit(aggregate((v) => math.max(v))),
  uxMean: inFirstUnit(aggregate((v) => math.mean(v))),
  uxMedian: inFirstUnit(aggregate((v) => math.median(v))),
  // ANZAHL/ANZAHL2: nicht leere Werte zählen (math.js count zählte leere Zellen mit)
  uxCount: (...args: any[]) => nonEmpty(args).length,
};

const RENAME: Record<string, string> = {
  sum: "uxSum",
  min: "uxMin",
  max: "uxMax",
  mean: "uxMean",
  median: "uxMedian",
  count: "uxCount",
};

/** Wertet einen (bereits vorverarbeiteten) Ausdruck mit den UnitsX-Einheitenregeln aus. */
export function evaluateUnits(expr: string, scope: Record<string, unknown> = {}): unknown {
  const M = math as any;
  const node = math.parse(expr).transform((n: MathNode) => {
    const x = n as any;
    if (x.isOperatorNode && x.args.length === 2 && (x.fn === "add" || x.fn === "subtract")) {
      return new M.FunctionNode(new M.SymbolNode(x.fn === "add" ? "uxAdd" : "uxSubtract"), x.args);
    }
    if (x.isFunctionNode && x.fn.isSymbolNode && RENAME[x.fn.name]) {
      return new M.FunctionNode(new M.SymbolNode(RENAME[x.fn.name]), x.args);
    }
    return n;
  });
  return node.evaluate({ ...scope, ...UX_FUNCTIONS });
}

/** Ergibt der Text eine Größe mit Einheit (z. B. "3 m^3/h", "20 °C")? Reine Zahlen und Unbekanntes: nein. */
export function isUnitText(text: string): boolean {
  if (!/[A-Za-z°]/.test(text)) return false;
  try {
    return math.isUnit(evaluateUnits(preprocess(text)));
  } catch {
    return false;
  }
}

export type Formatted =
  | { kind: "unit"; text: string; wert: number; einheit: string }
  | { kind: "number"; value: number }
  | { kind: "text"; text: string };

/** Ergebnis für die Ausgabe aufbereiten: Text, Wert und Einheit passen immer zusammen. */
export function formatResult(result: unknown): Formatted {
  let r = result;
  if (math.isUnit(r)) r = tidy(r as Unit);
  if (typeof r === "number") return { kind: "number", value: r };
  if (!math.isUnit(r)) return { kind: "text", text: postprocess(math.format(r, FORMAT)) };

  const u = r as Unit;
  const wert = Number(u.toNumber().toPrecision(15)); // Rundungsreste wie 1000.9999999999999 entfernen
  const einheit = withDots(postprocess(u.formatUnits()));
  const text = `${math.format(wert, FORMAT)} ${einheit}`;
  return { kind: "unit", text, wert, einheit };
}
