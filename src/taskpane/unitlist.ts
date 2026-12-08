/* global document, HTMLInputElement */

import { getLang, t } from "../i18n";

/**
 * Einheitenübersicht mit Suche für die Hilfe (Auswahl der math.js-Einheiten plus UnitsX-Ergänzungen,
 * siehe src/functions/units.ts). Statisch, damit math.js nicht ins Taskpane-Bundle muss.
 * "*" = SI-Präfixe möglich (km, mA, kWh …). Gesucht wird in beiden Sprachen.
 */

type Text = { en: string; de: string };

interface Group {
  name: Text;
  /** zusätzliche Suchbegriffe (beide Sprachen) */
  keywords: string;
  units: [symbol: string, description: Text][];
}

const u = (symbol: string, en: string, de: string = en): [string, Text] => [symbol, { en, de }];

const GROUPS: Group[] = [
  { name: { en: "Length", de: "Länge" }, keywords: "distance weg strecke distanz abstand", units: [u("m*", "metre", "Meter"), u("in", "inch", "Zoll"), u("ft", "foot", "Fuß"), u("yd", "yard"), u("mi", "mile", "Meile"), u("angstrom", "ångström"), u("mil", "1/1000 inch", "1/1000 Zoll")] },
  { name: { en: "Area", de: "Fläche" }, keywords: "square quadrat", units: [u("m²", "square metre (km², cm² …)", "Quadratmeter (km², cm² …)"), u("hectare", "hectare", "Hektar"), u("acre", "acre"), u("sqft", "square foot", "Quadratfuß"), u("sqin", "square inch", "Quadratzoll"), u("sqmi", "square mile", "Quadratmeile")] },
  { name: { en: "Volume", de: "Volumen" }, keywords: "capacity cubic litre liter raum inhalt kubik", units: [u("m³", "cubic metre (dm³, cm³ …)", "Kubikmeter (dm³, cm³ …)"), u("l* / L*", "litre (ml, hl …)", "Liter (ml, hl …)"), u("cc", "cubic centimetre", "Kubikzentimeter"), u("gal", "US gallon", "US-Gallone"), u("qt", "quart"), u("pt", "pint"), u("cup", "cup", "Tasse"), u("floz", "fluid ounce", "Flüssigunze"), u("teaspoon", "teaspoon", "Teelöffel"), u("tablespoon", "tablespoon", "Esslöffel"), u("bbl", "barrel (beer)", "Barrel (Bier)"), u("obl", "barrel (oil)", "Barrel (Öl)"), u("cuft", "cubic foot", "Kubikfuß")] },
  { name: { en: "Mass", de: "Masse" }, keywords: "weight gewicht", units: [u("g*", "gram (kg, mg …)", "Gramm (kg, mg …)"), u("t*", "tonne", "Tonne"), u("oz", "ounce", "Unze"), u("lb", "pound (avoirdupois)", "Pfund (avoirdupois)"), u("stone", "stone"), u("grain", "grain"), u("cwt", "hundredweight")] },
  { name: { en: "Time", de: "Zeit" }, keywords: "duration dauer", units: [u("s*", "second (ms …)", "Sekunde (ms …)"), u("min", "minute", "Minute"), u("h", "hour", "Stunde"), u("day", "day", "Tag"), u("week", "week", "Woche"), u("month", "month", "Monat"), u("year", "year", "Jahr")] },
  { name: { en: "Frequency", de: "Frequenz" }, keywords: "rpm drehzahl", units: [u("Hz*", "hertz (kHz, MHz …)", "Hertz (kHz, MHz …)")] },
  { name: { en: "Speed", de: "Geschwindigkeit" }, keywords: "velocity tempo", units: [u("m/s", "metres per second", "Meter pro Sekunde"), u("km/h", "kilometres per hour", "Kilometer pro Stunde"), u("mi/h", "miles per hour", "Meilen pro Stunde")] },
  { name: { en: "Angle", de: "Winkel" }, keywords: "degree grad", units: [u("rad*", "radian", "Radiant"), u("deg*", "degree", "Grad"), u("grad*", "gradian", "Gon"), u("arcmin", "arcminute", "Bogenminute"), u("arcsec", "arcsecond", "Bogensekunde"), u("cycle", "revolution", "Umdrehung")] },
  { name: { en: "Temperature", de: "Temperatur" }, keywords: "celsius fahrenheit kelvin heat wärme", units: [u("K*", "kelvin (also for differences)", "Kelvin (auch für Differenzen)"), u("°C", "degree Celsius (= degC)", "Grad Celsius (= degC)"), u("°F", "degree Fahrenheit (= degF)", "Grad Fahrenheit (= degF)"), u("degR", "degree Rankine", "Grad Rankine")] },
  { name: { en: "Force", de: "Kraft" }, keywords: "newton", units: [u("N*", "newton (kN …)", "Newton (kN …)"), u("kgf", "kilogram-force", "Kilopond"), u("lbf", "pound-force"), u("dyn*", "dyne", "Dyn"), u("kip", "kip")] },
  { name: { en: "Energy", de: "Energie" }, keywords: "work heat calorie arbeit wärme kalorie", units: [u("J*", "joule (kJ, MJ …)", "Joule (kJ, MJ …)"), u("Wh*", "watt-hour (kWh …)", "Wattstunde (kWh …)"), u("cal*", "calorie, 4.184 J (kcal)", "Kalorie, 4,184 J (kcal)"), u("eV*", "electronvolt", "Elektronenvolt"), u("BTU", "British thermal unit"), u("erg", "erg")] },
  { name: { en: "Power", de: "Leistung" }, keywords: "horsepower pferdestärke", units: [u("W*", "watt (kW, MW …)", "Watt (kW, MW …)"), u("PS", "metric horsepower, 735.49875 W", "Pferdestärke, 735,49875 W"), u("hp", "horsepower, 745.7 W", "Horsepower, 745,7 W"), u("VA*", "volt-ampere", "Voltampere"), u("VAR*", "reactive power", "Blindleistung")] },
  { name: { en: "Pressure", de: "Druck" }, keywords: "stress spannung", units: [u("Pa*", "pascal (hPa, kPa, MPa …)", "Pascal (hPa, kPa, MPa …)"), u("bar*", "bar (mbar …)"), u("atm", "atmosphere", "Atmosphäre"), u("psi", "pound per square inch"), u("torr", "torr"), u("mmHg", "millimetre of mercury", "mm Quecksilbersäule"), u("mmH2O", "millimetre of water", "mm Wassersäule")] },
  { name: { en: "Electrical", de: "Elektrisch" }, keywords: "current voltage resistance charge capacitance strom spannung widerstand ladung kapazität", units: [u("A*", "ampere"), u("V*", "volt"), u("ohm*", "ohm"), u("C*", "coulomb"), u("Ah*", "ampere-hour (mAh …)", "Amperestunde (mAh …)"), u("F*", "farad (uF, nF …)"), u("H*", "henry"), u("S*", "siemens")] },
  { name: { en: "Magnetic", de: "Magnetisch" }, keywords: "flux fluss", units: [u("Wb*", "weber"), u("T*", "tesla")] },
  { name: { en: "Amount of substance, light", de: "Stoffmenge, Licht" }, keywords: "chemistry chemie", units: [u("mol*", "mole", "Mol"), u("cd*", "candela")] },
  { name: { en: "Data", de: "Daten" }, keywords: "storage speicher bit byte", units: [u("b*", "bit"), u("B*", "byte (kB, MB, KiB, MiB …)")] },
];

const norm = (s: string) => s.toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "");

/** Richtet Suche und Liste ein; liefert die Render-Funktion (für Sprachwechsel). */
export function setupUnitList(): () => void {
  const input = document.getElementById("unit-search") as HTMLInputElement | null;
  const list = document.getElementById("unit-list");
  if (!input || !list) return () => {};

  const render = () => {
    const lang = getLang();
    const q = norm(input.value.trim());
    list.textContent = "";
    let shown = 0;
    for (const g of GROUPS) {
      const groupHit = !q || norm(`${g.name.en} ${g.name.de} ${g.keywords}`).includes(q);
      const units = groupHit
        ? g.units
        : g.units.filter(([sym, d]) => norm(`${sym} ${d.en} ${d.de}`).includes(q));
      if (units.length === 0) continue;
      shown += units.length;
      const head = document.createElement("div");
      head.className = "unit-group";
      head.textContent = g.name[lang];
      list.appendChild(head);
      for (const [sym, d] of units) {
        const row = document.createElement("div");
        row.className = "unit-row";
        const code = document.createElement("code");
        code.textContent = sym;
        const span = document.createElement("span");
        span.textContent = d[lang];
        row.append(code, span);
        list.appendChild(row);
      }
    }
    if (shown === 0) list.textContent = t("units.none");
    else {
      const foot = document.createElement("div");
      foot.className = "hint";
      foot.textContent = t("units.prefixNote");
      list.appendChild(foot);
    }
  };
  input.addEventListener("input", render);
  render();
  return render;
}
