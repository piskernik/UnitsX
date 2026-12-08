/* global document, HTMLInputElement */

/**
 * Einheitenübersicht mit Suche für die Hilfe (Auswahl der math.js-Einheiten plus UnitsX-Ergänzungen,
 * siehe src/functions/units.ts). Statisch, damit math.js nicht ins Taskpane-Bundle muss.
 * "*" = SI-Präfixe möglich (km, mA, kWh …).
 */

interface Group {
  name: string;
  /** zusätzliche Suchbegriffe */
  keywords: string;
  units: [symbol: string, description: string][];
}

const GROUPS: Group[] = [
  { name: "Länge", keywords: "weg strecke distanz abstand", units: [["m*", "Meter"], ["in", "Zoll"], ["ft", "Fuß"], ["yd", "Yard"], ["mi", "Meile"], ["angstrom", "Ångström"], ["mil", "1/1000 Zoll"]] },
  { name: "Fläche", keywords: "quadrat", units: [["m²", "Quadratmeter (km², cm² …)"], ["hectare", "Hektar"], ["acre", "Acre"], ["sqft", "Quadratfuß"], ["sqin", "Quadratzoll"], ["sqmi", "Quadratmeile"]] },
  { name: "Volumen", keywords: "raum inhalt kubik liter", units: [["m³", "Kubikmeter (dm³, cm³ …)"], ["l* / L*", "Liter (ml, hl …)"], ["cc", "Kubikzentimeter"], ["gal", "US-Gallone"], ["qt", "Quart"], ["pt", "Pint"], ["cup", "Tasse"], ["floz", "Flüssigunze"], ["teaspoon", "Teelöffel"], ["tablespoon", "Esslöffel"], ["bbl", "Barrel (Bier)"], ["obl", "Barrel (Öl)"], ["cuft", "Kubikfuß"]] },
  { name: "Masse", keywords: "gewicht", units: [["g*", "Gramm (kg, mg …)"], ["t*", "Tonne"], ["oz", "Unze"], ["lb", "Pfund (avoirdupois)"], ["stone", "Stone"], ["grain", "Grain"], ["cwt", "Hundredweight"]] },
  { name: "Zeit", keywords: "dauer", units: [["s*", "Sekunde (ms …)"], ["min", "Minute"], ["h", "Stunde"], ["day", "Tag"], ["week", "Woche"], ["month", "Monat"], ["year", "Jahr"]] },
  { name: "Frequenz", keywords: "drehzahl", units: [["Hz*", "Hertz (kHz, MHz …)"]] },
  { name: "Geschwindigkeit", keywords: "tempo", units: [["m/s", "Meter pro Sekunde"], ["km/h", "Kilometer pro Stunde"], ["mi/h", "Meilen pro Stunde"]] },
  { name: "Winkel", keywords: "grad", units: [["rad*", "Radiant"], ["deg*", "Grad"], ["grad*", "Gon"], ["arcmin", "Bogenminute"], ["arcsec", "Bogensekunde"], ["cycle", "Umdrehung"]] },
  { name: "Temperatur", keywords: "celsius fahrenheit kelvin wärme", units: [["K*", "Kelvin (auch für Differenzen)"], ["°C", "Grad Celsius (= degC)"], ["°F", "Grad Fahrenheit (= degF)"], ["degR", "Grad Rankine"]] },
  { name: "Kraft", keywords: "newton", units: [["N*", "Newton (kN …)"], ["kgf", "Kilopond"], ["lbf", "Pound-force"], ["dyn*", "Dyn"], ["kip", "Kip"]] },
  { name: "Energie", keywords: "arbeit wärme kalorie", units: [["J*", "Joule (kJ, MJ …)"], ["Wh*", "Wattstunde (kWh …)"], ["cal*", "Kalorie, 4,184 J (kcal)"], ["eV*", "Elektronenvolt"], ["BTU", "British Thermal Unit"], ["erg", "Erg"]] },
  { name: "Leistung", keywords: "pferdestärke", units: [["W*", "Watt (kW, MW …)"], ["PS", "Pferdestärke, 735,49875 W"], ["hp", "Horsepower, 745,7 W"], ["VA*", "Voltampere"], ["VAR*", "Blindleistung"]] },
  { name: "Druck", keywords: "spannung", units: [["Pa*", "Pascal (hPa, kPa, MPa …)"], ["bar*", "Bar (mbar …)"], ["atm", "Atmosphäre"], ["psi", "Pound per square inch"], ["torr", "Torr"], ["mmHg", "mm Quecksilbersäule"], ["mmH2O", "mm Wassersäule"]] },
  { name: "Elektrisch", keywords: "strom spannung widerstand ladung kapazität", units: [["A*", "Ampere"], ["V*", "Volt"], ["ohm*", "Ohm"], ["C*", "Coulomb"], ["Ah*", "Amperestunde (mAh …)"], ["F*", "Farad (uF, nF …)"], ["H*", "Henry"], ["S*", "Siemens"]] },
  { name: "Magnetisch", keywords: "fluss", units: [["Wb*", "Weber"], ["T*", "Tesla"]] },
  { name: "Stoffmenge, Licht", keywords: "chemie", units: [["mol*", "Mol"], ["cd*", "Candela"]] },
  { name: "Daten", keywords: "speicher bit byte", units: [["b*", "Bit"], ["B*", "Byte (kB, MB, KiB, MiB …)"]] },
];

const norm = (s: string) => s.toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "");

export function setupUnitList(): void {
  const input = document.getElementById("unit-search") as HTMLInputElement | null;
  const list = document.getElementById("unit-list");
  if (!input || !list) return;

  const render = () => {
    const q = norm(input.value.trim());
    list.textContent = "";
    let shown = 0;
    for (const g of GROUPS) {
      const groupHit = !q || norm(`${g.name} ${g.keywords}`).includes(q);
      const units = groupHit ? g.units : g.units.filter(([sym, desc]) => norm(`${sym} ${desc}`).includes(q));
      if (units.length === 0) continue;
      shown += units.length;
      const head = document.createElement("div");
      head.className = "unit-group";
      head.textContent = g.name;
      list.appendChild(head);
      for (const [sym, desc] of units) {
        const row = document.createElement("div");
        row.className = "unit-row";
        const code = document.createElement("code");
        code.textContent = sym;
        const span = document.createElement("span");
        span.textContent = desc;
        row.append(code, span);
        list.appendChild(row);
      }
    }
    if (shown === 0) list.textContent = "Keine Treffer. Alle math.js-Einheiten: mathjs.org/docs/datatypes/units.html";
    else {
      const foot = document.createElement("div");
      foot.className = "hint";
      foot.textContent = "* = mit SI-Präfixen (k, M, m, u …)";
      list.appendChild(foot);
    }
  };
  input.addEventListener("input", render);
  render();
}
