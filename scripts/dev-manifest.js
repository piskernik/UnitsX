/* eslint-disable no-undef */
/**
 * Erzeugt manifest.dev.xml aus manifest.xml – für die lokale Entwicklung (npm start).
 *
 * manifest.xml ist das Manifest der veröffentlichten Version (GitHub Pages / Store) und behält
 * seine ID. Die Dev-Version bekommt eine eigene ID und den Namen „UnitsX Dev“, damit beide
 * nicht kollidieren (gleiche ID = Excel verwechselt sie, z. B. im Cache).
 *
 * Wichtig: Dev- und veröffentlichte Version nicht gleichzeitig in Excel laden – beide nutzen den
 * Funktions-Namespace UX und schreiben u:-Eingaben um.
 */
const fs = require("fs");
const path = require("path");

const DEV_ID = "38487b79-71ba-46fb-a6c8-c58d3c7251c4";
const root = path.resolve(__dirname, "..");

let xml = fs.readFileSync(path.join(root, "manifest.xml"), "utf8");
const replace = (pattern, value, what) => {
  if (!pattern.test(xml)) throw new Error(`dev-manifest: ${what} nicht gefunden`);
  xml = xml.replace(pattern, value);
};
replace(/<Id>[^<]+<\/Id>/, `<Id>${DEV_ID}</Id>`, "<Id>");
replace(/<DisplayName DefaultValue="[^"]*"\/>/, '<DisplayName DefaultValue="UnitsX Dev"/>', "<DisplayName>");
replace(/(<bt:String id="CommandsGroup.Label" DefaultValue=")[^"]*("\/>)/, "$1UnitsX Dev$2", "CommandsGroup.Label");

fs.writeFileSync(path.join(root, "manifest.dev.xml"), xml);
console.log(`manifest.dev.xml erzeugt (ID ${DEV_ID}, „UnitsX Dev“)`);
