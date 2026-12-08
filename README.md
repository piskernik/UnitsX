# UnitsX – Calculating with physical units in Excel

**English** · [Deutsch](README.de.md)

Office.js add-in for Excel (shared runtime) that enables calculations with units using [math.js](https://mathjs.org/):

| A        | B     | C                           | Result       |
|----------|-------|-----------------------------|--------------|
| 3 m^3/h  | 2 h   | `=UX.U("$1*$2",A1,B1)`      | `6 m³`       |
| 3 m^3/h  |       | `=UX.U("to($1, l/min)",A1)` | `50 l / min` |
| 3 m^3/h  | 2 h   | `=UX.U("$1+$2",A1,B1)`      | `#VALUE!`    |

Formulas are shown with the English list separator `,`; Excel with a German locale uses `;`.

## Installation

UnitsX is not (yet) in the Microsoft Store. Install it with the manifest from GitHub Pages: **[manifest.xml](https://piskernik.github.io/UnitsX/manifest.xml)** (right-click → save). The program files are loaded from there, so updates arrive automatically.

**Excel for Windows (desktop)**

Excel for Windows loads add-ins from your own manifests only via a **shared folder** (network path such as `\\PC-NAME\UnitsX`) – not from a local path like `C:\UnitsX` or from a web address.

1. **Create a folder and download the manifest.** Open **PowerShell** (Start → type “PowerShell”) and enter:
   ```powershell
   New-Item -ItemType Directory -Force C:\UnitsX
   Invoke-WebRequest https://piskernik.github.io/UnitsX/manifest.xml -OutFile C:\UnitsX\manifest.xml
   hostname
   ```
   `hostname` shows the computer name, e.g. `DESKTOP-ABC123`.
2. **Share the folder.** In File Explorer, right-click `C:\UnitsX` → *Properties* → tab *Sharing* → *Share…* → keep your own user → *Share* → *Done*. The network path is shown, e.g. `\\DESKTOP-ABC123\UnitsX`.
3. **Register the folder in Excel as a trusted catalog.** *File → Options → Trust Center → Trust Center Settings… → Trusted Add-in Catalogs*:
   - *Catalog Url*: the network path from step 2, e.g. `\\DESKTOP-ABC123\UnitsX`
   - click *Add catalog*
   - tick *Show in Menu* for the new entry
   - close both dialogs with *OK*
4. **Restart Excel completely.** Close all Excel windows; if in doubt, end remaining processes in PowerShell:
   ```powershell
   Stop-Process -Name EXCEL -Force -ErrorAction SilentlyContinue
   ```
5. **Insert the add-in.** Open a workbook → *Home → Add-ins → More Add-ins* (older versions: *Insert → My Add-ins*) → tab **SHARED FOLDER** → **UnitsX** → *Add*. The *Home* tab now shows the group **UnitsX**. If it is missing in another workbook, insert it again the same way.

Troubleshooting:

- *UnitsX does not appear under “Shared Folder”:* is *Show in Menu* ticked, is the catalog a network path (`\\…`), and was Excel really closed completely?
- *An old version keeps loading after an update:* close Excel and clear the Office add-in cache:
  ```powershell
  Stop-Process -Name EXCEL -Force -ErrorAction SilentlyContinue
  Remove-Item "$env:LOCALAPPDATA\Microsoft\Office\16.0\Wef\*" -Recurse -Force
  ```
- *Uninstall:* remove the catalog entry in the Trust Center, delete `C:\UnitsX` and stop sharing it.

**Excel for Mac (desktop)**

1. **Copy the manifest into Excel's add-in folder.** In **Terminal** (Spotlight → “Terminal”):
   ```sh
   mkdir -p ~/Library/Containers/com.microsoft.Excel/Data/Documents/wef
   curl -o ~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/UnitsX.manifest.xml https://piskernik.github.io/UnitsX/manifest.xml
   ```
   Without Terminal: download the manifest, in Finder choose *Go → Go to Folder…*, paste `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef` (create the `wef` folder in `Documents` if it is missing) and copy the file into it.
2. **Restart Excel** with ⌘Q (closing the window is not enough).
3. **Insert the add-in.** Open a workbook → *Home → Add-ins* → **Developer Add-ins** → **UnitsX**. The *Home* tab now shows the group **UnitsX**.

Troubleshooting:

- *An old version keeps loading after an update:* quit Excel with ⌘Q and clear the cache:
  ```sh
  rm -rf ~/Library/Containers/com.microsoft.Excel/Data/Library/Application\ Support/Microsoft/Office/16.0/Wef/*
  ```
- *Uninstall:* delete `UnitsX.manifest.xml` from the `wef` folder and restart Excel.

**Excel on the web** (excel.cloud.microsoft, also with a personal Microsoft account)

1. Download the manifest.
2. Open a workbook → *Home → Add-ins → More Add-ins* → *My Add-ins* → *Upload My Add-in* → select the manifest file → *Upload*.
3. Uploaded add-ins may only stay active for the current session; if UnitsX is missing later, upload it again.

**Organizations:** an admin uploads the manifest in the Microsoft 365 admin center under *Settings → Integrated apps* and assigns it to users or groups.

After installation: type `u: 3 m^3/h * 2 h` into a cell → `6 m³`. Help: *Home → UnitsX Help*. If the workbook should load UnitsX automatically next time, save it once after the first use.

## Usage

### Quick entry with `u:`

Entries starting with `u:` are rewritten automatically when confirmed:

```
u: A2*B2 + C2      →   =UX.U("$1*$2 + $3",A2,B2,C2)
u: sum(A2:A10)     →   =UX.U("sum($1)",A2:A10)
u: 'Sheet 1'!A1/h  →   =UX.U("$1/h",'Sheet 1'!A1)
```

- Cell references in **upper case** (A1, $B$2, A2:A10, Sheet1!A1, 'Sheet 1'!A1), units in **lower case** (`m3` is a unit, `M3` a cell).
- Same reference → same placeholder.
- Nothing is replaced inside `"…"`.
- References become real Excel arguments – Excel handles dependencies, copying and inserting rows itself.

### Entry with point mode: `=u(…)`

If the entry starts with `=`, Excel's point mode works – cells and ranges can be clicked:

```
=u(A1*B1 + "2 m^3")        →   =UX.U("$1*$2 + (2 m^3)",A1,B1)
=u(to(A1, "l/min"))        →   =UX.U("to($1,(l/min))",A1)
=u(SUM(A2:A10)*3*m^3/h)    →   =UX.U("sum($1)*3*m^3/h",A2:A10)
```

- The content must be valid Excel syntax: units in quotes or joined with `*`. Without quotes, units with digits (`m3` is cell M3) and `c`/`r` don't work.
- Excel functions are translated (`SUM` → `sum`, `AVERAGE` → `mean`, `LN` → `log`, `PI()` → `pi`, otherwise lower case), `<>` → `!=`, `50%` → `(50/100)`.
- Not supported: `&`, array constants `{…}`, whole columns/rows (`A:A`), formulas with more than `u(…)` (`=2*u(A1)`).

### Formula editor (task pane)

Enter an expression in `u:` syntax (units without quotes) in the task pane and insert references by clicking in the sheet:

1. Select the target cell, click into the editor field – an existing `UX.U` / `=u(…)` formula is loaded.
2. Clicking or selecting a range in the sheet inserts the reference at the cursor (a further selection without typing replaces it, as in point mode; other sheets with sheet name).
3. Click into the field again to continue typing (add-ins cannot take the focus back from the sheet).
4. Enter = apply, Esc = cancel. The generated formula is shown below as a preview.

### Editing (converting back)

Select cells with `UX.U` formulas and choose *Home → UnitsX → u: ⇄ Formula* – or **⌘⇧U** (Mac) / **Ctrl+Alt+Shift+U** (Windows/web; can be changed in the task pane under ⚙ Settings), or the button in the task pane:

```
=UX.U("$1*$2 + $3",A2,B2,C2)   →   u: A2*B2 + C2
```

Edit the text and confirm with Enter – the formula is regenerated. If the text stays unchanged (Enter on unchanged content does not trigger a change event in Excel), the cell becomes a formula again when the selection leaves it. The command toggles: applied to `u:` text again, it creates the formula immediately. Number and text arguments are inlined (`"3 m^3/h"` → `(3 m^3/h)`). Formulas that cannot be converted back losslessly are not converted (with the reason in the task pane): nested calls (`=2*UX.U(…)`), calculated arguments (`SUM(A1:A3)`) or expressions with names that look like cell references.

### Fixing faulty formulas

Ordinary Excel formulas with UnitsX cells return `#VALUE!`, e.g. `=SUM(C1:C3)` or `=C1*2`. To fix:

- **Right-click** the cell(s) → **UnitsX: Fix formula**
- or **u: ⇄ Formula** (ribbon, keyboard shortcut, task pane) – also converts faulty formulas in the selection
- or with the task pane open: select the faulty cell or enter the formula → a **suggested fix** with “Apply” appears at the top
- or **automatically on entry** – option in the task pane under ⚙ Settings, off by default. Only applies if the formula returns an error, **every** cell used is usable – a number, empty, a UnitsX result (entity) or text with a valid unit such as `3 m^3/h` – and at least one has a unit. Otherwise (e.g. a cell with `5 apples` or an error value) the formula is left alone; the suggestion in the task pane still appears. The setting applies to the add-in as a whole, also without the task pane open.

| Excel formula | becomes |
|---|---|
| `=SUM(C1:C3)` | `=UX.U("sum($1)",C1:C3)` = `u: sum(C1:C3)` |
| `=AVERAGE(C1:C3)` | `u: mean(C1:C3)` |
| `=MAX(C1:C3,D1)` | `u: max(C1:C3,D1)` |
| `=C1*2` | `u: C1*2` |

Only formulas that show an error and contain cell references are converted. Not convertible: text concatenation `&`, whole columns `A:A`, array constants. `sum`, `mean`, `min`, `max`, `median` and `count` (`COUNT`, `COUNTA`) skip empty cells in ranges.

### Function `UX.U(expression, values…)`

- `expression`: math.js expression with placeholders `$1`, `$2`, … for the following arguments. Inside the string, math.js syntax applies (comma as argument separator, point as decimal separator); outside, the Excel syntax of your locale.
- `values`: any number of cells or ranges. Cell contents may be:
  - number
  - text with unit (`3 m^3/h`, `2 h`, `50 l/min`)
  - UnitsX entity (result of another `UX.U` formula)
  - ranges become math.js matrices (e.g. for `sum()`, `max()`)
- Errors (e.g. incompatible units) → `#VALUE!` with the error message in the tooltip.

`min` is treated as the unit minute, except directly before `(` (then function `min()`).

### Unit of the result

| Operation | Rule | Example |
|---|---|---|
| `+`, `−`, `sum`, `min`, `max`, `mean`, `median` | unit of the **first** operand | `1 km + 300 m` → `1.3 km`, `300 m + 1 km` → `1300 m` |
| `*`, `/` | units are kept, units of the same kind are converted to the first one and cancelled | `3 m^3/h · 2 h` → `6 m³`, `50 l/min · 2 h` → `6000 l`, `10 kW · 2 h` → `20 kW·h` |
| all | no automatic prefixes, no conversion to derived units | `2 kN · 3 m` → `6 kN·m` (not `6 kJ`) |

Force a specific unit with `to()`: `to($1*$2, kWh)` → `20 kWh`.

Integer exponents are shown as superscripts (`m³`, `m / s²`, `s⁻¹`), compound units with a multiplication dot (`kW·h`, `kg·m / s²`, `W / (m²·K)`). `·` is read as multiplication on input. Both notations work for input: `3 m^3/h` and `3 m³/h`. In `=u(…)`, put units with superscripts in quotes.

### Available units

All units of [math.js](https://mathjs.org/docs/datatypes/units.html), plus `°C`/`°F`, `cal*` (thus `kcal`) and `PS` from UnitsX. Units marked with `*` accept SI prefixes (`km`, `mA`, `kWh`, `MPa`, `ml` …).

| Quantity | Units |
|---|---|
| Length | `m*`, `in`, `ft`, `yd`, `mi`, `angstrom`, `mil`, `rod`, `chain` |
| Area | `m2*`, `hectare`, `acre`, `sqin`, `sqft`, `sqyd`, `sqmi` (or `m^2`/`m²`, `km²` …) |
| Volume | `m3*`, `l*`/`L*`, `cc`, `cuin`, `cuft`, `gal`, `qt`, `pt`, `cup`, `floz`, `teaspoon`, `tablespoon`, `bbl`, `obl` |
| Mass | `g*`, `t*`/`tonne*`, `oz`, `lb`/`lbm`, `stone`, `grain`, `cwt` |
| Time | `s*`, `min`, `h`, `day`, `week`, `month`, `year`, `decade`, `century` |
| Frequency | `Hz*` |
| Angle | `rad*`, `deg*`, `grad*`, `arcmin`, `arcsec`, `cycle` |
| Temperature | `K*`, `°C` (= `degC*`), `°F` (= `degF*`), `degR*` |
| Force | `N*`, `dyn*`, `lbf`, `kgf`, `kip*` |
| Energy | `J*`, `Wh*`, `cal*` (`kcal`), `eV*`, `BTU*`, `erg*` |
| Power | `W*`, `PS`, `VA*`, `VAR*`, `hp` |
| Pressure | `Pa*`, `bar*`, `atm`, `psi`, `torr`, `mmHg`, `mmH2O`, `cmH2O` |
| Electrical | `A*`, `V*`, `ohm*`, `C*`, `Ah*`, `F*`, `H*`, `S*` |
| Magnetic | `Wb*`, `T*` |
| Amount of substance, light | `mol*`, `cd*` |
| Data | `b*`/`bit*`, `B*`/`byte*`, plus binary prefixes `Ki`, `Mi`, `Gi` … |

Full names and plurals work too (`meter`, `hours`, `liters`, `newton` …).

**Prefixes:** `q r y z a f p n u m c d da h k M G T P E Z Y R Q`. Micro is written as `u` (`um`, `uF`).

Notes:

- **Celsius/Fahrenheit:** input as `°C` or `degC`, output as `°C` (`to(20 °C, °F)` → `68 °F`). In `=u(…)`, use quotes: `=u("20 °C")`. Because of the offset scale, `°C` is not cancelled against other temperature units. Use `K` for temperature differences in products such as W/(m²·K).
- **Derived units** are composed of base units: `N m`, `N*m` or `N·m` (no `Nm`).
- **Minutes:** `min` is the minute. `min(…)` with parentheses is the minimum function.
- **Calorie:** `cal` = 4.184 J (thermochemical), `kcal` = 4.184 kJ. **PS** = 735.49875 W (metric horsepower; `hp` is the imperial one).
- **Not available** are e.g. `Nm³`, `knot` and currencies. They can be added with `math.createUnit` in `src/functions/units.ts`.

### Result

- Result with unit → **entity** displayed as `6 m³` with the fields
  - `Value` / `Wert` (number in the displayed unit, full precision) – e.g. `=C1.Value`
  - `Unit` / `Einheit` (text, e.g. `m³`)
  - `Formula` / `Formel` (readable expression with cell addresses, e.g. `A1*B1`)
- Both sets of names are always present – `=C1.Value` and `=C1.Wert` work in every language. The card only shows the fields of the selected language.
- Plain number → number, otherwise text.

Ordinary Excel arithmetic with entity cells (`=C1*2`) returns `#VALUE!` – use `C1.Value` or `UX.U` instead.

### Language

UnitsX is available in English (default) and German.

- **Task pane, messages, error texts in cells, diagnostic log:** follow the Excel language; can be set under *⚙ Settings → Language* (applies to all workbooks). Error texts of cells already calculated change after *Recalculate*.
- **Ribbon, context menu, add-in name, description of `UX.U` in the function wizard:** always follow the Excel language (manifest overrides for `de-DE`, `de-AT`, `de-CH`; the build creates `functions-de.json` from the texts in `webpack.config.js`). The function name stays `UX.U` in every language.
- **Formulas** are language-independent: `u:`, `=u(…)`, `UX.U`, units, function names (`sum`, `to`) and the decimal point in the expression.
- New language: add a dictionary in `src/i18n.ts`, unit names in `src/taskpane/unitlist.ts`, overrides in `manifest.xml`.

## Development

Requirements: Node (LTS, via fnm), Excel for Microsoft 365 (desktop).

```sh
npm install
npm start          # dev manifest, build, dev server on https://localhost:3000, sideloading
npm stop
npm run build      # production build to dist/
npm run validate   # validate the manifest
npm run icons      # render icons from design/icons/*.svg to assets/ (macOS, ImageMagick)
```

**Dev vs. published version:** `manifest.xml` is the manifest of the published version (GitHub Pages / store, id `d50bf9af-…`). `npm start` generates `manifest.dev.xml` from it (`scripts/dev-manifest.js`) with its own id and the name **UnitsX Dev** (ribbon group “UnitsX Dev”). Do not load both versions in Excel at the same time – both use the function namespace `UX` and rewrite `u:` entries. Workbooks saved with one version reference that version's id.

Important on macOS:

- **Sideloading procedure:** start Excel first, then open the workbook. Do **not** additionally activate the add-in under developer add-ins if the workbook has already loaded it – otherwise two instances run and commands arrive nowhere or in the wrong one. Toggle via ribbon or task pane; in this state the keyboard shortcut does not reach the add-in (dialog “no longer available”). The same dialog appears if Excel is started directly with the workbook.
- The task pane has a log of all add-in instances under *⚙ Settings → Diagnostics* (id in `[…]`).
- Excel reads the sideload folder `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/` only at startup. After manifest changes: `npm stop`, `npm start`, quit Excel with ⌘Q, reopen, activate the add-in under *Home → Add-ins → Developer add-ins*.
- If old functions/metadata stick (`#NAME?`), clear the cache with Excel closed:
  `~/Library/Containers/com.microsoft.Excel/Data/Library/Application Support/Microsoft/Office/16.0/Wef/`
- Check whether an old dev server is still running: `lsof -iTCP:3000 -sTCP:LISTEN`.
- The shared runtime starts when the workbook is opened (`StartupBehavior.load`). The setting is stored in the document – save the workbook once after the first activation.

### Structure

| File | Content |
|-------|--------|
| `src/functions/functions.ts` | Custom function `UX.U` (metadata generated from JSDoc) |
| `src/functions/units.ts` | Evaluation with unit rules (first operand, cancelling, no auto prefixes), no Office dependency |
| `src/rewriter/parse.ts` | Parser `u: …` ⇄ `=UX.U(...)` and `=u(…)` / Excel formula → `=UX.U(...)`, no Office dependency |
| `src/editor/editor.ts` | Formula editor in the task pane (references by clicking) |
| `src/rewriter/rewriter.ts` | `worksheets.onChanged` handler, startup behavior, converting the selection |
| `src/fixer/hint.ts` | Suggested fix and automatic fix of faulty Excel formulas |
| `src/i18n.ts` | Translations English/German (task pane, messages, errors, diagnostics), no Office dependency |
| `src/taskpane/` | Shared runtime entry point, task pane with tabs Tools / Help / ⚙ Settings; `unitlist.ts` = unit list with search, `dom-i18n.ts` = translation of static texts |
| `design/icons/` | Icon sources (SVG) and render script |
| `src/shortcuts.json` | Keyboard shortcut (via `ExtendedOverrides` in the manifest) |
| `src/support.html` | Support and privacy page (`SupportUrl`), repository link inserted at build time |
| `.github/workflows/pages.yml` | Build and publish to GitHub Pages |
| `manifest.xml` | XML manifest of the published version (namespace `UX`), English with German overrides |
| `scripts/dev-manifest.js` | Generates `manifest.dev.xml` (own id, “UnitsX Dev”) for `npm start` |
| `docs/store-listing.md`, `design/store/` | Store texts, test notes, screenshot plan, 300 × 300 icon |
| `webpack.config.js` | Build; contains a workaround for the `functions.json` conflict of the metadata plugin in watch mode |

## Deployment

Testing central deployment (from the local dev server, own account only): see [docs/admin-center.md](docs/admin-center.md) (German).

Set the production URL at build time (with trailing `/`); all `https://localhost:3000/` URLs in the manifest are replaced:

```sh
UNITSX_URL_PROD=https://unitsx.example.com/ npm run build
```

Then copy `dist/` to an HTTPS server and upload `dist/manifest.xml` in the Microsoft 365 admin center under *Integrated apps*.

### GitHub Pages

The workflow [.github/workflows/pages.yml](.github/workflows/pages.yml) builds on every push to `main` and publishes `dist/` to GitHub Pages. The Pages URL is set automatically as `UNITSX_URL_PROD`, and the manifest is validated.

| File | URL |
|---|---|
| Manifest | https://piskernik.github.io/UnitsX/manifest.xml |
| Task pane | https://piskernik.github.io/UnitsX/taskpane.html |
| Support and privacy (`SupportUrl` in the manifest) | https://piskernik.github.io/UnitsX/support.html |

One-time setup for a fork: create the repository (**public** for Pages on the free plan), push to `main`, *Settings → Pages → Build and deployment → Source:* **GitHub Actions**.

The published manifest has the same add-in id as the dev manifest. To test the hosted version, first `npm stop`, clear the Wef cache, then sideload the manifest from Pages (copy it into the `wef` folder). For Microsoft Store / admin center: increase the version in `manifest.xml` with every manifest change.

## License

[MIT](LICENSE) © 2026 Piskernik Engineering
