/* eslint-disable no-undef */

const devCerts = require("office-addin-dev-certs");
const CopyWebpackPlugin = require("copy-webpack-plugin");
const CustomFunctionsMetadataPlugin = require("custom-functions-metadata-plugin");
const HtmlWebpackPlugin = require("html-webpack-plugin");
const path = require("path");

const urlDev = "https://localhost:3000/";
// Produktions-URL (mit abschließendem /), z. B. UNITSX_URL_PROD=https://unitsx.homelab.example/ npm run build
const urlProd = process.env.UNITSX_URL_PROD || "https://unitsx.example.invalid/";
// Repository-Link für die Support-Seite (in GitHub Actions automatisch gesetzt)
const repoUrl = process.env.GITHUB_REPOSITORY
  ? `https://github.com/${process.env.GITHUB_REPOSITORY}`
  : process.env.UNITSX_REPO_URL || "https://github.com/";

/* global console, require, module, process, __dirname */

/**
 * Workaround: CustomFunctionsMetadataPlugin schreibt functions.json auch in Child-Compilations
 * (HtmlWebpackPlugin, CSS). Im Watch-Modus behalten gecachte Child-Compilations die alte Version
 * → "Conflict: Multiple assets emit different content to the same filename functions.json"
 * und der Dev-Server liefert veraltete Metadaten. Nur die Haupt-Compilation darf die Datei erzeugen.
 */
class MetadataPlugin extends CustomFunctionsMetadataPlugin {
  apply(compiler) {
    super.apply(compiler);
    compiler.hooks.compilation.tap("MetadataPluginChildFix", (compilation) => {
      if (compilation.compiler.isChild()) {
        delete compilation.assets[this.options.output];
        return;
      }
      // Lokalisierte Metadaten: functions-de.json (im Manifest per Override für de-DE/-AT/-CH)
      compilation.hooks.processAssets.tap(
        { name: "MetadataPluginLocalize", stage: compilation.PROCESS_ASSETS_STAGE_ADDITIONAL },
        () => {
          const asset = compilation.assets[this.options.output];
          if (!asset) return;
          const base = JSON.parse(asset.source().toString());
          const baseUrl = compiler.options.mode === "development" ? urlDev : urlProd;
          // Link „Hilfe zu dieser Funktion“ im Funktionsassistenten → Beispiele auf der Support-Seite
          for (const fn of base.functions) fn.helpUrl = `${baseUrl}support.html#function`;
          compilation.updateAsset(this.options.output, new compiler.webpack.sources.RawSource(JSON.stringify(base, null, 4)));
          for (const [lang, texts] of Object.entries(FUNCTION_TEXTS)) {
            const json = localizeMetadata(JSON.parse(JSON.stringify(base)), texts);
            for (const fn of json.functions) fn.helpUrl = `${baseUrl}support.html#${texts.helpAnchor}`;
            compilation.emitAsset(
              this.options.output.replace(/\.json$/, `-${lang}.json`),
              new compiler.webpack.sources.RawSource(JSON.stringify(json, null, 4))
            );
          }
        }
      );
    });
  }
}

/**
 * Übersetzte Beschreibungen der Custom Functions (Englisch steht im JSDoc von functions.ts).
 * Funktionsnamen bleiben gleich (UX.U), damit Formeln in jeder Excel-Sprache funktionieren.
 */
const FUNCTION_TEXTS = {
  de: {
    helpAnchor: "funktion",
    U: {
      description:
        'Rechnet mit physikalischen Einheiten. $1, $2 … stehen für die folgenden Argumente. Beispiel: =UX.U("$1*$2";A1;B1) mit A1 = 3 m^3/h und B1 = 2 h ergibt 6 m³.',
      parameters: {
        expr: 'Ausdruck in math.js-Syntax mit $1, $2 …, z. B. "$1*$2", "to($1, l/min)" oder "sum($1)"',
        values: 'Zellen, Bereiche oder Werte für $1, $2 …, z. B. A1, A2:A10 oder "3 m^3/h"',
      },
    },
  },
};

function localizeMetadata(metadata, texts) {
  for (const fn of metadata.functions) {
    const tr = texts[fn.id];
    if (!tr || typeof tr !== "object") continue;
    if (tr.description) fn.description = tr.description;
    for (const p of fn.parameters ?? []) if (tr.parameters?.[p.name]) p.description = tr.parameters[p.name];
  }
  return metadata;
}

async function getHttpsOptions() {
  const httpsOptions = await devCerts.getHttpsServerOptions();
  return { ca: httpsOptions.ca, key: httpsOptions.key, cert: httpsOptions.cert };
}

module.exports = async (env, options) => {
  const dev = options.mode === "development";
  if (!dev && !process.env.UNITSX_URL_PROD) {
    console.warn("UnitsX: UNITSX_URL_PROD nicht gesetzt – dist/manifest.xml zeigt auf " + urlProd);
  }
  const config = {
    devtool: "source-map",
    entry: {
      polyfill: ["core-js/stable", "regenerator-runtime/runtime"],
      taskpane: ["./src/taskpane/taskpane.ts", "./src/taskpane/taskpane.html"],
      functions: "./src/functions/functions.ts",
    },
    output: {
      clean: true,
    },
    resolve: {
      extensions: [".ts", ".html", ".js"],
    },
    // functions.js enthält math.js (~670 KiB) – für ein Add-in üblich, Warnung erst ab 1 MiB
    performance: {
      maxAssetSize: 1024 * 1024,
      maxEntrypointSize: 1024 * 1024,
    },
    module: {
      rules: [
        {
          test: /\.ts$/,
          exclude: /node_modules/,
          use: {
            loader: "babel-loader"
          },
        },
        {
          test: /\.html$/,
          exclude: /node_modules/,
          use: "html-loader",
        },
        {
          test: /\.(png|jpg|jpeg|gif|ico)$/,
          type: "asset/resource",
          generator: {
            filename: "assets/[name][ext][query]",
          },
        },
      ],
    },
    plugins: [
      new MetadataPlugin({
        output: "functions.json",
        input: "./src/functions/functions.ts",
      }),
      new HtmlWebpackPlugin({
        filename: "taskpane.html",
        template: "./src/taskpane/taskpane.html",
        chunks: ["polyfill", "taskpane", "functions"],
      }),
      new CopyWebpackPlugin({
        patterns: [
          {
            from: "assets/*",
            to: "assets/[name][ext][query]",
          },
          {
            from: "src/shortcuts.json",
            to: "shortcuts.json",
          },
          {
            from: "src/support.html",
            to: "support.html",
            transform(content) {
              return content.toString().replaceAll("__REPO_URL__", repoUrl);
            },
          },
          {
            from: "manifest.xml", // nicht manifest.dev.xml (nur lokal, siehe scripts/dev-manifest.js)
            to: "[name]" + "[ext]",
            transform(content) {
              if (dev) {
                return content;
              } else {
                return content.toString().replaceAll(urlDev, urlProd);
              }
            },
          },
        ],
      }),
    ],
    devServer: {
      headers: {
        "Access-Control-Allow-Origin": "*",
      },
      server: {
        type: "https",
        options: env.WEBPACK_BUILD || options.https !== undefined ? options.https : await getHttpsOptions(),
      },
      port: process.env.npm_package_config_dev_server_port || 3000,
    },
  };

  return config;
};
