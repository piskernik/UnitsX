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
      if (compilation.compiler.isChild()) delete compilation.assets[this.options.output];
    });
  }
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
            from: "manifest*.xml",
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
