/* eslint-disable no-undef */

const devCerts = require("office-addin-dev-certs");
const CopyWebpackPlugin = require("copy-webpack-plugin");
const HtmlWebpackPlugin = require("html-webpack-plugin");
const TerserPlugin = require("terser-webpack-plugin");
const webpack = require("webpack");
const fs = require("fs");
const os = require("os");
const path = require("path");

const urlDev = "https://localhost:3000/";
const urlProd = "https://localhost:3000/";

async function getHttpsOptions() {
  // Reuse the certificate already created by office-addin-dev-certs when it
  // exists. The library tries to reinstall/remove the certificate on every
  // start, which can fail with EPERM on Windows and prevent localhost:3000
  // from serving the manifest icons at all.
  const certDir = path.join(os.homedir(), ".office-addin-dev-certs");
  const certFiles = {
    ca: path.join(certDir, "ca.crt"),
    key: path.join(certDir, "localhost.key"),
    cert: path.join(certDir, "localhost.crt"),
  };
  if (Object.values(certFiles).every((file) => fs.existsSync(file))) {
    return {
      ca: fs.readFileSync(certFiles.ca),
      key: fs.readFileSync(certFiles.key),
      cert: fs.readFileSync(certFiles.cert),
    };
  }
  const httpsOptions = await devCerts.getHttpsServerOptions();
  return { ca: httpsOptions.ca, key: httpsOptions.key, cert: httpsOptions.cert };
}

module.exports = async (env, options) => {
  const dev = options.mode === "development";
  const config = {
    // Full source maps in dev only: prod maps double peak memory and the
    // production minify workers crash under constrained heaps (see TEST_REPORT).
    devtool: dev ? "source-map" : false,
    entry: {
      polyfill: ["core-js/stable", "regenerator-runtime/runtime"],
      taskpane: "./src/taskpane/index.tsx",
      commands: "./src/commands/commands.ts",
      "confirm-dialog": "./src/dialogs/confirm-dialog.tsx",
    },
    output: {
      clean: true,
    },
    resolve: {
      extensions: [".ts", ".tsx", ".html", ".js"],
    },
    module: {
      rules: [
        {
          test: /\.tsx?$/,
          exclude: /node_modules/,
          // Type-checking happens via `npx tsc --noEmit` / `npm test`;
          // the bundler only transpiles (memory + speed).
          use: [{ loader: "ts-loader", options: { transpileOnly: true } }],
        },
        {
          test: /\.css$/,
          use: ["style-loader", "css-loader"],
        },
        {
          test: /\.(png|jpg|jpeg|gif|ico)$/,
          type: "asset/resource",
          generator: {
            filename: "assets/[name][ext]",
          },
        },
        {
          test: /\.html$/,
          exclude: /node_modules/,
          use: "html-loader",
        },
      ],
    },
    plugins: [
      new HtmlWebpackPlugin({
        filename: "taskpane.html",
        template: "./src/taskpane/taskpane.html",
        chunks: ["polyfill", "taskpane"],
      }),
      new HtmlWebpackPlugin({
        filename: "commands.html",
        template: "./src/commands/commands.html",
        chunks: ["polyfill", "commands"],
      }),
      new HtmlWebpackPlugin({
        filename: "confirm-dialog.html",
        template: "./src/dialogs/confirm-dialog.html",
        chunks: ["polyfill", "confirm-dialog"],
      }),
      new CopyWebpackPlugin({
        patterns: [
          {
            from: "assets/",
            to: "assets/",
            noErrorOnMissing: true,
          },
          {
            from: "manifest.xml",
            to: "manifest.xml",
            transform(content) {
              if (dev) {
                return content;
              }
              return content.toString().replace(new RegExp(urlDev, "g"), urlProd);
            },
          },
        ],
      }),
      new webpack.ProvidePlugin({
        Promise: ["es6-promise", "Promise"],
      }),
    ],
    // Windows chokidar can crash scanning node_modules ("UNKNOWN: scandir");
    // never watch dependencies. Static watch is disabled below for the same
    // reason — webpack's own watcher handles every source asset we ship.
    watchOptions: {
      ignored: /node_modules/,
    },
    // Cap minifier workers: jest-worker cloning OOMs on big bundles in this
    // environment — run terser in-process instead (slower, reliable).
    optimization: {
      minimizer: [new TerserPlugin({ parallel: false })],
    },
  };

  // Dev-only concerns stay out of production builds: HTTPS cert access and
  // the devServer block are attached only when serving.
  const isServe = process.argv.some((arg) => arg.includes("serve"));
  if (isServe) {
    config.devServer = {
      server: {
        type: "https",
        options: await getHttpsOptions(),
      },
      port: 3000,
      headers: {
        "Access-Control-Allow-Origin": "*",
      },
      // WebView2 otherwise reuses stale add-in bundles across restarts, but
      // Office refuses to use ribbon icons served with Cache-Control
      // no-store/no-cache and substitutes its generic blue placeholder.
      // Keep bundles uncached and let the image assets be cacheable.
      setupMiddlewares: (middlewares, devServer) => {
        if (!devServer) {
          throw new Error("webpack-dev-server is not defined");
        }
        middlewares.unshift({
          name: "pawa-cache-control",
          middleware: (req, res, next) => {
            if (req.path.startsWith("/assets/")) {
              res.removeHeader("Cache-Control");
            } else {
              res.setHeader("Cache-Control", "no-store");
            }
            next();
          },
        });
        return middlewares;
      },
      static: {
        directory: __dirname,
        // Do not recursively watch the repo (node_modules chokidar crash).
        watch: false,
        // serve-static otherwise adds its own Cache-Control: public,max-age=0,
        // which Office also treats as an uncacheable ribbon icon.
        staticOptions: {
          cacheControl: false,
        },
      },
    };
  }

  return config;
};
