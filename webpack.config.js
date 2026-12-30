/* eslint-disable no-undef */

require("dotenv").config(); // loads .env into process.env for the DefinePlugin injection below

const path = require("path");
const fs = require("fs");
const webpack = require("webpack");
const devCerts = require("office-addin-dev-certs");
const CopyWebpackPlugin = require("copy-webpack-plugin");
const HtmlWebpackPlugin = require("html-webpack-plugin");
// Custom Functions spike (Phase 0, see C:\Users\prana\.claude\plans\mellow-hopping-whisper.md) —
// generates functions.json (the metadata manifest.xml's CustomFunctions ExtensionPoint points at)
// by parsing the @customfunction JSDoc tags in src/functions/functions.js at build time, so that
// file never needs to be hand-edited to match.
const CustomFunctionsMetadataPlugin = require("custom-functions-metadata-plugin");

const urlDev = "https://localhost:3000/";
const PROD_BASE = "https://goindia-addin.netlify.app/"; // must match manifest.xml's own hardcoded SourceLocation domain

// Team-testing manifest identity. manifest_test.xml is DERIVED from manifest.xml at build time
// (see the CopyWebpackPlugin pattern below) so there is only ever one manifest to maintain — it is
// the same add-in, pointed at the same hosted files, with a different <Id> and DisplayName.
//
// Why a separate <Id> is needed at all: Excel caches an add-in's declared capabilities per <Id>.
// PROD_ID shipped v1.2.0.0-v1.8.0.0 with NO CustomFunctions/SharedRuntime extension points, so on
// any machine that already side-loaded one of those builds, Excel keeps serving that cached
// "this add-in has no custom functions" registration — every =GIA.* formula comes back #NAME? even
// though v1.9.0.0's manifest declares them correctly. Re-adding the manifest and restarting Excel
// does NOT clear it. A never-before-seen <Id> gets a clean registration, which is why the
// localhost manifest (its own distinct <Id>) always worked while the hosted one did not.
const PROD_ID = "d2b44c70-d52e-4581-a233-f09e592bf9e5";
const TEST_ID = "08c9ed1b-818c-4713-9491-dde980cc719c";

// Single source of truth for the version: manifest.xml's own <Version> tag (the same value you
// already bump by hand for every Partner Center submission) — not a separate package.json field
// that could drift out of sync with it.
function getManifestVersion() {
  const manifestContent = fs.readFileSync(path.resolve(__dirname, "manifest.xml"), "utf8");
  const match = manifestContent.match(/<Version>([\d.]+)<\/Version>/);
  if (!match) throw new Error("Could not find <Version> in manifest.xml");
  return match[1];
}

async function getHttpsOptions() {
  const httpsOptions = await devCerts.getHttpsServerOptions();
  return { ca: httpsOptions.ca, key: httpsOptions.key, cert: httpsOptions.cert };
}

// CopyWebpackPlugin with a `to` that escapes output.path (needed here since legacy-root must land
// at the true dist/ root while everything else builds into a versioned subfolder) hits a real,
// documented edge case — its asset tracking assumes everything lives under output.path, and an
// absolute `to` outside it can silently collide with webpack's own asset registry instead of doing
// a clean copy (confirmed empirically: the file that landed at dist/taskpane.js was neither
// legacy-root's content nor this build's own compiled output). Plain fs.cpSync after emit has no
// knowledge of webpack's asset tracking at all, so it can't collide with it.
class RestoreLegacyRootPlugin {
  constructor({ from, to }) {
    this.from = from;
    this.to = to;
  }
  apply(compiler) {
    compiler.hooks.afterEmit.tap("RestoreLegacyRootPlugin", () => {
      if (!fs.existsSync(this.from)) return;
      fs.cpSync(this.from, this.to, { recursive: true });
    });
  }
}

// Copies specific build outputs from this version's folder up to the TRUE dist/ root. Needed for
// the Google sign-in pages: google-signin-dialog.html builds its redirect_uri as
// `${location.origin}/google-signin-callback.html` — root-absolute, not relative — and that exact
// unversioned path is what is registered in Google Cloud as an Authorized redirect URI. If those
// two files only ever landed in dist/v{VERSION}/, the OAuth redirect would 404 on every release,
// and pointing them at a versioned path instead would mean re-registering a new redirect URI in
// Google Cloud for every single release.
//
// Deliberately NOT a CopyWebpackPlugin pattern with an absolute `to`: that escapes output.path and
// hits the asset-registry collision documented on RestoreLegacyRootPlugin above. Same fs.cpSync
// after emit approach, for the same reason.
//
// Must be registered AFTER RestoreLegacyRootPlugin — that one recursively copies the frozen
// snapshot over dist/ root, and these files have to survive it. (It wouldn't actually clobber them
// today, since legacy-root contains no google-signin*.html, but ordering shouldn't depend on that.)
// No-op when output.path already IS distRoot, i.e. every dev build.
class CopyToDistRootPlugin {
  constructor({ files, from, to }) {
    this.files = files;
    this.from = from;
    this.to = to;
  }
  apply(compiler) {
    compiler.hooks.afterEmit.tap("CopyToDistRootPlugin", () => {
      if (path.resolve(this.from) === path.resolve(this.to)) return;
      fs.mkdirSync(this.to, { recursive: true });
      for (const file of this.files) {
        const src = path.join(this.from, file);
        if (!fs.existsSync(src)) continue;
        fs.cpSync(src, path.join(this.to, file));
      }
    });
  }
}

// Both legacy-root/taskpane.js AND every finalized dist/v*/ release folder are git-tracked (so they
// survive every future clean CI checkout), which means none of them can ever contain the real
// OPENROUTER_KEY committed in plain text — that would put the live production key into git history.
// Each committed copy holds a placeholder instead; this plugin re-injects the real value (from
// .env, same source DefinePlugin already uses for the CURRENT build's own key) into every
// taskpane.js under dist/ after emit — dist/taskpane.js (the restored root) plus every
// dist/v*/taskpane.js inherited as-is from a past commit (any version other than the one just
// freshly compiled, which never contains the placeholder to begin with, making this a safe no-op
// for it). Runs on EVERY build, so it keeps working for whatever version gets committed next.
//
// Also covers functions.js (added for the Custom Functions spike, see
// C:\Users\prana\.claude\plans\mellow-hopping-whisper.md) — confirmed live that DefinePlugin
// bakes process.env.GOINDIASTOCKS_API_TOKEN into ANY file referencing it, not just taskpane.js
// (grepped the built dist/v*/functions.js for a literal fragment of the real token and found it);
// without this, a committed functions.js would publish that token in plain text the same way an
// unredacted taskpane.js would.
const SECRET_BEARING_FILENAMES = ["taskpane.js", "functions.js"];
class ReinjectSecretsPlugin {
  constructor({ distRoot, secretPlaceholder, secretValue }) {
    this.distRoot = distRoot;
    this.secretPlaceholder = secretPlaceholder;
    this.secretValue = secretValue;
  }
  apply(compiler) {
    compiler.hooks.afterEmit.tap("ReinjectSecretsPlugin", () => {
      if (!this.secretPlaceholder || !fs.existsSync(this.distRoot)) return;
      const candidates = SECRET_BEARING_FILENAMES.map((name) => path.join(this.distRoot, name));
      for (const entry of fs.readdirSync(this.distRoot, { withFileTypes: true })) {
        if (entry.isDirectory() && entry.name.startsWith("v")) {
          for (const name of SECRET_BEARING_FILENAMES) candidates.push(path.join(this.distRoot, entry.name, name));
        }
      }
      for (const file of candidates) {
        if (!fs.existsSync(file)) continue;
        const content = fs.readFileSync(file, "utf8");
        if (content.includes(this.secretPlaceholder)) {
          fs.writeFileSync(file, content.split(this.secretPlaceholder).join(this.secretValue || ""));
        }
      }
    });
  }
}

module.exports = async (env, options) => {
  const dev = options.mode === "development";
  const VERSION = getManifestVersion();

  // Dev builds stay exactly as before — unversioned, served from dist/ root at localhost, no
  // change to the local sideload/test workflow. Only production builds go versioned, since only
  // production builds are what a stale, already-approved Partner Center manifest could ever hit.
  const outputPath = dev ? path.resolve(__dirname, "dist") : path.resolve(__dirname, "dist", "v" + VERSION);
  const distRoot = path.resolve(__dirname, "dist");

  const config = {
    devtool: "source-map",
    entry: {
      polyfill: ["core-js/stable", "regenerator-runtime/runtime"],
      taskpane: ["./src/taskpane/taskpane.js", "./src/taskpane/taskpane.html"],
      commands: "./src/commands/commands.js",
      // Custom Functions spike — SEPARATE bundle from taskpane's own, but see the taskpane
      // HtmlWebpackPlugin below for why its output still gets loaded INTO taskpane.html rather
      // than a dedicated page: shared runtime (manifest.xml's <Runtimes>/<ExtensionPoint
      // xsi:type="CustomFunctions"><Page>) only shares the task pane's own localStorage identity
      // if custom functions actually execute in that SAME page's context, not a separate one.
      functions: "./src/functions/functions.js",
    },
    output: {
      path: outputPath,
      clean: true, // only ever cleans outputPath itself (this version's own folder) — never touches
                   // sibling dist/v*/ folders from earlier releases, or the frozen dist/ root below.
    },
    resolve: {
      extensions: [".html", ".js"],
    },
    module: {
      rules: [
        {
          test: /\.js$/,
          exclude: /node_modules/,
          use: {
            loader: "babel-loader",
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
      // Injects secrets from .env (never committed) as build-time string literals. This keeps the
      // raw key out of the git-tracked source file — taskpane.js references
      // process.env.OPENROUTER_KEY, and webpack replaces that exact expression with the real value
      // at build time. NOTE: the built dist/ output still contains the real value baked in (there's
      // no server here to keep it secret from the browser at runtime) — dist/ must stay
      // gitignored and treated as sensitive; this only fixes what gets committed to source control.
      new webpack.DefinePlugin({
        "process.env.OPENROUTER_KEY": JSON.stringify(process.env.OPENROUTER_KEY || ""),
        // Only ever used for the ut@gmail.com certification test account (UserId "test123"),
        // which isn't a real DB user so /dbcatalog/get-mcp-key can't resolve it — see
        // ensureMcpAccess() in taskpane.js. Same caveat as OPENROUTER_KEY: this still ends up
        // baked into the shipped dist/taskpane.js bundle, there's no way around that client-side.
        "process.env.TEST_MCP_KEY": JSON.stringify(process.env.TEST_MCP_KEY || ""),
        // api.goindiastocks.com's bearer token. Same caveat as the two above: baked into the
        // shipped bundle, readable via devtools/view-source/a one-line curl against the hosted
        // file — there is no server here to keep it secret from the browser at runtime.
        "process.env.GOINDIASTOCKS_API_TOKEN": JSON.stringify(process.env.GOINDIASTOCKS_API_TOKEN || ""),
      }),
      new HtmlWebpackPlugin({
        filename: "taskpane.html",
        template: "./src/taskpane/taskpane.html",
        // "functions" belongs here: shared runtime means the SAME page backs both the visible task
        // pane AND Excel's persistent custom-functions host, so functions.js's associate(...) calls
        // need to run in this exact page (see the entry comment above).
        //
        // It was briefly removed on the theory that it double-loaded functions.js (Office also
        // declares <Script resid="Functions.Script.Url"> against this same <Page>). That was wrong:
        // the localhost build has always included it and registers fine, so double-loading is not
        // what breaks registration — an invalid `result` in functions.json was (see get()'s
        // @returns). Keep this list matching the known-working localhost build.
        chunks: ["polyfill", "taskpane", "functions"],
      }),
      // Custom Functions spike — generates dist/.../functions.json from functions.js's own
      // @customfunction JSDoc tags; manifest.xml's CustomFunctions ExtensionPoint Metadata
      // SourceLocation points at this file.
      new CustomFunctionsMetadataPlugin({
        input: "./src/functions/functions.js",
        output: "functions.json",
      }),
      new CopyWebpackPlugin({
        patterns: [
          {
            from: "assets/*",
            to: "assets/[name][ext][query]",
          },
          {
            from: "EULA.html",
            to: "[name][ext]",
          },
          {
            from: "privacy.html",
            to: "[name][ext]",
          },
          {
            // Target for every custom function's @helpUrl (see functions.js) — Excel's own
            // "Help on this function" link opens this, with a #fragment per function. Same
            // copy convention as EULA.html/privacy.html just above: a plain static page, not
            // part of the webpack module graph.
            from: "help.html",
            to: "[name][ext]",
          },
          {
            // "Open in Excel" in the model-is-ready email; also lifted to the dist/ root below.
            from: "open-model.html",
            to: "[name][ext]",
          },
          {
            // The whole PDF behind an "As Reported" number. Links to it are written into workbooks,
            // so it is also lifted to the dist/ root below.
            from: "source-pdf.html",
            to: "[name][ext]",
          },
          {
            from: "index.html",
            to: "[name][ext]",
          },
          {
            // Google sign-in dialog pages (Office.context.ui.displayDialogAsync from
            // taskpane.html's startGoogleSignIn). This `to` is relative to output.path, so on a
            // production build these land in dist/v{VERSION}/ along with everything else —
            // CopyToDistRootPlugin below is what additionally lifts them to the unversioned dist/
            // root, which is where Google's registered Authorized redirect URI actually points.
            from: "google-signin-dialog.html",
            to: "[name][ext]",
          },
          {
            from: "google-signin-callback.html",
            to: "[name][ext]",
          },
          {
            // Netlify header rules. Only has any effect at the PUBLISH ROOT, which is dist/ — this
            // emits it into this version's folder so CopyToDistRootPlugin below can lift it there,
            // the same route google-signin*.html already takes. See _headers itself for why the
            // Access-Control-Allow-Origin rule it carries is what makes =GIA.* formulas resolve.
            from: "_headers",
            to: "_headers",
            toType: "file",
          },
          {
            from: "manifest*.xml",
            to: "[name]" + "[ext]",
            transform(content) {
              if (dev) return content;
              // Points this version's OWN manifest copy at its own versioned folder — this is the
              // file you'd actually submit to Partner Center for THIS release. Self-contained on
              // purpose: also re-points icon URLs into this version's folder, trading a little
              // duplicated icon weight per release for zero fragile selective-URL matching.
              return content.toString().split(PROD_BASE).join(`${PROD_BASE}v${VERSION}/`);
            },
          },
          {
            // The manifest to hand to colleagues for testing — derived from manifest.xml above, so
            // it can never drift from it. Identical in every respect except <Id> and DisplayName
            // (see TEST_ID's comment for why the distinct Id is what actually makes =GIA.* resolve
            // on a machine that has previously installed a pre-v1.9.0.0 build). Installs alongside
            // the production add-in rather than replacing it, so a tester keeps both.
            from: "manifest.xml",
            to: "manifest_test.xml",
            transform(content) {
              let xml = content.toString();
              if (!dev) xml = xml.split(PROD_BASE).join(`${PROD_BASE}v${VERSION}/`);
              return xml
                .split(PROD_ID)
                .join(TEST_ID)
                .replace(
                  '<DisplayName DefaultValue="GoIndia Stocks for Excel"/>',
                  `<DisplayName DefaultValue="GoIndia Stocks for Excel (v${VERSION} TEST)"/>`
                );
            },
          },
        ],
      }),
      new HtmlWebpackPlugin({
        filename: "commands.html",
        template: "./src/commands/commands.html",
        chunks: ["polyfill", "commands"],
      }),
      // Restores the frozen, currently-live production snapshot to the TRUE dist/ root (not this
      // version's own versioned subfolder) after every build — this is what keeps whatever manifest
      // Partner Center already has approved working, no matter what changes in src/ going forward.
      // Then re-injects the real OPENROUTER_KEY into every placeholder-holding taskpane.js under
      // dist/ (root + any inherited past-release folders) — see ReinjectSecretsPlugin above.
      // Skipped in dev: irrelevant to local sideload testing.
      ...(dev
        ? []
        : [
            new RestoreLegacyRootPlugin({
              from: path.resolve(__dirname, "legacy-root"),
              to: distRoot,
            }),
            new CopyToDistRootPlugin({
              // help.html needs the exact same treatment as the Google sign-in pages above: every
              // @helpUrl in functions.js (see custom-functions-metadata-plugin's generated
              // functions.json) is a hardcoded, UNVERSIONED absolute URL
              // (https://goindia-addin.netlify.app/help.html#...) — Excel's "Help on this function"
              // link opens that literal string verbatim, with none of the manifest*.xml PROD_BASE
              // rewriting above applied to it. Without this, help.html only ever lands in this
              // version's own dist/v{VERSION}/ folder, which RestoreLegacyRootPlugin's legacy-root
              // snapshot (frozen from before help.html existed) then paves over at the true dist/
              // root — so the hosted link 404s even though the file is sitting right there one
              // folder down. Confirmed live: Partner Center's "Your offer must have the helpUrl
              // property set" re-submission opened exactly that 404.
              files: ["google-signin-dialog.html", "google-signin-callback.html", "_headers", "help.html", "open-model.html", "source-pdf.html"],
              from: outputPath,
              to: distRoot,
            }),
            new ReinjectSecretsPlugin({
              distRoot,
              secretPlaceholder: "__REDACTED_OPENROUTER_KEY__",
              secretValue: process.env.OPENROUTER_KEY || "",
            }),
            // TEST_MCP_KEY needs exactly the same treatment and did not have it. It is a real,
            // long-lived MCP JWT (the Microsoft-certification bypass account's), DefinePlugin bakes
            // it into the bundle just like the OpenRouter key, and this repository is PUBLIC — so a
            // committed dist/v*/taskpane.js carrying the literal token is a published credential.
            // v1.2.0.0/v1.3.0.0 predate the key and happen to be clean; v1.4.0.0 onward are not.
            // Without a second pass here, redacting it would instead break the bypass account on
            // every committed older release, since nothing would put the value back at build time.
            new ReinjectSecretsPlugin({
              distRoot,
              secretPlaceholder: "__REDACTED_TEST_MCP_KEY__",
              secretValue: process.env.TEST_MCP_KEY || "",
            }),
            // Same treatment, added proactively this time rather than after the fact: any
            // dist/v*/ folder committed from here on would otherwise bake the real
            // api.goindiastocks.com bearer token straight into git history the moment it's built.
            new ReinjectSecretsPlugin({
              distRoot,
              secretPlaceholder: "__REDACTED_GOINDIASTOCKS_API_TOKEN__",
              secretValue: process.env.GOINDIASTOCKS_API_TOKEN || "",
            }),
          ]),
    ],
    devServer: {
      headers: {
        "Access-Control-Allow-Origin": "*",
      },
      // Dev-only: lets the sideloaded local build call the website's DataGPT chat routes
      // same-origin (see DATAGPT_CHAT_URL in taskpane.js), because www.goindiastocks.com does not
      // answer CORS preflight for our origin yet. Has no effect on production builds.
      // timeout/proxyTimeout: DataGPT's own SSE response can sit silent for a while mid-stream
      // (e.g. while the backend runs a slow tool call) with no bytes sent to keep the connection
      // alive — node-http-proxy's default idle timeout was closing that gap early, surfacing as an
      // ECONNRESET in this terminal and a "first datagpt call in a turn fails, the retry succeeds"
      // pattern client-side. Matched to DATAGPT_TIMEOUT_MS so the proxy never cuts a stream shorter
      // than the client's own deliberate abort would anyway.
      proxy: [
        { context: ["/api/chatai"], target: "https://www.goindiastocks.com", changeOrigin: true, secure: true, timeout: 300000, proxyTimeout: 300000 },
      ],
      server: {
        type: "https",
        options: env.WEBPACK_BUILD || options.https !== undefined ? options.https : await getHttpsOptions(),
      },
      port: process.env.npm_package_config_dev_server_port || 3000,
    },
  };

  return config;
};
