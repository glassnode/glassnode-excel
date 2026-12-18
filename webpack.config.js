/* eslint-disable no-undef */

const devCerts = require("office-addin-dev-certs");
const CopyWebpackPlugin = require("copy-webpack-plugin");
const CustomFunctionsMetadataPlugin = require("custom-functions-metadata-plugin");
const HtmlWebpackPlugin = require("html-webpack-plugin");
const path = require("path");
const fs = require("fs");
const { execSync } = require("child_process");
const webpack = require("webpack");

const urlDev = "https://localhost:3000/";
const urlProd = "https://cdn-msoffice.glassnode.com/msexcel/";

/* global require, module, process, __dirname */

// Writes version.json next to the build: the add-in version, the commit it was built from and
// whether the working tree had uncommitted changes. Served with the add-in, it records what
// the CDN runs (DEVELOPMENT.md -> Releasing).
class VersionFilePlugin {
  apply(compiler) {
    compiler.hooks.thisCompilation.tap("VersionFilePlugin", (compilation) => {
      compilation.hooks.processAssets.tap(
        { name: "VersionFilePlugin", stage: webpack.Compilation.PROCESS_ASSETS_STAGE_ADDITIONAL },
        () => {
          const versionSource = fs.readFileSync(path.join(__dirname, "src/version.ts"), "utf8");
          const version = (versionSource.match(/ADDIN_VERSION = '([^']+)'/) || [])[1] || "unknown";
          const git = (cmd) => {
            try {
              return execSync(cmd, { cwd: __dirname, stdio: ["ignore", "pipe", "ignore"] }).toString().trim();
            } catch (e) {
              return null;
            }
          };
          const commit = git("git rev-parse HEAD");
          const status = git("git status --porcelain");
          const info = {
            version,
            commit: commit || "unknown",
            tag: git("git describe --tags --exact-match HEAD") || null,
            dirty: status === null ? null : status.length > 0,
          };
          compilation.emitAsset("version.json", new webpack.sources.RawSource(JSON.stringify(info, null, 2) + "\n"));
        }
      );
    });
  }
}

// Each page's Content-Security-Policy <meta> tag (src/**/*.html) is the production policy. The dev
// build adds the dev server's live-reload websocket to connect-src; the API proxy (/api/glassnode)
// and hot updates are same-origin, so 'self' already covers them.
function addDevConnectSources(html, port) {
  const updated = html.replace(/(connect-src 'self')/, `$1 wss://localhost:${port}`);
  if (updated === html) {
    throw new Error("Content-Security-Policy with connect-src 'self' not found in an HTML page");
  }
  return updated;
}

class DevContentSecurityPolicyPlugin {
  constructor(port) {
    this.port = port;
  }
  apply(compiler) {
    compiler.hooks.compilation.tap("DevContentSecurityPolicyPlugin", (compilation) => {
      HtmlWebpackPlugin.getHooks(compilation).beforeEmit.tap("DevContentSecurityPolicyPlugin", (data) => {
        data.html = addDevConnectSources(data.html, this.port);
        return data;
      });
    });
  }
}

async function getHttpsOptions() {
  const httpsOptions = await devCerts.getHttpsServerOptions();
  return { ca: httpsOptions.ca, key: httpsOptions.key, cert: httpsOptions.cert };
}

module.exports = async (env, options) => {
  const dev = options.mode === "development";
  const devServerPort = process.env.npm_package_config_dev_server_port || 3000;
  const config = {
    devtool: "source-map",
    entry: {
      polyfill: ["core-js/stable", "regenerator-runtime/runtime"],
      taskpane: ["./src/taskpane/taskpane.ts", "./src/taskpane/taskpane.html"],
      commands: "./src/commands/commands.ts",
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
          exclude: [/node_modules/, /\.test\.ts$/, /__tests__/],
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
      new VersionFilePlugin(),
      new CustomFunctionsMetadataPlugin({
        output: "functions.json",
        input: "./src/functions/functions.ts",
      }),
      new HtmlWebpackPlugin({
        filename: "functions.html",
        template: "./src/functions/functions.html",
        chunks: ["polyfill", "functions"],
      }),
      new HtmlWebpackPlugin({
        filename: "taskpane.html",
        template: "./src/taskpane/taskpane.html",
        chunks: ["polyfill", "taskpane"],
      }),
      new CopyWebpackPlugin({
        patterns: [
          {
            from: "assets/*",
            to: "assets/[name][ext][query]",
          },
          {
            from: "manifest*.xml",
            to: "[name]" + "[ext]",
            transform(content) {
              if (dev) {
                return content;
              } else {
                return content.toString().replace(new RegExp(urlDev + "(?:public/)?", "g"), urlProd);
              }
            },
          },
        ],
      }),
      new HtmlWebpackPlugin({
        filename: "commands.html",
        template: "./src/commands/commands.html",
        chunks: ["polyfill", "commands"],
      }),
      ...(dev ? [new DevContentSecurityPolicyPlugin(devServerPort)] : []),
    ],
    watchOptions: {
      ignored: ['**/dist'],
      aggregateTimeout: 300,
      poll: false
    },
    devServer: {
      static: {
        directory: path.join(__dirname, "dist"),
        publicPath: "/public",
      },
      headers: {
        "Access-Control-Allow-Origin": "*",
      },
      server: {
        type: "https",
        options: env.WEBPACK_BUILD || options.https !== undefined ? options.https : await getHttpsOptions(),
      },
      port: devServerPort,
      proxy: [
        {
          context: ['/api/glassnode'],
          target: 'https://api.glassnode.com',
          changeOrigin: true,
          secure: true,
          pathRewrite: {
            '^/api/glassnode': ''
          },
          // http-proxy-middleware 3+ option names (webpack-dev-server 6 uses version 4). No
          // request logging: the request URL carries the API key
          on: {
            proxyReq: function(proxyReq) {
              console.log('Proxying request to:', proxyReq.path.split('?')[0]);
            },
            // A fixed log line (the error can quote the key-bearing URL), and always answer, so a
            // formula doesn't wait on a request the proxy dropped
            error: function(err, _req, res) {
              console.log('Proxy error:', err.code || 'unknown');
              if (res && typeof res.writeHead === 'function' && !res.headersSent) {
                res.writeHead(502, {'Content-Type': 'text/plain'});
              }
              if (res && typeof res.end === 'function') {
                res.end('Bad gateway');
              }
            },
          },
        }
      ]
    },
  };

  return config;
};

module.exports.addDevConnectSources = addDevConnectSources;
