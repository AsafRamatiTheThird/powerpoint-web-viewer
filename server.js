/**
 * server.js — Local HTTPS development server
 *
 * Serves the add-in files over HTTPS on localhost:3000.
 * Office add-ins MUST be served over HTTPS, even locally.
 *
 * Uses the `office-addin-dev-certs` package to generate a trusted
 * self-signed certificate for localhost (installs into the system
 * certificate store so the browser trusts it).
 *
 * Run:
 *   node server.js
 */

"use strict";

const https   = require("https");
const fs      = require("fs");
const path    = require("path");

const PORT    = 3000;
const CERT_DIR = path.join(require("os").homedir(), ".office-addin-dev-certs");

// ── MIME types ────────────────────────────────────────────────
const MIME = {
  ".html": "text/html; charset=utf-8",
  ".js":   "application/javascript; charset=utf-8",
  ".css":  "text/css; charset=utf-8",
  ".png":  "image/png",
  ".ico":  "image/x-icon",
  ".json": "application/json; charset=utf-8",
  ".xml":  "application/xml; charset=utf-8",
};

// ── TLS certificate paths (created by `npm run install-certs`) ─
const keyPath  = path.join(CERT_DIR, "localhost.key");
const certPath = path.join(CERT_DIR, "localhost.crt");
const caPath   = path.join(CERT_DIR, "ca.crt");

if (!fs.existsSync(keyPath) || !fs.existsSync(certPath)) {
  console.error(
    "\n  TLS certificate not found.\n" +
    "  Run:  npm run install-certs\n" +
    "  Then re-run:  node server.js\n"
  );
  process.exit(1);
}

const tlsOptions = {
  key:  fs.readFileSync(keyPath),
  cert: fs.readFileSync(certPath),
  ca:   fs.existsSync(caPath) ? fs.readFileSync(caPath) : undefined,
};

// ── Request handler ───────────────────────────────────────────
function handler(req, res) {
  // Only allow GET / HEAD
  if (req.method !== "GET" && req.method !== "HEAD") {
    res.writeHead(405, { Allow: "GET, HEAD" });
    res.end();
    return;
  }

  // Strip query string and normalise
  var urlPath = req.url.split("?")[0].split("#")[0];
  if (urlPath === "/") urlPath = "/index.html";

  // Prevent path traversal: resolve against the project root
  var projectRoot = __dirname;
  var fullPath    = path.resolve(projectRoot, "." + urlPath);

  // Ensure the resolved path is still within the project directory
  if (!fullPath.startsWith(projectRoot + path.sep) && fullPath !== projectRoot) {
    res.writeHead(403);
    res.end("403 Forbidden");
    return;
  }

  var ext      = path.extname(fullPath).toLowerCase();
  var mimeType = MIME[ext] || "application/octet-stream";

  // ── Security headers ────────────────────────────────────────
  // Fix: Cache-Control strengthened to no-store (was no-cache)
  res.setHeader("Cache-Control", "no-store");
  res.setHeader("X-Content-Type-Options", "nosniff");
  res.setHeader("Referrer-Policy", "strict-origin-when-cross-origin");

  // Fix: HSTS added
  res.setHeader("Strict-Transport-Security", "max-age=31536000");

  // Fix: CSP added.
  // frame-ancestors restricts which hosts may embed this add-in.
  // frame-src * is required so the add-in itself can load user-specified URLs
  // in its own <iframe>.
  res.setHeader(
    "Content-Security-Policy",
    "default-src 'self'; " +
    "script-src 'self' https://appsforoffice.microsoft.com; " +
    "style-src 'self'; " +
    "object-src 'none'; " +
    "base-uri 'self'; " +
    "frame-src *; " +
    "img-src 'self' data:; " +
    "frame-ancestors https://*.office.com https://*.office365.com " +
    "https://*.officeapps.live.com https://*.microsoft.com;"
  );

  // Fix: TOCTOU — replace existsSync/statSync with a single fs.open() +
  // fs.fstat() call using the same file descriptor. This collapses the
  // check-then-act gap into one atomic operation.
  fs.open(fullPath, "r", function (openErr, fd) {
    if (openErr) {
      if (openErr.code === "ENOENT") {
        res.writeHead(404);
        res.end("404 Not Found: " + urlPath);
      } else if (openErr.code === "EACCES") {
        res.writeHead(403);
        res.end("403 Forbidden");
      } else {
        res.writeHead(500);
        res.end("500 Internal Server Error");
      }
      return;
    }

    fs.fstat(fd, function (statErr, stat) {
      if (statErr || !stat.isFile()) {
        fs.close(fd, function () {});
        res.writeHead(404);
        res.end("404 Not Found: " + urlPath);
        return;
      }

      res.writeHead(200, { "Content-Type": mimeType });

      if (req.method === "HEAD") {
        fs.close(fd, function () {});
        res.end();
        return;
      }

      // Fix: stream error handler added to catch post-open failures
      // (disk errors, race conditions, permission changes mid-stream).
      var stream = fs.createReadStream(null, { fd: fd });
      stream.on("error", function (streamErr) {
        console.error("Stream error for", urlPath, ":", streamErr.message);
        if (!res.headersSent) {
          res.writeHead(500);
        }
        res.end();
      });
      stream.pipe(res);
    });
  });
}

// ── Start server ──────────────────────────────────────────────
const server = https.createServer(tlsOptions, handler);

server.listen(PORT, "127.0.0.1", function () {
  console.log("\n  Web Viewer Add-in server running at:");
  console.log("  https://localhost:" + PORT + "/index.html\n");
  console.log("  Sideload manifest.xml in PowerPoint to use the add-in.");
  console.log("  Press Ctrl+C to stop.\n");
});

server.on("error", function (err) {
  if (err.code === "EADDRINUSE") {
    console.error("  Port " + PORT + " is already in use. Stop the other process and retry.");
  } else {
    console.error("  Server error:", err.message);
  }
  process.exit(1);
});
