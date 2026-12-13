// Minimaler HTTPS-Server für die Entwicklung. Liefert src/ und assets/ aus.
// Nutzt die Zertifikate aus `npm run certs` (~/.office-addin-dev-certs).
const https = require("https");
const fs = require("fs");
const path = require("path");
const os = require("os");

const PORT = 3000;
const certDir = path.join(os.homedir(), ".office-addin-dev-certs");
const roots = { "/assets/": path.join(__dirname, "assets"), "/": path.join(__dirname, "src") };
const types = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".png": "image/png",
  ".svg": "image/svg+xml",
};

let options;
try {
  options = {
    key: fs.readFileSync(path.join(certDir, "localhost.key")),
    cert: fs.readFileSync(path.join(certDir, "localhost.crt")),
  };
} catch {
  console.error("Keine Entwicklungszertifikate gefunden. Bitte zuerst `npm run certs` ausführen.");
  process.exit(1);
}

https
  .createServer(options, (req, res) => {
    let urlPath = decodeURIComponent(new URL(req.url, "https://localhost").pathname);
    if (urlPath === "/") urlPath = "/taskpane.html";
    const prefix = urlPath.startsWith("/assets/") ? "/assets/" : "/";
    const root = roots[prefix];
    const file = path.normalize(path.join(root, urlPath.slice(prefix.length)));
    if (!file.startsWith(root)) {
      res.writeHead(403).end();
      return;
    }
    fs.readFile(file, (err, data) => {
      if (err) {
        res.writeHead(404).end("Nicht gefunden");
        return;
      }
      res.writeHead(200, {
        "Content-Type": types[path.extname(file)] || "application/octet-stream",
        "Cache-Control": "no-store",
      });
      res.end(data);
    });
  })
  .listen(PORT, () => console.log(`Add-In läuft auf https://localhost:${PORT}/taskpane.html`));
