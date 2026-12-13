// Erzeugt dist/ für das Hosting (z. B. GitHub Pages): Seitenleiste, Icons, Installationsseite
// und ein Manifest, das auf die öffentliche Adresse statt auf https://localhost:3000 zeigt.
//
//   ADDIN_URL=https://name.github.io/autoformat/ npm run build
//   npm run build -- https://name.github.io/autoformat/
const fs = require("fs");
const path = require("path");

const LOCAL = "https://localhost:3000";
const root = path.join(__dirname, "..");
const dist = path.join(root, "dist");

const arg = process.argv[2] || process.env.ADDIN_URL;
if (!arg) {
  console.error("Adresse fehlt: npm run build -- https://<name>.github.io/<repo>/");
  process.exit(1);
}
const url = new URL(arg);
if (url.protocol !== "https:") {
  console.error("Word verlangt HTTPS – die Adresse muss mit https:// beginnen.");
  process.exit(1);
}
const base = url.href.endsWith("/") ? url.href : url.href + "/";

fs.rmSync(dist, { recursive: true, force: true });
fs.cpSync(path.join(root, "src"), dist, { recursive: true });
fs.cpSync(path.join(root, "assets"), path.join(dist, "assets"), { recursive: true });
fs.copyFileSync(path.join(root, "pages", "index.html"), path.join(dist, "index.html"));
fs.writeFileSync(path.join(dist, ".nojekyll"), "");

// AppDomain enthält nur den Ursprung, alle anderen Adressen den vollen Pfad.
const manifest = fs
  .readFileSync(path.join(root, "manifest.xml"), "utf8")
  .replace(`<AppDomain>${LOCAL}</AppDomain>`, `<AppDomain>${url.origin}</AppDomain>`)
  .replaceAll(`${LOCAL}/`, base);
if (manifest.includes("localhost")) {
  console.error("Manifest enthält noch localhost-Adressen – bitte manifest.xml prüfen.");
  process.exit(1);
}
fs.writeFileSync(path.join(dist, "manifest.xml"), manifest);

console.log(`dist/ erstellt für ${base}`);
