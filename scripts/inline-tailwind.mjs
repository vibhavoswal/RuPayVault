import { execSync } from "child_process";
import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(__dirname, "..");
const indexPath = path.join(root, "index.html");
const scanPath = "/tmp/rupayvault_scan.html";
const outCssPath = "/tmp/rupayvault_tailwind.min.css";
const precompiledRe = /<style id="tailwind-precompiled">[\s\S]*?<\/style>/;

const html = fs.readFileSync(indexPath, "utf8");
if (!precompiledRe.test(html)) {
  throw new Error('Could not find <style id="tailwind-precompiled"> tag in index.html');
}

// Strip any previously inlined CSS before scanning so unused utilities prune cleanly
const strippedHtml = html.replace(precompiledRe, "<style id=\"tailwind-precompiled\"></style>");
fs.writeFileSync(scanPath, strippedHtml, "utf8");

execSync(
  `npx tailwindcss -i "${path.join(root, "tailwind.input.css")}" -o "${outCssPath}" --minify`,
  { cwd: root, stdio: "inherit" }
);

let css = fs.readFileSync(outCssPath, "utf8").trim();
if (css.includes("</style")) {
  css = css.replace(/<\/style/gi, "\\3c /style");
}

const updated = html.replace(precompiledRe, `<style id="tailwind-precompiled">${css}</style>`);
fs.writeFileSync(indexPath, updated, "utf8");
console.log(`Inlined precompiled Tailwind CSS (${css.length} bytes) into index.html.`);
