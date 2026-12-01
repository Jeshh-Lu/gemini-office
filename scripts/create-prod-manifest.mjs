import { readFileSync, writeFileSync } from "fs";
import { join } from "path";

const rawUrl = process.argv[2];
if (!rawUrl || !rawUrl.startsWith("https://")) {
  console.error(
    "Uso: node scripts/create-prod-manifest.mjs https://tu-usuario.github.io/gemini-office"
  );
  process.exit(1);
}

const cleanUrl = rawUrl.replace(/\/+$/, "");
const origin = new URL(cleanUrl).origin;

let prodManifest = readFileSync(join(process.cwd(), "manifest.xml"), "utf8").replaceAll(
  "https://localhost:3000",
  cleanUrl
);

if (!prodManifest.includes(`<AppDomain>${origin}</AppDomain>`)) {
  prodManifest = prodManifest.replace(
    "<AppDomains>",
    `<AppDomains>\n    <AppDomain>${origin}</AppDomain>`
  );
}

const outPath = join(process.cwd(), "manifest.prod.xml");
writeFileSync(outPath, prodManifest, "utf8");
console.log(`✓ Generado ${outPath} apuntando a ${cleanUrl}`);
