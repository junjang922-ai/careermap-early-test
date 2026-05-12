import fs from "node:fs/promises";
import path from "node:path";
import JSZip from "file:///C:/Users/gram/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/jszip/lib/index.js";

const __dirname = path.dirname(new URL(import.meta.url).pathname).replace(/^\/([A-Za-z]:)/, "$1");
const rootDir = path.resolve(__dirname, "..");
const pptxPath = path.join(rootDir, "output", "CareerMap_KJob_Fit_Report_Template_KO_v2.pptx");
const reportPath = path.join(rootDir, "scratch", "jszip-quality-report.json");

const buffer = await fs.readFile(pptxPath);
const zip = await JSZip.loadAsync(buffer);
const names = Object.keys(zip.files);
const slideNames = names
  .filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name))
  .sort((a, b) => Number(a.match(/slide(\d+)/)[1]) - Number(b.match(/slide(\d+)/)[1]));
const mediaNames = names.filter((name) => name.startsWith("ppt/media/"));
const failures = [];
const warnings = [];
const placeholderHits = [];
const forbiddenVisaWords = ["비자 가능", "E-7 가능", "승인 가능성 높음", "취업 확률", "비자 발급 확률", "보장"];
const forbiddenHits = [];

if (slideNames.length !== 7) failures.push(`Expected 7 slides, found ${slideNames.length}`);

for (const [index, slideName] of slideNames.entries()) {
  const xml = await zip.file(slideName).async("string");
  if (/Click to add|Lorem ipsum|TODO|TBD|Slide Number/i.test(xml)) {
    placeholderHits.push({ slide: index + 1, slideName });
  }
  if (/\btype="sldNum"/i.test(xml)) {
    failures.push(`Slide number placeholder found in ${slideName}`);
  }
  for (const word of forbiddenVisaWords) {
    if (xml.includes(word)) forbiddenHits.push({ slide: index + 1, word });
  }
}

for (const mediaName of mediaNames) {
  const file = zip.file(mediaName);
  if (!file) continue;
  const data = await file.async("uint8array");
  if (!data.byteLength) failures.push(`Zero-byte media: ${mediaName}`);
}

if (placeholderHits.length) failures.push(`Default placeholder/debug text found on ${placeholderHits.length} slides`);
if (forbiddenHits.length) warnings.push(`Forbidden visa wording appears in safety-rule context: ${forbiddenHits.map((h) => `${h.word}@${h.slide}`).join(", ")}`);

const report = {
  pptxPath,
  slideCount: slideNames.length,
  mediaCount: mediaNames.length,
  placeholderHits,
  forbiddenHits,
  failures,
  warnings,
};

await fs.mkdir(path.dirname(reportPath), { recursive: true });
await fs.writeFile(reportPath, `${JSON.stringify(report, null, 2)}\n`, "utf8");
console.log(reportPath);
if (failures.length) {
  console.error(failures.join("\n"));
  process.exit(1);
}
