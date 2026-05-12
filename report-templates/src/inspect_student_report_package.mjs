import fs from "node:fs/promises";
import path from "node:path";
import JSZip from "file:///C:/Users/gram/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/jszip/lib/index.js";

const __dirname = path.dirname(new URL(import.meta.url).pathname).replace(/^\/([A-Za-z]:)/, "$1");
const rootDir = path.resolve(__dirname, "..");
const pptxPath = path.join(rootDir, "output", "CareerMap_KJob_Fit_Report_Student_Facing_KO_v3.pptx");
const reportPath = path.join(rootDir, "scratch", "student-facing-v3-quality-report.json");

const buffer = await fs.readFile(pptxPath);
const zip = await JSZip.loadAsync(buffer);
const names = Object.keys(zip.files);
const slideNames = names
  .filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name))
  .sort((a, b) => Number(a.match(/slide(\d+)/)[1]) - Number(b.match(/slide(\d+)/)[1]));
const mediaNames = names.filter((name) => name.startsWith("ppt/media/"));

const failures = [];
const warnings = [];
const internalPhrases = [
  "수동 진단 리포트 템플릿입니다",
  "등급과 상태 라벨은 수동 진단 기준에 따라 편집하세요",
  "수치는 예시입니다",
  "각 축 라벨과 선은 모두 편집 가능한 도형입니다",
  "강점은 목표 직무와 연결되는 차별점 중심으로 작성합니다",
  "Gap은 단순 부족이 아니라 왜 보완이 필요한지 설명합니다",
  "권장 표현: 확인 필요 / 추가 검토 필요",
  "Radar Chart Placeholder",
  "Lorem ipsum",
  "TODO",
  "TBD",
  "Click to add",
  "Slide Number",
];
const forbiddenUnsafeVisa = [
  "비자 가능",
  "E-7 가능",
  "승인 가능성 높음",
  "취업 확률",
  "비자 발급 확률",
  "합격 가능성",
  "채용 보장",
];

const internalHits = [];
const forbiddenHits = [];
let coverDisclaimerFound = false;

if (slideNames.length !== 7) failures.push(`Expected 7 pages, found ${slideNames.length}`);

for (const [index, slideName] of slideNames.entries()) {
  const xml = await zip.file(slideName).async("string");
  if (/\btype="sldNum"/i.test(xml)) failures.push(`Native slide-number placeholder found in ${slideName}`);
  for (const phrase of internalPhrases) {
    if (xml.includes(phrase)) internalHits.push({ page: index + 1, phrase });
  }
  for (const phrase of forbiddenUnsafeVisa) {
    if (xml.includes(phrase)) forbiddenHits.push({ page: index + 1, phrase });
  }
  if (xml.includes("보장하지 않습니다")) coverDisclaimerFound = true;
}

for (const mediaName of mediaNames) {
  const file = zip.file(mediaName);
  if (!file) continue;
  const data = await file.async("uint8array");
  if (!data.byteLength) failures.push(`Zero-byte media: ${mediaName}`);
}

if (internalHits.length) failures.push(`Internal-facing template text found: ${internalHits.map((h) => `${h.phrase}@${h.page}`).join(", ")}`);
if (forbiddenHits.length) failures.push(`Unsafe visa/employment wording found: ${forbiddenHits.map((h) => `${h.phrase}@${h.page}`).join(", ")}`);
if (!coverDisclaimerFound) warnings.push("Required cover disclaimer phrase was not detected.");

const report = {
  pptxPath,
  slideCount: slideNames.length,
  mediaCount: mediaNames.length,
  internalHits,
  forbiddenHits,
  coverDisclaimerFound,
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
