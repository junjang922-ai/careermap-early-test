import fs from "node:fs/promises";
import path from "node:path";
import { Canvas } from "file:///C:/Users/gram/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/@oai/artifact-tool/node_modules/skia-canvas/lib/index.js";

const artifact = await import("file:///C:/Users/gram/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/@oai/artifact-tool/dist/artifact_tool.mjs");

const __dirname = path.dirname(new URL(import.meta.url).pathname).replace(/^\/([A-Za-z]:)/, "$1");
const rootDir = path.resolve(__dirname, "..");
const pptxPath = path.join(rootDir, "output", "CareerMap_KJob_Fit_Report_Template_KO_v2.pptx");
const previewDir = path.join(rootDir, "scratch", "previews");

await fs.mkdir(previewDir, { recursive: true });

const presentation = await artifact.PresentationFile.importPptx(await artifact.FileBlob.load(pptxPath));
const slidePaths = [];

for (const [index, slide] of presentation.slides.items.entries()) {
  const scale = 1;
  const width = Math.round(slide.frame.width * scale);
  const height = Math.round(slide.frame.height * scale);
  const canvas = new Canvas(width, height);
  const ctx = canvas.getContext("2d");
  ctx.scale(scale, scale);
  await artifact.drawSlideToCtx(slide, presentation, ctx, undefined, undefined, undefined, undefined, undefined, undefined, undefined, { clearBeforeDraw: true });
  const buffer = await canvas.toBuffer("png");
  const outPath = path.join(previewDir, `slide-${String(index + 1).padStart(2, "0")}.png`);
  await fs.writeFile(outPath, buffer);
  slidePaths.push(outPath);
}

const thumbW = 238;
const thumbH = 337;
const gap = 18;
const cols = 4;
const rows = Math.ceil(slidePaths.length / cols);
const montage = new Canvas(cols * thumbW + (cols + 1) * gap, rows * thumbH + (rows + 1) * gap);
const montageCtx = montage.getContext("2d");
montageCtx.fillStyle = "#EEF2F7";
montageCtx.fillRect(0, 0, montage.width, montage.height);

for (const [index, slide] of presentation.slides.items.entries()) {
  const col = index % cols;
  const row = Math.floor(index / cols);
  const srcCanvas = new Canvas(Math.round(slide.frame.width), Math.round(slide.frame.height));
  const srcCtx = srcCanvas.getContext("2d");
  await artifact.drawSlideToCtx(slide, presentation, srcCtx, undefined, undefined, undefined, undefined, undefined, undefined, undefined, { clearBeforeDraw: true });
  const x = gap + col * (thumbW + gap);
  const y = gap + row * (thumbH + gap);
  montageCtx.fillStyle = "#FFFFFF";
  montageCtx.fillRect(x, y, thumbW, thumbH);
  montageCtx.drawImage(srcCanvas, x, y, thumbW, thumbH);
  montageCtx.fillStyle = "#143968";
  montageCtx.font = "bold 14px Arial";
  montageCtx.fillText(String(index + 1).padStart(2, "0"), x + 8, y + 20);
}

const montagePath = path.join(previewDir, "montage.png");
await fs.writeFile(montagePath, await montage.toBuffer("png"));

console.log(JSON.stringify({ slideCount: slidePaths.length, slidePaths, montagePath }, null, 2));
process.exit(0);
