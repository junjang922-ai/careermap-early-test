import pptxgen from "file:///C:/Users/gram/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/pptxgenjs/dist/pptxgen.es.js";
import fs from "node:fs";
import path from "node:path";

const __dirname = path.dirname(new URL(import.meta.url).pathname).replace(/^\/([A-Za-z]:)/, "$1");
const rootDir = path.resolve(__dirname, "..");
const outputDir = path.join(rootDir, "output");
const outputPath = path.join(outputDir, "CareerMap_KJob_Fit_Report_Template_KO_v2.pptx");

fs.mkdirSync(outputDir, { recursive: true });

const pptx = new pptxgen();
pptx.author = "CareerMap";
pptx.company = "CareerMap";
pptx.subject = "CareerMap K-Job Fit 진단 리포트 템플릿";
pptx.title = "CareerMap K-Job Fit 진단 리포트";
pptx.lang = "ko-KR";
pptx.defineLayout({ name: "A4_PORTRAIT", width: 8.27, height: 11.69 });
pptx.layout = "A4_PORTRAIT";
pptx.theme = {
  headFontFace: "Malgun Gothic",
  bodyFontFace: "Malgun Gothic",
  lang: "ko-KR",
};
pptx.margin = 0;

const C = {
  blue: "143968",
  darkBlue: "0B2547",
  blue2: "1D5C88",
  slate: "0F172A",
  text: "1F2937",
  muted: "64748B",
  line: "D9E2EC",
  lightLine: "E8EEF5",
  bg: "F4F7FB",
  card: "FFFFFF",
  softBlue: "EAF2FB",
  softGreen: "E9F7EF",
  softAmber: "FFF4DE",
  softRed: "FDECEC",
  green: "2F8F66",
  amber: "B7791F",
  red: "B42318",
  white: "FFFFFF",
};

const W = 8.27;
const H = 11.69;
const M = 0.45;
const FONT = "Malgun Gothic";

function addText(slide, value, x, y, w, h, opts = {}) {
  const textOptions = {
    x, y, w, h,
    fontFace: FONT,
    fontSize: opts.size ?? 9,
    bold: opts.bold ?? false,
    color: opts.color ?? C.text,
    align: opts.align ?? "left",
    valign: opts.valign ?? "mid",
    margin: opts.margin ?? 0.04,
    paraSpaceAfterPt: opts.paraSpaceAfterPt ?? 0,
    breakLine: opts.breakLine ?? false,
    rotate: opts.rotate,
    underline: opts.underline,
    italic: opts.italic,
  };
  if (opts.fit) textOptions.fit = opts.fit;
  slide.addText(value, textOptions);
}

function addShape(slide, type, x, y, w, h, opts = {}) {
  slide.addShape(type, {
    x, y, w, h,
    fill: opts.fill === "none" ? { color: C.white, transparency: 100 } : { color: opts.fill ?? C.white, transparency: opts.fillTransparency ?? 0 },
    line: opts.line === "none" ? { color: opts.fill ?? C.white, transparency: 100 } : { color: opts.line ?? C.line, width: opts.lineWidth ?? 0.8, transparency: opts.lineTransparency ?? 0 },
    radius: opts.radius,
    rotate: opts.rotate,
    angleRange: opts.angleRange,
    arcThicknessRatio: opts.arcThicknessRatio,
    shadow: opts.shadow,
  });
}

function rect(slide, x, y, w, h, fill = C.white, line = C.line, opts = {}) {
  addShape(slide, opts.round ? pptx.ShapeType.roundRect : pptx.ShapeType.rect, x, y, w, h, {
    fill,
    line,
    lineWidth: opts.lineWidth ?? 0.6,
    fillTransparency: opts.fillTransparency ?? 0,
    lineTransparency: opts.lineTransparency ?? 0,
    shadow: opts.shadow,
  });
}

function line(slide, x, y, w, h, color = C.line, width = 0.8) {
  slide.addShape(pptx.ShapeType.line, { x, y, w, h, line: { color, width } });
}

function sectionHeader(slide, no, title, subtitle) {
  addText(slide, no, M, 0.34, 0.55, 0.32, { size: 11, bold: true, color: C.blue, align: "left" });
  addText(slide, title, 1.02, 0.28, 4.6, 0.46, { size: 17, bold: true, color: C.slate });
  addText(slide, subtitle, 1.02, 0.77, 5.9, 0.28, { size: 7.5, color: C.muted });
  line(slide, M, 1.12, W - M * 2, 0, C.line, 0.8);
}

function footer(slide, page) {
  line(slide, M, H - 0.55, W - M * 2, 0, C.lightLine, 0.6);
  addText(slide, "© 2026 CareerMap | Personalized K-Job Fit Report", M, H - 0.42, 4.2, 0.18, { size: 6.5, color: C.muted });
  addText(slide, `${String(page).padStart(2, "0")}`, W - M - 0.35, H - 0.42, 0.35, 0.18, { size: 6.5, color: C.muted, align: "right" });
}

function pill(slide, text, x, y, w, fill, color = C.blue) {
  rect(slide, x, y, w, 0.27, fill, fill, { round: true });
  addText(slide, text, x + 0.07, y + 0.04, w - 0.14, 0.14, { size: 6.5, bold: true, color, align: "center" });
}

function card(slide, x, y, w, h, title, body, opts = {}) {
  rect(slide, x, y, w, h, opts.fill ?? C.white, opts.line ?? C.line, { round: true, shadow: opts.shadow });
  if (opts.index) {
    rect(slide, x + 0.18, y + 0.17, 0.38, 0.28, opts.indexFill ?? C.softBlue, opts.indexFill ?? C.softBlue, { round: true });
    addText(slide, opts.index, x + 0.18, y + 0.22, 0.38, 0.08, { size: 6.2, bold: true, color: opts.indexColor ?? C.blue, align: "center" });
  }
  addText(slide, title, x + 0.22, y + (opts.index ? 0.55 : 0.2), w - 0.44, 0.28, { size: opts.titleSize ?? 9, bold: true, color: opts.titleColor ?? C.slate });
  addText(slide, body, x + 0.22, y + (opts.index ? 0.86 : 0.53), w - 0.44, h - (opts.index ? 1.02 : 0.7), { size: opts.bodySize ?? 7.3, color: opts.bodyColor ?? C.muted, valign: "top" });
}

function labelValue(slide, label, value, x, y, w, opts = {}) {
  addText(slide, label, x, y, w * 0.42, 0.18, { size: opts.labelSize ?? 6.3, color: C.muted, bold: true });
  addText(slide, value, x + w * 0.43, y, w * 0.57, 0.18, { size: opts.valueSize ?? 7.1, color: C.slate, bold: opts.boldValue ?? false });
}

function addBar(slide, label, status, value, x, y, w) {
  const labelW = 1.55;
  addText(slide, label, x, y, labelW, 0.22, { size: 6.6, color: C.slate, bold: true });
  rect(slide, x + labelW + 0.05, y + 0.07, w - labelW - 0.9, 0.08, "E7ECF2", "E7ECF2", { round: true });
  const barColor = status === "높음" ? C.green : status === "보통" ? C.blue : status === "준비 필요" ? C.amber : C.red;
  rect(slide, x + labelW + 0.05, y + 0.07, (w - labelW - 0.9) * value, 0.08, barColor, barColor, { round: true });
  pill(slide, status, x + w - 0.72, y - 0.01, 0.72, status === "높음" ? C.softGreen : status === "보통" ? C.softBlue : status === "준비 필요" ? C.softAmber : C.softRed, barColor);
}

function addGauge(slide, x, y) {
  addShape(slide, pptx.ShapeType.blockArc, x, y, 2.15, 2.15, {
    fill: "E5EAF1",
    line: "none",
    angleRange: [180, 0],
    arcThicknessRatio: 0.17,
  });
  addShape(slide, pptx.ShapeType.blockArc, x, y, 2.15, 2.15, {
    fill: C.blue,
    line: "none",
    angleRange: [180, 322],
    arcThicknessRatio: 0.17,
  });
  addText(slide, "[B+]", x + 0.53, y + 0.83, 1.1, 0.45, { size: 28, bold: true, color: C.blue, align: "center" });
  addText(slide, "K-Job Fit", x + 0.63, y + 1.3, 0.9, 0.16, { size: 7.5, bold: true, color: C.muted, align: "center" });
  addText(slide, "준비 필요", x - 0.03, y + 1.46, 0.7, 0.14, { size: 5.8, color: C.muted, align: "left" });
  addText(slide, "높음", x + 1.58, y + 1.46, 0.45, 0.14, { size: 5.8, color: C.muted, align: "right" });
}

function addRadar(slide, cx, cy, r) {
  const labels = ["직무 목표", "전공 연계", "한국어", "글로벌", "이력서", "실무경험", "정보이해", "유연성", "비자준비"];
  const vals = [0.82, 0.72, 0.55, 0.84, 0.62, 0.58, 0.48, 0.66, 0.52];
  const points = labels.map((_, i) => {
    const a = -Math.PI / 2 + i * (Math.PI * 2 / labels.length);
    return { x: cx + Math.cos(a) * r, y: cy + Math.sin(a) * r, a };
  });
  [1, 0.72, 0.44].forEach((scale) => {
    const ring = points.map((p) => ({ x: cx + Math.cos(p.a) * r * scale, y: cy + Math.sin(p.a) * r * scale }));
    ring.forEach((p, i) => {
      const n = ring[(i + 1) % ring.length];
      line(slide, p.x, p.y, n.x - p.x, n.y - p.y, scale === 1 ? C.line : C.lightLine, 0.5);
    });
  });
  points.forEach((p) => line(slide, cx, cy, p.x - cx, p.y - cy, C.lightLine, 0.45));
  const data = labels.map((_, i) => {
    const p = points[i];
    return { x: cx + Math.cos(p.a) * r * vals[i], y: cy + Math.sin(p.a) * r * vals[i] };
  });
  data.forEach((p, i) => {
    const n = data[(i + 1) % data.length];
    line(slide, p.x, p.y, n.x - p.x, n.y - p.y, C.blue, 1.2);
    rect(slide, p.x - 0.03, p.y - 0.03, 0.06, 0.06, C.blue, C.blue, { round: true });
  });
  labels.forEach((label, i) => {
    const p = points[i];
    const lx = p.x + (p.x < cx ? -0.48 : p.x > cx ? 0.05 : -0.25);
    const ly = p.y + (p.y < cy ? -0.18 : 0.04);
    addText(slide, label, lx, ly, 0.55, 0.16, { size: 5.5, color: C.muted, align: p.x < cx ? "right" : "left" });
  });
}

function addMatrix(slide, x, y, w, h) {
  const cols = ["글로벌 마케팅", "해외영업", "사업개발"];
  const rows = ["IT/SaaS", "교육/콘텐츠", "소비재/브랜드"];
  const cellW = (w - 1.25) / 3;
  const cellH = (h - 0.35) / 3;
  rect(slide, x, y, w, h, C.white, C.line, { round: true });
  addText(slide, "Role × Industry Fit Matrix", x + 0.18, y + 0.13, w - 0.36, 0.16, { size: 6.5, color: C.muted, bold: true });
  cols.forEach((c, i) => addText(slide, c, x + 1.15 + i * cellW, y + 0.43, cellW, 0.16, { size: 5.7, color: C.slate, bold: true, align: "center" }));
  rows.forEach((r, i) => addText(slide, r, x + 0.16, y + 0.75 + i * cellH, 0.9, 0.16, { size: 5.8, color: C.slate, bold: true }));
  const vals = [
    ["높음", "높음", "보통"],
    ["보통", "높음", "보통"],
    ["보통", "낮음", "높음"],
  ];
  vals.forEach((rowVals, r) => {
    rowVals.forEach((v, c) => {
      const fill = v === "높음" ? C.softGreen : v === "보통" ? C.softBlue : "F1F5F9";
      const color = v === "높음" ? C.green : v === "보통" ? C.blue : C.muted;
      rect(slide, x + 1.15 + c * cellW + 0.04, y + 0.72 + r * cellH, cellW - 0.08, cellH - 0.08, fill, fill, { round: true });
      addText(slide, v, x + 1.15 + c * cellW + 0.04, y + 0.79 + r * cellH, cellW - 0.08, 0.16, { size: 6.4, bold: true, color, align: "center" });
    });
  });
}

function addCover() {
  const slide = pptx.addSlide();
  slide.background = { color: C.bg };
  rect(slide, 0, 0, 1.05, H, C.blue, C.blue);
  rect(slide, 1.05, 0, 7.22, H, C.bg, C.bg);
  addText(slide, "CM", 0.25, 0.45, 0.55, 0.3, { size: 14, bold: true, color: C.white, align: "center" });
  addText(slide, "Personalized K-Job Fit Report", 1.45, 0.72, 3.4, 0.24, { size: 9, bold: true, color: C.blue });
  addText(slide, "CareerMap K-Job Fit\n진단 리포트", 1.45, 1.28, 5.65, 1.08, { size: 30, bold: true, color: C.slate, valign: "top" });
  addText(slide, "외국인 유학생의 한국 취업 준비도, 직무 적합도, 시장 경쟁력, 비자 및 채용 준비 체크포인트를 종합적으로 정리한 수동 진단 리포트 템플릿입니다.", 1.47, 2.62, 5.65, 0.52, { size: 9.2, color: C.muted, valign: "top" });
  rect(slide, 1.45, 3.55, 5.9, 1.18, C.white, C.line, { round: true });
  labelValue(slide, "학생 이름", "[학생 이름]", 1.72, 3.82, 2.25, { boldValue: true });
  labelValue(slide, "작성일", "[YYYY.MM.DD]", 4.45, 3.82, 2.2, { boldValue: true });
  labelValue(slide, "희망 직무", "[희망 직무]", 1.72, 4.22, 2.25, { boldValue: true });
  labelValue(slide, "진단 등급", "[B+]", 4.45, 4.22, 2.2, { boldValue: true });

  addText(slide, "진단 등급 및 상태 라벨", 1.45, 5.35, 2.2, 0.24, { size: 10, bold: true, color: C.slate });
  const labels = [
    ["높음", C.softGreen, C.green],
    ["보통", C.softBlue, C.blue],
    ["준비 필요", C.softAmber, C.amber],
    ["추가 검토 필요", C.softRed, C.red],
  ];
  labels.forEach((l, i) => pill(slide, l[0], 1.45 + i * 1.35, 5.78, 1.08, l[1], l[2]));
  rect(slide, 1.45, 6.55, 5.9, 2.0, C.white, C.line, { round: true });
  addText(slide, "진단 차원", 1.72, 6.82, 1.6, 0.22, { size: 9.5, bold: true, color: C.slate });
  const dims = ["Career Readiness", "Job Fit Clarity", "Resume Readiness", "Language Readiness", "Market Competitiveness", "Visa & Hiring Readiness"];
  dims.forEach((d, i) => {
    const x = 1.72 + (i % 2) * 2.85;
    const y = 7.25 + Math.floor(i / 2) * 0.36;
    rect(slide, x, y, 0.16, 0.16, i % 2 ? C.blue2 : C.blue, i % 2 ? C.blue2 : C.blue, { round: true });
    addText(slide, d, x + 0.24, y - 0.01, 2.25, 0.18, { size: 7.2, color: C.text, bold: true });
  });
  addText(slide, "본 템플릿은 승인 또는 채용 결과를 판정하지 않습니다. 등급과 상태 라벨은 수동 진단 기준에 따라 편집하세요.", 1.45, 9.33, 5.75, 0.28, { size: 7.2, color: C.muted });
  footer(slide, 1);
}

function addSection1() {
  const slide = pptx.addSlide();
  sectionHeader(slide, "01", "K-Job Fit 종합 요약", "후보자의 현재 상태를 한눈에 보는 종합 진단 페이지");
  rect(slide, M, 1.4, 3.35, 4.65, C.white, C.line, { round: true });
  addText(slide, "Candidate Profile Summary", M + 0.22, 1.62, 2.7, 0.2, { size: 8.5, bold: true, color: C.blue });
  const profile = [
    ["이름", "[학생 이름]"], ["국적", "[국적]"], ["학교 / 소속", "[학교 / 소속]"], ["전공", "[전공]"],
    ["졸업 예정 시기", "[졸업 예정 시기]"], ["현재 비자", "[현재 비자]"], ["희망 직무", "[희망 직무]"], ["희망 산업", "[희망 산업]"],
    ["한국어 수준", "[한국어 수준]"], ["영어 수준", "[영어 수준]"],
  ];
  profile.forEach((p, i) => labelValue(slide, p[0], p[1], M + 0.22, 2.05 + i * 0.34, 2.85));

  rect(slide, 4.05, 1.4, 3.7, 2.55, C.white, C.line, { round: true });
  addText(slide, "Overall K-Job Fit Grade", 4.28, 1.62, 1.7, 0.2, { size: 8.5, bold: true, color: C.blue });
  addGauge(slide, 4.35, 1.87);
  addText(slide, "[보통 이상]", 6.25, 2.08, 1.05, 0.22, { size: 9, bold: true, color: C.green, align: "center" });
  addText(slide, "예측값이 아닌 준비 상태 등급입니다.", 6.0, 2.48, 1.5, 0.42, { size: 6.4, color: C.muted, align: "center" });

  const diagCards = [
    ["취업 준비도", "[보통 이상]", C.softGreen, C.green],
    ["직무 적합도", "[보통]", C.softBlue, C.blue],
    ["이력서 준비도", "[준비 필요]", C.softAmber, C.amber],
    ["비자 및 채용 준비도", "[추가 검토 필요]", C.softRed, C.red],
  ];
  diagCards.forEach((d, i) => {
    const x = 4.05 + (i % 2) * 1.9;
    const y = 4.24 + Math.floor(i / 2) * 1.0;
    rect(slide, x, y, 1.75, 0.78, d[2], d[2], { round: true });
    addText(slide, d[0], x + 0.14, y + 0.14, 1.45, 0.14, { size: 6.5, bold: true, color: C.slate });
    addText(slide, d[1], x + 0.14, y + 0.42, 1.45, 0.16, { size: 8, bold: true, color: d[3] });
  });

  rect(slide, M, 6.38, 7.3, 1.55, C.bg, C.line, { round: true });
  addText(slide, "종합 진단 코멘트", M + 0.22, 6.62, 1.7, 0.2, { size: 9, bold: true, color: C.slate });
  addText(slide, "[진단 코멘트] 예: 현재 전공과 희망 직무의 연결성은 비교적 명확하나, 한국 기업 지원을 위한 이력서 구조와 비즈니스 한국어 준비도는 추가 보완이 필요합니다.", M + 0.22, 6.95, 6.82, 0.48, { size: 7.6, color: C.text, valign: "top" });

  rect(slide, M, 8.18, 3.52, 1.15, C.white, C.line, { round: true });
  addText(slide, "Main Concern", M + 0.2, 8.39, 1.3, 0.16, { size: 7, bold: true, color: C.muted });
  addText(slide, "[가장 큰 고민]", M + 0.2, 8.72, 2.9, 0.22, { size: 12, bold: true, color: C.blue });
  rect(slide, 4.25, 8.18, 3.5, 1.15, C.white, C.line, { round: true });
  addText(slide, "Best-fit Direction", 4.45, 8.39, 1.6, 0.16, { size: 7, bold: true, color: C.muted });
  addText(slide, "[추천 방향]", 4.45, 8.72, 2.85, 0.22, { size: 12, bold: true, color: C.blue });
  footer(slide, 2);
}

function addSection2() {
  const slide = pptx.addSlide();
  sectionHeader(slide, "02", "세부 역량 진단", "9개 세부 차원으로 K-Job Fit을 더 깊게 분해한 진단 페이지");
  rect(slide, M, 1.38, 3.25, 3.45, C.white, C.line, { round: true });
  addText(slide, "Radar Chart Placeholder", M + 0.22, 1.58, 2.0, 0.2, { size: 8.5, bold: true, color: C.blue });
  addRadar(slide, M + 1.63, 3.12, 1.05);
  addText(slide, "수치는 예시입니다. 각 축 라벨과 선은 모두 편집 가능한 도형입니다.", M + 0.3, 4.44, 2.65, 0.18, { size: 6.1, color: C.muted, align: "center" });

  rect(slide, 4.08, 1.38, 3.67, 4.45, C.white, C.line, { round: true });
  addText(slide, "Score Indicators", 4.3, 1.58, 1.9, 0.2, { size: 8.5, bold: true, color: C.blue });
  const bars = [
    ["직무 목표 명확성", "높음", 0.82],
    ["전공-직무 연계성", "보통", 0.68],
    ["한국어 업무 가능성", "준비 필요", 0.52],
    ["글로벌 커뮤니케이션", "높음", 0.86],
    ["이력서 완성도", "보통", 0.62],
    ["실무/프로젝트 경험", "준비 필요", 0.48],
    ["한국 취업 정보 이해도", "준비 필요", 0.45],
    ["기업 조건 유연성", "보통", 0.66],
    ["비자 관련 준비도", "추가 검토 필요", 0.42],
  ];
  bars.forEach((b, i) => addBar(slide, b[0], b[1], b[2], 4.3, 1.98 + i * 0.38, 3.15));

  rect(slide, M, 5.18, 3.25, 3.05, C.bg, C.line, { round: true });
  addText(slide, "Strength", M + 0.22, 5.42, 1.2, 0.18, { size: 8.5, bold: true, color: C.green });
  addText(slide, "• [강점 1]\n• [강점 2]\n• [강점 3]", M + 0.28, 5.8, 2.72, 0.68, { size: 7.3, color: C.text, valign: "top" });
  addText(slide, "강점은 목표 직무와 연결되는 차별점 중심으로 작성합니다.", M + 0.28, 7.2, 2.72, 0.26, { size: 6.2, color: C.muted, valign: "top" });

  rect(slide, 4.08, 6.15, 3.67, 2.08, C.bg, C.line, { round: true });
  addText(slide, "Gap", 4.3, 6.38, 1.2, 0.18, { size: 8.5, bold: true, color: C.red });
  addText(slide, "• [보완점 1]\n• [보완점 2]\n• [보완점 3]", 4.36, 6.75, 3.0, 0.62, { size: 7.3, color: C.text, valign: "top" });
  addText(slide, "Gap은 단순 부족이 아니라 왜 보완이 필요한지 설명합니다.", 4.36, 7.68, 3.0, 0.22, { size: 6.2, color: C.muted, valign: "top" });
  footer(slide, 3);
}

function addSection3() {
  const slide = pptx.addSlide();
  sectionHeader(slide, "03", "시장 경쟁력 분석", "한국 취업 시장에서 후보자가 가진 차별점과 보완 우선순위를 정리합니다.");
  rect(slide, M, 1.38, 3.45, 4.05, C.white, C.line, { round: true });
  addText(slide, "Strengths", M + 0.22, 1.63, 1.5, 0.24, { size: 11, bold: true, color: C.green });
  addText(slide, "한국 시장에서 이 학생이 가진 차별점", M + 0.22, 1.95, 2.75, 0.18, { size: 6.8, color: C.muted });
  addText(slide, "• [다국어 역량]\n• [글로벌 시장 이해도]\n• [전공과 직무 연결성]\n• [특정 국가/문화 이해도]\n• [기타 강점]", M + 0.28, 2.48, 2.88, 1.1, { size: 7.6, color: C.text, valign: "top" });
  rect(slide, M + 0.22, 4.38, 2.95, 0.58, C.softGreen, C.softGreen, { round: true });
  addText(slide, "[강점 요약 코멘트]", M + 0.38, 4.57, 2.58, 0.16, { size: 7, bold: true, color: C.green, align: "center" });

  rect(slide, 4.3, 1.38, 3.45, 4.05, C.white, C.line, { round: true });
  addText(slide, "Gaps", 4.52, 1.63, 1.5, 0.24, { size: 11, bold: true, color: C.red });
  addText(slide, "목표 직무 대비 우선 보완이 필요한 점", 4.52, 1.95, 2.75, 0.18, { size: 6.8, color: C.muted });
  addText(slide, "• [비즈니스 한국어]\n• [한국 기업 문화 경험]\n• [이력서 구조]\n• [국내 인턴 경험]\n• [기타 보완점]", 4.58, 2.48, 2.88, 1.1, { size: 7.6, color: C.text, valign: "top" });
  rect(slide, 4.52, 4.38, 2.95, 0.58, C.softRed, C.softRed, { round: true });
  addText(slide, "[Gap 요약 코멘트]", 4.68, 4.57, 2.58, 0.16, { size: 7, bold: true, color: C.red, align: "center" });

  rect(slide, M, 5.78, 7.3, 1.22, C.bg, C.line, { round: true });
  addText(slide, "Cause Analysis", M + 0.22, 6.0, 1.55, 0.2, { size: 9.5, bold: true, color: C.blue });
  addText(slide, "[원인 분석] 예: 목표 직무 자체는 후보자의 전공/언어 배경과 연결되지만, 한국 기업이 요구하는 직무별 성과 표현과 이력서 구조가 아직 충분히 현지화되지 않았습니다.", M + 1.72, 5.94, 5.55, 0.48, { size: 7.4, color: C.text, valign: "top" });

  const priorities = [
    ["Priority 1", "[가장 먼저 보완할 요소 1]", C.softRed, C.red],
    ["Priority 2", "[보완할 요소 2]", C.softAmber, C.amber],
    ["Priority 3", "[보완할 요소 3]", C.softBlue, C.blue],
  ];
  priorities.forEach((p, i) => {
    const x = M + i * 2.47;
    rect(slide, x, 7.38, 2.25, 1.02, p[2], p[2], { round: true });
    addText(slide, p[0], x + 0.16, 7.58, 0.8, 0.14, { size: 6.3, bold: true, color: p[3] });
    addText(slide, p[1], x + 0.16, 7.91, 1.82, 0.2, { size: 7.1, bold: true, color: C.slate });
  });

  rect(slide, M, 8.72, 7.3, 0.85, C.white, C.line, { round: true });
  addText(slide, "진단 근거", M + 0.22, 8.96, 0.75, 0.16, { size: 7.3, bold: true, color: C.blue });
  addText(slide, "Tally 응답  |  Resume  |  희망 직무  |  언어 수준  |  비자 상태", M + 1.12, 8.96, 5.7, 0.16, { size: 7.2, color: C.text });
  footer(slide, 4);
}

function addSection4() {
  const slide = pptx.addSlide();
  sectionHeader(slide, "04", "목표 직무·산업·기업 적합도", "현실적인 추천 직무, 산업군, 기업 유형과 주의할 지원 방향을 제안합니다.");
  const roles = ["[추천 직무 1]", "[추천 직무 2]", "[추천 직무 3]"];
  const industries = ["[추천 산업군 1]", "[추천 산업군 2]", "[추천 산업군 3]"];
  rect(slide, M, 1.38, 3.45, 1.45, C.white, C.line, { round: true });
  addText(slide, "Recommended Roles", M + 0.22, 1.6, 1.6, 0.18, { size: 8.5, bold: true, color: C.blue });
  roles.forEach((r, i) => pill(slide, r, M + 0.22, 1.96 + i * 0.28, 2.85, C.softBlue, C.blue));
  rect(slide, 4.3, 1.38, 3.45, 1.45, C.white, C.line, { round: true });
  addText(slide, "Recommended Industries", 4.52, 1.6, 1.8, 0.18, { size: 8.5, bold: true, color: C.blue });
  industries.forEach((r, i) => pill(slide, r, 4.52, 1.96 + i * 0.28, 2.85, C.softGreen, C.green));

  addMatrix(slide, M, 3.16, 7.3, 2.35);

  const companyTypes = [
    ["대기업", "보통", "요구 조건과 한국어 수준이 높을 수 있음"],
    ["중견기업", "높음", "직무 범위와 글로벌 역량 활용 가능"],
    ["스타트업", "보통", "속도와 실무 적응력이 중요"],
    ["글로벌 SME", "높음", "외국어/해외시장 역량 활용 가능"],
  ];
  companyTypes.forEach((c, i) => {
    const x = M + (i % 2) * 3.76;
    const y = 5.85 + Math.floor(i / 2) * 1.0;
    rect(slide, x, y, 3.52, 0.78, C.white, C.line, { round: true });
    addText(slide, c[0], x + 0.18, y + 0.15, 1.0, 0.18, { size: 8.2, bold: true, color: C.slate });
    pill(slide, c[1], x + 2.55, y + 0.13, 0.72, c[1] === "높음" ? C.softGreen : C.softBlue, c[1] === "높음" ? C.green : C.blue);
    addText(slide, c[2], x + 0.18, y + 0.45, 2.9, 0.14, { size: 6.2, color: C.muted });
  });

  rect(slide, M, 8.08, 7.3, 1.2, C.softAmber, C.softAmber, { round: true });
  addText(slide, "주의할 지원 방향", M + 0.22, 8.34, 1.5, 0.18, { size: 8.7, bold: true, color: C.amber });
  addText(slide, "• 너무 넓은 직무 지원  • 비자 스폰서십 가능성 확인 없이 지원  • 한국어 요구 수준이 매우 높은 직무에 무리하게 지원", M + 0.22, 8.72, 6.75, 0.18, { size: 7, color: C.text });
  footer(slide, 5);
}

function addSection5() {
  const slide = pptx.addSlide();
  sectionHeader(slide, "05", "비자 및 채용 준비도 체크리스트", "비자 승인 가능성 판정이 아닌, 확인이 필요한 체류자격 관련 체크포인트입니다.");
  const steps = ["현재 상태 확인", "졸업 시점 확인", "목표 직무와 전공 연계성 확인", "기업 채용 조건 확인", "필요 서류 준비"];
  steps.forEach((s, i) => {
    const x = M + i * 1.48;
    rect(slide, x, 1.55, 1.18, 0.7, i === 0 ? C.blue : C.white, i === 0 ? C.blue : C.line, { round: true });
    addText(slide, String(i + 1), x + 0.08, 1.74, 0.2, 0.14, { size: 7, bold: true, color: i === 0 ? C.white : C.blue, align: "center" });
    addText(slide, s, x + 0.33, 1.67, 0.72, 0.28, { size: 5.7, bold: true, color: i === 0 ? C.white : C.slate, align: "center" });
    if (i < steps.length - 1) line(slide, x + 1.18, 1.9, 0.3, 0, C.line, 1);
  });

  rect(slide, M, 2.72, 3.35, 3.35, C.white, C.line, { round: true });
  addText(slide, "기본 정보", M + 0.22, 2.94, 1.0, 0.18, { size: 8.5, bold: true, color: C.blue });
  const visaInfo = [
    ["현재 비자", "[현재 비자]"], ["졸업 예정 시기", "[졸업 예정 시기]"], ["희망 체류 기간", "[희망 체류 기간]"],
    ["목표 직무", "[희망 직무]"], ["전공 관련성", "[확인 필요]"],
  ];
  visaInfo.forEach((v, i) => labelValue(slide, v[0], v[1], M + 0.22, 3.35 + i * 0.42, 2.85));

  rect(slide, 4.05, 2.72, 3.7, 3.35, C.white, C.line, { round: true });
  addText(slide, "체크리스트", 4.28, 2.94, 1.0, 0.18, { size: 8.5, bold: true, color: C.blue });
  const checks = [
    "목표 직무와 전공 관련성 확인",
    "기업의 외국인 채용 및 스폰서십 가능 여부 확인",
    "필요 서류 사전 정리",
    "최신 출입국 정책 확인 필요",
    "기업 채용 전 확인해야 할 사항 정리",
  ];
  checks.forEach((c, i) => {
    rect(slide, 4.3, 3.36 + i * 0.46, 0.18, 0.18, C.white, C.blue, { round: true, lineWidth: 1 });
    addText(slide, c, 4.58, 3.35 + i * 0.46, 2.75, 0.18, { size: 6.8, color: C.text });
  });

  rect(slide, M, 6.48, 7.3, 1.15, C.softRed, C.softRed, { round: true });
  addText(slide, "Risk / Readiness Status", M + 0.22, 6.72, 1.55, 0.18, { size: 8.4, bold: true, color: C.red });
  addText(slide, "[추가 검토 필요] 기업 채용 조건, 직무-전공 관련성, 필요 서류를 지원 전 확인해야 합니다.", M + 1.95, 6.72, 5.3, 0.2, { size: 7.4, bold: true, color: C.slate });
  addText(slide, "권장 표현: 확인 필요 / 추가 검토 필요 / 주요 요건 체크 / 준비 필요", M + 1.95, 7.1, 4.9, 0.16, { size: 6.2, color: C.red });

  rect(slide, M, 8.0, 7.3, 1.3, C.bg, C.line, { round: true });
  addText(slide, "Disclaimer", M + 0.22, 8.23, 1.0, 0.18, { size: 8.2, bold: true, color: C.blue });
  addText(slide, "본 항목은 비자 승인 가능성에 대한 판정이 아니라, 사용자의 진로 목표에 따라 확인이 필요한\n주요 체류자격 관련 체크포인트를 정리한 것입니다.\n본 리포트는 일반적인 취업 준비 및 정보 제공 목적이며, 법률 자문 또는 행정 대행 서비스가 아닙니다.", M + 1.2, 8.08, 5.85, 0.72, { size: 7.1, color: C.text, valign: "top" });
  footer(slide, 6);
}

function addSection6() {
  const slide = pptx.addSlide();
  sectionHeader(slide, "06", "전략적 CareerMap 액션 플랜", "1개월, 3개월, 6개월 이상의 실행 계획과 CareerMap 다음 단계를 정리합니다.");
  const timelines = [
    ["Next 1 Month", ["희망 직무를 1~2개로 좁히기", "영문/국문 이력서 개선", "한국어/영어 자기소개 준비", "외국인 유학생 채용 가능 기업 리스트업"], C.softBlue, C.blue],
    ["Next 3 Months", ["목표 직무 관련 프로젝트 또는 포트폴리오 만들기", "인턴/신입 공고 지원 시작", "커피챗/네트워킹 시도", "CareerMap 프로필 업데이트"], C.softGreen, C.green],
    ["Next 6 Months+", ["선별 기업에 본격 지원", "기업별 외국인 채용 가능성 확인", "비자 관련 서류 정리", "CareerMap 인재풀 등록 및 매칭 기회 수신"], C.softAmber, C.amber],
  ];
  timelines.forEach((t, i) => {
    const x = M + i * 2.47;
    rect(slide, x, 1.48, 2.25, 4.25, C.white, C.line, { round: true });
    rect(slide, x + 0.18, 1.76, 1.16, 0.32, t[2], t[2], { round: true });
    addText(slide, t[0], x + 0.28, 1.86, 0.96, 0.09, { size: 6.2, bold: true, color: t[3], align: "center" });
    t[1].forEach((item, j) => {
      rect(slide, x + 0.2, 2.34 + j * 0.62, 0.16, 0.16, C.white, t[3], { round: true, lineWidth: 1 });
      addText(slide, item, x + 0.45, 2.27 + j * 0.62, 1.55, 0.28, { size: 6.7, color: C.text, valign: "top" });
    });
  });

  rect(slide, M, 6.2, 7.3, 1.0, C.softRed, C.softRed, { round: true });
  addText(slide, "가장 먼저 해야 할 일", M + 0.22, 6.48, 1.5, 0.18, { size: 9, bold: true, color: C.red });
  addText(slide, "[우선 실행 과제] 예: 희망 직무를 2개 이하로 좁히고, 해당 직무 기준으로 이력서 첫 페이지를 재구성합니다.", M + 1.85, 6.44, 5.45, 0.25, { size: 7.4, bold: true, color: C.slate });

  rect(slide, M, 7.58, 3.52, 1.45, C.white, C.line, { round: true });
  addText(slide, "CareerMap Next Step", M + 0.22, 7.84, 1.45, 0.18, { size: 8.8, bold: true, color: C.blue });
  addText(slide, "• [프로필 업데이트 요청]\n• [추가 자료 요청]\n• [향후 매칭 가능성 안내]", M + 0.28, 8.2, 2.75, 0.48, { size: 7, color: C.text, valign: "top" });

  rect(slide, 4.25, 7.58, 3.5, 1.45, C.white, C.line, { round: true });
  addText(slide, "Final Consultant Advice", 4.47, 7.84, 1.7, 0.18, { size: 8.8, bold: true, color: C.blue });
  addText(slide, "[컨설턴트 조언] 후보자의 강점은 명확하므로, 다음 단계에서는 목표 직무를 좁히고 한국 기업 관점의 이력서 표현을 강화하는 것이 중요합니다.", 4.47, 8.2, 2.75, 0.48, { size: 7, color: C.text, valign: "top" });
  footer(slide, 7);
}

addCover();
addSection1();
addSection2();
addSection3();
addSection4();
addSection5();
addSection6();

await pptx.writeFile({ fileName: outputPath });
console.log(outputPath);
