import pptxgen from "file:///C:/Users/gram/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/pptxgenjs/dist/pptxgen.es.js";
import fs from "node:fs";
import path from "node:path";

const __dirname = path.dirname(new URL(import.meta.url).pathname).replace(/^\/([A-Za-z]:)/, "$1");
const rootDir = path.resolve(__dirname, "..");
const outputDir = path.join(rootDir, "output");
const outputPath = path.join(outputDir, "CareerMap_KJob_Fit_Report_Student_Facing_KO_v3.pptx");

fs.mkdirSync(outputDir, { recursive: true });

const pptx = new pptxgen();
pptx.author = "CareerMap";
pptx.company = "CareerMap";
pptx.subject = "CareerMap K-Job Fit student-facing diagnostic report";
pptx.title = "CareerMap K-Job Fit 진단 리포트";
pptx.lang = "ko-KR";
pptx.defineLayout({ name: "A4_PORTRAIT", width: 8.27, height: 11.69 });
pptx.layout = "A4_PORTRAIT";
pptx.margin = 0;
pptx.theme = {
  headFontFace: "Malgun Gothic",
  bodyFontFace: "Malgun Gothic",
  lang: "ko-KR",
};

const C = {
  blue: "143968",
  navy: "0B2547",
  blue2: "1F5B87",
  text: "172033",
  muted: "5F6B7A",
  faint: "8A96A8",
  line: "D8E1EC",
  line2: "E6ECF3",
  bg: "F5F7FA",
  card: "FFFFFF",
  softBlue: "EAF2FB",
  softGreen: "EAF7F0",
  softAmber: "FFF4DE",
  softRed: "FDECEC",
  green: "2F8F66",
  amber: "B7791F",
  red: "B42318",
  white: "FFFFFF",
};

const W = 8.27;
const H = 11.69;
const M = 0.52;
const FONT = "Malgun Gothic";

function text(slide, value, x, y, w, h, opts = {}) {
  slide.addText(value, {
    x,
    y,
    w,
    h,
    fontFace: FONT,
    fontSize: opts.size ?? 8.5,
    bold: opts.bold ?? false,
    color: opts.color ?? C.text,
    align: opts.align ?? "left",
    valign: opts.valign ?? "top",
    margin: opts.margin ?? 0.04,
    breakLine: opts.breakLine,
    fit: opts.fit,
    paraSpaceAfterPt: opts.paraSpaceAfterPt ?? 0,
    italic: opts.italic,
  });
}

function shape(slide, type, x, y, w, h, opts = {}) {
  slide.addShape(type, {
    x,
    y,
    w,
    h,
    fill: opts.fill === "none"
      ? { color: C.white, transparency: 100 }
      : { color: opts.fill ?? C.card, transparency: opts.fillTransparency ?? 0 },
    line: opts.line === "none"
      ? { color: C.white, transparency: 100 }
      : { color: opts.line ?? C.line, width: opts.lineWidth ?? 0.7, transparency: opts.lineTransparency ?? 0 },
    radius: opts.radius ?? 0.12,
    rotate: opts.rotate,
  });
}

function line(slide, x1, y1, x2, y2, opts = {}) {
  slide.addShape(pptx.ShapeType.line, {
    x: x1,
    y: y1,
    w: x2 - x1,
    h: y2 - y1,
    line: { color: opts.color ?? C.line, width: opts.width ?? 0.7, transparency: opts.transparency ?? 0 },
  });
}

function card(slide, x, y, w, h, opts = {}) {
  shape(slide, pptx.ShapeType.roundRect, x, y, w, h, {
    fill: opts.fill ?? C.card,
    line: opts.line ?? C.line,
    lineWidth: opts.lineWidth ?? 0.65,
    radius: opts.radius ?? 0.11,
  });
}

function chip(slide, label, x, y, w, opts = {}) {
  shape(slide, pptx.ShapeType.roundRect, x, y, w, 0.27, {
    fill: opts.fill ?? C.softBlue,
    line: opts.line ?? "CFE0F2",
    lineWidth: 0.45,
    radius: 0.09,
  });
  text(slide, label, x + 0.04, y + 0.045, w - 0.08, 0.14, {
    size: opts.size ?? 6.6,
    bold: true,
    align: "center",
    valign: "mid",
    color: opts.color ?? C.blue,
    margin: 0,
  });
}

function header(slide, no, title, subtitle, page) {
  text(slide, no, M, 0.38, 0.52, 0.26, { size: 15, bold: true, color: C.blue, margin: 0 });
  text(slide, title, M + 0.6, 0.39, 4.8, 0.25, { size: 12.5, bold: true, color: C.text, margin: 0 });
  text(slide, subtitle, M + 0.6, 0.71, 5.8, 0.18, { size: 6.7, color: C.faint, margin: 0 });
  text(slide, "CareerMap", W - M - 1.18, 0.42, 1.18, 0.18, { size: 7.2, bold: true, align: "right", color: C.blue, margin: 0 });
  line(slide, M, 1.05, W - M, 1.05, { color: C.line2, width: 0.7 });
  footer(slide, page);
}

function footer(slide, page) {
  line(slide, M, H - 0.58, W - M, H - 0.58, { color: C.line2, width: 0.55 });
  text(slide, "© 2026 CareerMap | Personalized K-Job Fit Report", M, H - 0.39, 3.7, 0.12, {
    size: 5.6,
    color: C.faint,
    margin: 0,
  });
  text(slide, String(page).padStart(2, "0"), W - M - 0.3, H - 0.39, 0.3, 0.12, {
    size: 5.6,
    color: C.faint,
    align: "right",
    margin: 0,
  });
}

function sectionBadge(slide, label, x, y, w = 1.25) {
  chip(slide, label, x, y, w, { fill: C.softBlue, line: "CFE0F2", color: C.blue, size: 6.3 });
}

function miniMetric(slide, x, y, w, title, value, note, color = C.blue, fill = C.softBlue) {
  card(slide, x, y, w, 1.0, { fill, line: "DCE6F1" });
  text(slide, title, x + 0.16, y + 0.15, w - 0.32, 0.16, { size: 6.5, bold: true, color: C.muted, margin: 0 });
  text(slide, value, x + 0.16, y + 0.38, w - 0.32, 0.25, { size: 12, bold: true, color, margin: 0 });
  text(slide, note, x + 0.16, y + 0.71, w - 0.32, 0.16, { size: 6.2, color: C.muted, margin: 0 });
}

function scoreBar(slide, x, y, w, label, status, ratio, color = C.blue) {
  text(slide, label, x, y, 2.35, 0.17, { size: 7.1, bold: true, color: C.text, margin: 0 });
  shape(slide, pptx.ShapeType.roundRect, x + 2.52, y + 0.04, w - 3.22, 0.08, {
    fill: "E9EEF5",
    line: "none",
    radius: 0.04,
  });
  shape(slide, pptx.ShapeType.roundRect, x + 2.52, y + 0.04, (w - 3.22) * ratio, 0.08, {
    fill: color,
    line: "none",
    radius: 0.04,
  });
  chip(slide, status, x + w - 0.6, y - 0.015, 0.6, {
    fill: status === "높음" ? C.softGreen : status === "보통" ? C.softBlue : status === "준비 필요" ? C.softAmber : C.softRed,
    line: status === "높음" ? "CDEBDD" : status === "보통" ? "CFE0F2" : status === "준비 필요" ? "F5DEAE" : "F4C7C3",
    color: status === "높음" ? C.green : status === "보통" ? C.blue : status === "준비 필요" ? C.amber : C.red,
    size: 5.8,
  });
}

function bullet(slide, value, x, y, w, opts = {}) {
  text(slide, "•", x, y + 0.005, 0.12, 0.14, { size: opts.size ?? 6.8, color: opts.color ?? C.blue, bold: true, margin: 0 });
  text(slide, value, x + 0.16, y, w - 0.16, opts.h ?? 0.22, {
    size: opts.size ?? 6.8,
    color: opts.textColor ?? C.text,
    margin: 0,
    fit: "shrink",
  });
}

function checkbox(slide, value, x, y, w) {
  shape(slide, pptx.ShapeType.rect, x, y + 0.02, 0.1, 0.1, { fill: C.white, line: "A9B7C8", radius: 0.01 });
  text(slide, value, x + 0.18, y - 0.005, w - 0.18, 0.17, { size: 6.9, color: C.text, margin: 0 });
}

function cover() {
  const slide = pptx.addSlide();
  slide.background = { color: C.bg };

  shape(slide, pptx.ShapeType.rect, 0, 0, W, 1.18, { fill: C.blue, line: "none" });
  shape(slide, pptx.ShapeType.rect, 0, H - 1.05, W, 1.05, { fill: C.navy, line: "none" });

  shape(slide, pptx.ShapeType.roundRect, M, 1.75, 0.52, 0.52, { fill: C.blue, line: C.blue, radius: 0.07 });
  text(slide, "CM", M, 1.91, 0.52, 0.12, { size: 7.5, bold: true, color: C.white, align: "center", margin: 0 });
  text(slide, "Personalized Career Diagnostic Report", M + 0.68, 1.82, 2.5, 0.16, { size: 6.7, color: C.blue, bold: true, margin: 0 });
  text(slide, "CareerMap", M + 0.68, 2.02, 1.15, 0.15, { size: 6.1, color: C.faint, margin: 0 });

  text(slide, "CareerMap K-Job Fit\n진단 리포트", M, 2.85, 5.7, 1.1, {
    size: 26,
    bold: true,
    color: C.text,
    margin: 0,
    fit: "shrink",
  });
  text(slide, "외국인 유학생을 위한 한국 취업 준비도 및 커리어 방향 진단", M, 4.12, 5.6, 0.24, {
    size: 9.1,
    color: C.muted,
    margin: 0,
  });

  card(slide, M, 5.18, W - M * 2, 1.35, { fill: C.white, line: C.line });
  text(slide, "학생 정보", M + 0.24, 5.43, 0.8, 0.14, { size: 6.7, bold: true, color: C.faint, margin: 0 });
  text(slide, "[학생 이름]", M + 0.24, 5.74, 2.3, 0.28, { size: 14, bold: true, color: C.text, margin: 0 });
  text(slide, "희망 직무", M + 3.05, 5.43, 0.7, 0.14, { size: 6.7, bold: true, color: C.faint, margin: 0 });
  text(slide, "[희망 직무]", M + 3.05, 5.77, 1.7, 0.22, { size: 10.5, bold: true, color: C.blue, margin: 0 });
  text(slide, "종합 등급", M + 5.28, 5.43, 0.72, 0.14, { size: 6.7, bold: true, color: C.faint, margin: 0 });
  text(slide, "[B+]", M + 5.28, 5.69, 0.95, 0.34, { size: 19, bold: true, color: C.blue, margin: 0 });
  text(slide, "[YYYY.MM.DD]", W - M - 1.24, 6.01, 1.02, 0.14, { size: 6.6, color: C.faint, align: "right", margin: 0 });

  card(slide, M, 7.28, W - M * 2, 0.82, { fill: "F8FAFC", line: C.line2 });
  text(slide, "본 리포트는 취업 준비와 커리어 방향 설정을 위한 참고 자료이며, 채용 또는 비자 승인 결과를 보장하지 않습니다.", M + 0.25, 7.57, W - M * 2 - 0.5, 0.16, {
    size: 7.2,
    color: C.muted,
    align: "center",
    margin: 0,
  });

  text(slide, "© 2026 CareerMap | Personalized K-Job Fit Report", M, H - 0.47, 3.7, 0.12, { size: 5.8, color: "D7DFEA", margin: 0 });
}

function section1() {
  const slide = pptx.addSlide();
  slide.background = { color: C.bg };
  header(slide, "01", "K-Job Fit 종합 요약", "학생의 현재 상태, 강점 방향, 우선 보완 지점을 한눈에 정리합니다.", 1);

  card(slide, M, 1.34, 2.55, 3.23, { fill: C.card });
  sectionBadge(slide, "Candidate Profile", M + 0.2, 1.57, 1.35);
  const profileRows = [
    ["이름", "[학생 이름]"],
    ["국적", "[국적]"],
    ["학교 / 소속", "[학교 / 소속]"],
    ["전공", "[전공]"],
    ["졸업 예정", "[YYYY.MM]"],
    ["현재 비자", "[현재 비자]"],
    ["희망 직무", "[희망 직무]"],
    ["희망 산업", "[희망 산업]"],
    ["한국어", "[한국어 수준]"],
    ["영어", "[영어 수준]"],
  ];
  profileRows.forEach(([k, v], i) => {
    const y = 1.94 + i * 0.23;
    text(slide, k, M + 0.22, y, 0.68, 0.13, { size: 5.9, color: C.faint, bold: true, margin: 0 });
    text(slide, v, M + 0.95, y, 1.75, 0.13, { size: 6.3, color: C.text, margin: 0, fit: "shrink" });
  });

  card(slide, 3.28, 1.34, 4.47, 1.66, { fill: C.card });
  text(slide, "Overall K-Job Fit Grade", 3.52, 1.58, 1.55, 0.16, { size: 7, bold: true, color: C.muted, margin: 0 });
  text(slide, "[B+]", 3.52, 1.86, 1.25, 0.42, { size: 23, bold: true, color: C.blue, margin: 0 });
  text(slide, "[보통 이상]", 4.56, 1.98, 1.05, 0.16, { size: 7.4, bold: true, color: C.green, margin: 0 });
  shape(slide, pptx.ShapeType.roundRect, 5.72, 1.84, 1.55, 0.11, { fill: "E9EEF5", line: "none", radius: 0.05 });
  shape(slide, pptx.ShapeType.roundRect, 5.72, 1.84, 1.08, 0.11, { fill: C.blue, line: "none", radius: 0.05 });
  text(slide, "[요약] 목표 직무와 연결되는 강점은 있으나, 이력서 구조와 채용 전 확인 사항을 함께 정리해야 합니다.", 5.72, 2.13, 1.75, 0.38, {
    size: 6.2,
    color: C.muted,
    margin: 0,
    fit: "shrink",
  });

  const metricY = 3.28;
  miniMetric(slide, 3.28, metricY, 2.08, "취업 준비도", "[보통]", "지원 전 핵심 정리 필요", C.blue, C.softBlue);
  miniMetric(slide, 5.67, metricY, 2.08, "직무 적합도", "[높음]", "전공 및 경험 연결 가능", C.green, C.softGreen);
  miniMetric(slide, 3.28, metricY + 1.2, 2.08, "이력서 준비도", "[준비 필요]", "성과 중심 재구성 권장", C.amber, C.softAmber);
  miniMetric(slide, 5.67, metricY + 1.2, 2.08, "비자 및 채용 준비도", "[추가 검토 필요]", "기업 조건 확인 필요", C.red, C.softRed);

  card(slide, M, 5.75, W - M * 2, 1.1, { fill: C.card });
  text(slide, "종합 진단 코멘트", M + 0.24, 5.98, 1.2, 0.17, { size: 7.3, bold: true, color: C.blue, margin: 0 });
  text(slide, "[진단 코멘트] 학생은 [희망 직무]와 연결될 수 있는 전공/경험 기반을 보유하고 있습니다. 다만 한국 채용 시장에서 설득력 있게 보이기 위해서는 목표 직무를 더 좁히고, 이력서의 성과 표현과 채용 전 확인 사항을 정리하는 것이 우선입니다.", M + 0.24, 6.3, W - M * 2 - 0.48, 0.32, {
    size: 7.3,
    color: C.text,
    margin: 0,
    fit: "shrink",
  });

  const boxW = (W - M * 2 - 0.3) / 3;
  [
    ["Main Concern", "[가장 큰 우려 사항]", "예: 이력서 완성도와 직무 타깃의 구체성"],
    ["Best-fit Direction", "[가장 적합한 방향]", "예: 글로벌 마케팅 / 해외영업 / PM 지원"],
    ["First Priority Action", "[첫 번째 실행 과제]", "예: 지원 직무 1~2개로 압축 후 이력서 재작성"],
  ].forEach(([t, v, n], i) => {
    const x = M + i * (boxW + 0.15);
    card(slide, x, 7.15, boxW, 1.18, { fill: "F8FAFC", line: C.line2 });
    text(slide, t, x + 0.18, 7.37, boxW - 0.36, 0.14, { size: 6.4, bold: true, color: C.faint, margin: 0 });
    text(slide, v, x + 0.18, 7.64, boxW - 0.36, 0.18, { size: 8.3, bold: true, color: C.text, margin: 0, fit: "shrink" });
    text(slide, n, x + 0.18, 7.96, boxW - 0.36, 0.2, { size: 6.1, color: C.muted, margin: 0, fit: "shrink" });
  });

  card(slide, M, 8.72, W - M * 2, 1.34, { fill: C.white, line: C.line2 });
  text(slide, "등급 해석", M + 0.24, 8.94, 0.8, 0.15, { size: 7.2, bold: true, color: C.blue, margin: 0 });
  const legend = [
    ["높음", "현재 지원 준비도가 비교적 명확함", C.green, C.softGreen],
    ["보통", "일부 보완 후 지원 가능성이 높아짐", C.blue, C.softBlue],
    ["준비 필요", "지원 전 핵심 요소 보완 필요", C.amber, C.softAmber],
    ["추가 검토 필요", "비자·직무·기업 조건 확인 필요", C.red, C.softRed],
  ];
  legend.forEach(([label, desc, color, fill], i) => {
    const x = M + 0.24 + i * 1.79;
    chip(slide, label, x, 9.31, i === 3 ? 0.86 : 0.63, { fill, color, size: 5.8 });
    text(slide, desc, x, 9.66, 1.58, 0.17, { size: 5.85, color: C.muted, margin: 0, fit: "shrink" });
  });
}

function section2() {
  const slide = pptx.addSlide();
  slide.background = { color: C.bg };
  header(slide, "02", "세부 역량 진단", "9개 진단 축으로 현재 준비 상태를 정리하고 우선 보완 영역을 구분합니다.", 2);

  card(slide, M, 1.34, 4.75, 7.55, { fill: C.card });
  sectionBadge(slide, "Score Dashboard", M + 0.22, 1.58, 1.35);
  text(slide, "진단 축", M + 0.22, 1.98, 0.6, 0.14, { size: 6, bold: true, color: C.faint, margin: 0 });
  text(slide, "상태", M + 4.0, 1.98, 0.6, 0.14, { size: 6, bold: true, color: C.faint, margin: 0, align: "center" });
  const dims = [
    ["직무 목표 명확성", "보통", 0.64, C.blue],
    ["전공-직무 연계성", "높음", 0.78, C.green],
    ["한국어 업무 가능성", "준비 필요", 0.45, C.amber],
    ["글로벌 커뮤니케이션", "높음", 0.82, C.green],
    ["이력서 완성도", "준비 필요", 0.42, C.amber],
    ["실무/프로젝트 경험", "보통", 0.61, C.blue],
    ["한국 취업 정보 이해도", "보통", 0.58, C.blue],
    ["기업 조건 유연성", "높음", 0.75, C.green],
    ["비자 관련 준비도", "추가 검토 필요", 0.36, C.red],
  ];
  dims.forEach((d, i) => scoreBar(slide, M + 0.22, 2.43 + i * 0.63, 4.25, d[0], d[1], d[2], d[3]));

  card(slide, 5.55, 1.34, 2.2, 2.15, { fill: C.card });
  sectionBadge(slide, "Top Strengths", 5.75, 1.58, 1.18);
  bullet(slide, "[강점 축 1] 전공과 희망 직무의 연결 가능성", 5.75, 2.03, 1.72, { h: 0.28 });
  bullet(slide, "[강점 축 2] 글로벌 커뮤니케이션 역량", 5.75, 2.48, 1.72, { h: 0.28 });
  bullet(slide, "[강점 축 3] 기업 조건에 대한 유연성", 5.75, 2.93, 1.72, { h: 0.28 });

  card(slide, 5.55, 3.76, 2.2, 2.15, { fill: C.card });
  sectionBadge(slide, "Top Improvements", 5.75, 4.0, 1.42);
  bullet(slide, "[보완 축 1] 이력서 성과 표현 강화", 5.75, 4.45, 1.72, { h: 0.28, color: C.amber });
  bullet(slide, "[보완 축 2] 비즈니스 한국어 준비", 5.75, 4.9, 1.72, { h: 0.28, color: C.amber });
  bullet(slide, "[보완 축 3] 체류자격 체크포인트 정리", 5.75, 5.35, 1.72, { h: 0.28, color: C.red });

  card(slide, 5.55, 6.18, 2.2, 2.71, { fill: "F8FAFC", line: C.line2 });
  text(slide, "진단 요약", 5.75, 6.43, 0.75, 0.16, { size: 7.2, bold: true, color: C.blue, margin: 0 });
  text(slide, "강점은 글로벌 커뮤니케이션과 직무 연결성에 있으며, 보완 영역은 이력서 구조와 채용 전 행정 체크포인트입니다. 다음 섹션에서는 이 결과가 한국 채용 시장에서 어떤 의미를 갖는지 해석합니다.", 5.75, 6.82, 1.72, 1.0, {
    size: 6.7,
    color: C.text,
    margin: 0,
    fit: "shrink",
  });
}

function analysisCard(slide, x, y, w, h, label, title, body1, body2, color = C.blue) {
  card(slide, x, y, w, h, { fill: C.card, line: C.line });
  chip(slide, label, x + 0.16, y + 0.18, 0.74, { fill: C.softBlue, color, size: 5.5 });
  text(slide, title, x + 0.16, y + 0.55, w - 0.32, 0.18, { size: 7.4, bold: true, color: C.text, margin: 0, fit: "shrink" });
  text(slide, body1, x + 0.16, y + 0.88, w - 0.32, 0.34, { size: 6.1, color: C.muted, margin: 0, fit: "shrink" });
  text(slide, body2, x + 0.16, y + 1.33, w - 0.32, 0.28, { size: 5.9, color: color, margin: 0, fit: "shrink" });
}

function section3() {
  const slide = pptx.addSlide();
  slide.background = { color: C.bg };
  header(slide, "03", "시장 경쟁력 분석", "세부 점수를 한국 채용 시장 맥락에서 해석하고 우선순위를 제안합니다.", 3);

  const colW = (W - M * 2 - 0.24) / 3;
  [
    ["Strength", "[강점 1]", "한국 기업의 해외 고객·파트너 협업에서 차별화될 수 있습니다.", "근거: [Tally/Resume 근거]"],
    ["Strength", "[강점 2]", "전공 또는 프로젝트가 희망 직무와 연결될 여지가 있습니다.", "근거: [프로젝트/전공 근거]"],
    ["Strength", "[강점 3]", "다국어 역량은 글로벌 업무 포지션에서 설득 포인트가 됩니다.", "근거: [언어 수준 근거]"],
  ].forEach((item, i) => analysisCard(slide, M + i * (colW + 0.12), 1.34, colW, 1.82, item[0], item[1], item[2], item[3], C.green));

  [
    ["Gap", "[보완점 1]", "직무 목표가 넓으면 이력서 메시지가 분산되어 보일 수 있습니다.", "개선: 목표 직무 1~2개로 압축"],
    ["Gap", "[보완점 2]", "성과 중심 표현이 부족하면 실무 준비도가 낮게 보일 수 있습니다.", "개선: 프로젝트 결과와 수치 정리"],
    ["Gap", "[보완점 3]", "채용 전 행정 체크포인트가 불명확하면 기업 검토 과정에서 지연될 수 있습니다.", "개선: 필요 확인 사항 사전 정리"],
  ].forEach((item, i) => analysisCard(slide, M + i * (colW + 0.12), 3.46, colW, 1.92, item[0], item[1], item[2], item[3], C.amber));

  card(slide, M, 5.72, W - M * 2, 1.05, { fill: C.white, line: C.line });
  text(slide, "Cause Analysis", M + 0.22, 5.96, 1.1, 0.15, { size: 6.6, bold: true, color: C.blue, margin: 0 });
  text(slide, "[원인 분석] 현재 진단 결과는 역량 자체의 부족보다, 희망 직무 메시지와 증빙 자료가 아직 하나의 지원 스토리로 정리되지 않은 데서 발생합니다. 따라서 먼저 직무 타깃을 좁히고, 이력서·포트폴리오·인터뷰 답변을 같은 방향으로 정렬하는 것이 중요합니다.", M + 0.22, 6.22, W - M * 2 - 0.44, 0.27, {
    size: 6.8,
    color: C.text,
    margin: 0,
    fit: "shrink",
  });

  const priW = (W - M * 2 - 0.2) / 3;
  [
    ["Priority 1", "지원 직무를 1~2개로 좁히기"],
    ["Priority 2", "이력서를 직무 성과 중심으로 재작성"],
    ["Priority 3", "기업별 채용 조건과 행정 체크포인트 확인"],
  ].forEach(([label, value], i) => {
    const x = M + i * (priW + 0.1);
    card(slide, x, 7.12, priW, 0.92, { fill: i === 0 ? C.softBlue : "F8FAFC", line: C.line2 });
    text(slide, label, x + 0.16, 7.33, 0.72, 0.13, { size: 5.9, bold: true, color: C.blue, margin: 0 });
    text(slide, value, x + 0.16, 7.58, priW - 0.32, 0.2, { size: 6.9, bold: true, color: C.text, margin: 0, fit: "shrink" });
  });

  card(slide, M, 8.4, W - M * 2, 0.72, { fill: "F8FAFC", line: C.line2 });
  text(slide, "진단 근거", M + 0.22, 8.64, 0.65, 0.14, { size: 6.5, bold: true, color: C.blue, margin: 0 });
  text(slide, "Tally 응답  |  Resume  |  희망 직무  |  언어 수준  |  비자 상태", M + 1.05, 8.64, 5.1, 0.14, { size: 6.5, color: C.muted, margin: 0 });
}

function roleCard(slide, x, y, w, idx, role) {
  card(slide, x, y, w, 1.25, { fill: C.card });
  chip(slide, `추천 ${idx}`, x + 0.16, y + 0.16, 0.58, { size: 5.3 });
  text(slide, role, x + 0.16, y + 0.48, w - 0.32, 0.16, { size: 7.4, bold: true, color: C.text, margin: 0, fit: "shrink" });
  text(slide, "이유: [추천 이유]\n준비 과제: [준비 과제]", x + 0.16, y + 0.75, w - 0.32, 0.4, { size: 5.6, color: C.muted, margin: 0, fit: "shrink" });
}

function matrixCell(slide, x, y, w, h, label) {
  const fill = label === "높음" ? C.softGreen : label === "보통" ? C.softBlue : "F1F4F8";
  const color = label === "높음" ? C.green : label === "보통" ? C.blue : C.muted;
  shape(slide, pptx.ShapeType.roundRect, x + 0.04, y + 0.06, w - 0.08, h - 0.12, { fill, line: "none", radius: 0.04 });
  text(slide, label, x, y + 0.14, w, 0.14, { size: 5.9, bold: true, color, align: "center", margin: 0 });
}

function section4() {
  const slide = pptx.addSlide();
  slide.background = { color: C.bg };
  header(slide, "04", "목표 직무·산업·기업 적합도", "현실적인 지원 방향과 기업 유형을 추천하고 주의할 지원 패턴을 정리합니다.", 4);

  const roleW = (W - M * 2 - 0.24) / 3;
  roleCard(slide, M, 1.34, roleW, 1, "[추천 직무 1]");
  roleCard(slide, M + roleW + 0.12, 1.34, roleW, 2, "[추천 직무 2]");
  roleCard(slide, M + (roleW + 0.12) * 2, 1.34, roleW, 3, "[추천 직무 3]");

  card(slide, M, 2.84, W - M * 2, 2.75, { fill: C.card });
  text(slide, "Role × Industry Fit Matrix", M + 0.22, 3.07, 1.55, 0.15, { size: 7.2, bold: true, color: C.blue, margin: 0 });
  const tableX = M + 0.22;
  const tableY = 3.45;
  const rowH = 0.4;
  const colW = [1.55, 1.37, 1.37, 1.37, 1.37];
  const headers = ["직무", "[산업 1]", "[산업 2]", "[산업 3]", "[산업 4]"];
  let x = tableX;
  headers.forEach((h, i) => {
    shape(slide, pptx.ShapeType.rect, x, tableY, colW[i], rowH, { fill: i === 0 ? C.blue : "EFF5FB", line: C.line2, radius: 0 });
    text(slide, h, x + 0.04, tableY + 0.14, colW[i] - 0.08, 0.12, { size: 5.8, bold: true, color: i === 0 ? C.white : C.blue, align: "center", margin: 0, fit: "shrink" });
    x += colW[i];
  });
  const rows = [
    ["[추천 직무 1]", ["높음", "보통", "보통", "낮음"]],
    ["[추천 직무 2]", ["보통", "높음", "보통", "낮음"]],
    ["[추천 직무 3]", ["보통", "보통", "높음", "보통"]],
  ];
  rows.forEach((row, r) => {
    let cx = tableX;
    const y = tableY + rowH * (r + 1);
    shape(slide, pptx.ShapeType.rect, cx, y, colW[0], rowH, { fill: "F8FAFC", line: C.line2, radius: 0 });
    text(slide, row[0], cx + 0.08, y + 0.14, colW[0] - 0.16, 0.12, { size: 5.75, bold: true, color: C.text, align: "center", margin: 0, fit: "shrink" });
    cx += colW[0];
    row[1].forEach((label, c) => {
      shape(slide, pptx.ShapeType.rect, cx, y, colW[c + 1], rowH, { fill: C.white, line: C.line2, radius: 0 });
      matrixCell(slide, cx, y, colW[c + 1], rowH, label);
      cx += colW[c + 1];
    });
  });

  card(slide, M, 5.95, W - M * 2, 2.38, { fill: C.card });
  text(slide, "Company Type Fit", M + 0.22, 6.18, 1.2, 0.15, { size: 7.2, bold: true, color: C.blue, margin: 0 });
  const types = [
    ["대기업", "보통", "[이유]", "[주의점]"],
    ["중견기업", "높음", "[이유]", "[주의점]"],
    ["스타트업", "보통", "[이유]", "[주의점]"],
    ["글로벌 SME", "높음", "[이유]", "[주의점]"],
  ];
  const typeW = (W - M * 2 - 0.3) / 4;
  types.forEach(([t, fit, reason, caution], i) => {
    const x0 = M + 0.22 + i * (typeW + 0.1);
    card(slide, x0, 6.55, typeW, 1.36, { fill: "F8FAFC", line: C.line2 });
    text(slide, t, x0 + 0.12, 6.77, typeW - 0.24, 0.15, { size: 6.6, bold: true, color: C.text, margin: 0, fit: "shrink" });
    chip(slide, fit, x0 + 0.12, 7.06, 0.54, {
      fill: fit === "높음" ? C.softGreen : C.softBlue,
      color: fit === "높음" ? C.green : C.blue,
      size: 5.4,
    });
    text(slide, `이유: ${reason}\n주의: ${caution}`, x0 + 0.12, 7.44, typeW - 0.24, 0.3, { size: 5.8, color: C.muted, margin: 0, fit: "shrink" });
  });

  card(slide, M, 8.66, W - M * 2, 0.77, { fill: C.softAmber, line: "F1D69F" });
  text(slide, "주의할 지원 방향", M + 0.22, 8.9, 0.95, 0.14, { size: 6.6, bold: true, color: C.amber, margin: 0 });
  text(slide, "너무 넓은 직무 지원  |  기업 채용 조건 확인 전 지원  |  한국어 요구 수준이 매우 높은 직무에 무리한 지원", M + 1.28, 8.9, 5.85, 0.14, { size: 6.3, color: C.text, margin: 0, fit: "shrink" });
}

function section5() {
  const slide = pptx.addSlide();
  slide.background = { color: C.bg };
  header(slide, "05", "채용 전 확인해야 할 비자·행정 체크포인트", "채용 과정에서 미리 확인해야 할 체류자격 및 행정 준비 항목을 정리합니다.", 5);

  card(slide, M, 1.34, 2.6, 2.15, { fill: C.card });
  sectionBadge(slide, "Current Status", M + 0.2, 1.58, 1.14);
  const rows = [
    ["현재 비자", "[현재 비자]"],
    ["졸업 예정 시기", "[YYYY.MM]"],
    ["희망 체류 기간", "[희망 기간]"],
    ["목표 직무", "[희망 직무]"],
    ["전공 관련성", "[확인 필요]"],
  ];
  rows.forEach(([k, v], i) => {
    const y = 1.98 + i * 0.28;
    text(slide, k, M + 0.2, y, 0.82, 0.13, { size: 5.9, bold: true, color: C.faint, margin: 0 });
    text(slide, v, M + 1.08, y, 1.65, 0.13, { size: 6.4, color: C.text, margin: 0, fit: "shrink" });
  });

  card(slide, 3.38, 1.34, 4.37, 2.15, { fill: C.card });
  sectionBadge(slide, "Readiness Flow", 3.58, 1.58, 1.18);
  const steps = [
    "체류자격·졸업\n시점 확인",
    "직무-전공/경험\n연결성 확인",
    "기업 채용 조건\n확인",
    "필요 서류\n사전 정리",
    "최신 정책\n확인 여부 점검",
  ];
  steps.forEach((s, i) => {
    const x = 3.58 + i * 0.8;
    shape(slide, pptx.ShapeType.ellipse, x, 2.05, 0.3, 0.3, { fill: i < 2 ? C.blue : "DCE6F1", line: "none" });
    text(slide, String(i + 1), x, 2.15, 0.3, 0.08, { size: 5.8, bold: true, color: i < 2 ? C.white : C.blue, align: "center", margin: 0 });
    if (i < steps.length - 1) line(slide, x + 0.33, 2.2, x + 0.72, 2.2, { color: "C9D6E5", width: 1.1 });
    text(slide, s, x - 0.16, 2.52, 0.64, 0.38, { size: 5.15, color: C.muted, align: "center", margin: 0, fit: "shrink" });
  });

  card(slide, M, 3.87, 4.05, 3.15, { fill: C.card });
  text(slide, "Checklist", M + 0.22, 4.12, 0.72, 0.15, { size: 7.2, bold: true, color: C.blue, margin: 0 });
  const checks = [
    "목표 직무와 전공/경험 연결성 정리",
    "기업의 외국인 채용 경험 및 행정 절차 확인",
    "졸업 전후 일정과 지원 타이밍 정리",
    "필요 서류 목록 사전 준비",
    "최신 출입국 정책 확인 필요 여부 점검",
    "채용 전 기업에 확인할 질문 정리",
  ];
  checks.forEach((c, i) => checkbox(slide, c, M + 0.24, 4.55 + i * 0.36, 3.45));

  card(slide, 4.78, 3.87, 2.97, 1.28, { fill: C.softAmber, line: "F1D69F" });
  text(slide, "Risk / Readiness Status", 5.0, 4.12, 1.35, 0.15, { size: 6.6, bold: true, color: C.amber, margin: 0 });
  text(slide, "[추가 검토 필요]", 5.0, 4.45, 1.35, 0.19, { size: 9.4, bold: true, color: C.amber, margin: 0 });
  text(slide, "기업 채용 전 확인해야 할 사항을 먼저 정리하면 지원 과정의 불확실성을 줄일 수 있습니다.", 5.0, 4.78, 2.24, 0.18, { size: 5.9, color: C.text, margin: 0, fit: "shrink" });

  card(slide, 4.78, 5.43, 2.97, 1.59, { fill: "F8FAFC", line: C.line2 });
  text(slide, "주요 요건 체크", 5.0, 5.68, 0.85, 0.14, { size: 6.6, bold: true, color: C.blue, margin: 0 });
  bullet(slide, "직무와 전공/경험의 연결 설명 가능 여부", 5.0, 6.0, 2.25, { h: 0.2 });
  bullet(slide, "기업 내부 절차와 필요 서류 확인 여부", 5.0, 6.34, 2.25, { h: 0.2 });
  bullet(slide, "졸업 시점과 지원 일정의 정합성", 5.0, 6.68, 2.25, { h: 0.2 });

  card(slide, M, 7.42, W - M * 2, 1.1, { fill: C.white, line: C.line });
  text(slide, "안내", M + 0.22, 7.66, 0.36, 0.14, { size: 6.5, bold: true, color: C.blue, margin: 0 });
  text(slide, "본 항목은 비자 승인 가능성에 대한 판정이 아니라, 사용자의 진로 목표에 따라 확인이 필요한 주요 체류자격 관련 체크포인트를 정리한 것입니다.\n본 리포트는 일반적인 취업 준비 및 정보 제공 목적이며, 법률 자문 또는 행정 대행 서비스가 아닙니다.", M + 0.74, 7.58, 6.25, 0.33, {
    size: 6.3,
    color: C.muted,
    margin: 0,
    fit: "shrink",
  });
}

function actionColumn(slide, x, y, w, title, items, fill, color) {
  card(slide, x, y, w, 2.42, { fill, line: C.line2 });
  text(slide, title, x + 0.18, y + 0.22, w - 0.36, 0.16, { size: 7.3, bold: true, color, margin: 0 });
  items.forEach((item, i) => bullet(slide, item, x + 0.18, y + 0.58 + i * 0.38, w - 0.36, { h: 0.2, size: 5.9, color }));
}

function section6() {
  const slide = pptx.addSlide();
  slide.background = { color: C.bg };
  header(slide, "06", "전략적 CareerMap 액션 플랜", "주요 우려 사항과 졸업 타이밍에 맞춰 다음 실행 단계를 제안합니다.", 6);

  const colW = (W - M * 2 - 0.24) / 3;
  actionColumn(slide, M, 1.34, colW, "Next 1 Month", [
    "희망 직무를 1~2개로 좁히기",
    "영문/국문 이력서 개선",
    "한국어/영어 자기소개 준비",
    "외국인 유학생 채용 가능 기업 리스트업",
  ], C.white, C.blue);
  actionColumn(slide, M + colW + 0.12, 1.34, colW, "Next 3 Months", [
    "목표 직무 관련 프로젝트 또는 포트폴리오 만들기",
    "인턴/신입 공고 지원 시작",
    "커피챗/네트워킹 시도",
    "CareerMap 프로필 업데이트",
  ], C.white, C.green);
  actionColumn(slide, M + (colW + 0.12) * 2, 1.34, colW, "Next 6 Months+", [
    "선별 기업에 본격 지원",
    "기업별 외국인 채용 조건 확인",
    "체류자격 관련 서류 정리",
    "CareerMap 인재풀 등록 및 매칭 기회 수신",
  ], C.white, C.amber);

  card(slide, M, 4.28, W - M * 2, 1.0, { fill: C.softBlue, line: "CFE0F2" });
  text(slide, "Priority Action", M + 0.22, 4.52, 0.95, 0.15, { size: 6.7, bold: true, color: C.blue, margin: 0 });
  text(slide, "[가장 먼저 해야 할 일] 현재 가장 큰 우려 사항이 [Main Concern]인 만큼, 이번 주에는 [우선 실행 과제]를 먼저 완료하는 것을 권장합니다.", M + 1.25, 4.5, 5.9, 0.18, {
    size: 7,
    color: C.text,
    margin: 0,
    fit: "shrink",
  });

  card(slide, M, 5.64, 3.47, 1.55, { fill: C.card });
  text(slide, "Recommended Follow-up", M + 0.22, 5.9, 1.42, 0.15, { size: 6.7, bold: true, color: C.blue, margin: 0 });
  text(slide, "[후속 제안] 이력서 피드백, 목표 직무 재정의, 인터뷰 답변 정리 중 현재 단계에 맞는 후속 작업을 선택하세요.", M + 0.22, 6.27, 2.95, 0.38, {
    size: 6.5,
    color: C.text,
    margin: 0,
    fit: "shrink",
  });

  card(slide, 4.28, 5.64, 3.47, 1.55, { fill: C.card });
  text(slide, "CareerMap Next Step", 4.5, 5.9, 1.25, 0.15, { size: 6.7, bold: true, color: C.blue, margin: 0 });
  text(slide, "[다음 단계] CareerMap 프로필을 업데이트하고, 추천 직무·산업 방향에 맞는 기업 정보와 매칭 기회를 계속 받아보세요.", 4.5, 6.27, 2.95, 0.38, {
    size: 6.5,
    color: C.text,
    margin: 0,
    fit: "shrink",
  });

  card(slide, M, 7.55, W - M * 2, 1.33, { fill: C.navy, line: C.navy });
  text(slide, "Final Consultant Advice", M + 0.28, 7.85, 1.42, 0.15, { size: 6.8, bold: true, color: "D7E7F7", margin: 0 });
  text(slide, "[최종 조언] 지금 단계에서는 많은 공고에 동시에 지원하기보다, 학생님의 강점이 드러나는 직무와 기업 유형을 먼저 선별하는 것이 좋습니다. 이후 이력서와 자기소개를 같은 방향으로 정렬하면 한국 채용 시장에서 더 일관된 지원자로 보일 수 있습니다.", M + 0.28, 8.18, W - M * 2 - 0.56, 0.26, {
    size: 6.8,
    color: C.white,
    margin: 0,
    fit: "shrink",
  });
}

cover();
section1();
section2();
section3();
section4();
section5();
section6();

await pptx.writeFile({ fileName: outputPath });
console.log(outputPath);
