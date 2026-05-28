// Smoke-test deck for the snubh-ppt-vision-style skill.
// Renders one navy cover, one numbered-section content slide, one two-column vision slide,
// one palette swatch reference, one data table, and one closing thanks slide.
// Run from this folder:  node cover-and-content-smoketest.js

const pptxgen = require("pptxgenjs");
const path = require("path");

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.333 × 7.5 in — required
pres.title = "SNUBH Vision Style — Smoke Test";
pres.author = "SNUBH";
pres.company = "Seoul National University Bundang Hospital";

const C = {
  visionBlue: "0047BA",
  visionBlueAlt: "1B47BA",
  visionNavy: "001F63",
  visionNavyAlt: "0F1F64",
  skyMid: "48A1E1",
  skyLight: "8ABCE7",
  skyTint: "C8E0F4",
  skyIce: "E6F1FA",
  canvas: "FFFFFF",
  surfaceSoft: "F4F7FB",
  hairline: "D6E3EE",
  ink: "000000",
  slate: "4B5563",
  steel: "6B7280",
  onDark: "FFFFFF",
  onDarkMuted: "B7CDE5",
};

function addWordmark(slide, surface) {
  const c = surface === "light" ? C.visionBlue : C.onDark;
  slide.addText([
    { text: "SNUBH ", options: { fontFace: "Pretendard SemiBold", fontSize: 11, charSpacing: 0, color: c } },
    { text: "분당서울대학교병원", options: { fontFace: "Pretendard SemiBold", fontSize: 10, charSpacing: -1, color: c } },
  ], {
    x: 9.40, y: 0.30, w: 3.50, h: 0.32,
    align: "right", valign: "middle", margin: 0,
  });
}

function addPageNumber(slide, n, surface = "light") {
  const c = surface === "light" ? C.visionBlue : C.onDark;
  slide.addText(String(n).padStart(2, "0"), {
    x: 12.30, y: 7.05, w: 0.70, h: 0.30,
    fontFace: "Pretendard Medium", fontSize: 9,
    color: c, align: "right", valign: "middle", margin: 0,
  });
}

function addSourceLine(slide, source) {
  if (!source) return;
  slide.addText(source, {
    x: 0.38, y: 6.85, w: 8.00, h: 0.30,
    fontFace: "Pretendard", fontSize: 9, italic: true,
    color: C.steel, align: "left", valign: "middle", margin: 0,
  });
}

// ----- Slide 1: Solid-navy cover -----
{
  const s = pres.addSlide();
  s.background = { color: C.visionNavy };
  addWordmark(s, "dark");

  s.addText("SNUBH Vision 2030".toUpperCase(), {
    x: 0.60, y: 0.67, w: 9.00, h: 0.55,
    fontFace: "Pretendard", bold: true, fontSize: 33,
    charSpacing: 0, lineSpacingMultiple: 1.10,
    color: C.skyLight, align: "left", valign: "top", margin: 0,
  });

  s.addText("AI Native 병원,\n지금이 변곡점.", {
    x: 0.60, y: 1.34, w: 9.00, h: 1.85,
    fontFace: "Pretendard", bold: true, fontSize: 60,
    charSpacing: -1, lineSpacingMultiple: 1.10,
    color: C.onDark, align: "left", valign: "top", margin: 0,
  });

  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.60, y: 4.24, w: 0.67, h: 0.04,
    fill: { color: C.skyLight }, line: { color: C.skyLight, width: 0 },
  });

  s.addText("2026.05.05\n정세영 · 분당서울대학교병원", {
    x: 0.60, y: 4.43, w: 9.00, h: 1.55,
    fontFace: "Pretendard Medium", fontSize: 16,
    charSpacing: 0, lineSpacingMultiple: 1.20,
    color: C.onDark, align: "left", valign: "top", margin: 0,
  });

  addPageNumber(s, 1, "dark");
}

// ----- Slide 2: Numbered section + body (slide-7 pattern) -----
{
  const s = pres.addSlide();
  s.background = { color: C.canvas };
  addWordmark(s, "light");

  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.38, y: 0.55, w: 8.66, h: 0.04,
    fill: { color: C.visionBlue }, line: { color: C.visionBlue, width: 0 },
  });

  s.addText("3. 추진 전략과 단계별 로드맵", {
    x: 0.38, y: 1.65, w: 12.50, h: 0.55,
    fontFace: "Pretendard SemiBold", fontSize: 20,
    charSpacing: 0, lineSpacingMultiple: 1.30,
    color: C.visionBlue, align: "left", valign: "middle", margin: 0,
  });

  const body = "분당서울대학교병원은 ‘교육·연구·진료를 통하여 인류가 건강하고 행복한 삶을 누릴 수 있도록 한다’는 설립이념 아래 눈부신 성장을 거듭하며 대한민국을 대표하는 국가중앙병원으로 국민 여러분께 인정받고 있습니다. AI Native 병원으로의 전환은 임상·연구·운영의 세 축에서 동시에 진행되며, 2026~2028년 1단계는 인프라 구축, 2029~2030년 2단계는 임상 통합, 2031년 이후 3단계는 외부 확장으로 설계됩니다.";
  s.addText(body, {
    x: 0.65, y: 2.22, w: 12.00, h: 4.30,
    fontFace: "Pretendard", fontSize: 14,
    charSpacing: 0, lineSpacingMultiple: 1.40,
    color: C.ink, align: "left", valign: "top", margin: 0,
  });

  addSourceLine(s, "출처: SNUBH AI Native 병원 추진 로드맵 (2026.05)");
  addPageNumber(s, 2);
}

// ----- Slide 3: Two-column vision statement -----
{
  const s = pres.addSlide();
  s.background = { color: C.canvas };
  addWordmark(s, "light");

  s.addText("VISION", {
    x: 0.38, y: 0.33, w: 8.00, h: 0.30,
    fontFace: "Pretendard SemiBold", fontSize: 12, charSpacing: 1,
    color: C.visionBlue, align: "left", valign: "middle", margin: 0,
  });
  s.addText("비전 디자인", {
    x: 0.38, y: 0.70, w: 8.00, h: 0.55,
    fontFace: "Pretendard SemiBold", fontSize: 30,
    charSpacing: -1, lineSpacingMultiple: 1.20,
    color: C.ink, align: "left", valign: "top", margin: 0,
  });

  // Left column
  s.addText("영문", {
    x: 1.55, y: 2.13, w: 5.10, h: 0.50,
    fontFace: "Pretendard SemiBold", fontSize: 20,
    color: C.visionBlue, align: "left", valign: "middle", margin: 0,
  });
  s.addText("Seoul National University Bundang Hospital provides patient-centered medical services with warm care and love, while delivering integrated multidisciplinary care to patients through a unified system.", {
    x: 1.55, y: 2.75, w: 5.10, h: 4.00,
    fontFace: "Pretendard", fontSize: 12,
    lineSpacingMultiple: 1.40,
    color: C.ink, align: "left", valign: "top", margin: 0,
  });

  // Right column
  s.addText("국문", {
    x: 8.43, y: 2.13, w: 5.10, h: 0.50,
    fontFace: "Pretendard SemiBold", fontSize: 20,
    color: C.visionBlue, align: "left", valign: "middle", margin: 0,
  });
  s.addText("마음을 담은 따뜻한 배려와 사랑으로 환자중심의 의료 서비스를 제공하는 동시에, 다학제간 통합진료 시스템으로 환자에게 최고의 의료를 제공하고 있습니다.", {
    x: 8.43, y: 2.75, w: 5.10, h: 4.00,
    fontFace: "Pretendard", fontSize: 12,
    lineSpacingMultiple: 1.40,
    color: C.ink, align: "left", valign: "top", margin: 0,
  });

  addPageNumber(s, 3);
}

// ----- Slide 4: Palette swatches -----
{
  const s = pres.addSlide();
  s.background = { color: C.canvas };
  addWordmark(s, "light");

  s.addText("메인 컬러", {
    x: 0.38, y: 0.33, w: 8.00, h: 0.55,
    fontFace: "Pretendard SemiBold", fontSize: 30,
    color: C.ink, align: "left", valign: "top", margin: 0,
  });

  const swatches = [
    { hex: "0047BA", label: "Royal Blue" },
    { hex: "48A1E1", label: "Sky Mid" },
    { hex: "8ABCE7", label: "Sky Light" },
    { hex: "001F63", label: "Deep Navy" },
    { hex: "C8E0F4", label: "Sky Tint" },
    { hex: "E6F1FA", label: "Sky Ice" },
  ];
  const swatchW = 1.56, swatchH = 1.59, gap = 0.13;
  const startX = 1.68, swatchY = 3.25;

  swatches.forEach((sw, i) => {
    const x = startX + i * (swatchW + gap);
    s.addShape(pres.shapes.RECTANGLE, {
      x, y: swatchY, w: swatchW, h: swatchH,
      fill: { color: sw.hex }, line: { color: sw.hex, width: 0 },
    });
    s.addText(`#${sw.hex}`, {
      x, y: swatchY + swatchH + 0.10, w: swatchW, h: 0.30,
      fontFace: "Pretendard SemiBold", fontSize: 10,
      color: C.ink, align: "center", valign: "top", margin: 0,
    });
    s.addText(sw.label, {
      x, y: swatchY + swatchH + 0.45, w: swatchW, h: 0.25,
      fontFace: "Pretendard", fontSize: 9,
      color: C.steel, align: "center", valign: "top", margin: 0,
    });
  });

  addPageNumber(s, 4);
}

// ----- Slide 5: Data table with blue header -----
{
  const s = pres.addSlide();
  s.background = { color: C.canvas };
  addWordmark(s, "light");

  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.38, y: 0.55, w: 8.66, h: 0.04,
    fill: { color: C.visionBlue }, line: { color: C.visionBlue, width: 0 },
  });

  s.addText("4. AI Native 병원 단계별 KPI", {
    x: 0.38, y: 1.65, w: 12.50, h: 0.55,
    fontFace: "Pretendard SemiBold", fontSize: 20,
    color: C.visionBlue, align: "left", valign: "middle", margin: 0,
  });

  // Table
  const tx = 0.38, tw = 12.50;
  const colW = [3.10, 3.10, 3.10, 3.20];
  const ty = 2.55;
  const headerH = 0.40, rowH = 0.50;

  // header row
  s.addShape(pres.shapes.RECTANGLE, {
    x: tx, y: ty, w: tw, h: headerH,
    fill: { color: C.visionBlue }, line: { color: C.visionBlue, width: 0 },
  });
  const headers = ["단계", "기간", "주요 목표", "성과 지표"];
  let cx = tx;
  headers.forEach((h, i) => {
    s.addText(h, {
      x: cx + 0.10, y: ty, w: colW[i] - 0.20, h: headerH,
      fontFace: "Pretendard SemiBold", fontSize: 12, color: C.onDark,
      valign: "middle", align: "left",
    });
    cx += colW[i];
  });

  const rows = [
    ["1단계", "2026 ~ 2028", "AI 인프라 구축", "데이터 통합률 95%"],
    ["2단계", "2029 ~ 2030", "임상 의사결정 통합", "AI 활용 진료 70%"],
    ["3단계", "2031 ~", "외부 확장·표준화", "권역 25개 병원 확산"],
  ];
  let ry = ty + headerH;
  rows.forEach((row, idx) => {
    const bg = idx % 2 === 0 ? C.canvas : C.skyIce;
    s.addShape(pres.shapes.RECTANGLE, {
      x: tx, y: ry, w: tw, h: rowH,
      fill: { color: bg }, line: { color: bg, width: 0 },
    });
    let cx2 = tx;
    row.forEach((cell, i) => {
      s.addText(cell, {
        x: cx2 + 0.10, y: ry, w: colW[i] - 0.20, h: rowH,
        fontFace: "Pretendard", fontSize: 12, color: C.ink,
        valign: "middle", align: "left",
      });
      cx2 += colW[i];
    });
    s.addShape("line", {
      x: tx, y: ry + rowH, w: tw, h: 0,
      line: { color: C.hairline, width: 0.5 },
    });
    ry += rowH;
  });

  addSourceLine(s, "출처: SNUBH AI Native 병원 KPI 설계안 (2026.05)");
  addPageNumber(s, 5);
}

// ----- Slide 6: Closing thanks -----
{
  const s = pres.addSlide();
  s.background = { color: C.visionNavy };
  addWordmark(s, "dark");

  s.addText("감사합니다.", {
    x: 0.60, y: 3.00, w: 12.13, h: 1.10,
    fontFace: "Pretendard SemiBold", fontSize: 44,
    charSpacing: -1, lineSpacingMultiple: 1.10,
    color: C.onDark, align: "center", valign: "middle", margin: 0,
  });

  s.addShape(pres.shapes.RECTANGLE, {
    x: 6.17, y: 4.10, w: 1.00, h: 0.04,
    fill: { color: C.skyLight }, line: { color: C.skyLight, width: 0 },
  });

  s.addText("정세영 · 분당서울대학교병원", {
    x: 0.60, y: 4.40, w: 12.13, h: 0.40,
    fontFace: "Pretendard Medium", fontSize: 14,
    color: C.onDarkMuted, align: "center", valign: "middle", margin: 0,
  });

  addPageNumber(s, 6, "dark");
}

const OUT = path.join(__dirname, "snubh-vision-smoketest.pptx");
pres.writeFile({ fileName: OUT }).then((f) => console.log("WROTE:", f));
