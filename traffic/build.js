// usage: node traffic/build.js traffic/2026-12-04/questions.js
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, Table, TableRow, TableCell,
  WidthType, ShadingType, AlignmentType, PageBreak, BorderStyle,
} = require("docx");

const src = path.resolve(process.argv[2]);
const data = require(src);
const outDir = path.dirname(src);
const ymd = data.date.replace(/-/g, "");
const [Y, M, D] = data.date.split("-");
const stars = (d) => "★".repeat(d) + "☆".repeat(3 - d);
const FONT = "맑은 고딕";

const all = data.categories.flatMap((c) => c.qs.map((q, i) => ({ ...q, id: `${c.code}-${i + 1}`, cat: c.name })));
const count = (f) => all.filter(f).length;
const ids = (f) => all.filter(f).map((q) => q.id).join(", ");
const hasAny = (q, words) => words.some((w) => (q.basis + q.q).includes(w));
const stat = {
  기출: count((q) => q.basis.includes("기출")),
  정책: count((q) => hasAny(q, ["국토부", "정책", "예산", "로드맵", "업무계획", "계획"])),
  첨단: count((q) => hasAny(q, ["자율주행", "UAM", "C-ITS", "V2X"])),
  미디어: count((q) => q.basis.includes("미디어")),
  신규: count((q) => hasAny(q, ["AI", "탄소중립", "스마트시티", "디지털트윈", "로봇"])),
};

// ---------- Markdown ----------
const md = [];
md.push(`# 📅 ${Y}년 ${+M}월 ${+D}일 교통기술사 일일 예상문제 50선`, "",
  "생성 기준: 기출분석(110~138회) + 정책동향 + 첨단모빌리티 + 미디어이슈", "");
for (const c of data.categories) {
  md.push(`## [${c.code}] ${c.name}`, "");
  c.qs.forEach((q, i) => {
    md.push(`### [${c.code}-${i + 1}] ${stars(q.d)} ${c.name} | ${q.t}`, "", q.q, "",
      `- 📌 핵심 키워드: ${q.kw}`, `- 📎 참고법규: ${q.law}`, `- 🌐 해외기준: ${q.intl}`, `- ⭐ 출제 근거: ${q.basis}`, "");
  });
}
md.push("## 📊 오늘의 출제 근거 분석", "",
  `- 【기출 반영】 최근 10개년 고빈도 주제 → ${stat.기출}문항`,
  `- 【정책 반영】 국토부 2027 예산안·2030 모빌리티 혁신성장 로드맵·Neo K-UAM GC → ${stat.정책}문항`,
  `- 【첨단기술】 자율주행·UAM·C-ITS → ${stat.첨단}문항`,
  `- 【미디어이슈】 GTX-A 삼성역, 고령운전, PM, 싱크홀 등 → ${stat.미디어}문항`,
  `- 【신규 트렌드】 AI 융합·탄소중립·스마트시티·로봇 → ${stat.신규}문항`, "",
  "## 📚 오늘의 학습 전략", "",
  `- ✅ 필수 정복 (★☆☆): ${ids((q) => q.d === 1)}`,
  `- ⚡ 집중 학습 (★★☆): ${ids((q) => q.d === 2)}`,
  `- 🚀 심화 도전 (★★★): ${ids((q) => q.d === 3)}`, "",
  "### 💡 오늘의 핵심 암기 포인트", "", ...data.keyPoints.map((k, i) => `${i + 1}. ${k}`), "",
  `### 📅 내일 예고 주제`, "", `→ ${data.tomorrow}`, "");
fs.writeFileSync(path.join(outDir, `교통기술사_일일예상문제_${ymd}.md`), md.join("\n"));

// ---------- DOCX ----------
const P = (text, opt = {}) => new Paragraph({ ...opt, children: [new TextRun({ text, font: FONT, ...(opt.run || {}) })] });
const border = { style: BorderStyle.SINGLE, size: 4, color: "999999" };
const borders = { top: border, bottom: border, left: border, right: border };
const W = 9026;
function table(header, rows, widths) {
  const cell = (t, w, head) => new TableCell({
    borders, width: { size: w, type: WidthType.DXA },
    shading: head ? { type: ShadingType.CLEAR, fill: "1E3A5F", color: "auto" } : undefined,
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    children: [new Paragraph({ spacing: { line: 276 }, children: [new TextRun({ text: String(t), font: FONT, size: 20, bold: head, color: head ? "FFFFFF" : undefined })] })],
  });
  return new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: widths,
    rows: [new TableRow({ tableHeader: true, children: header.map((h, i) => cell(h, widths[i], true)) }),
      ...rows.map((r) => new TableRow({ children: r.map((t, i) => cell(t, widths[i], false)) }))],
  });
}
const kv = (k, v) => new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: k + " ", font: FONT, bold: true, size: 20 }), new TextRun({ text: v, font: FONT, size: 20 })] });

const body = [];
body.push(new Paragraph({ spacing: { before: 3000 } }),
  P("교통기술사 일일 예상문제 50선", { heading: HeadingLevel.TITLE, alignment: AlignmentType.CENTER }),
  P(`${Y}년 ${+M}월 ${+D}일`, { alignment: AlignmentType.CENTER, run: { size: 32 } }),
  P("“기출분석 × 정책동향 × 첨단모빌리티”", { alignment: AlignmentType.CENTER, run: { size: 26, italics: true, color: "1E3A5F" } }),
  new Paragraph({ children: [new PageBreak()] }),
  P("출제 근거 분석 요약", { heading: HeadingLevel.HEADING_1 }),
  table(["구분", "반영 내용", "문항 수"], [
    ["기출 반영", "최근 10개년 고빈도 주제(Webster, 4단계, SAE 레벨, B/C 등)", stat.기출],
    ["정책 반영", "2027 국토부 예산안(69조), 2030 모빌리티 혁신성장 로드맵, Neo K-UAM GC", stat.정책],
    ["첨단기술", "자율주행·UAM·C-ITS", stat.첨단],
    ["미디어 이슈", "GTX-A 삼성역, 고령운전, PM, 싱크홀, 2차사고 등", stat.미디어],
    ["신규 트렌드", "AI 융합·탄소중립·스마트시티·로봇", stat.신규],
  ], [1800, 6026, 1200]),
  P("※ 한 문항이 여러 근거에 중복 집계될 수 있음", { run: { size: 18, color: "666666" } }),
  new Paragraph({ spacing: { after: 120 } }),
  table(["카테고리", "서술", "비교", "계산", "사례", "★1", "★2", "★3"],
    data.categories.map((c) => [`${c.code} ${c.name}`,
      ...["서술형", "비교·분석형", "계산·수식형", "사례적용형"].map((t) => c.qs.filter((q) => q.t === t).length),
      ...[1, 2, 3].map((d) => c.qs.filter((q) => q.d === d).length)]),
    [2826, 900, 900, 900, 900, 800, 800, 1000]));

for (const c of data.categories) {
  body.push(new Paragraph({ children: [new PageBreak()] }), P(`[카테고리 ${c.code}] ${c.name} (5문항)`, { heading: HeadingLevel.HEADING_1 }));
  c.qs.forEach((q, i) => {
    body.push(P(`${c.code}-${i + 1}  ${stars(q.d)}  ${q.t}`, { heading: HeadingLevel.HEADING_2 }),
      P(q.q, { spacing: { after: 100 } }),
      kv("📌 핵심 키워드:", q.kw), kv("📎 참고법규:", q.law), kv("🌐 해외기준:", q.intl), kv("⭐ 출제 근거:", q.basis));
  });
}
body.push(new Paragraph({ children: [new PageBreak()] }), P("오늘의 학습 가이드", { heading: HeadingLevel.HEADING_1 }),
  table(["단계", "문항", "학습 방법"], [
    ["필수 정복 ★☆☆", ids((q) => q.d === 1), "개념·정의·수식 암기 우선"],
    ["집중 학습 ★★☆", ids((q) => q.d === 2), "비교표·절차도 작성 연습"],
    ["심화 도전 ★★★", ids((q) => q.d === 3), "최신 동향 + 창의적 제안 연습"],
  ], [1800, 4426, 2800]),
  P("핵심 암기 포인트", { heading: HeadingLevel.HEADING_2 }),
  ...data.keyPoints.map((k, i) => P(`${i + 1}. ${k}`)),
  P("내일 예고 주제", { heading: HeadingLevel.HEADING_2 }), P(`→ ${data.tomorrow}`),
  P("핵심 참고문헌", { heading: HeadingLevel.HEADING_1 }),
  ...["국토교통부, 도로용량편람(2023)", "국토교통부, 교통시설 투자평가지침 제7판", "국토교통부, 2030 모빌리티 혁신성장 로드맵(2026)",
    "국토교통부, Neo K-UAM 그랜드챌린지 추진계획(2026.11)", "국토교통부, 2027년 예산안(2026.9) 및 국회 국토위 수정 의결(2026.11)",
    "TRB, Highway Capacity Manual 7th Ed.(2022)", "AASHTO, Highway Safety Manual 2nd Ed.", "SAE J3016 (2021)", "ITE, Traffic Signal Timing Manual 2nd Ed."].map((r) => P("· " + r)));

const H = (size) => ({ run: { font: FONT, size, bold: true, color: "1E3A5F" } });
const doc = new Document({
  styles: {
    default: { document: { run: { font: FONT, size: 22 }, paragraph: { spacing: { line: 360 } } } },
    paragraphStyles: [
      { id: "Title", name: "Title", basedOn: "Normal", run: { font: FONT, size: 44, bold: true, color: "1E3A5F" }, paragraph: { spacing: { before: 240, after: 240 }, keepNext: true } },
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true, ...H(32), paragraph: { spacing: { before: 240, after: 160 }, keepNext: true, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true, ...H(26), paragraph: { spacing: { before: 240, after: 80 }, keepNext: true, outlineLevel: 1 } },
    ],
  },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } }, children: body }],
});
Packer.toBuffer(doc).then((b) => {
  const f = path.join(outDir, `교통기술사_일일예상문제_${ymd}.docx`);
  fs.writeFileSync(f, b);
  console.log("wrote", f, "questions:", all.length, stat,
    "types:", ["서술형", "비교·분석형", "계산·수식형", "사례적용형"].map((t) => count((q) => q.t === t)),
    "diff:", [1, 2, 3].map((d) => count((q) => q.d === d)));
});
