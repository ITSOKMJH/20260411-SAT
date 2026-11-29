// usage: node generate.js data/YYYYMMDD.js
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, Table, TableRow, TableCell,
  WidthType, ShadingType, AlignmentType, PageBreak, BorderStyle,
} = require("docx");

const D = require(path.resolve(process.argv[2]));
const ymd = D.date.replace(/-/g, "");
const outDir = path.join(__dirname, "output");
fs.mkdirSync(outDir, { recursive: true });
const star = (d) => "★".repeat(d) + "☆".repeat(3 - d);
const FONT = "맑은 고딕";
const W = 9026; // A4 content width

const p = (text, o = {}) => new Paragraph({ spacing: { line: 360, after: 80 }, ...o.para, children: [new TextRun({ text, font: FONT, size: o.size || 22, bold: o.bold, color: o.color })] });
const cell = (text, w, head) => new TableCell({
  width: { size: w, type: WidthType.DXA },
  shading: head ? { type: ShadingType.CLEAR, color: "auto", fill: "1E3A5F" } : undefined,
  margins: { top: 60, bottom: 60, left: 100, right: 100 },
  children: [new Paragraph({ children: [new TextRun({ text: String(text), font: FONT, size: 20, bold: head, color: head ? "FFFFFF" : undefined })] })],
});
const table = (cols, rows) => new Table({
  width: { size: W, type: WidthType.DXA }, columnWidths: cols,
  rows: rows.map((r, i) => new TableRow({ tableHeader: i === 0, children: r.map((c, j) => cell(c, cols[j], i === 0)) })),
});
const brk = () => new Paragraph({ children: [new PageBreak()] });

const all = D.categories.flatMap((c) => c.qs.map((q, i) => ({ ...q, id: `${c.code}-${i + 1}`, cat: c.name })));
const count = (f) => all.filter(f).length;
const byD = (d) => all.filter((q) => q.d === d).map((q) => q.id).join(", ");

// ---------- DOCX ----------
const body = [];
body.push(new Paragraph({ spacing: { before: 3000 }, alignment: AlignmentType.CENTER, children: [new TextRun({ text: "교통기술사 일일 예상문제 50선", font: FONT, size: 48, bold: true, color: "1E3A5F" })] }));
body.push(p(D.dateKo, { size: 32, para: { alignment: AlignmentType.CENTER } }));
body.push(p("기출분석 × 정책동향 × 첨단모빌리티 × 미디어이슈", { size: 26, para: { alignment: AlignmentType.CENTER } }));
body.push(p(D.dday, { size: 22, para: { alignment: AlignmentType.CENTER } }));
body.push(brk());

body.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("출제 근거 분석 요약")] }));
body.push(table([1800, 5926, 1300], [["구분", "반영 내용", "문항"], ...D.analysis.map((a) => [a[0], a[1], a[2] + "문항"])]));
body.push(p(""));
body.push(table([3000, 3013, 3013], [
  ["유형", "난이도", "문항 수"],
  [`서술형 ${count((q) => q.t === "서술형")} / 비교·분석형 ${count((q) => q.t === "비교·분석형")}`, `★☆☆ ${count((q) => q.d === 1)}`, "총 50문항"],
  [`계산·수식형 ${count((q) => q.t === "계산·수식형")} / 사례적용형 ${count((q) => q.t === "사례적용형")}`, `★★☆ ${count((q) => q.d === 2)} / ★★★ ${count((q) => q.d === 3)}`, "10개 카테고리 × 5"],
]));

for (const c of D.categories) {
  body.push(brk());
  body.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(`[카테고리 ${c.code}] ${c.name} (5문항)`)] }));
  c.qs.forEach((q, i) => {
    body.push(new Paragraph({ heading: HeadingLevel.HEADING_2, border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "1E3A5F", space: 2 } }, children: [new TextRun(`[${c.code}-${i + 1}] ${star(q.d)}  ${c.name} | ${q.t}`)] }));
    body.push(p(q.q));
    body.push(p(`📌 핵심 키워드: ${q.kw}`, { size: 20 }));
    body.push(p(`📎 참고법규: ${q.law}`, { size: 20 }));
    body.push(p(`🌐 해외기준: ${q.intl}`, { size: 20 }));
    body.push(p(`⭐ 출제 근거: ${q.basis}`, { size: 20, color: "1E3A5F" }));
  });
}

body.push(brk());
body.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("오늘의 학습 가이드")] }));
body.push(p(`✅ 필수 정복 (★☆☆): ${byD(1)} → 개념 암기 우선`));
body.push(p(`⚡ 집중 학습 (★★☆): ${byD(2)} → 비교표 작성 연습`));
body.push(p(`🚀 심화 도전 (★★★): ${byD(3)} → 창의적 제안 연습`));
body.push(p("💡 오늘의 핵심 암기 포인트", { bold: true }));
D.memo.forEach((m, i) => body.push(p(`${i + 1}. ${m}`)));
body.push(p(`📅 내일 예고: ${D.tomorrow}`));
body.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("핵심 참고문헌")] }));
D.refs.forEach((r, i) => body.push(p(`[${i + 1}] ${r}`, { size: 20 })));
body.push(p("※ '(가상 수치 적용)' 문항의 수치는 학습용 가정값임. 시험 일정은 Q-Net 공고로 확인.", { size: 18 }));

const doc = new Document({
  styles: {
    default: { document: { run: { font: FONT, size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 32, bold: true, color: "1E3A5F" }, paragraph: { spacing: { before: 240, after: 160 }, keepNext: true, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 26, bold: true }, paragraph: { spacing: { before: 280, after: 100 }, keepNext: true, outlineLevel: 1 } },
    ],
  },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } }, children: body }],
});
const docxPath = path.join(outDir, `교통기술사_일일예상문제_${ymd}.docx`);
Packer.toBuffer(doc).then((b) => { fs.writeFileSync(docxPath, b); console.log(docxPath); });

// ---------- Markdown ----------
const L = [];
L.push(`# 📅 ${D.dateKo} 교통기술사 일일 예상문제 50선`, "", `생성 기준: 기출분석 + 정책동향 + 첨단모빌리티 + 미디어이슈  `, `시험까지: ${D.dday}`, "");
for (const c of D.categories) {
  L.push(`## [${c.code}] ${c.name}`, "");
  c.qs.forEach((q, i) => {
    L.push(`### [${c.code}-${i + 1}] ${star(q.d)} ${c.name} | ${q.t}`, "", q.q, "",
      `- 📌 핵심 키워드: ${q.kw}`, `- 📎 참고법규: ${q.law}`, `- 🌐 해외기준: ${q.intl}`, `- ⭐ 출제 근거: ${q.basis}`, "");
  });
}
L.push("## 📊 오늘의 출제 근거 분석", "", "| 구분 | 반영 내용 | 문항 |", "|---|---|---|", ...D.analysis.map((a) => `| ${a[0]} | ${a[1]} | ${a[2]} |`), "");
L.push("## 📚 오늘의 학습 전략", "", `- ✅ 필수 정복 (★☆☆): ${byD(1)}`, `- ⚡ 집중 학습 (★★☆): ${byD(2)}`, `- 🚀 심화 도전 (★★★): ${byD(3)}`, "", "**💡 핵심 암기 포인트**", "", ...D.memo.map((m, i) => `${i + 1}. ${m}`), "", `**📅 내일 예고:** ${D.tomorrow}`, "");
L.push("## 참고문헌", "", ...D.refs.map((r, i) => `${i + 1}. ${r}`), "", "## 출처(웹)", "", ...D.sources.map((s) => `- ${s}`), "");
fs.writeFileSync(path.join(outDir, `교통기술사_일일예상문제_${ymd}.md`), L.join("\n"));
console.log(`types: 서술 ${count((q) => q.t === "서술형")}, 비교 ${count((q) => q.t === "비교·분석형")}, 계산 ${count((q) => q.t === "계산·수식형")}, 사례 ${count((q) => q.t === "사례적용형")} | 난이도 ${count((q) => q.d === 1)}/${count((q) => q.d === 2)}/${count((q) => q.d === 3)} | total ${all.length}`);
