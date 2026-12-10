// usage: node build.js data/YYYYMMDD.js  → 교통기술사_일일예상문제_YYYYMMDD.{md,docx}
const path = require("path");
const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, Table, TableRow, TableCell,
  WidthType, ShadingType, AlignmentType, BorderStyle, PageBreak,
} = require("docx");

const D = require(path.resolve(process.argv[2]));
const stamp = D.date.replace(/-/g, "");
const outBase = path.join(__dirname, `교통기술사_일일예상문제_${stamp}`);
const star = (n) => "★".repeat(n) + "☆".repeat(3 - n);
const FONT = "맑은 고딕";

// ---------- checks ----------
const count = (f) => D.questions.reduce((m, q) => ((m[f(q)] = (m[f(q)] || 0) + 1), m), {});
const tyCnt = count((q) => q.ty), lvCnt = count((q) => q.lv);
if (D.questions.length !== 50) throw new Error("need 50 questions");
console.log("types", tyCnt, "levels", lvCnt);

// ---------- Markdown ----------
const line = "━".repeat(40);
let md = `# 📅 ${D.dateKo} 교통기술사 일일 예상문제 50선\n\n생성 기준: 기출분석 + 정책동향 + 첨단모빌리티 + 미디어이슈  \n시험까지: ${D.dday}\n\n`;
for (const c of Object.keys(D.cats)) {
  md += `## [${c}] ${D.cats[c]}\n\n`;
  for (const q of D.questions.filter((x) => x.id.startsWith(c))) {
    md += `${line}\n**[${q.id}] ${star(q.lv)} ${D.cats[c]} | ${q.ty}**\n\n${q.q}\n\n` +
      `- 📌 핵심 키워드: ${q.kw}\n- 📎 참고법규: ${q.law}\n- 🌐 해외기준: ${q.intl}\n- ⭐ 출제 근거: ${q.basis}\n` + (q.sol ? `- ✏️ 풀이 요지: ${q.sol}\n` : "") + `\n`;
  }
}
md += `## 📊 오늘의 출제 근거 분석\n\n| 구분 | 내용 | 문항 |\n|---|---|---|\n` +
  D.analysis.map((a) => `| ${a[0]} | ${a[1]} | ${a[2]} |`).join("\n") +
  `\n\n유형: ${Object.entries(tyCnt).map(([k, v]) => `${k} ${v}`).join(" · ")}  \n난이도: ★☆☆ ${lvCnt[1]} · ★★☆ ${lvCnt[2]} · ★★★ ${lvCnt[3]}\n\n`;
const ids = (lv) => D.questions.filter((q) => q.lv === lv).map((q) => q.id).join(", ");
md += `## 📚 오늘의 학습 전략\n\n- ✅ 필수 정복 (★☆☆): ${ids(1)} → 개념 암기 우선\n- ⚡ 집중 학습 (★★☆): ${ids(2)} → 비교표 작성 연습\n- 🚀 심화 도전 (★★★): ${ids(3)} → 창의적 제안 연습\n\n` +
  `**💡 오늘의 핵심 암기 포인트**\n\n${D.memo.map((m, i) => `${i + 1}. ${m}`).join("\n")}\n\n**📅 내일 예고 주제:** ${D.tomorrow}\n\n` +
  `## 핵심 참고문헌\n\n${D.refs.map((r) => `- ${r}`).join("\n")}\n\n## 동향 조사 출처\n\n${D.sources.map((s) => `- [${s[0]}](${s[1]})`).join("\n")}\n`;
fs.writeFileSync(outBase + ".md", md);

// ---------- DOCX ----------
const P = (text, o = {}) => new Paragraph({ ...o, children: [new TextRun({ text, ...(o.run || {}) })] });
const TW = 9026;
const border = { style: BorderStyle.SINGLE, size: 4, color: "9AA5B1" };
const borders = { top: border, bottom: border, left: border, right: border };
const cell = (text, w, head) => new TableCell({
  width: { size: w, type: WidthType.DXA }, borders,
  shading: head ? { type: ShadingType.CLEAR, fill: "1E3A5F", color: "auto" } : undefined,
  margins: { top: 60, bottom: 60, left: 100, right: 100 },
  children: [new Paragraph({ spacing: { line: 276 }, children: [new TextRun({ text: String(text), bold: !!head, color: head ? "FFFFFF" : undefined, size: 20 })] })],
});
const table = (widths, head, rows) => new Table({
  width: { size: TW, type: WidthType.DXA }, columnWidths: widths,
  rows: [new TableRow({ tableHeader: true, children: head.map((h, i) => cell(h, widths[i], true)) }),
    ...rows.map((r) => new TableRow({ children: r.map((v, i) => cell(v, widths[i])) }))],
});

const body = [];
// cover
body.push(new Paragraph({ spacing: { before: 3600 }, alignment: AlignmentType.CENTER, children: [new TextRun({ text: "교통기술사 일일 예상문제 50선", bold: true, size: 48, color: "1E3A5F" })] }));
body.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 400 }, children: [new TextRun({ text: D.dateKo, size: 32 })] }));
body.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 400 }, children: [new TextRun({ text: "“기출분석 × 정책동향 × 첨단모빌리티”", italics: true, size: 26 })] }));
body.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 200 }, children: [new TextRun({ text: D.dday, size: 22, color: "555555" })] }));
body.push(new Paragraph({ children: [new PageBreak()] }));
// analysis
body.push(new Paragraph({ heading: HeadingLevel.HEADING_1, text: "출제 근거 분석 요약" }));
body.push(table([1600, 6226, 1200], ["구분", "내용", "문항"], D.analysis));
body.push(P(`유형: ${Object.entries(tyCnt).map(([k, v]) => `${k} ${v}`).join(" · ")}   /   난이도: ★☆☆ ${lvCnt[1]} · ★★☆ ${lvCnt[2]} · ★★★ ${lvCnt[3]}`, { spacing: { before: 200 } }));
body.push(table([1000, 3013, 2500, 2513], ["카테고리", "영역", "문항", "비고"],
  Object.entries(D.cats).map(([c, n]) => [c, n, "5", D.questions.filter((q) => q.id.startsWith(c)).map((q) => star(q.lv)).join(" ")])));
// questions
for (const c of Object.keys(D.cats)) {
  body.push(new Paragraph({ children: [new PageBreak()] }));
  body.push(new Paragraph({ heading: HeadingLevel.HEADING_1, text: `[카테고리 ${c}] ${D.cats[c]} (5문항)` }));
  for (const q of D.questions.filter((x) => x.id.startsWith(c))) {
    body.push(new Paragraph({ heading: HeadingLevel.HEADING_2, border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "1E3A5F", space: 2 } },
      children: [new TextRun(`[${q.id}] ${star(q.lv)}  ${q.ty}`)] }));
    body.push(P(q.q, { run: { bold: true } }));
    for (const [k, v] of [["📌 핵심 키워드", q.kw], ["📎 참고법규", q.law], ["🌐 해외기준", q.intl], ["⭐ 출제 근거", q.basis], ...(q.sol ? [["✏️ 풀이 요지", q.sol]] : [])])
      body.push(new Paragraph({ indent: { left: 360 }, spacing: { line: 300 }, children: [new TextRun({ text: `${k}: `, bold: true, size: 20 }), new TextRun({ text: v, size: 20 })] }));
  }
}
// guide
body.push(new Paragraph({ children: [new PageBreak()] }));
body.push(new Paragraph({ heading: HeadingLevel.HEADING_1, text: "오늘의 학습 가이드" }));
body.push(P(`✅ 필수 정복 (★☆☆): ${ids(1)} → 개념 암기 우선`));
body.push(P(`⚡ 집중 학습 (★★☆): ${ids(2)} → 비교표 작성 연습`));
body.push(P(`🚀 심화 도전 (★★★): ${ids(3)} → 창의적 제안 연습`));
body.push(new Paragraph({ heading: HeadingLevel.HEADING_2, text: "💡 오늘의 핵심 암기 포인트" }));
D.memo.forEach((m, i) => body.push(P(`${i + 1}. ${m}`)));
body.push(new Paragraph({ heading: HeadingLevel.HEADING_2, text: "📅 내일 예고 주제" }));
body.push(P(D.tomorrow));
body.push(new Paragraph({ heading: HeadingLevel.HEADING_1, text: "핵심 참고문헌" }));
D.refs.forEach((r) => body.push(P(`• ${r}`)));
body.push(new Paragraph({ heading: HeadingLevel.HEADING_2, text: "동향 조사 출처" }));
D.sources.forEach((s) => body.push(P(`• ${s[0]} — ${s[1]}`, { run: { size: 18 } })));

const doc = new Document({
  styles: {
    default: { document: { run: { font: FONT, size: 22 }, paragraph: { spacing: { line: 360 } } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 32, bold: true, color: "1E3A5F" }, paragraph: { spacing: { before: 240, after: 160 }, keepNext: true, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 26, bold: true }, paragraph: { spacing: { before: 280, after: 100 }, keepNext: true, outlineLevel: 1 } },
    ],
  },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } }, children: body }],
});
Packer.toBuffer(doc).then((b) => { fs.writeFileSync(outBase + ".docx", b); console.log("wrote", outBase + ".{md,docx}"); });
