// usage: node build_docx.js <data.js> <out.docx>
const fs = require("fs");
const path = require("path");
const D = require(path.resolve(process.argv[2]));
const out = process.argv[3];
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, ShadingType,
  HeadingLevel, AlignmentType, PageBreak, BorderStyle } = require("docx");

const F = "맑은 고딕";
const stars = (n) => "★".repeat(n) + "☆".repeat(3 - n);
const P = (text, o = {}) => new Paragraph({ spacing: { line: 360, after: 80 }, ...o.p,
  children: [new TextRun({ text, font: F, size: o.size || 22, bold: o.bold, color: o.color })] });
const KV = (k, v) => new Paragraph({ spacing: { line: 300, after: 40 },
  children: [new TextRun({ text: k + " ", font: F, size: 20, bold: true, color: "1E3A5F" }), new TextRun({ text: v, font: F, size: 20 })] });

const W = 9026;
function table(headers, rows, widths) {
  const cell = (t, i, head) => new TableCell({ width: { size: widths[i], type: WidthType.DXA },
    shading: head ? { type: ShadingType.CLEAR, fill: "1E3A5F", color: "auto" } : undefined,
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    children: [new Paragraph({ children: [new TextRun({ text: String(t), font: F, size: 20, bold: head, color: head ? "FFFFFF" : undefined })] })] });
  return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: widths,
    rows: [new TableRow({ tableHeader: true, children: headers.map((h, i) => cell(h, i, true)) }),
      ...rows.map(r => new TableRow({ children: r.map((t, i) => cell(t, i, false)) }))] });
}

const ch = [];
// 표지
ch.push(P("", { p: { spacing: { before: 3000 } } }));
ch.push(new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "교통기술사 일일 예상문제 50선", font: F, size: 48, bold: true, color: "1E3A5F" })] }));
ch.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 400 }, children: [new TextRun({ text: D.date, font: F, size: 32 })] }));
ch.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 300 }, children: [new TextRun({ text: "기출분석 × 정책동향 × 첨단모빌리티 × 미디어이슈", font: F, size: 24, italics: true })] }));
ch.push(new Paragraph({ children: [new PageBreak()] }));

// 근거 분석
ch.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("출제 근거 분석 요약")] }));
ch.push(table(["구분", "반영 내용", "문항"], D.basis, [1800, 5926, 1300]));
ch.push(P(""));
const cnt = (f) => D.q.filter(f).length;
ch.push(table(["유형/난이도", "문항 수"], [
  ["서술형", cnt(x => x.t === "서술형")], ["비교·분석형", cnt(x => x.t === "비교·분석형")],
  ["계산·수식형", cnt(x => x.t === "계산·수식형")], ["사례적용형", cnt(x => x.t === "사례적용형")],
  ["★☆☆ 기본", cnt(x => x.d === 1)], ["★★☆ 중급", cnt(x => x.d === 2)], ["★★★ 심화", cnt(x => x.d === 3)],
], [5000, 4026]));

for (const c of Object.keys(D.cats)) {
  ch.push(new Paragraph({ children: [new PageBreak()] }));
  ch.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(`[카테고리 ${c}] ${D.cats[c]} (5문항)`)] }));
  for (const x of D.q.filter(q => q.c === c)) {
    ch.push(new Paragraph({ heading: HeadingLevel.HEADING_2, border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "1E3A5F", space: 2 } },
      children: [new TextRun(`[${x.id}] ${stars(x.d)}  ${D.cats[c]} | ${x.t}`)] }));
    ch.push(P(x.q));
    ch.push(KV("핵심 키워드:", x.kw)); ch.push(KV("참고법규:", x.law)); ch.push(KV("해외기준:", x.intl)); ch.push(KV("출제 근거:", x.basis));
    ch.push(P(""));
  }
}

ch.push(new Paragraph({ children: [new PageBreak()] }));
ch.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("오늘의 학습 가이드")] }));
for (const l of D.guide) ch.push(P(l));
ch.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("핵심 참고문헌·출처")] }));
for (const l of D.refs) ch.push(P(l, { size: 20 }));

const doc = new Document({
  styles: { default: { document: { run: { font: F, size: 22 } },
    heading1: { run: { font: F, size: 32, bold: true, color: "1E3A5F" }, paragraph: { spacing: { before: 240, after: 160 }, keepNext: true } },
    heading2: { run: { font: F, size: 26, bold: true }, paragraph: { spacing: { before: 200, after: 100 }, keepNext: true } } } },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } }, children: ch }],
});
Packer.toBuffer(doc).then(b => { fs.writeFileSync(out, b); console.log("wrote", out); });
