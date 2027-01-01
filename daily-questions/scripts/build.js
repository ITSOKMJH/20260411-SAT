// 사용법: node build.js <data.js> <outDir>
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, Table, TableRow,
  TableCell, WidthType, ShadingType, PageBreak, BorderStyle, LevelFormat,
} = require("docx");

const data = require(path.resolve(process.argv[2]));
const outDir = path.resolve(process.argv[3]);
const ymd = data.date.replace(/-/g, "");
const FONT = "맑은 고딕";
const stars = (d) => "★".repeat(d) + "☆".repeat(3 - d);

// 검증: 유형·난이도 배분
const all = data.categories.flatMap((c) => c.qs.map((q, i) => ({ ...q, id: `${c.code}-${i + 1}`, cat: c.name })));
const count = (f) => all.reduce((m, q) => ((m[f(q)] = (m[f(q)] || 0) + 1), m), {});
const types = count((q) => q.t), diffs = count((q) => q.d);
console.log("총", all.length, types, diffs);
if (all.length !== 50) throw new Error("문항 수 오류");

const p = (text, opts = {}) => new Paragraph({ spacing: { line: 360, after: 80 }, ...opts,
  children: [new TextRun({ text, font: FONT, size: 22, ...(opts.run || {}) })] });
const kv = (k, v) => new Paragraph({ spacing: { line: 300, after: 40 }, indent: { left: 240 },
  children: [new TextRun({ text: k + " ", font: FONT, size: 20, bold: true, color: "1E3A5F" }),
             new TextRun({ text: v, font: FONT, size: 20 })] });
const border = { style: BorderStyle.SINGLE, size: 4, color: "9AA5B1" };
const borders = { top: border, bottom: border, left: border, right: border };
const cell = (text, w, head = false) => new TableCell({
  width: { size: w, type: WidthType.DXA }, borders,
  shading: head ? { type: ShadingType.CLEAR, color: "auto", fill: "1E3A5F" } : undefined,
  margins: { top: 60, bottom: 60, left: 100, right: 100 },
  children: [new Paragraph({ children: [new TextRun({ text: String(text), font: FONT, size: 20, bold: head, color: head ? "FFFFFF" : "000000" })] })],
});
const table = (widths, rows) => new Table({
  width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA }, columnWidths: widths,
  rows: rows.map((r, i) => new TableRow({ tableHeader: i === 0, children: r.map((t, j) => cell(t, widths[j], i === 0)) })),
});

const children = [];
// 표지
children.push(new Paragraph({ spacing: { before: 3000 }, children: [] }));
children.push(new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "교통기술사 일일 예상문제 50선", font: FONT, size: 48, bold: true, color: "1E3A5F" })] }));
children.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 400 }, children: [new TextRun({ text: data.dateKo, font: FONT, size: 32 })] }));
children.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 400 }, children: [new TextRun({ text: "“기출분석 × 정책동향 × 첨단모빌리티”", font: FONT, size: 26, italics: true })] }));
children.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 1600 }, children: [new TextRun({ text: "※ 가상 수치가 적용된 계산문항은 문항 내에 표기함. 정책 수치는 언론 보도 기준으로, 확정치는 원문 확인 필요.", font: FONT, size: 18, color: "666666" })] }));
children.push(new Paragraph({ children: [new PageBreak()] }));

// 출제 근거 분석
children.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("출제 근거 분석 요약")] }));
children.push(table([1800, 6026, 1200], [["구분", "반영 내용", "문항 수"], ...data.analysis.map((a) => [a[0], a[1], a[2]])]));
children.push(p(""));
children.push(table([3000, 3013, 3013], [["유형", "문항 수", "비율"], ...Object.entries(types).map(([k, v]) => [k, v, (v * 2) + "%"])]));
children.push(p(""));
children.push(table([3000, 3013, 3013], [["난이도", "문항 수", "비율"], ...[1, 2, 3].map((d) => [stars(d), diffs[d] || 0, ((diffs[d] || 0) * 2) + "%"])]));
children.push(new Paragraph({ children: [new PageBreak()] }));

// 카테고리별 문항
for (const c of data.categories) {
  children.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(`[카테고리 ${c.code}] ${c.name} (5문항)`)] }));
  c.qs.forEach((q, i) => {
    children.push(new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(`[${c.code}-${i + 1}] ${stars(q.d)} ${c.name} | ${q.t}`)] }));
    children.push(p(q.q));
    children.push(kv("📌 핵심 키워드:", q.kw));
    children.push(kv("📎 참고법규:", q.law));
    children.push(kv("🌐 해외기준:", q.fr));
    children.push(kv("⭐ 출제 근거:", q.basis));
  });
}

// 학습 가이드
const ids = (d) => all.filter((q) => q.d === d).map((q) => q.id).join(", ");
children.push(new Paragraph({ children: [new PageBreak()] }));
children.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("오늘의 학습 가이드")] }));
children.push(p(`✅ 필수 정복 (★☆☆): ${ids(1)} → 개념 암기 우선`));
children.push(p(`⚡ 집중 학습 (★★☆): ${ids(2)} → 비교표 작성 연습`));
children.push(p(`🚀 심화 도전 (★★★): ${ids(3)} → 창의적 제안 연습`));
children.push(new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("💡 오늘의 핵심 암기 포인트")] }));
data.memo.forEach((m, i) => children.push(p(`${i + 1}. ${m}`)));
children.push(new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("📅 내일 예고 주제")] }));
children.push(p(data.tomorrow));
children.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("핵심 참고문헌")] }));
data.refs.forEach((r) => children.push(new Paragraph({ numbering: { reference: "refs", level: 0 }, spacing: { line: 300 }, children: [new TextRun({ text: r, font: FONT, size: 20 })] })));

const doc = new Document({
  styles: {
    default: { document: { run: { font: FONT, size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 32, bold: true, color: "1E3A5F" }, paragraph: { spacing: { before: 360, after: 160 }, keepNext: true, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 26, bold: true }, paragraph: { spacing: { before: 280, after: 100 }, keepNext: true, outlineLevel: 1 } },
    ],
  },
  numbering: { config: [{ reference: "refs", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 480, hanging: 360 } } } }] }] },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } }, children }],
});

// Markdown 동시 생성
const md = [];
md.push(`# 📅 ${data.dateKo} 교통기술사 일일 예상문제 50선`, "", "생성 기준: 기출분석 + 정책동향 + 첨단모빌리티 + 미디어이슈", "");
for (const c of data.categories) {
  md.push(`## [${c.code}] ${c.name}`, "");
  c.qs.forEach((q, i) => {
    md.push(`### [${c.code}-${i + 1}] ${stars(q.d)} ${c.name} | ${q.t}`, "", q.q, "",
      `- 📌 핵심 키워드: ${q.kw}`, `- 📎 참고법규: ${q.law}`, `- 🌐 해외기준: ${q.fr}`, `- ⭐ 출제 근거: ${q.basis}`, "");
  });
}
md.push("## 📊 오늘의 출제 근거 분석", "", ...data.analysis.map((a) => `- 【${a[0]}】 ${a[1]} → ${a[2]}문항`), "");
md.push("## 📚 오늘의 학습 전략", "", `- ✅ 필수 정복 (★☆☆): ${ids(1)}`, `- ⚡ 집중 학습 (★★☆): ${ids(2)}`, `- 🚀 심화 도전 (★★★): ${ids(3)}`, "",
  "**💡 핵심 암기 포인트**", "", ...data.memo.map((m, i) => `${i + 1}. ${m}`), "", `**📅 내일 예고:** ${data.tomorrow}`, "",
  "## 참고문헌", "", ...data.refs.map((r) => `- ${r}`), "");

fs.mkdirSync(outDir, { recursive: true });
fs.writeFileSync(path.join(outDir, `교통기술사_일일예상문제_${ymd}.md`), md.join("\n"));
Packer.toBuffer(doc).then((b) => {
  fs.writeFileSync(path.join(outDir, `교통기술사_일일예상문제_${ymd}.docx`), b);
  console.log("done");
});
