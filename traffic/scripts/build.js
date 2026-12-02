// 사용법: node build.js <데이터파일> <출력디렉터리>
const fs = require("fs");
const path = require("path");
const { Document, Packer, Paragraph, TextRun, HeadingLevel, Table, TableRow, TableCell,
  WidthType, ShadingType, AlignmentType, PageBreak, BorderStyle } = require("docx");

const data = require(path.resolve(process.argv[2]));
const outDir = process.argv[3];
const ymd = data.date.replace(/-/g, "");
const star = (d) => "★".repeat(d) + "☆".repeat(3 - d);
const all = data.categories.flatMap((c) => c.qs.map((q, i) => ({ ...q, id: `${c.code}-${i + 1}`, cat: c.name })));

// 배분 검증
const cnt = (k, v) => all.filter((q) => q[k] === v).length;
const check = { total: all.length, 서술형: cnt("t", "서술형"), 비교: cnt("t", "비교·분석형"), 계산: cnt("t", "계산·수식형"),
  사례: cnt("t", "사례적용형"), d1: cnt("d", 1), d2: cnt("d", 2), d3: cnt("d", 3) };
console.log(JSON.stringify(check));

const F = "맑은 고딕";
const p = (text, opt = {}) => new Paragraph({ spacing: { line: 360, after: 80 }, ...opt.p,
  children: [new TextRun({ text, font: F, size: opt.size || 22, bold: opt.bold, color: opt.color })] });
const W = 9026;
const cell = (text, w, head) => new TableCell({ width: { size: w, type: WidthType.DXA },
  shading: head ? { type: ShadingType.CLEAR, fill: "1E3A5F", color: "auto" } : undefined,
  margins: { top: 60, bottom: 60, left: 100, right: 100 },
  children: [new Paragraph({ children: [new TextRun({ text: String(text), font: F, size: 20, bold: head, color: head ? "FFFFFF" : undefined })] })] });
const table = (cols, rows) => new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: cols,
  rows: rows.map((r, ri) => new TableRow({ tableHeader: ri === 0, children: r.map((t, ci) => cell(t, cols[ci], ri === 0)) })) });

const kids = [];
kids.push(new Paragraph({ spacing: { before: 3000 }, alignment: AlignmentType.CENTER, children: [new TextRun({ text: "교통기술사 일일 예상문제 50선", font: F, size: 48, bold: true, color: "1E3A5F" })] }));
kids.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 400 }, children: [new TextRun({ text: data.dateKo, font: F, size: 32 })] }));
kids.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 200 }, children: [new TextRun({ text: "기출분석 × 정책동향 × 첨단모빌리티 × 미디어이슈", font: F, size: 26, italics: true })] }));
kids.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 200 }, children: [new TextRun({ text: data.examNote, font: F, size: 20, color: "666666" })] }));
kids.push(new Paragraph({ children: [new PageBreak()] }));

kids.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text: "출제 근거 분석 요약", font: F })] }));
kids.push(table([1800, 6026, 1200], [["구분", "반영 내용", "문항 수"], ...data.analysis.map((a) => [a[0], a[1], a[2] + "문항"])]));
kids.push(p(""));
kids.push(table([3000, 3000, 3026], [["유형 배분", "난이도 배분", "카테고리"],
  [`서술 ${check.서술형} / 비교 ${check.비교} / 계산 ${check.계산} / 사례 ${check.사례}`, `★☆☆ ${check.d1} / ★★☆ ${check.d2} / ★★★ ${check.d3}`, "A~J 각 5문항"]]));

for (const c of data.categories) {
  kids.push(new Paragraph({ children: [new PageBreak()] }));
  kids.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text: `[${c.code}] ${c.name} (5문항)`, font: F })] }));
  c.qs.forEach((q, i) => {
    kids.push(new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun({ text: `[${c.code}-${i + 1}] ${star(q.d)}  ${q.t}`, font: F })] }));
    kids.push(p(q.q, { p: { border: { left: { style: BorderStyle.SINGLE, size: 18, color: "1E3A5F", space: 8 } } } }));
    kids.push(p(`📌 핵심 키워드: ${q.kw}`, { size: 20 }));
    kids.push(p(`📎 참고법규: ${q.law}`, { size: 20 }));
    kids.push(p(`🌐 해외기준: ${q.intl}`, { size: 20 }));
    kids.push(p(`⭐ 출제 근거: ${q.basis}`, { size: 20, color: "555555" }));
  });
}

const ids = (d) => all.filter((q) => q.d === d).map((q) => q.id).join(", ");
kids.push(new Paragraph({ children: [new PageBreak()] }));
kids.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text: "오늘의 학습 가이드", font: F })] }));
kids.push(p(`✅ 필수 정복(★☆☆): ${ids(1)} → 개념 암기 우선`));
kids.push(p(`⚡ 집중 학습(★★☆): ${ids(2)} → 비교표·계산 연습`));
kids.push(p(`🚀 심화 도전(★★★): ${ids(3)} → 창의적 제안 연습`));
kids.push(p("💡 핵심 암기 포인트", { bold: true }));
data.memo.forEach((m, i) => kids.push(p(`${i + 1}. ${m}`)));
kids.push(p(`📅 내일 예고: ${data.tomorrow}`));
kids.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text: "핵심 참고문헌", font: F })] }));
data.refs.forEach((r, i) => kids.push(p(`[${i + 1}] ${r}`, { size: 20 })));
kids.push(p("※ 계산형 문제의 수치는 학습용 가상 수치이며, 시험일은 큐넷 공고로 확인 필요.", { size: 18, color: "888888" }));

const doc = new Document({
  styles: { default: { document: { run: { font: F, size: 22 } },
    heading1: { run: { font: F, size: 32, bold: true, color: "1E3A5F" }, paragraph: { spacing: { before: 240, after: 160 }, keepNext: true } },
    heading2: { run: { font: F, size: 26, bold: true }, paragraph: { spacing: { before: 240, after: 80 }, keepNext: true } } } },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } }, children: kids }],
});
fs.mkdirSync(outDir, { recursive: true });
Packer.toBuffer(doc).then((b) => {
  const f = path.join(outDir, `교통기술사_일일예상문제_${ymd}.docx`);
  fs.writeFileSync(f, b); console.log(f);
  // Markdown 동시 출력
  let md = `# 📅 ${data.dateKo} 교통기술사 일일 예상문제 50선\n\n생성 기준: 기출분석 + 정책동향 + 첨단모빌리티 + 미디어이슈  \n시험까지: ${data.examNote}\n\n`;
  for (const c of data.categories) {
    md += `## [${c.code}] ${c.name}\n\n`;
    c.qs.forEach((q, i) => { md += `**[${c.code}-${i + 1}] ${star(q.d)} ${q.t}**  \n${q.q}  \n- 📌 ${q.kw}\n- 📎 ${q.law}\n- 🌐 ${q.intl}\n- ⭐ ${q.basis}\n\n`; });
  }
  md += `## 📊 출제 근거 분석\n\n| 구분 | 내용 | 문항 |\n|---|---|---|\n` + data.analysis.map((a) => `| ${a[0]} | ${a[1]} | ${a[2]} |`).join("\n");
  md += `\n\n## 📚 학습 가이드\n\n- ✅ ★☆☆: ${ids(1)}\n- ⚡ ★★☆: ${ids(2)}\n- 🚀 ★★★: ${ids(3)}\n\n**핵심 암기**\n\n` + data.memo.map((m, i) => `${i + 1}. ${m}`).join("\n");
  md += `\n\n**내일 예고**: ${data.tomorrow}\n\n## 참고문헌\n\n` + data.refs.map((r, i) => `${i + 1}. ${r}`).join("\n") + "\n";
  fs.writeFileSync(path.join(outDir, `교통기술사_일일예상문제_${ymd}.md`), md);
});
