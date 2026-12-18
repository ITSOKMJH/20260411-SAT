// 사용법: node build.js <질문데이터 디렉터리>  → 같은 디렉터리에 DOCX·MD 생성
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, HeadingLevel,
  AlignmentType, WidthType, ShadingType, BorderStyle, PageBreak, Footer, PageNumber,
} = require("docx");

const dir = path.resolve(process.argv[2]);
const q = require(path.join(dir, "questions.js"));
const ymd = q.date.replace(/-/g, "");
const [Y, M, D] = q.date.split("-");
const stars = (n) => "★".repeat(n) + "☆".repeat(3 - n);
const FONT = "맑은 고딕";

const p = (text, opt = {}) => new Paragraph({
  spacing: { line: 360, after: 80 }, ...opt.para,
  children: [new TextRun({ text, font: FONT, size: 22, ...opt.run })],
});
const labeled = (label, text) => new Paragraph({
  spacing: { line: 300, after: 40 },
  children: [
    new TextRun({ text: label + " ", font: FONT, size: 20, bold: true, color: "1E3A5F" }),
    new TextRun({ text, font: FONT, size: 20 }),
  ],
});
const border = { style: BorderStyle.SINGLE, size: 4, color: "8899AA" };
const borders = { top: border, bottom: border, left: border, right: border };
function table(widths, header, rows) {
  const cell = (t, w, head) => new TableCell({
    width: { size: w, type: WidthType.DXA }, borders,
    shading: head ? { type: ShadingType.CLEAR, fill: "1E3A5F", color: "auto" } : undefined,
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    children: [new Paragraph({ children: [new TextRun({ text: String(t), font: FONT, size: 20, bold: head, color: head ? "FFFFFF" : undefined })] })],
  });
  return new Table({
    width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA }, columnWidths: widths,
    rows: [new TableRow({ tableHeader: true, children: header.map((h, i) => cell(h, widths[i], true)) }),
      ...rows.map((r) => new TableRow({ children: r.map((c, i) => cell(c, widths[i], false)) }))],
  });
}

const body = [];
// 표지
body.push(
  new Paragraph({ spacing: { before: 3600, after: 400 }, alignment: AlignmentType.CENTER,
    children: [new TextRun({ text: "교통기술사 일일 예상문제 50선", font: FONT, size: 48, bold: true, color: "1E3A5F" })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 300 },
    children: [new TextRun({ text: `${Y}년 ${+M}월 ${+D}일`, font: FONT, size: 32 })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 300 },
    children: [new TextRun({ text: "기출분석 × 정책동향 × 첨단모빌리티 × 미디어이슈", font: FONT, size: 26, italics: true })] }),
  new Paragraph({ alignment: AlignmentType.CENTER,
    children: [new TextRun({ text: q.dday, font: FONT, size: 22, color: "555555" })] }),
  new Paragraph({ children: [new PageBreak()] }),
);
// 출제 근거 분석
body.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("출제 근거 분석 요약")] }));
body.push(table([1800, 6026, 1200], ["구분", "반영 내용", "문항 수"], q.analysis));
body.push(p(""));
const dist = q.categories.map((c) => [c.code, c.name, c.items.map((i) => `${i[0]} ${stars(i[1])} ${i[2]}`).join(" / ")]);
body.push(table([700, 2100, 6226], ["코드", "카테고리", "문항(난이도·유형)"], dist));
// 카테고리별 문제
for (const c of q.categories) {
  body.push(new Paragraph({ children: [new PageBreak()] }));
  body.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(`[카테고리 ${c.code}] ${c.name} (5문항)`)] }));
  for (const [id, lv, type, text, kw, law, intl, basis] of c.items) {
    body.push(new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(`[${id}] ${stars(lv)} ${c.name} | ${type}`)] }));
    body.push(p(text, { para: { spacing: { line: 360, after: 120 } } }));
    body.push(labeled("📌 핵심 키워드:", kw), labeled("📎 참고법규:", law), labeled("🌐 해외기준:", intl), labeled("⭐ 출제 근거:", basis));
    body.push(new Paragraph({ border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "1E3A5F", space: 4 } }, spacing: { after: 200 }, children: [] }));
  }
}
// 학습 가이드
const g = q.guide;
body.push(new Paragraph({ children: [new PageBreak()] }));
body.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("오늘의 학습 가이드 (6개월 플랜 기준)")] }));
body.push(labeled("✅ 필수 정복 (★☆☆):", g.basic), labeled("⚡ 집중 학습 (★★☆):", g.mid), labeled("🚀 심화 도전 (★★★):", g.adv));
body.push(new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("💡 오늘의 핵심 암기 포인트")] }));
g.points.forEach((t, i) => body.push(p(`${i + 1}. ${t}`)));
body.push(labeled("📅 내일 예고 주제:", g.tomorrow));
// 참고문헌
body.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("핵심 참고문헌")] }));
q.refs.forEach((r) => body.push(p("· " + r, { run: { size: 20 } })));
body.push(p("온라인 출처", { run: { size: 20, bold: true } }));
q.sources.forEach((r) => body.push(p(r, { run: { size: 18, color: "335577" } })));
body.push(p("※ '가상 수치 적용' 표기 문항의 수치는 학습용 가정값입니다. 법규·지침은 최신 개정본을 직접 확인하십시오.", { run: { size: 18, color: "777777" } }));

const doc = new Document({
  styles: {
    default: { document: { run: { font: FONT, size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 32, bold: true, color: "1E3A5F" }, paragraph: { spacing: { before: 240, after: 160 }, keepNext: true, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 26, bold: true }, paragraph: { spacing: { before: 200, after: 100 }, keepNext: true, outlineLevel: 1 } },
    ],
  },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER,
      children: [new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 18 })] })] }) },
    children: body,
  }],
});

// Markdown
const md = [];
md.push(`# 📅 ${Y}년 ${+M}월 ${+D}일 교통기술사 일일 예상문제 50선`, "",
  "생성 기준: 기출분석 + 정책동향 + 첨단모빌리티 + 미디어이슈  ", `시험까지: ${q.dday}`, "");
for (const c of q.categories) {
  md.push(`## [${c.code}] ${c.name}`, "");
  for (const [id, lv, type, text, kw, law, intl, basis] of c.items) {
    md.push(`### [${id}] ${stars(lv)} ${type}`, text, "",
      `- 📌 핵심 키워드: ${kw}`, `- 📎 참고법규: ${law}`, `- 🌐 해외기준: ${intl}`, `- ⭐ 출제 근거: ${basis}`, "");
  }
}
md.push("## 📊 오늘의 출제 근거 분석", "", "| 구분 | 반영 내용 | 문항 |", "|---|---|---|");
q.analysis.forEach(([a, b, n]) => md.push(`| ${a} | ${b} | ${n} |`));
md.push("", "## 📚 오늘의 학습 전략", `- ✅ 필수 정복 (★☆☆): ${g.basic}`, `- ⚡ 집중 학습 (★★☆): ${g.mid}`, `- 🚀 심화 도전 (★★★): ${g.adv}`, "", "**💡 핵심 암기 포인트**");
g.points.forEach((t, i) => md.push(`${i + 1}. ${t}`));
md.push("", `**📅 내일 예고**: ${g.tomorrow}`, "", "## 참고문헌");
q.refs.forEach((r) => md.push(`- ${r}`));
md.push("", "**온라인 출처**");
q.sources.forEach((r) => md.push(`- <${r}>`));

const base = path.join(dir, `교통기술사_일일예상문제_${ymd}`);
fs.writeFileSync(base + ".md", md.join("\n") + "\n");
Packer.toBuffer(doc).then((b) => { fs.writeFileSync(base + ".docx", b); console.log("written", base); });
