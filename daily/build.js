// 사용법: node daily/build.js daily/20261215
const path = require("path");
const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, Table, TableRow, TableCell,
  WidthType, ShadingType, AlignmentType, PageBreak, BorderStyle, LevelFormat,
} = require("docx");

const dir = path.resolve(process.argv[2]);
const data = require(path.join(dir, "questions.js"));
const ymd = data.date.replace(/-/g, "");
const stars = (d) => "★".repeat(d) + "☆".repeat(3 - d);
const FONT = "맑은 고딕";

// ---- 검증: 50문항, 유형·난이도 배분 ----
const all = data.categories.flatMap((c) => c.items.map((i) => ({ ...i, cat: c.name })));
const count = (f) => all.reduce((m, i) => ((m[f(i)] = (m[f(i)] || 0) + 1), m), {});
const types = count((i) => i.t), diffs = count((i) => i.d);
const expectT = { "서술형": 25, "비교·분석형": 15, "계산·수식형": 5, "사례적용형": 5 };
const expectD = { 1: 15, 2: 25, 3: 10 };
if (all.length !== 50) throw new Error("문항 수 " + all.length);
for (const k in expectT) if (types[k] !== expectT[k]) throw new Error(`유형 ${k}: ${types[k]}`);
for (const k in expectD) if (diffs[k] !== expectD[k]) throw new Error(`난이도 ${k}: ${diffs[k]}`);

// ---- DOCX ----
const p = (text, o = {}) => new Paragraph({ spacing: { line: 360, after: 80 }, ...o.para,
  children: [new TextRun({ text, font: FONT, size: o.size || 22, bold: o.bold, color: o.color })] });
const bullet = (text) => new Paragraph({ numbering: { reference: "b", level: 0 }, spacing: { line: 360 },
  children: [new TextRun({ text, font: FONT, size: 22 })] });
const border = { style: BorderStyle.SINGLE, size: 4, color: "999999" };
const borders = { top: border, bottom: border, left: border, right: border };
function table(headers, rows, widths) {
  const total = widths.reduce((a, b) => a + b, 0);
  const cell = (t, i, head) => new TableCell({ width: { size: widths[i], type: WidthType.DXA }, borders,
    shading: head ? { type: ShadingType.CLEAR, fill: "1E3A5F", color: "auto" } : undefined,
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    children: [new Paragraph({ children: [new TextRun({ text: String(t), font: FONT, size: 20, bold: head, color: head ? "FFFFFF" : undefined })] })] });
  return new Table({ width: { size: total, type: WidthType.DXA }, columnWidths: widths,
    rows: [new TableRow({ tableHeader: true, children: headers.map((h, i) => cell(h, i, true)) }),
      ...rows.map((r) => new TableRow({ children: r.map((t, i) => cell(t, i, false)) }))] });
}
const H1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, spacing: { before: 240, after: 120 }, children: [new TextRun({ text: t, font: FONT, size: 32, bold: true, color: "1E3A5F" })] });
const H2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, spacing: { before: 200, after: 80 }, children: [new TextRun({ text: t, font: FONT, size: 26, bold: true })] });
const brk = () => new Paragraph({ children: [new PageBreak()] });

const kids = [];
kids.push(new Paragraph({ spacing: { before: 3000 } }));
kids.push(p("교통기술사 일일 예상문제 50선", { size: 48, bold: true, color: "1E3A5F", para: { alignment: AlignmentType.CENTER } }));
kids.push(p(data.date.replace(/(\d+)-(\d+)-(\d+)/, "$1년 $2월 $3일"), { size: 32, para: { alignment: AlignmentType.CENTER } }));
kids.push(p("기출분석 × 정책동향 × 첨단모빌리티 × 미디어이슈", { size: 26, para: { alignment: AlignmentType.CENTER } }));
kids.push(brk());

kids.push(H1("출제 근거 분석 요약"));
kids.push(table(["근거 구분", "반영 내용", "문항 수"], data.analysis, [1800, 5826, 1400]));
kids.push(p(""));
kids.push(table(["유형", "문항 수", "난이도", "문항 수"], [
  ["서술형", types["서술형"], "★☆☆ 기본", diffs[1]],
  ["비교·분석형", types["비교·분석형"], "★★☆ 중급", diffs[2]],
  ["계산·수식형", types["계산·수식형"], "★★★ 심화", diffs[3]],
  ["사례적용형", types["사례적용형"], "합계", 50],
], [2756, 1757, 2756, 1757]));
kids.push(p("※ 사용자 PC의 기출 폴더는 클라우드 실행 환경에서 접근할 수 없어, 제110~138회 기출 패턴 DB(문제은행)를 기준으로 분석함. 계산 문제의 수치는 가상 수치임.", { size: 18, color: "666666" }));

for (const c of data.categories) {
  kids.push(brk());
  kids.push(H1(`[카테고리 ${c.code}] ${c.name} (5문항)`));
  for (const i of c.items) {
    kids.push(H2(`[${i.id}] ${stars(i.d)}  ${c.name} | ${i.t}`));
    kids.push(p(i.q));
    kids.push(p(`핵심 키워드: ${i.kw}`, { size: 20 }));
    kids.push(p(`참고법규: ${i.law}`, { size: 20 }));
    kids.push(p(`해외기준: ${i.intl}`, { size: 20 }));
    kids.push(p(`출제 근거: ${i.basis}`, { size: 20, color: "1E3A5F" }));
  }
}

kids.push(brk());
kids.push(H1("오늘의 학습 가이드"));
const ids = (d) => all.filter((i) => i.d === d).map((i) => i.id).join(", ");
kids.push(bullet(`필수 정복(★☆☆): ${ids(1)} → 개념 암기 우선`));
kids.push(bullet(`집중 학습(★★☆): ${ids(2)} → 비교표 작성 연습`));
kids.push(bullet(`심화 도전(★★★): ${ids(3)} → 창의적 제안 연습`));
kids.push(H2("핵심 암기 포인트"));
data.keyPoints.forEach((k) => kids.push(bullet(k)));
kids.push(H2("내일 예고"));
kids.push(p(data.tomorrow));
kids.push(H2("AI 신호제어 최신 논문 (원문 PDF 링크)"));
data.papers.forEach(([t, u]) => kids.push(bullet(`${t} — ${u}`)));
kids.push(H1("핵심 참고문헌"));
data.refs.forEach((r) => kids.push(bullet(r)));

const doc = new Document({
  styles: { default: { document: { run: { font: FONT, size: 22 } } } },
  numbering: { config: [{ reference: "b", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] }] },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } }, children: kids }],
});

// ---- Markdown ----
const md = [`# 📅 ${data.title}`, "", "생성 기준: 기출분석 + 정책동향 + 첨단모빌리티 + 미디어이슈", ""];
for (const c of data.categories) {
  md.push(`## [${c.code}] ${c.name}`, "");
  for (const i of c.items) {
    md.push(`### [${i.id}] ${stars(i.d)} ${c.name} | ${i.t}`, "", i.q, "",
      `- 📌 핵심 키워드: ${i.kw}`, `- 📎 참고법규: ${i.law}`, `- 🌐 해외기준: ${i.intl}`, `- ⭐ 출제 근거: ${i.basis}`, "");
  }
}
md.push("## 📊 출제 근거 분석", "", "| 구분 | 반영 내용 | 문항 |", "|---|---|---|", ...data.analysis.map((r) => `| ${r.join(" | ")} |`), "");
md.push("## 📚 학습 전략", "", `- ✅ 필수 정복(★☆☆): ${ids(1)}`, `- ⚡ 집중 학습(★★☆): ${ids(2)}`, `- 🚀 심화 도전(★★★): ${ids(3)}`, "",
  "### 💡 핵심 암기 포인트", ...data.keyPoints.map((k, n) => `${n + 1}. ${k}`), "", `### 📅 내일 예고`, data.tomorrow, "",
  "## 📄 AI 신호제어 최신 논문 (PDF)", ...data.papers.map(([t, u]) => `- [${t}](${u})`), "", "## 참고문헌", ...data.refs.map((r) => `- ${r}`), "");

const out = path.join(dir, `교통기술사_일일예상문제_${ymd}.docx`);
Packer.toBuffer(doc).then((b) => {
  fs.writeFileSync(out, b);
  fs.writeFileSync(path.join(dir, `교통기술사_일일예상문제_${ymd}.md`), md.join("\n"));
  console.log("OK", out, types, diffs);
});
