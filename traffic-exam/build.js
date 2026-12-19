// usage: node build.js data/YYYYMMDD.js  → output/교통기술사_일일예상문제_YYYYMMDD.{docx,md}
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, Table, TableRow, TableCell,
  WidthType, ShadingType, BorderStyle, PageBreak, LevelFormat,
} = require("docx");

const data = require(path.resolve(process.argv[2]));
const ymd = data.date.replace(/-/g, "");
const outDir = path.join(__dirname, "output");
fs.mkdirSync(outDir, { recursive: true });
const stars = (d) => "★".repeat(d) + "☆".repeat(3 - d);
const FONT = "맑은 고딕";
const all = data.categories.flatMap((c) => c.qs.map((q, i) => ({ ...q, id: `${c.code}-${i + 1}`, cat: c.name })));
const count = (f) => all.filter(f).length;
const has = (re) => count((q) => re.test(q.basis));

const evidence = [
  ["기출 반영", "최근 5개년 고빈도·순환 주제(4단계 모형, 서비스수준, BRT/준공영제, C-ITS, 교통정온화, B/C 등)", has(/기출|순환|고빈도/)],
  ["정책 반영", "2030 모빌리티 혁신성장 로드맵, 2027 국토부 예산(69.4조), 기후동행카드, K-AI 시티", has(/정책|예산|국정과제|로드맵/)],
  ["첨단기술", "자율주행·UAM·C-ITS·디지털트윈·AI 신호제어", count((q) => ["E", "F"].includes(q.id[0]) || /AI|자율|UAM|C-ITS/.test(q.q))],
  ["미디어·지자체 이슈", "GTX-A, 광역버스 혼잡, 고령운전자, 블랙아이스, PM, 지방소멸, 도로다이어트", has(/미디어|지자체|이슈/)],
  ["해외·기업 동향", "TRB 2027, USDOT Safe System, 뉴욕 혼잡통행료, Waymo·Baidu, 물류자동화", has(/해외|기업|TRB|USDOT/)],
];

// ---------- DOCX ----------
const W = 9026; // A4 width minus 1440*2 margins
const border = { style: BorderStyle.SINGLE, size: 4, color: "B0B7C3" };
const borders = { top: border, bottom: border, left: border, right: border };
const P = (text, opts = {}) => new Paragraph({ spacing: { line: 360 }, ...opts, children: [new TextRun({ text, ...(opts.run || {}) })] });
const cell = (text, width, header) => new TableCell({
  borders, width: { size: width, type: WidthType.DXA },
  shading: header ? { fill: "1E3A5F", type: ShadingType.CLEAR, color: "auto" } : undefined,
  margins: { top: 60, bottom: 60, left: 100, right: 100 },
  children: [new Paragraph({ children: [new TextRun({ text: String(text), bold: !!header, color: header ? "FFFFFF" : undefined, size: 20 })] })],
});
const table = (widths, header, rows) => new Table({
  width: { size: W, type: WidthType.DXA }, columnWidths: widths,
  rows: [new TableRow({ tableHeader: true, children: header.map((h, i) => cell(h, widths[i], true)) }),
    ...rows.map((r) => new TableRow({ children: r.map((v, i) => cell(v, widths[i])) }))],
});
const bullet = (text) => new Paragraph({ numbering: { reference: "b", level: 0 }, spacing: { line: 360 }, children: [new TextRun(text)] });
const meta = (label, text) => new Paragraph({ spacing: { line: 300 }, indent: { left: 240 }, children: [
  new TextRun({ text: label + " ", bold: true, color: "1E3A5F", size: 20 }), new TextRun({ text, size: 20 })] });

const body = [];
// 표지
body.push(new Paragraph({ spacing: { before: 3000 }, children: [] }));
body.push(P("교통기술사 일일 예상문제 50선", { alignment: AlignmentType.CENTER, run: { bold: true, size: 48, color: "1E3A5F" } }));
body.push(P(data.dateKo, { alignment: AlignmentType.CENTER, run: { size: 32 } }));
body.push(P("기출분석 × 정책동향 × 첨단모빌리티 × 미디어이슈", { alignment: AlignmentType.CENTER, run: { italics: true, size: 26 } }));
body.push(P(data.examNote, { alignment: AlignmentType.CENTER, run: { size: 22, color: "666666" } }));
body.push(new Paragraph({ children: [new PageBreak()] }));
// 출제 근거
body.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("출제 근거 분석 요약")] }));
body.push(table([1800, 5926, 1300], ["구분", "반영 내용", "문항 수"], evidence.map((e) => [e[0], e[1], e[2] + "문항"])));
body.push(P(""));
body.push(table([3000, 3013, 3013], ["유형", "문항 수", "난이도"], [
  ["서술형", count((q) => q.t === "서술형"), `★☆☆ 기본 ${count((q) => q.d === 1)}`],
  ["비교·분석형", count((q) => q.t === "비교·분석형"), `★★☆ 중급 ${count((q) => q.d === 2)}`],
  ["계산·수식형", count((q) => q.t === "계산·수식형"), `★★★ 심화 ${count((q) => q.d === 3)}`],
  ["사례적용형", count((q) => q.t === "사례적용형"), "합계 50"],
]));
// 문제
for (const c of data.categories) {
  body.push(new Paragraph({ children: [new PageBreak()] }));
  body.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(`[카테고리 ${c.code}] ${c.name} (5문항)`)] }));
  c.qs.forEach((q, i) => {
    body.push(new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(`[${c.code}-${i + 1}] ${stars(q.d)}  ${q.t}`)] }));
    body.push(P(q.q));
    body.push(meta("핵심 키워드:", q.kw));
    body.push(meta("참고법규:", q.law));
    body.push(meta("해외기준:", q.intl));
    body.push(meta("출제 근거:", q.basis));
  });
}
// 학습 가이드
body.push(new Paragraph({ children: [new PageBreak()] }));
body.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("오늘의 학습 가이드")] }));
const ids = (d) => all.filter((q) => q.d === d).map((q) => q.id).join(", ");
body.push(bullet(`필수 정복(★☆☆): ${ids(1)} → 개념 암기 우선`));
body.push(bullet(`집중 학습(★★☆): ${ids(2)} → 비교표 작성 연습`));
body.push(bullet(`심화 도전(★★★): ${ids(3)} → 창의적 제안 연습`));
body.push(new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("핵심 암기 포인트")] }));
data.memo.forEach((m) => body.push(bullet(m)));
body.push(new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("내일 예고 주제")] }));
body.push(P(data.tomorrow));
body.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("핵심 참고문헌·출처")] }));
data.sources.forEach(([t, u]) => body.push(bullet(`${t} — ${u}`)));
body.push(P("※ 계산형의 수치는 가상 수치이며, 법규·지침 개정 사항은 최신 고시본으로 반드시 재확인하십시오.", { run: { size: 18, color: "666666" } }));

const doc = new Document({
  styles: {
    default: { document: { run: { font: FONT, size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 32, bold: true, font: FONT, color: "1E3A5F" }, paragraph: { spacing: { before: 240, after: 180 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 26, bold: true, font: FONT }, paragraph: { spacing: { before: 280, after: 100 }, outlineLevel: 1 } },
    ],
  },
  numbering: { config: [{ reference: "b", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
    style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] }] },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } }, children: body }],
});

// ---------- Markdown ----------
const L = [];
L.push(`# 📅 ${data.dateKo} 교통기술사 일일 예상문제 50선`, "", `생성 기준: 기출분석 + 정책동향 + 첨단모빌리티 + 미디어이슈 · 시험까지: ${data.examNote}`, "");
for (const c of data.categories) {
  L.push(`## [${c.code}] ${c.name}`, "");
  c.qs.forEach((q, i) => {
    L.push(`### [${c.code}-${i + 1}] ${stars(q.d)} ${c.name} | ${q.t}`, "", q.q, "",
      `- 📌 핵심 키워드: ${q.kw}`, `- 📎 참고법규: ${q.law}`, `- 🌐 해외기준: ${q.intl}`, `- ⭐ 출제 근거: ${q.basis}`, "");
  });
}
L.push("## 📊 오늘의 출제 근거 분석", "", "| 구분 | 반영 내용 | 문항 |", "|---|---|---|", ...evidence.map((e) => `| ${e[0]} | ${e[1]} | ${e[2]} |`), "");
L.push("## 📚 오늘의 학습 전략", "", `- ✅ 필수 정복(★☆☆): ${ids(1)}`, `- ⚡ 집중 학습(★★☆): ${ids(2)}`, `- 🚀 심화 도전(★★★): ${ids(3)}`, "", "**💡 핵心 암기 포인트**".replace("心", "심"), "");
data.memo.forEach((m, i) => L.push(`${i + 1}. ${m}`));
L.push("", `**📅 내일 예고:** ${data.tomorrow}`, "", "## 출처", "", ...data.sources.map(([t, u]) => `- [${t}](${u})`), "");

const base = path.join(outDir, `교통기술사_일일예상문제_${ymd}`);
fs.writeFileSync(base + ".md", L.join("\n"));
Packer.toBuffer(doc).then((b) => { fs.writeFileSync(base + ".docx", b); console.log("wrote", base + ".docx/.md"); });
