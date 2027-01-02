const fs = require("fs");
const path = require("path");
const { Document, Packer, Paragraph, TextRun, HeadingLevel, Table, TableRow, TableCell,
  WidthType, ShadingType, AlignmentType, PageBreak, BorderStyle } = require("docx");
const D = require("./questions.js");

const FONT = "맑은 고딕";
const stars = n => "★".repeat(n) + "☆".repeat(3 - n);
const all = D.categories.flatMap(c => c.qs.map((q, i) => ({ ...q, id: `${c.code}-${i + 1}`, cat: c.name })));
const count = (k) => all.reduce((m, q) => (m[q[k]] = (m[q[k]] || 0) + 1, m), {});
const byDiff = n => all.filter(q => q.d === n).map(q => q.id).join(", ");

const P = (text, opts = {}) => new Paragraph({ spacing: { line: 360, after: 80 }, ...opts.p,
  children: [new TextRun({ text, font: FONT, size: opts.size || 22, bold: opts.bold, color: opts.color })] });
const H1 = t => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text: t, font: FONT })] });
const H2 = t => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun({ text: t, font: FONT })] });
const label = (k, v) => new Paragraph({ spacing: { line: 300, after: 40 }, indent: { left: 240 },
  children: [new TextRun({ text: k + " ", font: FONT, size: 20, bold: true, color: "1E3A5F" }), new TextRun({ text: v, font: FONT, size: 20 })] });

function table(headers, rows, widths) {
  const total = widths.reduce((a, b) => a + b, 0);
  const cell = (t, i, head) => new TableCell({ width: { size: widths[i], type: WidthType.DXA },
    shading: head ? { type: ShadingType.CLEAR, fill: "1E3A5F", color: "auto" } : undefined,
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    children: [new Paragraph({ children: [new TextRun({ text: String(t), font: FONT, size: 20, bold: head, color: head ? "FFFFFF" : undefined })] })] });
  return new Table({ width: { size: total, type: WidthType.DXA }, columnWidths: widths,
    rows: [new TableRow({ tableHeader: true, children: headers.map((h, i) => cell(h, i, true)) }),
      ...rows.map(r => new TableRow({ children: r.map((t, i) => cell(t, i, false)) }))] });
}

const analysis = [
  ["기출 반영", "최근 10년 고빈도 주제(4단계 모형, LOS, B/C, 스키드마크, 교통정온화, 황색시간 등)", all.filter(q => /고빈도|반복|기출/.test(q.basis)).length],
  ["정책 반영", "국토부 2027 예산 69조(UAM 419억, 자율차 실증 3,000대, 무인 DRT 50곳), AI 기본법, 자율주행 가이드라인", all.filter(q => /국토부|기본법|가이드라인/.test(q.basis)).length],
  ["첨단기술", "자율주행·UAM·C-ITS·로보택시·Physical AI", ["C-5","E-1","E-2","F-1","F-2","F-3","F-4","F-5","J-2"].length],
  ["지자체·미디어", "경기도 2027 예산·광역교통, 서울 9호선 급행 효과, 고령운전자·PM 이슈", all.filter(q => /보도|미디어|경기도|서울시/.test(q.basis)).length],
  ["해외·논문", "TRB 2027(안전 중심), CES 2027, LLM+RL 신호제어 논문(2026)", all.filter(q => /TRB|CES|논문/.test(q.basis)).length],
];

const children = [];
// 표지
children.push(new Paragraph({ spacing: { before: 3000 }, alignment: AlignmentType.CENTER,
  children: [new TextRun({ text: "교통기술사 일일 예상문제 50선", font: FONT, size: 48, bold: true, color: "1E3A5F" })] }));
children.push(P("2027년 1월 2일 (토)", { size: 32, p: { alignment: AlignmentType.CENTER } }));
children.push(P("기출분석 × 정책동향 × 첨단모빌리티 × 미디어이슈", { size: 26, color: "555555", p: { alignment: AlignmentType.CENTER } }));
children.push(P("제139회 이후 출제 대비 · 연초 정책·예산 연계 회차", { size: 22, color: "777777", p: { alignment: AlignmentType.CENTER } }));
children.push(new Paragraph({ children: [new PageBreak()] }));

// 근거 분석
children.push(H1("출제 근거 분석 요약"));
children.push(table(["구분", "반영 내용", "문항수"], analysis, [1800, 6026, 1200]));
children.push(P(""));
const tc = count("t"), dc = count("d");
children.push(table(["유형", "문항수", "난이도", "문항수"], [
  ["서술형", tc["서술형"] || 0, "★☆☆ 기본", dc[1]], ["비교·분석형", tc["비교·분석형"] || 0, "★★☆ 중급", dc[2]],
  ["계산·수식형", tc["계산·수식형"] || 0, "★★★ 심화", dc[3]], ["사례적용형", tc["사례적용형"] || 0, "합계", all.length]], [2757, 1756, 2757, 1756]));
children.push(P("※ 계산형 문항의 수치는 모두 가상 수치입니다. 기출 원문 폴더(로컬 OneDrive)는 클라우드 실행 환경에서 접근할 수 없어, 스킬 내장 기출 패턴 DB(110~138회)를 기준으로 분석했습니다.", { size: 18, color: "888888" }));

// 문제
for (const c of D.categories) {
  children.push(new Paragraph({ children: [new PageBreak()] }));
  children.push(H1(`[카테고리 ${c.code}] ${c.name} (5문항)`));
  c.qs.forEach((q, i) => {
    children.push(H2(`${c.code}-${i + 1}  ${stars(q.d)}  |  ${q.t}`));
    children.push(P(q.q));
    children.push(label("핵심 키워드:", q.kw));
    children.push(label("참고법규:", q.law));
    children.push(label("해외기준:", q.intl));
    children.push(label("출제 근거:", q.basis));
    children.push(new Paragraph({ spacing: { after: 160 }, border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC", space: 1 } }, children: [] }));
  });
}

// 학습 가이드
children.push(new Paragraph({ children: [new PageBreak()] }));
children.push(H1("오늘의 학습 가이드"));
children.push(P("필수 정복(★☆☆): " + byDiff(1) + " → 개념·정의 암기 우선", { bold: false }));
children.push(P("집중 학습(★★☆): " + byDiff(2) + " → 비교표·계산 연습"));
children.push(P("심화 도전(★★★): " + byDiff(3) + " → 최신동향 + 창의적 제안"));
children.push(H2("오늘의 핵심 암기 포인트"));
[
  "황색시간 Y = t + V/(2a ± 2Gg), 전적색 AR = (W + L)/V — 60km/h 기준 Y≈3.8초, AR≈1.8초",
  "고속도로 LOS: vp = V/(PHF·N·fHV), 밀도 D = vp/S 로 판정(도로용량편람 2023)",
  "사회적 할인율 4.5%, B/C ≥ 1 · NPV ≥ 0 · IRR ≥ 4.5% — 상충 시 NPV 우선(상호배타적 대안)",
  "국토부 2027 예산 약 69조원: UAM 82억→419억, 자율차 실증 3,000대, 무인 DRT 50곳(보도 기준)",
  "레벨4 무인 자율주행 임시운행허가: 최소 1.5만km 실증 + 원격관제 요건(2026.7 가이드라인)",
].forEach((t, i) => children.push(P(`${i + 1}. ${t}`)));
children.push(H2("내일 예고 주제"));
children.push(P("→ [A] 신호연동·옵셋 최적화(A05·A17)  /  [D] 복합환승센터·EX-HUB·모빌리티허브"));

children.push(H1("핵심 참고문헌 및 출처"));
D.sources.forEach(([t, u]) => children.push(P(`• ${t} — ${u}`, { size: 18 })));
children.push(P("※ 논문 원문 PDF: 이 실행 환경의 네트워크 정책상 arXiv 접속이 차단되어 PDF를 내려받지 못했습니다. 위 링크에서 원문 PDF를 직접 열람하십시오.", { size: 18, color: "888888" }));

const doc = new Document({
  styles: {
    default: { document: { run: { font: FONT, size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 32, bold: true, color: "1E3A5F" }, paragraph: { spacing: { before: 240, after: 160 }, keepNext: true, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 26, bold: true, color: "2E5A8F" }, paragraph: { spacing: { before: 200, after: 80 }, keepNext: true, outlineLevel: 1 } },
    ],
  },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } }, children }],
});

const out = path.join(__dirname, "교통기술사_일일예상문제_20270102.docx");
Packer.toBuffer(doc).then(b => { fs.writeFileSync(out, b); console.log("wrote", out); });

// Markdown 버전
let md = `# 📅 2027년 01월 02일 교통기술사 일일 예상문제 50선\n\n생성 기준: 기출분석 + 정책동향 + 첨단모빌리티 + 미디어이슈\n\n`;
for (const c of D.categories) {
  md += `## [${c.code}] ${c.name}\n\n`;
  c.qs.forEach((q, i) => {
    md += `### [${c.code}-${i + 1}] ${stars(q.d)} ${c.name} | ${q.t}\n\n${q.q}\n\n- 📌 핵심 키워드: ${q.kw}\n- 📎 참고법규: ${q.law}\n- 🌐 해외기준: ${q.intl}\n- ⭐ 출제 근거: ${q.basis}\n\n`;
  });
}
md += `## 📊 오늘의 출제 근거 분석\n\n| 구분 | 반영 내용 | 문항수 |\n|---|---|---|\n` + analysis.map(r => `| ${r.join(" | ")} |`).join("\n") + "\n\n";
md += `## 📚 학습 전략\n\n- ✅ 필수 정복(★☆☆): ${byDiff(1)}\n- ⚡ 집중 학습(★★☆): ${byDiff(2)}\n- 🚀 심화 도전(★★★): ${byDiff(3)}\n\n**내일 예고:** [A] 신호연동·옵셋 최적화 / [D] 복합환승센터·EX-HUB\n\n## 출처\n\n` + D.sources.map(([t, u]) => `- [${t}](${u})`).join("\n") + "\n";
fs.writeFileSync(path.join(__dirname, "교통기술사_일일예상문제_20270102.md"), md);
