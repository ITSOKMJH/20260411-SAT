// Usage: node build.js <questions.json> <outDir>
const fs = require('fs');
const path = require('path');
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, Table, TableRow, TableCell,
  WidthType, ShadingType, AlignmentType, PageBreak, BorderStyle,
} = require('docx');

const [, , src, outDir] = process.argv;
const d = JSON.parse(fs.readFileSync(src, 'utf8'));
const ymd = d.date.replace(/-/g, '');
const stars = (n) => '★'.repeat(n) + '☆'.repeat(3 - n);
const LINE = '━'.repeat(40);

// ---------- Markdown ----------
const md = [];
md.push(`# 📅 ${d.dateKo} 교통기술사 일일 예상문제 50선`, '');
md.push(`생성 기준: 기출분석 + 정책동향 + 첨단모빌리티 + 미디어이슈  `);
md.push(`시험까지: **D-${d.dday}** (${d.exam})`, '');
for (const c of d.categories) {
  md.push(`## [${c.id}] ${c.name} (5문항)`, '');
  c.qs.forEach((q, i) => {
    md.push(`### [${c.id}-${i + 1}] ${stars(q.lv)} ${c.name} | ${q.type}`, '');
    md.push(q.q, '');
    md.push(`- 📌 핵심 키워드: ${q.kw}`, `- 📎 참고법규: ${q.law}`, `- 🌐 해외기준: ${q.intl}`, `- ⭐ 출제 근거: ${q.basis}`, '');
  });
}
md.push('## 📊 오늘의 출제 근거 분석', '', '| 구분 | 반영 내용 | 문항 |', '|---|---|---|');
d.analysis.forEach((a) => md.push(`| ${a[0]} | ${a[1]} | ${a[2]} |`));
const byLv = (lv) => d.categories.flatMap((c) => c.qs.map((q, i) => (q.lv === lv ? `${c.id}-${i + 1}` : null))).filter(Boolean);
md.push('', '## 📚 오늘의 학습 전략', '');
md.push(`- ✅ 필수 정복 (★☆☆): ${byLv(1).join(', ')} → 개념 암기 우선`);
md.push(`- ⚡ 집중 학습 (★★☆): ${byLv(2).join(', ')} → 비교표 작성 연습`);
md.push(`- 🚀 심화 도전 (★★★): ${byLv(3).join(', ')} → 창의적 제안 연습`, '');
md.push('**💡 오늘의 핵심 암기 포인트**', '');
d.memo.forEach((m, i) => md.push(`${i + 1}. ${m}`));
md.push('', `**📅 내일 예고 주제:** ${d.tomorrow}`, '');
md.push('## 📄 오늘의 주목 논문 (AI 교통신호제어, 원문 PDF 링크)', '');
d.papers.forEach((p) => md.push(`- ${p[0]} — [초록](${p[1]}) · [PDF](${p[2]})`));
md.push('', '## 🔗 참고 출처', '');
d.sources.forEach((s) => md.push(`- [${s[0]}](${s[1]})`));
md.push('', '> 계산형 수치는 가상 수치임. 법규·지침명은 최신 개정본 확인 필요.', '');
fs.writeFileSync(path.join(outDir, `교통기술사_일일예상문제_${ymd}.md`), md.join('\n'));

// ---------- DOCX ----------
const FONT = '맑은 고딕';
const p = (text, opts = {}) => new Paragraph({ spacing: { line: 360 }, ...opts, children: [new TextRun({ text, font: FONT, size: 22, ...(opts.run || {}) })] });
const h1 = (text) => new Paragraph({ heading: HeadingLevel.HEADING_1, spacing: { before: 240, after: 120 }, children: [new TextRun({ text, font: FONT, size: 32, bold: true, color: '1E3A5F' })] });
const h2 = (text) => new Paragraph({ heading: HeadingLevel.HEADING_2, spacing: { before: 200, after: 80 }, children: [new TextRun({ text, font: FONT, size: 26, bold: true })] });
const border = { style: BorderStyle.SINGLE, size: 4, color: 'BFBFBF' };
const borders = { top: border, bottom: border, left: border, right: border };
const cell = (text, w, head) => new TableCell({
  width: { size: w, type: WidthType.DXA }, borders,
  shading: head ? { fill: '1E3A5F', type: ShadingType.CLEAR, color: 'auto' } : undefined,
  margins: { top: 60, bottom: 60, left: 100, right: 100 },
  children: [new Paragraph({ children: [new TextRun({ text, font: FONT, size: 20, bold: !!head, color: head ? 'FFFFFF' : '000000' })] })],
});
const table = (headers, rows, widths) => new Table({
  width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA }, columnWidths: widths,
  rows: [new TableRow({ tableHeader: true, children: headers.map((h, i) => cell(h, widths[i], true)) }),
    ...rows.map((r) => new TableRow({ children: r.map((t, i) => cell(String(t), widths[i])) }))],
});

const body = [];
body.push(new Paragraph({ spacing: { before: 3000 }, alignment: AlignmentType.CENTER, children: [new TextRun({ text: '교통기술사 일일 예상문제 50선', font: FONT, size: 48, bold: true, color: '1E3A5F' })] }));
body.push(p(d.dateKo, { alignment: AlignmentType.CENTER, run: { size: 28 } }));
body.push(p('“기출분석 × 정책동향 × 첨단모빌리티”', { alignment: AlignmentType.CENTER, run: { size: 24, italics: true } }));
body.push(p(`시험까지 D-${d.dday} · ${d.exam}`, { alignment: AlignmentType.CENTER, run: { size: 20, color: '666666' } }));
body.push(new Paragraph({ children: [new PageBreak()] }));
body.push(h1('출제 근거 분석 요약'));
body.push(table(['구분', '반영 내용', '문항'], d.analysis, [1600, 6426, 1000]));
body.push(p(''));
body.push(table(['카테고리', '서술', '비교·분석', '계산', '사례', '★/★★/★★★'], d.categories.map((c) => {
  const t = (k) => c.qs.filter((q) => q.type.startsWith(k)).length;
  const l = (n) => c.qs.filter((q) => q.lv === n).length;
  return [`${c.id} ${c.name}`, t('서술'), t('비교'), t('계산'), t('사례'), `${l(1)}/${l(2)}/${l(3)}`];
}), [2826, 1100, 1300, 1100, 1100, 1600]));
for (const c of d.categories) {
  body.push(new Paragraph({ children: [new PageBreak()] }));
  body.push(h1(`[카테고리 ${c.id}] ${c.name} (5문항)`));
  c.qs.forEach((q, i) => {
    body.push(h2(`[${c.id}-${i + 1}] ${stars(q.lv)}  ${q.type}`));
    body.push(p(q.q));
    body.push(table(['항목', '내용'], [['핵심 키워드', q.kw], ['참고법규', q.law], ['해외기준', q.intl], ['출제 근거', q.basis]], [1800, 7226]));
  });
}
body.push(new Paragraph({ children: [new PageBreak()] }));
body.push(h1('오늘의 학습 가이드'));
body.push(p(`✅ 필수 정복 (★☆☆): ${byLv(1).join(', ')}`));
body.push(p(`⚡ 집중 학습 (★★☆): ${byLv(2).join(', ')}`));
body.push(p(`🚀 심화 도전 (★★★): ${byLv(3).join(', ')}`));
body.push(h2('핵심 암기 포인트'));
d.memo.forEach((m, i) => body.push(p(`${i + 1}. ${m}`)));
body.push(h2('내일 예고'));
body.push(p(d.tomorrow));
body.push(h1('주목 논문 (원문 PDF 링크)'));
body.push(table(['논문', 'PDF'], d.papers.map((x) => [x[0], x[2]]), [5026, 4000]));
body.push(h1('핵심 참고문헌·출처'));
body.push(table(['자료', 'URL'], d.sources, [3526, 5500]));
body.push(p('※ 계산형 수치는 가상 수치 적용. 법규·지침은 최신 개정본 확인 필요.', { run: { size: 18, color: '666666' } }));

const doc = new Document({
  styles: { default: { document: { run: { font: FONT, size: 22 } } } },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } }, children: body }],
});
Packer.toBuffer(doc).then((b) => {
  fs.writeFileSync(path.join(outDir, `교통기술사_일일예상문제_${ymd}.docx`), b);
  console.log('done', d.categories.reduce((n, c) => n + c.qs.length, 0), 'questions');
});
