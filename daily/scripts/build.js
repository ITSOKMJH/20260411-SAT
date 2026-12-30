const fs=require('fs');const path=require('path');
const D=require(path.resolve(process.argv[2]));const outDir=process.argv[3];
const {Document,Packer,Paragraph,TextRun,Table,TableRow,TableCell,WidthType,ShadingType,HeadingLevel,AlignmentType,PageBreak,BorderStyle}=require('docx');
const star=n=>'★'.repeat(n)+'☆'.repeat(3-n);
const [y,m,dd]=D.date.split('-');const ymd=`${y}년 ${m}월 ${dd}일`;
const F="맑은 고딕";
const examDate=new Date('2027-01-31');const dday=Math.round((examDate-new Date(D.date))/864e5);
const extra=D.extra;
const P=(text,o={})=>new Paragraph({spacing:{line:360,after:80},...o.p,children:[new TextRun({text,font:F,size:o.size||22,bold:o.bold,color:o.color})]});
const cell=(t,w,hdr)=>new TableCell({width:{size:w,type:WidthType.DXA},shading:hdr?{type:ShadingType.CLEAR,color:"auto",fill:"1E3A5F"}:undefined,children:[new Paragraph({children:[new TextRun({text:t,font:F,size:20,bold:hdr,color:hdr?"FFFFFF":undefined})]})]});
const table=(rows,widths)=>new Table({width:{size:widths.reduce((a,b)=>a+b),type:WidthType.DXA},columnWidths:widths,rows:rows.map((r,i)=>new TableRow({children:r.map((t,j)=>cell(t,widths[j],i===0))}))});
const ch=[];
ch.push(new Paragraph({spacing:{before:3000},alignment:AlignmentType.CENTER,children:[new TextRun({text:"교통기술사 일일 예상문제 50선",font:F,size:48,bold:true,color:"1E3A5F"})]}));
ch.push(new Paragraph({alignment:AlignmentType.CENTER,spacing:{before:400},children:[new TextRun({text:ymd,font:F,size:32})]}));
ch.push(new Paragraph({alignment:AlignmentType.CENTER,spacing:{before:300},children:[new TextRun({text:"“기출분석 × 정책동향 × 첨단모빌리티 × 미디어이슈”",font:F,size:26,italics:true})]}));
ch.push(new Paragraph({alignment:AlignmentType.CENTER,spacing:{before:300},children:[new TextRun({text:`목표 시험일(2027년 제1회 필기, 1월 말 가정)까지 D-${dday}`,font:F,size:22})]}));
ch.push(new Paragraph({children:[new PageBreak()]}));
ch.push(new Paragraph({heading:HeadingLevel.HEADING_1,children:[new TextRun("출제 근거 분석 요약")]}));
ch.push(table([["구분","반영 내용","문항"],...extra.basis],[1800,5826,1400]));
ch.push(P(""));
const types={};D.qs.forEach(q=>types[q.t]=(types[q.t]||0)+1);const diffs={};D.qs.forEach(q=>diffs[q.d]=(diffs[q.d]||0)+1);
ch.push(table([["유형","문항","난이도","문항"],["서술형",String(types["서술형"]),"★☆☆ 기본",String(diffs[1])],["비교·분석형",String(types["비교·분석형"]),"★★☆ 중급",String(diffs[2])],["계산·수식형",String(types["계산·수식형"]),"★★★ 심화",String(diffs[3])],["사례적용형",String(types["사례적용형"]),"합계","50"]],[2400,2113,2400,2113]));
for(const k of Object.keys(D.cats)){
 ch.push(new Paragraph({children:[new PageBreak()]}));
 ch.push(new Paragraph({heading:HeadingLevel.HEADING_1,children:[new TextRun(`[카테고리 ${k}] ${D.cats[k]} (5문항)`)]}));
 for(const q of D.qs.filter(q=>q.id[0]===k)){
  ch.push(new Paragraph({heading:HeadingLevel.HEADING_2,children:[new TextRun(`[${q.id}] ${star(q.d)} ${q.t}`)]}));
  ch.push(P(q.q));
  ch.push(P(`📌 핵심 키워드: ${q.kw}`,{size:20}));ch.push(P(`📎 참고법규: ${q.law}`,{size:20}));
  ch.push(P(`🌐 해외기준: ${q.intl}`,{size:20}));ch.push(P(`⭐ 출제 근거: ${q.b}`,{size:20,color:"1E3A5F"}));
 }
}
ch.push(new Paragraph({children:[new PageBreak()]}));
ch.push(new Paragraph({heading:HeadingLevel.HEADING_1,children:[new TextRun("오늘의 학습 가이드")]}));
extra.guide.forEach(g=>ch.push(P(g)));
ch.push(new Paragraph({heading:HeadingLevel.HEADING_1,children:[new TextRun("핵심 참고문헌 및 출처")]}));
extra.refs.forEach(g=>ch.push(P(g,{size:20})));
const doc=new Document({styles:{default:{document:{run:{font:F,size:22}},heading1:{run:{font:F,size:32,bold:true,color:"1E3A5F"},paragraph:{spacing:{before:240,after:160},keepNext:true}},heading2:{run:{font:F,size:26,bold:true},paragraph:{spacing:{before:240,after:100},keepNext:true}}}},
 sections:[{properties:{page:{size:{width:11906,height:16838},margin:{top:1440,bottom:1440,left:1440,right:1440}}},children:ch}]});
const base=`교통기술사_일일예상문제_${y}${m}${dd}`;
Packer.toBuffer(doc).then(b=>{fs.writeFileSync(path.join(outDir,base+'.docx'),b);
 let md=`# 📅 ${ymd} 교통기술사 일일 예상문제 50선\n\n생성 기준: 기출분석 + 정책동향 + 첨단모빌리티 + 미디어이슈  \n시험까지: D-${dday} (2027년 제1회 필기 1월 말 가정)\n\n`;
 for(const k of Object.keys(D.cats)){md+=`## [${k}] ${D.cats[k]}\n\n`;for(const q of D.qs.filter(q=>q.id[0]===k)){md+=`### [${q.id}] ${star(q.d)} ${D.cats[k]} | ${q.t}\n\n${q.q}\n\n- 📌 핵심 키워드: ${q.kw}\n- 📎 참고법규: ${q.law}\n- 🌐 해외기준: ${q.intl}\n- ⭐ 출제 근거: ${q.b}\n\n`}}
 md+=`## 📊 오늘의 출제 근거 분석\n\n| 구분 | 반영 내용 | 문항 |\n|---|---|---|\n`+extra.basis.map(r=>`| ${r.join(' | ')} |`).join('\n')+`\n\n## 📚 오늘의 학습 전략\n\n`+extra.guide.map(g=>`- ${g}`).join('\n')+`\n\n## 참고문헌 및 출처\n\n`+extra.refs.map(g=>`- ${g}`).join('\n')+'\n';
 fs.writeFileSync(path.join(outDir,base+'.md'),md);console.log('ok',base);});
