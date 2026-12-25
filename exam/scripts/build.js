const fs=require('fs');const path=require('path');
const D=require('docx');
const {Document,Packer,Paragraph,TextRun,Table,TableRow,TableCell,WidthType,ShadingType,AlignmentType,HeadingLevel,PageBreak,BorderStyle}=D;
const date=process.argv[2]; const q=require(process.argv[3]); const outDir=process.argv[4];
const [Y,M,Dd]=date.split('-');
const CATS={A:"교통신호·교차로",B:"교통수요·계획",C:"도로설계·용량",D:"대중교통·환승",E:"ITS·스마트교통",F:"자율주행·미래모빌리티",G:"교통안전·도로안전",H:"교통투자·평가",I:"교통정책·법규",J:"AI·빅데이터·융합"};
const star=l=>"★".repeat(l)+"☆".repeat(3-l);
const meta=require(process.argv[5]);
// Markdown
let md=`# 📅 ${Y}년 ${+M}월 ${+Dd}일 교통기술사 일일 예상문제 50선\n\n생성 기준: 기출분석 + 정책동향 + 첨단모빌리티 + 미디어이슈  \n시험까지: ${meta.dday}\n\n`;
for(const k of Object.keys(CATS)){md+=`## [${k}] ${CATS[k]}\n\n`;
 for(const x of q.filter(x=>x.cat===k)){md+=`### [${x.id}] ${star(x.lv)} ${CATS[k]} | ${x.t}\n\n${x.q}\n\n- 📌 핵심 키워드: ${x.kw}\n- 📎 참고법규: ${x.law}\n- 🌐 해외기준: ${x.intl}\n- ⭐ 출제 근거: ${x.src}\n\n`;}}
md+=`## 📊 오늘의 출제 근거 분석\n\n`+meta.basis.map(b=>`- **【${b[0]}】** ${b[1]} → ${b[2]}문항`).join('\n')+`\n\n## 📚 오늘의 학습 전략\n\n`;
const ids=l=>q.filter(x=>x.lv===l).map(x=>x.id).join(', ');
md+=`- ✅ 필수 정복 (★☆☆): ${ids(1)} → 개념 암기 우선\n- ⚡ 집중 학습 (★★☆): ${ids(2)} → 비교표 작성 연습\n- 🚀 심화 도전 (★★★): ${ids(3)} → 창의적 제안 연습\n\n### 💡 핵심 암기 포인트\n`+meta.memo.map((m,i)=>`${i+1}. ${m}`).join('\n')+`\n\n### 📅 내일 예고 주제\n${meta.tomorrow}\n\n## 📖 핵심 참고자료\n`+meta.refs.map(r=>`- [${r[0]}](${r[1]})`).join('\n')+`\n\n> 기출 회차 표기는 한국산업인력공단 공개자료(110~138회) 패턴 기반이며, 계산문제의 수치는 가상 수치입니다. 법령·지침 명칭과 개정연도는 최신본을 다시 확인하세요.\n`;
fs.writeFileSync(path.join(outDir,`교통기술사_일일예상문제_${Y}${M}${Dd}.md`),md);
// DOCX
const F="맑은 고딕";const r=(t,o={})=>new TextRun({text:t,font:F,...o});
const p=(t,o={},ro={})=>new Paragraph({children:[r(t,ro)],spacing:{line:360,after:80},...o});
const cell=(t,w,h)=>new TableCell({width:{size:w,type:WidthType.DXA},shading:h?{type:ShadingType.CLEAR,fill:"1E3A5F",color:"auto"}:undefined,children:[new Paragraph({children:[r(t,h?{bold:true,color:"FFFFFF",size:20}:{size:20})]})]});
const table=(rows,ws)=>new Table({width:{size:ws.reduce((a,b)=>a+b),type:WidthType.DXA},columnWidths:ws,rows:rows.map((row,i)=>new TableRow({children:row.map((t,j)=>cell(String(t),ws[j],i===0))}))});
const ch=[];
ch.push(new Paragraph({spacing:{before:3000,after:400},alignment:AlignmentType.CENTER,children:[r("교통기술사 일일 예상문제 50선",{bold:true,size:48,color:"1E3A5F"})]}));
ch.push(p(`${Y}년 ${+M}월 ${+Dd}일`,{alignment:AlignmentType.CENTER},{size:32}));
ch.push(p("“기출분석 × 정책동향 × 첨단모빌리티”",{alignment:AlignmentType.CENTER},{size:26,italics:true}));
ch.push(p(`시험까지: ${meta.dday}`,{alignment:AlignmentType.CENTER},{size:22}));
ch.push(new Paragraph({children:[new PageBreak()]}));
ch.push(new Paragraph({heading:HeadingLevel.HEADING_1,children:[r("출제 근거 분석 요약")]}));
ch.push(table([["구분","반영 내용","문항수"],...meta.basis],[1800,5826,1400]));
const cnt=k=>Object.entries(q.reduce((m,x)=>(m[x[k]]=(m[x[k]]||0)+1,m),{}));
ch.push(p(""));ch.push(table([["유형","문항수"],...cnt('t')],[5000,4026]));
ch.push(p(""));ch.push(table([["난이도","문항수"],...cnt('lv').map(([l,n])=>[star(+l),n])],[5000,4026]));
for(const k of Object.keys(CATS)){ch.push(new Paragraph({children:[new PageBreak()]}));
 ch.push(new Paragraph({heading:HeadingLevel.HEADING_1,children:[r(`[카테고리 ${k}] ${CATS[k]} (5문항)`)]}));
 for(const x of q.filter(x=>x.cat===k)){
  ch.push(new Paragraph({heading:HeadingLevel.HEADING_2,children:[r(`[${x.id}] ${star(x.lv)} | ${x.t}`)]}));
  ch.push(p(x.q));
  for(const [lab,v] of [["핵심 키워드",x.kw],["참고법규",x.law],["해외기준",x.intl],["출제 근거",x.src]])
   ch.push(new Paragraph({spacing:{line:300,after:40},indent:{left:360},children:[r(lab+": ",{bold:true,size:20,color:"1E3A5F"}),r(v,{size:20})]}));
 }}
ch.push(new Paragraph({children:[new PageBreak()]}));
ch.push(new Paragraph({heading:HeadingLevel.HEADING_1,children:[r("오늘의 학습 가이드")]}));
ch.push(p(`필수 정복(★☆☆): ${ids(1)}`));ch.push(p(`집중 학습(★★☆): ${ids(2)}`));ch.push(p(`심화 도전(★★★): ${ids(3)}`));
ch.push(new Paragraph({heading:HeadingLevel.HEADING_2,children:[r("핵심 암기 포인트")]}));
meta.memo.forEach((m,i)=>ch.push(p(`${i+1}. ${m}`)));
ch.push(new Paragraph({heading:HeadingLevel.HEADING_2,children:[r("내일 예고 주제")]}));ch.push(p(meta.tomorrow));
ch.push(new Paragraph({heading:HeadingLevel.HEADING_1,children:[r("핵심 참고문헌")]}));
meta.refs.forEach(x=>ch.push(p(`${x[0]} — ${x[1]}`,{},{size:20})));
ch.push(p("※ 계산문제 수치는 가상 수치이며, 법령·지침은 최신 개정본을 다시 확인하십시오.",{},{size:18,italics:true}));
const doc=new Document({styles:{default:{document:{run:{font:F,size:22}},
 heading1:{run:{font:F,size:32,bold:true,color:"1E3A5F"},paragraph:{spacing:{before:240,after:160},keepNext:true}},
 heading2:{run:{font:F,size:26,bold:true},paragraph:{spacing:{before:240,after:80},keepNext:true}}}},
 sections:[{properties:{page:{size:{width:11906,height:16838},margin:{top:1440,bottom:1440,left:1440,right:1440}}},children:ch}]});
Packer.toBuffer(doc).then(b=>fs.writeFileSync(path.join(outDir,`교통기술사_일일예상문제_${Y}${M}${Dd}.docx`),b));
