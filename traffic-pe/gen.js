const fs=require('fs');const path=require('path');
const D=require('docx');const {Document,Packer,Paragraph,TextRun,HeadingLevel,Table,TableRow,TableCell,WidthType,ShadingType,AlignmentType,PageBreak,BorderStyle}=D;
const dir=process.argv[2];const data=JSON.parse(fs.readFileSync(path.join(dir,'questions.json')));
const extra=JSON.parse(fs.readFileSync(path.join(dir,'extra.json')));
const F="맑은 고딕";const t=(s,o={})=>new TextRun({text:s,font:F,...o});
const p=(s,o={})=>new Paragraph({children:[t(s,o.run||{})],spacing:{line:360,after:80},...(o.p||{})});
const W=9026;
function table(rows,widths){return new Table({width:{size:W,type:WidthType.DXA},columnWidths:widths,rows:rows.map((r,i)=>new TableRow({children:r.map((c,j)=>new TableCell({width:{size:widths[j],type:WidthType.DXA},shading:i==0?{type:ShadingType.CLEAR,fill:"1E3A5F",color:"auto"}:undefined,margins:{top:60,bottom:60,left:100,right:100},children:[new Paragraph({children:[t(String(c),i==0?{bold:true,color:"FFFFFF",size:20}:{size:20})]})]}))}))});}
const ch=[];
ch.push(new Paragraph({spacing:{before:3000},alignment:AlignmentType.CENTER,children:[t("교통기술사 일일 예상문제 50선",{bold:true,size:48,color:"1E3A5F"})]}));
ch.push(new Paragraph({alignment:AlignmentType.CENTER,spacing:{before:400},children:[t(extra.dateKo,{size:32})]}));
ch.push(new Paragraph({alignment:AlignmentType.CENTER,spacing:{before:300},children:[t("“기출분석 × 정책동향 × 첨단모빌리티”",{italics:true,size:26})]}));
ch.push(new Paragraph({alignment:AlignmentType.CENTER,spacing:{before:300},children:[t(extra.dday,{size:22,color:"555555"})]}));
ch.push(new Paragraph({children:[new PageBreak()]}));
ch.push(new Paragraph({heading:HeadingLevel.HEADING_1,children:[t("출제 근거 분석 요약")]}));
ch.push(table([["구분","반영 내용","문항수"],...extra.basis],[1600,6226,1200]));
ch.push(p(""));
ch.push(table([["카테고리","서술형","비교·분석형","계산·수식형","사례적용형","합계"],...data.cats.map(c=>{const k=x=>c.qs.filter(q=>q[1]==x).length;return [c.id+". "+c.name,k("서술형"),k("비교·분석형"),k("계산·수식형"),k("사례적용형"),5]})],[2626,1280,1280,1280,1280,1280]));
const md=[`# 📅 ${extra.dateKo} 교통기술사 일일 예상문제 50선`,``,`생성 기준: 기출분석 + 정책동향 + 첨단모빌리티 + 미디어이슈  `,`${extra.dday}`,``];
for(const c of data.cats){
 ch.push(new Paragraph({children:[new PageBreak()]}));
 ch.push(new Paragraph({heading:HeadingLevel.HEADING_1,children:[t(`[카테고리 ${c.id}] ${c.name} (5문항)`)]}));
 md.push(`## [${c.id}] ${c.name}`,``);
 c.qs.forEach((q,i)=>{const id=`${c.id}-${i+1}`;
  ch.push(new Paragraph({heading:HeadingLevel.HEADING_2,border:{bottom:{style:BorderStyle.SINGLE,size:6,color:"1E3A5F",space:2}},children:[t(`[${id}] ${q[0]} ${c.name} | ${q[1]}`)]}));
  ch.push(p(q[2]));
  [["📌 핵심 키워드: ",q[3]],["📎 참고법규: ",q[4]],["🌐 해외기준: ",q[5]],["⭐ 출제 근거: ",q[6]]].forEach(([a,b])=>ch.push(new Paragraph({spacing:{line:300,after:40},children:[t(a,{bold:true,size:20}),t(b,{size:20,color:"333333"})]})));
  md.push(`**[${id}] ${q[0]} ${c.name} | ${q[1]}**`,``,q[2],``,`- 📌 핵심 키워드: ${q[3]}`,`- 📎 참고법규: ${q[4]}`,`- 🌐 해외기준: ${q[5]}`,`- ⭐ 출제 근거: ${q[6]}`,``);
 });}
ch.push(new Paragraph({children:[new PageBreak()]}));
ch.push(new Paragraph({heading:HeadingLevel.HEADING_1,children:[t("오늘의 학습 가이드")]}));
md.push(`## 📊 오늘의 출제 근거 분석`,``,...extra.basis.map(b=>`- 【${b[0]}】 ${b[1]} → ${b[2]}`),``,`## 📚 오늘의 학습 전략`,``);
extra.guide.forEach(g=>{ch.push(p(g));md.push(`- ${g}`)});
ch.push(new Paragraph({heading:HeadingLevel.HEADING_1,children:[t("핵심 참고문헌 및 최신 동향 출처")]}));
md.push(``,`## 🔗 참고 출처`,``);
extra.refs.forEach(r=>{ch.push(p(r,{run:{size:20}}));md.push(`- ${r}`)});
const doc=new Document({styles:{default:{document:{run:{font:F,size:22}},heading1:{run:{font:F,size:32,bold:true,color:"1E3A5F"},paragraph:{spacing:{before:240,after:160},keepNext:true}},heading2:{run:{font:F,size:26,bold:true},paragraph:{spacing:{before:240,after:100},keepNext:true}}}},
 sections:[{properties:{page:{size:{width:11906,height:16838},margin:{top:1440,bottom:1440,left:1440,right:1440}}},children:ch}]});
Packer.toBuffer(doc).then(b=>{fs.writeFileSync(path.join(dir,`교통기술사_일일예상문제_${data.date.replace(/-/g,'')}.docx`),b);fs.writeFileSync(path.join(dir,'README.md'),md.join('\n'));console.log('ok')});
