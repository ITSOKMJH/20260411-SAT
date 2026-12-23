const fs=require('fs');
const {Document,Packer,Paragraph,TextRun,HeadingLevel,Table,TableRow,TableCell,WidthType,ShadingType,AlignmentType,PageBreak,BorderStyle}=require('docx');
const [,,jsonPath,dateStr,outDocx,outMd]=process.argv;
const Q=JSON.parse(fs.readFileSync(jsonPath,'utf8'));
const CATS={A:'교통신호·교차로',B:'교통수요·계획',C:'도로설계·용량',D:'대중교통·환승',E:'ITS·스마트교통',F:'자율주행·미래모빌리티',G:'교통안전·도로안전',H:'교통투자·평가',I:'교통정책·법규',J:'AI·빅데이터·융합'};
const star=d=>'★'.repeat(d)+'☆'.repeat(3-d);
const [Y,M,D]=dateStr.split('-');
const F='맑은 고딕';
const P=(t,o={})=>new Paragraph({spacing:{line:360,after:80},...o,children:[new TextRun({text:t,font:F,size:o.size||22,bold:o.bold,color:o.color})]});
const W=9026;
const cell=(t,w,h)=>new TableCell({width:{size:w,type:WidthType.DXA},shading:h?{type:ShadingType.CLEAR,fill:'1E3A5F',color:'auto'}:undefined,children:[new Paragraph({children:[new TextRun({text:t,font:F,size:20,bold:!!h,color:h?'FFFFFF':undefined})]})]});
const table=(rows,ws)=>new Table({width:{size:W,type:WidthType.DXA},columnWidths:ws,rows:rows.map((r,i)=>new TableRow({children:r.map((c,j)=>cell(c,ws[j],i===0))}))});
const analysis=[['구분','반영 내용','문항'],
['기출 반영','신호최적화·수요모형·기하구조·스키드마크·B/C 등 110~138회 고빈도 주제','A-1,A-3,A-4,B-1,B-2,C-1~C-3,G-1,G-3,H-2,H-3 등 20문항'],
['정책 반영','2027 국토부 예산 확정(69.4조, 2026.12.2), 자율주행 레벨4 상용화(2027), 국가도로·철도망 신규 수립','B-5,D-4,F-2,H-1,H-4,I-1,I-2,I-4,I-5 등 10문항'],
['첨단기술','Neo K-UAM 그랜드챌린지 출범(2026.12.8), C-V2X, 로보택시, CAV 용량','A-5,C-4,E-1,E-3,F-1,F-3~F-5,H-5 등 9문항'],
['미디어·지자체','기후동행카드·K-패스, 준공영제 재정, PM 규제, 고령운전자, 2차사고, 지하도로, 스마트교차로','C-5,D-3,D-5,E-4,E-5,G-2,G-5,I-3 등 6문항'],
['신규 트렌드','AI 기본법 시행, 딥러닝 예측, 피지컬 AI, 물류자동화, 주차로봇','A-2,J-1~J-5 등 5문항']];
const guide=[
'필수 정복(★☆☆): A-1, A-3, B-1, B-2, C-1, C-2, D-1, D-2, E-1, E-2, F-1, G-1, H-2, I-1, J-2 → 개념·정의 암기',
'집중 학습(★★☆): A-4, B-3, C-3, G-3, H-3(계산형) 및 D-3, F-2, H-4 → 풀이 과정·비교표 연습',
'심화 도전(★★★): A-5, B-5, C-5, D-5, E-5, F-5, G-5, H-5, I-5, J-5 → 창의적 제안(결론부) 연습',
'핵심 암기 ① Webster 최적주기 C₀=(1.5L+5)/(1−Y), 유효녹색 gᵢ=(C₀−L)·yᵢ/Y',
'핵심 암기 ② 제동속도 V=√(254·d·(f±G)) [km/h], 최소곡선반경 R=V²/127(e+f)',
'핵심 암기 ③ 2027 국토부 예산 69.4조(역대 최대) 중 도로 −15.1%·철도 −4.5%, 자율주행 8,325억 → 유지관리·신기술 투자로 전환',
'내일 예고: [B] 교통수요(통행분포·중력모형)와 [E] ITS(교통정보센터·VMS) 집중'];
const refs=['국토교통부, 도로용량편람(2023)','국토교통부, 교통시설 투자평가지침(제7차)','기획재정부·KDI, 예비타당성조사 운용지침','TRB, Highway Capacity Manual 7th Ed.(2022)','AASHTO, Highway Safety Manual 2nd Ed.','AASHTO, A Policy on Geometric Design 8th Ed.(2024)','ITE, Trip Generation Manual 11th Ed.','국토교통부 보도자료: 2027년 예산 확정(2026.12), 제10차 UAM Team Korea 본협의체(2026.12.8)'];
const ch=[];
ch.push(new Paragraph({spacing:{before:3000},alignment:AlignmentType.CENTER,children:[new TextRun({text:'교통기술사 일일 예상문제 50선',font:F,size:48,bold:true,color:'1E3A5F'})]}));
ch.push(P(`${Y}년 ${M}월 ${D}일`,{alignment:AlignmentType.CENTER,size:28}));
ch.push(P('"기출분석 × 정책동향 × 첨단모빌리티 × 미디어이슈"',{alignment:AlignmentType.CENTER,size:24,color:'555555'}));
ch.push(P('※ 계산문제의 수치는 가상 수치이며, 기출 근거는 공개 자료 기준 순환 주제 풀(110~138회)에 따름',{alignment:AlignmentType.CENTER,size:18,color:'888888'}));
ch.push(new Paragraph({children:[new PageBreak()]}));
ch.push(new Paragraph({heading:HeadingLevel.HEADING_1,children:[new TextRun({text:'출제 근거 분석 요약',font:F})]}));
ch.push(table(analysis,[1500,5026,2500]));
ch.push(P(''));
ch.push(table([['유형','문항수','난이도','문항수'],['서술형','25','★☆☆ 기본','15'],['비교·분석형','15','★★☆ 중급','25'],['계산·수식형','5','★★★ 심화','10'],['사례적용형','5','합계','50']],[2756,1757,2756,1757]));
const md=[`# 📅 ${Y}년 ${M}월 ${D}일 교통기술사 일일 예상문제 50선`,'','생성 기준: 기출분석 + 정책동향 + 첨단모빌리티 + 미디어이슈 · 계산문제 수치는 가상 수치',''];
for(const c of Object.keys(CATS)){
  ch.push(new Paragraph({children:[new PageBreak()]}));
  ch.push(new Paragraph({heading:HeadingLevel.HEADING_1,children:[new TextRun({text:`[카테고리 ${c}] ${CATS[c]} (5문항)`,font:F})]}));
  md.push(`## [${c}] ${CATS[c]}`,'');
  for(const q of Q.filter(x=>x.id[0]===c)){
    const h=`[${q.id}] ${star(q.d)} ${CATS[c]} | ${q.t}`;
    ch.push(new Paragraph({heading:HeadingLevel.HEADING_2,border:{bottom:{style:BorderStyle.SINGLE,size:6,color:'1E3A5F',space:1}},children:[new TextRun({text:h,font:F})]}));
    ch.push(P(q.q));
    ch.push(P('📌 핵심 키워드: '+q.kw,{size:20}));ch.push(P('📎 참고법규: '+q.law,{size:20}));ch.push(P('🌐 해외기준: '+q.intl,{size:20}));ch.push(P('⭐ 출제 근거: '+q.b,{size:20,color:'1E3A5F'}));
    md.push(`### ${h}`,'',q.q,'',`- 📌 핵심 키워드: ${q.kw}`,`- 📎 참고법규: ${q.law}`,`- 🌐 해외기준: ${q.intl}`,`- ⭐ 출제 근거: ${q.b}`,'');
  }
}
ch.push(new Paragraph({children:[new PageBreak()]}));
ch.push(new Paragraph({heading:HeadingLevel.HEADING_1,children:[new TextRun({text:'오늘의 학습 가이드',font:F})]}));
guide.forEach(g=>ch.push(P(g)));
ch.push(new Paragraph({heading:HeadingLevel.HEADING_1,children:[new TextRun({text:'핵심 참고문헌',font:F})]}));
refs.forEach((r,i)=>ch.push(P(`${i+1}. ${r}`)));
md.push('## 📊 출제 근거 분석','','| 구분 | 반영 내용 | 문항 |','|---|---|---|',...analysis.slice(1).map(r=>`| ${r.join(' | ')} |`),'','## 📚 학습 가이드','',...guide.map(g=>'- '+g),'','## 참고문헌','',...refs.map((r,i)=>`${i+1}. ${r}`),'');
const doc=new Document({styles:{default:{document:{run:{font:F,size:22}},heading1:{run:{font:F,size:32,bold:true,color:'1E3A5F'},paragraph:{spacing:{before:240,after:160},keepNext:true}},heading2:{run:{font:F,size:26,bold:true},paragraph:{spacing:{before:240,after:120},keepNext:true}}}},
sections:[{properties:{page:{size:{width:11906,height:16838},margin:{top:1440,bottom:1440,left:1440,right:1440}}},children:ch}]});
Packer.toBuffer(doc).then(b=>{fs.writeFileSync(outDocx,b);fs.writeFileSync(outMd,md.join('\n'));console.log('ok',b.length)});
