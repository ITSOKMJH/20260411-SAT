const fs=require('fs');const D=require('docx');
const {Document,Packer,Paragraph,TextRun,Table,TableRow,TableCell,WidthType,ShadingType,HeadingLevel,AlignmentType,PageBreak,BorderStyle}=D;
const date=process.argv[2], data=require('./data_'+date+'.js'), out=`교통기술사_일일예상문제_${date}.docx`;
const Y=date.slice(0,4),M=date.slice(4,6),DD=date.slice(6,8);
const CAT={A:"교통신호·교차로",B:"교통수요·계획",C:"도로설계·용량",D:"대중교통·환승",E:"ITS·스마트교통",F:"자율주행·미래모빌리티",G:"교통안전·도로안전",H:"교통투자·평가",I:"교통정책·법규",J:"AI·빅데이터·융합"};
const star=n=>"★".repeat(n)+"☆".repeat(3-n);
const F="맑은 고딕";
const p=(text,o={})=>new Paragraph({spacing:{line:360,after:80},alignment:o.align,children:[new TextRun({text,font:F,size:o.size||22,bold:o.bold,color:o.color})]});
const kv=(k,v)=>new Paragraph({spacing:{line:300,after:40},children:[new TextRun({text:k+" ",font:F,size:20,bold:true,color:"1E3A5F"}),new TextRun({text:v,font:F,size:20})]});
const W=9026;
function table(head,rows,widths){const cell=(t,h,w)=>new TableCell({width:{size:w,type:WidthType.DXA},shading:h?{type:ShadingType.CLEAR,fill:"1E3A5F",color:"auto"}:undefined,children:[new Paragraph({children:[new TextRun({text:String(t),font:F,size:19,bold:h,color:h?"FFFFFF":undefined})]})]});
 return new Table({width:{size:W,type:WidthType.DXA},columnWidths:widths,rows:[new TableRow({tableHeader:true,children:head.map((h,i)=>cell(h,true,widths[i]))}),...rows.map(r=>new TableRow({children:r.map((c,i)=>cell(c,false,widths[i]))}))]});}
const ch=[];
ch.push(new Paragraph({spacing:{before:3000}}),p("교통기술사 일일 예상문제 50선",{size:44,bold:true,align:AlignmentType.CENTER,color:"1E3A5F"}),p(`${Y}년 ${+M}월 ${+DD}일`,{size:28,align:AlignmentType.CENTER}),p("기출분석 × 정책동향 × 첨단모빌리티 × 미디어이슈",{size:24,align:AlignmentType.CENTER}),p("생성: Claude Code 자동 스케줄 (참고용 학습자료, 수치 문제는 가상 수치 적용)",{size:18,align:AlignmentType.CENTER,color:"666666"}),new Paragraph({children:[new PageBreak()]}));
ch.push(new Paragraph({heading:HeadingLevel.HEADING_1,children:[new TextRun("출제 근거 분석 요약")]}));
const A=JSON.parse(fs.readFileSync('analysis_'+date+'.json'));
ch.push(table(["구분","내용","문항수"],A.basis,[1800,6026,1200]));
ch.push(p(""));
const cnt=k=>{const m={};data.forEach(x=>m[x[k]]=(m[x[k]]||0)+1);return m};const tc=cnt('t'),dc=cnt('d');
ch.push(table(["유형/난이도","문항수"],[...Object.entries(tc),...Object.entries(dc).map(([k,v])=>[star(+k),v])],[6026,3000]));
for(const c of Object.keys(CAT)){ch.push(new Paragraph({children:[new PageBreak()]}),new Paragraph({heading:HeadingLevel.HEADING_1,children:[new TextRun(`[${c}] ${CAT[c]} (5문항)`)]}));
 for(const x of data.filter(q=>q.cat==c)){ch.push(new Paragraph({heading:HeadingLevel.HEADING_2,border:{bottom:{style:BorderStyle.SINGLE,size:6,color:"1E3A5F",space:1}},children:[new TextRun(`[${x.id}] ${star(x.d)} ${x.t}`)]}),p(x.q),kv("📌 핵심 키워드:",x.kw),kv("📎 참고법규:",x.law),kv("🌐 해외기준:",x.intl),kv("⭐ 출제 근거:",x.basis),p(""));}}
ch.push(new Paragraph({children:[new PageBreak()]}),new Paragraph({heading:HeadingLevel.HEADING_1,children:[new TextRun("오늘의 학습 가이드")]}));
A.guide.forEach(g=>ch.push(p(g)));
ch.push(new Paragraph({heading:HeadingLevel.HEADING_1,children:[new TextRun("핵심 참고문헌·출처")]}));
A.refs.forEach(r=>ch.push(p(r,{size:19})));
const doc=new Document({styles:{default:{document:{run:{font:F,size:22}}},paragraphStyles:[
 {id:"Heading1",name:"Heading 1",basedOn:"Normal",next:"Normal",quickFormat:true,run:{font:F,size:32,bold:true,color:"1E3A5F"},paragraph:{spacing:{before:240,after:160},keepNext:true,outlineLevel:0}},
 {id:"Heading2",name:"Heading 2",basedOn:"Normal",next:"Normal",quickFormat:true,run:{font:F,size:26,bold:true},paragraph:{spacing:{before:200,after:100},keepNext:true,outlineLevel:1}}]},
 sections:[{properties:{page:{size:{width:11906,height:16838},margin:{top:1440,bottom:1440,left:1440,right:1440}}},children:ch}]});
Packer.toBuffer(doc).then(b=>{fs.writeFileSync(out,b);console.log(out)});
