#!/usr/bin/env node
/* 문서 자동화 — AI 파이프라인 점검(키 없이, 가짜 제공자로):
   계획 → 조사(확인 안 된 출처 제외) → 작성 → 자동 검증(수식 오류 발견) → 보완 → 재검증
   node tests/qa_ai_mock.js  (종료코드 0 = 통과) */
const fs = require('fs'), vm = require('vm'), path = require('path');
const ROOT = path.join(__dirname, '..', 'js') + path.sep;
globalThis.window = globalThis; globalThis.document = undefined;
['ai-engine','core','zip','formula','xlsx-adv','xlsx-pivot','xlsx-grid','xlsx','docx','chartkit','pptx','design-packs','design','style','prompt','analyze','compose','sheet']
  .forEach(m => vm.runInThisContext(fs.readFileSync(ROOT + m + '.js', 'utf8'), { filename: m + '.js' }));
const ATC = globalThis.ATC;
const OUT = path.join(__dirname, 'out', 'ai'); fs.mkdirSync(OUT, { recursive: true });
let calls=[];
const J=o=>JSON.stringify(o);
const excelSpec=(broken)=>({title:'판매 분석',sheets:[{name:'데이터',ranges:[{at:'A1',table:'T1'}],styles:[{range:'A1:C1',style:'header'}]},
 {name:'분석',cells:{A1:'지역별 합계',A3:'지역',B3:'합계',A4:'=UNIQUE(데이터!A2:A7)',B4:'=SUMIFS(데이터!C2:C7,데이터!A2:A7,A4#)',D3:'총합',D4: broken?'=SUMM(B4#)':'=SUM(B4#)'},
  charts:[{type:'col',title:'지역별',categories:'A4:A6',series:[{name:'합계',values:'B4:B6'}],at:'F3'}]}],coverage:[{id:'R2',where:'분석'}]});
const provider={label:'Mock',name:'mock',
 webTools:()=>[{type:'web_search_20260318',name:'web_search'}],
 retrieved:(blocks)=>({'kosis.kr/stat':{url:'https://kosis.kr/stat',title:'KOSIS'}}),
 toolErrors:()=>[], searches:()=>[{tool:'web_search',query:'소매판매'}],
 async call(o){
  calls.push(o.system.slice(0,40));
  const s=o.system;
  if(s.startsWith('You are the planning')) return {text:'```json\n'+J({title:'지역별 판매 분석',topic:'판매',requirements:[{id:'R1',text:'PPT 5장',docs:['ppt']},{id:'R2',text:'엑셀에 지역별 합계와 차트',docs:['excel']},{id:'R3',text:'최신 소매판매 통계 반영',docs:['ppt','excel']}],needsResearch:true,researchQuestions:['2026 소매판매 증가율'],length:{pptSlides:5}})+'\n```',blocks:[],usage:{input:10,output:10}};
  if(s.startsWith('You are the research')) return {text:'조사 끝.\n'+J({summary:'요약',sources:[{id:1,title:'KOSIS',url:'https://kosis.kr/stat'},{id:2,title:'가짜',url:'https://fake.example.com/x'}],findings:[{fact:'2026년 10월 소매판매 +1.2%',source:1},{fact:'지어낸 수치',source:2}],gaps:[]}),blocks:[],usage:{input:5,output:5}};
  if(s.startsWith('You are the authoring')){
    if(o.user.includes('Excel spec')) return {text:J(excelSpec(true)),usage:{input:1,output:1}};
    if(o.user.includes('PowerPoint spec')) return {text:J({title:'판매 분석',slides:[{layout:'summary',title:'요약',lead:'x',bullets:['a']},{layout:'chart',title:'추이',chart:{type:'col',cats:['A','B'],series:[{name:'s',values:[1]}]}}],coverage:[{id:'R1',where:'all'}]}),usage:{input:1,output:1}};
  }
  if(s.startsWith('You are the verification')){
    const second=calls.filter(c=>c.startsWith('You are the verification')).length>1;
    return {text:J({results:[{id:'R1',status:second?'met':'partial',evidence:'',fix:'슬라이드 수 맞추기'},{id:'R2',status:'met',evidence:'분석 시트'},{id:'R3',status:'met',evidence:'요약 슬라이드'}],problems:[]}),usage:{input:1,output:1}};
  }
  if(s.startsWith('You are the repair')){
    if(o.user.includes('Excel spec')) { if(!o.user.includes('SUMM')) throw new Error('repair did not get issue'); return {text:J(excelSpec(false)),usage:{input:1,output:1}}; }
    return {text:J({title:'판매 분석',slides:[{layout:'summary',title:'요약',lead:'x',bullets:['a']},{layout:'chart',title:'추이',chart:{type:'col',cats:['A','B'],series:[{name:'s',values:[1,2]}]}},{layout:'bullets',title:'b',bullets:['x']}]}),usage:{input:1,output:1}};
  }
  throw new Error('unexpected '+s.slice(0,30));
 }};
const ctx={tables:[{name:'판매.xlsx · 시트1',headers:['지역','월','매출'],rows:[['서울','1월',100],['부산','1월',80],['서울','2월',120],['대구','2월',60],['부산','2월',90],['대구','1월',70]]}],docs:[],images:[]};
(async()=>{
 const ev=[];
 const r=await ATC.ai.run({prompt:'지역별 판매 분석 PPT 5장과 엑셀 만들어줘. 최신 소매판매 통계도 넣어줘',targets:['ppt','excel'],ctx,web:true,dateLabel:'2026년 12월 17일'},{customProvider:provider},e=>ev.push(e.phase+':'+e.status+' '+(e.message||'')));
 console.log(ev.join('\n'));
 console.log('checklist',r.checklist.map(c=>c.id+'='+c.status).join(' '));
 console.log('sources',r.research.sources.map(s=>s.url), 'dropped',r.research.dropped);
 console.log('issues after repair',r.issues);
 const p=r.excelPrep; console.log('D4=',ATC.formula.display(p.book.result('분석','D4')),'A5=',ATC.formula.display(p.book.result('분석','A5')));
 fs.writeFileSync(path.join(OUT,'ai.xlsx'),Buffer.from(ATC.xlsx.build({title:'x',gridPrep:p})));
 fs.writeFileSync(path.join(OUT,'ai.pptx'),Buffer.from(ATC.pptx.build(r.reports.ppt)));
 console.log('slides', r.reports.ppt.slides.map(s=>s.layout));
 console.log('calls',calls.length);
 const ok = r.checklist.every(c=>c.status==='met') && r.research.dropped===1 && !r.issues.some(x=>x.level==='error') &&
   ATC.formula.display(p.book.result('분석','D4'))==='520' && r.reports.ppt.slides.length===3;
 console.log(ok ? 'PASS' : 'FAIL'); process.exitCode = ok ? 0 : 1;
})().catch(e=>{console.error('FAIL',e);process.exit(1)});
