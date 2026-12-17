#!/usr/bin/env node
/* 문서 자동화 — 엑셀 수식 엔진 점검: node tests/qa_formula.js (종료코드 0 = 전부 통과) */
require(require('path').join(__dirname, '..', 'js', 'formula.js'));
const F = globalThis.ATC.formula;
const cells = {
  A1:'이름',B1:'부서',C1:'점수',D1:'입사일',
  A2:'김철수',B2:'영업',C2:85,D2:'=DATE(2020,3,15)',
  A3:'이영희',B3:'개발',C3:62,D3:'=DATE(2021,7,1)',
  A4:'박민수',B4:'영업',C4:91,D4:'=DATE(2019,1,10)',
  A5:'최지은',B5:'인사',C5:70,D5:'=DATE(2022,11,30)',
  A6:'정우성',B6:'개발',C6:77,D6:'=DATE(2018,5,20)',
};
const tests = {
  F1:['=SUM(C2:C6)',385], F2:['=AVERAGE(C2:C6)',77], F3:['=IF(C2>=70,"합격","불합격")','합격'],
  F4:['=COUNTIF(C2:C6,">=70")',4], F5:['=SUMIFS(C2:C6,B2:B6,"영업")',176], F6:['=XLOOKUP("박민수",A2:A6,C2:C6)',91],
  F7:['=INDEX(C2:C6,MATCH("최지은",A2:A6,0))',70], F8:['=VLOOKUP("이영희",A2:C6,3,FALSE)',62], F9:['=RANK.EQ(C4,$C$2:$C$6)',1],
  F10:['=IFS(C3>=90,"A",C3>=80,"B",C3>=70,"C",TRUE,"D")','D'], F11:['=TEXTJOIN(", ",TRUE,UNIQUE(B2:B6))','영업, 개발, 인사'],
  F12:['=LET(x,SUM(C2:C6),y,COUNT(C2:C6),x/y)',77], F13:['=SUMPRODUCT((B2:B6="개발")*(C2:C6))',139],
  F14:['=MAXIFS(C2:C6,B2:B6,"개발")',77], F15:['=AVERAGEIFS(C2:C6,B2:B6,"영업",C2:C6,">80")',88],
  F16:['=DATEDIF(D4,DATE(2026,12,17),"Y")',7], F17:['=TEXT(D2,"yyyy-mm-dd")','2020-03-15'], F18:['=TEXT(1234567.891,"#,##0.00")','1,234,567.89'],
  F19:['=ROUND(PMT(0.05/12,36,-10000000),0)',299709], F20:['=ROUND(IRR({-1000,300,400,500}),3)',0.089],
  F21:['=NETWORKDAYS(DATE(2026,12,1),DATE(2026,12,31))',23], F22:['=EOMONTH(DATE(2026,2,10),0)-DATE(2026,2,1)',27],
  F23:['=IFERROR(VLOOKUP("없음",A2:C6,3,FALSE),"없음")','없음'], F24:['=SWITCH(B5,"인사","HR","개발","Dev","기타")','HR'],
  F25:['=XLOOKUP(75,C2:C6,A2:A6,"-",1)','정우성'], F26:['=PERCENTILE.INC(C2:C6,0.5)',77], F27:['=ROUND(STDEV.S(C2:C6),4)',11.5542],
  F28:['=LEFT(A2,1)&"**"','김**'], F29:['=COUNTIFS(B2:B6,"개발",C2:C6,"<70")',1], F30:['=MEDIAN(C2:C6)',77],
  F31:['=REDUCE(0,C2:C6,LAMBDA(a,b,a+b))',385], F32:['=ROUND(NPV(0.1,100,200,300),2)',481.59],
  F33:['=TEXT(0.256,"0.0%")','25.6%'], F34:['=CONCAT("A",1,TRUE)','A1TRUE'], F35:['=SUBSTITUTE("a-b-c","-","/")','a/b/c'],
  F36:['=XMATCH(91,C2:C6)',3], F37:['=MOD(-7,3)',2], F38:['=WEEKDAY(DATE(2026,12,17))',5],
  F39:['=ROWS(FILTER(A2:A6,C2:C6>=80))',2], F40:['=SUM(SEQUENCE(10))',55], F41:['=INDEX(SORT(C2:C6,1,-1),1)',91],
  F42:['=LARGE(C2:C6,2)',85], F43:['=AND(C2>80,B2="영업")',true], F44:['=YEAR(EDATE(D2,12))',2021],
  F45:['=CHOOSE(2,"a","b","c")','b'], F46:['=SUM(INDIRECT("C2:C3"))',147], F47:['=SUM(OFFSET(C2,1,0,2,1))',153],
  F48:['=TEXT(D2,"yyyy년 m월 d일")','2020년 3월 15일'], F49:['=AGGREGATE(9,6,C2:C6)',385], F50:['=SUBTOTAL(9,C2:C6)',385],
  F51:['=ROUND(FORECAST.LINEAR(6,C2:C6,{1;2;3;4;5}),2)',74.6], F52:['=ROUND(CORREL(C2:C6,{1;2;3;4;5}),4)',-0.1095],
};
Object.entries(tests).forEach(([k,[f]])=>cells[k]=f);
cells.H2='=FILTER(A2:C6,C2:C6>=80)'; cells.L2='=SORTBY(A2:A6,C2:C6,-1)'; cells.M2='=SUM(L2#)'; cells.N2='=UNIQUE(B2:B6)';
cells.O2='=C2:C6*2';
const book = new F.Book([{name:'데이터', cells}]).recalc();
let fail=0;
for (const [k,[f,exp]] of Object.entries(tests)) {
  const got = book.result('데이터', k);
  const ok = typeof exp==='number' ? Math.abs(got-exp)<1e-6 : got===exp;
  if(!ok){fail++; console.log('FAIL',k,f,'got',F.display(got),'exp',exp);}
}
console.log('H2..', [ 'H2','I2','J2','H3','I3'].map(a=>F.display(book.result('데이터',a))));
console.log('L', ['L2','L3','L6'].map(a=>F.display(book.result('데이터',a))), 'M2', F.display(book.result('데이터','M2')));
console.log('N', ['N2','N3','N4','N5'].map(a=>F.display(book.result('데이터',a))), 'O', ['O2','O6'].map(a=>F.display(book.result('데이터',a))));
console.log('toFile:', F.toFile('=LET(x,SUM(C2:C6),y,FILTER(A2:A6,C2:C6>x/5),TEXTJOIN(",",TRUE,y))'));
console.log('toFile:', F.toFile("=XLOOKUP(A2,'원본 데이터'!A:A,'원본 데이터'!C:C,\"\")+SUM(L2#)+RANK.EQ(C2,C$2:C$6)"));
console.log('check:', JSON.stringify(F.check('=FOOBAR(1)')), JSON.stringify(F.check('=SUM(1,')));
console.log(Object.keys(tests).length, 'tests,', fail, 'failed;', F.functionList().length, 'functions');
process.exitCode = fail ? 1 : 0;
