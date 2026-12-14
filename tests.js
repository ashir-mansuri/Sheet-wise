/* Engine test suite (tests.js). Expected results follow Microsoft Excel's documented behaviour.
 * Runs in tests.html and in Node:  node --input-type=module -e "import('./tests.js').then(t=>t.cli())"
 */
import * as E from './engine.js';
import { REGIONS } from './regions.js';
import { selfCheck, starterBook } from './grader.js';
import L1 from './lessons-1.js';
import L2 from './lessons-2.js';
import L3 from './lessons-3.js';
import L4 from './lessons-4.js';
import L5 from './lessons-5.js';
import ch1 from './story-1.js';
import ch2 from './story-2.js';
import ch3 from './story-3.js';
import ch4 from './story-4.js';
import ch5 from './story-5.js';
import { INTERVIEW_SETS } from './practice.js';

const US = REGIONS.US; const IN = REGIONS.IN; const EU = REGIONS.EU;
const R = (id) => REGIONS[id];

// Shared cell set-ups
const MIXED = { A1: '10', A2: 'Kettle', A3: 'TRUE', A5: "'5", A6: '20' }; // number, text, logical, blank, number-as-text, number
const ONE23 = { A1: '1', A2: '2', A3: '3' };
const WITH_NA = { A1: '1', A2: '#N/A', A3: '2' };

/* [group, formula, expected, cells?, extra?]  expected: number | string | boolean | {err:'#..'} */
const F = [
  // Arithmetic and order of operations
  ['Precedence', '=1+2', 3], ['Precedence', '=10-4', 6], ['Precedence', '=6*7', 42], ['Precedence', '=10/4', 2.5],
  ['Precedence', '=2^3', 8], ['Precedence', '=2+3*4', 14], ['Precedence', '=(2+3)*4', 20], ['Precedence', '=10-2*3', 4],
  ['Precedence', '=7-2-1', 4], ['Precedence', '=100/10/2', 5], ['Precedence', '=2^3^2', 64], ['Precedence', '=-2^2', 4],
  ['Precedence', '=0-2^2', -4], ['Precedence', '=2^-1', 0.5], ['Precedence', '=3*-2', -6], ['Precedence', '=--5', 5],
  ['Precedence', '=+5', 5], ['Precedence', '=10%', 0.1], ['Precedence', '=200*10%', 20], ['Precedence', '=50%*200', 100],
  ['Precedence', '=2^50%', Math.SQRT2], ['Precedence', '=10*(2+3)^2', 250], ['Precedence', '=9^(1/2)', 3],
  ['Precedence', '=(1+2)*(3+4)', 21], ['Precedence', '=2*3+4*5', 26], ['Precedence', '=1.5E3', 1500], ['Precedence', '=.5+.5', 1],
  ['Precedence', '=(((5)))', 5], ['Precedence', '=-(3+2)', -5], ['Precedence', '=5-(-3)', 8], ['Precedence', '=3%', 0.03],
  ['Precedence', '=1+2*3^2', 19], ['Precedence', '=(1+2*3)^2', 49], ['Precedence', '=12/4*3', 9],
  ['Precedence', '=1/0', { err: '#DIV/0!' }], ['Precedence', '=0/0', { err: '#DIV/0!' }], ['Precedence', '=0^0', { err: '#NUM!' }],
  ['Precedence', '=(-8)^(1/3)', { err: '#NUM!' }], ['Precedence', '=0^-1', { err: '#DIV/0!' }], ['Precedence', '=10^400', { err: '#NUM!' }],

  // Comparisons
  ['Comparison', '=1<2', true], ['Comparison', '=2<1', false], ['Comparison', '=1=1', true], ['Comparison', '=1<>1', false],
  ['Comparison', '="a"="A"', true], ['Comparison', '="apple"<"banana"', true], ['Comparison', '="B">"a"', true],
  ['Comparison', '=1<"a"', true], ['Comparison', '="a"<TRUE', true], ['Comparison', '=FALSE<TRUE', true], ['Comparison', '=TRUE>1', true],
  ['Comparison', '="10"=10', false], ['Comparison', '=1>=1', true], ['Comparison', '=2<=1', false], ['Comparison', '=1+1=2', true],
  ['Comparison', '=2*3=6', true], ['Comparison', '=0.1+0.2=0.3', true], ['Comparison', '=B9=0', true], ['Comparison', '=B9=""', true],
  ['Comparison', '=B9=FALSE', true], ['Comparison', '="abc"<"abd"', true],

  // Text and &
  ['Text', '="Total: "&100', 'Total: 100'], ['Text', '=1.5&""', '1.5'], ['Text', '=TRUE&""', 'TRUE'], ['Text', '=B9&"x"', 'x'],
  ['Text', '="He said ""hi"""', 'He said "hi"'], ['Text', '=0.1+0.2&""', '0.3'], ['Text', '=1/3&""', '0.333333333333333'],
  ['Text', '=-5&""', '-5'], ['Text', '="a"&1&"b"', 'a1b'], ['Text', '=1+2&3', '33'], ['Text', '=1&2+3', '15'],
  ['Text', '=A1&B1', 'Kettle12', { A1: 'Kettle', B1: '12' }], ['Text', '=1E+20&""', '1E+20'], ['Text', '=100000&""', '100000'],

  // Coercion: numbers stored as text, logicals, blanks
  ['Coercion', '="1"+1', 2], ['Coercion', '=" 2 "+1', 3], ['Coercion', '="abc"+1', { err: '#VALUE!' }], ['Coercion', '=""+1', { err: '#VALUE!' }],
  ['Coercion', '=TRUE+1', 2], ['Coercion', '=FALSE*5', 0], ['Coercion', '=B9+1', 1], ['Coercion', '=B9*5', 0], ['Coercion', '=B9', 0],
  ['Coercion', '=A1', '10', { A1: "'10" }], ['Coercion', '=A1+0', 10, { A1: "'10" }], ['Coercion', '="$1,200"+0', 1200],
  ['Coercion', '="50%"+0', 0.5], ['Coercion', '="1,000"*2', 2000], ['Coercion', '="1/15/2026"+0', 46037],
  ['Coercion', '=A1+A2', 2, { A1: 'TRUE', A2: '1' }], ['Coercion', '=-"3"', -3], ['Coercion', '="3"*"4"', 12], ['Coercion', '="1e3"+0', 1000],
  ['Coercion', '=A1*2', { err: '#VALUE!' }, { A1: 'Kettle' }],

  // Errors and how they travel
  ['Errors', '=#N/A+1', { err: '#N/A' }], ['Errors', '=1+#DIV/0!', { err: '#DIV/0!' }], ['Errors', '=#N/A+#DIV/0!', { err: '#N/A' }],
  ['Errors', '=A1+1', { err: '#DIV/0!' }, { A1: '=1/0' }], ['Errors', '="a"&#VALUE!', { err: '#VALUE!' }], ['Errors', '=#REF!*0', { err: '#REF!' }],
  ['Errors', '=1/B9', { err: '#DIV/0!' }], ['Errors', '=#DIV/0!=#DIV/0!', { err: '#DIV/0!' }], ['Errors', '=1<#N/A', { err: '#N/A' }],
  ['Errors', '=-#VALUE!', { err: '#VALUE!' }], ['Errors', '=#NUM!%', { err: '#NUM!' }], ['Errors', '=BESSELJ(1,1)', { err: '#NAME?' }],
  ['Errors', '=SUMM(A1:A3)', { err: '#NAME?' }], ['Errors', '=TaxRate*2', { err: '#NAME?' }], ['Errors', '=Sheet9!A1', { err: '#REF!' }],
  ['Errors', '=(1/0)*0', { err: '#DIV/0!' }],

  // References, ranges, sheets and names
  ['References', '=A1+B1', 10, { A1: '4', B1: '6' }], ['References', '=SUM(A1:B2)', 10, { A1: '1', B1: '2', A2: '3', B2: '4' }],
  ['References', '=SUM(B2:A1)', 10, { A1: '1', B1: '2', A2: '3', B2: '4' }], ['References', '=Sheet2!A1*2', 42, { 'Sheet2!A1': '21' }],
  ['References', "='Sales data'!B2*3", 21, { "'Sales data'!B2": '7' }], ['References', '=$A$1+A$1+$A1', 15, { A1: '5' }],
  ['References', '=SUM(Data)', 6, ONE23, { names: { Data: 'A1:A3' } }], ['References', '=SUM(A:A)', 6, ONE23],
  ['References', '=SUM(1:1)', 6, { A1: '1', B1: '2', C1: '3' }], ['References', '=SUM(A1:A3,10)', 16, ONE23],
  ['References', '=SUM((A1:A3))', 6, ONE23], ['References', '=sum(a1:a3)', 6, ONE23], ['References', '= SUM( A1 , A2 )', 3, ONE23],
  ['References', '=SUM(Sheet2!A1:A2)', 25, { 'Sheet2!A1': '21', 'Sheet2!A2': '4' }], ['References', '=C1', 11, { A1: '5', B1: '=A1*2', C1: '=B1+1' }],

  // Dates (1900 system) used in formulas
  ['Dates', '=B1-A1', 30, { A1: '1/1/2026', B1: '1/31/2026' }], ['Dates', '=A1+30', 46053, { A1: '1/1/2026' }],
  ['Dates', '=A1', 45351, { A1: '2/29/2024' }], ['Dates', '=A1-A2', 1, { A1: '3/1/1900', A2: '2/29/1900' }],

  // SUM AVERAGE MIN MAX COUNT COUNTA
  ['Functions', '=SUM(A1:A6)', 30, MIXED], ['Functions', '=COUNT(A1:A6)', 2, MIXED], ['Functions', '=COUNTA(A1:A6)', 5, MIXED],
  ['Functions', '=AVERAGE(A1:A6)', 15, MIXED], ['Functions', '=MIN(A1:A6)', 10, MIXED], ['Functions', '=MAX(A1:A6)', 20, MIXED],
  ['Functions', '=SUM(10,"5",TRUE)', 16], ['Functions', '=SUM("abc",1)', { err: '#VALUE!' }], ['Functions', '=COUNT(1,"2","abc",TRUE)', 3],
  ['Functions', '=COUNTA(1,"","abc")', 3], ['Functions', '=AVERAGE(B1:B3)', { err: '#DIV/0!' }], ['Functions', '=MIN(B1:B3)', 0],
  ['Functions', '=MAX(B1:B3)', 0], ['Functions', '=MAX(-5,-2)', -2], ['Functions', '=MIN(3,"1")', 1], ['Functions', '=AVERAGE(1,2,3,4)', 2.5],
  ['Functions', '=AVERAGE(A1:A6,30)', 20, MIXED], ['Functions', '=COUNT(B1:B3)', 0], ['Functions', '=SUM(A1,A6)', 30, MIXED],
  ['Functions', '=SUM(A2)', 0, MIXED], ['Functions', '=MAX(A1:A6,100)', 100, MIXED], ['Functions', '=MIN(A1:A6,"abc")', { err: '#VALUE!' }, MIXED],
  ['Functions', '=AVERAGE(TRUE,3)', 2], ['Functions', '=COUNTA(A1:A6,B1)', 5, MIXED], ['Functions', '=SUM(A1:A3)', { err: '#N/A' }, WITH_NA],
  ['Functions', '=COUNT(A1:A3)', 2, WITH_NA], ['Functions', '=COUNTA(A1:A3)', 3, WITH_NA], ['Functions', '=MAX(A1:A3)', { err: '#N/A' }, WITH_NA],
  ['Functions', '=COUNTA(C1)', 1, { C1: '=""' }], ['Functions', '=COUNT(A1:A2)', 1, { A1: '1/1/2026', A2: 'x' }],
  ['Functions', '=SUM(1,2,3)*2', 12], ['Functions', '=AVERAGE(A1:A6)*COUNT(A1:A6)', 30, MIXED], ['Functions', '=MIN(5,TRUE)', 1],
  ['Functions', '=MAX(A1:A3)-MIN(A1:A3)', 2, ONE23], ['Functions', '=SUM(A1:A3)/COUNT(A1:A3)', 2, ONE23],
];

/* Level 2 and 3 functions. */
const REGIONS6 = { A1: 'East', A2: 'West', A3: 'East', A4: 'North', A5: 'east', B1: '100', B2: '250', B3: '75', B4: '300', B5: '50', B6: '20', C1: '80', D1: '2', D2: '3', D3: '4', E1: '10', E2: '20', E3: '30' };
const LOOK = {
  A1: 'SKU', B1: 'Product', C1: 'Price', A2: 'CK-01', B2: 'Copper kettle', C2: '39', A3: 'CS-02', B3: 'Cast-iron skillet', C3: '45',
  A4: 'BB-03', B4: 'Bamboo board', C4: '24', A5: 'MS-04', B5: 'Mug set', C5: '32',
  E1: '0', F1: '0', E2: '10000', F2: '0.1', E3: '40000', F3: '0.2', E4: '90000', F4: '0.3',
  G1: '40', G2: '30', G3: '20', G4: '10', H1: 'Q1', I1: 'Q2', J1: 'Q3', K1: 'Q4', H2: '10', I2: '20', J2: '30', K2: '40',
};
const TABLE = { A1: 'Region', B1: 'Qty', C1: 'Price', D1: 'Total', A2: 'East', B2: '2', C2: '10', A3: 'West', B3: '3', C3: '20', A4: 'East', B4: '5', C4: '30', D2: '=[@Qty]*[@Price]', D3: '=[@Qty]*[@Price]', D4: '=[@Qty]*[@Price]' };
const F2 = [
  // Logic
  ['Logic', '=IF(5>3,"Yes","No")', 'Yes'], ['Logic', '=IF(2>3,"Yes","No")', 'No'], ['Logic', '=IF(2>3,"Yes")', false], ['Logic', '=IF(1,"a","b")', 'a'],
  ['Logic', '=IF(0,"a","b")', 'b'], ['Logic', '=IF("abc",1,2)', { err: '#VALUE!' }], ['Logic', '=IF(A1>=100,"Big",IF(A1>=50,"Medium","Small"))', 'Medium', { A1: '70' }],
  ['Logic', '=IFS(A1>=90,"A",A1>=80,"B",A1>=70,"C")', 'B', { A1: '85' }], ['Logic', '=IFS(A1>90,"A")', { err: '#N/A' }, { A1: '50' }],
  ['Logic', '=IFS(A1>=90,"A",TRUE,"Other")', 'Other', { A1: '50' }], ['Logic', '=AND(TRUE,1=1)', true], ['Logic', '=AND(TRUE,FALSE)', false],
  ['Logic', '=OR(FALSE,0)', false], ['Logic', '=OR(FALSE,2)', true], ['Logic', '=NOT(TRUE)', false], ['Logic', '=NOT(0)', true],
  ['Logic', '=AND(A1:A3)', true, { A1: 'TRUE', A2: 'TRUE', A3: 'x' }], ['Logic', '=AND(B1:B3)', { err: '#VALUE!' }], ['Logic', '=AND("abc")', { err: '#VALUE!' }],
  ['Logic', '=IFERROR(1/0,"none")', 'none'], ['Logic', '=IFERROR(10/2,"none")', 5], ['Logic', '=IFNA(#N/A,"missing")', 'missing'],
  ['Logic', '=IFNA(#DIV/0!,"x")', { err: '#DIV/0!' }], ['Logic', '=IF(A1="",0,10/A1)', 0], ['Logic', '=IF(A1>0,"In stock","Reorder")', 'Reorder', { A1: '0' }],
  // Conditional counting and summing
  ['Conditional', '=COUNTIF(A1:A6,"East")', 3, REGIONS6], ['Conditional', '=COUNTIF(B1:B6,">100")', 2, REGIONS6], ['Conditional', '=COUNTIF(B1:B6,">=100")', 3, REGIONS6],
  ['Conditional', '=COUNTIF(B1:B6,100)', 1, REGIONS6], ['Conditional', '=COUNTIF(A1:A6,"<>East")', 3, REGIONS6], ['Conditional', '=COUNTIF(A1:A6,"")', 1, REGIONS6],
  ['Conditional', '=COUNTIF(A1:A6,"<>")', 5, REGIONS6], ['Conditional', '=COUNTIF(A1:A6,"*st")', 4, REGIONS6], ['Conditional', '=COUNTIF(A1:A6,"?est")', 1, REGIONS6],
  ['Conditional', '=COUNTIFS(A1:A6,"East",B1:B6,">60")', 2, REGIONS6], ['Conditional', '=SUMIF(A1:A6,"East",B1:B6)', 225, REGIONS6],
  ['Conditional', '=SUMIF(B1:B6,">100")', 550, REGIONS6], ['Conditional', '=SUMIFS(B1:B6,A1:A6,"East",B1:B6,">60")', 175, REGIONS6],
  ['Conditional', '=SUMIFS(B1:B6,A1:A5,"East")', { err: '#VALUE!' }, REGIONS6], ['Conditional', '=AVERAGEIF(A1:A6,"East",B1:B6)', 75, REGIONS6],
  ['Conditional', '=AVERAGEIFS(B1:B6,A1:A6,"North")', 300, REGIONS6], ['Conditional', '=AVERAGEIF(A1:A6,"South",B1:B6)', { err: '#DIV/0!' }, REGIONS6],
  ['Conditional', '=COUNTIF(B1:B6,"<"&C1)', 3, REGIONS6], ['Conditional', '=SUMPRODUCT(D1:D3,E1:E3)', 200, REGIONS6],
  ['Conditional', '=SUMPRODUCT((A1:A3="East")*B1:B3)', 175, REGIONS6], ['Conditional', '=SUMPRODUCT(--(B1:B6>100))', 2, REGIONS6],
  ['Conditional', '=SUMPRODUCT(D1:D3,E1:E2)', { err: '#VALUE!' }, REGIONS6], ['Conditional', '=SUMPRODUCT(A1:A3="East",B1:B3)', 0, REGIONS6],
  ['Conditional', '=SUM(D1:D3*E1:E3)', 200, REGIONS6], ['Conditional', '=SUM((A1:A3="East")*1)', 2, REGIONS6],
  ['Conditional', '=COUNTIF(A1:A3,">="&DATE(2026,2,1))', 2, { A1: '1/15/2026', A2: '2/1/2026', A3: '3/9/2026' }],
  ['Conditional', '=SUMIFS(B1:B3,A1:A3,">=2/1/2026")', 30, { A1: '1/15/2026', A2: '2/1/2026', A3: '3/9/2026', B1: '5', B2: '10', B3: '20' }],
  // Text
  ['Text functions', '=LEFT("Copper kettle",6)', 'Copper'], ['Text functions', '=LEFT("Abc")', 'A'], ['Text functions', '=RIGHT("PO-1045",4)', '1045'],
  ['Text functions', '=MID("SKU-CK-01",5,2)', 'CK'], ['Text functions', '=LEN("Kettle")', 6], ['Text functions', '=LEN(12.5)', 4], ['Text functions', '=LEN("")', 0],
  ['Text functions', '=TRIM("  Copper   kettle  ")', 'Copper kettle'], ['Text functions', '=UPPER("pune")', 'PUNE'], ['Text functions', '=LOWER("ABC")', 'abc'],
  ['Text functions', '=PROPER("maya brooks")', 'Maya Brooks'], ['Text functions', '=PROPER("o\'neil")', "O'Neil"], ['Text functions', '=FIND("e","Kettle")', 2],
  ['Text functions', '=FIND("E","Kettle")', { err: '#VALUE!' }], ['Text functions', '=SEARCH("E","Kettle")', 2], ['Text functions', '=SEARCH("t?e","Kettle")', 4],
  ['Text functions', '=FIND("t","Kettle",4)', 4], ['Text functions', '=SUBSTITUTE("2026-01-15","-","/")', '2026/01/15'], ['Text functions', '=SUBSTITUTE("a-b-c","-","+",2)', 'a-b+c'],
  ['Text functions', '=CONCAT("PO-",1045)', 'PO-1045'], ['Text functions', '=CONCAT(A1:A2)', 'EastWest', REGIONS6], ['Text functions', '=TEXTJOIN(", ",TRUE,"a","","b")', 'a, b'],
  ['Text functions', '=TEXTJOIN("-",FALSE,"a","","b")', 'a--b'], ['Text functions', '="Total: "&TEXT(1234.5,"$#,##0.00")', 'Total: $1,234.50'],
  ['Text functions', '=TEXT(0.256,"0.0%")', '25.6%'], ['Text functions', '=TEXT(46037,"mm/dd/yyyy")', '01/15/2026'], ['Text functions', '=TEXT(46037,"mmm yyyy")', 'Jan 2026'],
  ['Text functions', '=TEXT(46037,"dddd")', 'Thursday'], ['Text functions', '=TEXT(5,"000")', '005'], ['Text functions', '=TEXT(1234.567,"#,##0")', '1,235'],
  ['Text functions', '=TEXT(-5,"0.00")', '-5.00'], ['Text functions', '=TEXT(0.5,"0")', '1'], ['Text functions', '=CLEAN(A1)', 'ab', { A1: 'a\nb' }],
  ['Text functions', '=LEFT(A1,FIND("-",A1)-1)', 'PO', { A1: 'PO-1045' }], ['Text functions', '=PROPER(TRIM(A1))', 'Larkspur Ceramics', { A1: '  larkspur   CERAMICS ' }],
  // Dates
  ['Date functions', '=DATE(2026,1,15)', 46037], ['Date functions', '=DATE(2026,13,1)', 46388], ['Date functions', '=DATE(2026,3,0)', 46081],
  ['Date functions', '=YEAR(46037)', 2026], ['Date functions', '=MONTH(46037)', 1], ['Date functions', '=DAY(46037)', 15], ['Date functions', '=YEAR("1/15/2026")', 2026],
  ['Date functions', '=EDATE(46037,1)', 46068], ['Date functions', '=EDATE(DATE(2026,1,31),1)', 46081], ['Date functions', '=EDATE(46037,-1)', 46006],
  ['Date functions', '=EOMONTH(46037,0)', 46053], ['Date functions', '=EOMONTH(46037,1)', 46081], ['Date functions', '=EOMONTH(46037,-1)', 46022],
  ['Date functions', '=WEEKDAY(46037)', 5], ['Date functions', '=WEEKDAY(46037,2)', 4], ['Date functions', '=WEEKDAY(46037,3)', 3],
  ['Date functions', '=NETWORKDAYS(DATE(2026,1,1),DATE(2026,1,31))', 22], ['Date functions', '=NETWORKDAYS(DATE(2026,1,1),DATE(2026,1,31),DATE(2026,1,1))', 21],
  ['Date functions', '=NETWORKDAYS(DATE(2026,1,9),DATE(2026,1,5))', -5], ['Date functions', '=DATEDIF(DATE(2024,3,15),DATE(2026,1,10),"Y")', 1],
  ['Date functions', '=DATEDIF(DATE(2024,3,15),DATE(2026,1,10),"M")', 21], ['Date functions', '=DATEDIF(DATE(2024,3,15),DATE(2026,1,10),"D")', 666],
  ['Date functions', '=DATEDIF(DATE(2024,3,15),DATE(2026,1,10),"YM")', 9], ['Date functions', '=DATEDIF(DATE(2024,3,15),DATE(2026,1,10),"MD")', 26],
  ['Date functions', '=DATEDIF(DATE(2024,3,15),DATE(2026,1,10),"YD")', 301], ['Date functions', '=DATEDIF(DATE(2026,1,10),DATE(2024,3,15),"D")', { err: '#NUM!' }],
  ['Date functions', '=TODAY()-TODAY()', 0], ['Date functions', '=TODAY()>DATE(2026,1,1)', true], ['Date functions', '=A1+30', 46067, { A1: '1/15/2026' }],
  ['Date functions', '=IF(TODAY()-A1>30,"Overdue","OK")', 'Overdue', { A1: '1/15/2026' }],
  // Rounding
  ['Rounding', '=ROUND(2.675,2)', 2.68], ['Rounding', '=ROUND(-2.5,0)', -3], ['Rounding', '=ROUND(1234.567,-2)', 1200], ['Rounding', '=ROUND(1.005,2)', 1.01],
  ['Rounding', '=ROUND(0.5,0)', 1], ['Rounding', '=ROUNDUP(3.141,2)', 3.15], ['Rounding', '=ROUNDUP(-3.141,1)', -3.2], ['Rounding', '=ROUNDDOWN(3.149,2)', 3.14],
  ['Rounding', '=ROUNDDOWN(-3.149,1)', -3.1], ['Rounding', '=INT(7.9)', 7], ['Rounding', '=INT(-7.1)', -8], ['Rounding', '=MOD(10,3)', 1], ['Rounding', '=MOD(-3,2)', 1],
  ['Rounding', '=MOD(3,-2)', -1], ['Rounding', '=MOD(5,0)', { err: '#DIV/0!' }], ['Rounding', '=ROUNDUP(A1/12,0)', 5, { A1: '50' }],
  // Lookups
  ['Lookups', '=VLOOKUP("CS-02",A2:C5,2,FALSE)', 'Cast-iron skillet', LOOK], ['Lookups', '=VLOOKUP("cs-02",A2:C5,3,FALSE)', 45, LOOK],
  ['Lookups', '=VLOOKUP("XX-99",A2:C5,2,FALSE)', { err: '#N/A' }, LOOK], ['Lookups', '=VLOOKUP("CS-02",A2:C5,4,FALSE)', { err: '#REF!' }, LOOK],
  ['Lookups', '=VLOOKUP("CS-02",A2:C5,0,FALSE)', { err: '#VALUE!' }, LOOK], ['Lookups', '=VLOOKUP("B*",A2:C5,2,FALSE)', 'Bamboo board', LOOK],
  ['Lookups', '=VLOOKUP(52000,E1:F4,2)', 0.2, LOOK], ['Lookups', '=VLOOKUP(52000,E1:F4,2,TRUE)', 0.2, LOOK], ['Lookups', '=VLOOKUP(-5,E1:F4,2)', { err: '#N/A' }, LOOK],
  ['Lookups', '=VLOOKUP(100000,E1:F4,2)', 0.3, LOOK], ['Lookups', '=HLOOKUP("Q3",H1:K2,2,FALSE)', 30, LOOK], ['Lookups', '=INDEX(A2:C5,3,2)', 'Bamboo board', LOOK],
  ['Lookups', '=INDEX(C2:C5,2)', 45, LOOK], ['Lookups', '=INDEX(B2:B5,MATCH(32,C2:C5,0))', 'Mug set', LOOK], ['Lookups', '=SUM(INDEX(C2:C5,0))', 140, LOOK],
  ['Lookups', '=INDEX(C2:C5,9)', { err: '#REF!' }, LOOK], ['Lookups', '=MATCH("BB-03",A2:A5,0)', 3, LOOK], ['Lookups', '=MATCH(45,C2:C5,0)', 2, LOOK],
  ['Lookups', '=MATCH(52000,E1:E4,1)', 3, LOOK], ['Lookups', '=MATCH(52000,E1:E4)', 3, LOOK], ['Lookups', '=MATCH("zz",A2:A5,0)', { err: '#N/A' }, LOOK],
  ['Lookups', '=MATCH(25,G1:G4,-1)', 2, LOOK], ['Lookups', '=INDEX(B2:C5,MATCH("MS-04",A2:A5,0),MATCH("Price",B1:C1,0))', 32, LOOK],
  ['Lookups', '=XLOOKUP("BB-03",A2:A5,C2:C5)', 24, LOOK], ['Lookups', '=XLOOKUP("ZZ",A2:A5,C2:C5,"Not found")', 'Not found', LOOK],
  ['Lookups', '=XLOOKUP("ZZ",A2:A5,C2:C5)', { err: '#N/A' }, LOOK], ['Lookups', '=XLOOKUP(24,C2:C5,A2:A5)', 'BB-03', LOOK],
  ['Lookups', '=XLOOKUP(52000,E1:E4,F1:F4,,-1)', 0.2, LOOK], ['Lookups', '=XLOOKUP(52000,E1:E4,F1:F4,,1)', 0.3, LOOK],
  ['Lookups', '=XLOOKUP("C*",A2:A5,B2:B5,,2)', 'Copper kettle', LOOK], ['Lookups', '=XLOOKUP("C*",A2:A5,B2:B5,,2,-1)', 'Cast-iron skillet', LOOK],
  ['Lookups', '=XMATCH("MS-04",A2:A5)', 4, LOOK], ['Lookups', '=XMATCH(52000,E1:E4,-1)', 3, LOOK], ['Lookups', '=XMATCH(52000,E1:E4,1)', 4, LOOK],
  ['Lookups', '=IFERROR(VLOOKUP("XX",A2:C5,3,FALSE),0)', 0, LOOK], ['Lookups', '=Sheet2!A1&" "&VLOOKUP(Sheet2!A1,A2:C5,2,FALSE)', 'MS-04 Mug set', { ...LOOK, 'Sheet2!A1': 'MS-04' }],
  ['Lookups', '=VLOOKUP(A1,Sheet2!A1:B2,2,FALSE)', 'Pune', { A1: 'Asha', 'Sheet2!A1': 'Asha', 'Sheet2!B1': 'Pune', 'Sheet2!A2': 'Ben', 'Sheet2!B2': 'Lyon' }],
  // Tables and names
  ['Tables', '=SUM(Sales[Qty])', 10, TABLE, { table: 'A1:D4' }], ['Tables', '=SUMIF(Sales[Region],"East",Sales[Qty])', 7, TABLE, { table: 'A1:D4' }],
  ['Tables', '=COUNTA(Sales[Region])', 3, TABLE, { table: 'A1:D4' }], ['Tables', '=SUM(Sales[Total])', 230, TABLE, { table: 'A1:D4' }],
  ['Tables', '=SUM(Sales[@[Qty]],1)', { err: '#VALUE!' }, TABLE, { table: 'A1:D4' }], ['Tables', '=AVERAGE(Sales[Price])', 20, TABLE, { table: 'A1:D4' }],
  ['Tables', '=100*TaxRate', 7, { H1: '0.07' }, { names: { TaxRate: 'H1' } }], ['Tables', '=SUMPRODUCT(Qty,Price)', 20 + 60 + 150, { ...TABLE }, { names: { Qty: 'B2:B4', Price: 'C2:C4' } }],
];

/* Typed entries: [group, text, region, expected value, expected format type?] */
/* Phase 3: Level 4 and 5 functions. Expected values are the examples on Microsoft's function pages where one exists. */
const FLOWS = { A1: '-10000', A2: '2750', A3: '4250', A4: '3250', A5: '2750', B1: '1/1/2008', B2: '3/1/2008', B3: '10/30/2008', B4: '2/15/2009', B5: '4/1/2009' };
const IRRS = { A1: '-70000', A2: '12000', A3: '15000', A4: '18000', A5: '21000', A6: '26000' };
const SALES = { A1: 'East', A2: 'West', A3: 'East', A4: 'North', A5: 'West', B1: '10', B2: '20', B3: '30', B4: '40', B5: '50', C1: 'Kettle', C2: 'Mug', C3: 'Mug', C4: 'Kettle', C5: 'Kettle' };
const F3 = [
  ['Finance', '=PMT(0.08/12,10,10000)', -1037.0320893591], ['Finance', '=PMT(0.06/12,18*12,0,50000)', -129.0811608679],
  ['Finance', '=IPMT(0.1/12,1,3*12,8000)', -66.6666666667], ['Finance', '=IPMT(0.1,3,3,8000)', -292.4471299094],
  ['Finance', '=PPMT(0.1/12,1,2*12,2000)', -75.6231860084], ['Finance', '=PPMT(0.08,10,10,200000)', -27598.0534624],
  ['Finance', '=FV(0.06/12,10,-200,-500,1)', 2581.4033740601], ['Finance', '=PV(0.08/12,12*20,500,,0)', -59777.1458511],
  ['Finance', '=NPV(0.1,-10000,3000,4200,6800)', 1188.4434123352], ['Finance', '=IRR(A1:A5)', -0.0212448482, IRRS],
  ['Finance', '=IRR(A1:A6)', 0.0866309480, IRRS], ['Finance', '=XNPV(0.09,A1:A5,B1:B5)', 2086.6476020, FLOWS],
  ['Finance', '=XIRR(A1:A5,B1:B5)', 0.3733625335, FLOWS], ['Finance', '=PMT(0,12,1200)', -100], ['Finance', '=IPMT(0.1,5,3,8000)', { err: '#NUM!' }],
  ['Forecasting', '=FORECAST.LINEAR(30,A1:A5,B1:B5)', 10.6072530864, { A1: '6', A2: '7', A3: '9', A4: '15', A5: '21', B1: '20', B2: '28', B3: '31', B4: '38', B5: '40' }],
  ['Forecasting', '=FORECAST(4,A1:A3,B1:B3)', 8, { A1: '2', A2: '4', A3: '6', B1: '1', B2: '2', B3: '3' }],
  ['Forecasting', '=SLOPE(A1:A3,B1:B3)', 2, { A1: '2', A2: '4', A3: '6', B1: '1', B2: '2', B3: '3' }], ['Forecasting', '=INTERCEPT(A1:A3,B1:B3)', 1, { A1: '3', A2: '5', A3: '7', B1: '1', B2: '2', B3: '3' }],
  ['Forecasting', '=TREND(A1:A3,B1:B3,4)', 9, { A1: '3', A2: '5', A3: '7', B1: '1', B2: '2', B3: '3' }], ['Forecasting', '=AVERAGE(A1:A3)', 5, { A1: '3', A2: '5', A3: '7' }],
  ['Forecasting', '=FORECAST.ETS(A4,A1:A3,B1:B3)', { err: '#NAME?' }],
  ['Inventory maths', '=STDEV.S(A1:A10)', 27.4639157198, { A1: '1345', A2: '1301', A3: '1368', A4: '1322', A5: '1310', A6: '1370', A7: '1318', A8: '1350', A9: '1303', A10: '1299' }],
  ['Inventory maths', '=NORM.S.INV(0.908789)', 1.3333347, null, { tol: 1e-6 }], ['Inventory maths', '=NORM.S.INV(0.95)', 1.6448536270, null, { tol: 1e-8 }],
  ['Inventory maths', '=NORM.INV(0.908789,40,1.5)', 42.0000020, null, { tol: 1e-5 }], ['Inventory maths', '=SQRT(2*1200*50/2)', 244.9489742783],
  ['Inventory maths', '=SQRT(-4)', { err: '#NUM!' }], ['Inventory maths', '=ABS(-3)', 3], ['Inventory maths', '=POWER(2,10)', 1024],
  ['Inventory maths', '=ROUNDUP(NORM.S.INV(0.95)*12*SQRT(9),0)', 60], ['Inventory maths', '=LARGE(A1:A4,2)', 30, { A1: '10', A2: '40', A3: '30', A4: '20' }],
  ['LET', '=LET(x,5,x*2)', 10], ['LET', '=LET(x,2,y,x+3,x*y)', 10], ['LET', '=LET(rate,A1,price,B1,price*(1+rate))', 110, { A1: '0.1', B1: '100' }],
  ['LAMBDA', '=LAMBDA(x,x*2)(5)', 10], ['LAMBDA', '=LAMBDA(p,c,(p-c)/p)(200,150)', 0.25], ['LAMBDA', '=LAMBDA(x,x*2)', { err: '#CALC!' }],
  ['LAMBDA', '=LAMBDA(x,y,x+y)(1)', { err: '#VALUE!' }], ['LAMBDA', '=LET(f,LAMBDA(x,x+1),f(41))', 42],
  ['LAMBDA', '=REDUCE(0,A1:A3,LAMBDA(a,v,a+v))', 6, ONE23], ['LAMBDA', '=SUM(MAP(A1:A3,LAMBDA(v,v*10)))', 60, ONE23],
  ['LAMBDA', '=SUM(BYROW(A1:B2,LAMBDA(r,MAX(r))))', 7, { A1: '1', B1: '3', A2: '4', B2: '2' }], ['LAMBDA', '=MARGIN(200,150)', 0.25, null, { names: { MARGIN: '=LAMBDA(price,cost,(price-cost)/price)' } }],
  ['Dynamic arrays', '=SUM(FILTER(B1:B5,A1:A5="East"))', 40, SALES], ['Dynamic arrays', '=ROWS(FILTER(A1:A5,B1:B5>15))', 4, SALES],
  ['Dynamic arrays', '=FILTER(B1:B5,A1:A5="South")', { err: '#CALC!' }, SALES], ['Dynamic arrays', '=FILTER(B1:B5,A1:A5="South","None")', 'None', SALES],
  ['Dynamic arrays', '=ROWS(UNIQUE(A1:A5))', 3, SALES], ['Dynamic arrays', '=INDEX(SORT(B1:B5,1,-1),1)', 50, SALES],
  ['Dynamic arrays', '=INDEX(SORTBY(A1:A5,B1:B5,-1),1)', 'West', SALES], ['Dynamic arrays', '=SUM(SEQUENCE(4))', 10], ['Dynamic arrays', '=SUM(SEQUENCE(2,2,10,5))', 70],
  ['Dynamic arrays', '=SUM(TAKE(B1:B5,2))', 30, SALES], ['Dynamic arrays', '=SUM(TAKE(B1:B5,-2))', 90, SALES], ['Dynamic arrays', '=SUM(DROP(B1:B5,3))', 90, SALES],
  ['Dynamic arrays', '=COLUMNS(CHOOSECOLS(A1:C5,1,3))', 2, SALES], ['Dynamic arrays', '=INDEX(CHOOSECOLS(A1:C5,-1),2)', 'Mug', SALES],
  ['Dynamic arrays', '=ROWS(VSTACK(A1:A2,A3:A5))', 5, SALES], ['Dynamic arrays', '=COLUMNS(HSTACK(A1:A5,B1:B5))', 2, SALES],
  ['Dynamic arrays', '=INDEX(TEXTSPLIT("a,b;c,d",",",";"),2,1)', 'c'], ['Dynamic arrays', '=COLUMNS(TEXTSPLIT("SKU-104-BLUE","-"))', 3],
  ['GROUPBY and PIVOTBY', '=INDEX(GROUPBY(A1:A5,B1:B5,SUM),1,2)', 40, SALES], ['GROUPBY and PIVOTBY', '=INDEX(GROUPBY(A1:A5,B1:B5,SUM),4,1)', 'Total', SALES],
  ['GROUPBY and PIVOTBY', '=INDEX(GROUPBY(A1:A5,B1:B5,SUM),4,2)', 150, SALES], ['GROUPBY and PIVOTBY', '=INDEX(GROUPBY(A1:A5,B1:B5,AVERAGE,0,0),3,2)', 35, SALES],
  ['GROUPBY and PIVOTBY', '=INDEX(GROUPBY(A1:A5,B1:B5,SUM,0,1,-2),1,1)', 'West', SALES], ['GROUPBY and PIVOTBY', '=INDEX(PIVOTBY(A1:A5,C1:C5,B1:B5,SUM),2,2)', 10, SALES],
  ['GROUPBY and PIVOTBY', '=INDEX(PIVOTBY(A1:A5,C1:C5,B1:B5,SUM),1,4)', 'Total', SALES], ['GROUPBY and PIVOTBY', '=INDEX(PIVOTBY(A1:A5,C1:C5,B1:B5,SUM),5,4)', 150, SALES],
  ['Regular expressions', '=REGEXTEST("SKU-1042","\\d{4}")', true], ['Regular expressions', '=REGEXEXTRACT("Order SO-5501 shipped","SO-\\d+")', 'SO-5501'],
  ['Regular expressions', '=REGEXEXTRACT("no code","SO-\\d+")', { err: '#N/A' }], ['Regular expressions', '=REGEXREPLACE("555-123-4567","\\d{3}-(\\d{3})-(\\d{4})","$1-$2")', '123-4567'],
  ['Regular expressions', '=REGEXREPLACE("a  b   c"," +"," ")', 'a b c'], ['Regular expressions', '=REGEXTEST("Kettle","kettle",1)', true],
  ['Volatile and references', '=SUM(OFFSET(A1,1,0,2,1))', 5, ONE23], ['Volatile and references', '=INDIRECT("A"&3)', 3, ONE23],
  ['Volatile and references', '=SUM(INDIRECT("A1:A2"))', 3, ONE23], ['Volatile and references', '=ISNUMBER(A1)', true, ONE23], ['Volatile and references', '=ISBLANK(A9)', true, ONE23],
];
/* Spills: [formula, cells, expected array placed at H1] */
const SPILLS = [
  ['=FILTER(A1:B5,A1:A5="West")', SALES, [['West', 20], ['West', 50]]],
  ['=SORT(UNIQUE(A1:A5))', SALES, [['East'], ['North'], ['West']]],
  ['=SEQUENCE(2,3)', {}, [[1, 2, 3], [4, 5, 6]]],
  ['=A1:A3*10', ONE23, [[10], [20], [30]]],
  ['=GROUPBY(A1:A5,B1:B5,SUM)', SALES, [['East', 40], ['North', 40], ['West', 70], ['Total', 150]]],
  ['=VSTACK({1;2},3)', {}, null],
  ['=TEXTSPLIT("a,b,c",",")', {}, [['a', 'b', 'c']]],
];
const INPUTS = [
  ['Dates', '1/1/2026', 'US', 46023, 'date'], ['Dates', '1/1/1900', 'US', 1, 'date'], ['Dates', '2/28/1900', 'US', 59, 'date'],
  ['Dates', '2/29/1900', 'US', 60, 'date'], ['Dates', '3/1/1900', 'US', 61, 'date'], ['Dates', '12/31/1999', 'US', 36525, 'date'],
  ['Dates', '1/1/2000', 'US', 36526, 'date'], ['Dates', '2/29/2024', 'US', 45351, 'date'], ['Dates', '2/29/2023', 'US', '2/29/2023'],
  ['Dates', '7/4/2026', 'US', 46207, 'date'], ['Dates', '15/01/2026', 'US', '15/01/2026'], ['Dates', '15-01-2026', 'IN', 46037, 'date'],
  ['Dates', '15.01.2026', 'EU', 46037, 'date'], ['Dates', '2026-01-15', 'US', 46037, 'date'], ['Dates', '1/1/29', 'US', 47119, 'date'],
  ['Dates', '1/1/30', 'US', 10959, 'date'],
  ['Typed input', '12%', 'US', 0.12, 'percent'], ['Typed input', '$1,200', 'US', 1200, 'currency'], ['Typed input', 'TRUE', 'US', true],
  ['Typed input', "'123", 'US', '123'], ['Typed input', '1.234,5', 'EU', 1234.5, 'number'], ['Typed input', '1,23,456', 'IN', 123456, 'number'],
  ['Typed input', 'Kettle', 'US', 'Kettle'], ['Typed input', '25 €', 'EU', 25, 'currency'], ['Typed input', '(500)', 'US', -500],
  ['Typed input', '1.234,5', 'US', '1.234,5'], ['Typed input', '₹2,500', 'IN', 2500, 'currency'],
];

/* Display formats: [value, fmt, region, expected text] */
const FORMATS = [
  [1234.5, { type: 'currency' }, 'US', '$1,234.50'], [123456.7, { type: 'currency' }, 'IN', '₹1,23,456.70'],
  [1234.5, { type: 'currency' }, 'EU', '1.234,50 €'], [0.125, { type: 'percent', decimals: 1 }, 'US', '12.5%'],
  [0.125, { type: 'percent', decimals: 1 }, 'EU', '12,5%'], [46037, { type: 'date' }, 'US', '01/15/2026'],
  [46037, { type: 'date' }, 'IN', '15-01-2026'], [46037, { type: 'date' }, 'EU', '15.01.2026'], [1 / 3, null, 'US', '0.333333333'],
  [1234567.891, { type: 'number', decimals: 2 }, 'US', '1,234,567.89'], [1234567.891, { type: 'number', decimals: 2 }, 'IN', '12,34,567.89'],
  [1234567.891, { type: 'number', decimals: 2 }, 'EU', '1.234.567,89'], [-5, { type: 'currency' }, 'US', '-$5.00'], [2.5, null, 'EU', '2,5'],
  [12345678901234, null, 'US', '1.23457E+13'], [0.07, { type: 'percent' }, 'US', '7%'],
];

/* Copying formulas: [text, rows down, cols right, expected] */
const SHIFTS = [
  ['=B2*$C$1', 1, 0, '=B3*$C$1'], ['=A$1*$A2', 1, 1, '=B$1*$A3'], ['=SUM(B2:B9)', 0, 1, '=SUM(C2:C9)'], ['=A1', -1, 0, '=#REF!'],
  ['=Sheet2!A1+A1', 1, 0, '=Sheet2!A2+A2'], ['="A1"&A1', 1, 0, '="A1"&A2'], ['=SUM(A:A)', 0, 1, '=SUM(B:B)'], ['=$B2*C$1', 2, 3, '=$B4*F$1'],
  ['=SUM($B$2:B2)', 3, 0, '=SUM($B$2:B5)'], ["='Sales data'!B2*2", 1, 0, "='Sales data'!B3*2"],
];

/* F4: [text, caret, expected] */
const F4 = [
  ['=A1', 2, '=$A$1'], ['=$A$1', 3, '=A$1'], ['=A$1', 2, '=$A1'], ['=$A1', 2, '=A1'], ['=SUM(B2:B9)', 6, '=SUM($B$2:$B$9)'],
];

let TOL = 1e-9;
function close(a, b) { return Math.abs(a - b) <= TOL * Math.max(1, Math.abs(b)); }
function same(got, exp) {
  if (exp && typeof exp === 'object' && 'err' in exp) return E.isErr(got) && got.code === exp.err;
  if (typeof exp === 'number') return typeof got === 'number' && close(got, exp);
  return got === exp;
}
const show = (v) => (E.isErr(v) ? v.code : typeof v === 'string' ? JSON.stringify(v) : v && typeof v === 'object' && 'err' in v ? v.err : String(v));

function book(cells = {}, regionId = 'US', names = {}) {
  const wb = new E.Workbook({ region: R(regionId) });
  wb.addSheet('Sheet1', 20, 10);
  for (const [k, v] of Object.entries(cells || {})) {
    const m = /^(?:'([^']+)'|([A-Za-z0-9]+))!(.+)$/.exec(k);
    const sheetName = m ? m[1] || m[2] : 'Sheet1';
    if (!wb.sheet(sheetName)) wb.addSheet(sheetName, 20, 10);
    wb.set(sheetName, m ? m[3] : k, v);
  }
  for (const [n, rg] of Object.entries(names || {})) wb.defineName(n, 'Sheet1', rg);
  return wb;
}

export function runEngineTests() {
  const results = [];
  const add = (group, name, pass, got, expect) => results.push({ group, name, pass, got, expect });

  for (const [group, f, expect, cells, extra] of [...F, ...F2, ...F3]) {
    let got; TOL = extra?.tol ?? (F3.some((x) => x[1] === f) ? 1e-8 : 1e-9);
    try {
      const wb = book(cells, 'US', extra?.names);
      if (extra?.table) { wb.addTable('Sheet1', E.parseRange(extra.table), 'Sales'); wb.recalc(); }
      wb.set('Sheet1', 'J12', f).recalc();
      got = wb.value('Sheet1', 'J12');
    } catch (e) { got = `threw ${e.code || e.message}`; }
    add(group, f + (cells ? `  with ${Object.entries(cells).map(([k, v]) => `${k}=${v}`).join(', ')}` : ''), same(got, expect), show(got), show(expect));
  }
  for (const [group, text, rid, expect, fmtType] of INPUTS) {
    const lit = E.parseLiteral(text, R(rid));
    const pass = same(lit.value, expect) && (!fmtType || lit.fmt?.type === fmtType);
    add(group, `typing "${text}" (${rid})`, pass, `${show(lit.value)} ${lit.fmt?.type || ''}`, `${show(expect)} ${fmtType || ''}`);
  }
  for (const [v, fmt, rid, expect] of FORMATS) {
    const got = E.formatValue(v, fmt, R(rid));
    add('Formats', `${v} as ${fmt ? fmt.type : 'general'} (${rid})`, got === expect, JSON.stringify(got), JSON.stringify(expect));
  }
  for (const [text, dr, dc, expect] of SHIFTS) {
    const got = E.shiftFormula(text, dr, dc);
    add('Copying', `${text} moved ${dr} down, ${dc} right`, got === expect, got, expect);
  }
  for (const [text, caret, expect] of F4) {
    const got = E.cycleRefAt(text, caret)?.text;
    add('F4', `${text} + F4`, got === expect, got, expect);
  }

  // Special behaviour
  {
    const wb = book(TABLE); wb.addTable('Sheet1', E.parseRange('A1:D4'), 'Sales');
    wb.set('Sheet1', 'F3', '=Sales[@Qty]*2').set('Sheet1', 'G2', '=Sales[[#This Row],[Price]]').recalc();
    const got = `${show(wb.value('Sheet1', 'D3'))},${show(wb.value('Sheet1', 'F3'))},${show(wb.value('Sheet1', 'G2'))}`;
    add('Tables', '[@Qty]*[@Price] inside the table, Sales[@Qty] beside it', got === '60,6,10', got, '60,6,10');
  }
  {
    const wb = book({ A1: '=B1+1', B1: '=A1+1' }).recalc();
    add('Special', 'circular reference is detected', wb.circular.size > 0, [...wb.circular].join(' '), 'A1 and B1');
  }
  {
    let code = null;
    try { E.parseFormula('=1+'); } catch (e) { code = e.code; }
    add('Special', 'incomplete formula =1+ is rejected', code !== null, code, 'a syntax error');
  }
  {
    const wb = book(ONE23);
    wb.set('Sheet1', 'J1', '=SUM(A1:A3').recalc();
    const cl = wb.get('Sheet1', 'J1');
    add('Special', 'missing ) is added, as Excel does', cl.f === '=SUM(A1:A3)' && wb.value('Sheet1', 'J1') === 6, `${cl.f} = ${show(wb.value('Sheet1', 'J1'))}`, '=SUM(A1:A3) = 6');
  }
  {
    let code = null;
    try { E.parseFormula('=COUNT()'); } catch (e) { code = e.code; }
    add('Special', '=COUNT() needs at least one argument', code === 'tooFewArgs', code, 'tooFewArgs');
  }
  {
    const wb = book({ A1: '1', A2: '2' });
    wb.set('Sheet1', 'J1', '=BESSELJ(1,1)').set('Sheet1', 'J2', '=FORECAST.ETS(3,A1:A2,A1:A2)').recalc();
    const a = wb.value('Sheet1', 'J1'); const b = wb.value('Sheet1', 'J2');
    add('Special', '#NAME? explains functions the course does not cover, and ones left to real Excel', a.note?.kind === 'notCovered' && b.note?.kind === 'excelOnly', `${a.note?.kind}, ${b.note?.kind}`, 'notCovered, excelOnly');
  }
  // Spills (dynamic arrays)
  TOL = 1e-9;
  for (const [f, cells, expect] of SPILLS) {
    const wb = book(cells); wb.dynamic = true;
    let got;
    try {
      wb.set('Sheet1', 'H1', f).recalc();
      const sp = wb.sheet(0).spills.get(wb.sheet(0).key(0, 7));
      got = sp ? sp.data.map((r) => r.map((v) => (E.isErr(v) ? v.code : v))) : show(wb.value('Sheet1', 'H1'));
    } catch (e) { got = 'threw ' + e.message; }
    const want = expect || [[1], [2], [3]];
    add('Spills', `${f} spills`, JSON.stringify(got) === JSON.stringify(want), JSON.stringify(got), JSON.stringify(want));
  }
  {
    const wb = book(SALES); wb.dynamic = true;
    wb.set('Sheet1', 'H1', '=FILTER(B1:B5,A1:A5="West")').set('Sheet1', 'J1', '=SUM(H1#)').recalc();
    const sum1 = wb.value('Sheet1', 'J1');
    wb.set('Sheet1', 'H2', 'x').recalc();
    const blocked = wb.value('Sheet1', 'H1'); const sum2 = wb.value('Sheet1', 'J1');
    wb.set('Sheet1', 'H2', '').recalc();
    const back = wb.value('Sheet1', 'H2');
    const got = `${show(sum1)}, ${show(blocked)} ${blocked?.note?.cell || ''}, ${show(sum2)}, ${show(back)}`;
    add('Spills', 'H1# reads the spill; typing in H2 blocks it with #SPILL!; clearing H2 lets it spill again', got === '70, #SPILL! H2, #REF!, 50', got, '70, #SPILL! H2, #REF!, 50');
  }
  {
    const wb = book({ A1: '5' }); wb.dynamic = true;
    wb.set('Sheet1', 'C1', '=SEQUENCE(3)').set('Sheet1', 'D1', '=C2*100').set('Sheet1', 'B1', '=SUM(C1:C3)').recalc();
    const got = `${show(wb.value('Sheet1', 'D1'))}, ${show(wb.value('Sheet1', 'B1'))}`;
    add('Spills', 'formulas that read spilled cells see their values, whatever order they are worked out in', got === '200, 6', got, '200, 6');
  }
  {
    const wb = book({}); wb.dynamic = false;
    wb.set('Sheet1', 'H1', '=SEQUENCE(3)').recalc();
    add('Spills', 'before Level 4, an array in one cell shows #VALUE! (older Excel behaviour)', show(wb.value('Sheet1', 'H1')) === '#VALUE!', show(wb.value('Sheet1', 'H1')), '#VALUE!');
  }
  {
    const wb = book({ B1: '120', B2: '80' });
    wb.set('Sheet1', 'J1', '=(B1+B2)/2').recalc();
    const t = E.traceFormula(wb, 'Sheet1', 0, 9);
    const first = t.steps[0];
    const got = `${t.steps.length} steps; first ${first.text.slice(...first.hl)}; ends ${t.final}`;
    add('Special', 'Evaluate Formula steps through =(B1+B2)/2', t.steps.length === 4 && first.text.slice(...first.hl) === 'B1' && t.final === '=100', got, '4 steps; first B1; ends =100');
  }
  {
    const wb = book({ A1: 'Price', A2: '30', A3: '10', A4: '20', B2: '=A2*2', B3: '=A3*2', B4: '=A4*2' });
    wb.sortRows('Sheet1', { r1: 1, c1: 0, r2: 3, c2: 1 }, 0, false);
    const got = [1, 2, 3].map((r) => `${wb.sheet(0).get(r, 0).input}/${wb.sheet(0).get(r, 1).f}`).join(' ');
    add('Special', 'sorting moves whole rows and their formulas', got === '10/=A2*2 20/=A3*2 30/=A4*2', got, '10/=A2*2 20/=A3*2 30/=A4*2');
  }
  {
    const wb = book({ A1: '2', B1: '=A1*$D$1', D1: '10', A2: '3', A3: '4' });
    wb.fill('Sheet1', { r1: 0, c1: 1, r2: 0, c2: 1 }, { r1: 0, c1: 1, r2: 2, c2: 1 });
    const got = [0, 1, 2].map((r) => show(wb.cellValue(wb.sheet(0), r, 1))).join(',');
    add('Special', 'fill down keeps $D$1 fixed', got === '20,30,40', got, '20,30,40');
  }
  return results;
}

/** Content checks: every task's reference solution passes (and an untouched sheet fails), in every region. */
export function runContentChecks() {
  const out = [];
  const levels = [L1, L2, L3, L4, L5];
  for (const L of levels) {
    for (const R of Object.values(REGIONS)) {
      for (const lesson of L.lessons) for (const k of ['guided', 'challenge']) {
        const r = selfCheck(lesson[k], R);
        out.push({ group: `Level ${L.level} (${R.id})`, name: `${lesson.id} ${k}`, pass: r.pass, got: r.pass ? 'solution passes' : JSON.stringify((r.res.items.find((i) => !i.ok) || {}).key || 'blank sheet passed'), expect: 'solution passes' });
      }
      const cap = L.capstone.task;
      cap.parts.forEach((p, i) => {
        const r = selfCheck({ ...cap, answers: p.answers, fill: p.fill, checks: p.checks }, R);
        out.push({ group: `Level ${L.level} (${R.id})`, name: `capstone part ${i + 1}`, pass: r.pass, got: r.pass ? 'solution passes' : 'fails', expect: 'solution passes' });
      });
    }
  }
  for (const ch of [ch1, ch2, ch3, ch4, ch5]) for (const sc of ch.scenes.filter((x) => x.type === 'task')) {
    const r = selfCheck(sc.task, REGIONS.US);
    out.push({ group: `Story chapter ${ch.chapter} (US)`, name: sc.title, pass: r.pass, got: r.pass ? 'solution passes' : JSON.stringify((r.res.items.find((i) => !i.ok) || {}).key || 'blank sheet passed'), expect: 'solution passes' });
  }
  for (const set of INTERVIEW_SETS) for (const task of set.tasks) for (const R of Object.values(REGIONS)) {
    const r = selfCheck(task, R);
    out.push({ group: `Interview (${R.id})`, name: `${set.id} ${task.id}`, pass: r.pass, got: r.pass ? 'solution passes' : JSON.stringify((r.res.items.find((i) => !i.ok) || {}).key || 'blank sheet passed'), expect: 'solution passes' });
  }
  // Labs: the reference answers compute, and the starter file has its named answer cells.
  for (const L of [L2, L3, L4, L5]) for (const lesson of L.lessons.filter((l) => l.lab)) for (const R of Object.values(REGIONS)) {
    let ok = true; let got = 'starter builds';
    try {
      const sb = starterBook(lesson.lab, R);
      const missing = Object.keys(lesson.lab.names || {}).filter((n) => !sb.names[n]);
      if (missing.length) { ok = false; got = 'missing name ' + missing[0]; }
    } catch (e) { ok = false; got = 'threw ' + e.message; }
    out.push({ group: `Labs (${R.id})`, name: `${lesson.id} starter file`, pass: ok, got, expect: 'starter builds' });
  }
  return out;
}

export function cli() {
  const content = runContentChecks();
  const cf = content.filter((r) => !r.pass);
  for (const f of cf) console.log(`FAIL [${f.group}] ${f.name}: ${f.got}`);
  console.log(`${content.length - cf.length}/${content.length} content checks passed`);
  const res = runEngineTests();
  const failed = res.filter((r) => !r.pass);
  for (const f of failed) console.log(`FAIL [${f.group}] ${f.name}\n     got ${f.got}  expected ${f.expect}`);
  console.log(`${res.length - failed.length}/${res.length} engine tests passed`);
  return failed.length + cf.length;
}
