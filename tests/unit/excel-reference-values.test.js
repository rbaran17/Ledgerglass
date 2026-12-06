// Results of the functions added in 02b-additional-functions.js, checked against the worked
// examples in Microsoft's function reference (and, for the array helpers, values that follow
// directly from the definition). Written independently of the implementation and its own tests.
import { expect, test } from "vitest";
import {
  createBlankWorkbook,
  getWorkbookCalculation,
  normalizeWorkbookInput,
} from "../../src/app/03-workbook-model.js";

const cases = [
  ["=EFFECT(0.0525,4)", 0.0535427],
  ["=NOMINAL(0.053543,4)", 0.05250032],
  ["=CUMIPMT(0.09/12,360,125000,13,24,0)", -11135.23213],
  ["=CUMPRINC(0.09/12,360,125000,13,24,0)", -934.1071234],
  ["=DOLLARDE(1.02,16)", 1.125],
  ["=DOLLARFR(1.125,16)", 1.02],
  ["=TBILLEQ(DATE(2008,3,31),DATE(2008,6,1),0.0914)", 0.094151494],
  ["=TBILLPRICE(DATE(2008,3,31),DATE(2008,6,1),0.09)", 98.45],
  ["=TBILLYIELD(DATE(2008,3,31),DATE(2008,6,1),98.45)", 0.091416963],
  ["=DURATION(DATE(2018,7,1),DATE(2048,1,1),0.08,0.09,2,1)", 10.9191453],
  ["=MDURATION(DATE(2008,1,1),DATE(2016,1,1),0.08,0.09,2,1)", 5.73567],
  ["=COUPDAYBS(DATE(2011,1,25),DATE(2011,11,15),2,1)", 71],
  ["=COUPDAYS(DATE(2011,1,25),DATE(2011,11,15),2,1)", 181],
  ["=COUPDAYSNC(DATE(2011,1,25),DATE(2011,11,15),2,1)", 110],
  ["=COUPNUM(DATE(2011,1,25),DATE(2011,11,15),2,1)", 2],
  ["=COUPNCD(DATE(2011,1,25),DATE(2011,11,15),2,1)-DATE(2011,5,15)", 0],
  ["=COUPPCD(DATE(2011,1,25),DATE(2011,11,15),2,1)-DATE(2010,11,15)", 0],
  ["=VDB(2400,300,10*365,0,1)", 1.31507],
  ["=VDB(2400,300,120,0,1)", 40],
  ["=VDB(2400,300,10,0,1)", 480],
  ["=VDB(2400,300,120,6,18)", 396.306],
  ["=VDB(2400,300,120,6,18,1.5)", 311.809],
  ["=VDB(2400,300,10,0,0.875,1.5)", 315],
  ["=PRICEDISC(DATE(2008,2,16),DATE(2008,3,1),0.0525,100,2)", 99.79583],
  [
    "=PRICEMAT(DATE(2008,2,15),DATE(2008,4,13),DATE(2007,11,11),0.061,0.061,0)",
    99.98449888,
  ],
  ["=YIELDDISC(DATE(2008,2,16),DATE(2008,3,1),99.795,100,2)", 0.052823],
  [
    "=YIELDMAT(DATE(2008,3,15),DATE(2008,11,3),DATE(2007,11,8),0.0625,100.0123,0)",
    0.060954,
  ],
  ["=DISC(DATE(2018,7,1),DATE(2048,1,1),97.975,100,1)", 0.000686],
  ["=INTRATE(DATE(2008,2,15),DATE(2008,5,15),1000000,1014420,2)", 0.05768],
  ["=RECEIVED(DATE(2008,2,15),DATE(2008,5,15),1000000,0.0575,2)", 1014584.654],
  ["=PDURATION(0.025,2000,2200)", 3.8598],
  ["=RRI(96,10000,11000)", 0.0009933],
  ["=ISPMT(0.1/12,1,36,8000000)", -64814.8148],
  ["=FVSCHEDULE(1,{0.09,0.11,0.1})", 1.33089],
  ["=PERCENTRANK.INC({13,12,11,8,4,3,2,1,1,1},2)", 0.333],
  ["=PERCENTRANK.EXC({1,2,3,6,6,6,7,8,9},7)", 0.7],
  ["=PERCENTRANK({13,12,11,8,4,3,2,1,1,1},4)", 0.555],
  ["=PROB({0,1,2,3},{0.2,0.3,0.1,0.4},2)", 0.1],
  ["=PROB({0,1,2,3},{0.2,0.3,0.1,0.4},1,3)", 0.8],
  ["=STDEV(1345,1301,1368,1322,1310,1370,1318,1350,1303,1299)", 27.46392],
  ["=VAR(1345,1301,1368,1322,1310,1370,1318,1350,1303,1299)", 754.2667],
  ["=STDEVP(1345,1301,1368,1322,1310,1370,1318,1350,1303,1299)", 26.0546],
  ["=TDIST(1.959999998,60,2)", 0.054645],
  ["=TDIST(1.959999998,60,1)", 0.027322],
  ["=TINV(0.05464,60)", 1.95996],
  ["=CHIDIST(18.307,10)", 0.0500006],
  ["=CHIINV(0.050001,10)", 18.306973],
  ["=FDIST(15.2069,6,4)", 0.01],
  ["=FINV(0.01,6,4)", 15.20686],
  ["=NORMSDIST(1.333333)", 0.908789],
  ["=NORMSINV(0.9088)", 1.3334],
  ["=NORMDIST(42,40,1.5,TRUE)", 0.9087888],
  ["=NORMINV(0.908789,40,1.5)", 42.000002],
  ["=CRITBINOM(6,0.5,0.75)", 4],
  ["=BINOMDIST(6,10,0.5,FALSE)", 0.2050781],
  ["=POISSON(2,5,TRUE)", 0.124652],
  ["=EXPONDIST(0.2,10,TRUE)", 0.86466472],
  ["=WEIBULL(105,20,100,TRUE)", 0.929581],
  ["=GAMMADIST(10.00001131,9,2,TRUE)", 0.068094],
  ["=GAMMAINV(0.068094,9,2)", 10.0000112],
  ["=LOGNORMDIST(4,3.5,1.2)", 0.0390836],
  ["=LOGINV(0.039084,3.5,1.2)", 4.0000252],
  ["=HYPGEOMDIST(1,4,8,20)", 0.363261],
  ["=NEGBINOMDIST(10,5,0.25)", 0.05504866],
  ["=BETADIST(2,8,10,1,3)", 0.6854706],
  ["=BETAINV(0.685470581,8,10,1,3)", 2],
  ["=CONFIDENCE(0.05,2.5,50)", 0.692952],
  ["=COVAR({3,2,4,5,6},{9,7,12,15,17})", 5.2],
  ["=ISODD(3)", true],
  ["=ISODD(2.5)", false],
  ["=ERF.PRECISE(0.745)", 0.70792892],
  ["=ERFC.PRECISE(1)", 0.15729921],
  ["=REDUCE(0,{1,2,3},LAMBDA(a,b,a+b))", 6],
  ["=SUM(MAP({1,2,3},LAMBDA(x,x*x)))", 14],
  ["=SUM(SCAN(0,{1,2,3},LAMBDA(a,b,a+b)))", 10],
  ["=INDEX(WRAPROWS({1,2,3,4,5,6},3),2,1)", 4],
  ["=INDEX(WRAPCOLS({1,2,3,4,5,6},3),1,2)", 4],
  ['=LENB("abc")', 3],
  ['=HYPERLINK("https://example.com","Site")', "Site"],
  ['=VALUETOTEXT("a",1)', '"a"'],
  ["=ARRAYTOTEXT({1,2;3,4},1)", "{1,2;3,4}"],
  ["=SHEETS()", 1],
  ["=SHEET()", 1],
  ['=CELL("row",B7)', 7],
  ['=CELL("address",B7)', "$B$7"],

  // R and C cannot be LAMBDA parameter names in Excel (they read as R1C1 references), so the
  // helpers below use longer names.
  ["=SUM(BYROW({1,2;3,4},LAMBDA(rw,SUM(rw))))", 10],
  ["=INDEX(BYCOL({1,2;3,4},LAMBDA(cl,SUM(cl))),1,2)", 6],
  ["=INDEX(MAKEARRAY(2,3,LAMBDA(ri,ci,ri*ci)),2,3)", 6],
];

test.each(cases)("%s", (formula, expected) => {
  const draft = createBlankWorkbook("Reference values");
  draft.sheets[0].cells.A1 = { raw: formula };
  const workbook = normalizeWorkbookInput(draft);
  const result = getWorkbookCalculation(workbook).calculator.getTypedValue(
    workbook.sheets[0].id,
    "A1",
  );
  if (typeof expected !== "number") {
    expect(result.value).toBe(expected);
    return;
  }
  expect(result.type).toBe("number");
  // The reference prints four to seven significant digits; allow for its rounding.
  const tolerance = Math.max(Math.abs(expected) * 2e-3, 1e-6);
  expect(Math.abs(result.value - expected)).toBeLessThanOrEqual(tolerance);
});
