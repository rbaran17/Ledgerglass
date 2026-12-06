import { strFromU8, unzipSync } from "fflate";
import { describe, expect, test } from "vitest";
import {
  builtinFunctionNames,
  createBlankWorkbook,
} from "../../src/app/03-workbook-model.js";
import {
  fromExcelFormulaText,
  toExcelFormulaText,
} from "../../src/app/06d-xlsx-outline-drawing-and-array-parts.js";
import {
  fromFutureFunctionFormulaText,
  futureFunctionPrefix,
  noPrefixFunctions,
  toFutureFunctionFormulaText,
  xlfnFunctions,
  xlwsFunctions,
} from "../../src/app/06e-xlsx-future-function-names.js";
import {
  exportWorkbookToXlsx,
  importWorkbookFile,
} from "../../src/sdk/files.js";
import {
  normalizeConditionalRules,
  normalizeDataValidationRules,
} from "../../src/sdk/rules.js";

/*
 * Excel stores a function newer than Excel 2007 as `_xlfn.NAME(` (FILTER and SORT as
 * `_xlfn._xlws.NAME(`) and the names LET and LAMBDA bind as `_xlpm.name`. These tests check the
 * table, the rewrite in both directions, the places the export writes formulas, and that a
 * round trip gives the text back exactly. They do not open the files in Excel.
 */

const to = toFutureFunctionFormulaText;
const from = fromFutureFunctionFormulaText;

describe("the prefix table", () => {
  const classified = [...noPrefixFunctions, ...xlfnFunctions, ...xlwsFunctions];

  test("classifies every function the engine implements, exactly once", () => {
    const missing = builtinFunctionNames.filter(
      (name) => futureFunctionPrefix(name) === undefined,
    );
    expect(missing, `not classified: ${missing.join(", ")}`).toEqual([]);
    const duplicates = classified.filter(
      (name, index) => classified.indexOf(name) !== index,
    );
    expect(duplicates).toEqual([]);
    expect(new Set(classified)).toEqual(new Set(builtinFunctionNames));
  });

  test("has the three groups at the sizes it was established with", () => {
    expect(xlwsFunctions).toEqual(["FILTER", "SORT"]);
    expect(xlfnFunctions).toHaveLength(157);
    expect(noPrefixFunctions).toHaveLength(344);
  });

  test.each([
    ["_xlfn._xlws.", ["FILTER", "SORT"]],
    [
      "_xlfn.",
      [
        "XLOOKUP",
        "XMATCH",
        "IFS",
        "SWITCH",
        "MAXIFS",
        "MINIFS",
        "CONCAT",
        "TEXTJOIN",
        "LET",
        "LAMBDA",
        "MAP",
        "REDUCE",
        "SCAN",
        "BYROW",
        "BYCOL",
        "MAKEARRAY",
        "SORTBY",
        "UNIQUE",
        "SEQUENCE",
        "RANDARRAY",
        "TEXTSPLIT",
        "TEXTBEFORE",
        "TEXTAFTER",
        "VSTACK",
        "HSTACK",
        "TAKE",
        "DROP",
        "CHOOSEROWS",
        "CHOOSECOLS",
        "TOROW",
        "TOCOL",
        "WRAPROWS",
        "WRAPCOLS",
        "EXPAND",
        "STDEV.S",
        "NORM.DIST",
        "T.DIST.2T",
        "PERCENTILE.INC",
        "RANK.EQ",
        "IFNA",
        "XOR",
        "DAYS",
        "ISOWEEKNUM",
        "NUMBERVALUE",
        "UNICHAR",
        "FORMULATEXT",
        "SHEET",
        "SHEETS",
        "BITAND",
        "REGEXTEST",
        "REGEXEXTRACT",
        "REGEXREPLACE",
        "GROUPBY",
        "PIVOTBY",
        "PERCENTOF",
        "TRIMRANGE",
        "ARRAYTOTEXT",
        "VALUETOTEXT",
        "ISOMITTED",
        "ENCODEURL",
        "AGGREGATE",
        "CEILING.MATH",
        "COVARIANCE.S",
        "FORECAST.LINEAR",
        "IMSINH",
        "BINOM.DIST.RANGE",
      ],
    ],
    [
      "",
      [
        "SUM",
        "IF",
        "VLOOKUP",
        "STDEV",
        "NORMDIST",
        "TDIST",
        "CEILING",
        "COUNTIFS",
        "SUMIFS",
        "IFERROR",
        "AVERAGEIFS",
        "NETWORKDAYS.INTL",
        "WORKDAY.INTL",
        "CONCATENATE",
        "RANK",
        "PERCENTILE",
        "HYPERLINK",
      ],
    ],
  ])("writes %j for each of its group's names", (prefix, names) => {
    for (const name of names) {
      expect(futureFunctionPrefix(name), name).toBe(prefix);
      expect(to(`${name}(A1)`), name).toBe(`${prefix}${name}(A1)`);
      expect(from(`${prefix}${name}(A1)`), name).toBe(`${name}(A1)`);
    }
  });

  test("every classified name rewrites and reads back, with spaces and lower case kept", () => {
    for (const name of classified.filter(
      (name) => name !== "LET" && name !== "LAMBDA",
    )) {
      const prefix = futureFunctionPrefix(name);
      expect(to(`1+${name}(A1,"x")`), name).toBe(`1+${prefix}${name}(A1,"x")`);
      expect(from(to(`${name} (A1)`)), name).toBe(`${name} (A1)`);
      const lower = name.toLowerCase();
      expect(from(to(`${lower}(A1)`)), lower).toBe(`${lower}(A1)`);
    }
  });
});

describe("rewriting formula text", () => {
  test("prefixes nested calls and leaves old functions alone", () => {
    expect(to("XLOOKUP(A1,B:B,C:C)")).toBe("_xlfn.XLOOKUP(A1,B:B,C:C)");
    expect(
      to('SUM(IFS(A1>1,1,TRUE,2),IFERROR(TEXTJOIN(",",TRUE,B1:B3),0))'),
    ).toBe(
      'SUM(_xlfn.IFS(A1>1,1,TRUE,2),IFERROR(_xlfn.TEXTJOIN(",",TRUE,B1:B3),0))',
    );
    expect(to("SORT(FILTER(A1:B9,B1:B9>1),2,-1)")).toBe(
      "_xlfn._xlws.SORT(_xlfn._xlws.FILTER(A1:B9,B1:B9>1),2,-1)",
    );
    expect(to("STDEV.S(A1:A9)/NORM.S.DIST(1,TRUE)")).toBe(
      "_xlfn.STDEV.S(A1:A9)/_xlfn.NORM.S.DIST(1,TRUE)",
    );
  });

  test("does not touch string literals", () => {
    expect(to('"XLOOKUP("&A1')).toBe('"XLOOKUP("&A1');
    expect(to('IFS(A1="IFS(x)",1,TRUE,"say ""SORT(1)""")')).toBe(
      '_xlfn.IFS(A1="IFS(x)",1,TRUE,"say ""SORT(1)""")',
    );
  });

  test("does not touch sheet names, defined names or structured references", () => {
    expect(to("IFS!A1+XLOOKUP!B2")).toBe("IFS!A1+XLOOKUP!B2");
    expect(to("'IFS'!A1+'it''s XLOOKUP(1)'!B2")).toBe(
      "'IFS'!A1+'it''s XLOOKUP(1)'!B2",
    );
    expect(to("IFS(1,2)+Sheet1!IFS")).toBe("_xlfn.IFS(1,2)+Sheet1!IFS");
    expect(to("MyIFS+IFS+SUM(XOR)")).toBe("MyIFS+IFS+SUM(XOR)");
    expect(
      to('SUM(Table1[IFS(x)])+TEXTJOIN(",",1,Table1[[#Data],[SORT]])'),
    ).toBe('SUM(Table1[IFS(x)])+_xlfn.TEXTJOIN(",",1,Table1[[#Data],[SORT]])');
    expect(to("Table1[[#This Row],[It'[s]]]*XOR(1,0)")).toBe(
      "Table1[[#This Row],[It'[s]]]*_xlfn.XOR(1,0)",
    );
    // A name from another function family, or a user function, is not in the table.
    expect(to("MyLambda(2)+SUM(1)")).toBe("MyLambda(2)+SUM(1)");
    // Sheet-qualified: a name behind `!` is never a function call.
    expect(to("Sheet1!XLOOKUP(1)")).toBe("Sheet1!XLOOKUP(1)");
  });

  test("is idempotent", () => {
    for (const formula of [
      "XLOOKUP(1,A:A,B:B)",
      "FILTER(A1:A3,A1:A3>1)",
      "LET(x,1,x+1)",
      "SUM(1,2)",
    ])
      expect(to(to(formula))).toBe(to(formula));
    expect(to("_xlfn.XLOOKUP(1,A:A,B:B)")).toBe("_xlfn.XLOOKUP(1,A:A,B:B)");
  });

  test("prefixes LAMBDA parameters and every use of them with _xlpm.", () => {
    expect(to("LAMBDA(x,x+1)")).toBe("_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)");
    expect(to("LAMBDA(x, y, x*y+X)")).toBe(
      "_xlfn.LAMBDA(_xlpm.x, _xlpm.y, _xlpm.x*_xlpm.y+_xlpm.X)",
    );
    expect(to("MAP(A1:A3,LAMBDA(v,v*2))")).toBe(
      "_xlfn.MAP(A1:A3,_xlfn.LAMBDA(_xlpm.v,_xlpm.v*2))",
    );
    expect(to("BYROW(A1:C3,LAMBDA(r,IFS(SUM(r)>1,1,TRUE,0)))")).toBe(
      "_xlfn.BYROW(A1:C3,_xlfn.LAMBDA(_xlpm.r,_xlfn.IFS(SUM(_xlpm.r)>1,1,TRUE,0)))",
    );
    // A name only counts inside the LAMBDA that binds it.
    expect(to("LAMBDA(x,x)(1)+x")).toBe("_xlfn.LAMBDA(_xlpm.x,_xlpm.x)(1)+x");
    expect(to("REDUCE(0,A1:A3,LAMBDA(acc,v,acc+v))")).toBe(
      "_xlfn.REDUCE(0,A1:A3,_xlfn.LAMBDA(_xlpm.acc,_xlpm.v,_xlpm.acc+_xlpm.v))",
    );
  });

  test("prefixes LET names, in order of definition", () => {
    expect(to("LET(x,1,y,x+1,x+y)")).toBe(
      "_xlfn.LET(_xlpm.x,1,_xlpm.y,_xlpm.x+1,_xlpm.x+_xlpm.y)",
    );
    // The value of a name is read before the name exists.
    expect(to("LET(x,x+1,x)")).toBe("_xlfn.LET(_xlpm.x,x+1,_xlpm.x)");
    // A name in a string or after a sheet reference is not the LET name.
    expect(to('LET(x,1,"x"&Sheet1!x&x)')).toBe(
      '_xlfn.LET(_xlpm.x,1,"x"&Sheet1!x&_xlpm.x)',
    );
    // A LET name that holds a LAMBDA is called as a function.
    expect(to("LET(f,LAMBDA(a,a+1),f(2))")).toBe(
      "_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.a,_xlpm.a+1),_xlpm.f(2))",
    );
    expect(to("LET(x,1,LET(x,2,x)+x)")).toBe(
      "_xlfn.LET(_xlpm.x,1,_xlfn.LET(_xlpm.x,2,_xlpm.x)+_xlpm.x)",
    );
  });

  test("reads the stored form back", () => {
    expect(from("_xlfn.LET(_xlpm.x,1,_xlfn.XLOOKUP(_xlpm.x,A:A,B:B))")).toBe(
      "LET(x,1,XLOOKUP(x,A:A,B:B))",
    );
    expect(from("_xlfn._xlws.SORT(_xlfn.UNIQUE(A1:A9))")).toBe(
      "SORT(UNIQUE(A1:A9))",
    );
    expect(from('"_xlfn.IFS("&_xlfn.IFS(1,2)')).toBe('"_xlfn.IFS("&IFS(1,2)');
    expect(from("'_xlfn.X'!A1+_xlfn.IFS")).toBe("'_xlfn.X'!A1+_xlfn.IFS");
    expect(from("_XLFN.ifs(1,2)")).toBe("ifs(1,2)");
  });

  test("spill references still become ANCHORARRAY and back", () => {
    expect(toExcelFormulaText("SUM(A1#)+XLOOKUP(1,B1#,C1#)")).toBe(
      "SUM(_xlfn.ANCHORARRAY(A1))+_xlfn.XLOOKUP(1,_xlfn.ANCHORARRAY(B1),_xlfn.ANCHORARRAY(C1))",
    );
    expect(
      fromExcelFormulaText(toExcelFormulaText("SUM(A1#)+XLOOKUP(1,B1#,C1#)")),
    ).toBe("SUM(A1#)+XLOOKUP(1,B1#,C1#)");
  });

  test("round trips a table of awkward formulas exactly", () => {
    const formulas = [
      'IF(A1="",XLOOKUP(B1,Data!A:A,Data!B:B,"none"),0)',
      "'Sheet with IFS(x)'!A1+TEXTJOIN(\", \",TRUE,A1:A9)",
      'LET(total,SUM(A1:A9),pct,total/100,TEXT(pct,"0%")&" of "&total)',
      "MAKEARRAY(3,3,LAMBDA(r,c,r*c))",
      "SCAN(0,A1:A5,LAMBDA(a,b,a+b))",
      "IFNA(MATCH(1,A1:A3,0),XMATCH(1,B1:B3))",
      'A1:INDEX(B:B,MAXIFS(C:C,D:D,">1"))',
      "SUM(Table1[Amount])+FILTER(Table1[[#Data],[IFS]],Table1[Flag])",
      "ISOMITTED(x)",
      'REGEXTEST(A1,"^SORT\\(")',
      "GROUPBY(A1:A9,B1:B9,SUM)",
      "{1,2;3,4}+SEQUENCE(2,2)",
      "-XLOOKUP(1,A:A,B:B)^2",
    ];
    for (const formula of formulas) {
      const stored = toExcelFormulaText(formula);
      expect(fromExcelFormulaText(stored), formula).toBe(formula);
    }
    expect(toExcelFormulaText(formulas[0])).toBe(
      'IF(A1="",_xlfn.XLOOKUP(B1,Data!A:A,Data!B:B,"none"),0)',
    );
  });
});

describe("the XLSX export and import", () => {
  const unescapeXml = (text) =>
    text
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'")
      .replace(/&gt;/g, ">")
      .replace(/&lt;/g, "<")
      .replace(/&amp;/g, "&");
  const sheetXml = async (workbook) => {
    const result = await exportWorkbookToXlsx(workbook);
    const parts = unzipSync(new Uint8Array(await result.blob.arrayBuffer()));
    return { result, parts, xml: strFromU8(parts["xl/worksheets/sheet1.xml"]) };
  };
  const roundTrip = async (workbook) => {
    const { result } = await sheetXml(workbook);
    const imported = await importWorkbookFile(
      new File([result.blob], "book.xlsx"),
    );
    return imported.workbook;
  };
  const book = (cells) => {
    const workbook = createBlankWorkbook("Future");
    const sheet = workbook.sheets[0];
    [5, 3, 8].forEach((value, index) => {
      sheet.cells[`A${index + 1}`] = { raw: value };
      sheet.cells[`B${index + 1}`] = { raw: value * 10 };
    });
    for (const [address, raw] of Object.entries(cells))
      sheet.cells[address] = { raw };
    return workbook;
  };

  test("ordinary cell formulas are written with their prefixes", async () => {
    const workbook = book({
      D1: "=XLOOKUP(8,A1:A3,B1:B3)",
      D2: '=IFS(A1>9,"big",TRUE,"small")',
      D3: '=TEXTJOIN("-",TRUE,A1:A3)',
      D4: "=SUM(A1:A3)+STDEV.S(A1:A3)",
      D5: '="XLOOKUP("&A1',
      D6: '=MAXIFS(B1:B3,A1:A3,">3")+IFERROR(NUMBERVALUE("3"),0)',
      D7: "=LET(x,A1,y,A2,x+y)",
      D8: "=LAMBDA(x,x+1)(A1)",
      D9: "=SUM(MAP(A1:A3,LAMBDA(v,v*2)))",
    });
    const { xml } = await sheetXml(workbook);
    const formulaOf = (address) =>
      unescapeXml(
        new RegExp(`<c r="${address}"[^>]*><f>([^<]*)</f>`).exec(xml)?.[1] ??
          "",
      );
    expect(formulaOf("D1")).toBe("_xlfn.XLOOKUP(8,A1:A3,B1:B3)");
    expect(formulaOf("D2")).toBe('_xlfn.IFS(A1>9,"big",TRUE,"small")');
    expect(formulaOf("D3")).toBe('_xlfn.TEXTJOIN("-",TRUE,A1:A3)');
    expect(formulaOf("D4")).toBe("SUM(A1:A3)+_xlfn.STDEV.S(A1:A3)");
    expect(formulaOf("D5")).toBe('"XLOOKUP("&A1');
    expect(formulaOf("D6")).toBe(
      '_xlfn.MAXIFS(B1:B3,A1:A3,">3")+IFERROR(_xlfn.NUMBERVALUE("3"),0)',
    );
    expect(formulaOf("D7")).toBe(
      "_xlfn.LET(_xlpm.x,A1,_xlpm.y,A2,_xlpm.x+_xlpm.y)",
    );
    expect(formulaOf("D8")).toBe("_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)(A1)");
    expect(formulaOf("D9")).toBe(
      "SUM(_xlfn.MAP(A1:A3,_xlfn.LAMBDA(_xlpm.v,_xlpm.v*2)))",
    );
  });

  test("dynamic-array formulas keep their prefixes and ordinary ones get them too", async () => {
    const workbook = book({
      D1: "=SORT(A1:A3)",
      F1: "=FILTER(A1:B3,A1:A3>3)",
      H1: "=TAKE(SORT(A1:A3,1,-1),2)",
      D8: "=XLOOKUP(5,A1:A3,B1:B3)",
    });
    const { xml } = await sheetXml(workbook);
    expect(xml).toContain(">_xlfn._xlws.SORT(A1:A3)</f>");
    expect(xml).toContain("_xlfn._xlws.FILTER(A1:B3,A1:A3&gt;3)");
    expect(xml).toContain("_xlfn.TAKE(_xlfn._xlws.SORT(A1:A3,1,-1),2)");
    expect(xml).toContain("<f>_xlfn.XLOOKUP(5,A1:A3,B1:B3)</f>");
  });

  test("a sheet called like a function is left alone", async () => {
    const workbook = createBlankWorkbook("Names");
    workbook.sheets[0].name = "IFS";
    workbook.sheets[0].cells.A1 = { raw: 4 };
    workbook.sheets[0].cells.B1 = { raw: "=IFS!A1+'IFS'!A1+SUM(IFS!A1:A1)" };
    workbook.sheets[0].cells.B2 = { raw: "=IFS(A1>1,10,TRUE,0)" };
    const xml = unescapeXml((await sheetXml(workbook)).xml);
    expect(xml).toContain("<f>IFS!A1+'IFS'!A1+SUM(IFS!A1:A1)</f>");
    expect(xml).toContain("<f>_xlfn.IFS(A1>1,10,TRUE,0)</f>");
    const sheet = (await roundTrip(workbook)).sheets[0];
    expect(sheet.name).toBe("IFS");
    expect(sheet.cells.B1.raw).toBe("=IFS!A1+'IFS'!A1+SUM(IFS!A1:A1)");
    expect(sheet.cells.B2.raw).toBe("=IFS(A1>1,10,TRUE,0)");
  });

  test("round trip gives the formula text back exactly", async () => {
    const cells = {
      D1: "=XLOOKUP(8,A1:A3,B1:B3)",
      D2: '=IFS(A1>9,"big",TRUE,"small")',
      D3: '=TEXTJOIN("-",TRUE,A1:A3)',
      D4: "=SUM(A1:A3)+STDEV.S(A1:A3)+NORM.DIST(1,0,1,TRUE)",
      D5: '="XLOOKUP("&A1',
      D6: '=MAXIFS(B1:B3,A1:A3,">3")',
      D7: "=LET(x,A1,y,A2,x+y)",
      D8: "=LAMBDA(x,x+1)(A1)",
      D9: "=SUM(MAP(A1:A3,LAMBDA(v,v*2)))",
      D10: "=SORT(A1:A3)",
      D11: "=SUM(SORT(A1:A3)#)",
      D12: "=ifs(A1>1,1,TRUE,0)",
      D13: "=IFNA(XMATCH(8,A1:A3),0)+DAYS(5,3)+BITAND(6,3)",
      D14: "=SUM(SEQUENCE(3))+COUNTA(UNIQUE(A1:A3))",
    };
    const imported = await roundTrip(book(cells));
    for (const [address, raw] of Object.entries(cells))
      expect(imported.sheets[0].cells[address].raw, address).toBe(raw);
    // Exporting what was imported gives the same stored formulas.
    const first = await sheetXml(book(cells));
    const second = await sheetXml(imported);
    const formulas = (xml) =>
      [...xml.matchAll(/<f[^>]*>([^<]*)<\/f>/g)].map((match) => match[1]);
    expect(formulas(second.xml)).toEqual(formulas(first.xml));
  });

  test("a file Excel wrote, with prefixes and a shared formula, reads as typed", async () => {
    const workbook = book({
      D1: "=XLOOKUP(5,A1:A3,B1:B3)",
      D2: "=XLOOKUP(3,A1:A3,B1:B3)",
      D3: "=LET(x,A1,x*2)",
    });
    const { result } = await sheetXml(workbook);
    const parts = unzipSync(new Uint8Array(await result.blob.arrayBuffer()));
    // Rewrite D2 and D3's formulas into a shared group the way Excel saves one.
    let xml = strFromU8(parts["xl/worksheets/sheet1.xml"]);
    xml = xml
      .replace(
        /(<c r="D1"[^>]*>)<f>[^<]*<\/f>/,
        (match, cell) =>
          `${cell}<f t="shared" ref="D1:D2" si="0">_xlfn.XLOOKUP(A1,$A$1:$A$3,$B$1:$B$3)</f>`,
      )
      .replace(
        /(<c r="D2"[^>]*>)<f>[^<]*<\/f>/,
        (match, cell) => `${cell}<f t="shared" si="0"/>`,
      );
    expect(xml).toContain('t="shared"');
    const { zipSync, strToU8 } = await import("fflate");
    parts["xl/worksheets/sheet1.xml"] = strToU8(xml);
    const imported = await importWorkbookFile(
      new File([zipSync(parts)], "excel.xlsx"),
    );
    const cells = imported.workbook.sheets[0].cells;
    expect(cells.D1.raw).toBe("=XLOOKUP(A1,$A$1:$A$3,$B$1:$B$3)");
    expect(cells.D2.raw).toBe("=XLOOKUP(A2,$A$1:$A$3,$B$1:$B$3)");
    expect(cells.D3.raw).toBe("=LET(x,A1,x*2)");
  });

  test("a defined name that uses a future function is stored and read back with it", async () => {
    const workbook = book({ D1: "=Lookup8+Doubler(2)" });
    workbook.definedNames = [
      {
        name: "Lookup8",
        refersTo: "=XLOOKUP(8,Sheet1!$A$1:$A$3,Sheet1!$B$1:$B$3)",
      },
      { name: "Doubler", refersTo: "=LAMBDA(x,x*2)" },
      { name: "Joined", refersTo: '=TEXTJOIN("-",TRUE,Sheet1!$A$1:$A$3)' },
    ];
    const { parts } = await sheetXml(workbook);
    const workbookXml = unescapeXml(strFromU8(parts["xl/workbook.xml"]));
    expect(workbookXml).toContain(
      ">_xlfn.XLOOKUP(8,Sheet1!$A$1:$A$3,Sheet1!$B$1:$B$3)</definedName>",
    );
    expect(workbookXml).toContain(
      ">_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)</definedName>",
    );
    expect(workbookXml).toContain(
      '>_xlfn.TEXTJOIN("-",TRUE,Sheet1!$A$1:$A$3)</definedName>',
    );
    const imported = await roundTrip(workbook);
    expect(
      imported.definedNames.map(({ name, refersTo }) => [name, refersTo]),
    ).toEqual([
      ["Lookup8", "=XLOOKUP(8,Sheet1!$A$1:$A$3,Sheet1!$B$1:$B$3)"],
      ["Doubler", "=LAMBDA(x,x*2)"],
      ["Joined", '=TEXTJOIN("-",TRUE,Sheet1!$A$1:$A$3)'],
    ]);
  });

  test("custom validation and conditional-format formulas are prefixed and read back", async () => {
    const workbook = book({});
    workbook.sheets[0].validations = normalizeDataValidationRules([
      {
        id: "v1",
        range: "E1:E3",
        kind: "custom",
        operator: "equal",
        min: 0,
        max: 0,
        list: [],
        allowBlank: true,
        message: "Not allowed",
        formula: "=IFS(E1>1,TRUE,TRUE,FALSE)",
      },
    ]);
    workbook.sheets[0].conditionalFormats = normalizeConditionalRules([
      {
        id: "c1",
        range: "A1:A3",
        kind: "formula",
        value: "",
        second: "",
        fill: "#ffcccc",
        color: "#000000",
        formula: "=ISNUMBER(XMATCH(A1,B1:B3))",
      },
    ]);
    const { xml } = await sheetXml(workbook);
    expect(xml).toMatch(
      /<dataValidation[^>]*>\s*<formula1>_xlfn\.IFS\(E1&gt;1,TRUE,TRUE,FALSE\)<\/formula1>/,
    );
    expect(xml).toMatch(
      /<cfRule[^>]*>\s*<formula>ISNUMBER\(_xlfn\.XMATCH\(A1,B1:B3\)\)<\/formula>/,
    );
    const sheet = (await roundTrip(workbook)).sheets[0];
    expect(sheet.validations[0].formula).toBe("=IFS(E1>1,TRUE,TRUE,FALSE)");
    expect(sheet.conditionalFormats[0].formula).toBe(
      "=ISNUMBER(XMATCH(A1,B1:B3))",
    );
  });
});
