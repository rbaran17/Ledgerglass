import { describe, expect, test } from "vitest";
import ExcelJS from "exceljs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createBlankWorkbook } from "../../src/app/03-workbook-model.js";
import {
  exportWorkbookToXlsx,
  importWorkbookFile,
} from "../../src/sdk/files.js";

const relationshipsNamespace =
  "http://schemas.openxmlformats.org/package/2006/relationships";
const officeRelationships =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/**
 * Builds an XLSX file the way openpyxl and Excel write linked cells: the cell
 * keeps its own value and type, and the worksheet lists the links separately.
 * `links` entries are { ref, url } for a web or email link and
 * { ref, location } for a link to a place in the workbook.
 */
async function linkedWorkbookFile(fill, links, change = (parts) => parts) {
  const source = new ExcelJS.Workbook();
  fill(source);
  const parts = unzipSync(new Uint8Array(await source.xlsx.writeBuffer()));
  const relationships = [];
  const elements = links.map((link) => {
    const location = link.location
      ? ` location="${link.location.replace(/&/g, "&amp;")}"`
      : "";
    if (!link.url) return `<hyperlink ref="${link.ref}"${location}/>`;
    const id = `rId${relationships.length + 1}`;
    relationships.push(
      `<Relationship Type="${officeRelationships}/hyperlink" Target="${link.url}" TargetMode="External" Id="${id}"/>`,
    );
    return `<hyperlink xmlns:r="${officeRelationships}" ref="${link.ref}"${location} r:id="${id}"/>`;
  });
  if (elements.length)
    parts["xl/worksheets/sheet1.xml"] = strToU8(
      strFromU8(parts["xl/worksheets/sheet1.xml"]).replace(
        "<pageMargins",
        `<hyperlinks>${elements.join("")}</hyperlinks><pageMargins`,
      ),
    );
  if (relationships.length)
    parts["xl/worksheets/_rels/sheet1.xml.rels"] = strToU8(
      `<Relationships xmlns="${relationshipsNamespace}">${relationships.join("")}</Relationships>`,
    );
  return new File([zipSync(change(parts))], "linked.xlsx");
}

const linkWarnings = (result) =>
  result.warnings.filter((warning) => /could not be imported/.test(warning));

describe("XLSX import of linked cells", () => {
  test("a numeric linked cell imports as a number with its link", async () => {
    const file = await linkedWorkbookFile(
      (source) => {
        source.addWorksheet("Data").getCell("A1").value = 5;
      },
      [{ ref: "A1", url: "https://example.com/" }],
    );
    const result = await importWorkbookFile(file);
    expect(result.workbook.sheets[0].cells.A1).toEqual({
      raw: 5,
      hyperlink: { kind: "external", url: "https://example.com/" },
    });
    expect(linkWarnings(result)).toEqual([]);
  });

  test("a text linked cell keeps its link", async () => {
    const file = await linkedWorkbookFile(
      (source) => {
        const sheet = source.addWorksheet("Data");
        sheet.getCell("A1").value = "x";
        sheet.getCell("A2").value = "write";
        sheet.getCell("A3").value = "=not a formula";
      },
      [
        { ref: "A1", url: "https://example.com/page?a=1" },
        { ref: "A2", url: "mailto:someone@example.com" },
        { ref: "A3", url: "http://example.com/" },
      ],
    );
    const { cells } = (await importWorkbookFile(file)).workbook.sheets[0];
    expect(cells.A1).toEqual({
      raw: "x",
      hyperlink: { kind: "external", url: "https://example.com/page?a=1" },
    });
    expect(cells.A2.hyperlink).toEqual({
      kind: "external",
      url: "mailto:someone@example.com",
    });
    // Text that starts with "=" is still kept as text, never run as a formula.
    expect(cells.A3).toMatchObject({ raw: "=not a formula", literal: true });
    expect(cells.A3.hyperlink.url).toBe("http://example.com/");
  });

  test("boolean, date and formula cells keep their value and their link", async () => {
    const file = await linkedWorkbookFile(
      (source) => {
        const sheet = source.addWorksheet("Data");
        sheet.getCell("A1").value = true;
        sheet.getCell("A2").value = new Date(Date.UTC(2024, 0, 2));
        sheet.getCell("A3").value = 4;
        sheet.getCell("A4").value = { formula: "A3*2", result: 8 };
      },
      [
        { ref: "A1", url: "https://example.com/b" },
        { ref: "A2", url: "https://example.com/d" },
        { ref: "A4", url: "https://example.com/f" },
      ],
    );
    const { cells } = (await importWorkbookFile(file)).workbook.sheets[0];
    expect(cells.A1.raw).toBe(true);
    expect(cells.A2.raw).toBe(45293);
    expect(cells.A4.raw).toBe("=A3*2");
    for (const address of ["A1", "A2", "A4"])
      expect(cells[address].hyperlink.kind).toBe("external");
  });

  test("an internal link resolves to the right sheet id and address", async () => {
    const file = await linkedWorkbookFile(
      (source) => {
        const sheet = source.addWorksheet("Data");
        sheet.getCell("A1").value = "to the other sheet";
        sheet.getCell("A2").value = 7;
        sheet.getCell("A3").value = "same sheet";
        // The form ExcelJS itself writes: a "#Sheet!A1" address.
        sheet.getCell("A4").value = { text: "hash", hyperlink: "#Notes!B2" };
        source.addWorksheet("My Sheet's").getCell("A1").value = "t";
        source.addWorksheet("Notes").getCell("A1").value = "n";
      },
      [
        { ref: "A1", location: "'My Sheet''s'!$C$3" },
        { ref: "A2", location: "notes!D4:E5" },
        { ref: "A3", location: "B9" },
      ],
    );
    const result = await importWorkbookFile(file);
    const [data, quoted, notes] = result.workbook.sheets;
    expect(data.cells.A1).toEqual({
      raw: "to the other sheet",
      hyperlink: { kind: "internal", sheetId: quoted.id, address: "C3" },
    });
    expect(data.cells.A2).toEqual({
      raw: 7,
      hyperlink: { kind: "internal", sheetId: notes.id, address: "D4" },
    });
    expect(data.cells.A3.hyperlink).toEqual({
      kind: "internal",
      sheetId: data.id,
      address: "B9",
    });
    expect(data.cells.A4).toEqual({
      raw: "hash",
      hyperlink: { kind: "internal", sheetId: notes.id, address: "B2" },
    });
    expect(linkWarnings(result)).toEqual([]);
  });

  test("a link on a range of cells reaches every filled cell in it", async () => {
    const file = await linkedWorkbookFile(
      (source) => {
        const sheet = source.addWorksheet("Data");
        sheet.getCell("A1").value = "one";
        sheet.getCell("A2").value = 2;
      },
      [{ ref: "A1:A3", url: "https://example.com/range" }],
    );
    const { cells } = (await importWorkbookFile(file)).workbook.sheets[0];
    expect(cells.A1.hyperlink.url).toBe("https://example.com/range");
    expect(cells.A2).toMatchObject({ raw: 2 });
    expect(cells.A2.hyperlink.url).toBe("https://example.com/range");
    expect(cells.A3).toBeUndefined();
  });

  test("an invalid link produces a warning and not a failure", async () => {
    const file = await linkedWorkbookFile(
      (source) => {
        const sheet = source.addWorksheet("Data");
        sheet.getCell("A1").value = "local file";
        sheet.getCell("A2").value = 12;
        sheet.getCell("A3").value = "missing sheet";
        sheet.getCell("A4").value = "named range";
        sheet.getCell("A5").value = "fine";
      },
      [
        { ref: "A1", url: "file:///etc/passwd" },
        { ref: "A2", url: "https://user:secret@example.com/" },
        { ref: "A3", location: "Gone!A1" },
        { ref: "A4", location: "QuarterTotals" },
        { ref: "A5", url: "https://example.com/" },
        { ref: "C7", url: "https://example.com/empty" },
      ],
    );
    const result = await importWorkbookFile(file);
    const { cells } = result.workbook.sheets[0];
    expect(cells.A1).toEqual({ raw: "local file" });
    expect(cells.A2).toEqual({ raw: 12 });
    expect(cells.A3).toEqual({ raw: "missing sheet" });
    expect(cells.A4).toEqual({ raw: "named range" });
    expect(cells.A5.hyperlink.url).toBe("https://example.com/");
    expect(cells.C7).toBeUndefined();
    const [warning, ...others] = linkWarnings(result);
    expect(others).toEqual([]);
    expect(warning).toMatch(/^5 cell links could not be imported\. /);
    expect(warning).toContain("The cell values were kept");
    expect(warning).toContain(
      "Data!A1: Only https://, http:// and mailto: links are supported.",
    );
    expect(warning).toContain(
      "Data!A2: Links cannot contain embedded credentials.",
    );
    expect(warning).toContain('Data!A3: It points to the worksheet "Gone"');
    expect(warning).toContain("Data!A4: It points to a named range");
    expect(warning).toContain("Data!C7: The linked cell is empty");
    expect(warning).not.toContain("secret");
  });
});

describe("XLSX export of linked cells", () => {
  function linkedWorkbook(secondSheetName = "Q1 & Q2") {
    const workbook = createBlankWorkbook("Links");
    workbook.sheets.push({
      ...structuredClone(workbook.sheets[0]),
      id: "second-sheet",
      name: secondSheetName,
      cells: { A1: { raw: "target" } },
    });
    Object.assign(workbook.sheets[0].cells, {
      A1: {
        raw: 5,
        hyperlink: { kind: "external", url: "https://example.com/?a=1&b=2" },
      },
      A2: {
        raw: "write",
        hyperlink: { kind: "external", url: "mailto:someone@example.com" },
      },
      A3: {
        raw: "=A1*2",
        hyperlink: { kind: "internal", sheetId: "second-sheet", address: "B7" },
      },
      A4: { raw: "plain" },
    });
    return workbook;
  }
  const linksOf = (workbook) =>
    Object.fromEntries(
      Object.entries(workbook.sheets[0].cells).map(([address, cell]) => [
        address,
        [cell.raw, cell.hyperlink?.url ?? cell.hyperlink?.address],
      ]),
    );
  const expectedLinks = {
    A1: [5, "https://example.com/?a=1&b=2"],
    A2: ["write", "mailto:someone@example.com"],
    A3: ["=A1*2", "B7"],
    A4: ["plain", undefined],
  };

  test("links survive export and import, with values and types unchanged", async () => {
    const { blob } = await exportWorkbookToXlsx(linkedWorkbook());
    const first = await importWorkbookFile(new File([blob], "links.xlsx"));
    expect(linksOf(first.workbook)).toEqual(expectedLinks);
    expect(first.workbook.sheets[0].cells.A3.hyperlink).toEqual({
      kind: "internal",
      sheetId: first.workbook.sheets[1].id,
      address: "B7",
    });
    expect(linkWarnings(first)).toEqual([]);

    // A workbook that came from an XLSX file keeps its source; export it again.
    const again = await exportWorkbookToXlsx(first.workbook);
    const second = await importWorkbookFile(
      new File([again.blob], "links-again.xlsx"),
    );
    expect(linksOf(second.workbook)).toEqual(expectedLinks);
  });

  test("the exported file is one other spreadsheet readers understand", async () => {
    const { blob } = await exportWorkbookToXlsx(linkedWorkbook("Q1 & Q2 it's"));
    const reader = new ExcelJS.Workbook();
    await reader.xlsx.load(await blob.arrayBuffer());
    const sheet = reader.worksheets[0];
    expect(sheet.getCell("A1").value).toEqual({
      text: 5,
      hyperlink: "https://example.com/?a=1&b=2",
    });
    expect(sheet.getCell("A2").hyperlink).toBe("mailto:someone@example.com");
    const sheetXml = strFromU8(
      unzipSync(new Uint8Array(await blob.arrayBuffer()))[
        "xl/worksheets/sheet1.xml"
      ],
    );
    expect(sheetXml).toContain(
      `<hyperlink ref="A3" location="&apos;Q1 &amp; Q2 it&apos;&apos;s&apos;!B7"/>`,
    );
    expect(sheetXml.indexOf("<hyperlinks>")).toBeGreaterThan(
      sheetXml.indexOf("</sheetData>"),
    );
    expect(sheetXml.indexOf("<hyperlinks>")).toBeLessThan(
      sheetXml.indexOf("<pageMargins"),
    );
  });

  test("separate link display text is reported as not exported", async () => {
    const workbook = linkedWorkbook();
    workbook.sheets[0].cells.A2.hyperlink.label = "Write to us";
    const { warnings } = await exportWorkbookToXlsx(workbook);
    expect(warnings.some((item) => /link display text/i.test(item))).toBe(true);
    const plain = await exportWorkbookToXlsx(linkedWorkbook());
    expect(plain.warnings.some((item) => /link display text/i.test(item))).toBe(
      false,
    );
  });
});

describe("XLSX import of cell notes written by other tools", () => {
  // openpyxl stores notes at xl/comments/comment1.xml as plain text and
  // addresses them with an absolute path.
  const asOpenpyxlWritesNotes = (parts) => {
    parts["xl/comments/comment1.xml"] = strToU8(
      strFromU8(parts["xl/comments1.xml"]).replace(
        /<text>[\s\S]*?<\/text>/,
        "<text><t>check this figure</t></text>",
      ),
    );
    parts["xl/drawings/commentsDrawing1.vml"] =
      parts["xl/drawings/vmlDrawing1.vml"];
    delete parts["xl/comments1.xml"];
    delete parts["xl/drawings/vmlDrawing1.vml"];
    parts["xl/worksheets/_rels/sheet1.xml.rels"] = strToU8(
      strFromU8(parts["xl/worksheets/_rels/sheet1.xml.rels"])
        .replace("../comments1.xml", "/xl/comments/comment1.xml")
        .replace(
          "../drawings/vmlDrawing1.vml",
          "/xl/drawings/commentsDrawing1.vml",
        ),
    );
    parts["[Content_Types].xml"] = strToU8(
      strFromU8(parts["[Content_Types].xml"])
        .replace("/xl/comments1.xml", "/xl/comments/comment1.xml")
        .replace(
          "/xl/drawings/vmlDrawing1.vml",
          "/xl/drawings/commentsDrawing1.vml",
        ),
    );
    return parts;
  };
  const withNote = (source) => {
    const sheet = source.addWorksheet("Data");
    sheet.getCell("A1").value = "noted";
    sheet.getCell("A1").note = "placeholder";
    sheet.getCell("B1").value = 3;
  };

  test("notes stored outside the usual part names are imported", async () => {
    const result = await importWorkbookFile(
      await linkedWorkbookFile(withNote, [], asOpenpyxlWritesNotes),
    );
    expect(result.workbook.sheets[0].cells).toMatchObject({
      A1: { raw: "noted", note: "check this figure" },
      B1: { raw: 3 },
    });
  });

  test("notes that cannot be read are left out with a warning", async () => {
    const result = await importWorkbookFile(
      await linkedWorkbookFile(withNote, [], (parts) => {
        const aligned = asOpenpyxlWritesNotes(parts);
        // Well-formed XML that is not a notes part makes the reader fail.
        aligned["xl/comments/comment1.xml"] = strToU8("<foo/>");
        return aligned;
      }),
    );
    const { cells } = result.workbook.sheets[0];
    expect(cells.A1.raw).toBe("noted");
    expect(cells.B1.raw).toBe(3);
    expect(cells.A1.note).toBeUndefined();
    expect(
      result.warnings.filter((warning) =>
        /cell notes \(comments\) in this file could not be read/.test(warning),
      ),
    ).toHaveLength(1);
  });
});
