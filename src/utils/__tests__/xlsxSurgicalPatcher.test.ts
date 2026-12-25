import { describe, it, expect } from "vite-plus/test";
import * as XLSX from "xlsx";
import { buildXlsxSourcePackage, patchXlsxPackageSurgically } from "../xlsxSurgicalPatcher";
import { exportWorkbookToXlsx, readSpreadsheetPackage } from "../spreadsheetConverter";
import { createEmptyWorkbookAssets } from "../../types/workbookAssets";
import type { XSpreadsheetData } from "../../types/spreadsheet";

const enc = new TextEncoder();
const dec = new TextDecoder("utf-8");

const TINY_PNG = new Uint8Array([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44, 0x52,
  0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1f, 0x15, 0xc4,
  0x89, 0x00, 0x00, 0x00, 0x0a, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9c, 0x63, 0x00, 0x01, 0x00, 0x00,
  0x05, 0x00, 0x01, 0x0d, 0x0a, 0x2d, 0xb4, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4e, 0x44, 0xae,
  0x42, 0x60, 0x82,
]);

function makeRichXlsxBytes(opts?: {
  sharedFormula?: boolean;
  tableHeader?: boolean;
  prefixedRoot?: boolean;
  existingRichValue?: boolean;
  strictOoXml?: boolean;
  macro?: boolean;
}): Uint8Array {
  const wb = XLSX.utils.book_new();
  const ws1: XLSX.WorkSheet = {
    A1: { t: "s", v: "Header" },
    B1: { t: "n", v: 10 },
    A2: { t: "n", v: 100 },
    B2: { t: "n", f: "A2*2", v: 200 },
    "!ref": "A1:B2",
  };
  const ws2: XLSX.WorkSheet = {
    A1: { t: "s", v: "Untouched" },
    "!ref": "A1:A1",
  };
  XLSX.utils.book_append_sheet(wb, ws1, "Data");
  XLSX.utils.book_append_sheet(wb, ws2, "Notes");
  const raw = new Uint8Array(XLSX.write(wb, { bookType: "xlsx", type: "array" }) as ArrayBuffer);
  const cfb = XLSX.CFB.read(raw, { type: "array" });

  // Customize existing valid theme1.xml, add chart, freeze pane, conditional formatting, calcChain
  const themeEntry = XLSX.CFB.find(cfb, "/xl/theme/theme1.xml");
  const themeXml = dec
    .decode(themeEntry!.content as Uint8Array)
    .replace(/name="[^"]*"/, 'name="CustomTheme"');
  XLSX.CFB.utils.cfb_add(cfb, "/xl/theme/theme1.xml", enc.encode(themeXml));
  XLSX.CFB.utils.cfb_add(
    cfb,
    "/xl/charts/chart1.xml",
    enc.encode(`<c:chartSpace><c:lang val="en-US"/></c:chartSpace>`),
  );
  XLSX.CFB.utils.cfb_add(
    cfb,
    "/xl/calcChain.xml",
    enc.encode(
      `<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="B2" i="1"/></calcChain>`,
    ),
  );

  // Add calcChain relationship & override
  const wbRelsEntry = XLSX.CFB.find(cfb, "/xl/_rels/workbook.xml.rels");
  const wbRels = dec
    .decode(wbRelsEntry!.content as Uint8Array)
    .replace(
      "</Relationships>",
      `<Relationship Id="rIdCalc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>`,
    );
  XLSX.CFB.utils.cfb_add(cfb, "/xl/_rels/workbook.xml.rels", enc.encode(wbRels));

  const ctEntry = XLSX.CFB.find(cfb, "/[Content_Types].xml");
  let ctXml = dec
    .decode(ctEntry!.content as Uint8Array)
    .replace(
      "</Types>",
      `<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>`,
    );
  if (opts?.strictOoXml) {
    ctXml = ctXml.replace(
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
      "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml",
    );
  }
  XLSX.CFB.utils.cfb_add(cfb, "/[Content_Types].xml", enc.encode(ctXml));

  if (opts?.macro) {
    XLSX.CFB.utils.cfb_add(cfb, "/xl/vbaProject.bin", new Uint8Array([1, 2, 3, 4]));
  }
  if (opts?.prefixedRoot) {
    const wbEntry = XLSX.CFB.find(cfb, "/xl/workbook.xml");
    const wbXml = dec.decode(wbEntry!.content as Uint8Array);
    XLSX.CFB.utils.cfb_add(
      cfb,
      "/xl/workbook.xml",
      enc.encode(
        wbXml.replace("<workbook ", "<x:workbook ").replace("</workbook>", "</x:workbook>"),
      ),
    );
  }

  // Enhance sheet1.xml with freeze pane, conditionalFormatting, style index, optional shared formula / table
  const s1Entry = XLSX.CFB.find(cfb, "/xl/worksheets/sheet1.xml");
  let s1Xml = dec.decode(s1Entry!.content as Uint8Array);
  s1Xml = s1Xml.replace(
    "<sheetData>",
    `<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols><col min="1" max="3" width="12" style="1"/></cols><sheetData>`,
  );
  s1Xml = s1Xml.replace(
    "</sheetData>",
    `</sheetData><conditionalFormatting sqref="B2:B10"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>0</formula></cfRule></conditionalFormatting>`,
  );
  s1Xml = s1Xml.replace(`<c r="A1"`, `<c r="A1" s="1"`);

  if (opts?.sharedFormula) {
    s1Xml = s1Xml.replace(
      `<c r="B2"><f>A2*2</f><v>200</v></c>`,
      `<c r="B2"><f t="shared" ref="B2:B3" si="0">A2*2</f><v>200</v></c>`,
    );
    s1Xml = s1Xml.replace(
      `</sheetData>`,
      `<row r="3"><c r="A3"><v>50</v></c><c r="B3"><f t="shared" si="0"/><v>100</v></c></row></sheetData>`,
    );
  }
  if (opts?.tableHeader) {
    s1Xml = s1Xml.replace(
      "</worksheet>",
      `<tableParts count="1"><tablePart r:id="rIdTbl1"/></tableParts></worksheet>`,
    );
    XLSX.CFB.utils.cfb_add(
      cfb,
      "/xl/worksheets/_rels/sheet1.xml.rels",
      enc.encode(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdTbl1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>`,
      ),
    );
    XLSX.CFB.utils.cfb_add(
      cfb,
      "/xl/tables/table1.xml",
      enc.encode(
        `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Tbl1" displayName="Tbl1" ref="A1:B2"><tableColumns count="2"><tableColumn id="1" name="Header"/><tableColumn id="2" name="10"/></tableColumns></table>`,
      ),
    );
  }
  if (opts?.existingRichValue) {
    XLSX.CFB.utils.cfb_add(
      cfb,
      "/xl/metadata.xml",
      enc.encode(
        `<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><metadataTypes count="1"><metadataType name="XLRICHVALUE"/></metadataTypes><valueMetadata count="1"><bk><rc t="1" v="0"/></bk></valueMetadata></metadata>`,
      ),
    );
  }

  XLSX.CFB.utils.cfb_add(cfb, "/xl/worksheets/sheet1.xml", enc.encode(s1Xml));

  const out = XLSX.CFB.write(cfb, { fileType: "zip", type: "array", compression: true });
  return new Uint8Array(out as ArrayLike<number>);
}

function getCfbText(bytes: Uint8Array, path: string): string | null {
  const cfb = XLSX.CFB.read(bytes, { type: "array" });
  const entry = XLSX.CFB.find(cfb, path);
  if (!entry || !entry.content) return null;
  return dec.decode(entry.content as Uint8Array);
}

describe("xlsxSurgicalPatcher", () => {
  it("returns byte-for-byte identical bytes on zero-edit save", async () => {
    const rich = makeRichXlsxBytes();
    const pkg = await readSpreadsheetPackage(new File([rich as BlobPart], "rich.xlsx"));
    expect(pkg.xlsxSource).toBeDefined();

    const exported = exportWorkbookToXlsx(pkg.sheets, pkg.assets, {
      xlsxSource: pkg.xlsxSource,
    });
    expect(exported.mode).toBe("passthrough-unchanged");
    const outBytes = new Uint8Array(await exported.blob.arrayBuffer());
    expect(outBytes).toEqual(rich);
    expect(getCfbText(outBytes, "/xl/calcChain.xml")).toBeTruthy();
  });

  it("surgically patches cells, leading-zero IDs, formulas, styles, widths, heights, merges & calcChain", async () => {
    const rich = makeRichXlsxBytes();
    const pkg = await readSpreadsheetPackage(new File([rich as BlobPart], "rich.xlsx"));

    const nextSheets: XSpreadsheetData = structuredClone(pkg.sheets);
    // Value edit + leading-zero ID + formula edit + new distant col Z1/AA1 + style edit
    nextSheets[0].rows[0].cells[0] = { text: "NewHeader" };
    nextSheets[0].rows[1].cells[0] = { text: "012345" };
    nextSheets[0].rows[1].cells[1] = { text: "=A2*3" };
    nextSheets[0].rows[0].cells[25] = { text: "ColZ" };
    nextSheets[0].rows[0].cells[26] = { text: "ColAA" };
    nextSheets[0].styles = [{ font: { name: "Battambang", bold: true } }];
    nextSheets[0].rows[0].cells[0].style = 0;
    nextSheets[0].cols = { ...(nextSheets[0].cols ?? {}), 1: { width: 170 } };
    nextSheets[0].rows[1].height = 40;
    nextSheets[0].merges = ["A4:B4"];

    const res = patchXlsxPackageSurgically(pkg.xlsxSource!, nextSheets, pkg.assets);
    expect(res.patched).toBe(true);
    if (!res.patched) return;
    expect(res.unchanged).toBe(false);

    // Untouched parts stay byte-for-byte intact
    expect(getCfbText(res.bytes, "/xl/theme/theme1.xml")).toContain('name="CustomTheme"');
    expect(getCfbText(res.bytes, "/xl/charts/chart1.xml")).toBe(
      `<c:chartSpace><c:lang val="en-US"/></c:chartSpace>`,
    );
    expect(getCfbText(res.bytes, "/xl/worksheets/sheet2.xml")).toBe(
      getCfbText(rich, "/xl/worksheets/sheet2.xml"),
    );

    // calcPr fullCalcOnLoad="1" & calcChain removed
    expect(getCfbText(res.bytes, "/xl/workbook.xml")).toContain('fullCalcOnLoad="1"');
    expect(getCfbText(res.bytes, "/xl/calcChain.xml")).toBeNull();
    expect(getCfbText(res.bytes, "/[Content_Types].xml")).not.toContain("/xl/calcChain.xml");

    // Sheet1 preserves freeze pane & conditionalFormatting, writes leading zero as inlineStr,
    // splits <cols>, converts row height to pt (40 * 0.75 = 30), orders Z1 before AA1, adds mergeCells
    const s1 = getCfbText(res.bytes, "/xl/worksheets/sheet1.xml")!;
    expect(s1).toContain('state="frozen"');
    expect(s1).toContain("<conditionalFormatting");
    expect(s1).toContain('t="inlineStr"');
    expect(s1).toContain("012345");
    expect(s1).toContain("<f>A2*3</f>");
    expect(s1).toContain('ht="30"');
    expect(s1.indexOf('r="Z1"')).toBeLessThan(s1.indexOf('r="AA1"'));
    expect(s1).toContain('<mergeCells count="1"><mergeCell ref="A4:B4"/></mergeCells>');
    expect(getCfbText(res.bytes, "/xl/styles.xml")).toContain("Battambang");
  });

  it("unshares shared formulas when master is edited", async () => {
    const rich = makeRichXlsxBytes({ sharedFormula: true });
    const pkg = await readSpreadsheetPackage(new File([rich as BlobPart], "shared.xlsx"));
    const nextSheets = structuredClone(pkg.sheets);
    nextSheets[0].rows[1].cells[1] = { text: "=A2*10" };

    const res = patchXlsxPackageSurgically(pkg.xlsxSource!, nextSheets, pkg.assets);
    expect(res.patched).toBe(true);
    if (!res.patched) return;
    const s1 = getCfbText(res.bytes, "/xl/worksheets/sheet1.xml")!;
    expect(s1).toContain("<f>A2*10</f>");
    expect(s1).toContain("<f>A3*2</f>");
  });

  it("falls back cleanly on structural edits, table header value edits, existing richData, macro & strict OOXML", async () => {
    // Non-transitional / macro / prefixed root return null from buildXlsxSourcePackage
    expect(
      buildXlsxSourcePackage(
        makeRichXlsxBytes({ macro: true }).buffer as ArrayBuffer,
        [
          { name: "Data", rows: {} },
          { name: "Notes", rows: {} },
        ],
        createEmptyWorkbookAssets(),
      ),
    ).toBeNull();
    expect(
      buildXlsxSourcePackage(
        makeRichXlsxBytes({ strictOoXml: true }).buffer as ArrayBuffer,
        [
          { name: "Data", rows: {} },
          { name: "Notes", rows: {} },
        ],
        createEmptyWorkbookAssets(),
      ),
    ).toBeNull();
    expect(
      buildXlsxSourcePackage(
        makeRichXlsxBytes({ prefixedRoot: true }).buffer as ArrayBuffer,
        [
          { name: "Data", rows: {} },
          { name: "Notes", rows: {} },
        ],
        createEmptyWorkbookAssets(),
      ),
    ).toBeNull();

    // Sheet structure mutation
    const rich = makeRichXlsxBytes();
    const pkg = await readSpreadsheetPackage(new File([rich as BlobPart], "rich.xlsx"));
    const mutRes = patchXlsxPackageSurgically(pkg.xlsxSource!, pkg.sheets, pkg.assets, {
      sheetStructureMutated: true,
    });
    expect(mutRes).toEqual({ patched: false, reason: "sheets-changed" });

    // Table header value edit conflicts, style-only edit stays pass-through
    const tblBytes = makeRichXlsxBytes({ tableHeader: true });
    const tblPkg = await readSpreadsheetPackage(new File([tblBytes as BlobPart], "tbl.xlsx"));
    const tblValSheets = structuredClone(tblPkg.sheets);
    tblValSheets[0].rows[0].cells[0] = { text: "RenamedCol" };
    expect(patchXlsxPackageSurgically(tblPkg.xlsxSource!, tblValSheets, tblPkg.assets)).toEqual({
      patched: false,
      reason: "table-header-conflict",
    });

    const tblStyleSheets = structuredClone(tblPkg.sheets);
    tblStyleSheets[0].styles = [{ font: { bold: true } }];
    tblStyleSheets[0].rows[0].cells[0].style = 0;
    expect(
      patchXlsxPackageSurgically(tblPkg.xlsxSource!, tblStyleSheets, tblPkg.assets).patched,
    ).toBe(true);

    // Pre-existing XLRICHVALUE + in-cell image mutation triggers fallback
    const rvBytes = makeRichXlsxBytes({ existingRichValue: true });
    const rvPkg = await readSpreadsheetPackage(new File([rvBytes as BlobPart], "rv.xlsx"));
    const rvSheets = structuredClone(rvPkg.sheets);
    rvSheets[0].rows[0].cells[0].image = { assetId: "img1", fit: "contain" };
    const rvAssets = {
      media: {
        img1: {
          id: "img1",
          mimeType: "image/png" as const,
          ext: "png" as const,
          bytes: TINY_PNG,
          width: 1,
          height: 1,
        },
      },
      overlaysBySheet: {},
    };
    expect(patchXlsxPackageSurgically(rvPkg.xlsxSource!, rvSheets, rvAssets)).toEqual({
      patched: false,
      reason: "existing-rich-data-conflict",
    });
  });

  it("returns rebuild mode when exporting brand-new workbook with no source package", () => {
    const res = exportWorkbookToXlsx(
      [{ name: "Sheet1", rows: { 0: { cells: { 0: { text: "Hi" } } } } }],
      createEmptyWorkbookAssets(),
    );
    expect(res.mode).toBe("rebuild");
    expect(res.fallbackReason).toBe("no-source-package");
  });

  it("surgically patches one textbox alignment without clobbering sibling textbox or non-textbox shape", async () => {
    const rawBytes = makeRichXlsxBytes();
    const cfb = XLSX.CFB.read(rawBytes, { type: "array" });
    const drawingXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <xdr:oneCellAnchor>
    <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:ext cx="952500" cy="476250"/>
    <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Box1"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr/>
      <xdr:txBody><a:bodyPr anchor="t"/><a:lstStyle/><a:p><a:pPr algn="l"/><a:r><a:t>Box 1</a:t></a:r></a:p></xdr:txBody>
    </xdr:sp><xdr:clientData/>
  </xdr:oneCellAnchor>
  <xdr:oneCellAnchor>
    <xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:ext cx="952500" cy="476250"/>
    <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="3" name="Box2"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr/>
      <xdr:txBody><a:bodyPr anchor="b"/><a:lstStyle/><a:p><a:pPr algn="r"/><a:r><a:t>Box 2</a:t></a:r></a:p></xdr:txBody>
    </xdr:sp><xdr:clientData/>
  </xdr:oneCellAnchor>
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:cxnSp><xdr:nvCxnSpPr><xdr:cNvPr id="4" name="Arrow1"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr><a:prstGeom prst="line"><a:avLst/></a:prstGeom></xdr:spPr></xdr:cxnSp>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
</xdr:wsDr>`;
    XLSX.CFB.utils.cfb_add(cfb, "/xl/drawings/drawing1.xml", enc.encode(drawingXml));
    const s1Rels = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDr1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>`;
    XLSX.CFB.utils.cfb_add(cfb, "/xl/worksheets/_rels/sheet1.xml.rels", enc.encode(s1Rels));
    const s1Entry = XLSX.CFB.find(cfb, "/xl/worksheets/sheet1.xml");
    const s1Xml = dec
      .decode(s1Entry!.content as Uint8Array)
      .replace("</worksheet>", `<drawing r:id="rIdDr1"/></worksheet>`);
    XLSX.CFB.utils.cfb_add(cfb, "/xl/worksheets/sheet1.xml", enc.encode(s1Xml));
    const ctEntry = XLSX.CFB.find(cfb, "/[Content_Types].xml");
    const ctXml = dec
      .decode(ctEntry!.content as Uint8Array)
      .replace(
        "</Types>",
        `<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>`,
      );
    XLSX.CFB.utils.cfb_add(cfb, "/[Content_Types].xml", enc.encode(ctXml));
    const pkgBytes = new Uint8Array(
      XLSX.CFB.write(cfb, {
        fileType: "zip",
        type: "array",
        compression: true,
      }) as ArrayLike<number>,
    );

    const pkg = await readSpreadsheetPackage(new File([pkgBytes as BlobPart], "tbs.xlsx"));
    // Zero-edit save stays passthrough-unchanged
    const unchanged = exportWorkbookToXlsx(pkg.sheets, pkg.assets, {
      xlsxSource: pkg.xlsxSource,
    });
    expect(unchanged.mode).toBe("passthrough-unchanged");

    // Edit Box 1 alignment only
    const nextAssets = structuredClone(pkg.assets);
    const box1 = nextAssets.overlaysBySheet.Data.find(
      (o) => o.kind === "textbox" && o.text === "Box 1",
    );
    expect(box1?.kind).toBe("textbox");
    if (box1?.kind === "textbox") {
      box1.style.textAlign = "center";
      box1.style.verticalAlign = "middle";
    }
    const patched = exportWorkbookToXlsx(pkg.sheets, nextAssets, {
      xlsxSource: pkg.xlsxSource,
    });
    expect(patched.mode).toBe("passthrough");

    const outBytes = new Uint8Array(await patched.blob.arrayBuffer());
    const outCfb = XLSX.CFB.read(outBytes, { type: "array" });
    const outDrawing = dec.decode(
      XLSX.CFB.find(outCfb, "/xl/drawings/drawing1.xml")!.content as Uint8Array,
    );
    expect(outDrawing).toContain("xdr:cxnSp");
    expect(outDrawing).toContain('algn="ctr"');
    expect(outDrawing).toContain('anchor="ctr"');
    expect(outDrawing).toContain('algn="r"');
    expect(outDrawing).toContain('anchor="b"');

    const reimported = await readSpreadsheetPackage(new File([outBytes as BlobPart], "out.xlsx"));
    const reBoxes = reimported.assets.overlaysBySheet.Data.filter((o) => o.kind === "textbox");
    const r1 = reBoxes.find((o) => o.text === "Box 1");
    const r2 = reBoxes.find((o) => o.text === "Box 2");
    expect(r1?.style.textAlign).toBe("center");
    expect(r1?.style.verticalAlign).toBe("middle");
    expect(r2?.style.textAlign).toBe("right");
    expect(r2?.style.verticalAlign).toBe("bottom");
  });
});
