import { describe, it, expect } from "vite-plus/test";
import * as XLSX from "xlsx";
import {
  extractAssetsFromXlsxBuffer,
  fileToValidatedMediaAsset,
  hasCustomCellFonts,
  injectAssetsIntoXlsxBuffer,
} from "../ooxmlAssets";
import {
  isFormulaSupportedByGrid,
  normalizeSpreadsheetData,
  readSpreadsheetPackage,
  workbookToXSpreadsheet,
  workbookToXlsxBlobWithAssets,
  xSpreadsheetToWorkbook,
} from "../spreadsheetConverter";
import { FONT_CATALOG, resolveFontAlias, sanitizeFontFamily } from "../fontRegistry";
import {
  DEFAULT_TEXTBOX_STYLE,
  createEmptyWorkbookAssets,
  type MediaAsset,
  type WorkbookAssets,
} from "../../types/workbookAssets";
import type { XSpreadsheetData } from "../../types/spreadsheet";

// Minimal valid 1x1 PNG binary
const TINY_PNG = new Uint8Array([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44, 0x52,
  0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1f, 0x15, 0xc4,
  0x89, 0x00, 0x00, 0x00, 0x0a, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9c, 0x63, 0x00, 0x01, 0x00, 0x00,
  0x05, 0x00, 0x01, 0x0d, 0x0a, 0x2d, 0xb4, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4e, 0x44, 0xae,
  0x42, 0x60, 0x82,
]);

describe("ooxmlAssets", () => {
  it("validates PNG files and rejects SVG / corrupt magic bytes", async () => {
    const good = await fileToValidatedMediaAsset(
      new File([TINY_PNG], "pixel.png", { type: "image/png" }),
    );
    expect(good.asset).not.toBeNull();
    expect(good.asset?.mimeType).toBe("image/png");
    expect(good.asset?.width).toBe(1);
    expect(good.asset?.height).toBe(1);

    const svgBytes = new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg"></svg>');
    const svgRes = await fileToValidatedMediaAsset(
      new File([svgBytes], "evil.svg", { type: "image/svg+xml" }),
    );
    expect(svgRes.asset).toBeNull();
    expect(svgRes.error).toMatch(/SVG|Unsupported/i);

    const fakeBytes = new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]);
    const fakeRes = await fileToValidatedMediaAsset(
      new File([fakeBytes], "fake.png", { type: "image/png" }),
    );
    expect(fakeRes.asset).toBeNull();
  });

  it("round-trips floating images, textboxes, and Excel 365 in-cell images through XLSX.CFB", async () => {
    const mediaAsset: MediaAsset = {
      id: "img_test_1",
      mimeType: "image/png",
      ext: "png",
      bytes: TINY_PNG,
      width: 120,
      height: 80,
      altText: "Sample logo",
      filename: "logo.png",
    };

    const sheets: XSpreadsheetData = [
      {
        name: "Report",
        rows: {
          0: {
            cells: {
              0: { text: "Header" },
              1: { image: { assetId: mediaAsset.id, fit: "contain", altText: "In-cell logo" } },
            },
          },
        },
        cols: { len: 10 },
      },
    ];

    const assets: WorkbookAssets = {
      media: { [mediaAsset.id]: mediaAsset },
      overlaysBySheet: {
        Report: [
          {
            id: "ov_img_1",
            kind: "image",
            sheetName: "Report",
            assetId: mediaAsset.id,
            from: { col: 2, row: 1, colOffPx: 10, rowOffPx: 12 },
            widthPx: 160,
            heightPx: 100,
            altText: "Floating banner",
            zIndex: 1,
          },
          {
            id: "ov_tb_1",
            kind: "textbox",
            sheetName: "Report",
            from: { col: 1, row: 3, colOffPx: 4, rowOffPx: 6 },
            widthPx: 200,
            heightPx: 75,
            text: "Line 1\nLine 2",
            style: { ...DEFAULT_TEXTBOX_STYLE },
            zIndex: 2,
          },
        ],
      },
    };

    const blob = workbookToXlsxBlobWithAssets(sheets, assets);
    const outBuf = await blob.arrayBuffer();
    const outBytes = new Uint8Array(outBuf);

    // Assert key OOXML archive entries exist
    const cfb = XLSX.CFB.read(outBytes, { type: "array" });
    expect(XLSX.CFB.find(cfb, "/xl/media/image1.png")).toBeTruthy();
    expect(XLSX.CFB.find(cfb, "/xl/drawings/drawing1.xml")).toBeTruthy();
    expect(XLSX.CFB.find(cfb, "/xl/metadata.xml")).toBeTruthy();
    expect(XLSX.CFB.find(cfb, "/xl/richData/rdrichvalue.xml")).toBeTruthy();
    expect(XLSX.CFB.find(cfb, "/xl/richData/richValueRel.xml")).toBeTruthy();

    // Re-import via readSpreadsheetPackage
    const reimported = await readSpreadsheetPackage(new File([outBytes], "roundtrip.xlsx"));
    expect(reimported.warnings).toEqual([]);
    expect(reimported.sheets[0].rows[0].cells[0].text).toBe("Header");
    expect(reimported.sheets[0].rows[0].cells[1].image?.assetId).toBeTruthy();

    const overlays = reimported.assets.overlaysBySheet.Report ?? [];
    expect(overlays.length).toBe(2);
    expect(overlays.some((o) => o.kind === "image" && o.altText === "Floating banner")).toBe(true);
    expect(overlays.some((o) => o.kind === "textbox" && o.text === "Line 1\nLine 2")).toBe(true);
  });

  it("imports WPS xl/cellimages.xml + DISPIMG formulas cleanly", async () => {
    const sheets: XSpreadsheetData = [
      { name: "Sheet1", rows: { 0: { cells: { 0: { text: "ok" } } } } },
    ];
    const wb = xSpreadsheetToWorkbook(sheets);
    wb.Sheets.Sheet1.B1 = { t: "s", f: 'DISPIMG("ID_ABC123",1)', v: "" };
    wb.Sheets.Sheet1["!ref"] = "A1:B1";
    const baseBytes = new Uint8Array(
      XLSX.write(wb, { bookType: "xlsx", type: "array" }) as ArrayBuffer,
    );
    const cfb = XLSX.CFB.read(baseBytes, { type: "array" });

    const enc = new TextEncoder();
    XLSX.CFB.utils.cfb_add(cfb, "/xl/media/wps1.png", TINY_PNG);
    XLSX.CFB.utils.cfb_add(
      cfb,
      "/xl/cellimages.xml",
      enc.encode(
        `<etc:cellImages xmlns:etc="http://www.wps.cn/officeDocument/2017/etCustomData" xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><etc:cellImage><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="1" name="ID_ABC123"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill><xdr:spPr/></xdr:pic></etc:cellImage></etc:cellImages>`,
      ),
    );
    XLSX.CFB.utils.cfb_add(
      cfb,
      "/xl/_rels/cellimages.xml.rels",
      enc.encode(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/wps1.png"/></Relationships>`,
      ),
    );
    const zipBytes = new Uint8Array(
      XLSX.CFB.write(cfb, { fileType: "zip", type: "array", compression: true }) as number[],
    );

    const result = await extractAssetsFromXlsxBuffer(zipBytes.buffer, wb, sheets);
    expect(result.sheets[0].rows[0].cells[1].image?.assetId).toBeTruthy();
    expect(result.sheets[0].rows[0].cells[1].formula).toBeUndefined();
    expect(result.sheets[0].rows[0].cells[1].text).toBe("");
  });

  it("passes non-ZIP CSV files through cleanly with empty assets", async () => {
    const csv = new File(["Name,Score\nAlice,95"], "scores.csv", { type: "text/csv" });
    const pkg = await readSpreadsheetPackage(csv);
    expect(pkg.sheets[0].rows[0].cells[0].text).toBe("Name");
    expect(Object.keys(pkg.assets.media)).toHaveLength(0);
    expect(pkg.warnings).toEqual([]);
  });

  it("leaves XLSX bytes unchanged when there are no assets or overlays", () => {
    const wb = xSpreadsheetToWorkbook([
      { name: "Sheet1", rows: { 0: { cells: { 0: { text: "Hi" } } } } },
    ]);
    const raw = new Uint8Array(XLSX.write(wb, { bookType: "xlsx", type: "array" }) as ArrayBuffer);
    const out = injectAssetsIntoXlsxBuffer(
      raw,
      [{ name: "Sheet1", rows: {} }],
      createEmptyWorkbookAssets(),
    );
    expect(out).toBe(raw);
  });

  it("injects 20+ in-cell images across multiple rows with valid vm attrs and intact cols", () => {
    const asset: MediaAsset = {
      id: "img_batch_1",
      mimeType: "image/png",
      ext: "png",
      bytes: TINY_PNG,
      width: 1,
      height: 1,
      altText: "Batch pixel",
      filename: "batch.png",
    };

    const rows: Record<
      number,
      { cells: Record<number, { text?: string; image?: { assetId: string; fit: "contain" } }> }
    > = {};
    const expectedRefs: string[] = [];

    // 24 in-cell images across 12 rows:
    // - col 0: text + image (<c ...>...</c>)
    // - col 1: image-only (<c .../>)
    for (let r = 0; r < 12; r++) {
      rows[r] = {
        cells: {
          0: {
            text: `Row ${r + 1}`,
            image: { assetId: asset.id, fit: "contain" },
          },
          1: {
            image: { assetId: asset.id, fit: "contain" },
          },
        },
      };
      expectedRefs.push(XLSX.utils.encode_cell({ r, c: 0 }));
      expectedRefs.push(XLSX.utils.encode_cell({ r, c: 1 }));
    }

    const sheets: XSpreadsheetData = [
      {
        name: "Gallery",
        rows,
        cols: {
          0: { width: 140 },
          1: { width: 180 },
          len: 10,
        },
      },
    ];

    const assets: WorkbookAssets = {
      media: { [asset.id]: asset },
      overlaysBySheet: {},
    };

    const wb = xSpreadsheetToWorkbook(sheets);
    const raw = new Uint8Array(XLSX.write(wb, { bookType: "xlsx", type: "array" }) as ArrayBuffer);
    const rawCfb = XLSX.CFB.read(raw, { type: "array" });
    const rawSheetEntry = XLSX.CFB.find(rawCfb, "/xl/worksheets/sheet1.xml");
    expect(rawSheetEntry).toBeTruthy();
    const rawSheetXmlBase = new TextDecoder("utf-8").decode(rawSheetEntry!.content as Uint8Array);
    const rawColsMatch = rawSheetXmlBase.match(/<cols>[\s\S]*?<\/cols>/);
    expect(rawColsMatch).not.toBeNull();

    // Inject self-closing <c r="B{row}"/> cells into the input XML
    // so the test exercises vm="N" patching on both <c .../> and <c ...>...</c>.
    const rawSheetXml = rawSheetXmlBase.replace(
      /<row r="([0-9]+)">([\s\S]*?)<\/row>/g,
      '<row r="$1">$2<c r="B$1"/></row>',
    );
    expect(rawSheetXml).toMatch(/<c r="B1"\/>/);
    XLSX.CFB.utils.cfb_add(
      rawCfb,
      "/xl/worksheets/sheet1.xml",
      new TextEncoder().encode(rawSheetXml),
    );
    const preparedRaw = new Uint8Array(
      XLSX.CFB.write(rawCfb, { fileType: "zip", type: "array", compression: true }) as number[],
    );

    const start = performance.now();
    const out = injectAssetsIntoXlsxBuffer(preparedRaw, sheets, assets);
    const elapsedMs = performance.now() - start;
    expect(elapsedMs).toBeLessThan(2000);

    const outCfb = XLSX.CFB.read(out, { type: "array" });
    const outSheetEntry = XLSX.CFB.find(outCfb, "/xl/worksheets/sheet1.xml");
    expect(outSheetEntry).toBeTruthy();
    const outSheetXml = new TextDecoder("utf-8").decode(outSheetEntry!.content as Uint8Array);

    // Ensure <cols> / <col> elements are completely intact and uncorrupted
    const outColsMatch = outSheetXml.match(/<cols>[\s\S]*?<\/cols>/);
    expect(outColsMatch).not.toBeNull();
    expect(outColsMatch![0]).toBe(rawColsMatch![0]);
    expect(outColsMatch![0]).not.toMatch(/vm=/);

    // Verify valid vm="N" attributes on both self-closing <c .../> and non-self-closing <c ...>...</c>
    const cellOpenTagRe = /<c\b([^>]*?)(\/?)>/g;
    const vmByRef = new Map<string, number>();
    let selfClosingWithVm = 0;
    let nonSelfClosingWithVm = 0;

    let match: RegExpExecArray | null;
    while ((match = cellOpenTagRe.exec(outSheetXml)) !== null) {
      const attrs = match[1];
      const isSelfClosing = match[2] === "/";
      const refMatch = attrs.match(/\br="([A-Z]+[0-9]+)"/);
      const vmMatch = attrs.match(/\bvm="([0-9]+)"/);
      if (refMatch && vmMatch) {
        vmByRef.set(refMatch[1], Number(vmMatch[1]));
        if (isSelfClosing) {
          selfClosingWithVm++;
        } else {
          nonSelfClosingWithVm++;
        }
      }
    }

    expect(vmByRef.size).toBe(24);
    expect(nonSelfClosingWithVm).toBe(12);
    expect(selfClosingWithVm).toBe(12);

    const vmValues = Array.from(vmByRef.values()).sort((a, b) => a - b);
    expect(vmValues).toEqual(Array.from({ length: 24 }, (_, i) => i + 1));
    for (const ref of expectedRefs) {
      expect(vmByRef.has(ref)).toBe(true);
    }
  });

  it("extracts PNG and JPEG dimensions from binary headers", async () => {
    // 640x480 PNG built by updating IHDR width/height fields
    const png640x480 = new Uint8Array(TINY_PNG);
    const pngView = new DataView(png640x480.buffer);
    pngView.setUint32(16, 640, false);
    pngView.setUint32(20, 480, false);

    const pngRes = await fileToValidatedMediaAsset(
      new File([png640x480], "banner.png", { type: "image/png" }),
    );
    expect(pngRes.error).toBeUndefined();
    expect(pngRes.asset?.mimeType).toBe("image/png");
    expect(pngRes.asset?.width).toBe(640);
    expect(pngRes.asset?.height).toBe(480);

    // Minimal valid JPEG with APP0 segment + SOF0 marker declaring 320x200
    const jpeg320x200 = new Uint8Array([
      0xff,
      0xd8, // SOI
      0xff,
      0xe0,
      0x00,
      0x04,
      0x00,
      0x00, // APP0 (length 4)
      0xff,
      0xc0,
      0x00,
      0x0b, // SOF0 (length 11)
      0x08, // 8-bit sample precision
      0x00,
      0xc8, // height = 200
      0x01,
      0x40, // width = 320
      0x01,
      0x01,
      0x11,
      0x00, // 1 component
      0xff,
      0xd9, // EOI
    ]);

    const jpegRes = await fileToValidatedMediaAsset(
      new File([jpeg320x200], "photo.jpg", { type: "image/jpeg" }),
    );
    expect(jpegRes.error).toBeUndefined();
    expect(jpegRes.asset?.mimeType).toBe("image/jpeg");
    expect(jpegRes.asset?.width).toBe(320);
    expect(jpegRes.asset?.height).toBe(200);
  });

  it("converts sparse workbooks with distant cells quickly and accurately", () => {
    const ws: XLSX.WorkSheet = {
      A1: { t: "s", v: "TopLeft" },
      ZZ5000: { t: "n", v: 42 },
      "!ref": "A1:ZZ5000",
    };
    const wb: XLSX.WorkBook = {
      SheetNames: ["Sparse"],
      Sheets: { Sparse: ws },
    };

    const start = performance.now();
    const sheets = workbookToXSpreadsheet(wb);
    const elapsedMs = performance.now() - start;

    expect(elapsedMs).toBeLessThan(200);
    expect(sheets).toHaveLength(1);
    expect(sheets[0].rows[0].cells[0].text).toBe("TopLeft");

    const farCoord = XLSX.utils.decode_cell("ZZ5000");
    expect(sheets[0].rows[farCoord.r].cells[farCoord.c].text).toBe("42");
  });

  it("cleans subordinate merged cells without mutating sibling rows", () => {
    const siblingRow = {
      cells: {
        0: { text: "Sibling A" },
        1: { text: "Sibling B" },
      },
    };
    const mergedRow0 = {
      cells: {
        0: { text: "Merged Anchor", merge: [1, 1] as [number, number] },
        1: { text: "Subordinate 0,1" },
      },
    };
    const mergedRow1 = {
      cells: {
        0: { text: "Subordinate 1,0" },
        1: { text: "Subordinate 1,1" },
        2: { text: "Keep 1,2" },
      },
    };

    const input: XSpreadsheetData = [
      {
        name: "Sheet1",
        merges: ["A1:B2"],
        rows: {
          0: mergedRow0,
          1: mergedRow1,
          2: siblingRow,
        },
      },
    ];

    const normalized = normalizeSpreadsheetData(input);
    const outSheet = normalized[0];

    // Anchor cell preserved with merge tuple; subordinate cells removed
    expect(outSheet.merges).toEqual(["A1:B2"]);
    expect(outSheet.rows[0].cells[0].text).toBe("Merged Anchor");
    expect(outSheet.rows[0].cells[0].merge).toEqual([1, 1]);
    expect(outSheet.rows[0].cells[1]).toBeUndefined();
    expect(outSheet.rows[1].cells[0]).toBeUndefined();
    expect(outSheet.rows[1].cells[1]).toBeUndefined();
    expect(outSheet.rows[1].cells[2].text).toBe("Keep 1,2");

    // Sibling row is untouched and retains exact reference identity
    expect(outSheet.rows[2]).toBe(siblingRow);
    expect(outSheet.rows[2].cells).toBe(siblingRow.cells);

    // Original merged rows were not mutated in place
    expect(mergedRow0.cells[1]?.text).toBe("Subordinate 0,1");
    expect(mergedRow1.cells[0]?.text).toBe("Subordinate 1,0");
    expect(mergedRow1.cells[1]?.text).toBe("Subordinate 1,1");
  });

  it("includes all 27 Khmer + 16 English fonts, resolves Khmer OS aliases, and sanitizes CSS injection", () => {
    const khmerFonts = FONT_CATALOG.filter((f) => f.group === "khmer");
    const englishFonts = FONT_CATALOG.filter((f) => f.group === "english");
    expect(khmerFonts.length).toBe(27);
    expect(englishFonts.length).toBe(16);

    expect(resolveFontAlias("Khmer OS Siemreap")).toBe("Siemreap");
    expect(resolveFontAlias("Khmer OS Battambang")).toBe("Battambang");
    expect(resolveFontAlias("Khmer OS Muol Light")).toBe("Moul");
    expect(resolveFontAlias("Khmer OS Metal Chrieng")).toBe("Metal");
    expect(resolveFontAlias("Source Sans Pro")).toBe("Source Sans 3");

    expect(sanitizeFontFamily(`Arial"; background:url(x)`)).not.toMatch(/["';{}<>\\]/);
    expect(isFormulaSupportedByGrid("=RANK.EQ(A1,A1:A5)")).toBe(true);
    expect(isFormulaSupportedByGrid("=RANK.AVG(A1,A1:A5,1)")).toBe(true);
  });

  it("round-trips cell fonts on a 0-image workbook and maps <a:cs> Khmer textbox fonts", async () => {
    const sheets: XSpreadsheetData = [
      {
        name: "Fonts",
        styles: [{ font: { name: "Battambang", size: 14, bold: true, italic: false } }],
        rows: {
          0: { cells: { 0: { text: "សួស្តី", style: 0 } } },
        },
      },
    ];
    expect(hasCustomCellFonts(sheets)).toBe(true);

    const wb = xSpreadsheetToWorkbook(sheets);
    const raw = new Uint8Array(XLSX.write(wb, { bookType: "xlsx", type: "array" }) as ArrayBuffer);
    const injected = injectAssetsIntoXlsxBuffer(raw, sheets, createEmptyWorkbookAssets());
    expect(injected).not.toBe(raw);

    const reimported = await readSpreadsheetPackage(new File([injected as BlobPart], "fonts.xlsx"));
    const cellStyleIdx = reimported.sheets[0].rows[0].cells[0].style;
    expect(cellStyleIdx).toBeDefined();
    expect(reimported.sheets[0].styles?.[cellStyleIdx!]?.font?.name).toBe("Battambang");
    expect(reimported.sheets[0].styles?.[cellStyleIdx!]?.font?.bold).toBe(true);

    // Test <a:cs> Khmer textbox & single-branch <mc:AlternateContent> + +mn-lt ignore
    const baseCfb = XLSX.CFB.read(raw, { type: "array" });
    const enc = new TextEncoder();
    const drawingXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
  <mc:AlternateContent>
    <mc:Choice Requires="a14">
      <xdr:absoluteAnchor>
        <xdr:pos x="95250" y="95250"/>
        <xdr:ext cx="952500" cy="476250"/>
        <xdr:sp>
          <xdr:nvSpPr><xdr:cNvPr id="5" name="Box"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr>
          <xdr:spPr/>
          <xdr:txBody>
            <a:bodyPr/>
            <a:lstStyle/>
            <a:p><a:r><a:rPr><a:latin typeface="+mn-lt"/><a:cs typeface="Khmer OS Siemreap"/></a:rPr><a:t>កម្ពុជា</a:t></a:r></a:p>
          </xdr:txBody>
        </xdr:sp>
        <xdr:clientData/>
      </xdr:absoluteAnchor>
    </mc:Choice>
    <mc:Fallback>
      <xdr:oneCellAnchor>
        <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
        <xdr:ext cx="952500" cy="476250"/>
        <xdr:sp>
          <xdr:nvSpPr><xdr:cNvPr id="5" name="Box"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr>
          <xdr:txBody><a:p><a:r><a:t>DUPLICATE_FALLBACK</a:t></a:r></a:p></xdr:txBody>
        </xdr:sp>
        <xdr:clientData/>
      </xdr:oneCellAnchor>
    </mc:Fallback>
  </mc:AlternateContent>
</xdr:wsDr>`;
    XLSX.CFB.utils.cfb_add(baseCfb, "/xl/drawings/drawing1.xml", enc.encode(drawingXml));
    XLSX.CFB.utils.cfb_add(
      baseCfb,
      "/xl/worksheets/_rels/sheet1.xml.rels",
      enc.encode(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
      ),
    );
    const outZip = new Uint8Array(
      XLSX.CFB.write(baseCfb, { fileType: "zip", type: "array", compression: true }) as number[],
    );
    const parsed = await extractAssetsFromXlsxBuffer(outZip.buffer, wb, [
      { name: "Fonts", rows: {} },
    ]);
    const overlays = parsed.assets.overlaysBySheet.Fonts ?? [];
    expect(overlays).toHaveLength(1);
    expect(overlays[0].kind === "textbox" && overlays[0].text).toBe("កម្ពុជា");
    expect(overlays[0].kind === "textbox" && overlays[0].style.fontFamily).toBe("Siemreap");
  });

  it("does not mutate cols.len/rows.len across repeated normalizeSpreadsheetData calls on wide/tall sheets", () => {
    const input: XSpreadsheetData = [
      {
        name: "Wide",
        rows: { len: 1050, 1049: { cells: { 76: { text: "BY1050" } } } },
        cols: { len: 77, 76: { width: 120 } },
      },
    ];
    const once = normalizeSpreadsheetData(input);
    const twice = normalizeSpreadsheetData(once);
    expect(once[0].cols?.len).toBe(77);
    expect(once[0].rows.len).toBe(1050);
    expect(twice[0].cols?.len).toBe(77);
    expect(twice[0].rows.len).toBe(1050);
  });

  it("round-trips textbox horizontal and vertical alignment and handles OOXML fallbacks", async () => {
    const cases = [
      { id: "tb_1", h: "left" as const, v: "top" as const, algn: "l", anchor: "t" },
      { id: "tb_2", h: "center" as const, v: "middle" as const, algn: "ctr", anchor: "ctr" },
      { id: "tb_3", h: "right" as const, v: "bottom" as const, algn: "r", anchor: "b" },
      { id: "tb_4", h: "justify" as const, v: "middle" as const, algn: "just", anchor: "ctr" },
    ];
    const sheets: XSpreadsheetData = [{ name: "Align", rows: {}, cols: { len: 10 } }];
    const assets: WorkbookAssets = {
      media: {},
      overlaysBySheet: {
        Align: cases.map((c, idx) => ({
          id: c.id,
          kind: "textbox" as const,
          sheetName: "Align",
          from: { col: idx, row: 0, colOffPx: 0, rowOffPx: 0 },
          widthPx: 140,
          heightPx: 60,
          text: `${c.h}-${c.v}`,
          style: {
            ...DEFAULT_TEXTBOX_STYLE,
            textAlign: c.h,
            verticalAlign: c.v,
          },
          zIndex: idx + 1,
        })),
      },
    };

    const blob = workbookToXlsxBlobWithAssets(sheets, assets);
    const outBytes = new Uint8Array(await blob.arrayBuffer());
    const cfb = XLSX.CFB.read(outBytes, { type: "array" });
    const drawingXml = new TextDecoder().decode(
      XLSX.CFB.find(cfb, "/xl/drawings/drawing1.xml")!.content as Uint8Array,
    );
    for (const c of cases) {
      expect(drawingXml).toContain(`algn="${c.algn}"`);
      expect(drawingXml).toContain(`anchor="${c.anchor}"`);
    }

    const reimported = await readSpreadsheetPackage(new File([outBytes], "align.xlsx"));
    const overlays = reimported.assets.overlaysBySheet.Align ?? [];
    expect(overlays).toHaveLength(4);
    for (const c of cases) {
      const match = overlays.find((o) => o.kind === "textbox" && o.text === `${c.h}-${c.v}`);
      expect(match?.kind === "textbox" && match.style.textAlign).toBe(c.h);
      expect(match?.kind === "textbox" && match.style.verticalAlign).toBe(c.v);
    }

    // Import fallback cases: justLow -> justify, dist -> justify, lstStyle/lvl1pPr -> right, missing -> left/top
    const wb = xSpreadsheetToWorkbook(sheets);
    const raw = new Uint8Array(XLSX.write(wb, { bookType: "xlsx", type: "array" }) as ArrayBuffer);
    const baseCfb = XLSX.CFB.read(raw, { type: "array" });
    const customDrawing = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <xdr:oneCellAnchor>
    <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:ext cx="952500" cy="476250"/>
    <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="JustLow"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr/>
      <xdr:txBody><a:bodyPr anchor="b"/><a:lstStyle/><a:p><a:pPr algn="justLow"/><a:r><a:t>JL</a:t></a:r></a:p></xdr:txBody>
    </xdr:sp><xdr:clientData/>
  </xdr:oneCellAnchor>
  <xdr:oneCellAnchor>
    <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:ext cx="952500" cy="476250"/>
    <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="3" name="Dist"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr/>
      <xdr:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="dist"/><a:r><a:t>DIST</a:t></a:r></a:p></xdr:txBody>
    </xdr:sp><xdr:clientData/>
  </xdr:oneCellAnchor>
  <xdr:oneCellAnchor>
    <xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:ext cx="952500" cy="476250"/>
    <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="4" name="Lst"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr/>
      <xdr:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr algn="r"/></a:lstStyle><a:p><a:r><a:t>LST</a:t></a:r></a:p></xdr:txBody>
    </xdr:sp><xdr:clientData/>
  </xdr:oneCellAnchor>
  <xdr:oneCellAnchor>
    <xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:ext cx="952500" cy="476250"/>
    <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="5" name="Def"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr/>
      <xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>DEF</a:t></a:r></a:p></xdr:txBody>
    </xdr:sp><xdr:clientData/>
  </xdr:oneCellAnchor>
</xdr:wsDr>`;
    XLSX.CFB.utils.cfb_add(
      baseCfb,
      "/xl/drawings/drawing1.xml",
      new TextEncoder().encode(customDrawing),
    );
    XLSX.CFB.utils.cfb_add(
      baseCfb,
      "/xl/worksheets/_rels/sheet1.xml.rels",
      new TextEncoder().encode(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
      ),
    );
    const customZip = new Uint8Array(
      XLSX.CFB.write(baseCfb, { fileType: "zip", type: "array", compression: true }) as number[],
    );
    const parsed = await extractAssetsFromXlsxBuffer(customZip.buffer, wb, [
      { name: "Align", rows: {} },
    ]);
    const list = parsed.assets.overlaysBySheet.Align ?? [];
    const byText = (t: string) => list.find((o) => o.kind === "textbox" && o.text === t);
    const getStyle = (t: string) => {
      const found = byText(t);
      return found?.kind === "textbox" ? found.style : undefined;
    };
    expect(getStyle("JL")?.textAlign).toBe("justify");
    expect(getStyle("JL")?.verticalAlign).toBe("bottom");
    expect(getStyle("DIST")?.textAlign).toBe("justify");
    expect(getStyle("DIST")?.verticalAlign).toBe("middle");
    expect(getStyle("LST")?.textAlign).toBe("right");
    expect(getStyle("LST")?.verticalAlign).toBe("top");
    expect(getStyle("DEF")?.textAlign).toBe("left");
    expect(getStyle("DEF")?.verticalAlign).toBe("top");
  });
});
