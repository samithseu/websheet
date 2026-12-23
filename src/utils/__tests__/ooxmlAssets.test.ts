import { describe, it, expect } from "vite-plus/test";
import * as XLSX from "xlsx";
import {
  extractAssetsFromXlsxBuffer,
  fileToValidatedMediaAsset,
  injectAssetsIntoXlsxBuffer,
} from "../ooxmlAssets";
import {
  readSpreadsheetPackage,
  workbookToXlsxBlobWithAssets,
  xSpreadsheetToWorkbook,
} from "../spreadsheetConverter";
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
});
