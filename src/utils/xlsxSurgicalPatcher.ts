import * as XLSX from "xlsx";
import type {
  XlsxCellBaseline,
  XlsxFallbackReason,
  XlsxSheetBaseline,
  XlsxSourcePackage,
  XlsxSourceSheetManifest,
  XSpreadsheetCell,
  XSpreadsheetData,
  XSpreadsheetStyle,
} from "../types/spreadsheet";
import type { ImageExt, SheetOverlayObject, WorkbookAssets } from "../types/workbookAssets";
import { shiftFormulaReferences } from "./autofillEngine";
import {
  allocateNextMediaAndDrawingIndices,
  appendRelsEntries,
  buildDrawingAnchorsXml,
  buildDrawingXml,
  type CfbContainer,
  ensureWorksheetNsR,
  escapeXml,
  expandWorksheetDimensionRef,
  firstChildLocal,
  getAttrLocal,
  getByLocalName,
  injectRichDataIntoCfb,
  insertDrawingElement,
  mergeCustomStylesIntoStylesXml,
  parseRelsMap,
  parseXml,
  patchContentTypes,
  readCfbText,
  resolveRelTarget,
  resolveWorkbookSheetPaths,
} from "./ooxmlAssets";

const encoder = new TextEncoder();

const TRANSITIONAL_WB_CT =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
const TRANSITIONAL_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const PREFIXED_ROOT_RE = /<([A-Za-z_][\w.-]*):(workbook|worksheet)\b/;
// Intentional XML 1.0 control character sanitization
// eslint-disable-next-line no-control-regex
const XML_CTRL_CHARS_RE = /[\x00-\x08\x0B\x0C\x0E-\x1F]/g;
const CANONICAL_NUM_RE = /^[+-]?(?:(?:0|[1-9]\d*)(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?$/;
const EXCEL_ERROR_RE = /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!)$/;
const CELL_REF_RE = /\br="([A-Za-z]+\d+)"/;
const STYLE_ATTR_RE = /\bs="(\d+)"/;

const ROW_FULL_RE = /<row(?=\s)[^>]*?\br="(\d+)"[^>]*?(?:\/>|>[\s\S]*?<\/row>)/g;
const CELL_FULL_RE = /<c(?=\s)[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g;

export interface CellSurgicalEdit {
  row: number;
  col: number;
  ref: string;
  kind: "update" | "delete";
  valueChanged: boolean;
  styleChanged: boolean;
  imageChanged: boolean;
  cell?: XSpreadsheetCell;
  resolvedStyle?: XSpreadsheetStyle;
}

export interface SheetSurgicalDiff {
  sheetIndex: number;
  manifest: XlsxSourceSheetManifest;
  changedCells: CellSurgicalEdit[];
  changedColWidths: Map<number, number | undefined>;
  changedRowHeights: Map<number, number | undefined>;
  mergesChanged: boolean;
  nextMerges: string[];
  overlaysChanged: boolean;
  inCellImagesChanged: boolean;
  hasAnyChange: boolean;
}

export interface WorkbookSurgicalDiff {
  sheets: SheetSurgicalDiff[];
  anyFormulaOrCellChanged: boolean;
  anyStyleChanged: boolean;
  anyInCellImagesChanged: boolean;
  hasAnyChange: boolean;
}

// ============================================================================
// Baseline & Content Hashing
// ============================================================================

function computeContentId(bytes: Uint8Array): string {
  let h1 = 0x811c9dc5;
  let h2 = 0x01000193;
  const step = Math.max(1, Math.floor(bytes.length / 4096));
  for (let i = 0; i < bytes.length; i += step) {
    h1 ^= bytes[i];
    h1 = Math.imul(h1, 0x01000193);
    h2 ^= bytes[bytes.length - 1 - i];
    h2 = Math.imul(h2, 0x85ebca6b);
  }
  return `src_${(h1 >>> 0).toString(16).padStart(8, "0")}_${(h2 >>> 0).toString(16).padStart(8, "0")}_${bytes.length.toString(36)}`;
}

function stripXmlCtrl(str: string): string {
  return str.replace(XML_CTRL_CHARS_RE, "");
}

function cloneOverlaysMap(
  overlaysBySheet: Record<string, SheetOverlayObject[]>,
): Record<string, SheetOverlayObject[]> {
  const out: Record<string, SheetOverlayObject[]> = {};
  for (const [k, list] of Object.entries(overlaysBySheet)) {
    out[k] = list.map((item) =>
      item.kind === "textbox"
        ? { ...item, from: { ...item.from }, style: { ...item.style } }
        : { ...item, from: { ...item.from } },
    );
  }
  return out;
}

function isEmptyCell(cell: XSpreadsheetCell | undefined): boolean {
  if (!cell) return true;
  const text = cell.text !== undefined && cell.text !== null ? String(cell.text) : "";
  if (text !== "") return false;
  if (cell.formula) return false;
  if (cell.image?.assetId) return false;
  if (cell.style !== undefined) return false;
  return true;
}

function canonicalMerges(merges: readonly string[] | undefined): string[] {
  if (!Array.isArray(merges) || merges.length === 0) return [];
  const unique = new Set<string>();
  for (const m of merges) {
    if (typeof m === "string" && m.trim()) unique.add(m.trim().toUpperCase());
  }
  return Array.from(unique).sort();
}

function stableStyleKey(style: XSpreadsheetStyle | undefined): string {
  if (!style) return "";
  const f = style.font;
  return JSON.stringify({
    name: f?.name ?? "",
    size: f?.size ?? 0,
    bold: f?.bold ? 1 : 0,
    italic: f?.italic ? 1 : 0,
    strike: style.strike ? 1 : 0,
    underline: style.underline ? 1 : 0,
    color: style.color ?? "",
    bgcolor: style.bgcolor ?? "",
    align: style.align ?? "",
    valign: style.valign ?? "",
    textwrap: style.textwrap ? 1 : 0,
  });
}

function hasTableHeaderConflict(
  cfb: CfbContainer,
  sheetXml: string,
  relsPath: string,
  edits: ReadonlyArray<CellSurgicalEdit>,
): boolean {
  const valueEdits = edits.filter((e) => e.valueChanged || e.kind === "delete");
  if (valueEdits.length === 0 || !sheetXml.includes("<tableParts")) return false;
  const sheetDir = relsPath.slice(0, relsPath.lastIndexOf("/_rels/"));
  const sheetRels = parseRelsMap(cfb, relsPath);
  for (const rel of sheetRels.values()) {
    if (!rel.type.includes("/table")) continue;
    const tablePath = resolveRelTarget(sheetDir, rel.target);
    if (!tablePath) continue;
    const tableXml = readCfbText(cfb, tablePath);
    if (!tableXml) continue;
    const tableDoc = parseXml(tableXml);
    const root = tableDoc?.documentElement;
    if (!root) continue;
    const headerCount = root.getAttribute("headerRowCount");
    if (headerCount === "0") continue;
    const ref = root.getAttribute("ref");
    if (!ref) continue;
    try {
      const range = XLSX.utils.decode_range(ref);
      for (const edit of valueEdits) {
        if (edit.row === range.s.r && edit.col >= range.s.c && edit.col <= range.e.c) {
          return true;
        }
      }
    } catch {
      return true;
    }
  }
  return false;
}

/**
 * Captures a compact immutable surgical source package for valid Transitional `.xlsx` buffers.
 * Returns `null` for non-Transitional `.xlsx` inputs (`.xlsm`, `.xltx`, Strict OOXML, etc.).
 */
export function buildXlsxSourcePackage(
  buffer: ArrayBuffer,
  sheets: XSpreadsheetData,
  assets: WorkbookAssets,
): XlsxSourcePackage | null {
  const bytes = new Uint8Array(buffer.slice(0));
  let cfb: CfbContainer;
  try {
    cfb = XLSX.CFB.read(bytes, { type: "array" });
  } catch {
    return null;
  }

  // Reject macro-enabled workbooks
  if (XLSX.CFB.find(cfb, "/xl/vbaProject.bin")) {
    return null;
  }

  // Allowlist Transitional workbook content type
  const ctXml = readCfbText(cfb, "/[Content_Types].xml");
  if (!ctXml || !ctXml.includes(TRANSITIONAL_WB_CT)) {
    return null;
  }

  const wbXml = readCfbText(cfb, "/xl/workbook.xml");
  if (!wbXml || !wbXml.includes(TRANSITIONAL_NS) || PREFIXED_ROOT_RE.test(wbXml)) {
    return null;
  }

  const resolvedSheets = resolveWorkbookSheetPaths(cfb);
  if (resolvedSheets.length === 0 || resolvedSheets.length !== sheets.length) {
    return null;
  }

  const sheetManifest: XlsxSourceSheetManifest[] = resolvedSheets.map((s) => {
    const sheetRels = parseRelsMap(cfb, s.relsPath);
    const sheetDir = s.sheetPath.slice(0, s.sheetPath.lastIndexOf("/"));
    let drawingPath: string | undefined;
    for (const rel of sheetRels.values()) {
      if (rel.type.includes("/drawing")) {
        drawingPath = resolveRelTarget(sheetDir, rel.target) ?? undefined;
        break;
      }
    }
    return {
      name: s.name,
      sheetId: s.sheetId,
      rId: s.rId,
      sheetPath: s.sheetPath,
      relsPath: s.relsPath,
      ...(drawingPath ? { drawingPath } : {}),
    };
  });

  const metaXml = readCfbText(cfb, "/xl/metadata.xml");
  const hasExistingInCellImageParts = Boolean(
    (metaXml && (metaXml.includes("XLRICHVALUE") || metaXml.includes("<valueMetadata"))) ||
    XLSX.CFB.find(cfb, "/xl/richData/rdrichvalue.xml") ||
    XLSX.CFB.find(cfb, "/xl/cellimages.xml"),
  );

  const baselineSheets: XlsxSheetBaseline[] = sheets.map((sheet) => {
    const colWidths: Record<number, number> = {};
    if (sheet.cols && typeof sheet.cols === "object") {
      for (const cKey of Object.keys(sheet.cols)) {
        if (cKey === "len") continue;
        const c = Number(cKey);
        const w = sheet.cols[c]?.width;
        if (Number.isInteger(c) && typeof w === "number" && Number.isFinite(w)) {
          colWidths[c] = w;
        }
      }
    }

    const rowHeights: Record<number, number> = {};
    const cells: Record<string, XlsxCellBaseline> = {};
    if (sheet.rows && typeof sheet.rows === "object") {
      for (const rKey of Object.keys(sheet.rows)) {
        if (rKey === "len") continue;
        const r = Number(rKey);
        if (!Number.isInteger(r)) continue;
        const row = sheet.rows[r];
        if (!row || typeof row !== "object") continue;
        if (typeof row.height === "number" && Number.isFinite(row.height)) {
          rowHeights[r] = row.height;
        }
        if (!row.cells) continue;
        for (const cKey of Object.keys(row.cells)) {
          const c = Number(cKey);
          if (!Number.isInteger(c)) continue;
          const cell = row.cells[c];
          if (isEmptyCell(cell)) continue;
          const entry: XlsxCellBaseline = {
            t: cell.text !== undefined && cell.text !== null ? String(cell.text) : "",
          };
          if (cell.formula) entry.f = cell.formula;
          if (cell.style !== undefined) entry.s = cell.style;
          if (cell.image?.assetId) {
            entry.img = cell.image.assetId;
            entry.fit = cell.image.fit;
            if (cell.image.altText) entry.alt = cell.image.altText;
          }
          cells[`${r}:${c}`] = entry;
        }
      }
    }

    return {
      name: sheet.name,
      merges: canonicalMerges(sheet.merges),
      colWidths,
      rowHeights,
      styles: Array.isArray(sheet.styles)
        ? sheet.styles.map((st) => ({
            ...st,
            ...(st.font ? { font: { ...st.font } } : {}),
          }))
        : [],
      cells,
    };
  });

  return {
    id: computeContentId(bytes),
    bytes,
    byteLength: bytes.byteLength,
    sheetManifest,
    baselineSheets,
    baselineOverlaysBySheet: cloneOverlaysMap(assets.overlaysBySheet),
    hasExistingInCellImageParts,
  };
}

// ============================================================================
// Eligibility & Diff
// ============================================================================

export function canApplySurgicalPatch(
  source: XlsxSourcePackage,
  currentSheets: XSpreadsheetData,
  _currentAssets: WorkbookAssets,
  options?: { sheetStructureMutated?: boolean },
): { eligible: true } | { eligible: false; reason: XlsxFallbackReason } {
  if (options?.sheetStructureMutated) {
    return { eligible: false, reason: "sheets-changed" };
  }
  if (currentSheets.length !== source.sheetManifest.length) {
    return { eligible: false, reason: "sheets-changed" };
  }
  for (let i = 0; i < currentSheets.length; i++) {
    if (currentSheets[i].name !== source.sheetManifest[i].name) {
      return { eligible: false, reason: "sheets-changed" };
    }
  }
  return { eligible: true };
}

function overlaysEqual(
  a: ReadonlyArray<SheetOverlayObject> | undefined,
  b: ReadonlyArray<SheetOverlayObject> | undefined,
): boolean {
  const la = a ?? [];
  const lb = b ?? [];
  if (la.length !== lb.length) return false;
  return JSON.stringify(la) === JSON.stringify(lb);
}

export function diffWorkbookAgainstBaseline(
  source: XlsxSourcePackage,
  currentSheets: XSpreadsheetData,
  currentAssets: WorkbookAssets,
): WorkbookSurgicalDiff {
  let anyFormulaOrCellChanged = false;
  let anyStyleChanged = false;
  let anyInCellImagesChanged = false;
  let hasAnyChange = false;

  const sheets: SheetSurgicalDiff[] = source.sheetManifest.map((manifest, sheetIndex) => {
    const base = source.baselineSheets[sheetIndex];
    const curr = currentSheets[sheetIndex];
    const changedCells: CellSurgicalEdit[] = [];
    const seenCoords = new Set<string>();
    let inCellImagesChanged = false;

    const compareCoord = (r: number, c: number) => {
      const key = `${r}:${c}`;
      if (seenCoords.has(key)) return;
      seenCoords.add(key);

      const bCell = base.cells[key];
      const cCell = curr.rows?.[r]?.cells?.[c];
      const bEmpty = !bCell;
      const cEmpty = isEmptyCell(cCell);
      if (bEmpty && cEmpty) return;

      const bText = bCell?.t ?? "";
      const cText = cCell?.text !== undefined && cCell?.text !== null ? String(cCell.text) : "";
      const bStyle = bCell?.s !== undefined ? base.styles[bCell.s] : undefined;
      const cStyle = cCell?.style !== undefined ? curr.styles?.[cCell.style] : undefined;
      const bImg = bCell?.img ?? "";
      const cImg = cCell?.image?.assetId ?? "";

      const bFormula = bCell?.f;
      const cFormula = cText === bText ? cCell?.formula : undefined;
      const valueChanged = bText !== cText || (bFormula ?? "") !== (cFormula ?? "");
      const styleChanged = stableStyleKey(bStyle) !== stableStyleKey(cStyle);
      const imageChanged = bImg !== cImg;

      if (!valueChanged && !styleChanged && !imageChanged) return;

      const ref = XLSX.utils.encode_cell({ r, c });
      if (cEmpty) {
        changedCells.push({
          row: r,
          col: c,
          ref,
          kind: "delete",
          valueChanged: true,
          styleChanged: false,
          imageChanged: Boolean(bImg),
        });
        anyFormulaOrCellChanged = true;
      } else {
        changedCells.push({
          row: r,
          col: c,
          ref,
          kind: "update",
          valueChanged,
          styleChanged,
          imageChanged,
          cell: cCell,
          resolvedStyle: styleChanged ? cStyle : undefined,
        });
        if (valueChanged) anyFormulaOrCellChanged = true;
        if (styleChanged) anyStyleChanged = true;
      }
      if (imageChanged) {
        inCellImagesChanged = true;
        anyInCellImagesChanged = true;
      }
    };

    for (const key of Object.keys(base.cells)) {
      const [rs, cs] = key.split(":");
      compareCoord(Number(rs), Number(cs));
    }
    if (curr.rows && typeof curr.rows === "object") {
      for (const rKey of Object.keys(curr.rows)) {
        if (rKey === "len") continue;
        const r = Number(rKey);
        const cells = curr.rows[r]?.cells;
        if (!Number.isInteger(r) || !cells) continue;
        for (const cKey of Object.keys(cells)) {
          const c = Number(cKey);
          if (Number.isInteger(c)) compareCoord(r, c);
        }
      }
    }

    // Column width diffs (ignore default 100 ONLY when absent from baseline)
    const changedColWidths = new Map<number, number | undefined>();
    const allCols = new Set<number>();
    for (const k of Object.keys(base.colWidths)) allCols.add(Number(k));
    if (curr.cols && typeof curr.cols === "object") {
      for (const k of Object.keys(curr.cols)) {
        if (k !== "len") allCols.add(Number(k));
      }
    }
    for (const c of allCols) {
      if (!Number.isInteger(c)) continue;
      const bW = base.colWidths[c];
      const rawCW = curr.cols?.[c]?.width;
      const cW = rawCW === undefined || (bW === undefined && rawCW === 100) ? undefined : rawCW;
      if (bW !== cW) {
        changedColWidths.set(c, cW);
      }
    }

    // Row height diffs (ignore default 25 ONLY when absent from baseline)
    const changedRowHeights = new Map<number, number | undefined>();
    const allRows = new Set<number>();
    for (const k of Object.keys(base.rowHeights)) allRows.add(Number(k));
    if (curr.rows && typeof curr.rows === "object") {
      for (const k of Object.keys(curr.rows)) {
        if (k !== "len") allRows.add(Number(k));
      }
    }
    for (const r of allRows) {
      if (!Number.isInteger(r)) continue;
      const bH = base.rowHeights[r];
      const rawCH = curr.rows?.[r]?.height;
      const cH = rawCH === undefined || (bH === undefined && rawCH === 25) ? undefined : rawCH;
      if (bH !== cH) {
        changedRowHeights.set(r, cH);
      }
    }

    const baseMerges = base.merges;
    const nextMerges = canonicalMerges(curr.merges);
    const mergesChanged = JSON.stringify(baseMerges) !== JSON.stringify(nextMerges);

    const overlaysChanged = !overlaysEqual(
      source.baselineOverlaysBySheet[manifest.name],
      currentAssets.overlaysBySheet[manifest.name],
    );

    const sheetHasChange =
      changedCells.length > 0 ||
      changedColWidths.size > 0 ||
      changedRowHeights.size > 0 ||
      mergesChanged ||
      overlaysChanged ||
      inCellImagesChanged;
    if (sheetHasChange) hasAnyChange = true;

    return {
      sheetIndex,
      manifest,
      changedCells,
      changedColWidths,
      changedRowHeights,
      mergesChanged,
      nextMerges,
      overlaysChanged,
      inCellImagesChanged,
      hasAnyChange: sheetHasChange,
    };
  });

  return {
    sheets,
    anyFormulaOrCellChanged,
    anyStyleChanged,
    anyInCellImagesChanged,
    hasAnyChange,
  };
}

// ============================================================================
// XML Patching Helpers
// ============================================================================

function unshareIntersectedFormulas(
  sheetXml: string,
  touchedRefs: ReadonlySet<string>,
): { ok: true; xml: string } | { ok: false } {
  if (!sheetXml.includes('t="shared"')) {
    return { ok: true, xml: sheetXml };
  }

  interface SharedMember {
    ref: string;
    row: number;
    col: number;
    si: string;
    isMaster: boolean;
    formulaBody?: string;
    fullMatch: string;
  }

  const bySi = new Map<string, SharedMember[]>();
  CELL_FULL_RE.lastIndex = 0;
  let m: RegExpExecArray | null;
  while ((m = CELL_FULL_RE.exec(sheetXml)) !== null) {
    const chunk = m[0];
    if (!chunk.includes('t="shared"')) continue;
    const refM = CELL_REF_RE.exec(chunk);
    const fM = /<f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/.exec(chunk);
    if (!refM || !fM) continue;
    const siM = /\bsi="([^"]+)"/.exec(fM[1]);
    if (!siM) continue;
    const formulaBody = (fM[2] ?? "").trim();
    const decoded = XLSX.utils.decode_cell(refM[1]);
    const list = bySi.get(siM[1]) ?? [];
    list.push({
      ref: refM[1],
      row: decoded.r,
      col: decoded.c,
      si: siM[1],
      isMaster: formulaBody.length > 0,
      formulaBody: formulaBody || undefined,
      fullMatch: chunk,
    });
    bySi.set(siM[1], list);
  }

  const replacements = new Map<string, string>();
  for (const members of bySi.values()) {
    if (!members.some((mem) => touchedRefs.has(mem.ref))) continue;
    const master = members.find((mem) => mem.isMaster && mem.formulaBody);
    if (!master || !master.formulaBody) return { ok: false };

    // Bail on structured table/external refs containing `[` outside quotes
    const noQuotes = master.formulaBody.replace(/"(?:""|[^"])*"/g, "");
    if (noQuotes.includes("[")) return { ok: false };

    for (const mem of members) {
      if (touchedRefs.has(mem.ref)) continue;
      const shifted =
        mem.ref === master.ref
          ? `=${master.formulaBody}`
          : shiftFormulaReferences(
              `=${master.formulaBody}`,
              mem.row - master.row,
              mem.col - master.col,
            );
      if (!shifted.startsWith("=")) return { ok: false };
      if (!master.formulaBody.includes("#REF!") && shifted.includes("#REF!")) return { ok: false };
      const bodyXml = escapeXml(stripXmlCtrl(shifted.slice(1)));
      const nextChunk = mem.fullMatch.replace(
        /<f\b[^>]*>(?:[\s\S]*?<\/f>)?|<f\b[^>]*\/>/,
        `<f>${bodyXml}</f>`,
      );
      replacements.set(mem.ref, nextChunk);
    }
  }

  if (replacements.size === 0) return { ok: true, xml: sheetXml };
  CELL_FULL_RE.lastIndex = 0;
  const nextXml = sheetXml.replace(CELL_FULL_RE, (chunk) => {
    const refM = CELL_REF_RE.exec(chunk);
    if (!refM) return chunk;
    return replacements.get(refM[1]) ?? chunk;
  });
  return { ok: true, xml: nextXml };
}

function buildCellXml(ref: string, cell: XSpreadsheetCell, styleIdx: number | undefined): string {
  const sAttr = styleIdx !== undefined ? ` s="${styleIdx}"` : "";
  const raw = cell.text !== undefined && cell.text !== null ? String(cell.text) : "";
  const trimmed = raw.trim();

  if (trimmed.startsWith("=")) {
    const expr = stripXmlCtrl(trimmed.slice(1));
    return `<c r="${ref}"${sAttr}><f>${escapeXml(expr)}</f></c>`;
  }
  if (cell.formula) {
    const expr = stripXmlCtrl(cell.formula);
    return `<c r="${ref}"${sAttr}><f>${escapeXml(expr)}</f></c>`;
  }
  if (raw === "") {
    return styleIdx !== undefined ? `<c r="${ref}"${sAttr}/>` : "";
  }
  if (trimmed.toUpperCase() === "TRUE" || trimmed.toUpperCase() === "FALSE") {
    return `<c r="${ref}"${sAttr} t="b"><v>${trimmed.toUpperCase() === "TRUE" ? "1" : "0"}</v></c>`;
  }
  if (EXCEL_ERROR_RE.test(trimmed.toUpperCase())) {
    return `<c r="${ref}"${sAttr} t="e"><v>${escapeXml(trimmed.toUpperCase())}</v></c>`;
  }
  if (CANONICAL_NUM_RE.test(trimmed)) {
    const n = Number(trimmed);
    if (Number.isFinite(n)) {
      return `<c r="${ref}"${sAttr}><v>${trimmed}</v></c>`;
    }
  }
  const clean = stripXmlCtrl(raw);
  const preserve = /^\s|\s$|\n|\t/.test(clean) ? ' xml:space="preserve"' : "";
  return `<c r="${ref}"${sAttr} t="inlineStr"><is><t${preserve}>${escapeXml(clean)}</t></is></c>`;
}

function patchColsXml(
  sheetXml: string,
  changedWidths: ReadonlyMap<number, number | undefined>,
): string {
  if (changedWidths.size === 0) return sheetXml;

  interface ColSpan {
    min: number;
    max: number;
    attrs: string;
  }

  const stripWidthAttrs = (attrs: string): string =>
    attrs.replace(/\s*\b(?:width|customWidth|bestFit)="[^"]*"/g, "").trim();

  const colsMatch = /<cols>([\s\S]*?)<\/cols>/.exec(sheetXml);
  const existingSpans: ColSpan[] = [];
  if (colsMatch) {
    const colRe = /<col\b([^>]*)\/>/g;
    let cm: RegExpExecArray | null;
    while ((cm = colRe.exec(colsMatch[1])) !== null) {
      const attrs = cm[1];
      const min = parseInt(/\bmin="(\d+)"/.exec(attrs)?.[1] ?? "0", 10);
      const max = parseInt(/\bmax="(\d+)"/.exec(attrs)?.[1] ?? "0", 10);
      if (min > 0 && max >= min) {
        const rest = attrs
          .replace(/\s*\bmin="\d+"/, "")
          .replace(/\s*\bmax="\d+"/, "")
          .trim();
        existingSpans.push({ min, max, attrs: rest });
      }
    }
  }

  let spans = existingSpans;
  for (const [colIdx0, widthPx] of changedWidths.entries()) {
    const col1 = colIdx0 + 1;
    const next: ColSpan[] = [];
    let matched = false;
    for (const sp of spans) {
      if (col1 < sp.min || col1 > sp.max) {
        next.push(sp);
        continue;
      }
      matched = true;
      if (sp.min < col1) next.push({ min: sp.min, max: col1 - 1, attrs: sp.attrs });
      const baseAttrs = stripWidthAttrs(sp.attrs);
      if (widthPx !== undefined) {
        const wCh = Math.min(255, Math.max(0.5, Number((widthPx / 8.5).toFixed(2))));
        const wAttrs = `${baseAttrs ? `${baseAttrs} ` : ""}width="${wCh}" customWidth="1"`;
        next.push({ min: col1, max: col1, attrs: wAttrs });
      } else if (baseAttrs) {
        next.push({ min: col1, max: col1, attrs: baseAttrs });
      }
      if (sp.max > col1) next.push({ min: col1 + 1, max: sp.max, attrs: sp.attrs });
    }
    if (!matched && widthPx !== undefined) {
      const wCh = Math.min(255, Math.max(0.5, Number((widthPx / 8.5).toFixed(2))));
      next.push({ min: col1, max: col1, attrs: `width="${wCh}" customWidth="1"` });
    }
    spans = next;
  }

  spans.sort((a, b) => a.min - b.min);
  const newColsXml =
    spans.length > 0
      ? `<cols>${spans.map((s) => `<col min="${s.min}" max="${s.max}"${s.attrs ? ` ${s.attrs}` : ""}/>`).join("")}</cols>`
      : "";

  if (colsMatch) {
    return sheetXml.replace(colsMatch[0], newColsXml);
  }
  if (!newColsXml) return sheetXml;
  const sdIdx = sheetXml.indexOf("<sheetData");
  return sdIdx !== -1 ? sheetXml.slice(0, sdIdx) + newColsXml + sheetXml.slice(sdIdx) : sheetXml;
}

function patchMergeCellsXml(sheetXml: string, nextMerges: ReadonlyArray<string>): string {
  const existingRe = /<mergeCells\b[^>]*>[\s\S]*?<\/mergeCells>|<mergeCells\b[^>]*\/>/;
  const newXml =
    nextMerges.length > 0
      ? `<mergeCells count="${nextMerges.length}">${nextMerges.map((ref) => `<mergeCell ref="${ref}"/>`).join("")}</mergeCells>`
      : "";
  if (existingRe.test(sheetXml)) {
    return sheetXml.replace(existingRe, newXml);
  }
  if (!newXml) return sheetXml;
  const anchors = [
    "<phoneticPr",
    "<conditionalFormatting",
    "<dataValidations",
    "<hyperlinks",
    "<printOptions",
    "<pageMargins",
    "<pageSetup",
    "<headerFooter",
    "<rowBreaks",
    "<colBreaks",
    "<drawing",
    "<legacyDrawing",
    "<tableParts",
    "<extLst",
  ];
  let bestIdx = -1;
  for (const a of anchors) {
    const idx = sheetXml.indexOf(a);
    if (idx !== -1 && (bestIdx === -1 || idx < bestIdx)) bestIdx = idx;
  }
  if (bestIdx !== -1) return sheetXml.slice(0, bestIdx) + newXml + sheetXml.slice(bestIdx);
  return sheetXml.replace("</worksheet>", `${newXml}</worksheet>`);
}

function patchCalcPr(workbookXml: string): string {
  if (/<calcPr\b[^>]*\/>/.test(workbookXml)) {
    return workbookXml.replace(/<calcPr\b([^>]*)\/>/, (_m, attrs: string) => {
      const next = /\bfullCalcOnLoad="[^"]*"/.test(attrs)
        ? attrs.replace(/\bfullCalcOnLoad="[^"]*"/, 'fullCalcOnLoad="1"')
        : `${attrs} fullCalcOnLoad="1"`;
      return `<calcPr${next}/>`;
    });
  }
  const tag = `<calcPr fullCalcOnLoad="1"/>`;
  const anchors = ["<oleSize", "<customWorkbookViews", "<pivotCaches", "<extLst"];
  let bestIdx = -1;
  for (const a of anchors) {
    const idx = workbookXml.indexOf(a);
    if (idx !== -1 && (bestIdx === -1 || idx < bestIdx)) bestIdx = idx;
  }
  if (bestIdx !== -1) return workbookXml.slice(0, bestIdx) + tag + workbookXml.slice(bestIdx);
  return workbookXml.replace("</workbook>", `${tag}</workbook>`);
}

function removeCalcChain(cfb: CfbContainer): Set<string> {
  const removed = new Set<string>();
  const wbRelsPath = "/xl/_rels/workbook.xml.rels";
  const wbRels = readCfbText(cfb, wbRelsPath);
  if (!wbRels) return removed;
  const relsMap = parseRelsMap(cfb, wbRelsPath);
  const removedRids: string[] = [];
  for (const [rId, info] of relsMap.entries()) {
    if (info.type.includes("/calcChain")) {
      const target = resolveRelTarget("/xl", info.target);
      if (target) {
        removed.add(target);
        try {
          XLSX.CFB.utils.cfb_del(cfb, target);
        } catch {
          // ignore if absent
        }
      }
      removedRids.push(rId);
    }
  }
  if (removedRids.length > 0) {
    let nextRels = wbRels;
    for (const rId of removedRids) {
      nextRels = nextRels.replace(
        new RegExp(`<Relationship\\b[^>]*\\bId="${rId}"[^>]*\\/>`, "g"),
        "",
      );
    }
    XLSX.CFB.utils.cfb_add(cfb, wbRelsPath, encoder.encode(nextRels));
  }
  return removed;
}

// ============================================================================
// Main Surgical Patcher Entry Point
// ============================================================================

export function patchXlsxPackageSurgically(
  source: XlsxSourcePackage,
  currentSheets: XSpreadsheetData,
  currentAssets: WorkbookAssets,
  options?: { sheetStructureMutated?: boolean },
):
  | { patched: true; bytes: Uint8Array; unchanged: boolean }
  | { patched: false; reason: XlsxFallbackReason } {
  const elig = canApplySurgicalPatch(source, currentSheets, currentAssets, options);
  if (!elig.eligible) {
    return { patched: false, reason: elig.reason };
  }

  const diff = diffWorkbookAgainstBaseline(source, currentSheets, currentAssets);
  if (!diff.hasAnyChange) {
    return { patched: true, bytes: source.bytes.slice(), unchanged: true };
  }

  if (source.hasExistingInCellImageParts && diff.anyInCellImagesChanged) {
    return { patched: false, reason: "existing-rich-data-conflict" };
  }

  try {
    const cfb = XLSX.CFB.read(source.bytes.slice(), { type: "array" });
    const modifiedXmlParts: Array<{ path: string; xml: string }> = [];
    const addedExts = new Set<ImageExt>();
    const addedOverrides: Array<{ partName: string; contentType: string }> = [];
    const removedParts = new Set<string>();
    let { nextMediaIndex, nextDrawingIndex } = allocateNextMediaAndDrawingIndices(cfb);

    // 1. Validate dirty worksheet XML prefixes, table headers & unshare formulas
    const dirtySheetXml = new Map<number, string>();
    const styleRequests: Array<{
      sheetIndex: number;
      ref: string;
      baseXfIdx?: number;
      style: XSpreadsheetStyle;
    }> = [];

    for (const sDiff of diff.sheets) {
      if (!sDiff.hasAnyChange) continue;
      let xml = readCfbText(cfb, sDiff.manifest.sheetPath);
      if (!xml) return { patched: false, reason: "validation-failed" };
      if (PREFIXED_ROOT_RE.test(xml)) {
        return { patched: false, reason: "unsupported-xml-prefix" };
      }
      if (hasTableHeaderConflict(cfb, xml, sDiff.manifest.relsPath, sDiff.changedCells)) {
        return { patched: false, reason: "table-header-conflict" };
      }
      if (sDiff.changedCells.length > 0) {
        const touchedRefs = new Set(sDiff.changedCells.map((e) => e.ref));
        const unshared = unshareIntersectedFormulas(xml, touchedRefs);
        if (!unshared.ok) return { patched: false, reason: "shared-formula-conflict" };
        xml = unshared.xml;
      }
      dirtySheetXml.set(sDiff.sheetIndex, xml);

      // Collect existing baseXfIdx for style-changed cells BEFORE updating styles.xml
      const styleEditMap = new Map<string, XSpreadsheetStyle>();
      for (const edit of sDiff.changedCells) {
        if (edit.kind === "update" && edit.styleChanged && edit.resolvedStyle) {
          styleEditMap.set(edit.ref, edit.resolvedStyle);
        }
      }
      if (styleEditMap.size > 0) {
        const foundBase = new Map<string, number>();
        CELL_FULL_RE.lastIndex = 0;
        let cm: RegExpExecArray | null;
        while ((cm = CELL_FULL_RE.exec(xml)) !== null) {
          const refM = CELL_REF_RE.exec(cm[0]);
          if (!refM || !styleEditMap.has(refM[1])) continue;
          const sM = STYLE_ATTR_RE.exec(cm[0]);
          if (sM) foundBase.set(refM[1], parseInt(sM[1], 10));
        }
        for (const [ref, style] of styleEditMap.entries()) {
          styleRequests.push({
            sheetIndex: sDiff.sheetIndex,
            ref,
            baseXfIdx: foundBase.get(ref),
            style,
          });
        }
      }
    }

    // 2. Patch /xl/styles.xml for changed styles (preserving untouched Excel styles)
    const resolvedStyleBySheetRef = new Map<string, number>();
    if (styleRequests.length > 0) {
      const existingStyles = readCfbText(cfb, "/xl/styles.xml");
      const merged = mergeCustomStylesIntoStylesXml(
        existingStyles,
        styleRequests.map((r) => ({ baseXfIdx: r.baseXfIdx, style: r.style })),
      );
      XLSX.CFB.utils.cfb_add(cfb, "/xl/styles.xml", encoder.encode(merged.stylesXml));
      modifiedXmlParts.push({ path: "/xl/styles.xml", xml: merged.stylesXml });
      styleRequests.forEach((req, i) => {
        resolvedStyleBySheetRef.set(`${req.sheetIndex}:${req.ref}`, merged.resolvedXfIndices[i]);
      });
    }

    // 3. Patch dirty worksheet XML (<sheetData>, <cols>, <mergeCells>, <dimension>)
    for (const sDiff of diff.sheets) {
      if (!sDiff.hasAnyChange) continue;
      let xml = dirtySheetXml.get(sDiff.sheetIndex)!;

      if (sDiff.changedCells.length > 0 || sDiff.changedRowHeights.size > 0) {
        const editsByRow = new Map<number, Map<string, CellSurgicalEdit>>();
        let maxR = 0;
        let maxC = 0;
        for (const edit of sDiff.changedCells) {
          if (edit.row > maxR) maxR = edit.row;
          if (edit.col > maxC) maxC = edit.col;
          const row1 = edit.row + 1;
          const m = editsByRow.get(row1) ?? new Map<string, CellSurgicalEdit>();
          m.set(edit.ref, edit);
          editsByRow.set(row1, m);
        }

        const touchedRows = new Set<number>();
        for (const row1 of editsByRow.keys()) touchedRows.add(row1);
        for (const row0 of sDiff.changedRowHeights.keys()) touchedRows.add(row0 + 1);

        const patchedRows = new Set<number>();
        ROW_FULL_RE.lastIndex = 0;
        xml = xml.replace(ROW_FULL_RE, (rowChunk, rowNumStr: string) => {
          const row1 = parseInt(rowNumStr, 10);
          if (!touchedRows.has(row1)) return rowChunk;
          patchedRows.add(row1);

          const openM = /^<row\b([^>]*?)(\/?)>/.exec(rowChunk);
          if (!openM) return rowChunk;
          let rowAttrs = openM[1];
          const selfClosing = openM[2] === "/";
          let inner = selfClosing
            ? ""
            : rowChunk.replace(/^<row\b[^>]*>/, "").replace(/<\/row>$/, "");

          // Apply row height edit
          if (sDiff.changedRowHeights.has(row1 - 1)) {
            const hPx = sDiff.changedRowHeights.get(row1 - 1);
            rowAttrs = rowAttrs.replace(/\s*\b(?:ht|customHeight)="[^"]*"/g, "");
            if (hPx !== undefined) {
              const htPt = Math.min(409, Math.max(1, Number((hPx * 0.75).toFixed(2))));
              rowAttrs = `${rowAttrs} ht="${htPt}" customHeight="1"`;
            }
          }

          // Patch cells inside this row in ascending numeric column order
          const rowEdits = editsByRow.get(row1);
          if (rowEdits && rowEdits.size > 0) {
            const cellsMap = new Map<number, string>();
            CELL_FULL_RE.lastIndex = 0;
            let cm: RegExpExecArray | null;
            while ((cm = CELL_FULL_RE.exec(inner)) !== null) {
              const refM = CELL_REF_RE.exec(cm[0]);
              if (!refM) continue;
              const colIdx = XLSX.utils.decode_cell(refM[1]).c;
              cellsMap.set(colIdx, cm[0]);
            }

            for (const edit of rowEdits.values()) {
              const existingCellXml = cellsMap.get(edit.col);
              const existingStyleM = existingCellXml ? STYLE_ATTR_RE.exec(existingCellXml) : null;
              const existingXfIdx = existingStyleM ? parseInt(existingStyleM[1], 10) : undefined;
              const newXfIdx =
                resolvedStyleBySheetRef.get(`${sDiff.sheetIndex}:${edit.ref}`) ?? existingXfIdx;

              if (edit.kind === "delete") {
                if (existingXfIdx !== undefined) {
                  cellsMap.set(edit.col, `<c r="${edit.ref}" s="${existingXfIdx}"/>`);
                } else {
                  cellsMap.delete(edit.col);
                }
              } else if (edit.cell) {
                const nextCellXml = buildCellXml(edit.ref, edit.cell, newXfIdx);
                if (nextCellXml) {
                  cellsMap.set(edit.col, nextCellXml);
                } else {
                  cellsMap.delete(edit.col);
                }
              }
            }

            const sortedCols = Array.from(cellsMap.keys()).sort((a, b) => a - b);
            inner = sortedCols.map((c) => cellsMap.get(c)!).join("");
          }

          return inner ? `<row${rowAttrs}>${inner}</row>` : `<row${rowAttrs}/>`;
        });

        // Insert brand-new rows in ascending numeric order
        const missingRows = Array.from(touchedRows)
          .filter((r1) => !patchedRows.has(r1))
          .sort((a, b) => a - b);
        if (missingRows.length > 0) {
          const allRowChunks: Array<{ row1: number; xml: string }> = [];
          ROW_FULL_RE.lastIndex = 0;
          let rm: RegExpExecArray | null;
          while ((rm = ROW_FULL_RE.exec(xml)) !== null) {
            allRowChunks.push({ row1: parseInt(rm[1], 10), xml: rm[0] });
          }
          for (const row1 of missingRows) {
            let hAttrs = "";
            if (sDiff.changedRowHeights.has(row1 - 1)) {
              const hPx = sDiff.changedRowHeights.get(row1 - 1);
              if (hPx !== undefined) {
                const htPt = Math.min(409, Math.max(1, Number((hPx * 0.75).toFixed(2))));
                hAttrs = ` ht="${htPt}" customHeight="1"`;
              }
            }
            const rowEdits = editsByRow.get(row1);
            let inner = "";
            if (rowEdits) {
              const sortedEdits = Array.from(rowEdits.values())
                .filter((e) => e.kind === "update" && e.cell)
                .sort((a, b) => a.col - b.col);
              inner = sortedEdits
                .map((e) =>
                  buildCellXml(
                    e.ref,
                    e.cell!,
                    resolvedStyleBySheetRef.get(`${sDiff.sheetIndex}:${e.ref}`),
                  ),
                )
                .join("");
            }
            if (inner || hAttrs) {
              allRowChunks.push({
                row1,
                xml: inner
                  ? `<row r="${row1}"${hAttrs}>${inner}</row>`
                  : `<row r="${row1}"${hAttrs}/>`,
              });
            }
          }
          allRowChunks.sort((a, b) => a.row1 - b.row1);
          const nextSheetData = `<sheetData>${allRowChunks.map((r) => r.xml).join("")}</sheetData>`;
          xml = /<sheetData>[\s\S]*?<\/sheetData>|<sheetData\/>/.test(xml)
            ? xml.replace(/<sheetData>[\s\S]*?<\/sheetData>|<sheetData\/>/, nextSheetData)
            : xml;
        }

        if (sDiff.changedCells.length > 0) {
          xml = expandWorksheetDimensionRef(xml, maxR, maxC);
        }
      }

      if (sDiff.changedColWidths.size > 0) {
        xml = patchColsXml(xml, sDiff.changedColWidths);
      }

      if (sDiff.mergesChanged) {
        xml = patchMergeCellsXml(xml, sDiff.nextMerges);
      }

      // Non-destructive drawing overlay merge
      if (sDiff.overlaysChanged) {
        const overlays = currentAssets.overlaysBySheet[sDiff.manifest.name] ?? [];
        const existingDrawingPath = sDiff.manifest.drawingPath;
        const assetIdToRid = new Map<string, string>();
        const newRelEntries: string[] = [];

        if (existingDrawingPath) {
          const dDir = existingDrawingPath.slice(0, existingDrawingPath.lastIndexOf("/"));
          const dFile = existingDrawingPath.slice(existingDrawingPath.lastIndexOf("/") + 1);
          const dRelsPath = `${dDir}/_rels/${dFile}.rels`;
          const existingDRels = readCfbText(cfb, dRelsPath);
          const relsMap = parseRelsMap(cfb, dRelsPath);
          let maxRelNum = 0;
          for (const k of relsMap.keys()) {
            const m = /rId(\d+)/i.exec(k);
            if (m) maxRelNum = Math.max(maxRelNum, parseInt(m[1], 10));
          }
          for (const item of overlays) {
            if (item.kind === "image" && !assetIdToRid.has(item.assetId)) {
              const asset = currentAssets.media[item.assetId];
              if (!asset) continue;
              const mediaName = `image${nextMediaIndex++}.${asset.ext}`;
              addedExts.add(asset.ext);
              XLSX.CFB.utils.cfb_add(cfb, `/xl/media/${mediaName}`, asset.bytes);
              const rid = `rId${++maxRelNum}`;
              assetIdToRid.set(item.assetId, rid);
              newRelEntries.push(
                `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${mediaName}"/>`,
              );
            }
          }
          if (newRelEntries.length > 0) {
            XLSX.CFB.utils.cfb_add(
              cfb,
              dRelsPath,
              encoder.encode(appendRelsEntries(existingDRels, newRelEntries)),
            );
          }

          // Preserve non-managed anchors (charts, groups, connectors, non-textbox shapes)
          const oldDrawingXml = readCfbText(cfb, existingDrawingPath) ?? "";
          let preservedRaw = "";
          let maxShapeId = 1;
          const oldDoc = parseXml(oldDrawingXml);
          if (oldDoc?.documentElement) {
            for (const cNvPr of getByLocalName(oldDoc, "cNvPr")) {
              const idN = parseInt(cNvPr.getAttribute("id") ?? "0", 10);
              if (idN > maxShapeId) maxShapeId = idN;
            }
            const ser = new XMLSerializer();
            for (let i = 0; i < oldDoc.documentElement.children.length; i++) {
              const ch = oldDoc.documentElement.children[i];
              const ln = ch.localName || ch.tagName.split(":").pop() || "";
              if (ln === "AlternateContent") continue;
              const isPic = Boolean(firstChildLocal(ch, "pic"));
              const spEl = firstChildLocal(ch, "sp");
              const isTextbox =
                spEl &&
                (getByLocalName(spEl, "cNvSpPr")[0]?.getAttribute("txBox") === "1" ||
                  Boolean(firstChildLocal(spEl, "txBody")));
              if (!isPic && !isTextbox) {
                preservedRaw += ser.serializeToString(ch);
              }
            }
          }
          const openTagM = /<xdr:wsDr\b[^>]*>/.exec(oldDrawingXml);
          const openTag =
            openTagM?.[0] ??
            `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">`;
          const managedXml = buildDrawingAnchorsXml(overlays, assetIdToRid, maxShapeId + 1);
          const nextDrawingXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${openTag}${preservedRaw}${managedXml}</xdr:wsDr>`;
          XLSX.CFB.utils.cfb_add(cfb, existingDrawingPath, encoder.encode(nextDrawingXml));
          modifiedXmlParts.push({ path: existingDrawingPath, xml: nextDrawingXml });
        } else if (overlays.length > 0) {
          const dNum = nextDrawingIndex++;
          const dPath = `/xl/drawings/drawing${dNum}.xml`;
          const dRelsPath = `/xl/drawings/_rels/drawing${dNum}.xml.rels`;
          let relIdx = 1;
          for (const item of overlays) {
            if (item.kind === "image" && !assetIdToRid.has(item.assetId)) {
              const asset = currentAssets.media[item.assetId];
              if (!asset) continue;
              const mediaName = `image${nextMediaIndex++}.${asset.ext}`;
              addedExts.add(asset.ext);
              XLSX.CFB.utils.cfb_add(cfb, `/xl/media/${mediaName}`, asset.bytes);
              const rid = `rId${relIdx++}`;
              assetIdToRid.set(item.assetId, rid);
              newRelEntries.push(
                `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${mediaName}"/>`,
              );
            }
          }
          const dXml = buildDrawingXml(overlays, assetIdToRid);
          XLSX.CFB.utils.cfb_add(cfb, dPath, encoder.encode(dXml));
          modifiedXmlParts.push({ path: dPath, xml: dXml });
          if (newRelEntries.length > 0) {
            XLSX.CFB.utils.cfb_add(
              cfb,
              dRelsPath,
              encoder.encode(appendRelsEntries(null, newRelEntries)),
            );
          }
          addedOverrides.push({
            partName: dPath,
            contentType: "application/vnd.openxmlformats-officedocument.drawing+xml",
          });
          const existingSheetRels = readCfbText(cfb, sDiff.manifest.relsPath);
          const sheetRelId = `rIdDrawingWs${dNum}`;
          XLSX.CFB.utils.cfb_add(
            cfb,
            sDiff.manifest.relsPath,
            encoder.encode(
              appendRelsEntries(existingSheetRels, [
                `<Relationship Id="${sheetRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing${dNum}.xml"/>`,
              ]),
            ),
          );
          xml = ensureWorksheetNsR(xml);
          xml = insertDrawingElement(xml, sheetRelId);
        }
      }

      XLSX.CFB.utils.cfb_add(cfb, sDiff.manifest.sheetPath, encoder.encode(xml));
      modifiedXmlParts.push({ path: sDiff.manifest.sheetPath, xml });
    }

    // 4. Inject new Excel 365 in-cell images (coexisting with XLDAPR metadata.xml)
    if (diff.anyInCellImagesChanged && !source.hasExistingInCellImageParts) {
      const sheetPathsByIndex = new Map(source.sheetManifest.map((m, i) => [i, m.sheetPath]));
      const richRes = injectRichDataIntoCfb(cfb, currentSheets, currentAssets, {
        startMediaIndex: nextMediaIndex,
        sheetPathsByIndex,
      });
      if (richRes.conflict) {
        return { patched: false, reason: "existing-rich-data-conflict" };
      }
      for (const ext of richRes.addedExts) addedExts.add(ext);
      addedOverrides.push(...richRes.addedOverrides);
      const metaXml = readCfbText(cfb, "/xl/metadata.xml");
      if (metaXml) modifiedXmlParts.push({ path: "/xl/metadata.xml", xml: metaXml });
    }

    // 5. Force Excel recalculation on open & delete stale calcChain
    if (diff.anyFormulaOrCellChanged) {
      const wbXml = readCfbText(cfb, "/xl/workbook.xml");
      if (wbXml) {
        const nextWbXml = patchCalcPr(wbXml);
        XLSX.CFB.utils.cfb_add(cfb, "/xl/workbook.xml", encoder.encode(nextWbXml));
        modifiedXmlParts.push({ path: "/xl/workbook.xml", xml: nextWbXml });
      }
      for (const p of removeCalcChain(cfb)) {
        removedParts.add(p);
      }
    }

    // 6. Patch /[Content_Types].xml
    if (addedExts.size > 0 || addedOverrides.length > 0 || removedParts.size > 0) {
      const ctXml = readCfbText(cfb, "/[Content_Types].xml");
      if (ctXml) {
        const nextCt = patchContentTypes(ctXml, addedExts, addedOverrides, removedParts);
        XLSX.CFB.utils.cfb_add(cfb, "/[Content_Types].xml", encoder.encode(nextCt));
        modifiedXmlParts.push({ path: "/[Content_Types].xml", xml: nextCt });
      }
    }

    // 7. Post-patch XML well-formedness & structural validation
    for (const part of modifiedXmlParts) {
      const doc = parseXml(part.xml);
      if (!doc) {
        return { patched: false, reason: "validation-failed" };
      }
      if (part.path.includes("/worksheets/")) {
        if (getByLocalName(doc, "drawing").length > 1) {
          return { patched: false, reason: "validation-failed" };
        }
        for (const mc of getByLocalName(doc, "mergeCells")) {
          if (getAttrLocal(mc, "count") === "0") {
            return { patched: false, reason: "validation-failed" };
          }
        }
      }
    }

    const out = XLSX.CFB.write(cfb, { fileType: "zip", type: "array", compression: true });
    return {
      patched: true,
      bytes: new Uint8Array(out as ArrayLike<number>),
      unchanged: false,
    };
  } catch {
    return { patched: false, reason: "validation-failed" };
  }
}
