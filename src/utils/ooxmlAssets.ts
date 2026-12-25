import * as XLSX from "xlsx";
import {
  ensureSheetDimensions,
  type XSpreadsheetData,
  type XSpreadsheetFont,
  type XSpreadsheetSheet,
  type XSpreadsheetStyle,
} from "../types/spreadsheet";
import {
  DEFAULT_TEXTBOX_STYLE,
  createEmptyWorkbookAssets,
  type AllowedImageMime,
  type AnchorPoint,
  type FloatingImageObject,
  type ImageExt,
  type MediaAsset,
  type SheetOverlayObject,
  type TextboxObject,
  type WorkbookAssets,
} from "../types/workbookAssets";
import { resolveFontAlias, sanitizeFontFamily } from "./fontRegistry";

export const MAX_IMAGE_BYTES = 10 * 1024 * 1024; // 10 MB per asset
export const MAX_WORKBOOK_MEDIA_BYTES = 50 * 1024 * 1024; // 50 MB total workbook media

const EMU_PER_PX = 9525;
const DEFAULT_COL_WIDTH_PX = 100;
const DEFAULT_ROW_HEIGHT_PX = 25;

const encoder = new TextEncoder();
const decoder = new TextDecoder("utf-8");

export interface AssetValidationResult {
  asset: MediaAsset | null;
  error?: string;
}

// ============================================================================
// Security & Binary Validation
// ============================================================================

function detectImageFormat(
  bytes: Uint8Array,
): { mimeType: AllowedImageMime; ext: ImageExt } | null {
  if (bytes.length < 12) return null;

  // Reject SVG/XML text masquerading as images
  const head = decoder
    .decode(bytes.subarray(0, Math.min(64, bytes.length)))
    .trimStart()
    .toLowerCase();
  if (head.startsWith("<svg") || head.startsWith("<?xml")) return null;

  // PNG: 89 50 4E 47 0D 0A 1A 0A
  if (bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47) {
    return { mimeType: "image/png", ext: "png" };
  }
  // JPEG: FF D8 FF
  if (bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) {
    return { mimeType: "image/jpeg", ext: "jpeg" };
  }
  // GIF: GIF87a / GIF89a
  if (bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46 && bytes[3] === 0x38) {
    return { mimeType: "image/gif", ext: "gif" };
  }
  // WEBP: RIFF....WEBP
  if (
    bytes[0] === 0x52 &&
    bytes[1] === 0x49 &&
    bytes[2] === 0x46 &&
    bytes[3] === 0x46 &&
    bytes[8] === 0x57 &&
    bytes[9] === 0x45 &&
    bytes[10] === 0x42 &&
    bytes[11] === 0x50
  ) {
    return { mimeType: "image/webp", ext: "webp" };
  }
  return null;
}

function resolveRelTarget(baseDir: string, target: string): string | null {
  if (!target || target.includes("\0") || target.includes("\\")) return null;
  const combined = target.startsWith("/") ? target : `${baseDir}/${target}`;
  const segments: string[] = [];
  for (const part of combined.replace(/^\/+/, "").split("/")) {
    if (!part || part === ".") continue;
    if (part === "..") {
      // Reject traversal above archive root
      if (segments.length === 0) return null;
      segments.pop();
    } else {
      segments.push(part);
    }
  }
  if (segments.length === 0) return null;
  return "/" + segments.join("/");
}

function makeAssetId(bytes: Uint8Array, fallbackIndex = 0): string {
  // Fast deterministic FNV-1a 32-bit hash for content addressing
  let hash = 0x811c9dc5;
  for (let i = 0; i < bytes.length; i++) {
    hash ^= bytes[i];
    hash = Math.imul(hash, 0x01000193);
  }
  const hex = (hash >>> 0).toString(16).padStart(8, "0");
  return `img_${hex}_${bytes.length.toString(36)}_${fallbackIndex}`;
}

function parsePngDimensions(bytes: Uint8Array): { width: number; height: number } | null {
  if (bytes.length < 24) return null;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const w = view.getUint32(16, false);
  const h = view.getUint32(20, false);
  return w > 0 && h > 0 ? { width: w, height: h } : null;
}

function parseGifDimensions(bytes: Uint8Array): { width: number; height: number } | null {
  if (bytes.length < 10) return null;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const w = view.getUint16(6, true);
  const h = view.getUint16(8, true);
  return w > 0 && h > 0 ? { width: w, height: h } : null;
}

function parseJpegDimensions(bytes: Uint8Array): { width: number; height: number } | null {
  let i = 2;
  while (i + 9 < bytes.length) {
    if (bytes[i] !== 0xff) break;
    const marker = bytes[i + 1];
    const segLen = (bytes[i + 2] << 8) | bytes[i + 3];
    if (marker >= 0xc0 && marker <= 0xc3 && i + 9 <= bytes.length) {
      const h = (bytes[i + 5] << 8) | bytes[i + 6];
      const w = (bytes[i + 7] << 8) | bytes[i + 8];
      return w > 0 && h > 0 ? { width: w, height: h } : null;
    }
    if (segLen < 2) break;
    i += 2 + segLen;
  }
  return null;
}

function tryInferImageDimensions(
  bytes: Uint8Array,
  ext: ImageExt,
): { width: number; height: number } | null {
  if (ext === "png") {
    return parsePngDimensions(bytes);
  }
  if (ext === "gif") {
    return parseGifDimensions(bytes);
  }
  if (ext === "jpeg") {
    return parseJpegDimensions(bytes);
  }
  return null;
}

function inferImageDimensions(bytes: Uint8Array, ext: ImageExt): { width: number; height: number } {
  return tryInferImageDimensions(bytes, ext) ?? { width: 240, height: 180 };
}

async function measureImageDimensions(
  bytes: Uint8Array,
  mimeType: AllowedImageMime,
  ext: ImageExt,
): Promise<{ width: number; height: number }> {
  const parsedDims = tryInferImageDimensions(bytes, ext);
  if (parsedDims) {
    return parsedDims;
  }
  const headerDims = { width: 240, height: 180 };
  if (
    typeof Image === "undefined" ||
    typeof URL === "undefined" ||
    typeof URL.createObjectURL !== "function"
  ) {
    return headerDims;
  }
  try {
    const blob = new Blob([bytes as BlobPart], { type: mimeType });
    const url = URL.createObjectURL(blob);
    try {
      const dims = await new Promise<{ width: number; height: number }>((resolve, reject) => {
        const img = new Image();
        const timer = setTimeout(() => resolve(headerDims), 500);
        img.onload = () => {
          clearTimeout(timer);
          resolve({
            width: img.naturalWidth || headerDims.width,
            height: img.naturalHeight || headerDims.height,
          });
        };
        img.onerror = () => {
          clearTimeout(timer);
          reject(new Error("decode failed"));
        };
        img.src = url;
      });
      return dims;
    } finally {
      URL.revokeObjectURL(url);
    }
  } catch {
    return headerDims;
  }
}

export async function fileToValidatedMediaAsset(
  file: File | Blob,
  filename?: string,
): Promise<AssetValidationResult> {
  if (file.size === 0) {
    return { asset: null, error: "Image file is empty." };
  }
  if (file.size > MAX_IMAGE_BYTES) {
    return { asset: null, error: "Image exceeds the 10 MB per-image size limit." };
  }
  const buffer = await file.arrayBuffer();
  const bytes = new Uint8Array(buffer);
  const format = detectImageFormat(bytes);
  if (!format) {
    return {
      asset: null,
      error:
        "Unsupported image format. Please use PNG, JPEG, WEBP, or GIF (SVG is blocked for security).",
    };
  }
  const dims = await measureImageDimensions(bytes, format.mimeType, format.ext);
  const id = makeAssetId(bytes);
  return {
    asset: {
      id,
      mimeType: format.mimeType,
      ext: format.ext,
      bytes,
      width: dims.width,
      height: dims.height,
      altText: filename || (file instanceof File ? file.name : "Image"),
      filename: filename || (file instanceof File ? file.name : `image.${format.ext}`),
    },
  };
}

// ============================================================================
// Pure XML Helpers (localName-tolerant reads, template escapeXml writes)
// ============================================================================

function escapeXml(str: string): string {
  return str
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function parseXml(xmlText: string): Document | null {
  if (typeof DOMParser === "undefined") return null;
  try {
    const parser = new DOMParser();
    const doc = parser.parseFromString(xmlText, "application/xml");
    if (doc.querySelector("parsererror")) return null;
    return doc;
  } catch {
    return null;
  }
}

let supportsWildcardNs: boolean | null = null;

function canUseWildcardNs(): boolean {
  if (supportsWildcardNs !== null) return supportsWildcardNs;
  if (typeof DOMParser === "undefined") {
    supportsWildcardNs = false;
    return false;
  }
  try {
    const probe = new DOMParser().parseFromString('<a xmlns="urn:p"><b/></a>', "application/xml");
    supportsWildcardNs = probe.getElementsByTagNameNS("*", "b").length === 1;
  } catch {
    supportsWildcardNs = false;
  }
  return supportsWildcardNs;
}

function getByLocalName(root: Document | Element, localName: string): Element[] {
  if (canUseWildcardNs()) {
    return Array.from(root.getElementsByTagNameNS("*", localName));
  }
  // Fallback for DOM implementations where getElementsByTagNameNS("*", ...) is broken (e.g. happy-dom)
  const out: Element[] = [];
  const all = root.getElementsByTagName("*");
  const suffix = `:${localName}`;
  for (let i = 0; i < all.length; i++) {
    const el = all[i];
    if (el.localName === localName || el.tagName.endsWith(suffix)) {
      out.push(el);
    }
  }
  return out;
}

function firstChildLocal(parent: Element, localName: string): Element | null {
  for (let i = 0; i < parent.children.length; i++) {
    const child = parent.children[i];
    if (child.localName === localName || child.tagName.endsWith(`:${localName}`)) {
      return child;
    }
  }
  return null;
}

function getAttrLocal(el: Element, localName: string): string | null {
  const direct = el.getAttribute(localName);
  if (direct !== null) return direct;
  for (let i = 0; i < el.attributes.length; i++) {
    const attr = el.attributes[i];
    if (attr.localName === localName || attr.name.endsWith(`:${localName}`)) {
      return attr.value;
    }
  }
  return null;
}

type CfbContainer = ReturnType<typeof XLSX.CFB.read>;

function readCfbText(cfb: CfbContainer, path: string): string | null {
  const entry = XLSX.CFB.find(cfb, path);
  if (!entry || !entry.content) return null;
  const bytes =
    entry.content instanceof Uint8Array ? entry.content : new Uint8Array(entry.content as number[]);
  return decoder.decode(bytes);
}

function readCfbBytes(cfb: CfbContainer, path: string): Uint8Array | null {
  const entry = XLSX.CFB.find(cfb, path);
  if (!entry || !entry.content) return null;
  return entry.content instanceof Uint8Array
    ? new Uint8Array(entry.content)
    : new Uint8Array(entry.content as number[]);
}

function parseRelsMap(
  cfb: CfbContainer,
  relsPath: string,
): Map<string, { target: string; type: string }> {
  const map = new Map<string, { target: string; type: string }>();
  const text = readCfbText(cfb, relsPath);
  if (!text) return map;
  const doc = parseXml(text);
  if (!doc) return map;
  for (const rel of getByLocalName(doc, "Relationship")) {
    const id = rel.getAttribute("Id");
    const target = rel.getAttribute("Target");
    const type = rel.getAttribute("Type") ?? "";
    if (id && target) {
      map.set(id, { target, type });
    }
  }
  return map;
}

function emuToPx(emuStr: string | null | undefined): number {
  const n = Number(emuStr);
  if (!Number.isFinite(n)) return 0;
  return Math.max(0, Math.round(n / EMU_PER_PX));
}

function pxToEmu(px: number): number {
  return Math.max(0, Math.round(px * EMU_PER_PX));
}

function getColWidthPx(sheet: XSpreadsheetSheet | undefined, col: number): number {
  return sheet?.cols?.[col]?.width || DEFAULT_COL_WIDTH_PX;
}

function getRowHeightPx(sheet: XSpreadsheetSheet | undefined, row: number): number {
  return sheet?.rows?.[row]?.height || DEFAULT_ROW_HEIGHT_PX;
}

function spanPx(
  sheet: XSpreadsheetSheet | undefined,
  from: AnchorPoint,
  toCol: number,
  toColOffPx: number,
  toRow: number,
  toRowOffPx: number,
): { widthPx: number; heightPx: number } {
  let widthPx = 0;
  if (toCol === from.col) {
    widthPx = Math.max(16, toColOffPx - from.colOffPx);
  } else {
    widthPx += Math.max(0, getColWidthPx(sheet, from.col) - from.colOffPx);
    for (let c = from.col + 1; c < toCol; c++) {
      widthPx += getColWidthPx(sheet, c);
    }
    widthPx += Math.max(0, toColOffPx);
  }
  let heightPx = 0;
  if (toRow === from.row) {
    heightPx = Math.max(16, toRowOffPx - from.rowOffPx);
  } else {
    heightPx += Math.max(0, getRowHeightPx(sheet, from.row) - from.rowOffPx);
    for (let r = from.row + 1; r < toRow; r++) {
      heightPx += getRowHeightPx(sheet, r);
    }
    heightPx += Math.max(0, toRowOffPx);
  }
  return { widthPx: Math.max(24, widthPx), heightPx: Math.max(24, heightPx) };
}

function parseAnchorPoint(el: Element): AnchorPoint {
  const col = Math.max(0, parseInt(firstChildLocal(el, "col")?.textContent ?? "0", 10) || 0);
  const row = Math.max(0, parseInt(firstChildLocal(el, "row")?.textContent ?? "0", 10) || 0);
  const colOffPx = emuToPx(firstChildLocal(el, "colOff")?.textContent);
  const rowOffPx = emuToPx(firstChildLocal(el, "rowOff")?.textContent);
  return { col, row, colOffPx, rowOffPx };
}

function registerMediaFromCfb(
  cfb: CfbContainer,
  mediaPath: string,
  assets: WorkbookAssets,
  totalBytesRef: { value: number },
  warnings: string[],
  mediaPathToId: Map<string, string>,
): string | null {
  const existing = mediaPathToId.get(mediaPath);
  if (existing) return existing;

  const bytes = readCfbBytes(cfb, mediaPath);
  if (!bytes) return null;
  if (bytes.length > MAX_IMAGE_BYTES) {
    warnings.push(`Skipped image ${mediaPath}: exceeds 10 MB per-image limit.`);
    return null;
  }
  if (totalBytesRef.value + bytes.length > MAX_WORKBOOK_MEDIA_BYTES) {
    warnings.push(`Skipped image ${mediaPath}: exceeds 50 MB workbook media limit.`);
    return null;
  }
  const format = detectImageFormat(bytes);
  if (!format) {
    warnings.push(`Skipped unsupported or unsafe media entry: ${mediaPath}`);
    return null;
  }
  totalBytesRef.value += bytes.length;
  const dims = inferImageDimensions(bytes, format.ext);
  const id = makeAssetId(bytes, mediaPathToId.size);
  assets.media[id] = {
    id,
    mimeType: format.mimeType,
    ext: format.ext,
    bytes,
    width: dims.width,
    height: dims.height,
    filename: mediaPath.split("/").pop() || `image.${format.ext}`,
  };
  mediaPathToId.set(mediaPath, id);
  return id;
}

/**
 * Returns true if any sheet in the workbook defines a custom cell font
 * (name, size, bold, or italic) in its styles array.
 */
export function hasCustomCellFonts(sheets: XSpreadsheetData): boolean {
  for (const sheet of sheets) {
    if (!Array.isArray(sheet.styles) || sheet.styles.length === 0) continue;
    for (const style of sheet.styles) {
      const f = style?.font;
      if (f && (f.name || f.size || f.bold || f.italic)) {
        return true;
      }
    }
  }
  return false;
}

function isThemeFontToken(name: string | null | undefined): boolean {
  if (!name) return true;
  const trimmed = name.trim();
  return !trimmed || trimmed.startsWith("+");
}

function parseBoolTag(parent: Element, tagName: string): boolean | undefined {
  const el = firstChildLocal(parent, tagName);
  if (!el) return undefined;
  const val = el.getAttribute("val");
  if (val === "0" || val === "false") return false;
  return true;
}

function containsKhmerText(text: string): boolean {
  return /[\u1780-\u17FF\u19E0-\u19FF]/.test(text);
}

function parseStylesFontLookup(stylesXml: string): XSpreadsheetFont[] {
  const doc = parseXml(stylesXml);
  if (!doc) return [];
  const fontsEl = getByLocalName(doc, "fonts")[0];
  const cellXfsEl = getByLocalName(doc, "cellXfs")[0];
  if (!fontsEl || !cellXfsEl) return [];

  const fonts: XSpreadsheetFont[] = getByLocalName(fontsEl, "font").map((fontEl) => {
    const out: XSpreadsheetFont = {};
    const nameEl = firstChildLocal(fontEl, "name");
    const rawName = nameEl?.getAttribute("val");
    if (rawName && !isThemeFontToken(rawName)) {
      const resolved = resolveFontAlias(rawName);
      if (resolved) out.name = resolved;
    }
    const szEl = firstChildLocal(fontEl, "sz");
    if (szEl) {
      const n = Number(szEl.getAttribute("val"));
      if (Number.isFinite(n) && n > 0) out.size = n;
    }
    const bold = parseBoolTag(fontEl, "b");
    if (bold) out.bold = true;
    const italic = parseBoolTag(fontEl, "i");
    if (italic) out.italic = true;
    return out;
  });

  const xfs: XSpreadsheetFont[] = [];
  for (const xfEl of getByLocalName(cellXfsEl, "xf")) {
    const fontId = parseInt(xfEl.getAttribute("fontId") ?? "0", 10);
    if (!Number.isFinite(fontId) || fontId <= 0 || fontId >= fonts.length) {
      xfs.push({});
      continue;
    }
    xfs.push(fonts[fontId]);
  }
  return xfs;
}

function isCustomFontObj(f: XSpreadsheetFont | undefined): boolean {
  return Boolean(f && (f.name || f.size || f.bold || f.italic));
}

function fontStyleKey(f: XSpreadsheetFont): string {
  return `${f.name ?? ""}|${f.size ?? ""}|${f.bold ? 1 : 0}|${f.italic ? 1 : 0}`;
}

function extractDrawingAnchors(drawingDoc: Document): Element[] {
  const root = drawingDoc.documentElement;
  if (!root) return [];
  const anchors: Element[] = [];
  const isAnchorTag = (el: Element): boolean => {
    const ln = el.localName || el.tagName.split(":").pop() || "";
    return ln === "twoCellAnchor" || ln === "oneCellAnchor" || ln === "absoluteAnchor";
  };
  for (let i = 0; i < root.children.length; i++) {
    const child = root.children[i];
    const ln = child.localName || child.tagName.split(":").pop() || "";
    if (isAnchorTag(child)) {
      anchors.push(child);
    } else if (ln === "AlternateContent") {
      // Unwrap ONLY <mc:Choice> (if it holds a valid anchor), else <mc:Fallback> — never both
      const choice = firstChildLocal(child, "Choice");
      const choiceAnchors: Element[] = [];
      if (choice) {
        for (let j = 0; j < choice.children.length; j++) {
          if (isAnchorTag(choice.children[j])) choiceAnchors.push(choice.children[j]);
        }
      }
      if (choiceAnchors.length > 0) {
        anchors.push(...choiceAnchors);
      } else {
        const fallback = firstChildLocal(child, "Fallback");
        if (fallback) {
          for (let j = 0; j < fallback.children.length; j++) {
            if (isAnchorTag(fallback.children[j])) anchors.push(fallback.children[j]);
          }
        }
      }
    }
  }
  return anchors;
}

const STREAM_CELL_TAG_RE = /<c(?=\s)([^>]*?)(\/?>)/g;
const STREAM_ATTR_R_RE = /\br="([A-Za-z]+\d+)"/;
const STREAM_ATTR_S_RE = /\bs="(\d+)"/;

// ============================================================================
// Import from OOXML `.xlsx`
// ============================================================================

export async function extractAssetsFromXlsxBuffer(
  buffer: ArrayBuffer,
  wb: XLSX.WorkBook,
  sheets: XSpreadsheetData,
): Promise<{ sheets: XSpreadsheetData; assets: WorkbookAssets; warnings: string[] }> {
  const assets = createEmptyWorkbookAssets();
  const warnings: string[] = [];
  const totalBytesRef = { value: 0 };
  const mediaPathToId = new Map<string, string>();

  let cfb: CfbContainer;
  try {
    cfb = XLSX.CFB.read(new Uint8Array(buffer), { type: "array" });
  } catch {
    return { sheets, assets, warnings };
  }

  // 0. Parse /xl/styles.xml for cell font names/sizes/bold/italic
  const stylesXmlText = readCfbText(cfb, "/xl/styles.xml");
  const xfFonts = stylesXmlText ? parseStylesFontLookup(stylesXmlText) : [];
  const hasAnyXfFont = xfFonts.some(isCustomFontObj);

  // 1. Resolve sheetName -> sheetXmlPath via /xl/workbook.xml + /xl/_rels/workbook.xml.rels
  const sheetPathByName = new Map<string, string>();
  const wbRels = parseRelsMap(cfb, "/xl/_rels/workbook.xml.rels");
  const wbXmlText = readCfbText(cfb, "/xl/workbook.xml");
  if (wbXmlText) {
    const wbDoc = parseXml(wbXmlText);
    if (wbDoc) {
      for (const sheetEl of getByLocalName(wbDoc, "sheet")) {
        const name = sheetEl.getAttribute("name");
        const rid = getAttrLocal(sheetEl, "id");
        if (name && rid && wbRels.has(rid)) {
          const target = wbRels.get(rid)!.target;
          const resolved = resolveRelTarget("/xl", target);
          if (resolved) sheetPathByName.set(name, resolved);
        }
      }
    }
  }

  // 2. Parse Excel 365 richData in-cell images (vm -> rv -> media)
  const vmToAssetId = new Map<number, string>();
  const metadataXml = readCfbText(cfb, "/xl/metadata.xml");
  const rdrichXml = readCfbText(cfb, "/xl/richData/rdrichvalue.xml");
  const rvRelXml = readCfbText(cfb, "/xl/richData/richValueRel.xml");
  const rvRels = parseRelsMap(cfb, "/xl/richData/_rels/richValueRel.xml.rels");

  if (metadataXml && rdrichXml && rvRelXml) {
    const relTargets: string[] = [];
    const rvRelDoc = parseXml(rvRelXml);
    if (rvRelDoc) {
      for (const relEl of getByLocalName(rvRelDoc, "rel")) {
        const rid = getAttrLocal(relEl, "id");
        if (rid && rvRels.has(rid)) {
          const resolved = resolveRelTarget("/xl/richData", rvRels.get(rid)!.target);
          if (resolved) relTargets.push(resolved);
        }
      }
    }

    const rvToAssetId: Array<string | null> = [];
    const rdrichDoc = parseXml(rdrichXml);
    if (rdrichDoc) {
      for (const rv of getByLocalName(rdrichDoc, "rv")) {
        const vEls = getByLocalName(rv, "v");
        // First <v> is local image relationship index in Excel's _localImage schema
        const idx = vEls.length > 0 ? parseInt(vEls[0].textContent ?? "-1", 10) : -1;
        const target = idx >= 0 && idx < relTargets.length ? relTargets[idx] : null;
        if (target) {
          rvToAssetId.push(
            registerMediaFromCfb(cfb, target, assets, totalBytesRef, warnings, mediaPathToId),
          );
        } else {
          rvToAssetId.push(null);
        }
      }
    }

    const metaDoc = parseXml(metadataXml);
    if (metaDoc) {
      const futureMeta = getByLocalName(metaDoc, "futureMetadata")[0];
      const valueMeta = getByLocalName(metaDoc, "valueMetadata")[0];
      const futureBks = futureMeta ? getByLocalName(futureMeta, "bk") : [];
      const valueBks = valueMeta ? getByLocalName(valueMeta, "bk") : [];
      valueBks.forEach((bk, bkIdx) => {
        const rc = getByLocalName(bk, "rc")[0];
        const futureIdx = rc ? parseInt(rc.getAttribute("v") ?? String(bkIdx), 10) : bkIdx;
        const targetFutureBk = futureBks[futureIdx] ?? futureBks[bkIdx];
        const rvb = targetFutureBk
          ? getByLocalName(targetFutureBk, "rvb")[0]
          : getByLocalName(bk, "rvb")[0];
        const rvIdx = rvb ? parseInt(rvb.getAttribute("i") ?? "-1", 10) : futureIdx;
        const assetId = rvIdx >= 0 && rvIdx < rvToAssetId.length ? rvToAssetId[rvIdx] : null;
        if (assetId) {
          vmToAssetId.set(bkIdx + 1, assetId);
        }
      });
    }
  }

  // 3. Parse WPS / LibreOffice xl/cellimages.xml (DISPIMG)
  const dispImgToAssetId = new Map<string, string>();
  const cellImagesXml = readCfbText(cfb, "/xl/cellimages.xml");
  const cellImagesRels = parseRelsMap(cfb, "/xl/_rels/cellimages.xml.rels");
  if (cellImagesXml) {
    const ciDoc = parseXml(cellImagesXml);
    if (ciDoc) {
      for (const ci of getByLocalName(ciDoc, "cellImage")) {
        const cNvPr = getByLocalName(ci, "cNvPr")[0];
        const name = cNvPr?.getAttribute("name");
        const blip = getByLocalName(ci, "blip")[0];
        const rid = blip ? getAttrLocal(blip, "embed") : null;
        if (name && rid && cellImagesRels.has(rid)) {
          const resolved = resolveRelTarget("/xl", cellImagesRels.get(rid)!.target);
          if (resolved) {
            const assetId = registerMediaFromCfb(
              cfb,
              resolved,
              assets,
              totalBytesRef,
              warnings,
              mediaPathToId,
            );
            if (assetId) dispImgToAssetId.set(name, assetId);
          }
        }
      }
    }
  }

  // 4. Process each sheet for in-cell images (vm / DISPIMG) and floating drawings (xdr:pic, xdr:sp)
  const nextSheets = sheets.map((sheet, sheetIdx) => {
    const sheetName = sheet.name;
    const sheetXmlPath =
      sheetPathByName.get(sheetName) ?? `/xl/worksheets/sheet${sheetIdx + 1}.xml`;
    let nextRows = sheet.rows;
    let mutatedSheet = false;
    const clonedRows = new Set<number>();

    const ensureCellRow = (r: number) => {
      if (!mutatedSheet) {
        nextRows = { ...sheet.rows };
        mutatedSheet = true;
      }
      if (!clonedRows.has(r)) {
        const prevRow = nextRows[r];
        nextRows[r] = { ...(prevRow || {}), cells: prevRow ? { ...prevRow.cells } : {} };
        clonedRows.add(r);
      }
      return nextRows[r].cells;
    };

    const sheetXml = readCfbText(cfb, sheetXmlPath);

    // 4a. Streaming scan for Excel 365 vm attribute & custom cell font style index
    let nextStyles: XSpreadsheetStyle[] | null = null;
    const styleKeyToIdx = new Map<string, number>();
    if (sheet.styles && sheet.styles.length > 0) {
      sheet.styles.forEach((st, idx) => {
        if (st?.font && isCustomFontObj(st.font)) {
          styleKeyToIdx.set(fontStyleKey(st.font), idx);
        }
      });
    }

    if (hasAnyXfFont && sheetXml && sheetXml.includes('s="')) {
      STREAM_CELL_TAG_RE.lastIndex = 0;
      let m: RegExpExecArray | null;
      while ((m = STREAM_CELL_TAG_RE.exec(sheetXml)) !== null) {
        const rawAttrs = m[1];
        const sMatch = STREAM_ATTR_S_RE.exec(rawAttrs);
        if (!sMatch) continue;
        const xfIdx = parseInt(sMatch[1], 10);
        const font = xfFonts[xfIdx];
        if (!isCustomFontObj(font)) continue;
        const rMatch = STREAM_ATTR_R_RE.exec(rawAttrs);
        if (!rMatch) continue;
        try {
          const { r, c } = XLSX.utils.decode_cell(rMatch[1]);
          const existingRow = (mutatedSheet ? nextRows : sheet.rows)?.[r];
          const existingCell = existingRow?.cells?.[c];
          if (!existingCell) continue; // skip unpopulated blank styled cells
          const key = fontStyleKey(font);
          let styleIdx = styleKeyToIdx.get(key);
          if (styleIdx === undefined) {
            if (!nextStyles) nextStyles = sheet.styles ? [...sheet.styles] : [];
            styleIdx = nextStyles.length;
            nextStyles.push({ font: { ...font } });
            styleKeyToIdx.set(key, styleIdx);
          }
          const nextCells = ensureCellRow(r);
          nextCells[c] = { ...nextCells[c], style: styleIdx };
        } catch {
          // ignore invalid ref
        }
      }
    }

    if (vmToAssetId.size > 0 && sheetXml && sheetXml.includes("vm=")) {
      const sheetDoc = parseXml(sheetXml);
      if (sheetDoc) {
        for (const cEl of getByLocalName(sheetDoc, "c")) {
          const vmAttr = cEl.getAttribute("vm");
          const ref = cEl.getAttribute("r");
          if (!vmAttr || !ref) continue;
          const vmNum = parseInt(vmAttr, 10);
          const assetId = vmToAssetId.get(vmNum);
          if (!assetId) continue;
          try {
            const { r, c } = XLSX.utils.decode_cell(ref);
            const nextCells = ensureCellRow(r);
            nextCells[c] = {
              ...(nextCells[c] || {}),
              text: "",
              value: "",
              formula: undefined,
              image: {
                assetId,
                fit: "contain",
                altText: assets.media[assetId]?.altText,
              },
            };
          } catch {
            // ignore invalid ref
          }
        }
      }
    }

    // 4b. WPS DISPIMG formulas (check raw wb.Sheets[name][addr]?.f before grid sanitization)
    if (dispImgToAssetId.size > 0) {
      const ws = wb.Sheets[sheetName];
      if (ws) {
        for (const addr of Object.keys(ws)) {
          if (addr.startsWith("!")) continue;
          const f = ws[addr]?.f;
          if (!f || typeof f !== "string") continue;
          const m = /DISPIMG\s*\(\s*"([^"]+)"/i.exec(f);
          if (!m) continue;
          const assetId = dispImgToAssetId.get(m[1]);
          if (!assetId) continue;
          try {
            const { r, c } = XLSX.utils.decode_cell(addr);
            const nextCells = ensureCellRow(r);
            nextCells[c] = {
              ...(nextCells[c] || {}),
              text: "",
              value: "",
              formula: undefined,
              image: {
                assetId,
                fit: "contain",
                altText: assets.media[assetId]?.altText,
              },
            };
          } catch {
            // ignore
          }
        }
      }
    }

    // 4c. Floating drawings (xdr:pic + xdr:sp textboxes)
    const sheetDir = sheetXmlPath.slice(0, sheetXmlPath.lastIndexOf("/"));
    const sheetFile = sheetXmlPath.slice(sheetXmlPath.lastIndexOf("/") + 1);
    const sheetRels = parseRelsMap(cfb, `${sheetDir}/_rels/${sheetFile}.rels`);
    const overlays: SheetOverlayObject[] = [];

    for (const rel of sheetRels.values()) {
      if (!rel.type.includes("/drawing")) continue;
      const drawingPath = resolveRelTarget(sheetDir, rel.target);
      if (!drawingPath) continue;
      const drawingXml = readCfbText(cfb, drawingPath);
      if (!drawingXml) continue;
      const drawingDoc = parseXml(drawingXml);
      if (!drawingDoc) continue;

      const drawingDir = drawingPath.slice(0, drawingPath.lastIndexOf("/"));
      const drawingFile = drawingPath.slice(drawingPath.lastIndexOf("/") + 1);
      const drawingRels = parseRelsMap(cfb, `${drawingDir}/_rels/${drawingFile}.rels`);

      const anchors = extractDrawingAnchors(drawingDoc);

      anchors.forEach((anchor, aIdx) => {
        const anchorTag = anchor.localName || anchor.tagName.split(":").pop() || "";
        let from: AnchorPoint;
        if (anchorTag === "absoluteAnchor") {
          const posEl = firstChildLocal(anchor, "pos");
          from = {
            col: 0,
            row: 0,
            colOffPx: emuToPx(posEl?.getAttribute("x")),
            rowOffPx: emuToPx(posEl?.getAttribute("y")),
          };
        } else {
          const fromEl = firstChildLocal(anchor, "from");
          if (!fromEl) return;
          from = parseAnchorPoint(fromEl);
        }

        let widthPx = 180;
        let heightPx = 120;
        const toEl = firstChildLocal(anchor, "to");
        const extEl = firstChildLocal(anchor, "ext");
        if (toEl) {
          const to = parseAnchorPoint(toEl);
          const span = spanPx(sheet, from, to.col, to.colOffPx, to.row, to.rowOffPx);
          widthPx = span.widthPx;
          heightPx = span.heightPx;
        } else if (extEl) {
          widthPx = Math.max(24, emuToPx(extEl.getAttribute("cx")));
          heightPx = Math.max(24, emuToPx(extEl.getAttribute("cy")));
        }

        const picEl = firstChildLocal(anchor, "pic");
        if (picEl) {
          const blip = getByLocalName(picEl, "blip")[0];
          const rid = blip ? getAttrLocal(blip, "embed") : null;
          if (!rid || !drawingRels.has(rid)) return;
          const mediaPath = resolveRelTarget(drawingDir, drawingRels.get(rid)!.target);
          if (!mediaPath) return;
          const assetId = registerMediaFromCfb(
            cfb,
            mediaPath,
            assets,
            totalBytesRef,
            warnings,
            mediaPathToId,
          );
          if (!assetId) return;
          const cNvPr = getByLocalName(picEl, "cNvPr")[0];
          const altText = cNvPr?.getAttribute("descr") || cNvPr?.getAttribute("name") || "Image";
          const imgObj: FloatingImageObject = {
            id: `ov_img_${sheetIdx}_${aIdx}_${overlays.length}`,
            kind: "image",
            sheetName,
            assetId,
            from,
            widthPx,
            heightPx,
            altText,
            zIndex: overlays.length + 1,
          };
          overlays.push(imgObj);
          return;
        }

        const spEl = firstChildLocal(anchor, "sp");
        if (spEl) {
          const cNvSpPr = getByLocalName(spEl, "cNvSpPr")[0];
          const txBody = firstChildLocal(spEl, "txBody");
          const isTextbox = cNvSpPr?.getAttribute("txBox") === "1" || Boolean(txBody);
          if (!isTextbox || !txBody) return;

          const paragraphs = getByLocalName(txBody, "p").map((p) =>
            getByLocalName(p, "t")
              .map((t) => t.textContent ?? "")
              .join(""),
          );
          const text = paragraphs.join("\n");

          const spPr = firstChildLocal(spEl, "spPr");
          const solidFill = spPr ? firstChildLocal(spPr, "solidFill") : null;
          const srgb = solidFill
            ? firstChildLocal(solidFill, "srgbClr")?.getAttribute("val")
            : null;

          const lnEl = spPr ? firstChildLocal(spPr, "ln") : null;
          const lnFill = lnEl ? firstChildLocal(lnEl, "solidFill") : null;
          const lnColor = lnFill ? firstChildLocal(lnFill, "srgbClr")?.getAttribute("val") : null;

          // Extract textbox font family (<a:cs> preferred for Khmer text/aliases, ignore +mn-/+mj-)
          let tbFontFamily: string | undefined;
          const rPr = getByLocalName(txBody, "rPr")[0] ?? getByLocalName(txBody, "defRPr")[0];
          if (rPr) {
            const csType = firstChildLocal(rPr, "cs")?.getAttribute("typeface");
            const latinType = firstChildLocal(rPr, "latin")?.getAttribute("typeface");
            const validCs = csType && !isThemeFontToken(csType) ? csType : null;
            const validLatin = latinType && !isThemeFontToken(latinType) ? latinType : null;
            const chosen =
              containsKhmerText(text) && validCs
                ? validCs
                : validCs && /khmer/i.test(validCs)
                  ? validCs
                  : (validLatin ?? validCs);
            if (chosen) {
              const resolved = resolveFontAlias(chosen);
              if (resolved) tbFontFamily = resolved;
            }
          }

          const boxObj: TextboxObject = {
            id: `ov_tb_${sheetIdx}_${aIdx}_${overlays.length}`,
            kind: "textbox",
            sheetName,
            from,
            widthPx,
            heightPx,
            text,
            style: {
              ...DEFAULT_TEXTBOX_STYLE,
              bgColor: srgb ? `#${srgb}` : DEFAULT_TEXTBOX_STYLE.bgColor,
              borderColor: lnColor ? `#${lnColor}` : DEFAULT_TEXTBOX_STYLE.borderColor,
              ...(tbFontFamily ? { fontFamily: tbFontFamily } : {}),
            },
            zIndex: overlays.length + 1,
          };
          overlays.push(boxObj);
        }
      });
    }

    if (overlays.length > 0) {
      assets.overlaysBySheet[sheetName] = overlays;
    }

    if (mutatedSheet || nextStyles) {
      return {
        ...sheet,
        ...(mutatedSheet ? { rows: nextRows } : {}),
        ...(nextStyles ? { styles: nextStyles } : {}),
      };
    }
    return sheet;
  });

  const expandedSheets = ensureSheetDimensions(nextSheets, assets);
  return { sheets: expandedSheets, assets, warnings };
}

// ============================================================================
// Export into OOXML `.xlsx`
// ============================================================================

function hexToRgb6(color: string, fallback = "FFFFFF"): string {
  const m = /^#?([0-9a-fA-F]{6})$/.exec(color.trim());
  return m ? m[1].toUpperCase() : fallback;
}

function buildDrawingXml(
  overlays: ReadonlyArray<SheetOverlayObject>,
  assetIdToRid: ReadonlyMap<string, string>,
): string {
  const items = overlays
    .map((item, idx) => {
      const idNum = idx + 2;
      const fromXml = `<xdr:from><xdr:col>${item.from.col}</xdr:col><xdr:colOff>${pxToEmu(item.from.colOffPx)}</xdr:colOff><xdr:row>${item.from.row}</xdr:row><xdr:rowOff>${pxToEmu(item.from.rowOffPx)}</xdr:rowOff></xdr:from>`;
      const extXml = `<xdr:ext cx="${pxToEmu(item.widthPx)}" cy="${pxToEmu(item.heightPx)}"/>`;

      if (item.kind === "image") {
        const rid = assetIdToRid.get(item.assetId);
        if (!rid) return "";
        return `<xdr:oneCellAnchor>${fromXml}${extXml}<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${idNum}" name="${escapeXml(item.altText || `Image ${idx + 1}`)}" descr="${escapeXml(item.altText || "")}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${pxToEmu(item.widthPx)}" cy="${pxToEmu(item.heightPx)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>`;
      }

      const bgHex = hexToRgb6(item.style.bgColor, "FFFFFF");
      const borderHex = hexToRgb6(item.style.borderColor, "D4D4D8");
      const textHex = hexToRgb6(item.style.textColor, "27272A");
      const fontSz = Math.round(item.style.fontSizePx * 75); // px -> hundredths of pt (approx)
      const bold = item.style.fontWeight >= 600 ? ` b="1"` : "";
      const alignMap: Record<string, string> = { left: "l", center: "ctr", right: "r" };
      const algn = alignMap[item.style.textAlign] || "l";
      const safeFont = item.style.fontFamily ? sanitizeFontFamily(item.style.fontFamily) : "";
      const fontRunXml = safeFont
        ? `<a:latin typeface="${escapeXml(safeFont)}"/><a:cs typeface="${escapeXml(safeFont)}"/>`
        : "";
      const paragraphs = item.text
        .split("\n")
        .map(
          (line) =>
            `<a:p><a:pPr algn="${algn}"/><a:r><a:rPr lang="en-US" sz="${fontSz}"${bold}><a:solidFill><a:srgbClr val="${textHex}"/></a:solidFill>${fontRunXml}</a:rPr><a:t>${escapeXml(line)}</a:t></a:r></a:p>`,
        )
        .join("");

      return `<xdr:oneCellAnchor>${fromXml}${extXml}<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${idNum}" name="Textbox ${idx + 1}"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${pxToEmu(item.widthPx)}" cy="${pxToEmu(item.heightPx)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${bgHex}"/></a:solidFill><a:ln w="${Math.round(item.style.borderWidth * 9525)}"><a:solidFill><a:srgbClr val="${borderHex}"/></a:solidFill></a:ln></xdr:spPr><xdr:txBody><a:bodyPr wrap="square" rtlCol="0"/><a:lstStyle/>${paragraphs}</xdr:txBody></xdr:sp><xdr:clientData/></xdr:oneCellAnchor>`;
    })
    .join("");

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${items}</xdr:wsDr>`;
}

function appendRelsEntries(xmlText: string | null, newEntries: ReadonlyArray<string>): string {
  if (newEntries.length === 0 && xmlText) return xmlText;
  const base =
    xmlText ??
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;
  return base.replace("</Relationships>", `${newEntries.join("")}</Relationships>`);
}

function ensureWorksheetNsR(xml: string): string {
  if (xml.includes("xmlns:r=")) return xml;
  return xml.replace(
    "<worksheet ",
    `<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" `,
  );
}

/**
 * Inserts `<drawing r:id="..."/>` in strict OOXML schema order:
 * after mergeCells / pageMargins / pageSetup, before extLst / closing worksheet.
 */
function insertDrawingElement(xml: string, rid: string): string {
  const tag = `<drawing r:id="${rid}"/>`;
  const extIdx = xml.indexOf("<extLst");
  if (extIdx !== -1) {
    return xml.slice(0, extIdx) + tag + xml.slice(extIdx);
  }
  return xml.replace("</worksheet>", `${tag}</worksheet>`);
}

const CELL_OPEN_TAG_RE = /<c(?=\s)([^>]*?)(\/?>)/g;
const CELL_REF_ATTR_RE = /\br="([^"]+)"/;
const CELL_TYPE_ATTR_RE = /\bt="[^"]*"/;
const CELL_VM_ATTR_RE = /\bvm="[^"]*"/;
const ROW_ELEMENT_RE = /(<row(?=\s)[^>]*?\br="(\d+)"[^>]*?)(\/>|>([\s\S]*?)<\/row>)/g;
const CELL_REF_ROW_RE = /(\d+)$/;

/**
 * Single-pass patcher setting `t="e" vm="N"` on matching `<c r="...">` tags in
 * worksheet XML (strictly matching `<c(?=\s)` so `<col>`/`<cols>` are never
 * touched, preserving self-closing `/>` vs opening `>` endings), and inserting
 * `<c>` + `<row>` elements for empty/missing cells (e.g. image-only cells).
 */
function patchSheetCellVms(xml: string, vmByCellRef: ReadonlyMap<string, number>): string {
  if (vmByCellRef.size === 0) return xml;

  const patchedRefs = new Set<string>();
  CELL_OPEN_TAG_RE.lastIndex = 0;
  let out = xml.replace(CELL_OPEN_TAG_RE, (match, rawAttrs: string, ending: string) => {
    const refMatch = CELL_REF_ATTR_RE.exec(rawAttrs);
    if (!refMatch) return match;
    const ref = refMatch[1];
    const vm = vmByCellRef.get(ref);
    if (vm === undefined) return match;

    patchedRefs.add(ref);
    let attrs = rawAttrs.trimEnd();
    if (CELL_TYPE_ATTR_RE.test(attrs)) {
      attrs = attrs.replace(CELL_TYPE_ATTR_RE, 't="e"');
    } else {
      attrs += ' t="e"';
    }
    if (CELL_VM_ATTR_RE.test(attrs)) {
      attrs = attrs.replace(CELL_VM_ATTR_RE, `vm="${vm}"`);
    } else {
      attrs += ` vm="${vm}"`;
    }
    return `<c${attrs}${ending}`;
  });

  if (patchedRefs.size < vmByCellRef.size) {
    const missingByRow = new Map<number, string[]>();
    for (const [ref, vm] of vmByCellRef.entries()) {
      if (patchedRefs.has(ref)) continue;
      const rowMatch = CELL_REF_ROW_RE.exec(ref);
      if (!rowMatch) continue;
      const rowIdx1Based = parseInt(rowMatch[1], 10);
      const list = missingByRow.get(rowIdx1Based) ?? [];
      list.push(`<c r="${ref}" t="e" vm="${vm}"><v>#VALUE!</v></c>`);
      missingByRow.set(rowIdx1Based, list);
    }

    if (missingByRow.size > 0) {
      const patchedRows = new Set<number>();
      ROW_ELEMENT_RE.lastIndex = 0;
      out = out.replace(
        ROW_ELEMENT_RE,
        (match, openPart: string, rowNumStr: string, tail: string, inner?: string) => {
          const rowNum = parseInt(rowNumStr, 10);
          const cellsToInsert = missingByRow.get(rowNum);
          if (!cellsToInsert) return match;
          patchedRows.add(rowNum);
          if (tail === "/>") {
            return `${openPart}>${cellsToInsert.join("")}</row>`;
          }
          return `${openPart}>${inner ?? ""}${cellsToInsert.join("")}</row>`;
        },
      );

      const newRowsXml: Array<{ rowNum: number; xml: string }> = [];
      for (const [rowNum, cellsToInsert] of missingByRow.entries()) {
        if (patchedRows.has(rowNum)) continue;
        newRowsXml.push({ rowNum, xml: `<row r="${rowNum}">${cellsToInsert.join("")}</row>` });
      }
      if (newRowsXml.length > 0) {
        newRowsXml.sort((a, b) => a.rowNum - b.rowNum);
        out = out.replace("</sheetData>", `${newRowsXml.map((r) => r.xml).join("")}</sheetData>`);
      }
    }
  }

  return out;
}

function patchContentTypes(
  xml: string,
  exts: ReadonlySet<ImageExt>,
  overrides: ReadonlyArray<{ partName: string; contentType: string }>,
): string {
  let out = xml;
  for (const ext of exts) {
    if (!out.includes(`Extension="${ext}"`)) {
      const mime = ext === "jpeg" ? "image/jpeg" : `image/${ext}`;
      out = out.replace("</Types>", `<Default Extension="${ext}" ContentType="${mime}"/></Types>`);
    }
  }
  for (const ov of overrides) {
    if (!out.includes(`PartName="${ov.partName}"`)) {
      out = out.replace(
        "</Types>",
        `<Override PartName="${ov.partName}" ContentType="${ov.contentType}"/></Types>`,
      );
    }
  }
  return out;
}

function appendCellFontStyles(
  existingStylesXml: string | null,
  fonts: ReadonlyArray<XSpreadsheetFont>,
): { stylesXml: string; fontToXfIdx: Map<string, number>; created: boolean } {
  let xml = existingStylesXml;
  let created = false;
  if (!xml) {
    created = true;
    xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>`;
  }

  const fontMatch = /<fonts([^>]*)>([\s\S]*?)<\/fonts>/.exec(xml);
  const xfMatch = /<cellXfs([^>]*)>([\s\S]*?)<\/cellXfs>/.exec(xml);
  const fontToXfIdx = new Map<string, number>();
  if (!fontMatch || !xfMatch) {
    return { stylesXml: xml, fontToXfIdx, created };
  }

  const existingFontCount = parseInt(/\bcount="(\d+)"/.exec(fontMatch[1])?.[1] ?? "0", 10);
  const existingXfCount = parseInt(/\bcount="(\d+)"/.exec(xfMatch[1])?.[1] ?? "0", 10);

  const newFontsXml: string[] = [];
  const newXfsXml: string[] = [];
  let nextFontId = existingFontCount;
  let nextXfIdx = existingXfCount;

  for (const f of fonts) {
    const key = fontStyleKey(f);
    if (fontToXfIdx.has(key)) continue;
    const safeName = f.name ? sanitizeFontFamily(f.name) : "";
    const parts: string[] = [];
    if (f.bold) parts.push("<b/>");
    if (f.italic) parts.push("<i/>");
    parts.push(`<sz val="${f.size && f.size > 0 ? f.size : 11}"/>`);
    parts.push(`<name val="${escapeXml(safeName || "Calibri")}"/>`);
    newFontsXml.push(`<font>${parts.join("")}</font>`);
    newXfsXml.push(
      `<xf numFmtId="0" fontId="${nextFontId}" fillId="0" borderId="0" xfId="0" applyFont="1"/>`,
    );
    fontToXfIdx.set(key, nextXfIdx);
    nextFontId++;
    nextXfIdx++;
  }

  if (newFontsXml.length > 0) {
    xml = xml.replace(/<fonts([^>]*)>([\s\S]*?)<\/fonts>/, (_m, attrs: string, inner: string) => {
      const nextAttrs = /\bcount="\d+"/.test(attrs)
        ? attrs.replace(/\bcount="\d+"/, `count="${nextFontId}"`)
        : `${attrs} count="${nextFontId}"`;
      return `<fonts${nextAttrs}>${inner}${newFontsXml.join("")}</fonts>`;
    });
    xml = xml.replace(
      /<cellXfs([^>]*)>([\s\S]*?)<\/cellXfs>/,
      (_m, attrs: string, inner: string) => {
        const nextAttrs = /\bcount="\d+"/.test(attrs)
          ? attrs.replace(/\bcount="\d+"/, `count="${nextXfIdx}"`)
          : `${attrs} count="${nextXfIdx}"`;
        return `<cellXfs${nextAttrs}>${inner}${newXfsXml.join("")}</cellXfs>`;
      },
    );
  }

  return { stylesXml: xml, fontToXfIdx, created };
}

function patchSheetCellStyles(xml: string, styleByCellRef: ReadonlyMap<string, number>): string {
  if (styleByCellRef.size === 0) return xml;
  CELL_OPEN_TAG_RE.lastIndex = 0;
  return xml.replace(CELL_OPEN_TAG_RE, (match, rawAttrs: string, ending: string) => {
    const refMatch = CELL_REF_ATTR_RE.exec(rawAttrs);
    if (!refMatch) return match;
    const xfIdx = styleByCellRef.get(refMatch[1]);
    if (xfIdx === undefined) return match;
    let attrs = rawAttrs.trimEnd();
    if (/\bs="[^"]*"/.test(attrs)) {
      attrs = attrs.replace(/\bs="[^"]*"/, `s="${xfIdx}"`);
    } else {
      attrs += ` s="${xfIdx}"`;
    }
    return `<c${attrs}${ending}`;
  });
}

export function injectAssetsIntoXlsxBuffer(
  xlsxBytes: Uint8Array,
  sheets: XSpreadsheetData,
  assets: WorkbookAssets,
): Uint8Array {
  const hasOverlays = Object.values(assets.overlaysBySheet).some((list) => list.length > 0);
  const hasFonts = hasCustomCellFonts(sheets);
  const inCellEntries: Array<{ sheetIdx: number; row: number; col: number; assetId: string }> = [];

  sheets.forEach((sheet, sheetIdx) => {
    for (const rKey of Object.keys(sheet.rows || {})) {
      const r = parseInt(rKey, 10);
      if (Number.isNaN(r)) continue;
      const row = sheet.rows[r];
      if (!row?.cells) continue;
      for (const cKey of Object.keys(row.cells)) {
        const c = parseInt(cKey, 10);
        if (Number.isNaN(c)) continue;
        const img = row.cells[c]?.image;
        if (img?.assetId && assets.media[img.assetId]) {
          inCellEntries.push({ sheetIdx, row: r, col: c, assetId: img.assetId });
        }
      }
    }
  });

  if (!hasOverlays && inCellEntries.length === 0 && !hasFonts) {
    return xlsxBytes;
  }

  const cfb = XLSX.CFB.read(xlsxBytes, { type: "array" });
  const usedExts = new Set<ImageExt>();
  const overrides: Array<{ partName: string; contentType: string }> = [];
  const assetIdToMediaName = new Map<string, string>();
  let mediaCounter = 1;

  const ensureMediaInCfb = (assetId: string): string | null => {
    const existing = assetIdToMediaName.get(assetId);
    if (existing) return existing;
    const asset = assets.media[assetId];
    if (!asset) return null;
    const name = `image${mediaCounter++}.${asset.ext}`;
    usedExts.add(asset.ext);
    XLSX.CFB.utils.cfb_add(cfb, `/xl/media/${name}`, asset.bytes);
    assetIdToMediaName.set(assetId, name);
    return name;
  };

  // Resolve sheetXmlPath per sheet
  const sheetPaths: string[] = [];
  const wbRels = parseRelsMap(cfb, "/xl/_rels/workbook.xml.rels");
  const wbXmlText = readCfbText(cfb, "/xl/workbook.xml");
  const sheetPathByName = new Map<string, string>();
  if (wbXmlText) {
    const wbDoc = parseXml(wbXmlText);
    if (wbDoc) {
      for (const sheetEl of getByLocalName(wbDoc, "sheet")) {
        const name = sheetEl.getAttribute("name");
        const rid = getAttrLocal(sheetEl, "id");
        if (name && rid && wbRels.has(rid)) {
          const resolved = resolveRelTarget("/xl", wbRels.get(rid)!.target);
          if (resolved) sheetPathByName.set(name, resolved);
        }
      }
    }
  }
  sheets.forEach((s, i) => {
    sheetPaths.push(sheetPathByName.get(s.name) ?? `/xl/worksheets/sheet${i + 1}.xml`);
  });

  // 1. Write floating images & textboxes per sheet
  let drawingCounter = 1;
  sheets.forEach((sheet, sheetIdx) => {
    const overlays = assets.overlaysBySheet[sheet.name];
    if (!overlays || overlays.length === 0) return;

    const drawingNum = drawingCounter++;
    const drawingPath = `/xl/drawings/drawing${drawingNum}.xml`;
    const drawingRelsPath = `/xl/drawings/_rels/drawing${drawingNum}.xml.rels`;
    const assetIdToRid = new Map<string, string>();
    const drawingRelEntries: string[] = [];
    let relIdx = 1;

    for (const item of overlays) {
      if (item.kind === "image" && !assetIdToRid.has(item.assetId)) {
        const mediaName = ensureMediaInCfb(item.assetId);
        if (mediaName) {
          const rid = `rId${relIdx++}`;
          assetIdToRid.set(item.assetId, rid);
          drawingRelEntries.push(
            `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${mediaName}"/>`,
          );
        }
      }
    }

    const drawingXml = buildDrawingXml(overlays, assetIdToRid);
    XLSX.CFB.utils.cfb_add(cfb, drawingPath, encoder.encode(drawingXml));
    if (drawingRelEntries.length > 0) {
      XLSX.CFB.utils.cfb_add(
        cfb,
        drawingRelsPath,
        encoder.encode(appendRelsEntries(null, drawingRelEntries)),
      );
    }
    overrides.push({
      partName: drawingPath,
      contentType: "application/vnd.openxmlformats-officedocument.drawing+xml",
    });

    const sheetPath = sheetPaths[sheetIdx];
    const sheetDir = sheetPath.slice(0, sheetPath.lastIndexOf("/"));
    const sheetFile = sheetPath.slice(sheetPath.lastIndexOf("/") + 1);
    const sheetRelsPath = `${sheetDir}/_rels/${sheetFile}.rels`;
    const existingSheetRels = readCfbText(cfb, sheetRelsPath);
    const sheetRelId = `rIdDrawing${drawingNum}`;
    const updatedSheetRels = appendRelsEntries(existingSheetRels, [
      `<Relationship Id="${sheetRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing${drawingNum}.xml"/>`,
    ]);
    XLSX.CFB.utils.cfb_add(cfb, sheetRelsPath, encoder.encode(updatedSheetRels));

    let sheetXml = readCfbText(cfb, sheetPath);
    if (sheetXml) {
      sheetXml = ensureWorksheetNsR(sheetXml);
      sheetXml = insertDrawingElement(sheetXml, sheetRelId);
      XLSX.CFB.utils.cfb_add(cfb, sheetPath, encoder.encode(sheetXml));
    }
  });

  // 2. Write Excel 365 richData + metadata.xml for in-cell images
  if (inCellEntries.length > 0) {
    const richMediaOrder: string[] = [];
    const assetIdToLocalIdx = new Map<string, number>();
    for (const entry of inCellEntries) {
      if (!assetIdToLocalIdx.has(entry.assetId)) {
        const mediaName = ensureMediaInCfb(entry.assetId);
        if (mediaName) {
          assetIdToLocalIdx.set(entry.assetId, richMediaOrder.length);
          richMediaOrder.push(mediaName);
        }
      }
    }

    const rvRelEntries = richMediaOrder
      .map(
        (m, i) =>
          `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${m}"/>`,
      )
      .join("");
    const richValueRelRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rvRelEntries}</Relationships>`;
    const richValueRel = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><richValueRels xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${richMediaOrder.map((_, i) => `<rel r:id="rId${i + 1}"/>`).join("")}</richValueRels>`;
    const rvStruct = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><rvStructures xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata" count="1"><s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/></s></rvStructures>`;
    const rvData = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><rvData xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata" count="${richMediaOrder.length}">${richMediaOrder.map((_, i) => `<rv s="0"><v>${i}</v></rv>`).join("")}</rvData>`;

    const bkXml = inCellEntries
      .map((_entry, bkIdx) => `<bk><rc t="1" v="${bkIdx}"/></bk>`)
      .join("");
    const metadataXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xlrd="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata"><metadataTypes count="1"><metadataType name="XLRICHVALUE" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1"/></metadataTypes><futureMetadata name="XLRICHVALUE" count="${inCellEntries.length}">${inCellEntries.map((entry) => `<bk><extLst><ext uri="{3E2802C4-A4D2-4D8B-9148-E3BE6C30E623}"><xlrd:rvb i="${assetIdToLocalIdx.get(entry.assetId) ?? 0}"/></ext></extLst></bk>`).join("")}</futureMetadata><valueMetadata count="${inCellEntries.length}">${bkXml}</valueMetadata></metadata>`;

    XLSX.CFB.utils.cfb_add(
      cfb,
      "/xl/richData/_rels/richValueRel.xml.rels",
      encoder.encode(richValueRelRels),
    );
    XLSX.CFB.utils.cfb_add(cfb, "/xl/richData/richValueRel.xml", encoder.encode(richValueRel));
    XLSX.CFB.utils.cfb_add(cfb, "/xl/richData/rdrichvaluestructure.xml", encoder.encode(rvStruct));
    XLSX.CFB.utils.cfb_add(cfb, "/xl/richData/rdrichvalue.xml", encoder.encode(rvData));
    XLSX.CFB.utils.cfb_add(cfb, "/xl/metadata.xml", encoder.encode(metadataXml));

    // Patch /xl/_rels/workbook.xml.rels
    const wbRelsRaw = readCfbText(cfb, "/xl/_rels/workbook.xml.rels");
    const newWbRels: string[] = [];
    if (!wbRelsRaw?.includes("metadata.xml")) {
      newWbRels.push(
        `<Relationship Id="rIdMetaWs" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/>`,
      );
    }
    if (!wbRelsRaw?.includes("rdrichvalue.xml")) {
      newWbRels.push(
        `<Relationship Id="rIdRdValWs" Type="http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue" Target="richData/rdrichvalue.xml"/>`,
      );
    }
    if (!wbRelsRaw?.includes("rdrichvaluestructure.xml")) {
      newWbRels.push(
        `<Relationship Id="rIdRdStructWs" Type="http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueStructure" Target="richData/rdrichvaluestructure.xml"/>`,
      );
    }
    if (!wbRelsRaw?.includes("richValueRel.xml")) {
      newWbRels.push(
        `<Relationship Id="rIdRvRelWs" Type="http://schemas.microsoft.com/office/2022/10/relationships/richValueRel" Target="richData/richValueRel.xml"/>`,
      );
    }
    XLSX.CFB.utils.cfb_add(
      cfb,
      "/xl/_rels/workbook.xml.rels",
      encoder.encode(appendRelsEntries(wbRelsRaw, newWbRels)),
    );

    overrides.push(
      {
        partName: "/xl/metadata.xml",
        contentType:
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml",
      },
      {
        partName: "/xl/richData/rdrichvalue.xml",
        contentType: "application/vnd.ms-excel.rdrichvalue+xml",
      },
      {
        partName: "/xl/richData/rdrichvaluestructure.xml",
        contentType: "application/vnd.ms-excel.rdrichvaluestructure+xml",
      },
      {
        partName: "/xl/richData/richValueRel.xml",
        contentType: "application/vnd.ms-excel.richvaluerel+xml",
      },
    );

    // Patch <c vm="N"> on each sheet (including empty image-only cells)
    const entriesBySheet = new Map<number, typeof inCellEntries>();
    inCellEntries.forEach((entry) => {
      const list = entriesBySheet.get(entry.sheetIdx) ?? [];
      list.push(entry);
      entriesBySheet.set(entry.sheetIdx, list);
    });
    let vmSeq = 1;
    for (const [sIdx, entries] of entriesBySheet.entries()) {
      const sheetPath = sheetPaths[sIdx];
      const sheetXml = readCfbText(cfb, sheetPath);
      if (!sheetXml) continue;
      const vmByCellRef = new Map<string, number>();
      for (const entry of entries) {
        const ref = XLSX.utils.encode_cell({ r: entry.row, c: entry.col });
        vmByCellRef.set(ref, vmSeq++);
      }
      const patchedXml = patchSheetCellVms(sheetXml, vmByCellRef);
      XLSX.CFB.utils.cfb_add(cfb, sheetPath, encoder.encode(patchedXml));
    }
  }

  // 2b. Inject custom cell fonts into /xl/styles.xml and patch <c s="..."/>
  if (hasFonts) {
    const uniqueFonts: XSpreadsheetFont[] = [];
    const seenFontKeys = new Set<string>();
    const cellStyleKeysBySheet = new Map<number, Map<string, string>>();

    sheets.forEach((sheet, sheetIdx) => {
      if (!Array.isArray(sheet.styles) || sheet.styles.length === 0) return;
      const map = new Map<string, string>();
      for (const rKey of Object.keys(sheet.rows || {})) {
        const r = parseInt(rKey, 10);
        if (Number.isNaN(r)) continue;
        const row = sheet.rows[r];
        if (!row?.cells) continue;
        for (const cKey of Object.keys(row.cells)) {
          const c = parseInt(cKey, 10);
          if (Number.isNaN(c)) continue;
          const cell = row.cells[c];
          if (cell?.style === undefined) continue;
          const st = sheet.styles[cell.style];
          if (!st?.font || !isCustomFontObj(st.font)) continue;
          const fKey = fontStyleKey(st.font);
          if (!seenFontKeys.has(fKey)) {
            seenFontKeys.add(fKey);
            uniqueFonts.push(st.font);
          }
          map.set(XLSX.utils.encode_cell({ r, c }), fKey);
        }
      }
      if (map.size > 0) cellStyleKeysBySheet.set(sheetIdx, map);
    });

    if (uniqueFonts.length > 0) {
      const existingStyles = readCfbText(cfb, "/xl/styles.xml");
      const { stylesXml, fontToXfIdx, created } = appendCellFontStyles(existingStyles, uniqueFonts);
      XLSX.CFB.utils.cfb_add(cfb, "/xl/styles.xml", encoder.encode(stylesXml));
      if (created) {
        const wbRelsRaw = readCfbText(cfb, "/xl/_rels/workbook.xml.rels");
        if (!wbRelsRaw?.includes("styles.xml")) {
          XLSX.CFB.utils.cfb_add(
            cfb,
            "/xl/_rels/workbook.xml.rels",
            encoder.encode(
              appendRelsEntries(wbRelsRaw, [
                `<Relationship Id="rIdStylesWs" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`,
              ]),
            ),
          );
        }
        overrides.push({
          partName: "/xl/styles.xml",
          contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml",
        });
      }

      for (const [sIdx, refToKey] of cellStyleKeysBySheet.entries()) {
        const sheetPath = sheetPaths[sIdx];
        const sheetXml = readCfbText(cfb, sheetPath);
        if (!sheetXml) continue;
        const styleByCellRef = new Map<string, number>();
        for (const [ref, fKey] of refToKey.entries()) {
          const xfIdx = fontToXfIdx.get(fKey);
          if (xfIdx !== undefined) styleByCellRef.set(ref, xfIdx);
        }
        if (styleByCellRef.size > 0) {
          XLSX.CFB.utils.cfb_add(
            cfb,
            sheetPath,
            encoder.encode(patchSheetCellStyles(sheetXml, styleByCellRef)),
          );
        }
      }
    }
  }

  // 3. Patch /[Content_Types].xml
  const ctXml = readCfbText(cfb, "/[Content_Types].xml");
  if (ctXml) {
    XLSX.CFB.utils.cfb_add(
      cfb,
      "/[Content_Types].xml",
      encoder.encode(patchContentTypes(ctXml, usedExts, overrides)),
    );
  }

  const out = XLSX.CFB.write(cfb, { fileType: "zip", type: "array", compression: true });
  return new Uint8Array(out as ArrayLike<number>);
}
