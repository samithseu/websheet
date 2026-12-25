import React, { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import { createPortal } from "react-dom";
import {
  AlignVerticalJustifyCenter,
  AlignVerticalJustifyEnd,
  AlignVerticalJustifyStart,
  ArrowDown,
  ArrowUp,
  ImageDown,
  Pencil,
  TextAlignCenter,
  TextAlignEnd,
  TextAlignJustify,
  TextAlignStart,
  Trash2,
} from "lucide-react";
import type { XSpreadsheetDataProxy } from "../types/spreadsheet";
import {
  normalizeTextboxAlign,
  normalizeTextboxVerticalAlign,
  type AnchorPoint,
  type FloatingImageObject,
  type SheetOverlayObject,
  type TextboxHorizontalAlign,
  type TextboxObject,
  type TextboxVerticalAlign,
  type WorkbookAssets,
} from "../types/workbookAssets";
import { FONT_CATALOG, ensureFontLoaded, formatCssFontFamily } from "../utils/fontRegistry";

export interface SheetOverlayLayerProps {
  portalContainer: HTMLElement | null;
  dataProxy: XSpreadsheetDataProxy | null;
  sheetName: string;
  assets: WorkbookAssets;
  selectedId: string | null;
  onSelectId: (id: string | null) => void;
  onUpdateOverlays: (sheetName: string, next: SheetOverlayObject[]) => void;
  onConvertImageToCell?: (obj: FloatingImageObject) => void;
  onAnnounce?: (message: string) => void;
  scrollSyncRef: React.MutableRefObject<((sx: number, sy: number) => void) | null>;
  layoutVersion: number;
}

const DEFAULT_COL_WIDTH = 100;
const DEFAULT_ROW_HEIGHT = 25;
const HEADER_COL_WIDTH = 60;
const HEADER_ROW_HEIGHT = 25;
const MIN_OVERLAY_W = 32;
const MIN_OVERLAY_H = 24;
const DOCK_OFFSET_Y = 44;

const V_ALIGN_TO_CSS: Record<TextboxVerticalAlign, React.CSSProperties["justifyContent"]> = {
  top: "flex-start",
  middle: "center",
  bottom: "flex-end",
};

const H_ALIGN_OPTIONS: ReadonlyArray<{
  value: TextboxHorizontalAlign;
  label: string;
  Icon: typeof TextAlignStart;
}> = [
  { value: "left", label: "Align left", Icon: TextAlignStart },
  { value: "center", label: "Align center", Icon: TextAlignCenter },
  { value: "right", label: "Align right", Icon: TextAlignEnd },
  { value: "justify", label: "Justify text", Icon: TextAlignJustify },
];

const V_ALIGN_OPTIONS: ReadonlyArray<{
  value: TextboxVerticalAlign;
  label: string;
  Icon: typeof AlignVerticalJustifyStart;
}> = [
  { value: "top", label: "Align top", Icon: AlignVerticalJustifyStart },
  { value: "middle", label: "Align middle", Icon: AlignVerticalJustifyCenter },
  { value: "bottom", label: "Align bottom", Icon: AlignVerticalJustifyEnd },
];

type ResizeHandle = "nw" | "n" | "ne" | "e" | "se" | "s" | "sw" | "w";

const RESIZE_HANDLES: ReadonlyArray<{
  id: ResizeHandle;
  style: React.CSSProperties;
  cursor: string;
}> = [
  { id: "nw", style: { left: -5, top: -5 }, cursor: "nwse-resize" },
  {
    id: "n",
    style: { left: "50%", top: -5, transform: "translateX(-50%)" },
    cursor: "ns-resize",
  },
  { id: "ne", style: { right: -5, top: -5 }, cursor: "nesw-resize" },
  {
    id: "e",
    style: { right: -5, top: "50%", transform: "translateY(-50%)" },
    cursor: "ew-resize",
  },
  { id: "se", style: { right: -5, bottom: -5 }, cursor: "nwse-resize" },
  {
    id: "s",
    style: { left: "50%", bottom: -5, transform: "translateX(-50%)" },
    cursor: "ns-resize",
  },
  { id: "sw", style: { left: -5, bottom: -5 }, cursor: "nesw-resize" },
  {
    id: "w",
    style: { left: -5, top: "50%", transform: "translateY(-50%)" },
    cursor: "ew-resize",
  },
];

interface DraftGeometry {
  id: string;
  from: AnchorPoint;
  widthPx: number;
  heightPx: number;
}

function getHeaderDimensions(dataProxy: XSpreadsheetDataProxy | null): {
  indexWidth: number;
  headerHeight: number;
} {
  return {
    indexWidth: dataProxy?.cols?.indexWidth ?? HEADER_COL_WIDTH,
    headerHeight: dataProxy?.rows?.height ?? HEADER_ROW_HEIGHT,
  };
}

function getBodyPosition(
  dataProxy: XSpreadsheetDataProxy | null,
  from: AnchorPoint,
): { x: number; y: number } {
  const colX =
    typeof dataProxy?.cols?.sumWidth === "function"
      ? dataProxy.cols.sumWidth(0, from.col)
      : from.col * DEFAULT_COL_WIDTH;
  const rowY =
    typeof dataProxy?.rows?.sumHeight === "function"
      ? dataProxy.rows.sumHeight(0, from.row)
      : from.row * DEFAULT_ROW_HEIGHT;
  return {
    x: colX + from.colOffPx,
    y: rowY + from.rowOffPx,
  };
}

/**
 * Converts grid-body pixel coordinates (relative to the sheet cell area origin)
 * back to a clamped `{ col, row, colOffPx, rowOffPx }` AnchorPoint.
 * Bounded by `cols.len - 1` / `rows.len - 1` so hidden 0px rows/cols never loop.
 */
function xyToAnchor(
  dataProxy: XSpreadsheetDataProxy | null,
  nextX: number,
  nextY: number,
): AnchorPoint {
  const maxCol = Math.max(0, (dataProxy?.cols?.len ?? 26) - 1);
  const maxRow = Math.max(0, (dataProxy?.rows?.len ?? 100) - 1);

  let col = 0;
  let remX = Math.max(0, nextX);
  while (col < maxCol) {
    const w = dataProxy?.cols?.getWidth?.(col) ?? DEFAULT_COL_WIDTH;
    if (w <= 0) {
      col++;
      continue;
    }
    if (remX < w) break;
    remX -= w;
    col++;
  }

  let row = 0;
  let remY = Math.max(0, nextY);
  while (row < maxRow) {
    const h = dataProxy?.rows?.getHeight?.(row) ?? DEFAULT_ROW_HEIGHT;
    if (h <= 0) {
      row++;
      continue;
    }
    if (remY < h) break;
    remY -= h;
    row++;
  }

  return {
    col,
    row,
    colOffPx: Math.round(remX),
    rowOffPx: Math.round(remY),
  };
}

export const SheetOverlayLayer: React.FC<SheetOverlayLayerProps> = React.memo(
  ({
    portalContainer,
    dataProxy,
    sheetName,
    assets,
    selectedId,
    onSelectId,
    onUpdateOverlays,
    onConvertImageToCell,
    onAnnounce,
    scrollSyncRef,
    layoutVersion,
  }) => {
    const [editingState, setEditingState] = useState<{
      sheetName: string;
      id: string;
      text: string;
    } | null>(null);
    const [draftState, setDraftState] = useState<(DraftGeometry & { sheetName: string }) | null>(
      null,
    );
    const [draggingState, setDraggingState] = useState<{ sheetName: string; id: string } | null>(
      null,
    );

    const editingId = editingState?.sheetName === sheetName ? editingState.id : null;
    const textDraft = editingState?.sheetName === sheetName ? editingState.text : "";
    const draft = draftState?.sheetName === sheetName ? draftState : null;
    const draggingId = draggingState?.sheetName === sheetName ? draggingState.id : null;

    const viewportRef = useRef<HTMLDivElement | null>(null);
    const trackRef = useRef<HTMLDivElement | null>(null);
    const dockRef = useRef<HTMLDivElement | null>(null);
    const textareaRef = useRef<HTMLTextAreaElement | null>(null);
    const urlCacheRef = useRef<Map<string, string>>(new Map());
    const deletingIdRef = useRef<string | null>(null);
    const editingStateRef = useRef<{ sheetName: string; id: string; text: string } | null>(null);
    const draftRef = useRef<DraftGeometry | null>(null);

    const dragRef = useRef<{
      sheetName: string;
      id: string;
      mode: "move" | ResizeHandle;
      startClientX: number;
      startClientY: number;
      originBodyX: number;
      originBodyY: number;
      originW: number;
      originH: number;
    } | null>(null);

    const overlays = useMemo(
      () => assets.overlaysBySheet[sheetName] ?? [],
      [assets.overlaysBySheet, sheetName],
    );
    const overlaysRef = useRef(overlays);
    const dataProxyRef = useRef(dataProxy);
    const selectedIdRef = useRef(selectedId);

    useEffect(() => {
      overlaysRef.current = overlays;
      dataProxyRef.current = dataProxy;
      selectedIdRef.current = selectedId;
      editingStateRef.current = editingState;
      draftRef.current = draft;
    });

    const selectedItem = useMemo(
      () => overlays.find((o) => o.id === selectedId) ?? null,
      [overlays, selectedId],
    );
    const selectedItemRef = useRef<SheetOverlayObject | null>(selectedItem);
    useEffect(() => {
      selectedItemRef.current = selectedItem;
    });

    const applyOverlayScrollAndDock = useCallback((sx: number, sy: number) => {
      const track = trackRef.current;
      if (track) {
        track.style.transform = `translate3d(${-sx}px, ${-sy}px, 0)`;
      }

      const dock = dockRef.current;
      const item = selectedItemRef.current;
      const proxy = dataProxyRef.current;
      if (!dock || !item) return;

      const activeDraft =
        draftRef.current && draftRef.current.id === item.id ? draftRef.current : null;
      const activeFrom = activeDraft ? activeDraft.from : item.from;
      const activeH = activeDraft ? activeDraft.heightPx : item.heightPx;
      const { indexWidth, headerHeight } = getHeaderDimensions(proxy);
      const bodyPos = getBodyPosition(proxy, activeFrom);

      const x = indexWidth + bodyPos.x;
      const y = headerHeight + bodyPos.y;
      const vpW = viewportRef.current?.clientWidth || 1000;
      const dockW = dock.offsetWidth || 240;

      const clampedLeft = Math.max(8, Math.min(x - sx, Math.max(8, vpW - dockW - 8)));
      const dockH = dock.offsetHeight || DOCK_OFFSET_Y;
      const aboveTop = y - sy - dockH - 8;
      const top = aboveTop < headerHeight + 4 ? y - sy + activeH + 8 : aboveTop;

      dock.style.left = `${clampedLeft}px`;
      dock.style.top = `${Math.max(4, top)}px`;
    }, []);

    // Register imperative zero-re-render scroll sync callback strictly inside useEffect (React 19 Compiler rule)
    useEffect(() => {
      scrollSyncRef.current = applyOverlayScrollAndDock;
      return () => {
        if (scrollSyncRef.current === applyOverlayScrollAndDock) {
          scrollSyncRef.current = null;
        }
      };
    }, [scrollSyncRef, applyOverlayScrollAndDock]);

    // Sync initial track & dock position on mount, selection, layoutVersion, or geometry changes
    useLayoutEffect(() => {
      const proxy = dataProxy;
      const sx = proxy?.scroll?.x ?? 0;
      const sy = proxy?.scroll?.y ?? 0;
      applyOverlayScrollAndDock(sx, sy);
    }, [
      dataProxy,
      selectedId,
      layoutVersion,
      selectedItem,
      draft,
      portalContainer,
      applyOverlayScrollAndDock,
    ]);

    // Manage ObjectURLs for floating images with cleanup on eviction/unmount
    const assetUrls = useMemo(() => {
      const needed = new Set<string>();
      for (const item of overlays) {
        if (item.kind === "image" && assets.media[item.assetId]) {
          needed.add(item.assetId);
        }
      }
      const cache = urlCacheRef.current;
      for (const [id, url] of cache.entries()) {
        if (!needed.has(id)) {
          try {
            URL.revokeObjectURL(url);
          } catch {
            // ignore
          }
          cache.delete(id);
        }
      }
      for (const id of needed) {
        if (!cache.has(id)) {
          const asset = assets.media[id];
          cache.set(
            id,
            URL.createObjectURL(new Blob([asset.bytes as BlobPart], { type: asset.mimeType })),
          );
        }
      }
      return new Map(cache);
    }, [assets.media, overlays]);

    useEffect(() => {
      const cache = urlCacheRef.current;
      return () => {
        for (const url of cache.values()) {
          try {
            URL.revokeObjectURL(url);
          } catch {
            // ignore
          }
        }
        cache.clear();
      };
    }, []);

    const editingItem = useMemo(() => {
      if (!editingId) return null;
      const found = overlays.find((o) => o.id === editingId);
      return found?.kind === "textbox" ? found : null;
    }, [overlays, editingId]);

    const editingRenderH =
      editingItem && draft && draft.id === editingItem.id
        ? draft.heightPx
        : (editingItem?.heightPx ?? 0);

    useLayoutEffect(() => {
      const el = textareaRef.current;
      if (!editingItem || !el) return;
      const maxInnerH = Math.max(16, editingRenderH - 12 - editingItem.style.borderWidth * 2);
      el.style.height = "auto";
      el.style.height = `${Math.min(el.scrollHeight, maxInnerH)}px`;
    }, [editingItem, editingId, textDraft, editingRenderH]);

    if (!portalContainer) return null;

    const updateItem = (id: string, patch: (item: SheetOverlayObject) => SheetOverlayObject) => {
      if (deletingIdRef.current === id) return;
      const currentList = overlaysRef.current;
      if (!currentList.some((item) => item.id === id)) return;
      const nextList = currentList.map((item) => (item.id === id ? patch(item) : item));
      overlaysRef.current = nextList;
      onUpdateOverlays(sheetName, nextList);
    };

    const flushTextDraft = (targetId?: string) => {
      const currentEdit = editingStateRef.current;
      if (!currentEdit || currentEdit.sheetName !== sheetName) return;
      const activeEditId = targetId ?? currentEdit.id;
      if (
        !activeEditId ||
        currentEdit.id !== activeEditId ||
        deletingIdRef.current === activeEditId
      ) {
        return;
      }
      const existing = overlaysRef.current.find((item) => item.id === activeEditId);
      if (!existing || existing.kind !== "textbox") return;
      const nextText = currentEdit.text;
      if (existing.text !== nextText) {
        updateItem(activeEditId, (cur) =>
          cur.kind === "textbox" ? { ...cur, text: nextText } : cur,
        );
      }
    };

    const beginEditing = (item: TextboxObject) => {
      if (deletingIdRef.current === item.id) return;
      const next = { sheetName, id: item.id, text: item.text };
      editingStateRef.current = next;
      setEditingState(next);
      onSelectId(item.id);
    };

    const finishEditing = (id: string) => {
      if (deletingIdRef.current !== id) {
        flushTextDraft(id);
      }
      if (editingStateRef.current?.id === id) {
        editingStateRef.current = null;
        setEditingState(null);
      }
    };

    const deleteItem = (id: string) => {
      deletingIdRef.current = id;
      queueMicrotask(() => {
        if (deletingIdRef.current === id) {
          deletingIdRef.current = null;
        }
      });
      if (editingStateRef.current?.id === id) {
        editingStateRef.current = null;
        setEditingState(null);
      }
      const nextList = overlaysRef.current.filter((item) => item.id !== id);
      overlaysRef.current = nextList;
      onUpdateOverlays(sheetName, nextList);
      if (selectedId === id) onSelectId(null);
      onAnnounce?.("Overlay object deleted.");
    };

    const shiftZIndex = (id: string, delta: number) => {
      flushTextDraft();
      updateItem(id, (cur) => ({ ...cur, zIndex: Math.max(1, cur.zIndex + delta) }));
    };

    const preventDockBlur = (e: React.SyntheticEvent) => {
      const target = e.target;
      if (
        target instanceof HTMLElement &&
        (target.tagName === "INPUT" || target.tagName === "SELECT")
      ) {
        return;
      }
      e.preventDefault();
    };

    const handleDockKeyDown = (e: React.KeyboardEvent<HTMLDivElement>) => {
      if (typeof HTMLElement !== "undefined" && "focusGroup" in HTMLElement.prototype) return;
      const target = e.target;
      if (
        target instanceof HTMLElement &&
        (target.tagName === "INPUT" || target.tagName === "SELECT")
      ) {
        return;
      }
      if (e.key !== "ArrowLeft" && e.key !== "ArrowRight" && e.key !== "Home" && e.key !== "End") {
        return;
      }
      const dock = dockRef.current;
      if (!dock) return;
      const items = Array.from(
        dock.querySelectorAll<HTMLElement>(
          "button:not([disabled]), input:not([disabled]), select:not([disabled])",
        ),
      );
      if (items.length === 0) return;
      const idx = items.indexOf(document.activeElement as HTMLElement);
      let nextIdx = idx;
      if (e.key === "ArrowRight") nextIdx = idx >= 0 ? (idx + 1) % items.length : 0;
      else if (e.key === "ArrowLeft")
        nextIdx = idx >= 0 ? (idx - 1 + items.length) % items.length : items.length - 1;
      else if (e.key === "Home") nextIdx = 0;
      else if (e.key === "End") nextIdx = items.length - 1;
      e.preventDefault();
      items[nextIdx]?.focus();
    };

    const handlePointerDown = (
      e: React.PointerEvent<HTMLElement>,
      item: SheetOverlayObject,
      mode: "move" | ResizeHandle,
    ) => {
      if (editingId === item.id) return;
      if (e.button !== 0) return;
      e.stopPropagation();
      onSelectId(item.id);
      e.currentTarget.setPointerCapture(e.pointerId);
      const bodyPos = getBodyPosition(dataProxy, item.from);
      dragRef.current = {
        sheetName,
        id: item.id,
        mode,
        startClientX: e.clientX,
        startClientY: e.clientY,
        originBodyX: bodyPos.x,
        originBodyY: bodyPos.y,
        originW: item.widthPx,
        originH: item.heightPx,
      };
      if (mode === "move") {
        setDraggingState({ sheetName, id: item.id });
      }
      const initialDraft: DraftGeometry = {
        id: item.id,
        from: item.from,
        widthPx: item.widthPx,
        heightPx: item.heightPx,
      };
      draftRef.current = initialDraft;
      setDraftState({ ...initialDraft, sheetName });
    };

    const handlePointerMove = (e: React.PointerEvent<HTMLElement>, item: SheetOverlayObject) => {
      const drag = dragRef.current;
      if (!drag || drag.sheetName !== sheetName || drag.id !== item.id) return;
      e.stopPropagation();
      const dx = e.clientX - drag.startClientX;
      const dy = e.clientY - drag.startClientY;

      let nextBodyX = drag.originBodyX;
      let nextBodyY = drag.originBodyY;
      let nextW = drag.originW;
      let nextH = drag.originH;

      if (drag.mode === "move") {
        nextBodyX = Math.max(0, drag.originBodyX + dx);
        nextBodyY = Math.max(0, drag.originBodyY + dy);
      } else {
        if (drag.mode.includes("e")) {
          nextW = Math.max(MIN_OVERLAY_W, drag.originW + dx);
        }
        if (drag.mode.includes("s")) {
          nextH = Math.max(MIN_OVERLAY_H, drag.originH + dy);
        }
        if (drag.mode.includes("w")) {
          const w = Math.max(
            MIN_OVERLAY_W,
            Math.min(drag.originW - dx, drag.originBodyX + drag.originW),
          );
          nextBodyX = Math.max(0, drag.originBodyX + (drag.originW - w));
          nextW = w;
        }
        if (drag.mode.includes("n")) {
          const h = Math.max(
            MIN_OVERLAY_H,
            Math.min(drag.originH - dy, drag.originBodyY + drag.originH),
          );
          nextBodyY = Math.max(0, drag.originBodyY + (drag.originH - h));
          nextH = h;
        }
      }

      const nextAnchor = xyToAnchor(dataProxy, nextBodyX, nextBodyY);
      const nextDraft: DraftGeometry = {
        id: item.id,
        from: nextAnchor,
        widthPx: Math.round(nextW),
        heightPx: Math.round(nextH),
      };
      draftRef.current = nextDraft;
      setDraftState({ ...nextDraft, sheetName });
    };

    const handlePointerUp = (e: React.PointerEvent<HTMLElement>, item: SheetOverlayObject) => {
      const drag = dragRef.current;
      if (!drag || drag.sheetName !== sheetName || drag.id !== item.id) return;
      e.stopPropagation();
      try {
        e.currentTarget.releasePointerCapture(e.pointerId);
      } catch {
        // ignore
      }
      const finalDraft = draftRef.current;
      dragRef.current = null;
      draftRef.current = null;
      setDraggingState(null);
      setDraftState(null);

      if (
        finalDraft &&
        finalDraft.id === item.id &&
        (finalDraft.from.col !== item.from.col ||
          finalDraft.from.row !== item.from.row ||
          finalDraft.from.colOffPx !== item.from.colOffPx ||
          finalDraft.from.rowOffPx !== item.from.rowOffPx ||
          finalDraft.widthPx !== item.widthPx ||
          finalDraft.heightPx !== item.heightPx)
      ) {
        updateItem(item.id, (cur) => ({
          ...cur,
          from: finalDraft.from,
          widthPx: finalDraft.widthPx,
          heightPx: finalDraft.heightPx,
        }));
      }
    };

    const handleKeyDown = (e: React.KeyboardEvent<HTMLElement>, item: SheetOverlayObject) => {
      if (editingId === item.id) {
        if (e.key === "Escape") {
          e.stopPropagation();
          finishEditing(item.id);
        }
        return;
      }

      if (e.target instanceof HTMLElement && e.target.closest("textarea")) {
        return;
      }

      const step = e.shiftKey ? 10 : 1;
      if (e.key === "Delete" || e.key === "Backspace") {
        e.preventDefault();
        e.stopPropagation();
        deleteItem(item.id);
      } else if (e.key === "Escape") {
        e.stopPropagation();
        onSelectId(null);
      } else if (e.key === "Enter" && item.kind === "textbox") {
        e.preventDefault();
        e.stopPropagation();
        beginEditing(item);
      } else if (
        e.key === "ArrowLeft" ||
        e.key === "ArrowRight" ||
        e.key === "ArrowUp" ||
        e.key === "ArrowDown"
      ) {
        e.preventDefault();
        e.stopPropagation();
        const bodyPos = getBodyPosition(dataProxy, item.from);
        const dx = e.key === "ArrowLeft" ? -step : e.key === "ArrowRight" ? step : 0;
        const dy = e.key === "ArrowUp" ? -step : e.key === "ArrowDown" ? step : 0;
        const nextAnchor = xyToAnchor(
          dataProxy,
          Math.max(0, bodyPos.x + dx),
          Math.max(0, bodyPos.y + dy),
        );
        updateItem(item.id, (cur) => ({ ...cur, from: nextAnchor }));
      }
    };

    const { indexWidth, headerHeight } = getHeaderDimensions(dataProxy);

    return createPortal(
      <div ref={viewportRef} className="ws-overlay-viewport">
        <div
          className="ws-overlay-clip"
          style={{
            top: headerHeight,
            left: indexWidth,
            right: 0,
            bottom: 0,
          }}
        >
          <div
            ref={trackRef}
            style={{
              position: "absolute",
              inset: 0,
              pointerEvents: "none",
            }}
          >
            {overlays.map((item) => {
              const activeDraft = draft && draft.id === item.id ? draft : null;
              const renderFrom = activeDraft ? activeDraft.from : item.from;
              const renderW = activeDraft ? activeDraft.widthPx : item.widthPx;
              const renderH = activeDraft ? activeDraft.heightPx : item.heightPx;
              const pos = getBodyPosition(dataProxy, renderFrom);
              const isSelected = selectedId === item.id;
              const isEditing = editingId === item.id;
              const isDragging = draggingId === item.id;

              return (
                <div
                  key={item.id}
                  role="group"
                  aria-roledescription={item.kind === "image" ? "Floating image" : "Textbox"}
                  aria-label={
                    item.kind === "image"
                      ? item.altText || "Floating image"
                      : `Textbox: ${item.text.slice(0, 40) || "Empty"}`
                  }
                  tabIndex={0}
                  onClick={(e) => {
                    e.stopPropagation();
                    onSelectId(item.id);
                  }}
                  onDoubleClick={(e) => {
                    if (item.kind === "textbox") {
                      e.stopPropagation();
                      beginEditing(item);
                    }
                  }}
                  onPointerDown={(e) => handlePointerDown(e, item, "move")}
                  onPointerMove={(e) => handlePointerMove(e, item)}
                  onPointerUp={(e) => handlePointerUp(e, item)}
                  onKeyDown={(e) => handleKeyDown(e, item)}
                  style={{
                    position: "absolute",
                    left: pos.x,
                    top: pos.y,
                    width: renderW,
                    height: renderH,
                    zIndex: item.zIndex,
                    pointerEvents: "auto",
                    cursor: isEditing ? "text" : isDragging ? "grabbing" : "grab",
                    outline: isSelected ? "2px solid var(--accent)" : "none",
                    outlineOffset: 1,
                    borderRadius: item.kind === "textbox" ? item.style.borderRadiusPx : 4,
                  }}
                >
                  {item.kind === "image" ? (
                    <img
                      src={assetUrls.get(item.assetId) ?? ""}
                      alt={item.altText || "Floating image"}
                      draggable={false}
                      style={{
                        width: "100%",
                        height: "100%",
                        objectFit: "contain",
                        display: "block",
                        borderRadius: 4,
                        userSelect: "none",
                      }}
                    />
                  ) : isEditing ? (
                    <div
                      onMouseDown={(e) => {
                        if (e.target !== textareaRef.current) {
                          e.preventDefault();
                          textareaRef.current?.focus();
                        }
                      }}
                      onPointerDown={(e) => e.stopPropagation()}
                      style={{
                        width: "100%",
                        height: "100%",
                        display: "flex",
                        flexDirection: "column",
                        justifyContent:
                          V_ALIGN_TO_CSS[normalizeTextboxVerticalAlign(item.style.verticalAlign)],
                        boxSizing: "border-box",
                        fontFamily: item.style.fontFamily
                          ? formatCssFontFamily(item.style.fontFamily)
                          : "inherit",
                        padding: 6,
                        background: item.style.bgColor,
                        border: `${item.style.borderWidth}px solid ${item.style.borderColor}`,
                        borderRadius: item.style.borderRadiusPx,
                        color: item.style.textColor,
                        fontSize: item.style.fontSizePx,
                        fontWeight: item.style.fontWeight,
                        lineHeight: 1.4,
                        overflow: "hidden",
                      }}
                    >
                      <textarea
                        ref={textareaRef}
                        autoFocus
                        aria-label="Edit textbox content"
                        value={textDraft}
                        onChange={(e) => {
                          const val = e.target.value;
                          const next = { sheetName, id: item.id, text: val };
                          editingStateRef.current = next;
                          setEditingState(next);
                        }}
                        onBlur={() => finishEditing(item.id)}
                        onPointerDown={(e) => e.stopPropagation()}
                        style={{
                          width: "100%",
                          maxHeight: "100%",
                          boxSizing: "border-box",
                          fontFamily: "inherit",
                          fontSize: "inherit",
                          fontWeight: "inherit",
                          color: "inherit",
                          lineHeight: 1.4,
                          textAlign: normalizeTextboxAlign(item.style.textAlign),
                          resize: "none",
                          background: "transparent",
                          border: "none",
                          padding: 0,
                          outline: "none",
                        }}
                      />
                    </div>
                  ) : (
                    <div
                      style={{
                        width: "100%",
                        height: "100%",
                        display: "flex",
                        flexDirection: "column",
                        justifyContent:
                          V_ALIGN_TO_CSS[normalizeTextboxVerticalAlign(item.style.verticalAlign)],
                        padding: 6,
                        background: item.style.bgColor,
                        border: `${item.style.borderWidth}px solid ${item.style.borderColor}`,
                        borderRadius: item.style.borderRadiusPx,
                        color: item.style.textColor,
                        fontSize: item.style.fontSizePx,
                        fontWeight: item.style.fontWeight,
                        textAlign: normalizeTextboxAlign(item.style.textAlign),
                        lineHeight: 1.4,
                        overflow: "hidden",
                        boxSizing: "border-box",
                        fontFamily: item.style.fontFamily
                          ? formatCssFontFamily(item.style.fontFamily)
                          : "inherit",
                      }}
                    >
                      <div
                        style={{
                          width: "100%",
                          whiteSpace: "pre-wrap",
                          wordBreak: "break-word",
                        }}
                      >
                        {item.text}
                      </div>
                    </div>
                  )}

                  {isSelected &&
                    !isEditing &&
                    RESIZE_HANDLES.map((h) => (
                      <button
                        key={h.id}
                        type="button"
                        aria-label={`Resize ${h.id}`}
                        onPointerDown={(e) => handlePointerDown(e, item, h.id)}
                        onPointerMove={(e) => handlePointerMove(e, item)}
                        onPointerUp={(e) => handlePointerUp(e, item)}
                        style={{
                          position: "absolute",
                          width: 10,
                          height: 10,
                          padding: 0,
                          borderRadius: 9999,
                          border: "1.5px solid var(--accent)",
                          background: "var(--paper)",
                          boxShadow: "0 1px 3px rgba(0, 0, 0, 0.25)",
                          cursor: h.cursor,
                          ...h.style,
                        }}
                      />
                    ))}
                </div>
              );
            })}
          </div>
        </div>

        {/* Floating tactile inspector dock for selected overlay (unclipped inside viewport) */}
        {selectedItem && (
          <div
            ref={dockRef}
            className="ui-dock"
            role="toolbar"
            aria-label="Overlay object actions"
            {...({ focusgroup: "toolbar wrap" } as Record<string, string>)}
            style={{
              position: "absolute",
              left: 8,
              top: 8,
              zIndex: 18,
              pointerEvents: "auto",
              flexWrap: "wrap",
              maxWidth: "calc(100% - 16px)",
              gap: 4,
              padding: "4px 6px",
            }}
            onMouseDown={preventDockBlur}
            onPointerDown={preventDockBlur}
            onKeyDown={handleDockKeyDown}
          >
            {selectedItem.kind === "textbox" && (
              <>
                <button
                  type="button"
                  className="ui-btn-icon h-7 w-7"
                  title="Edit text"
                  aria-label="Edit text"
                  onClick={() => beginEditing(selectedItem)}
                >
                  <Pencil className="h-3.5 w-3.5" aria-hidden="true" />
                </button>
                <input
                  type="color"
                  aria-label="Textbox background color"
                  title="Background color"
                  value={selectedItem.style.bgColor}
                  onChange={(e) =>
                    updateItem(selectedItem.id, (cur) =>
                      cur.kind === "textbox"
                        ? { ...cur, style: { ...cur.style, bgColor: e.target.value } }
                        : cur,
                    )
                  }
                  className="h-6 w-6 cursor-pointer rounded border border-edge bg-transparent p-0"
                />
                <input
                  type="color"
                  aria-label="Textbox text color"
                  title="Text color"
                  value={selectedItem.style.textColor}
                  onChange={(e) =>
                    updateItem(selectedItem.id, (cur) =>
                      cur.kind === "textbox"
                        ? { ...cur, style: { ...cur.style, textColor: e.target.value } }
                        : cur,
                    )
                  }
                  className="h-6 w-6 cursor-pointer rounded border border-edge bg-transparent p-0"
                />
                <div className="ui-segmented" role="group" aria-label="Horizontal text alignment">
                  {H_ALIGN_OPTIONS.map(({ value, label, Icon }) => {
                    const active = normalizeTextboxAlign(selectedItem.style.textAlign) === value;
                    return (
                      <button
                        key={value}
                        type="button"
                        className="ui-segment min-w-6 min-h-6 justify-center p-0"
                        aria-pressed={active}
                        aria-label={label}
                        title={label}
                        onClick={() =>
                          updateItem(selectedItem.id, (cur) =>
                            cur.kind === "textbox"
                              ? { ...cur, style: { ...cur.style, textAlign: value } }
                              : cur,
                          )
                        }
                      >
                        <Icon className="h-3.5 w-3.5" aria-hidden="true" />
                      </button>
                    );
                  })}
                </div>
                <div className="ui-segmented" role="group" aria-label="Vertical text alignment">
                  {V_ALIGN_OPTIONS.map(({ value, label, Icon }) => {
                    const active =
                      normalizeTextboxVerticalAlign(selectedItem.style.verticalAlign) === value;
                    return (
                      <button
                        key={value}
                        type="button"
                        className="ui-segment min-w-6 min-h-6 justify-center p-0"
                        aria-pressed={active}
                        aria-label={label}
                        title={label}
                        onClick={() =>
                          updateItem(selectedItem.id, (cur) =>
                            cur.kind === "textbox"
                              ? { ...cur, style: { ...cur.style, verticalAlign: value } }
                              : cur,
                          )
                        }
                      >
                        <Icon className="h-3.5 w-3.5" aria-hidden="true" />
                      </button>
                    );
                  })}
                </div>
                <select
                  aria-label="Textbox font"
                  value={selectedItem.style.fontFamily ?? ""}
                  onChange={(e) => {
                    const nextFont = e.target.value || undefined;
                    if (nextFont) {
                      void ensureFontLoaded(nextFont);
                    }
                    updateItem(selectedItem.id, (cur) =>
                      cur.kind === "textbox"
                        ? {
                            ...cur,
                            style: {
                              ...cur.style,
                              fontFamily: nextFont,
                            },
                          }
                        : cur,
                    );
                  }}
                  className="h-6 max-w-[120px] rounded border border-edge bg-paper px-1 text-xs text-ink"
                >
                  <option value="">Default font</option>
                  <optgroup label="Khmer Fonts">
                    {FONT_CATALOG.filter((f) => f.group === "khmer").map((f) => (
                      <option key={f.key} value={f.key}>
                        {f.title}
                      </option>
                    ))}
                  </optgroup>
                  <optgroup label="English Fonts">
                    {FONT_CATALOG.filter((f) => f.group === "english").map((f) => (
                      <option key={f.key} value={f.key}>
                        {f.title}
                      </option>
                    ))}
                  </optgroup>
                  <optgroup label="System Fonts">
                    {FONT_CATALOG.filter((f) => f.group === "system").map((f) => (
                      <option key={f.key} value={f.key}>
                        {f.title}
                      </option>
                    ))}
                  </optgroup>
                </select>
              </>
            )}

            {selectedItem.kind === "image" && onConvertImageToCell && (
              <button
                type="button"
                className="ui-btn-icon h-7 w-7"
                title="Move image into active cell"
                aria-label="Move image into active cell"
                onClick={() => onConvertImageToCell(selectedItem)}
              >
                <ImageDown className="h-3.5 w-3.5" aria-hidden="true" />
              </button>
            )}

            <button
              type="button"
              className="ui-btn-icon h-7 w-7"
              title="Bring forward"
              aria-label="Bring forward"
              onClick={() => shiftZIndex(selectedItem.id, 1)}
            >
              <ArrowUp className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
            <button
              type="button"
              className="ui-btn-icon h-7 w-7"
              title="Send backward"
              aria-label="Send backward"
              onClick={() => shiftZIndex(selectedItem.id, -1)}
            >
              <ArrowDown className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
            <button
              type="button"
              className="ui-btn-icon h-7 w-7 text-[var(--danger-ink)]"
              title="Delete object"
              aria-label="Delete object"
              onClick={() => deleteItem(selectedItem.id)}
            >
              <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
          </div>
        )}
      </div>,
      portalContainer,
    );
  },
);

SheetOverlayLayer.displayName = "SheetOverlayLayer";
