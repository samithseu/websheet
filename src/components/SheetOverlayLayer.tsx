import React, { useEffect, useMemo, useRef, useState } from "react";
import { createPortal } from "react-dom";
import { ArrowDown, ArrowUp, ImageDown, Trash2 } from "lucide-react";
import type { XSpreadsheetDataProxy } from "../types/spreadsheet";
import type {
  FloatingImageObject,
  SheetOverlayObject,
  TextboxObject,
  WorkbookAssets,
} from "../types/workbookAssets";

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
  scrollVersion: number;
}

const DEFAULT_COL_WIDTH = 100;
const DEFAULT_ROW_HEIGHT = 25;
const HEADER_COL_WIDTH = 60;
const HEADER_ROW_HEIGHT = 25;

type ResizeHandle = "nw" | "n" | "ne" | "e" | "se" | "s" | "sw" | "w";

function getAnchorPosition(
  dataProxy: XSpreadsheetDataProxy | null,
  from: SheetOverlayObject["from"],
): { x: number; y: number } {
  if (!dataProxy) {
    return {
      x: HEADER_COL_WIDTH + from.col * DEFAULT_COL_WIDTH + from.colOffPx,
      y: HEADER_ROW_HEIGHT + from.row * DEFAULT_ROW_HEIGHT + from.rowOffPx,
    };
  }
  const indexWidth = dataProxy.cols?.indexWidth ?? HEADER_COL_WIDTH;
  const headerHeight = dataProxy.rows?.height ?? HEADER_ROW_HEIGHT;
  const colX =
    typeof dataProxy.cols?.sumWidth === "function"
      ? dataProxy.cols.sumWidth(0, from.col)
      : from.col * DEFAULT_COL_WIDTH;
  const rowY =
    typeof dataProxy.rows?.sumHeight === "function"
      ? dataProxy.rows.sumHeight(0, from.row)
      : from.row * DEFAULT_ROW_HEIGHT;
  return {
    x: indexWidth + colX + from.colOffPx,
    y: headerHeight + rowY + from.rowOffPx,
  };
}

export const SheetOverlayLayer: React.FC<SheetOverlayLayerProps> = ({
  portalContainer,
  dataProxy,
  sheetName,
  assets,
  selectedId,
  onSelectId,
  onUpdateOverlays,
  onConvertImageToCell,
  onAnnounce,
  scrollVersion,
}) => {
  const [editingId, setEditingId] = useState<string | null>(null);
  const trackRef = useRef<HTMLDivElement | null>(null);
  const urlCacheRef = useRef<Map<string, string>>(new Map());
  const dragRef = useRef<{
    id: string;
    mode: "move" | ResizeHandle;
    startX: number;
    startY: number;
    originColOff: number;
    originRowOff: number;
    originW: number;
    originH: number;
  } | null>(null);

  const overlays = useMemo(
    () => assets.overlaysBySheet[sheetName] ?? [],
    [assets.overlaysBySheet, sheetName],
  );

  // Sync scroll position via direct DOM translate3d (zero React re-renders during scroll)
  useEffect(() => {
    const track = trackRef.current;
    if (!track || !dataProxy) return;
    const sx = dataProxy.scroll?.x ?? 0;
    const sy = dataProxy.scroll?.y ?? 0;
    track.style.transform = `translate3d(${-sx}px, ${-sy}px, 0)`;
  }, [dataProxy, scrollVersion]);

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

  if (!portalContainer) return null;

  const updateItem = (id: string, patch: (item: SheetOverlayObject) => SheetOverlayObject) => {
    onUpdateOverlays(
      sheetName,
      overlays.map((item) => (item.id === id ? patch(item) : item)),
    );
  };

  const deleteItem = (id: string) => {
    onUpdateOverlays(
      sheetName,
      overlays.filter((item) => item.id !== id),
    );
    if (selectedId === id) onSelectId(null);
    if (editingId === id) setEditingId(null);
    onAnnounce?.("Overlay object deleted.");
  };

  const shiftZIndex = (id: string, delta: number) => {
    onUpdateOverlays(
      sheetName,
      overlays.map((item) =>
        item.id === id ? { ...item, zIndex: Math.max(1, item.zIndex + delta) } : item,
      ),
    );
  };

  const handlePointerDown = (
    e: React.PointerEvent<HTMLElement>,
    item: SheetOverlayObject,
    mode: "move" | ResizeHandle,
  ) => {
    if (editingId === item.id) return;
    e.stopPropagation();
    onSelectId(item.id);
    e.currentTarget.setPointerCapture(e.pointerId);
    dragRef.current = {
      id: item.id,
      mode,
      startX: e.clientX,
      startY: e.clientY,
      originColOff: item.from.colOffPx,
      originRowOff: item.from.rowOffPx,
      originW: item.widthPx,
      originH: item.heightPx,
    };
  };

  const handlePointerMove = (e: React.PointerEvent<HTMLElement>, item: SheetOverlayObject) => {
    const drag = dragRef.current;
    if (!drag || drag.id !== item.id) return;
    e.stopPropagation();
    const dx = e.clientX - drag.startX;
    const dy = e.clientY - drag.startY;

    if (drag.mode === "move") {
      updateItem(item.id, (cur) => ({
        ...cur,
        from: {
          ...cur.from,
          colOffPx: Math.max(0, drag.originColOff + dx),
          rowOffPx: Math.max(0, drag.originRowOff + dy),
        },
      }));
      return;
    }

    let nextW = drag.originW;
    let nextH = drag.originH;
    let nextColOff = drag.originColOff;
    let nextRowOff = drag.originRowOff;

    if (drag.mode.includes("e")) nextW = Math.max(32, drag.originW + dx);
    if (drag.mode.includes("s")) nextH = Math.max(24, drag.originH + dy);
    if (drag.mode.includes("w")) {
      const w = Math.max(32, drag.originW - dx);
      nextColOff = Math.max(0, drag.originColOff + (drag.originW - w));
      nextW = w;
    }
    if (drag.mode.includes("n")) {
      const h = Math.max(24, drag.originH - dy);
      nextRowOff = Math.max(0, drag.originRowOff + (drag.originH - h));
      nextH = h;
    }

    updateItem(item.id, (cur) => ({
      ...cur,
      widthPx: nextW,
      heightPx: nextH,
      from: { ...cur.from, colOffPx: nextColOff, rowOffPx: nextRowOff },
    }));
  };

  const handlePointerUp = (e: React.PointerEvent<HTMLElement>) => {
    if (!dragRef.current) return;
    e.stopPropagation();
    try {
      e.currentTarget.releasePointerCapture(e.pointerId);
    } catch {
      // ignore
    }
    dragRef.current = null;
  };

  const handleKeyDown = (e: React.KeyboardEvent<HTMLElement>, item: SheetOverlayObject) => {
    if (editingId === item.id) {
      if (e.key === "Escape") {
        e.stopPropagation();
        setEditingId(null);
      }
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
      setEditingId(item.id);
    } else if (e.key === "ArrowLeft") {
      e.preventDefault();
      e.stopPropagation();
      updateItem(item.id, (cur) => ({
        ...cur,
        from: { ...cur.from, colOffPx: Math.max(0, cur.from.colOffPx - step) },
      }));
    } else if (e.key === "ArrowRight") {
      e.preventDefault();
      e.stopPropagation();
      updateItem(item.id, (cur) => ({
        ...cur,
        from: { ...cur.from, colOffPx: cur.from.colOffPx + step },
      }));
    } else if (e.key === "ArrowUp") {
      e.preventDefault();
      e.stopPropagation();
      updateItem(item.id, (cur) => ({
        ...cur,
        from: { ...cur.from, rowOffPx: Math.max(0, cur.from.rowOffPx - step) },
      }));
    } else if (e.key === "ArrowDown") {
      e.preventDefault();
      e.stopPropagation();
      updateItem(item.id, (cur) => ({
        ...cur,
        from: { ...cur.from, rowOffPx: cur.from.rowOffPx + step },
      }));
    }
  };

  const selectedItem = overlays.find((o) => o.id === selectedId) ?? null;
  const handles: Array<{ id: ResizeHandle; style: React.CSSProperties; cursor: string }> = [
    { id: "nw", style: { left: -4, top: -4 }, cursor: "nwse-resize" },
    {
      id: "n",
      style: { left: "50%", top: -4, transform: "translateX(-50%)" },
      cursor: "ns-resize",
    },
    { id: "ne", style: { right: -4, top: -4 }, cursor: "nesw-resize" },
    {
      id: "e",
      style: { right: -4, top: "50%", transform: "translateY(-50%)" },
      cursor: "ew-resize",
    },
    { id: "se", style: { right: -4, bottom: -4 }, cursor: "nwse-resize" },
    {
      id: "s",
      style: { left: "50%", bottom: -4, transform: "translateX(-50%)" },
      cursor: "ns-resize",
    },
    { id: "sw", style: { left: -4, bottom: -4 }, cursor: "nesw-resize" },
    {
      id: "w",
      style: { left: -4, top: "50%", transform: "translateY(-50%)" },
      cursor: "ew-resize",
    },
  ];

  const selectedPos = selectedItem ? getAnchorPosition(dataProxy, selectedItem.from) : null;
  const sx = dataProxy?.scroll?.x ?? 0;
  const sy = dataProxy?.scroll?.y ?? 0;

  return createPortal(
    <div className="ws-overlay-viewport">
      <div
        ref={trackRef}
        style={{
          position: "absolute",
          inset: 0,
          transform: `translate3d(${-sx}px, ${-sy}px, 0)`,
          pointerEvents: "none",
        }}
      >
        {overlays.map((item) => {
          const pos = getAnchorPosition(dataProxy, item.from);
          const isSelected = selectedId === item.id;
          const isEditing = editingId === item.id;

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
                  setEditingId(item.id);
                }
              }}
              onPointerDown={(e) => handlePointerDown(e, item, "move")}
              onPointerMove={(e) => handlePointerMove(e, item)}
              onPointerUp={handlePointerUp}
              onKeyDown={(e) => handleKeyDown(e, item)}
              style={{
                position: "absolute",
                left: pos.x,
                top: pos.y,
                width: item.widthPx,
                height: item.heightPx,
                zIndex: item.zIndex,
                pointerEvents: "auto",
                cursor: isEditing ? "text" : "move",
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
                <textarea
                  autoFocus
                  aria-label="Edit textbox content"
                  value={item.text}
                  onChange={(e) =>
                    updateItem(item.id, (cur) =>
                      cur.kind === "textbox" ? { ...cur, text: e.target.value } : cur,
                    )
                  }
                  onBlur={() => setEditingId(null)}
                  onPointerDown={(e) => e.stopPropagation()}
                  style={{
                    width: "100%",
                    height: "100%",
                    resize: "none",
                    padding: 6,
                    background: item.style.bgColor,
                    border: `${item.style.borderWidth}px solid ${item.style.borderColor}`,
                    borderRadius: item.style.borderRadiusPx,
                    color: item.style.textColor,
                    fontSize: item.style.fontSizePx,
                    fontWeight: item.style.fontWeight,
                    textAlign: item.style.textAlign,
                    outline: "none",
                  }}
                />
              ) : (
                <div
                  style={{
                    width: "100%",
                    height: "100%",
                    padding: 6,
                    background: item.style.bgColor,
                    border: `${item.style.borderWidth}px solid ${item.style.borderColor}`,
                    borderRadius: item.style.borderRadiusPx,
                    color: item.style.textColor,
                    fontSize: item.style.fontSizePx,
                    fontWeight: item.style.fontWeight,
                    textAlign: item.style.textAlign,
                    whiteSpace: "pre-wrap",
                    overflow: "hidden",
                    boxSizing: "border-box",
                  }}
                >
                  {item.text}
                </div>
              )}

              {isSelected &&
                !isEditing &&
                handles.map((h) => (
                  <button
                    key={h.id}
                    type="button"
                    aria-label={`Resize ${h.id}`}
                    onPointerDown={(e) => handlePointerDown(e, item, h.id)}
                    onPointerMove={(e) => handlePointerMove(e, item)}
                    onPointerUp={handlePointerUp}
                    style={{
                      position: "absolute",
                      width: 8,
                      height: 8,
                      padding: 0,
                      borderRadius: 9999,
                      border: "1px solid var(--accent)",
                      background: "var(--paper)",
                      cursor: h.cursor,
                      ...h.style,
                    }}
                  />
                ))}
            </div>
          );
        })}
      </div>

      {/* Floating tactile inspector dock for selected overlay */}
      {selectedItem && selectedPos && (
        <div
          className="ui-dock"
          role="toolbar"
          aria-label="Overlay object actions"
          style={{
            position: "absolute",
            left: Math.max(8, selectedPos.x - sx),
            top: Math.max(8, selectedPos.y - sy - 44),
            zIndex: 18,
            pointerEvents: "auto",
            gap: 4,
            padding: "4px 6px",
          }}
          onPointerDown={(e) => e.stopPropagation()}
        >
          {selectedItem.kind === "textbox" && (
            <>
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
              <select
                aria-label="Textbox alignment"
                value={selectedItem.style.textAlign}
                onChange={(e) =>
                  updateItem(selectedItem.id, (cur) =>
                    cur.kind === "textbox"
                      ? {
                          ...cur,
                          style: {
                            ...cur.style,
                            textAlign: e.target.value as TextboxObject["style"]["textAlign"],
                          },
                        }
                      : cur,
                  )
                }
                className="h-6 rounded border border-edge bg-paper px-1 text-xs text-ink"
              >
                <option value="left">Left</option>
                <option value="center">Center</option>
                <option value="right">Right</option>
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
};
