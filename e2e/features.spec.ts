import fs from "node:fs";
import { test, expect } from "@playwright/test";
import * as XLSX from "xlsx";

test.describe("WebSheet E2E Core Features", () => {
  test.beforeEach(async ({ page }) => {
    // Route exports deterministically through Blob download instead of native OS file picker
    await page.addInitScript(() => {
      delete (window as unknown as Record<string, unknown>).showSaveFilePicker;
      delete (window as unknown as Record<string, unknown>).showOpenFilePicker;
    });
  });

  test("creates sheet, evaluates extended formula, reloads & recovers from IndexedDB", async ({
    page,
  }) => {
    await page.goto("/");
    await page.getByRole("button", { name: /New Spreadsheet/i }).click();
    await expect(page.locator("#spreadsheet-grid")).toBeVisible();

    // Enter extended formula via Formula Bar
    const formulaInput = page.locator("#ws-formula-input");
    await formulaInput.fill('=TEXTJOIN("-", TRUE, "Web", "Sheet")');
    await formulaInput.press("Enter");

    // Wait for debounced IndexedDB autosave
    await page.waitForTimeout(1900);

    // Reload tab and confirm Recovery banner appears on HomeScreen
    await page.reload();
    await expect(page.getByText(/Restore Previous Session/i)).toBeVisible();
    await page.getByRole("button", { name: /Restore Session/i }).click();
    await expect(page.locator("#spreadsheet-grid")).toBeVisible();
  });

  test("inserts a textbox, edits content, and exports .xlsx deterministically", async ({
    page,
  }) => {
    await page.goto("/");
    await page.getByRole("button", { name: /New Spreadsheet/i }).click();

    // Open Insert popover and add a Textbox
    await page.getByRole("menuitem", { name: "Insert" }).click();
    await page.getByRole("menuitem", { name: "Textbox" }).click();
    await expect(page.locator('[aria-roledescription="Textbox"]')).toBeVisible();

    // Export .xlsx and verify download event fires cleanly
    const downloadPromise = page.waitForEvent("download");
    await page.getByRole("button", { name: /Save \(\.xlsx\)/i }).click();
    const download = await downloadPromise;
    expect(download.suggestedFilename()).toMatch(/\.xlsx$/);
  });

  test("opens FormulaGuideDialog showing ~55 unified functions and filters by search", async ({
    page,
  }) => {
    await page.goto("/");
    await page.getByRole("button", { name: /New Spreadsheet/i }).click();
    await page.getByRole("menuitem", { name: /Formulas/i }).click();
    await expect(page.getByRole("heading", { name: /Formulas Reference/i })).toBeVisible();

    await page.locator("#ws-formula-search").fill("XLOOKUP");
    await expect(page.getByText("XLOOKUP", { exact: true }).first()).toBeVisible();
    await page.getByRole("button", { name: /Close formula guide/i }).click();
  });
});

test.describe("WebSheet UI & Interaction Regressions", () => {
  const THEME_CASES = [
    { name: "light", dataTheme: "light", colorScheme: "light" as const },
    { name: "dark", dataTheme: "dark", colorScheme: "dark" as const },
    { name: "os-dark", dataTheme: null, colorScheme: "dark" as const },
  ];

  const openBlankSheet = async (page: import("@playwright/test").Page) => {
    await page.goto("/");
    await page.getByRole("button", { name: /New Spreadsheet/i }).click();
    await expect(page.locator("#spreadsheet-grid")).toBeVisible();
    await expect(page.locator(".x-spreadsheet-table").first()).toBeVisible();
  };

  const applyThemeCase = async (
    page: import("@playwright/test").Page,
    theme: { dataTheme: string | null; colorScheme: "light" | "dark" },
  ) => {
    await page.emulateMedia({ colorScheme: theme.colorScheme });
    await page.evaluate((dt) => {
      if (dt) {
        document.documentElement.dataset.theme = dt;
      } else {
        delete document.documentElement.dataset.theme;
      }
    }, theme.dataTheme);
  };

  const createSolidRedPngBuffer = async (page: import("@playwright/test").Page) => {
    const base64 = await page.evaluate(() => {
      const c = document.createElement("canvas");
      c.width = 24;
      c.height = 24;
      const ctx = c.getContext("2d")!;
      ctx.fillStyle = "#ff0000";
      ctx.fillRect(0, 0, 24, 24);
      return c.toDataURL("image/png").split(",")[1];
    });
    return Buffer.from(base64, "base64");
  };

  const countRedPixelsInCellA1 = async (page: import("@playwright/test").Page) => {
    return await page.evaluate(() => {
      const canvas = document.querySelector(".x-spreadsheet-table") as HTMLCanvasElement | null;
      if (!canvas) return -1;
      const ctx = canvas.getContext("2d");
      if (!ctx) return -1;
      const dpr = window.devicePixelRatio || 1;
      // Default row header width = 60, col header height = 25, col A width = 100, row 1 height = 25
      const sx = Math.round(62 * dpr);
      const sy = Math.round(27 * dpr);
      const sw = Math.round(96 * dpr);
      const sh = Math.round(21 * dpr);
      const img = ctx.getImageData(sx, sy, sw, sh).data;
      let count = 0;
      for (let i = 0; i < img.length; i += 4) {
        if (img[i] > 200 && img[i + 1] < 80 && img[i + 2] < 80 && img[i + 3] > 200) {
          count += 1;
        }
      }
      return count;
    });
  };

  test("split Save (.xlsx) button renders as one seamless grouped control", async ({ page }) => {
    await openBlankSheet(page);

    const group = page.getByRole("group", { name: "Save and export" });
    await expect(group).toBeVisible();

    const saveBtn = group.getByRole("button", { name: /Save \(\.xlsx\)/i });
    const moreBtn = group.getByRole("button", { name: /More export options/i });
    const metrics = await page.evaluate(() => {
      const grp = document.querySelector('[role="group"][aria-label="Save and export"]')!;
      const buttons = grp.querySelectorAll("button");
      const left = buttons[0];
      const right = buttons[1];
      const lr = left.getBoundingClientRect();
      const rr = right.getBoundingClientRect();
      const ls = getComputedStyle(left);
      const rs = getComputedStyle(right);
      return {
        gap: Math.abs(rr.left - lr.right),
        heightDelta: Math.abs(lr.height - rr.height),
        leftRightRadius: ls.borderTopRightRadius,
        leftBottomRightRadius: ls.borderBottomRightRadius,
        rightLeftRadius: rs.borderTopLeftRadius,
        rightBottomLeftRadius: rs.borderBottomLeftRadius,
        leftBorderRightWidth: ls.borderRightWidth,
        sameTopBorder: ls.borderTopColor === rs.borderTopColor,
        sameBottomBorder: ls.borderBottomColor === rs.borderBottomColor,
        sameOuterBorder: ls.borderLeftColor === rs.borderRightColor,
      };
    });

    await expect(saveBtn).toBeVisible();
    await expect(moreBtn).toBeVisible();
    expect(metrics.gap).toBeLessThanOrEqual(1);
    expect(metrics.heightDelta).toBeLessThanOrEqual(1);
    expect(metrics.leftRightRadius).toBe("0px");
    expect(metrics.leftBottomRightRadius).toBe("0px");
    expect(metrics.rightLeftRadius).toBe("0px");
    expect(metrics.rightBottomLeftRadius).toBe("0px");
    expect(metrics.leftBorderRightWidth).toBe("0px");
    expect(metrics.sameTopBorder).toBe(true);
    expect(metrics.sameBottomBorder).toBe(true);
    expect(metrics.sameOuterBorder).toBe(true);
  });

  test("popovers are opaque and menubar supports hover-to-switch across Light, Dark, and OS-Dark", async ({
    page,
  }) => {
    await openBlankSheet(page);

    for (const theme of THEME_CASES) {
      await applyThemeCase(page, theme);

      // Hovering when closed must NOT open any menu
      const editTrigger = page.getByRole("menuitem", { name: "Edit" });
      await editTrigger.hover();
      await expect(page.locator("#menu-edit")).not.toBeVisible();

      // Click File to open menu-file
      const fileTrigger = page.getByRole("menuitem", { name: "File" });
      await fileTrigger.click();
      const fileMenu = page.locator("#menu-file");
      await expect(fileMenu).toBeVisible();

      const styles = await fileMenu.evaluate((el) => {
        const cs = getComputedStyle(el);
        return {
          bg: cs.backgroundColor,
          borderTopWidth: cs.borderTopWidth,
          paddingTop: cs.paddingTop,
          paddingLeft: cs.paddingLeft,
        };
      });
      expect(styles.bg).not.toBe("rgba(0, 0, 0, 0)");
      expect(styles.bg).not.toBe("transparent");
      expect(styles.borderTopWidth).toBe("1px");
      expect(styles.paddingTop).toBe("4px");
      expect(styles.paddingLeft).toBe("4px");

      // Hover Edit -> Insert -> Templates switches open popover automatically without clicking
      await editTrigger.hover();
      await expect(page.locator("#menu-edit")).toBeVisible();
      await expect(fileMenu).not.toBeVisible();

      await page.getByRole("menuitem", { name: "Insert" }).hover();
      await expect(page.locator("#menu-insert")).toBeVisible();
      await expect(page.locator("#menu-edit")).not.toBeVisible();

      await page.getByRole("menuitem", { name: "Templates" }).hover();
      await expect(page.locator("#menu-templates")).toBeVisible();
      await expect(page.locator("#menu-insert")).not.toBeVisible();

      // Hover File -> Edit and immediately click Edit: click-toggle guard keeps #menu-edit open
      await fileTrigger.hover();
      await expect(fileMenu).toBeVisible();
      await editTrigger.hover();
      await editTrigger.click();
      await expect(page.locator("#menu-edit")).toBeVisible();

      // Escape dismisses cleanly
      await page.keyboard.press("Escape");
      await expect(page.locator("#menu-edit")).not.toBeVisible();
    }
  });

  test("FormulaGuideDialog and FindReplaceDialog search inputs preserve icon/counter padding", async ({
    page,
  }) => {
    await openBlankSheet(page);

    await page.getByRole("menuitem", { name: /Formulas/i }).click();
    const formulaInput = page.locator("#ws-formula-search");
    await expect(formulaInput).toBeVisible();
    const formulaMetrics = await formulaInput.evaluate((el) => {
      const cs = getComputedStyle(el);
      const inputRect = el.getBoundingClientRect();
      const svg = el.parentElement?.querySelector("svg");
      const svgRect = svg?.getBoundingClientRect();
      const paddingLeft = parseFloat(cs.paddingLeft);
      const svgRightOffset = svgRect ? svgRect.right - inputRect.left : 0;
      return { paddingLeft, clearance: paddingLeft - svgRightOffset };
    });
    expect(formulaMetrics.paddingLeft).toBeGreaterThanOrEqual(32);
    expect(formulaMetrics.clearance).toBeGreaterThanOrEqual(4);
    await page.getByRole("button", { name: /Close formula guide/i }).click();

    await page.keyboard.press("Control+f");
    const findInput = page.locator("#ws-find-input");
    await expect(findInput).toBeVisible();
    const findPaddingRight = await findInput.evaluate((el) =>
      parseFloat(getComputedStyle(el).paddingRight),
    );
    expect(findPaddingRight).toBeGreaterThanOrEqual(60);
    await page.keyboard.press("Escape");
  });

  test("Delete, Backspace, multi-cell delete, and Undo/Redo handle in-cell images", async ({
    page,
  }) => {
    await openBlankSheet(page);
    const pngBuffer = await createSolidRedPngBuffer(page);

    // Click cell A1 so active cell is cleanly focused at (0, 0)
    const overlayer = page.locator(".x-spreadsheet-overlayer");
    const box = (await overlayer.boundingBox())!;
    await page.mouse.click(box.x + 110, box.y + 37);

    // Insert PNG into cell A1 via menu-insert filechooser
    await page.getByRole("menuitem", { name: "Insert" }).click();
    const chooserPromise = page.waitForEvent("filechooser");
    await page.getByRole("menuitem", { name: /Image in cell/i }).click();
    const chooser = await chooserPromise;
    await chooser.setFiles({
      name: "red-dot.png",
      mimeType: "image/png",
      buffer: pngBuffer,
    });

    await expect.poll(() => countRedPixelsInCellA1(page)).toBeGreaterThan(20);

    // Immediate Delete works without extra click (focus restored to grid)
    await page.keyboard.press("Delete");
    await expect.poll(() => countRedPixelsInCellA1(page)).toBe(0);

    // Ctrl+Z restores image, Ctrl+Y re-deletes
    await page.keyboard.press("Control+z");
    await expect.poll(() => countRedPixelsInCellA1(page)).toBeGreaterThan(20);

    await page.keyboard.press("Control+y");
    await expect.poll(() => countRedPixelsInCellA1(page)).toBe(0);

    // Restore and verify Backspace removes cell.image
    await page.keyboard.press("Control+z");
    await expect.poll(() => countRedPixelsInCellA1(page)).toBeGreaterThan(20);
    await page.keyboard.press("Backspace");
    await expect.poll(() => countRedPixelsInCellA1(page)).toBe(0);

    // Restore and verify multi-cell range delete removes cell.image
    await page.keyboard.press("Control+z");
    await expect.poll(() => countRedPixelsInCellA1(page)).toBeGreaterThan(20);
    await page.mouse.move(box.x + 110, box.y + 37);
    await page.mouse.down();
    await page.mouse.move(box.x + 210, box.y + 62);
    await page.mouse.up();
    await page.keyboard.press("Delete");
    await expect.poll(() => countRedPixelsInCellA1(page)).toBe(0);
  });

  test("autofill handle and drag preview render properly across Light, Dark, and OS-Dark", async ({
    page,
  }) => {
    await openBlankSheet(page);

    // Put seed value in A1
    const formulaInput = page.locator("#ws-formula-input");
    await formulaInput.fill("Seed");
    await formulaInput.press("Enter");

    const overlayer = page.locator(".x-spreadsheet-overlayer");
    const box = (await overlayer.boundingBox())!;
    const brSelector = page.locator(".x-spreadsheet-selectors .x-spreadsheet-selector").last();
    const corner = brSelector.locator(".x-spreadsheet-selector-corner");
    const autofill = brSelector.locator(".x-spreadsheet-selector-autofill");

    for (const theme of THEME_CASES) {
      await applyThemeCase(page, theme);

      // Select A1
      await page.mouse.click(box.x + 110, box.y + 37);
      await expect(corner).toBeVisible();
      const cb = (await corner.boundingBox())!;
      expect(cb.width).toBeGreaterThanOrEqual(8);
      expect(cb.height).toBeGreaterThanOrEqual(8);

      // Clicking corner without moving must NOT show autofill preview or commit autofill
      await page.mouse.click(cb.x + cb.width / 2, cb.y + cb.height / 2);
      await expect(autofill).not.toBeVisible();

      // Drag from corner down to A3
      await page.mouse.move(cb.x + cb.width / 2, cb.y + cb.height / 2);
      await page.mouse.down();
      await page.mouse.move(box.x + 110, box.y + 87, { steps: 5 });
      await expect(autofill).toBeVisible();

      const afStyles = await autofill.evaluate((el) => {
        const cs = getComputedStyle(el);
        return {
          borderTopStyle: cs.borderTopStyle,
          borderTopColor: cs.borderTopColor,
          boxSizing: cs.boxSizing,
        };
      });
      expect(afStyles.borderTopStyle).toBe("dashed");
      expect(afStyles.borderTopColor).not.toBe("rgba(0, 0, 0, 0.45)");
      expect(afStyles.boxSizing).toBe("border-box");

      // Drag back inside A1 -> autofill preview hides
      await page.mouse.move(box.x + 110, box.y + 37, { steps: 3 });
      await expect(autofill).not.toBeVisible();

      // Drag into top-left header (-1, -1) -> clamps cleanly, no stale box
      await page.mouse.move(box.x + 12, box.y + 10, { steps: 3 });
      await expect(autofill).not.toBeVisible();

      // Drag back down to A3 and release
      await page.mouse.move(box.x + 110, box.y + 87, { steps: 3 });
      await expect(autofill).toBeVisible();
      await page.mouse.up();
      await expect(autofill).not.toBeVisible();
    }

    // Confirm autofill committed into A3
    await page.mouse.click(box.x + 110, box.y + 87);
    await expect(formulaInput).toHaveValue("Seed");
  });

  test("RecoveryToast preserves 16px inline padding and warning tone colors", async ({ page }) => {
    await openBlankSheet(page);

    // Trigger neutral toast via Insert -> Textbox
    await page.getByRole("menuitem", { name: "Insert" }).click();
    await page.getByRole("menuitem", { name: "Textbox" }).click();
    const toast = page.locator('[role="status"].ui-dock');
    await expect(toast).toBeVisible();

    const neutralStyle = await toast.evaluate((el) => {
      const cs = getComputedStyle(el);
      return {
        paddingInlineStart: cs.paddingInlineStart,
        paddingInlineEnd: cs.paddingInlineEnd,
        paddingTop: cs.paddingTop,
        paddingBottom: cs.paddingBottom,
        borderColor: cs.borderTopColor,
        backgroundColor: cs.backgroundColor,
      };
    });
    expect(neutralStyle.paddingInlineStart).toBe("16px");
    expect(neutralStyle.paddingInlineEnd).toBe("16px");
    expect(neutralStyle.paddingTop).toBe("8px");
    expect(neutralStyle.paddingBottom).toBe("8px");

    // Dismiss neutral toast and trigger warning-tone toast via invalid image upload
    await page.getByRole("button", { name: /Dismiss notification/i }).click();
    await expect(toast).not.toBeVisible();

    await page.getByRole("menuitem", { name: "Insert" }).click();
    const chooserPromise = page.waitForEvent("filechooser");
    await page.getByRole("menuitem", { name: /Image in cell/i }).click();
    const chooser = await chooserPromise;
    await chooser.setFiles({
      name: "not-an-image.txt",
      mimeType: "text/plain",
      buffer: Buffer.from("hello world"),
    });

    await expect(toast).toBeVisible();
    const warningStyle = await toast.evaluate((el) => {
      const cs = getComputedStyle(el);
      return {
        borderColor: cs.borderTopColor,
        backgroundColor: cs.backgroundColor,
      };
    });
    expect(warningStyle.borderColor).not.toBe(neutralStyle.borderColor);
    expect(warningStyle.backgroundColor).not.toBe(neutralStyle.backgroundColor);
  });

  test("floating image and textbox never click through, steal editor focus, or delete cell text", async ({
    page,
  }) => {
    await openBlankSheet(page);

    const coordInput = page.locator("#ws-cell-coord-input");
    const formulaInput = page.locator("#ws-formula-input");
    const cellEditor = page.locator(".x-spreadsheet-editor");
    const overlayer = page.locator(".x-spreadsheet-overlayer");
    const box = (await overlayer.boundingBox())!;

    // Populate A1
    await page.mouse.click(box.x + 110, box.y + 37);
    await expect(coordInput).toHaveValue("A1");
    await formulaInput.fill("Keep A1");
    await formulaInput.press("Enter");

    // Select D4 and populate D4
    await page.mouse.click(box.x + 410, box.y + 112);
    await expect(coordInput).toHaveValue("D4");
    await formulaInput.fill("Keep D4");
    await formulaInput.press("Enter");

    // Re-select D4 (Enter moves selection down to D5)
    await page.mouse.click(box.x + 410, box.y + 112);
    await expect(coordInput).toHaveValue("D4");

    const assertNoClickThrough = async () => {
      await expect(coordInput).toHaveValue("D4");
      await expect(cellEditor).not.toBeVisible();
    };

    const dragBy = async (locator: import("@playwright/test").Locator, dx: number, dy: number) => {
      const bb = (await locator.boundingBox())!;
      const cx = bb.x + bb.width / 2;
      const cy = bb.y + bb.height / 2;
      await page.mouse.move(cx, cy);
      await page.mouse.down();
      await page.mouse.move(cx + dx, cy + dy, { steps: 6 });
      await page.mouse.up();
    };

    // 1. Insert floating image anchored at D4
    const pngBuffer = await createSolidRedPngBuffer(page);
    await page.getByRole("menuitem", { name: "Insert" }).click();
    const chooserPromise = page.waitForEvent("filechooser");
    await page.getByRole("menuitem", { name: /Image over cell/i }).click();
    const chooser = await chooserPromise;
    await chooser.setFiles({
      name: "floating-red.png",
      mimeType: "image/png",
      buffer: pngBuffer,
    });

    const floatingImg = page.locator('[aria-roledescription="Floating image"]');
    await expect(floatingImg).toBeVisible();
    await assertNoClickThrough();

    // Click, drag right/down, then drag left/up across cells
    await floatingImg.click();
    await assertNoClickThrough();
    await dragBy(floatingImg, 45, 30);
    await assertNoClickThrough();
    await dragBy(floatingImg, -60, -40);
    await assertNoClickThrough();

    // Drag SE & NW resize handles
    await dragBy(floatingImg.locator('[aria-label="Resize se"]'), 32, 24);
    await assertNoClickThrough();
    await dragBy(floatingImg.locator('[aria-label="Resize nw"]'), -16, -12);
    await assertNoClickThrough();

    // Inspector Dock actions on floating image
    const dock = page.getByRole("toolbar", { name: "Overlay object actions" });
    await expect(dock).toBeVisible();
    await dock.getByRole("button", { name: "Bring forward" }).click();
    await assertNoClickThrough();
    await dock.getByRole("button", { name: "Send backward" }).click();
    await assertNoClickThrough();
    await dock.getByRole("button", { name: "Delete object" }).click();
    await expect(floatingImg).not.toBeVisible();
    await assertNoClickThrough();

    // 2. Insert Textbox anchored at D4
    await page.getByRole("menuitem", { name: "Insert" }).click();
    await page.getByRole("menuitem", { name: "Textbox" }).click();
    const textbox = page.locator('[aria-roledescription="Textbox"]');
    await expect(textbox).toBeVisible();
    await assertNoClickThrough();

    // Click, drag right/down, then drag left/up across cells
    await textbox.click();
    await assertNoClickThrough();
    await dragBy(textbox, 50, 35);
    await assertNoClickThrough();
    await dragBy(textbox, -65, -45);
    await assertNoClickThrough();

    // Drag SE & NW resize handles
    await dragBy(textbox.locator('[aria-label="Resize se"]'), 40, 28);
    await assertNoClickThrough();
    await dragBy(textbox.locator('[aria-label="Resize nw"]'), -18, -14);
    await assertNoClickThrough();

    // Double-click textbox, type with Enter newline and Backspace
    await textbox.dblclick();
    const textarea = textbox.getByRole("textbox", { name: "Edit textbox content" });
    await expect(textarea).toBeVisible();
    await page.keyboard.press("Control+a");
    await page.keyboard.type("Line 1");
    await page.keyboard.press("Enter");
    await page.keyboard.type("Line 2X");
    await page.keyboard.press("Backspace");
    await expect(textarea).toHaveValue("Line 1\nLine 2");
    await assertNoClickThrough();

    // Inspector Dock actions on textbox (Bring forward, Send backward, Delete object)
    await dock.getByRole("button", { name: "Bring forward" }).click();
    await assertNoClickThrough();
    await dock.getByRole("button", { name: "Send backward" }).click();
    await assertNoClickThrough();
    await dock.getByRole("button", { name: "Delete object" }).click();
    await expect(textbox).not.toBeVisible();
    await assertNoClickThrough();

    // Underlying cell text in D4 and A1 must remain intact
    await expect(formulaInput).toHaveValue("Keep D4");
    await page.mouse.click(box.x + 110, box.y + 37);
    await expect(coordInput).toHaveValue("A1");
    await expect(formulaInput).toHaveValue("Keep A1");
  });

  test("sheet lifecycle keeps overlays isolated across add, delete, and restore", async ({
    page,
  }) => {
    await openBlankSheet(page);

    const textboxes = page.locator('[aria-roledescription="Textbox"]');
    const menuItems = page.locator(".x-spreadsheet-bottombar .x-spreadsheet-menu > li");
    const activeTab = page.locator(".x-spreadsheet-bottombar .x-spreadsheet-menu > li.active");
    const addSheetBtn = menuItems.first().locator(".x-spreadsheet-icon").first();
    const sheet1Tab = menuItems.filter({ hasText: /^Sheet1$/ });

    const insertTextboxWithText = async (content: string) => {
      await page.getByRole("menuitem", { name: "Insert" }).click();
      await page.getByRole("menuitem", { name: "Textbox" }).click();
      const box = textboxes.last();
      await expect(box).toBeVisible();
      await box.dblclick();
      const textarea = box.getByRole("textbox", { name: "Edit textbox content" });
      await expect(textarea).toBeVisible();
      await textarea.fill(content);
      await page.keyboard.press("Escape");
      await expect(box).toContainText(content);
    };

    // (a) Add a textbox on Sheet1, then click bottombar '+' to create sheet2
    await insertTextboxWithText("Sheet1 note");
    await expect(textboxes).toHaveCount(1);

    await addSheetBtn.click();
    await expect(activeTab).toHaveText("sheet2");
    // Immediately empty — without clicking Sheet1 first
    await expect(textboxes).toHaveCount(0);

    // Insert a textbox on sheet2 — must render immediately and stay isolated
    await insertTextboxWithText("Sheet2 note");
    await expect(textboxes).toHaveCount(1);
    await expect(textboxes.first()).toContainText("Sheet2 note");

    // Switching back to Sheet1 shows only Sheet1's textbox
    await sheet1Tab.click();
    await expect(activeTab).toHaveText("Sheet1");
    await expect(textboxes).toHaveCount(1);
    await expect(textboxes.first()).toContainText("Sheet1 note");

    // (b) Delete sheet2 via Edit menu, then restore via Ctrl+Shift+T
    const sheet2Tab = menuItems.filter({ hasText: /^sheet2$/ });
    await sheet2Tab.click();
    await expect(activeTab).toHaveText("sheet2");
    await expect(textboxes).toHaveCount(1);

    await page.getByRole("menuitem", { name: "Edit" }).click();
    await page.getByRole("menuitem", { name: /Delete Active Sheet/i }).click();
    await expect(activeTab).toHaveText("Sheet1");
    await expect(textboxes).toHaveCount(1);
    await expect(textboxes.first()).toContainText("Sheet1 note");

    // Restore closed sheet via Ctrl+Shift+T
    await page.keyboard.press("Control+Shift+t");
    await expect(activeTab).toHaveText("sheet2");
    await expect(textboxes).toHaveCount(1);
    await expect(textboxes.first()).toContainText("Sheet2 note");

    // (c) Delete sheet2 again, then click '+' to create a fresh sheet2 (no resurrection)
    await page.getByRole("menuitem", { name: "Edit" }).click();
    await page.getByRole("menuitem", { name: /Delete Active Sheet/i }).click();
    await expect(activeTab).toHaveText("Sheet1");

    await addSheetBtn.click();
    await expect(activeTab).toHaveText("sheet2");
    await expect(textboxes).toHaveCount(0);
  });

  test("scrollbars keep transparent inner track and full opacity across Light, Dark, and OS-Dark", async ({
    page,
  }) => {
    await openBlankSheet(page);

    for (const theme of THEME_CASES) {
      await applyThemeCase(page, theme);

      const hBar = page.locator(".x-spreadsheet-scrollbar.horizontal");
      const vBar = page.locator(".x-spreadsheet-scrollbar.vertical");
      const hInner = page.locator(".x-spreadsheet-scrollbar.horizontal > div");
      const vInner = page.locator(".x-spreadsheet-scrollbar.vertical > div");

      await expect(hBar).toHaveCSS("opacity", "1");
      await expect(vBar).toHaveCSS("opacity", "1");

      await expect(hInner).not.toHaveCSS("background-color", "rgb(221, 221, 221)");
      await expect(vInner).not.toHaveCSS("background-color", "rgb(221, 221, 221)");
      await expect(hInner).toHaveCSS("background-color", "rgba(0, 0, 0, 0)");
      await expect(vInner).toHaveCSS("background-color", "rgba(0, 0, 0, 0)");
    }
  });

  test("HomeScreen cards elevate above both resting card and page backdrop on hover across themes", async ({
    page,
  }) => {
    await page.goto("/");

    const backdrop = page.locator("div.bg-surface").first();
    const cards = [
      page.getByRole("button", { name: /New Spreadsheet/i }),
      page.getByRole("button", { name: /Open Spreadsheet/i }),
      page.locator('section[aria-labelledby="templates-heading"] button').first(),
    ];

    for (const theme of THEME_CASES) {
      await applyThemeCase(page, theme);

      const backdropBg = await backdrop.evaluate((el) => getComputedStyle(el).backgroundColor);

      for (const card of cards) {
        // Move pointer off cards so resting color is measured cleanly
        await page.mouse.move(10, 10);
        await expect
          .poll(() => card.evaluate((el) => getComputedStyle(el).backgroundColor))
          .toBeTruthy();
        const restingBg = await card.evaluate((el) => getComputedStyle(el).backgroundColor);

        await card.hover();
        await expect(card, `hovered ${theme.name} differs from resting`).not.toHaveCSS(
          "background-color",
          restingBg,
        );
        await expect(card, `hovered ${theme.name} differs from backdrop`).not.toHaveCSS(
          "background-color",
          backdropBg,
        );
      }
    }
  });

  test("drag Auto-Fill series, double-click fill handle, and Ctrl+E Flash Fill with undo", async ({
    page,
  }) => {
    await openBlankSheet(page);
    const coordInput = page.locator("#ws-cell-coord-input");
    const formulaInput = page.locator("#ws-formula-input");
    const overlayer = page.locator(".x-spreadsheet-overlayer");
    const box = (await overlayer.boundingBox())!;
    const brSelector = page.locator(".x-spreadsheet-selectors .x-spreadsheet-selector").last();
    const corner = brSelector.locator(".x-spreadsheet-selector-corner");

    // Seed A1=1, A2=2
    await page.mouse.click(box.x + 110, box.y + 37);
    await formulaInput.fill("1");
    await formulaInput.press("Enter");
    await page.mouse.click(box.x + 110, box.y + 62);
    await formulaInput.fill("2");
    await formulaInput.press("Enter");

    // Select A1:A2 and drag fill handle down to A5 -> 3, 4, 5
    await page.mouse.move(box.x + 110, box.y + 37);
    await page.mouse.down();
    await page.mouse.move(box.x + 110, box.y + 62);
    await page.mouse.up();
    await expect(corner).toBeVisible();
    const cb = (await corner.boundingBox())!;
    await page.mouse.move(cb.x + cb.width / 2, cb.y + cb.height / 2);
    await page.mouse.down();
    await page.mouse.move(box.x + 110, box.y + 142, { steps: 5 });
    await page.mouse.up();

    await page.mouse.click(box.x + 110, box.y + 142);
    await expect(formulaInput).toHaveValue("5");

    // Double-click fill handle on B1 ("=A1*10") to fill down matching A1:A5
    await coordInput.fill("B1");
    await coordInput.press("Enter");
    await formulaInput.fill("=A1*10");
    await formulaInput.press("Enter");
    await coordInput.fill("B1");
    await coordInput.press("Enter");
    const cb2 = (await corner.boundingBox())!;
    await page.mouse.dblclick(cb2.x + cb2.width / 2, cb2.y + cb2.height / 2);
    await coordInput.fill("B5");
    await coordInput.press("Enter");
    await expect(formulaInput).toHaveValue("=A5*10");

    // Flash Fill via Ctrl+E: C1="Alice Smith", C2="Bob Jones", D1="Alice", D2="" -> "Bob"
    await coordInput.fill("C1");
    await coordInput.press("Enter");
    await formulaInput.fill("Alice Smith");
    await formulaInput.press("Enter");
    await coordInput.fill("C2");
    await coordInput.press("Enter");
    await formulaInput.fill("Bob Jones");
    await formulaInput.press("Enter");
    await coordInput.fill("D1");
    await coordInput.press("Enter");
    await formulaInput.fill("Alice");
    await formulaInput.press("Enter");
    // Now click D2 (blank) next to C1:C2 so focus is on the grid
    await coordInput.fill("D2");
    await coordInput.press("Enter");
    await page.mouse.click(box.x + 440, box.y + 62);
    await page.keyboard.press("Control+e");
    await expect(formulaInput).toHaveValue("Bob");

    // Ctrl+Z undoes Flash Fill in a single step
    await page.keyboard.press("Control+z");
    await expect(formulaInput).toHaveValue("");
  });

  test("searches and selects custom Khmer/English font without overwriting active cell", async ({
    page,
  }) => {
    await openBlankSheet(page);
    const formulaInput = page.locator("#ws-formula-input");
    await formulaInput.fill("KeepMe");
    await formulaInput.press("Enter");

    const overlayer = page.locator(".x-spreadsheet-overlayer");
    const box = (await overlayer.boundingBox())!;
    await page.mouse.click(box.x + 110, box.y + 37);
    await expect(formulaInput).toHaveValue("KeepMe");

    // Open toolbar font dropdown and search "Siemreap"
    const fontBtn = page
      .locator(".x-spreadsheet-toolbar-btn")
      .filter({ hasText: /Angkor|Arial|Source/i })
      .first();
    await fontBtn.click();
    const searchInput = page.locator('input[aria-label="Search fonts"]');
    await expect(searchInput).toBeVisible();
    await searchInput.fill("Siemreap");
    await page
      .locator(".x-spreadsheet-dropdown-font .x-spreadsheet-item", { hasText: "Siemreap" })
      .click();

    // Active cell text must remain intact
    await expect(formulaInput).toHaveValue("KeepMe");

    // Insert a textbox and verify grouped font picker
    await page.getByRole("menuitem", { name: "Insert" }).click();
    await page.getByRole("menuitem", { name: "Textbox" }).click();
    const tbFontSelect = page.locator('select[aria-label="Textbox font"]');
    await expect(tbFontSelect).toBeVisible();
    await tbFontSelect.selectOption("Battambang");
    await expect(tbFontSelect).toHaveValue("Battambang");
  });

  test("textbox horizontal and vertical alignment buttons keep textarea focus and export to .xlsx", async ({
    page,
  }) => {
    await page.addInitScript(() => {
      delete (window as unknown as Record<string, unknown>).showSaveFilePicker;
    });
    await openBlankSheet(page);
    await page.getByRole("menuitem", { name: "Insert" }).click();
    await page.getByRole("menuitem", { name: "Textbox" }).click();

    const textbox = page.locator('[aria-roledescription="Textbox"]');
    await expect(textbox).toBeVisible();
    await textbox.dblclick();

    const textarea = textbox.getByRole("textbox", { name: "Edit textbox content" });
    await expect(textarea).toBeVisible();
    await textarea.fill("Hello");

    const dock = page.getByRole("toolbar", { name: "Overlay object actions" });
    const alignCenter = dock.getByRole("button", { name: "Align center" });
    const alignMiddle = dock.getByRole("button", { name: "Align middle" });

    await alignCenter.click();
    await expect(textarea).toBeFocused();
    await expect(textarea).toHaveValue("Hello");
    await expect(alignCenter).toHaveAttribute("aria-pressed", "true");

    await alignMiddle.click();
    await expect(textarea).toBeFocused();
    await expect(textarea).toHaveValue("Hello");
    await expect(alignMiddle).toHaveAttribute("aria-pressed", "true");

    await page.keyboard.press("Escape");
    const displayBox = textbox.locator("> div").first();
    await expect(displayBox).toHaveCSS("text-align", "center");
    await expect(displayBox).toHaveCSS("justify-content", "center");

    // Verify exported .xlsx persists algn="ctr" and anchor="ctr"
    const dlPromise = page.waitForEvent("download");
    await page.getByRole("button", { name: /Save \(\.xlsx\)/i }).click();
    const dl = await dlPromise;
    const savedPath = await dl.path();
    const savedBytes = fs.readFileSync(savedPath!);
    const CFB =
      (XLSX as unknown as { default?: { CFB: typeof XLSX.CFB } }).default?.CFB ?? XLSX.CFB;
    const cfb = CFB.read(new Uint8Array(savedBytes), { type: "array" });
    const drawingXml = new TextDecoder().decode(
      CFB.find(cfb, "/xl/drawings/drawing1.xml")!.content as Uint8Array,
    );
    expect(drawingXml).toContain('algn="ctr"');
    expect(drawingXml).toContain('anchor="ctr"');

    // Narrow viewport: dock wraps without overflowing viewport width
    await page.setViewportSize({ width: 420, height: 700 });
    await textbox.click();
    await expect(dock).toBeVisible();
    const dockBox = (await dock.boundingBox())!;
    expect(dockBox.x).toBeGreaterThanOrEqual(0);
    expect(dockBox.x + dockBox.width).toBeLessThanOrEqual(420);
  });

  test("opens wide/tall .xlsx with right-side table, reloads immediately, and restores session", async ({
    page,
  }) => {
    const ws: XLSX.WorkSheet = {
      A1: { t: "n", v: 100 },
      A2: { t: "n", v: 80 },
      B1: { t: "n", f: "RANK(A1,$A$1:$A$2)", v: 1 },
      AQ1: { t: "s", v: "RightTableHeader" },
      BS18: { t: "s", v: "FarRightCorner" },
      A125: { t: "s", v: "BottomRow" },
      "!ref": "A1:BS125",
    };
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Main");
    const buf = Buffer.from(XLSX.write(wb, { bookType: "xlsx", type: "array" }) as ArrayBuffer);

    await page.addInitScript(() => {
      delete (window as unknown as Record<string, unknown>).showOpenFilePicker;
    });
    await page.goto("/");
    const chooserPromise = page.waitForEvent("filechooser");
    await page.getByRole("button", { name: /Open Spreadsheet/i }).click();
    const chooser = await chooserPromise;
    await chooser.setFiles({
      name: "wide-report.xlsx",
      mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      buffer: buf,
    });
    await expect(page.locator("#spreadsheet-grid")).toBeVisible();

    // Give immediate open-time IDB write a brief tick, then reload WITHOUT editing
    await page.waitForTimeout(300);
    await page.reload();
    await expect(page.getByText(/Restore Previous Session/i)).toBeVisible();
    await page.getByRole("button", { name: /Restore Session/i }).click();
    await expect(page.locator("#spreadsheet-grid")).toBeVisible();

    const coordInput = page.locator("#ws-cell-coord-input");
    const formulaInput = page.locator("#ws-formula-input");
    await coordInput.fill("AQ1");
    await coordInput.press("Enter");
    await expect(formulaInput).toHaveValue("RightTableHeader");

    await coordInput.fill("BS18");
    await coordInput.press("Enter");
    await expect(formulaInput).toHaveValue("FarRightCorner");

    await coordInput.fill("A125");
    await coordInput.press("Enter");
    await expect(formulaInput).toHaveValue("BottomRow");

    await coordInput.fill("B1");
    await coordInput.press("Enter");
    await expect(formulaInput).toHaveValue("=RANK(A1,$A$1:$A$2)");
  });

  test("preserves Excel theme/freeze/conditionalFormatting/calcPr on surgical save and warns on structural fallback", async ({
    page,
  }) => {
    const enc = new TextEncoder();
    const dec = new TextDecoder("utf-8");

    const wb = XLSX.utils.book_new();
    const ws1: XLSX.WorkSheet = {
      A1: { t: "s", v: "Item" },
      B1: { t: "n", v: 10 },
      B2: { t: "n", f: "B1*2", v: 20 },
      "!ref": "A1:B2",
    };
    XLSX.utils.book_append_sheet(wb, ws1, "Data");
    const CFB =
      (XLSX as unknown as { default?: { CFB: typeof XLSX.CFB } }).default?.CFB ?? XLSX.CFB;
    const raw = new Uint8Array(XLSX.write(wb, { bookType: "xlsx", type: "array" }) as ArrayBuffer);
    const cfb = CFB.read(raw, { type: "array" });

    const themeEntry = CFB.find(cfb, "/xl/theme/theme1.xml");
    const themeXml = dec
      .decode(themeEntry!.content as Uint8Array)
      .replace(/name="[^"]*"/, 'name="SurgicalTheme"');
    CFB.utils.cfb_add(cfb, "/xl/theme/theme1.xml", enc.encode(themeXml));
    CFB.utils.cfb_add(
      cfb,
      "/xl/calcChain.xml",
      enc.encode(
        `<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="B2" i="1"/></calcChain>`,
      ),
    );
    const wbRelsEntry = CFB.find(cfb, "/xl/_rels/workbook.xml.rels");
    CFB.utils.cfb_add(
      cfb,
      "/xl/_rels/workbook.xml.rels",
      enc.encode(
        dec
          .decode(wbRelsEntry!.content as Uint8Array)
          .replace(
            "</Relationships>",
            `<Relationship Id="rIdCalc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>`,
          ),
      ),
    );
    const s1Entry = CFB.find(cfb, "/xl/worksheets/sheet1.xml");
    let s1Xml = dec.decode(s1Entry!.content as Uint8Array);
    s1Xml = s1Xml.replace(
      "<sheetData>",
      `<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetData>`,
    );
    s1Xml = s1Xml.replace(
      "</sheetData>",
      `</sheetData><conditionalFormatting sqref="B1:B10"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>0</formula></cfRule></conditionalFormatting>`,
    );
    CFB.utils.cfb_add(cfb, "/xl/worksheets/sheet1.xml", enc.encode(s1Xml));
    const buf = Buffer.from(
      CFB.write(cfb, { fileType: "zip", type: "array", compression: true }) as number[],
    );

    await page.addInitScript(() => {
      delete (window as unknown as Record<string, unknown>).showOpenFilePicker;
      delete (window as unknown as Record<string, unknown>).showSaveFilePicker;
    });
    await page.goto("/");
    const chooserPromise = page.waitForEvent("filechooser");
    await page.getByRole("button", { name: /Open Spreadsheet/i }).click();
    const chooser = await chooserPromise;
    await chooser.setFiles({
      name: "surgical.xlsx",
      mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      buffer: buf,
    });
    await expect(page.locator("#spreadsheet-grid")).toBeVisible();

    // Edit B1 -> 25, reload, restore session, and Save (.xlsx)
    const coordInput = page.locator("#ws-cell-coord-input");
    const formulaInput = page.locator("#ws-formula-input");
    await coordInput.fill("B1");
    await coordInput.press("Enter");
    await formulaInput.fill("25");
    await formulaInput.press("Enter");
    await page.waitForTimeout(1900);

    await page.reload();
    await page.getByRole("button", { name: /Restore Session/i }).click();
    await expect(page.locator("#spreadsheet-grid")).toBeVisible();

    const dlPromise = page.waitForEvent("download");
    await page.getByRole("button", { name: /Save \(\.xlsx\)/i }).click();
    const dl = await dlPromise;
    const dlPath = await dl.path();
    const fs = await import("node:fs");
    const savedBytes = new Uint8Array(fs.readFileSync(dlPath!));
    const savedCfb = CFB.read(savedBytes, { type: "array" });

    expect(dec.decode(CFB.find(savedCfb, "/xl/theme/theme1.xml")!.content as Uint8Array)).toContain(
      'name="SurgicalTheme"',
    );
    const savedS1 = dec.decode(
      CFB.find(savedCfb, "/xl/worksheets/sheet1.xml")!.content as Uint8Array,
    );
    expect(savedS1).toContain('state="frozen"');
    expect(savedS1).toContain("<conditionalFormatting");
    expect(savedS1).toContain("<v>25</v>");
    expect(dec.decode(CFB.find(savedCfb, "/xl/workbook.xml")!.content as Uint8Array)).toContain(
      'fullCalcOnLoad="1"',
    );
    expect(CFB.find(savedCfb, "/xl/calcChain.xml")).toBeNull();

    // Add a sheet tab (+), reload, restore, save -> triggers rebuild fallback warning toast
    const menuItems = page.locator(".x-spreadsheet-bottombar .x-spreadsheet-menu > li");
    await menuItems.first().locator(".x-spreadsheet-icon").first().click();
    await expect(menuItems).toHaveCount(3);
    await page.waitForTimeout(1900);
    await page.reload();
    await page.getByRole("button", { name: /Restore Session/i }).click();
    await expect(page.locator("#spreadsheet-grid")).toBeVisible();

    const dl2Promise = page.waitForEvent("download");
    await page.getByRole("button", { name: /Save \(\.xlsx\)/i }).click();
    await dl2Promise;
    await expect(page.locator('[role="status"].ui-dock')).toContainText(/standard rebuild/i);
  });

  test("formula assist tooltip, autocomplete, and syntax highlight mirror work in Formula Bar", async ({
    page,
  }) => {
    await openBlankSheet(page);
    const formulaInput = page.locator("#ws-formula-input");
    await formulaInput.click();
    await formulaInput.pressSequentially("=AVE");

    // Autocomplete listbox appears and Tab accepts AVERAGE(
    await expect(page.locator('.ws-formula-assist [role="listbox"]')).toBeVisible();
    await formulaInput.press("Tab");
    await expect(formulaInput).toHaveValue("=AVERAGE(");
    await expect(formulaInput).toBeFocused();

    // Syntax mirror displays highlighted tokens
    await expect(page.locator(".ws-formula-mirror .ws-syn-fn")).toHaveText("AVERAGE");

    // Tooltip shows active parameter number1, advances to number2 after comma
    const tooltip = page.locator('.ws-formula-assist [role="tooltip"]');
    await expect(tooltip).toBeVisible();
    await expect(tooltip.locator(".ws-arg-active")).toHaveText("number1");
    await formulaInput.pressSequentially("10, ");
    await expect(tooltip.locator(".ws-arg-active")).toContainText("number2");

    // First Escape dismisses tooltip without losing focus or clearing formula
    await formulaInput.press("Escape");
    await expect(tooltip).toBeHidden();
    await expect(formulaInput).toBeFocused();
    await expect(formulaInput).toHaveValue("=AVERAGE(10, ");

    // Second Escape reverts draft
    await formulaInput.press("Escape");
    await expect(formulaInput).toHaveValue("");
  });

  test("power navigation, Name Box range jump, row-header Shift+Click, and formula pointing", async ({
    page,
  }) => {
    await openBlankSheet(page);
    const coordInput = page.locator("#ws-cell-coord-input");
    const formulaInput = page.locator("#ws-formula-input");

    // Populate A1:A5 via Formula Bar
    for (let r = 1; r <= 5; r++) {
      await coordInput.fill(`A${r}`);
      await coordInput.press("Enter");
      await formulaInput.fill(String(r * 10));
      await formulaInput.press("Enter");
    }

    // Jump to A1 and use Ctrl+Down to reach A5
    await coordInput.fill("A1");
    await coordInput.press("Enter");
    await page.keyboard.press("ControlOrMeta+ArrowDown");
    await expect(coordInput).toHaveValue("A5");

    // Name Box supports ranges like A1:B3
    await page.keyboard.press("ControlOrMeta+g");
    await expect(coordInput).toBeFocused();
    await coordInput.fill("A1:B3");
    await coordInput.press("Enter");
    await expect(coordInput).toHaveValue("A1:B3");

    // Row header Shift+Click selects full rows 1:2 in formula pointing
    await coordInput.fill("B1");
    await coordInput.press("Enter");
    await formulaInput.click();
    await formulaInput.pressSequentially("=SUM(");
    await expect(formulaInput).toBeFocused();

    const overlayer = page.locator(".x-spreadsheet-overlayer").first();
    const box = await overlayer.boundingBox();
    expect(box).not.toBeNull();
    // Click Row 1 header (x inside row header width 60, y inside row 1)
    await page.mouse.click(box!.x + 30, box!.y + 38);
    // Shift+Click Row 2 header
    await page.keyboard.down("Shift");
    await page.mouse.click(box!.x + 30, box!.y + 63);
    await page.keyboard.up("Shift");
    await expect(formulaInput).toBeFocused();
    await expect(formulaInput).toHaveValue("=SUM(1:2");

    // F4 toggles $1:$2
    await formulaInput.press("F4");
    await expect(formulaInput).toHaveValue("=SUM($1:$2");
    await formulaInput.press("Enter");
  });

  test("print preview defaults to black-on-white paper even in dark mode", async ({ page }) => {
    await openBlankSheet(page);
    await applyThemeCase(page, { dataTheme: "dark", colorScheme: "dark" });

    const formulaInput = page.locator("#ws-formula-input");
    await formulaInput.fill("Header Text");
    await formulaInput.press("Enter");

    await page.keyboard.press("ControlOrMeta+p");
    await expect(page.getByRole("heading", { name: /Print/i })).toBeVisible();

    const colors = await page.evaluate(() => {
      const td = document.querySelector(".print-page-content td") as HTMLElement | null;
      if (!td) return null;
      const cs = getComputedStyle(td);
      return { color: cs.color, bg: cs.backgroundColor, scheme: cs.colorScheme };
    });
    expect(colors).not.toBeNull();
    expect(colors!.color).toBe("rgb(0, 0, 0)");
    expect(colors!.bg).toBe("rgb(255, 255, 255)");
    expect(colors!.scheme).toBe("light");
  });
});
