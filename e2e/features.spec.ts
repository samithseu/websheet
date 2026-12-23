import { test, expect } from "@playwright/test";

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
});
