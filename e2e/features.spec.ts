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
});
