import { test, expect } from "@playwright/test";
import AxeBuilder from "@axe-core/playwright";

test.describe("WebSheet WCAG 2.2 AA, Privacy & Performance", () => {
  test("zero external network requests during navigation and editing", async ({ page }) => {
    const externalRequests: string[] = [];
    page.on("request", (req) => {
      const url = req.url();
      if (
        !url.startsWith("http://127.0.0.1:3000") &&
        !url.startsWith("blob:") &&
        !url.startsWith("data:")
      ) {
        externalRequests.push(url);
      }
    });

    await page.goto("/");
    await page.getByRole("button", { name: /New Spreadsheet/i }).click();
    await page.waitForTimeout(300);
    expect(externalRequests).toEqual([]);
  });

  test("passes WCAG 2.2 AA axe checks on HomeScreen & Editor in Light and Dark themes", async ({
    page,
  }) => {
    for (const theme of ["light", "dark"] as const) {
      await page.goto("/");
      await page.evaluate((t) => {
        document.documentElement.dataset.theme = t;
      }, theme);
      await page.waitForTimeout(150);

      const homeResults = await new AxeBuilder({ page })
        .withTags(["wcag2a", "wcag2aa", "wcag21aa", "wcag22aa"])
        .analyze();
      const homeBlocking = homeResults.violations.filter(
        (v) => v.impact === "critical" || v.impact === "serious",
      );
      expect(homeBlocking, `HomeScreen ${theme} violations`).toEqual([]);

      await page.getByRole("button", { name: /New Spreadsheet/i }).click();
      await expect(page.locator("#spreadsheet-grid")).toBeVisible();
      await page.waitForTimeout(200);

      const editorResults = await new AxeBuilder({ page })
        .withTags(["wcag2a", "wcag2aa", "wcag21aa", "wcag22aa"])
        .exclude("#spreadsheet-grid canvas")
        .analyze();
      const editorBlocking = editorResults.violations.filter(
        (v) => v.impact === "critical" || v.impact === "serious",
      );
      expect(editorBlocking, `Editor ${theme} violations`).toEqual([]);
    }
  });

  test("zero canvas backing-store reallocations during scroll", async ({ page }) => {
    await page.goto("/");
    await page.getByRole("button", { name: /New Spreadsheet/i }).click();
    await expect(page.locator("#spreadsheet-grid canvas")).toBeVisible();

    await page.evaluate(() => {
      const canvas = document.querySelector("#spreadsheet-grid canvas") as HTMLCanvasElement;
      const wDesc = Object.getOwnPropertyDescriptor(HTMLCanvasElement.prototype, "width")!;
      const hDesc = Object.getOwnPropertyDescriptor(HTMLCanvasElement.prototype, "height")!;
      let hits = 0;
      Object.defineProperty(canvas, "width", {
        get() {
          return wDesc.get!.call(this);
        },
        set(v) {
          hits++;
          wDesc.set!.call(this, v);
        },
      });
      Object.defineProperty(canvas, "height", {
        get() {
          return hDesc.get!.call(this);
        },
        set(v) {
          hits++;
          hDesc.set!.call(this, v);
        },
      });
      (window as unknown as { __canvasResizeHits: () => number }).__canvasResizeHits = () => hits;
    });

    const box = await page.locator("#spreadsheet-grid").boundingBox();
    if (box) {
      await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
      await page.mouse.wheel(0, 400);
      await page.waitForTimeout(150);
      await page.mouse.wheel(0, -200);
      await page.waitForTimeout(150);
    }

    const hits = await page.evaluate(() =>
      (window as unknown as { __canvasResizeHits: () => number }).__canvasResizeHits(),
    );
    expect(hits).toBe(0);
  });

  test("passes WCAG 2.2 AA on HomeScreen with primary action button hovered in Light and Dark themes", async ({
    page,
  }) => {
    for (const theme of ["light", "dark"] as const) {
      await page.goto("/");
      await page.evaluate((t) => {
        document.documentElement.dataset.theme = t;
      }, theme);

      const newSheetCard = page.getByRole("button", { name: /New Spreadsheet/i });
      const restingBg = await newSheetCard.evaluate((el) => getComputedStyle(el).backgroundColor);
      await newSheetCard.hover();
      await expect(newSheetCard).not.toHaveCSS("background-color", restingBg);

      const results = await new AxeBuilder({ page })
        .withTags(["wcag2a", "wcag2aa", "wcag21aa", "wcag22aa"])
        .analyze();
      const blocking = results.violations.filter(
        (v) => v.impact === "critical" || v.impact === "serious",
      );
      expect(blocking, `HomeScreen hovered ${theme} violations`).toEqual([]);
    }
  });

  test("zero canvas backing-store reallocations across wheel scroll, edit, undo, and redo", async ({
    page,
  }) => {
    await page.goto("/");
    await page.getByRole("button", { name: /New Spreadsheet/i }).click();
    await expect(page.locator("#spreadsheet-grid canvas")).toBeVisible();

    await page.evaluate(() => {
      const canvas = document.querySelector("#spreadsheet-grid canvas") as HTMLCanvasElement;
      const wDesc = Object.getOwnPropertyDescriptor(HTMLCanvasElement.prototype, "width")!;
      const hDesc = Object.getOwnPropertyDescriptor(HTMLCanvasElement.prototype, "height")!;
      let hits = 0;
      Object.defineProperty(canvas, "width", {
        get() {
          return wDesc.get!.call(this);
        },
        set(v) {
          hits++;
          wDesc.set!.call(this, v);
        },
      });
      Object.defineProperty(canvas, "height", {
        get() {
          return hDesc.get!.call(this);
        },
        set(v) {
          hits++;
          hDesc.set!.call(this, v);
        },
      });
      (window as unknown as { __canvasResizeHits: () => number }).__canvasResizeHits = () => hits;
    });

    const box = (await page.locator("#spreadsheet-grid").boundingBox())!;
    await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
    await page.mouse.wheel(0, 400);
    await page.waitForTimeout(100);
    await page.mouse.wheel(0, -400);
    await page.waitForTimeout(100);

    // Edit cell A1
    const overlayer = page.locator(".x-spreadsheet-overlayer");
    const oBox = (await overlayer.boundingBox())!;
    await page.mouse.click(oBox.x + 110, oBox.y + 37);
    const formulaInput = page.locator("#ws-formula-input");
    await formulaInput.fill("BackingStoreCheck");
    await formulaInput.press("Enter");
    await page.waitForTimeout(100);

    // Undo and redo
    await page.mouse.click(oBox.x + 110, oBox.y + 37);
    await page.keyboard.press("Control+z");
    await page.waitForTimeout(100);
    await page.keyboard.press("Control+y");
    await page.waitForTimeout(100);

    const hits = await page.evaluate(() =>
      (window as unknown as { __canvasResizeHits: () => number }).__canvasResizeHits(),
    );
    expect(hits).toBe(0);
  });

  test("zero canvas clearRect redraws while dragging a floating overlay", async ({ page }) => {
    await page.goto("/");
    await page.getByRole("button", { name: /New Spreadsheet/i }).click();
    await expect(page.locator("#spreadsheet-grid canvas")).toBeVisible();

    // Insert a floating image overlay
    const base64 = await page.evaluate(() => {
      const c = document.createElement("canvas");
      c.width = 24;
      c.height = 24;
      const ctx = c.getContext("2d")!;
      ctx.fillStyle = "#ff0000";
      ctx.fillRect(0, 0, 24, 24);
      return c.toDataURL("image/png").split(",")[1];
    });
    const pngBuffer = Buffer.from(base64, "base64");

    await page.getByRole("menuitem", { name: "Insert" }).click();
    const chooserPromise = page.waitForEvent("filechooser");
    await page.getByRole("menuitem", { name: /Image over cell/i }).click();
    const chooser = await chooserPromise;
    await chooser.setFiles({
      name: "drag-perf.png",
      mimeType: "image/png",
      buffer: pngBuffer,
    });

    const floatingImg = page.locator('[aria-roledescription="Floating image"]');
    await expect(floatingImg).toBeVisible();
    await floatingImg.click();
    await page.waitForTimeout(150);

    // Instrument clearRect on the grid canvas
    await page.evaluate(() => {
      const canvas = document.querySelector("#spreadsheet-grid canvas") as HTMLCanvasElement;
      const ctx = canvas.getContext("2d")!;
      const origClearRect = ctx.clearRect.bind(ctx);
      let clearCount = 0;
      ctx.clearRect = (...args: Parameters<CanvasRenderingContext2D["clearRect"]>) => {
        clearCount += 1;
        return origClearRect(...args);
      };
      (window as unknown as { __canvasClearHits: () => number }).__canvasClearHits = () =>
        clearCount;
    });

    const bb = (await floatingImg.boundingBox())!;
    const cx = bb.x + bb.width / 2;
    const cy = bb.y + bb.height / 2;
    await page.mouse.move(cx, cy);
    await page.mouse.down();
    await page.mouse.move(cx + 80, cy + 50, { steps: 10 });
    await page.mouse.move(cx + 120, cy + 90, { steps: 10 });
    await page.mouse.up();
    await page.waitForTimeout(100);

    const clearHits = await page.evaluate(() =>
      (window as unknown as { __canvasClearHits: () => number }).__canvasClearHits(),
    );
    expect(clearHits).toBe(0);
  });

  test("selecting bundled Khmer and English fonts triggers zero external requests and passes WCAG 2.2 AA", async ({
    page,
  }) => {
    const externalRequests: string[] = [];
    page.on("request", (req) => {
      const url = req.url();
      if (
        !url.startsWith("http://127.0.0.1:3000") &&
        !url.startsWith("blob:") &&
        !url.startsWith("data:")
      ) {
        externalRequests.push(url);
      }
    });

    await page.goto("/");
    await page.getByRole("button", { name: /New Spreadsheet/i }).click();
    await expect(page.locator("#spreadsheet-grid")).toBeVisible();

    const fontBtn = page
      .locator(".x-spreadsheet-toolbar-btn")
      .filter({ hasText: /Angkor|Battambang|Arial|Source/i })
      .first();
    await fontBtn.click();
    const searchInput = page.locator('input[aria-label="Search fonts"]');
    await expect(searchInput).toBeVisible();

    for (const theme of ["light", "dark"] as const) {
      await page.evaluate((t) => {
        document.documentElement.dataset.theme = t;
      }, theme);
      const results = await new AxeBuilder({ page })
        .include(".x-spreadsheet-dropdown-font")
        .withTags(["wcag2a", "wcag2aa", "wcag21aa", "wcag22aa"])
        .analyze();
      const blocking = results.violations.filter(
        (v) => v.impact === "critical" || v.impact === "serious",
      );
      expect(blocking, `Font dropdown ${theme} violations`).toEqual([]);
    }

    await searchInput.fill("Battambang");
    await page
      .locator(".x-spreadsheet-dropdown-font .x-spreadsheet-item", { hasText: "Battambang" })
      .click();
    await fontBtn.click();
    await searchInput.fill("Inter");
    await page
      .locator(".x-spreadsheet-dropdown-font .x-spreadsheet-item", { hasText: /^Inter$/ })
      .click();
    await page.waitForTimeout(250);
    expect(externalRequests).toEqual([]);
  });

  test("selected textbox alignment toolbar passes WCAG 2.2 AA in light and dark themes", async ({
    page,
  }) => {
    await page.goto("/");
    await page.getByRole("button", { name: /New Spreadsheet/i }).click();
    await expect(page.locator("#spreadsheet-grid")).toBeVisible();

    await page.getByRole("menuitem", { name: "Insert" }).click();
    await page.getByRole("menuitem", { name: "Textbox" }).click();
    const dock = page.getByRole("toolbar", { name: "Overlay object actions" });
    await expect(dock).toBeVisible();

    for (const theme of ["light", "dark"] as const) {
      await page.evaluate((t) => {
        document.documentElement.dataset.theme = t;
      }, theme);
      const results = await new AxeBuilder({ page })
        .include('[aria-label="Overlay object actions"]')
        .withTags(["wcag2a", "wcag2aa", "wcag21aa", "wcag22aa"])
        .analyze();
      const blocking = results.violations.filter(
        (v) => v.impact === "critical" || v.impact === "serious",
      );
      expect(blocking, `Textbox dock ${theme} violations`).toEqual([]);
    }
  });
});
