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
});
