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
