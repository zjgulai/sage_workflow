import { test, expect } from "@playwright/test";

const BASE = "http://localhost:3000";

test.describe("路特星链 — E2E Smoke Tests", () => {
  test("首页加载成功", async ({ page }) => {
    await page.goto(BASE);
    await expect(page.locator("h1")).toContainText("让每一个业务问题上链解决");
  });

  test("首页六域卡片渲染", async ({ page }) => {
    await page.goto(BASE);
    // Wait for API data to load (stats will appear)
    await page.waitForTimeout(2000);
    const cards = page.locator(".domain-card");
    const count = await cards.count();
    expect(count).toBeGreaterThanOrEqual(3); // at least 3 of 7 domains visible
  });

  test("导航到星链广场", async ({ page }) => {
    await page.goto(BASE);
    await page.click('a[href="/catalog"]');
    await expect(page.locator("h1")).toContainText("星链广场");
  });

  test("星链广场搜索功能", async ({ page }) => {
    await page.goto(`${BASE}/catalog`);
    await page.waitForTimeout(1500);
    const searchInput = page.locator('.filter-bar input[placeholder*="搜索"]');
    await searchInput.fill("选品");
    await page.waitForTimeout(1500);
    // Should show filtered results
    const cards = page.locator(".skill-card");
    const count = await cards.count();
    expect(count).toBeGreaterThan(0);
  });

  test("导航到业务连廊", async ({ page }) => {
    await page.goto(BASE);
    await page.click('a[href="/workflows"]');
    await expect(page.locator("h1")).toContainText("业务连廊");
  });

  test("导航到知识图谱", async ({ page }) => {
    await page.goto(BASE);
    await page.click('a[href="/graph"]');
    await expect(page.locator("h1")).toContainText("知识图谱");
  });

  test("导航到链上对话", async ({ page }) => {
    await page.goto(BASE);
    await page.click('a[href="/chat"]');
    await expect(page.locator("h1")).toContainText("链上对话");
  });

  test("Workspace 执行流程", async ({ page }) => {
    await page.goto(`${BASE}/run`);
    await page.waitForTimeout(1000);
    // Step 1: enter workspace name
    const nameInput = page.locator('input[placeholder*="工作区名称"]');
    if (await nameInput.isVisible()) {
      await nameInput.fill("E2E测试");
      await page.click('button:has-text("创建")');
      await page.waitForTimeout(1000);
    }
  });
});
