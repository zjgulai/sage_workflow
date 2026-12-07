import { test, expect } from "@playwright/test";

const BASE = "/zh";

test.describe("Sage Store Workflow - E2E Smoke Tests", () => {
  test("首页加载成功", async ({ page }) => {
    await page.goto(BASE);
    await expect(page.locator("h1")).toContainText("让业务问题直接进入可执行链路");
  });

  test("根路径重定向到中文首页", async ({ page }) => {
    await page.goto("/");
    await expect(page).toHaveURL(/\/zh$/);
    await expect(page.locator("h1")).toContainText("让业务问题直接进入可执行链路");
  });

  test("非法 locale 不渲染首页", async ({ page }) => {
    const response = await page.goto("/no-such-route");
    expect(response?.status()).toBe(404);
  });

  test("首页六域卡片渲染", async ({ page }) => {
    await page.goto(BASE);
    await expect(page.locator(".capability-card")).toHaveCount(6);
  });

  test("导航到业务场景", async ({ page }) => {
    await page.goto(BASE);
    await page.click('a[href="/zh/catalog"]');
    await expect(page.locator("h1")).toContainText("业务场景");
  });

  test("业务场景搜索功能", async ({ page }) => {
    await page.goto(`${BASE}/catalog`);
    const searchInput = page.locator('input[placeholder*="搜索 Skill 名称"]');
    await searchInput.fill("选品");
    await expect(page.locator(".skill-card").first()).toBeVisible();
    const cards = page.locator(".skill-card");
    const count = await cards.count();
    expect(count).toBeGreaterThan(0);
  });

  test("导航到业务连廊", async ({ page }) => {
    await page.goto(BASE);
    await page.click('a[href="/zh/workflows"]');
    await expect(page.locator("h1")).toContainText("业务连廊");
  });

  test("导航到知识图谱", async ({ page }) => {
    await page.goto(BASE);
    await page.click('a[href="/zh/graph"]');
    await expect(page.locator("h1")).toContainText("知识图谱");
  });

  test("导航到链上对话", async ({ page }) => {
    await page.goto(BASE);
    await page.click('a[href="/zh/chat"]');
    await expect(page.locator("h1")).toContainText("链上对话");
  });

  test("执行工作台入口可用", async ({ page }) => {
    await page.goto(`${BASE}/run`);
    const nameInput = page.locator('input[placeholder*="工作区名称"]');
    await expect(nameInput).toBeVisible();
  });

  test("Sanbao 官方技能市场加载真实编译目录", async ({ page }) => {
    await page.goto(`${BASE}/market`);
    await expect(page.locator("h1")).toContainText("Sanbao 官方技能市场");
    await expect(page.locator(".sb-source-url-code")).toContainText("/api/market/v1/skills.json");
    await expect(page.locator(".market-skill-card").first()).toBeVisible();
    await expect(page.getByText(/S5 强契约: 72\/72 \(100(?:\.0)?%\)/)).toBeVisible();
    await expect(page.getByText(/实证徽章: 72\/72 \(100(?:\.0)?%\)/)).toBeVisible();
  });

  test("Sanbao 市场展示 V2+ 协议徽章与装配预检", async ({ page }) => {
    await page.goto(`${BASE}/market?search=accio-mcp-cli`);
    const card = page.locator(".market-skill-card").first();
    await expect(card).toBeVisible();
    await expect(card.locator(".sb-protocol-chip.connector").first()).toContainText("ali1688-mcp");
    await expect(card.locator(".sb-protocol-chip.eval").first()).toContainText("L1");
    await expect(card.locator(".sb-protocol-chip.muted").first()).toContainText("Hit@1");
    await expect(card.getByText(/强契约|契约待补/).first()).toBeVisible();
    await expect(card.getByText(/策略/).first()).toBeVisible();

    await card.getByRole("button", { name: "预检与源码" }).click();
    const drawer = page.locator(".xs-drawer");
    await expect(drawer).toBeVisible();
    await expect(drawer.locator(".sb-protocol-detail")).toContainText("连接器依赖");
    await expect(drawer.locator(".sb-protocol-detail")).toContainText("ali1688-mcp");
    await expect(drawer.locator(".sb-protocol-detail")).toContainText("推荐专家");
    await expect(drawer.locator(".sb-protocol-detail")).toContainText("实证徽章");
    await expect(drawer.locator(".sb-protocol-detail")).toContainText("routing_hit1");
    await expect(drawer.locator(".sb-protocol-detail")).toContainText("契约状态");
    await expect(drawer.locator(".sb-protocol-detail")).toContainText("typed_contract");
    await expect(drawer.locator(".sb-protocol-detail")).toContainText("policy_classified");
  });

  test("诊断中心展示实时就绪指标", async ({ page }) => {
    await page.goto(`${BASE}/diagnostic`);
    await expect(page.locator("h1")).toContainText("诊断中心");
    await expect(page.locator(".stat-card").first()).toBeVisible({ timeout: 15000 });
    await expect(page.getByText("可执行技能 S5 强契约")).toBeVisible();
    await expect(page.getByText("72 / 72").first()).toBeVisible();
    await expect(page.getByText("可执行技能实证徽章")).toBeVisible();
  });

  test("生命周期精炼工作台与 Sanbao 待物化队列可用", async ({ page }) => {
    await page.goto(`${BASE}/lifecycle`);
    await expect(page.locator("h1")).toContainText("Skill 精炼与全生命周期工作台");
    await expect(page.getByRole("button", { name: /导入外部 Skill/ })).toBeVisible();
    await page.getByRole("button", { name: /Sanbao 待物化队列/ }).click();
    await expect(page.locator("table.data-table")).toBeVisible();
  });
});
