import { expect, test, type Page } from "@playwright/test";

async function gotoAppPage(page: Page, path: string) {
  await page.goto(path, { waitUntil: "domcontentloaded" });
  await expect(page.locator("main")).toBeVisible();
  await page.waitForLoadState("load", { timeout: 5_000 }).catch(() => undefined);
}

test("首页把业务信号转成可解释工作流路径", async ({ page }) => {
  await gotoAppPage(page, "/");

  await expect(page.getByRole("heading", { name: "不是展示页，是把业务异常推入工作流的操作台。" })).toBeVisible();
  await expect(page.getByRole("button", { name: /PPC 异常/ })).toHaveAttribute("aria-pressed", "true");

  await page.getByRole("button", { name: /选品不确定/ }).click();

  await expect(page.locator(".route-verdict")).toContainText("选品判断链");
  await expect(page.locator(".decision-map")).toContainText("VOC 证据");
  await expect(page.locator(".decision-ledgers")).toContainText("生成机会评分卡");
});

test("工作流编排页返回中文路由、节点和下一步动作", async ({ page }) => {
  await gotoAppPage(page, "/app/workflows");

  await expect(page.locator(".planner-verdict")).toContainText("运营纠偏链");
  await expect(page.locator(".planner-verdict")).toContainText("触发依据");
  await expect(page.locator(".node-canvas")).toContainText("电商数据洞察");
  await expect(page.locator(".input-ledger")).toContainText("补齐输入：订单 CSV");

  await page.getByRole("button", { name: "上新规划" }).click();

  await expect(page.locator(".planner-verdict")).toContainText("上市增长链");
  await expect(page.locator(".node-canvas")).toContainText("ICP 用户画像");
});

test("Skill 资产库支持搜索、筛选和选中详情", async ({ page }) => {
  await gotoAppPage(page, "/app/skills");

  await expect(page.getByRole("heading", { name: "浏览已入库、可路由、可验证的能力节点。" })).toBeVisible();
  await page.getByRole("searchbox", { name: "搜索 Skill 资产" }).fill("PPC");

  const ppcCard = page.locator(".catalog-card", { hasText: "so-amazon-ppc-analyzer" });
  await expect(ppcCard).toBeVisible();
  await ppcCard.click();

  await expect(page.locator(".selected-skill-panel")).toContainText("so-amazon-ppc-analyzer");
  await expect(page.locator(".catalog-insight")).toContainText("匹配结果");
});

test("视觉系统使用 Lute 配色并保持稳定字号层级", async ({ page }) => {
  await gotoAppPage(page, "/");

  const homeMetrics = await page.evaluate(() => {
    const root = getComputedStyle(document.documentElement);
    const body = getComputedStyle(document.body);
    const hero = getComputedStyle(document.querySelector(".hero-copy h1") as HTMLElement);
    const lede = getComputedStyle(document.querySelector(".hero-lede") as HTMLElement);
    const eyebrow = getComputedStyle(document.querySelector(".eyebrow") as HTMLElement);
    const signalMetric = getComputedStyle(document.querySelector(".signal-button strong") as HTMLElement);

    return {
      fortuneRed: root.getPropertyValue("--fortune-red").trim().toLowerCase(),
      bgPage: root.getPropertyValue("--bg-page").trim().toLowerCase(),
      fontFamily: body.fontFamily,
      heroSize: Number.parseFloat(hero.fontSize),
      ledeSize: Number.parseFloat(lede.fontSize),
      eyebrowSize: Number.parseFloat(eyebrow.fontSize),
      signalMetricSize: Number.parseFloat(signalMetric.fontSize)
    };
  });

  expect(homeMetrics.fortuneRed).toBe("#d75c70");
  expect(homeMetrics.bgPage).toBe("#fdf8f6");
  expect(homeMetrics.fontFamily.toLowerCase()).not.toContain("noto serif");
  expect(homeMetrics.fontFamily.toLowerCase()).not.toContain("songti");
  expect(homeMetrics.heroSize).toBeGreaterThan(homeMetrics.ledeSize * 2);
  expect(homeMetrics.ledeSize).toBeGreaterThan(homeMetrics.eyebrowSize);
  expect(homeMetrics.signalMetricSize).toBeGreaterThan(homeMetrics.ledeSize);

  await gotoAppPage(page, "/app");

  const appMetrics = await page.evaluate(() => {
    const title = getComputedStyle(document.querySelector(".app-topbar h1") as HTMLElement);
    const kpi = getComputedStyle(document.querySelector(".command-kpi-card strong") as HTMLElement);
    const body = getComputedStyle(document.querySelector(".command-kpi-card p") as HTMLElement);

    return {
      titleSize: Number.parseFloat(title.fontSize),
      kpiSize: Number.parseFloat(kpi.fontSize),
      bodySize: Number.parseFloat(body.fontSize)
    };
  });

  expect(appMetrics.titleSize).toBeGreaterThan(appMetrics.kpiSize);
  expect(appMetrics.kpiSize).toBeGreaterThan(appMetrics.bodySize);
});

test("核心页面在移动端没有横向溢出", async ({ page, isMobile }) => {
  test.skip(!isMobile, "移动端项目专用断言。");

  for (const path of ["/", "/app/workflows", "/app/skills"]) {
    await gotoAppPage(page, path);
    await expect
      .poll(async () =>
        page.evaluate(() => document.documentElement.scrollWidth <= document.documentElement.clientWidth + 1)
      )
      .toBe(true);
  }
});
