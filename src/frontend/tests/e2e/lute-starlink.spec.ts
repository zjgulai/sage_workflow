import { expect, test } from "@playwright/test";

test("首页把业务信号转成可解释工作流路径", async ({ page }) => {
  await page.goto("/");

  await expect(page.getByRole("heading", { name: "不是展示页，是把业务异常推入工作流的操作台。" })).toBeVisible();
  await expect(page.getByRole("button", { name: /PPC 异常/ })).toHaveAttribute("aria-pressed", "true");

  await page.getByRole("button", { name: /选品不确定/ }).click();

  await expect(page.locator(".route-verdict")).toContainText("选品判断链");
  await expect(page.locator(".decision-map")).toContainText("VOC 证据");
  await expect(page.locator(".decision-ledgers")).toContainText("生成机会评分卡");
});

test("工作流编排页返回中文路由、节点和下一步动作", async ({ page }) => {
  await page.goto("/app/workflows");

  await expect(page.locator(".planner-verdict")).toContainText("运营纠偏链");
  await expect(page.locator(".planner-verdict")).toContainText("触发依据");
  await expect(page.locator(".node-canvas")).toContainText("电商数据洞察");
  await expect(page.locator(".input-ledger")).toContainText("补齐输入：订单 CSV");

  await page.getByRole("button", { name: "上新规划" }).click();

  await expect(page.locator(".planner-verdict")).toContainText("上市增长链");
  await expect(page.locator(".node-canvas")).toContainText("ICP 用户画像");
});

test("Skill 资产库支持搜索、筛选和选中详情", async ({ page }) => {
  await page.goto("/app/skills");

  await expect(page.getByRole("heading", { name: "浏览已入库、可路由、可验证的能力节点。" })).toBeVisible();
  await page.getByRole("searchbox", { name: "搜索 Skill 资产" }).fill("PPC");

  const ppcCard = page.locator(".catalog-card", { hasText: "so-amazon-ppc-analyzer" });
  await expect(ppcCard).toBeVisible();
  await ppcCard.click();

  await expect(page.locator(".selected-skill-panel")).toContainText("so-amazon-ppc-analyzer");
  await expect(page.locator(".catalog-insight")).toContainText("匹配结果");
});

test("核心页面在移动端没有横向溢出", async ({ page, isMobile }) => {
  test.skip(!isMobile, "移动端项目专用断言。");

  for (const path of ["/", "/app/workflows", "/app/skills"]) {
    await page.goto(path);
    await expect
      .poll(async () =>
        page.evaluate(() => document.documentElement.scrollWidth <= document.documentElement.clientWidth + 1)
      )
      .toBe(true);
  }
});
