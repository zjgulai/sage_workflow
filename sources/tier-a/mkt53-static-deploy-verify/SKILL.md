---
name: mkt53-static-deploy-verify
description: Deploy and verify the mkt53 Vite static dashboard on Tencent Cloud without disturbing other apps. Use when working on mkt53 production deployment, post-deploy smoke/E2E, shared nginx checks, or mkt.lute-tlz-dddd.top release validation.
---

# mkt53 Static Deploy And Verify

Use this skill for mkt53 production deployment or post-deploy verification on the shared Tencent Cloud Lighthouse host.

## Source Evidence

- 2026-05-31 mkt53 deployment: initialized dependencies, verified shared Docker/nginx environment, deployed only `/opt/mkt53/html/`, and confirmed `mkt.lute-tlz-dddd.top` with smoke checks.
- 2026-05-31 mkt53 post-deploy E2E: production Playwright checks found mobile overflow, fixed `MarketTrend` and `ReportsPage`, redeployed, then passed 16/16 desktop/mobile route checks.
- 2026-05-09 AI video deployment incident on the same server: static/Next.js asset sync and Docker mount mistakes caused production breakage, showing that shared nginx/container deployments need explicit mount and no-pollution checks.

## Scope

This workflow is intentionally narrow:

- Project root: `/Users/pray/project/mkt53`
- App root: `/Users/pray/project/mkt53/app`
- Production URL: `https://mkt.lute-tlz-dddd.top`
- Server: `ubuntu@101.34.52.232`
- SSH key: project-local `ai_video.pem`; verify mode `600`; never commit or print private key material.
- Static host path: `/opt/mkt53/html/`
- Shared nginx container: `ai_video_nginx`
- Compose file: `/opt/ai-video/deploy/lighthouse/docker-compose.prod.yml`
- Nginx config: `/opt/ai-video/deploy/lighthouse/nginx.conf`
- Container mount expected: `/opt/mkt53/html:/var/www/mkt53:ro`

Do not modify or restart unrelated services. Only recreate nginx when the mkt53 nginx server block or mount config has actually changed and `nginx -t` passes.

## Preflight

1. Confirm repository and key state:
   ```bash
   cd /Users/pray/project/mkt53
   git status --short
   test -f ai_video.pem && chmod 600 ai_video.pem
   ```

2. Confirm app dependencies and scripts:
   ```bash
   cd /Users/pray/project/mkt53/app
   npm ci
   npm run test
   npm run lint
   npm audit
   npm run build
   ```

3. If UI changed, run local E2E before deploying:
   ```bash
   npm run test:e2e
   ```

## Remote Boundary Check

Before deploying, verify the remote mapping instead of assuming it:

```bash
ssh -i /Users/pray/project/mkt53/ai_video.pem ubuntu@101.34.52.232 \
  "docker ps --format 'table {{.Names}}\t{{.Status}}\t{{.Image}}' && \
   grep -n 'mkt.lute-tlz-dddd.top\|/var/www/mkt53\|/opt/mkt53/html' \
     /opt/ai-video/deploy/lighthouse/nginx.conf \
     /opt/ai-video/deploy/lighthouse/docker-compose.prod.yml"
```

Expected facts:

- `ai_video_nginx` is running.
- `mkt.lute-tlz-dddd.top` has its own server block.
- nginx root points at `/var/www/mkt53`.
- compose binds `/opt/mkt53/html` read-only into the nginx container.

If these facts are false, stop and inspect. Do not deploy by guessing paths.

## Deploy

Use the project script; it already runs the production gate and rsyncs only the static build:

```bash
cd /Users/pray/project/mkt53/app
npm run deploy:prod
```

Expected behavior:

- Runs `test`, `lint`, `npm audit`, and `build`.
- Syncs `dist/` to `ubuntu@101.34.52.232:/opt/mkt53/html/` with delete semantics.
- Does not restart Docker containers.
- Does not touch `/opt/ai-video` except when a separate nginx config change is explicitly required.

## Production Verification

Run the built-in smoke first:

```bash
cd /Users/pray/project/mkt53/app
npm run smoke:prod
```

Then verify nginx and the live host:

```bash
ssh -i /Users/pray/project/mkt53/ai_video.pem ubuntu@101.34.52.232 \
  "docker exec ai_video_nginx nginx -t && \
   stat -c '%y %n' /opt/mkt53/html/index.html"

curl -I https://mkt.lute-tlz-dddd.top
```

For route-level production E2E, use Playwright from `app/` so module resolution finds `app/node_modules`:

```bash
cd /Users/pray/project/mkt53/app
node - <<'NODE'
const { chromium } = require('@playwright/test');

const base = 'https://mkt.lute-tlz-dddd.top';
const routes = [
  '/',
  '/#/market',
  '/#/market/trend',
  '/#/competition',
  '/#/users',
  '/#/industry',
  '/#/ai-assistant',
  '/#/reports',
];
const viewports = [
  ['desktop', { width: 1440, height: 900 }],
  ['mobile', { width: 390, height: 844 }],
];

(async () => {
  const browser = await chromium.launch();
  const failures = [];
  for (const [name, viewport] of viewports) {
    for (const route of routes) {
      const page = await browser.newPage({ viewport });
      const events = [];
      page.on('console', msg => {
        if (msg.type() === 'error') events.push(`console: ${msg.text()}`);
      });
      page.on('pageerror', err => events.push(`pageerror: ${err.message}`));
      page.on('response', res => {
        const status = res.status();
        const url = res.url();
        if (status >= 400 && !url.includes('favicon')) {
          events.push(`http ${status}: ${url}`);
        }
      });
      await page.goto(`${base}${route}`, { waitUntil: 'networkidle' });
      await page.waitForTimeout(500);
      const overflow = await page.evaluate(() =>
        document.documentElement.scrollWidth - document.documentElement.clientWidth
      );
      const titleVisible = await page.locator('h1, h2, [data-page-title]').first().isVisible().catch(() => false);
      if (!titleVisible || overflow > 1 || events.length) {
        failures.push({ route, viewport: name, titleVisible, overflow, events });
      }
      await page.close();
    }
  }
  await browser.close();
  if (failures.length) {
    console.error(JSON.stringify(failures, null, 2));
    process.exit(1);
  }
  console.log(`passed ${routes.length * viewports.length}/${routes.length * viewports.length}`);
})();
NODE
```

## Failure Handling

- If `npm run deploy:prod` fails before rsync, do not manually copy `dist/`; fix the failing gate.
- If only production E2E fails, reproduce locally with the same route and viewport before editing.
- If mobile overflow appears, inspect the exact overflowing element. Prefer responsive layout fixes over global `overflow-x-hidden`.
- If `nginx -t` fails, do not reload or recreate the nginx container.
- If the remote mapping is missing, stop and read compose/nginx config; do not create new containers or paths unless explicitly requested.

## Done Criteria

Report these facts before closing:

- Git commit/push status if code changed.
- `npm run deploy:prod` result.
- `npm run smoke:prod` result.
- Production route E2E pass count and checked viewports.
- `docker exec ai_video_nginx nginx -t` result.
- `curl -I https://mkt.lute-tlz-dddd.top` HTTP status.
- Confirmation that only `/opt/mkt53/html/` was updated unless nginx config changes were explicitly part of the task.
