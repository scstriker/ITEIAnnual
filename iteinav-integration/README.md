# 部署与接入 `scstriker/ITEINav` 指南

本工程同时支持 **独立 Cloudflare Worker 部署（推荐：`annual.sensor-cloud.org` + `ITEINav` 门户卡片跳转）** 与 **同仓直装嵌入 `scstriker/ITEINav`（`nav.sensor-cloud.org/annual/`）** 两种生产形态。

## 形态 A：同仓直装合入 `https://github.com/scstriker/ITEINav`

1. 在本地克隆私有仓库 `scstriker/ITEINav` 后，于本工程目录执行：
   ```bash
   npm ci
   npm test
   npm run build:iteinav
   node scripts/integrate-into-iteinav.mjs --target ../ITEINav
   ```
2. 在 `ITEINav/src/index.ts` 中添加两行挂载：
   ```ts
   import { mountIteiAnnualIntoNav } from './modules/annual/mount';
   mountIteiAnnualIntoNav(app);
   ```
3. 在 `ITEINav` 门户主页卡片列表引入 `public/iteinav-apps.annual.json`（指向 `/annual/`），执行 `npx wrangler deploy` 即可自动复用 `ITEINav` 的 Better Auth 登录会话。

## 形态 B：独立单 Worker 部署（与 `ITEIPPT` / `ITEIWhisper v2` 同构）

1. 配置密钥（二选一或同时配置，未配置时前端自动以离线确定性引擎工作）：
   ```bash
   npx wrangler secret put GEMINI_API_KEY
   # 或接入所内 4x RTX 4090 本地 Qwen 服务（通过 Cloudflare Tunnel 暴露给 Worker）：
   npx wrangler secret put LLM_BASE_URL
   npx wrangler secret put LLM_API_KEY
   ```
2. 构建并发布至 `annual.sensor-cloud.org`：
   ```bash
   npm run build
   npx wrangler deploy
   ```
3. 在 `ITEINav` 应用门户添加 `standaloneHref: "https://annual.sensor-cloud.org"` 入口卡片并绑定 Cloudflare Access OIDC 策略。
