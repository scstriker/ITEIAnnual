# ITEIAnnual 自动部署手册（`annual.sensor-cloud.org`）

本工程采用与 `scstriker/ITEIPPT`（`slides.sensor-cloud.org`）和 `scstriker/mdes-platform`（`mdes.sensor-cloud.org`）一致的 **单 Cloudflare Worker + Workers Static Assets + GitHub Actions `git push` 自动部署** 架构。

## 1. 部署拓扑

| 组件 | 配置值 | 说明 |
| :--- | :--- | :--- |
| Worker 名称 | `itei-annual` | 定义于根目录 `wrangler.jsonc`，免费版即可（Office 解析与打包全部在浏览器完成，Worker 单次 CPU `< 2ms`） |
| 自动绑定子域名 | `https://annual.sensor-cloud.org` | `wrangler.jsonc` 配置 `"custom_domain": true`，首次部署时 Cloudflare 自动在 `sensor-cloud.org` 下创建 DNS 记录与 SSL 证书 |
| 边缘保护 | `workers_dev: false`, `preview_urls: false` | 禁用 `*.workers.dev` 旁路，强制只通过 `annual.sensor-cloud.org` 访问 |
| 自动触发条件 | `git push origin main` | `.github/workflows/deploy-cloudflare.yml` 自动跑通 `typecheck -> vitest (89项) -> vite build -> wrangler deploy -> 边缘健康探活` |

## 2. 一次性仓库 Secret 配置

在 GitHub 仓库 `Settings -> Secrets and variables -> Actions -> New repository secret` 中填入：

- **`CLOUDFLARE_API_TOKEN`**（必填）：可在 Cloudflare 后台创建或复用已有部署 Token，需包含以下三项权限：
  1. `Account -> Workers Scripts -> Edit`
  2. `Zone (sensor-cloud.org) -> Workers Routes -> Edit`
  3. `Zone (sensor-cloud.org) -> DNS -> Edit`（`custom_domain: true` 自动绑定 `annual.sensor-cloud.org` 必需）
- **`CLOUDFLARE_ACCOUNT_ID`**（选填）：不填时流水线会通过 `/client/v4/accounts` 自动解析唯一账号 ID。

## 3. `git push` 触发上线

在解压后的工程目录直接执行：

```bash
# 方式 A：使用内置一键脚本（若本机已登录 gh CLI，会自动创建私有库 scstriker/ITEIAnnual 并推送）
bash scripts/push-and-deploy.sh scstriker/ITEIAnnual

# 方式 B：标准 Git 命令推送至任意指定仓库
git remote add origin https://github.com/scstriker/ITEIAnnual.git
git push -u origin main
```

推送后约 60–90 秒，GitHub Actions 完成部署并通过边缘探活校验，`https://annual.sensor-cloud.org` 即可直接访问。

## 4. 可选配置（Zero Trust Access 与大模型密钥）

1. **接入 `ITEINav` 统一认证（Cloudflare Zero Trust Access）**：
   - 在 Cloudflare Zero Trust `Access -> Applications` 新增 Self-hosted 应用 `annual.sensor-cloud.org`（认证源选 `ITEINav` OIDC 或邮箱验证码）；
   - 将生成的 `AUD` 与 Team Domain 填入 `wrangler.jsonc` 的 `CF_ACCESS_AUD` 与 `CF_ACCESS_TEAM_DOMAIN` 后 `git commit & push` 即可。
   - 将 `iteinav-integration/iteinav-portal-card.json`（`standaloneHref: "https://annual.sensor-cloud.org"`）加入 `ITEINav` 门户导航页。
2. **可选大模型语义增强密钥**（不配置时 Web App 自动以浏览器离线确定性引擎完整运行）：
   ```bash
   npx wrangler secret put GEMINI_API_KEY
   ```
