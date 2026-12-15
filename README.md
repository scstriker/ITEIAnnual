# ITEIAnnual · 年度工作总结自动归并与三端生成工作台

面向机械工业仪器仪表综合技术经济研究所（ITEI）的通用年度报告生成 Web App 工具。支持任意员工导入 1–12 月考评表（`.xlsx`）或在线粘贴补录月度记录，自动执行跨月项目语义消歧、原型裂变追踪与工时守恒对账，提供类 Word 修订红线溯源预览、Excel 四表预览与 16:9 PPT 画布预览，并在浏览器端同源导出 `年度总结.xlsx`、《仪综所年度考核表》清稿版/原生修订版 `.docx` 及仪综所 16:9 母版述职 `.pptx`。

## 快速开发与验证

```bash
npm install
npm test                 # 运行 13 套 Vitest TDD 与三端同源验收测试（89 项断言）
npm run dev              # 本地启动 Web App 工作台 (:3000)
npm run build            # 构建独立域名生产包 (dist/)
```

## `git push` 自动部署至 `https://annual.sensor-cloud.org`

仓库已预置 `.github/workflows/deploy-cloudflare.yml` 与 `wrangler.jsonc`（绑定 `annual.sensor-cloud.org` Custom Domain，禁用 `workers.dev` 旁路）：

1. 在 GitHub 仓库 Actions Secrets 配置 `CLOUDFLARE_API_TOKEN`。
2. 推送 `main` 分支即自动跑通测试并上线 `https://annual.sensor-cloud.org`：
   ```bash
   bash scripts/push-and-deploy.sh scstriker/ITEIAnnual
   ```

详细权限与 Cloudflare Access / `ITEINav` 门户挂载说明见 `docs/cloudflare-deployment.md` 与 `docs/WORKLOG.md`。
