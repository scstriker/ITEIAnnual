# ITEIAnnual 开发说明

仪综所（ITEI）月度工作总结自动合并、类 Word 修订溯源预览与三端（`年度总结.xlsx`、符合《仪综所年度考核表》排版规范的 `.docx`、仪综所 16:9 母版 `.pptx`）同源编译系统。

## 先读

1. `docs/PRD.md`：功能需求（`FR-xxx`）、非功能需求（`NFR-xxx`）与第一性原理边界定义
2. `docs/TECH_SPEC.md`：确定性项目演进有向图（`CanonicalAnnualLedger`）、OOXML 字节级规范、Cloudflare Worker 10ms 架构边界与 `ITEINav` 接入契约
3. `docs/ACCEPTANCE.md`：验收条件（`AC-xxx`）与自动化 TDD 测试套件映射
4. `design/itei/AGENTS.md`：仪综所跨端视觉规范（深海蓝 `#044470` + 每屏至多一处一抹红 `#b81c27` + 24px 45° 斜切 + 0px 直角无阴影 + 无内联样式通过严苛 CSP）

## 常用命令

```bash
npm test                     # 运行全量 Vitest TDD 单元测试与真实样本端到端测试
npm run typecheck            # TypeScript 严格类型门禁
npm run build                # 构建独立 Worker 前端产物 (dist/)
npm run build:iteinav        # 构建挂载于 nav.sensor-cloud.org/annual/ 的子路径产物 (dist-iteinav/)
npm run generate:sample      # 基于陈实 2026 年 1-10 月真实月报生成四件套实测样本
npm run integrate:iteinav    # 将本模块一键补丁集成至本地克隆的 scstriker/ITEINav 仓库
```

## 工程红线

- 遵循 `git → plan → goal + TDD`：一切变更以 `src/core/contract.ts` 为单一类型事实源，先建立验收测试，再推进实现。
- 算术守恒红线：`totalAnnualDays === sum(categories[1..8].reconciledDays)` 必须通过代码级不变量校验，禁止由大模型口算工时总和。
- 安全与 CSP 红线：禁止在前端硬编码任何大模型 API Key；禁止在 React 组件中使用内联 `style={{...}}` 属性，确保 100% 兼容 `nav.sensor-cloud.org` 的 `style-src 'self'` CSP。
