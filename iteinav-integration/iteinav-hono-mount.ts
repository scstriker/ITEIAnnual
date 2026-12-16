import type { Hono } from 'hono';
import {
  createAnnualApiRouter,
  STRICT_CSP_HEADER,
  type AnnualRouterOptions,
} from '../worker/src/index';

/**
 * 将 ITEIAnnual 挂载进 scstriker/ITEINav (nav.sensor-cloud.org) 主 Worker 的零侵入适配器。
 * - 自动继承 ITEINav 顶层 Better Auth 会话鉴权中间件（自动识别 `c.get('user')` 预认证上下文并实行按账号配额与身份隔离）
 * - 为 /annual/* 局部允许 blob:/data: 图片预览下载，同时维持 script-src 'self'; style-src 'self' 零退化安全响应头
 */
// eslint-disable-next-line @typescript-eslint/no-explicit-any
export function mountIteiAnnualIntoNav(navApp: Hono<any>, options?: AnnualRouterOptions): void {
  navApp.use('/annual/*', async (c, next) => {
    await next();
    c.header('X-Content-Type-Options', 'nosniff');
    c.header('X-Frame-Options', 'DENY');
    c.header('Referrer-Policy', 'strict-origin-when-cross-origin');
    c.header('Content-Security-Policy', STRICT_CSP_HEADER);
  });

  navApp.route('/api/annual', createAnnualApiRouter(options));
}
