import type { Hono } from 'hono';
import { createAnnualApiRouter } from '../worker/src/index';

/**
 * 将 ITEIAnnual 挂载进 scstriker/ITEINav (nav.sensor-cloud.org) 主 Worker 的零侵入适配器。
 * - 自动继承 ITEINav 顶层 Better Auth 会话鉴权中间件（未登录请求已在顶层拦截为 302/401）
 * - 为 /annual/* 局部允许 blob:/data: 图片预览下载，同时维持 script-src 'self'; style-src 'self' 零退化
 */
export function mountIteiAnnualIntoNav(navApp: Hono<any>): void {
  navApp.use('/annual/*', async (c, next) => {
    await next();
    c.header(
      'Content-Security-Policy',
      "default-src 'self'; script-src 'self'; style-src 'self'; img-src 'self' data: blob:; connect-src 'self'; base-uri 'none'; frame-ancestors 'none'; form-action 'self'"
    );
  });

  navApp.route('/api/annual', createAnnualApiRouter());
}
