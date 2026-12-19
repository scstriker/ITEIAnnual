import { Hono } from 'hono';
import {
  cloneResponseWithSecurityHeaders,
  createAnnualApiRouter,
  STRICT_CSP_HEADER,
  type AnnualRouterOptions,
  type AnnualWorkerEnv,
} from '../worker/src/index';

export interface TeamAccount {
  id: string;
  username: string;
  email: string;
  role: 'admin' | 'user' | string;
  active: boolean;
  name?: string;
}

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

/**
 * Zero-Hono host subpath handler designed for `scstriker/ITEINav` (`worker/team/app.ts` `routeTeam`).
 * - Dispatches `/api/annual` and `/api/annual/*` directly to `createAnnualApiRouter` while injecting
 *   the pre-authenticated `TeamAccount` as `contextUser` (`c.set('user', account)`).
 * - Serves `/annual` and `/annual/*` static assets via `env.ASSETS` (when bound) with strict security headers.
 * - Returns `null` for non-matching paths so the host Worker continues routing normally.
 */
export async function handleIteiAnnualSubpath(
  request: Request,
  env: AnnualWorkerEnv,
  account: TeamAccount | null = null,
  options: AnnualRouterOptions = {},
): Promise<Response | null> {
  const pathname = new URL(request.url).pathname;

  if (pathname === '/api/annual' || pathname.startsWith('/api/annual/')) {
    const subpathApp = new Hono<{
      Bindings: AnnualWorkerEnv;
      Variables: { user: TeamAccount | null };
    }>();
    subpathApp.use('*', async (c, next) => {
      c.set('user', account ?? null);
      await next();
    });
    subpathApp.route('/api/annual', createAnnualApiRouter(options));
    const res = await subpathApp.fetch(request, env);
    return cloneResponseWithSecurityHeaders(res, true);
  }

  if (pathname === '/annual' || pathname.startsWith('/annual/')) {
    if (env.ASSETS && typeof env.ASSETS.fetch === 'function') {
      const assetRes = await env.ASSETS.fetch(request);
      return cloneResponseWithSecurityHeaders(assetRes, false);
    }
    return null;
  }

  return null;
}
