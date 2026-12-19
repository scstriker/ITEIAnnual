/**
 * ITEIAnnual Cloudflare Worker Entry & Composable Hono Sub-Router (`worker/src/index.ts`).
 *
 * Dual deployment modes:
 * 1. Standalone Worker (`annual.sensor-cloud.org`): handles `/api/annual/*`, rejects unknown `/api/*`,
 *    and delegates SPA assets to `env.ASSETS.fetch(request)` with strict security headers.
 * 2. Embedded inside `scstriker/ITEINav` (`nav.sensor-cloud.org/annual`):
 *    mounts directly via `iteiNavApp.route('/api/annual', createAnnualApiRouter())`.
 */

import { Hono, type Context } from 'hono';

import {
  extractContextUser,
  isDevBypassAllowed,
  verifyRequestOrigin,
  verifyZeroTrustRequest,
  type AuthEnv,
  type AuthResult,
} from './auth';
import {
  detectProviderAvailability,
  LlmInputValidationError,
  LlmUpstreamError,
  proxyDisambiguate,
  proxySynthesize,
  redactSecrets,
  validateDisambiguateRequest,
  validateSynthesizeRequest,
  type LlmEnv,
} from './llmProxy';
import {
  checkAndConsumeAccountQuota,
  QuotaConfigurationError,
  QuotaGuardDO,
  type DurableObjectNamespaceLike,
  type QuotaEnv,
} from './quota';

export { QuotaGuardDO } from './quota';

export interface AnnualWorkerEnv extends AuthEnv, LlmEnv, QuotaEnv {
  QUOTA_GUARD?: DurableObjectNamespaceLike;
  ASSETS?: {
    fetch(request: Request): Promise<Response>;
  };
}

export interface AnnualRouterOptions {
  fetchImpl?: typeof fetch;
  now?: () => number;
}

export const MAX_JSON_PAYLOAD_BYTES = 512 * 1024; // 512 KB strict ceiling

export const STRICT_CSP_HEADER =
  "default-src 'self'; script-src 'self'; style-src 'self'; img-src 'self' data: blob:; connect-src 'self'; frame-ancestors 'none'; base-uri 'self'; form-action 'self'; object-src 'none'";

export function applySecurityHeaders(headers: Headers, isApiJson = false): void {
  headers.set('X-Content-Type-Options', 'nosniff');
  headers.set('X-Frame-Options', 'DENY');
  headers.set('Referrer-Policy', 'strict-origin-when-cross-origin');
  headers.set('Content-Security-Policy', STRICT_CSP_HEADER);
  if (isApiJson) {
    headers.set('Cache-Control', 'no-store');
  }
}

export function cloneResponseWithSecurityHeaders(response: Response, isApiJson = false): Response {
  const headers = new Headers(response.headers);
  applySecurityHeaders(headers, isApiJson);
  return new Response(response.body, {
    status: response.status,
    statusText: response.statusText,
    headers,
  });
}

async function readBoundedJsonBody(
  request: Request,
  maxBytes = MAX_JSON_PAYLOAD_BYTES,
): Promise<
  | { ok: true; data: unknown }
  | { ok: false; status: 400 | 413; code: string; message: string }
> {
  const contentLengthHeader = request.headers.get('content-length');
  if (contentLengthHeader !== null) {
    const declaredBytes = Number.parseInt(contentLengthHeader, 10);
    if (Number.isFinite(declaredBytes) && declaredBytes > maxBytes) {
      return {
        ok: false,
        status: 413,
        code: 'payload_too_large',
        message: `请求体大小超出上限（最大允许 ${maxBytes} 字节 / 512 KB）。`,
      };
    }
  }

  let rawBytes: Uint8Array;
  if (request.body) {
    const reader = request.body.getReader();
    const chunks: Uint8Array[] = [];
    let total = 0;
    while (true) {
      const { done, value } = await reader.read();
      if (done) {
        break;
      }
      if (value) {
        total += value.byteLength;
        if (total > maxBytes) {
          try {
            await reader.cancel();
          } catch {
            // ignore stream cancellation errors
          }
          return {
            ok: false,
            status: 413,
            code: 'payload_too_large',
            message: `请求体实际字节数超出 512 KB 门禁上限。`,
          };
        }
        chunks.push(value);
      }
    }
    rawBytes = new Uint8Array(new ArrayBuffer(total));
    let offset = 0;
    for (const chunk of chunks) {
      rawBytes.set(chunk, offset);
      offset += chunk.byteLength;
    }
  } else {
    const rawText = await request.text();
    rawBytes = new TextEncoder().encode(rawText);
    if (rawBytes.byteLength > maxBytes) {
      return {
        ok: false,
        status: 413,
        code: 'payload_too_large',
        message: `请求体实际字节数超出 512 KB 门禁上限。`,
      };
    }
  }

  try {
    const decoded = new TextDecoder().decode(rawBytes);
    return { ok: true, data: JSON.parse(decoded) as unknown };
  } catch {
    return {
      ok: false,
      status: 400,
      code: 'invalid_json',
      message: '请求体必须为合法的 UTF-8 JSON。',
    };
  }
}

// eslint-disable-next-line @typescript-eslint/no-explicit-any
function readHonoContextUser(c: Context<any>): unknown {
  try {
    return (c as unknown as { get?: (key: string) => unknown }).get?.('user');
  } catch {
    return undefined;
  }
}

/**
 * Creates the `/api/annual` Hono router so `scstriker/ITEINav` can mount it directly via:
 * `app.route('/api/annual', createAnnualApiRouter())`
 */
// eslint-disable-next-line @typescript-eslint/no-explicit-any
export function createAnnualApiRouter(options: AnnualRouterOptions = {}): Hono<any> {
  const router = new Hono<{ Bindings: AnnualWorkerEnv }>();

  router.use('*', async (c, next) => {
    await next();
    applySecurityHeaders(c.res.headers, true);
  });

  router.get('/health', async (c) => {
    const env = (c.env ?? {}) as AnnualWorkerEnv;
    const { activeProvider, providers } = detectProviderAvailability(env);
    const contextUser = readHonoContextUser(c);
    const hasContextUser = extractContextUser(contextUser) !== null;
    const identityBound = Boolean(env.IDENTITY);
    const identitySessionConfigured = Boolean(
      env.IDENTITY?.getAccountBySession && env.AUTH_MODE !== 'access',
    );
    const cfAccessConfigured = Boolean(
      (env.CF_ACCESS_TEAM_DOMAIN ?? env.ACCESS_TEAM_DOMAIN)?.trim() &&
        (env.CF_ACCESS_AUD ?? env.ACCESS_AUD)?.trim(),
    );
    const iteiNavSessionConfigured =
      env.ENVIRONMENT === 'production'
        ? Boolean(
            env.ITEINAV_AUTH_VERIFY_URL?.trim() ||
              identitySessionConfigured ||
              hasContextUser,
          )
        : Boolean(
            env.BETTER_AUTH_SECRET?.trim() ||
              env.ITEINAV_AUTH_VERIFY_URL?.trim() ||
              identitySessionConfigured ||
              hasContextUser,
          );
    const devBypass = isDevBypassAllowed(c.req.raw, env);
    const loginUrl = env.ITEINAV_LOGIN_URL?.trim() || '/sign-in';
    const logoutUrl = env.ITEINAV_LOGOUT_URL?.trim() || '/logout';

    let authResult: AuthResult;
    try {
      authResult = await verifyZeroTrustRequest(c.req.raw, env, {
        fetchImpl: options.fetchImpl,
        now: options.now,
        contextUser,
      });
    } catch {
      authResult = {
        ok: false,
        status: 401,
        code: 'unauthorized',
        message: 'unauthenticated',
      };
    }

    const authPayload = {
      cloudflareAccessConfigured: cfAccessConfigured,
      iteiNavSessionConfigured,
      devBypass,
      identityBound,
      authMode: env.AUTH_MODE ?? null,
      loginUrl,
      logoutUrl,
    };

    if (!authResult.ok && authResult.status === 503) {
      return c.json(
        {
          ok: false,
          service: 'itei-annual-worker',
          degraded: true,
          provider: activeProvider,
          activeProvider,
          llmConfigured: activeProvider !== 'offline-deterministic',
          providers,
          auth: authPayload,
          viewer: {
            authenticated: false,
            code: authResult.code,
          },
          error: {
            code: authResult.code,
            message: authResult.message,
          },
        },
        503,
      );
    }

    const viewer = authResult.ok
      ? {
          authenticated: true,
          subject: authResult.subject,
          ...(authResult.email ? { email: authResult.email } : {}),
          ...(authResult.username ? { username: authResult.username } : {}),
          ...(authResult.name ? { name: authResult.name } : {}),
          ...(authResult.role ? { role: authResult.role } : {}),
          method: authResult.method,
        }
      : {
          authenticated: false,
          code: authResult.code,
        };

    return c.json(
      {
        ok: true,
        service: 'itei-annual-worker',
        provider: activeProvider,
        activeProvider,
        llmConfigured: activeProvider !== 'offline-deterministic',
        providers,
        auth: authPayload,
        viewer,
      },
      200,
    );
  });

  router.post('/logout', (c) => {
    const env = (c.env ?? {}) as AnnualWorkerEnv;
    const originCheck = verifyRequestOrigin(c.req.raw, env);
    if (!originCheck.ok) {
      return c.json(
        {
          ok: false,
          error: {
            code: 'forbidden_origin',
            message: originCheck.message,
          },
        },
        403,
      );
    }

    const logoutUrl = env.ITEINAV_LOGOUT_URL?.trim() || '/logout';
    // Preserve HttpOnly session cookie so the subsequent navigation to ITEINav's `/logout`
    // can revoke the server-side D1 session and clear session cookies itself.
    c.header('Clear-Site-Data', '"cache", "storage"');
    c.header('Cache-Control', 'no-store');
    return c.json(
      {
        ok: true,
        logoutUrl,
      },
      200,
    );
  });

  async function authenticateAndReadMutatingRequest(
    c: Context<{ Bindings: AnnualWorkerEnv }>,
  ): Promise<
    | { ok: true; body: unknown; env: AnnualWorkerEnv; subject: string }
    | { ok: false; response: Response }
  > {
    const env = (c.env ?? {}) as AnnualWorkerEnv;

    // 1. Strict Origin Gate (403)
    const originCheck = verifyRequestOrigin(c.req.raw, env);
    if (!originCheck.ok) {
      return {
        ok: false,
        response: c.json(
          {
            ok: false,
            error: {
              code: 'forbidden_origin',
              message: originCheck.message,
            },
          },
          403,
        ),
      };
    }

    // 2. Strict 512 KB Payload Size & JSON Gate (413 / 400)
    const bodyResult = await readBoundedJsonBody(c.req.raw, MAX_JSON_PAYLOAD_BYTES);
    if (!bodyResult.ok) {
      return {
        ok: false,
        response: c.json(
          {
            ok: false,
            error: {
              code: bodyResult.code,
              message: bodyResult.message,
            },
          },
          bodyResult.status,
        ),
      };
    }

    // 3. Zero-Trust Auth Verification (401 / 503)
    const authResult = await verifyZeroTrustRequest(c.req.raw, env, {
      fetchImpl: options.fetchImpl,
      now: options.now,
      contextUser: readHonoContextUser(c),
    });
    if (!authResult.ok) {
      return {
        ok: false,
        response: c.json(
          {
            ok: false,
            error: {
              code: authResult.code,
              message: authResult.message,
            },
          },
          authResult.status,
        ),
      };
    }

    return { ok: true, body: bodyResult.data, env, subject: authResult.subject };
  }

  async function enforceAccountAndGlobalQuota(
    c: Context<{ Bindings: AnnualWorkerEnv }>,
    env: AnnualWorkerEnv,
    subject: string,
  ): Promise<{ ok: true } | { ok: false; response: Response }> {
    const nowMs = options.now ? options.now() : Date.now();
    let quotaCheck;
    try {
      quotaCheck = await checkAndConsumeAccountQuota(env, subject, nowMs);
    } catch (err) {
      if (err instanceof QuotaConfigurationError) {
        return {
          ok: false,
          response: c.json(
            {
              ok: false,
              error: {
                code: 'quota_guard_unavailable',
                message: err.message,
              },
            },
            503,
          ),
        };
      }
      throw err;
    }

    c.header('X-RateLimit-Limit', String(quotaCheck.limit));
    c.header('X-RateLimit-Remaining', String(quotaCheck.remaining));

    if (!quotaCheck.allowed) {
      c.header('Retry-After', String(quotaCheck.retryAfterSeconds));
      return {
        ok: false,
        response: c.json(
          {
            ok: false,
            error: {
              code: 'quota_exceeded',
              message:
                '今日智能辅助配额已达上限（熔断保护已触发），系统已自动切换至本地确定性归并引擎，所有核心导出功能不受影响。',
            },
            quota: {
              day: quotaCheck.day,
              limit: quotaCheck.limit,
              used: quotaCheck.used,
              remaining: quotaCheck.remaining,
              ...(quotaCheck.scope ? { scope: quotaCheck.scope } : {}),
            },
          },
          429,
        ),
      };
    }

    return { ok: true };
  }

  router.post('/disambiguate', async (c) => {
    const guarded = await authenticateAndReadMutatingRequest(c);
    if (!guarded.ok) {
      return guarded.response;
    }

    // Validate business payload BEFORE consuming daily quota (Link-P1-10)
    let validatedReq;
    try {
      validatedReq = validateDisambiguateRequest(guarded.body);
    } catch (err) {
      if (err instanceof LlmInputValidationError) {
        return c.json(
          {
            ok: false,
            error: {
              code: 'invalid_disambiguate_request',
              message: err.message,
            },
          },
          400,
        );
      }
      throw err;
    }

    const quotaGate = await enforceAccountAndGlobalQuota(c, guarded.env, guarded.subject);
    if (!quotaGate.ok) {
      return quotaGate.response;
    }

    try {
      const fetchImpl = options.fetchImpl ?? ((input, init) => globalThis.fetch(input, init));
      const result = await proxyDisambiguate(validatedReq, guarded.env, fetchImpl);
      return c.json(
        {
          ok: true,
          provider: result.provider,
          model: result.model,
          patch: result.patch,
          ...result.patch,
        },
        200,
      );
    } catch (err) {
      if (err instanceof LlmUpstreamError) {
        return c.json(
          {
            ok: false,
            error: {
              code: 'llm_upstream_error',
              message: redactSecrets(err.message, guarded.env),
            },
          },
          err.status as 502 | 503 | 504,
        );
      }
      return c.json(
        {
          ok: false,
          error: {
            code: 'internal_error',
            message: '跨月语义消歧服务处理异常，请降级使用离线确定性引擎。',
          },
        },
        500,
      );
    }
  });

  router.post('/synthesize', async (c) => {
    const guarded = await authenticateAndReadMutatingRequest(c);
    if (!guarded.ok) {
      return guarded.response;
    }

    // Validate business payload BEFORE consuming daily quota (Link-P1-10)
    let validatedReq;
    try {
      validatedReq = validateSynthesizeRequest(guarded.body);
    } catch (err) {
      if (err instanceof LlmInputValidationError) {
        return c.json(
          {
            ok: false,
            error: {
              code: 'invalid_synthesize_request',
              message: err.message,
            },
          },
          400,
        );
      }
      throw err;
    }

    const quotaGate = await enforceAccountAndGlobalQuota(c, guarded.env, guarded.subject);
    if (!quotaGate.ok) {
      return quotaGate.response;
    }

    try {
      const fetchImpl = options.fetchImpl ?? ((input, init) => globalThis.fetch(input, init));
      const result = await proxySynthesize(validatedReq, guarded.env, fetchImpl);
      return c.json(
        {
          ok: true,
          provider: result.provider,
          model: result.model,
          patch: result.patch,
          ...result.patch,
        },
        200,
      );
    } catch (err) {
      if (err instanceof LlmUpstreamError) {
        return c.json(
          {
            ok: false,
            error: {
              code: 'llm_upstream_error',
              message: redactSecrets(err.message, guarded.env),
            },
          },
          err.status as 502 | 503 | 504,
        );
      }
      return c.json(
        {
          ok: false,
          error: {
            code: 'internal_error',
            message: '年度考核表公文合成服务处理异常，请降级使用离线确定性引擎。',
          },
        },
        500,
      );
    }
  });

  router.all('*', (c) => {
    return c.json(
      {
        ok: false,
        error: {
          code: 'not_found',
          message: '未找到对应的年度总结 API 路由，严禁开放式通用对话代理调用。',
        },
      },
      404,
    );
  });

  return router;
}

const STATIC_ASSET_EXTENSION_RE =
  /\.(?:js|mjs|css|map|svg|png|jpe?g|webp|ico|woff2?|json|txt)$/i;

function isStaticAssetPath(pathname: string): boolean {
  return pathname.startsWith('/assets/') || STATIC_ASSET_EXTENSION_RE.test(pathname);
}

// eslint-disable-next-line @typescript-eslint/no-explicit-any
export function createStandaloneWorkerApp(options: AnnualRouterOptions = {}): Hono<any> {
  const standalone = new Hono<{ Bindings: AnnualWorkerEnv }>();

  standalone.use('*', async (c, next) => {
    await next();
    const isApi = c.req.path === '/api' || c.req.path.startsWith('/api/');
    applySecurityHeaders(c.res.headers, isApi);
  });

  standalone.route('/api/annual', createAnnualApiRouter(options));

  standalone.all('/api/*', (c) => {
    return c.json(
      {
        ok: false,
        error: {
          code: 'not_found',
          message: '未开放的 API 路径（仅允许 /api/annual/* 结构化契约接口）。',
        },
      },
      404,
    );
  });

  standalone.all('*', async (c) => {
    const env = (c.env ?? {}) as AnnualWorkerEnv;
    const pathname = c.req.path;
    const isStaticAsset = isStaticAssetPath(pathname);
    const enforceSessionEdgeGate =
      env.AUTH_MODE === 'session' &&
      Boolean(env.IDENTITY && typeof env.IDENTITY.getAccountBySession === 'function') &&
      !isDevBypassAllowed(c.req.raw, env);

    if (enforceSessionEdgeGate) {
      const authResult = await verifyZeroTrustRequest(c.req.raw, env, {
        fetchImpl: options.fetchImpl,
        now: options.now,
      });

      if (!authResult.ok && authResult.status === 401) {
        const method = c.req.method.toUpperCase();
        if (!isStaticAsset && (method === 'GET' || method === 'HEAD')) {
          const loginUrl = env.ITEINAV_LOGIN_URL?.trim() || '/sign-in';
          const headers = new Headers({
            Location: loginUrl,
            'Cache-Control': 'no-store',
          });
          applySecurityHeaders(headers, false);
          return new Response(null, { status: 302, headers });
        }

        const headers = new Headers({
          'Content-Type': 'application/json; charset=utf-8',
        });
        applySecurityHeaders(headers, true);
        return new Response(
          JSON.stringify({
            ok: false,
            error: {
              code: authResult.code,
              message: authResult.message,
            },
          }),
          { status: 401, headers },
        );
      }
      // On authResult.ok or 403/503 (account_disabled / forbidden_role / identity_unavailable),
      // fall through to ASSETS so the SPA renders the Chinese error gate without any redirect loop.
    }

    if (env.ASSETS && typeof env.ASSETS.fetch === 'function') {
      const assetRes = await env.ASSETS.fetch(c.req.raw);
      const secured = cloneResponseWithSecurityHeaders(assetRes, false);
      if (
        enforceSessionEdgeGate &&
        (!isStaticAsset ||
          (secured.headers.get('content-type')?.toLowerCase().includes('text/html') ?? false))
      ) {
        secured.headers.set('Cache-Control', 'no-store');
      }
      return secured;
    }
    return c.json(
      {
        ok: false,
        error: {
          code: 'assets_not_configured',
          message: '静态资源绑定（ASSETS）未配置。',
        },
      },
      404,
    );
  });

  return standalone;
}

const app = createStandaloneWorkerApp();

export default app;
