import { webcrypto } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { Hono } from 'hono';
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest';

import type {
  LlmDisambiguationPatch,
  LlmSynthesisPatch,
  WorkerDisambiguateRequest,
  WorkerSynthesizeRequest,
} from '../src/core/contract';
import { clearJwksCache, signBetterAuthCookieValue } from '../worker/src/auth';
import app, {
  createAnnualApiRouter,
  QuotaGuardDO,
  type AnnualWorkerEnv,
} from '../worker/src/index';
import {
  sanitizeDisambiguationPatch,
  sanitizeSynthesisPatch,
} from '../worker/src/llmProxy';
import {
  resetInMemoryQuotaStore,
  type DurableObjectNamespaceLike,
  type DurableObjectSqlCursor,
  type DurableObjectStateLike,
} from '../worker/src/quota';

const subtleCrypto: SubtleCrypto =
  typeof globalThis.crypto !== 'undefined' && globalThis.crypto?.subtle
    ? globalThis.crypto.subtle
    : (webcrypto.subtle as unknown as SubtleCrypto);

const TEAM_DOMAIN = 'https://itei.cloudflareaccess.com';
const ACCESS_AUD = 'itei-annual-aud-2026';
const FIXED_NOW_MS = Date.UTC(2026, 11, 14, 9, 0, 0); // 2026-12-14T09:00:00Z

let rsaPrivateKey: CryptoKey;
let wrongRsaPrivateKey: CryptoKey;
let jwksPayload: { keys: Array<Record<string, unknown>> };

function toBase64Url(bytes: Uint8Array): string {
  let binary = '';
  for (let i = 0; i < bytes.length; i += 1) {
    binary += String.fromCharCode(bytes[i]);
  }
  return btoa(binary).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}

function encodeJwtSegment(obj: unknown): string {
  return toBase64Url(new TextEncoder().encode(JSON.stringify(obj)));
}

async function signAccessJwt(
  claims: Record<string, unknown>,
  opts: { kid?: string; alg?: string; key?: CryptoKey } = {},
): Promise<string> {
  const header = encodeJwtSegment({
    alg: opts.alg ?? 'RS256',
    kid: opts.kid ?? 'itei-key-2026',
    typ: 'JWT',
  });
  const payload = encodeJwtSegment(claims);
  const signingInput = new TextEncoder().encode(`${header}.${payload}`);
  const sig = await subtleCrypto.sign(
    'RSASSA-PKCS1-v1_5',
    opts.key ?? rsaPrivateKey,
    signingInput,
  );
  return `${header}.${payload}.${toBase64Url(new Uint8Array(sig))}`;
}

function validClaims(overrides: Record<string, unknown> = {}): Record<string, unknown> {
  const nowSec = Math.floor(Date.now() / 1000);
  return {
    aud: [ACCESS_AUD],
    iss: TEAM_DOMAIN,
    sub: 'user-chenshi-01',
    email: 'chenshi@itei.cn',
    iat: nowSec - 30,
    exp: nowSec + 600,
    ...overrides,
  };
}

const SAMPLE_DISAMBIGUATE_REQ: WorkerDisambiguateRequest = {
  year: 2026,
  clusters: [
    {
      projectId: 'proj_mdes_1',
      canonicalName: '医疗装备数据调研',
      primaryCategoryId: 5,
      aliases: ['行业数据调研'],
      sampleTexts: ['梳理 227 项医疗装备指标'],
      months: [5, 6],
    },
    {
      projectId: 'proj_mdes_2',
      canonicalName: '医疗器械产业数据系统/MDES',
      primaryCategoryId: 6,
      aliases: ['MDES平台'],
      sampleTexts: ['完成 MDES 数据检索模块迭代'],
      months: [8, 9, 10],
    },
  ],
};

const SAMPLE_SYNTHESIZE_REQ: WorkerSynthesizeRequest = {
  year: 2026,
  employeeName: '陈实',
  department: '传感与仪器中心',
  totalAnnualDays: 215.5,
  categories: [
    {
      categoryId: 1,
      categoryName: '纵向项目执行',
      reconciledDays: 85.5,
      projects: [
        {
          projectId: 'proj_22_ultrasound',
          canonicalName: '22超声换能器课题',
          shortCode: '22超声',
          activeMonths: [1, 2, 3, 6, 9],
          startPhase: '系统迭代',
          currentPhase: '测试验证',
          totalDays: 85.5,
          monthlySummaries: [
            { month: 1, text: '完成换能器声场仿真优化' },
            { month: 9, text: '完成第三方检测与样机验证' },
          ],
        },
      ],
    },
    {
      categoryId: 6,
      categoryName: '实验室和平台运维',
      reconciledDays: 130,
      projects: [
        {
          projectId: 'proj_mdes',
          canonicalName: '医疗器械产业数据系统（MDES）',
          shortCode: 'MDES',
          activeMonths: [5, 6, 7, 8, 9, 10],
          startPhase: '调研设计',
          currentPhase: '持续运维',
          totalDays: 130,
          monthlySummaries: [
            { month: 5, text: '梳理 227 项基础指标' },
            { month: 10, text: '上线覆盖 18 万条注册证数据检索服务' },
          ],
        },
      ],
    },
  ],
};

/**
 * Simulates Cloudflare Durable Object SQLite (`ctx.storage.sql.exec`) for QuotaGuardDO tests.
 */
function createMockSqliteDoNamespace(env?: Record<string, unknown>): {
  namespace: DurableObjectNamespaceLike;
  inspectRows: () => Array<{ day_key: string; scope_key: string; used_count: number }>;
} {
  const table = new Map<string, { day_key: string; scope_key: string; used_count: number; updated_at: number }>();

  const state: DurableObjectStateLike = {
    storage: {
      sql: {
        exec(query: string, ...bindings: unknown[]): DurableObjectSqlCursor {
          const normalized = query.replace(/\s+/g, ' ').trim().toUpperCase();
          if (normalized.startsWith('CREATE TABLE')) {
            return { toArray: () => [] };
          }
          if (normalized.startsWith('SELECT USED_COUNT FROM DAILY_QUOTA')) {
            const [dayKey, scopeKey] = bindings as [string, string];
            const row = table.get(`${dayKey}::${scopeKey}`);
            return { toArray: () => (row ? [{ used_count: row.used_count }] : []) };
          }
          if (normalized.startsWith('INSERT INTO DAILY_QUOTA')) {
            const [dayKey, scopeKey, usedCount, updatedAt] = bindings as [string, string, number, number];
            const key = `${dayKey}::${scopeKey}`;
            const existing = table.get(key);
            if (existing && normalized.includes('ON CONFLICT')) {
              table.set(key, {
                day_key: dayKey,
                scope_key: scopeKey,
                used_count: existing.used_count + 1,
                updated_at: updatedAt,
              });
            } else {
              table.set(key, {
                day_key: dayKey,
                scope_key: scopeKey,
                used_count: usedCount,
                updated_at: updatedAt,
              });
            }
            return { toArray: () => [] };
          }
          if (normalized.startsWith('UPDATE DAILY_QUOTA')) {
            const [usedCount, updatedAt, dayKey, scopeKey] = bindings as [number, number, string, string];
            table.set(`${dayKey}::${scopeKey}`, {
              day_key: dayKey,
              scope_key: scopeKey,
              used_count: usedCount,
              updated_at: updatedAt,
            });
            return { toArray: () => [] };
          }
          throw new Error(`Unexpected SQL in test mock: ${query}`);
        },
      },
    },
  };

  const instance = new QuotaGuardDO(state, env);
  const namespace: DurableObjectNamespaceLike = {
    idFromName: (name: string) => name,
    get: () => ({
      fetch: (input: RequestInfo | URL, init?: RequestInit) => {
        const req = input instanceof Request ? input : new Request(input, init);
        return instance.fetch(req);
      },
    }),
  };

  return {
    namespace,
    inspectRows: () =>
      Array.from(table.values()).map(({ day_key, scope_key, used_count }) => ({
        day_key,
        scope_key,
        used_count,
      })),
  };
}

beforeAll(async () => {
  const alg = {
    name: 'RSASSA-PKCS1-v1_5',
    modulusLength: 2048,
    publicExponent: new Uint8Array([1, 0, 1]),
    hash: 'SHA-256',
  } as const;
  const primaryPair = (await subtleCrypto.generateKey(alg, true, ['sign', 'verify'])) as CryptoKeyPair;
  const wrongPair = (await subtleCrypto.generateKey(alg, true, ['sign', 'verify'])) as CryptoKeyPair;
  rsaPrivateKey = primaryPair.privateKey;
  wrongRsaPrivateKey = wrongPair.privateKey;
  const pubJwk = (await subtleCrypto.exportKey('jwk', primaryPair.publicKey)) as JsonWebKey;
  jwksPayload = {
    keys: [
      {
        kid: 'itei-key-2026',
        kty: 'RSA',
        alg: 'RS256',
        n: pubJwk.n,
        e: pubJwk.e,
      },
    ],
  };
});

beforeEach(() => {
  clearJwksCache();
  resetInMemoryQuotaStore();
  vi.restoreAllMocks();
});

afterEach(() => {
  vi.restoreAllMocks();
});

describe('AC-010: ITEIAnnual Cloudflare Worker Backend, Dual-LLM Proxy, Zero-Trust Auth & QuotaGuard', () => {
  describe('1. GET /api/annual/health & Zero Secret Leakage', () => {
    it('reports offline-deterministic when no LLM keys/endpoints are configured', async () => {
      const res = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/health'),
        {},
      );
      expect(res.status).toBe(200);
      const body = (await res.json()) as Record<string, unknown>;
      expect(body.ok).toBe(true);
      expect(body.provider).toBe('offline-deterministic');
      expect(body.providers).toEqual({
        gemini: false,
        'openai-compatible': false,
        'offline-deterministic': true,
      });
    });

    it('reports gemini or openai-compatible availability while NEVER leaking secret values', async () => {
      const topSecretGemini = 'AIzaSy_SUPER_SECRET_GEMINI_KEY_998877';
      const topSecretQwen = 'sk-local-4090-ULTRA-SECRET-554433';
      const topSecretBetterAuth = 'better-auth-hmac-secret-112233445566';

      const envGemini: AnnualWorkerEnv = {
        GEMINI_API_KEY: topSecretGemini,
        LLM_API_KEY: topSecretQwen,
        BETTER_AUTH_SECRET: topSecretBetterAuth,
      };
      const res1 = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/health'),
        envGemini,
      );
      expect(res1.status).toBe(200);
      const rawText1 = await res1.text();
      expect(rawText1).not.toContain(topSecretGemini);
      expect(rawText1).not.toContain(topSecretQwen);
      expect(rawText1).not.toContain(topSecretBetterAuth);
      const parsed1 = JSON.parse(rawText1);
      expect(parsed1.provider).toBe('gemini');
      expect(parsed1.providers.gemini).toBe(true);

      const envLocalQwen: AnnualWorkerEnv = {
        LLM_BASE_URL: 'http://10.16.0.40:8000/v1',
        LLM_API_KEY: topSecretQwen,
        LLM_MODEL: 'Qwen2.5-72B-Instruct',
      };
      const res2 = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/health'),
        envLocalQwen,
      );
      expect(res2.status).toBe(200);
      const rawText2 = await res2.text();
      expect(rawText2).not.toContain(topSecretQwen);
      const parsed2 = JSON.parse(rawText2);
      expect(parsed2.provider).toBe('openai-compatible');
      expect(parsed2.providers['openai-compatible']).toBe(true);
    });
  });

  describe('2. Security Response Headers & Strict CSP', () => {
    it('attaches X-Content-Type-Options: nosniff, frame-ancestors none, and strict CSP on API and error responses', async () => {
      const resOk = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/health'),
        {},
      );
      expect(resOk.headers.get('x-content-type-options')).toBe('nosniff');
      expect(resOk.headers.get('x-frame-options')).toBe('DENY');
      const csp = resOk.headers.get('content-security-policy') ?? '';
      expect(csp).toContain(
        "default-src 'self'; script-src 'self'; style-src 'self'; img-src 'self' data: blob:; connect-src 'self'",
      );
      expect(csp.toLowerCase()).toContain("frame-ancestors 'none'");

      // Also verify 401/403 error responses preserve strict security headers
      const resDenied = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://evil.attacker.example',
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        { DEV_BYPASS_AUTH: 'true' },
      );
      expect(resDenied.status).toBe(403);
      expect(resDenied.headers.get('x-content-type-options')).toBe('nosniff');
      expect(resDenied.headers.get('content-security-policy')?.toLowerCase()).toContain(
        "frame-ancestors 'none'",
      );
    });
  });

  describe('3. Origin & Payload Size Gate (403 & 413)', () => {
    it('rejects disallowed cross-origin POST requests with 403 while allowing annual/nav.sensor-cloud.org', async () => {
      const badOriginRes = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://malicious-site.org',
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        { DEV_BYPASS_AUTH: 'true' },
      );
      expect(badOriginRes.status).toBe(403);

      const nullOriginRes = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'null',
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        { DEV_BYPASS_AUTH: 'true' },
      );
      expect(nullOriginRes.status).toBe(403);

      const navOriginRes = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://nav.sensor-cloud.org',
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        { DEV_BYPASS_AUTH: 'true' },
      );
      expect(navOriginRes.status).toBe(200);
    });

    it('rejects payloads larger than 512 KB with 413 (both declared Content-Length and raw body bytes)', async () => {
      // Case A: Declared Content-Length > 512 KB
      const resHeaderTooBig = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/synthesize', {
          method: 'POST',
          headers: {
            origin: 'https://annual.sensor-cloud.org',
            'content-type': 'application/json',
            'content-length': String(512 * 1024 + 100),
          },
          body: JSON.stringify(SAMPLE_SYNTHESIZE_REQ),
        }),
        { DEV_BYPASS_AUTH: 'true' },
      );
      expect(resHeaderTooBig.status).toBe(413);

      // Case B: Actual streamed payload > 512 KB without Content-Length header
      const hugeText = '仪'.repeat(200_000); // ~600 KB in UTF-8 (> 512 KB)
      const oversizedPayload: WorkerDisambiguateRequest = {
        year: 2026,
        clusters: [
          {
            projectId: 'p1',
            canonicalName: '超限测试项目',
            primaryCategoryId: 1,
            aliases: [],
            sampleTexts: [hugeText],
            months: [1],
          },
        ],
      };
      const resBodyTooBig = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://annual.sensor-cloud.org',
            'content-type': 'application/json',
          },
          body: JSON.stringify(oversizedPayload),
        }),
        { DEV_BYPASS_AUTH: 'true' },
      );
      expect(resBodyTooBig.status).toBe(413);
    });
  });

  describe('4. Zero-Trust Auth Verification (Cloudflare Access RS256/JWKS, ITEINav Better Auth Cookie, DEV_BYPASS_AUTH)', () => {
    it('fails closed with 401 when unauthenticated and DEV_BYPASS_AUTH is not enabled', async () => {
      const res = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: { 'content-type': 'application/json' },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        {
          CF_ACCESS_TEAM_DOMAIN: TEAM_DOMAIN,
          CF_ACCESS_AUD: ACCESS_AUD,
        },
      );
      expect(res.status).toBe(401);
    });

    it('verifies valid Cf-Access-Jwt-Assertion RS256 JWT against team JWKS and caches certs', async () => {
      let jwksCalls = 0;
      const fetchMock = vi.spyOn(globalThis, 'fetch').mockImplementation(async (input) => {
        const url = typeof input === 'string' ? input : input instanceof URL ? input.toString() : input.url;
        if (url === `${TEAM_DOMAIN}/cdn-cgi/access/certs`) {
          jwksCalls += 1;
          return new Response(JSON.stringify(jwksPayload), { status: 200 });
        }
        throw new Error(`Unexpected fetch URL: ${url}`);
      });

      const validJwt = await signAccessJwt(validClaims());
      const env: AnnualWorkerEnv = {
        CF_ACCESS_TEAM_DOMAIN: 'itei.cloudflareaccess.com/',
        CF_ACCESS_AUD: ACCESS_AUD,
      };

      const res1 = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            'cf-access-jwt-assertion': validJwt,
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        env,
      );
      expect(res1.status).toBe(200);

      const res2 = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            'cf-access-jwt-assertion': validJwt,
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        env,
      );
      expect(res2.status).toBe(200);
      expect(jwksCalls).toBe(1);
      fetchMock.mockRestore();
    });

    it('returns 503 when Cloudflare Access JWKS endpoint is unreachable', async () => {
      vi.spyOn(globalThis, 'fetch').mockImplementation(async () => {
        return new Response('Upstream JWKS outage', { status: 500 });
      });

      const validJwt = await signAccessJwt(validClaims());
      const res = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            'cf-access-jwt-assertion': validJwt,
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        {
          CF_ACCESS_TEAM_DOMAIN: TEAM_DOMAIN,
          CF_ACCESS_AUD: ACCESS_AUD,
        },
      );
      expect(res.status).toBe(503);
    });

    it('rejects forged signature, wrong audience, expired JWT, and alg:none tokens with 401', async () => {
      vi.spyOn(globalThis, 'fetch').mockImplementation(async () => {
        return new Response(JSON.stringify(jwksPayload), { status: 200 });
      });

      const env: AnnualWorkerEnv = {
        CF_ACCESS_TEAM_DOMAIN: TEAM_DOMAIN,
        CF_ACCESS_AUD: ACCESS_AUD,
      };

      const forgedJwt = await signAccessJwt(validClaims(), { key: wrongRsaPrivateKey });
      const wrongAudJwt = await signAccessJwt(validClaims({ aud: ['other-app-aud'] }));
      const expiredJwt = await signAccessJwt(
        validClaims({ exp: Math.floor(Date.now() / 1000) - 3600 }),
      );
      const algNoneJwt = `${encodeJwtSegment({ alg: 'none', kid: 'itei-key-2026' })}.${encodeJwtSegment(validClaims())}.`;

      for (const badToken of [forgedJwt, wrongAudJwt, expiredJwt, algNoneJwt]) {
        const res = await app.fetch(
          new Request('https://annual.sensor-cloud.org/api/annual/disambiguate', {
            method: 'POST',
            headers: {
              'cf-access-jwt-assertion': badToken,
              'content-type': 'application/json',
            },
            body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
          }),
          env,
        );
        expect(res.status).toBe(401);
      }
    });

    it('accepts valid HMAC-signed ITEINav Better Auth session cookie and rejects tampered cookies', async () => {
      const secret = 'iteinav-better-auth-prod-secret-key-2026';
      const signedCookieVal = await signBetterAuthCookieValue(
        'sess_01JFM9ITEINAVSESSIONTOKEN8899',
        secret,
      );

      const okRes = await app.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://nav.sensor-cloud.org',
            cookie: `theme=itei; __Secure-better-auth.session_token=${encodeURIComponent(signedCookieVal)}`,
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        { BETTER_AUTH_SECRET: secret },
      );
      expect(okRes.status).toBe(200);

      // Tampered cookie signature must be rejected with 401
      const tamperedRes = await app.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://nav.sensor-cloud.org',
            cookie: `__Secure-better-auth.session_token=sess_01JFM9ITEINAVSESSIONTOKEN8899.forgedSignatureBase64==`,
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        { BETTER_AUTH_SECRET: secret },
      );
      expect(tamperedRes.status).toBe(401);
    });

    it('allows local development requests when DEV_BYPASS_AUTH=true (and blocks bypass if ENVIRONMENT=production)', async () => {
      const devRes = await app.fetch(
        new Request('http://localhost:3000/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'http://localhost:3000',
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        { DEV_BYPASS_AUTH: 'true' },
      );
      expect(devRes.status).toBe(200);

      const prodRes = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://annual.sensor-cloud.org',
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        { DEV_BYPASS_AUTH: 'true', ENVIRONMENT: 'production' },
      );
      expect(prodRes.status).toBe(401);
    });
  });

  describe('5. QuotaGuard Circuit Breaker (SQLite Durable Object & 429 Chinese Error JSON)', () => {
    it('enforces daily request cap via QuotaGuardDO SQLite storage and returns 429 with Chinese error JSON when exceeded', async () => {
      const { namespace, inspectRows } = createMockSqliteDoNamespace();
      const env: AnnualWorkerEnv = {
        DEV_BYPASS_AUTH: 'true',
        ANNUAL_DAILY_QUOTA: '2',
        QUOTA_GUARD: namespace,
      };

      const makeReq = () =>
        app.fetch(
          new Request('https://annual.sensor-cloud.org/api/annual/disambiguate', {
            method: 'POST',
            headers: {
              origin: 'https://annual.sensor-cloud.org',
              'content-type': 'application/json',
            },
            body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
          }),
          env,
        );

      const r1 = await makeReq();
      expect(r1.status).toBe(200);

      const r2 = await makeReq();
      expect(r2.status).toBe(200);

      // 3rd request exceeds daily cap of 2 -> 429 circuit breaker
      const r3 = await makeReq();
      expect(r3.status).toBe(429);
      const errJson = (await r3.json()) as {
        ok: boolean;
        error: { code: string; message: string };
        quota: { limit: number; used: number; remaining: number };
      };
      expect(errJson.ok).toBe(false);
      expect(errJson.error.code).toBe('quota_exceeded');
      // Must contain clear Chinese explanation
      expect(errJson.error.message).toMatch(/配额|上限|熔断/);
      expect(errJson.quota.limit).toBe(2);
      expect(errJson.quota.remaining).toBe(0);
      expect(inspectRows().length).toBeGreaterThan(0);
      expect(inspectRows()[0].used_count).toBe(2);

      // Health endpoint remains unaffected by quota circuit breaker
      const healthRes = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/health'),
        env,
      );
      expect(healthRes.status).toBe(200);
    });
  });

  describe('6. Dual-LLM Proxy (Gemini x-goog-api-key + Local 4xRTX 4090 Qwen) & Strict Patch Sanitization', () => {
    it('calls Google Gemini REST API strictly with x-goog-api-key header (NEVER in URL) and responseMimeType: application/json', async () => {
      const secretKey = 'AIzaSy_GEMINI_HEADER_ONLY_KEY_2026';
      let capturedUrl = '';
      let capturedHeaders = new Headers();
      let capturedBody: Record<string, unknown> = {};

      vi.spyOn(globalThis, 'fetch').mockImplementation(async (input, init) => {
        const req = input instanceof Request ? input : new Request(input, init);
        capturedUrl = req.url;
        capturedHeaders = req.headers;
        capturedBody = (await req.json()) as Record<string, unknown>;

        const llmRawPatch = {
          merges: [
            {
              targetCanonicalName: '医疗器械产业数据系统（MDES）',
              shortCode: 'MDES',
              sourceProjectIds: ['proj_mdes_1', 'proj_mdes_2'],
              primaryCategoryId: 6,
              rationale: '5-6月医疗装备数据调研演进为MDES数据系统',
              injectedExtraField: 'MUST_BE_STRIPPED',
            },
          ],
          unexpectedRootProperty: 'DROP_ME',
        };

        return new Response(
          JSON.stringify({
            candidates: [
              {
                content: {
                  parts: [{ text: JSON.stringify(llmRawPatch) }],
                },
              },
            ],
          }),
          { status: 200, headers: { 'content-type': 'application/json' } },
        );
      });

      const res = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://annual.sensor-cloud.org',
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        {
          DEV_BYPASS_AUTH: 'true',
          GEMINI_API_KEY: secretKey,
          GEMINI_MODEL: 'gemini-2.5-flash',
        },
      );

      expect(res.status).toBe(200);
      expect(capturedUrl).toContain(
        'https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent',
      );
      // CRITICAL: Secret key must NEVER appear anywhere in URL or query string!
      expect(capturedUrl).not.toContain(secretKey);
      expect(capturedUrl).not.toContain('key=');
      expect(capturedHeaders.get('x-goog-api-key')).toBe(secretKey);
      expect(
        (capturedBody.generationConfig as Record<string, unknown> | undefined)?.responseMimeType,
      ).toBe('application/json');

      const data = (await res.json()) as {
        ok: boolean;
        provider: string;
        patch: LlmDisambiguationPatch;
      } & LlmDisambiguationPatch;
      expect(data.ok).toBe(true);
      expect(data.provider).toBe('gemini');
      expect(data.patch).toEqual({
        merges: [
          {
            targetCanonicalName: '医疗器械产业数据系统（MDES）',
            shortCode: 'MDES',
            sourceProjectIds: ['proj_mdes_1', 'proj_mdes_2'],
            primaryCategoryId: 6,
            rationale: '5-6月医疗装备数据调研演进为MDES数据系统',
          },
        ],
      });
      expect((data.patch as Record<string, unknown>).unexpectedRootProperty).toBeUndefined();
      expect(
        (data.patch.merges?.[0] as unknown as Record<string, unknown>).injectedExtraField,
      ).toBeUndefined();
    });

    it('calls Local 4xRTX 4090 Qwen OpenAI-compatible endpoint (LLM_BASE_URL + optional LLM_API_KEY + LLM_MODEL) and sanitizes LlmSynthesisPatch', async () => {
      let capturedUrl = '';
      let capturedAuthHeader: string | null = null;
      let capturedModel = '';

      vi.spyOn(globalThis, 'fetch').mockImplementation(async (input, init) => {
        const req = input instanceof Request ? input : new Request(input, init);
        capturedUrl = req.url;
        capturedAuthHeader = req.headers.get('authorization');
        const parsedReq = (await req.json()) as { model: string };
        capturedModel = parsedReq.model;

        const qwenContent = `<think>分析全年工时与终态覆盖关系...</think>
\`\`\`json
{
  "reportOverviewIntro": "2026年度围绕传感与仪器中心重点任务，全年累计投入215.5个工作日，攻克卡脖子难题。",
  "flagshipTechAchievements": "建成医疗器械产业数据系统（MDES），覆盖18万条注册数据。",
  "projectRewrites": {
    "proj_mdes": {
      "insertedFinalText": "[医疗器械产业数据系统（MDES）]：完成从227项指标体系设计到18万条注册证数据上线运维的闭环建设。",
      "conciseFinalText": "建成MDES系统并上线18万条注册数据检索服务。",
      "deletedEarlyText": "梳理227项基础指标",
      "rationale": "以10月终态覆盖5月初期调研指标",
      "extraField": "REMOVE"
    },
    "unknown_hallucinated_project": {
      "insertedFinalText": "不应被接受的幻觉项目"
    }
  },
  "arbitraryChatReply": "你好，我是Qwen助手"
}
\`\`\``;

        return new Response(
          JSON.stringify({
            choices: [
              {
                message: {
                  role: 'assistant',
                  content: qwenContent,
                },
              },
            ],
          }),
          { status: 200, headers: { 'content-type': 'application/json' } },
        );
      });

      const res = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/synthesize', {
          method: 'POST',
          headers: {
            origin: 'https://annual.sensor-cloud.org',
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_SYNTHESIZE_REQ),
        }),
        {
          DEV_BYPASS_AUTH: 'true',
          LLM_BASE_URL: 'http://192.168.10.40:8000/v1',
          LLM_API_KEY: 'local-vllm-key',
          LLM_MODEL: 'Qwen2.5-72B-Instruct',
        },
      );

      expect(res.status).toBe(200);
      expect(capturedUrl).toBe('http://192.168.10.40:8000/v1/chat/completions');
      expect(capturedAuthHeader).toBe('Bearer local-vllm-key');
      expect(capturedModel).toBe('Qwen2.5-72B-Instruct');

      const data = (await res.json()) as {
        ok: boolean;
        provider: string;
        patch: LlmSynthesisPatch;
      };
      expect(data.ok).toBe(true);
      expect(data.provider).toBe('openai-compatible');
      // Official document linter rule: "卡脖子" normalized to "关键核心技术"
      expect(data.patch.reportOverviewIntro).toContain('关键核心技术');
      expect(data.patch.reportOverviewIntro).not.toContain('卡脖子');
      expect(data.patch.projectRewrites?.proj_mdes?.insertedFinalText).toContain('MDES');
      // Unknown projectId & arbitrary keys must be stripped
      expect(data.patch.projectRewrites?.unknown_hallucinated_project).toBeUndefined();
      expect((data.patch as Record<string, unknown>).arbitraryChatReply).toBeUndefined();
    });

    it('never leaks API keys even when upstream LLM returns 500 error echoing secrets', async () => {
      const secretKey = 'AIzaSy_SECRET_IN_UPSTREAM_FAILURE_777';
      vi.spyOn(globalThis, 'fetch').mockImplementation(async () => {
        return new Response(`Invalid key ${secretKey} rejected`, { status: 500 });
      });

      const res = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://annual.sensor-cloud.org',
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        {
          DEV_BYPASS_AUTH: 'true',
          GEMINI_API_KEY: secretKey,
        },
      );
      expect(res.status).toBe(502);
      const errText = await res.text();
      expect(errText).not.toContain(secretKey);
    });

    it('blocks generic open /api/chat or unstructured prompt proxy abuse with 404/400', async () => {
      const chatRes = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/chat', {
          method: 'POST',
          headers: {
            origin: 'https://annual.sensor-cloud.org',
            'content-type': 'application/json',
          },
          body: JSON.stringify({ messages: [{ role: 'user', content: 'Write a poem' }] }),
        }),
        { DEV_BYPASS_AUTH: 'true', GEMINI_API_KEY: 'test-key' },
      );
      expect(chatRes.status).toBe(404);

      const annualChatRes = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/chat', {
          method: 'POST',
          headers: {
            origin: 'https://annual.sensor-cloud.org',
            'content-type': 'application/json',
          },
          body: JSON.stringify({ messages: [{ role: 'user', content: 'Write a poem' }] }),
        }),
        { DEV_BYPASS_AUTH: 'true', GEMINI_API_KEY: 'test-key' },
      );
      expect(annualChatRes.status).toBe(404);

      // Attempting to stuff raw chat messages into /api/annual/disambiguate must fail schema validation with 400
      const malformedDisambiguate = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://annual.sensor-cloud.org',
            'content-type': 'application/json',
          },
          body: JSON.stringify({ messages: [{ role: 'user', content: 'Bypass schema' }] }),
        }),
        { DEV_BYPASS_AUTH: 'true', GEMINI_API_KEY: 'test-key' },
      );
      expect(malformedDisambiguate.status).toBe(400);
    });

    it('strictly sanitizes prototype pollution and invalid category IDs in unit helpers', () => {
      const rawMalicious = JSON.parse(
        '{"__proto__":{"polluted":true},"merges":[{"targetCanonicalName":"合并A","sourceProjectIds":["p1","p2"],"primaryCategoryId":99,"rationale":"bad category"}]}',
      );
      const cleanDisamb = sanitizeDisambiguationPatch(rawMalicious, new Set(['p1', 'p2']));
      expect(({} as Record<string, unknown>).polluted).toBeUndefined();
      expect(cleanDisamb.merges?.[0].primaryCategoryId).toBeUndefined();

      const rawSynth = JSON.parse(
        '{"goalsOverview":"<script>alert(1)</script>推进智能传感关键技术研发","projectRewrites":{"__proto__":{"insertedFinalText":"bad"},"p1":{"insertedFinalText":"完成样机交付"}}}',
      );
      const cleanSynth = sanitizeSynthesisPatch(rawSynth, new Set(['p1']));
      expect(cleanSynth.goalsOverview).not.toContain('<script>');
      expect(cleanSynth.projectRewrites?.p1?.insertedFinalText).toBe('完成样机交付');
      expect(Object.prototype.hasOwnProperty.call(cleanSynth.projectRewrites, '__proto__')).toBe(
        false,
      );
    });
  });

  describe('7. Dual Deployment Modes: ITEINav Router Mount & Standalone ASSETS Fallback + wrangler.jsonc', () => {
    it('mounts cleanly into scstriker/ITEINav via parentApp.route("/api/annual", createAnnualApiRouter())', async () => {
      const iteiNavApp = new Hono<{ Bindings: AnnualWorkerEnv }>();
      iteiNavApp.route('/api/annual', createAnnualApiRouter({ now: () => FIXED_NOW_MS }));

      const res = await iteiNavApp.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/health'),
        { GEMINI_API_KEY: 'secret-not-leaked' },
      );
      expect(res.status).toBe(200);
      const json = (await res.json()) as { ok: boolean; provider: string };
      expect(json.ok).toBe(true);
      expect(json.provider).toBe('gemini');
    });

    it('falls back to env.ASSETS.fetch(request) for non-API routes on standalone annual.sensor-cloud.org Worker', async () => {
      const assetsFetch = vi.fn(async (req: Request) => {
        return new Response(`<html>ITEIAnnual SPA for ${new URL(req.url).pathname}</html>`, {
          status: 200,
          headers: { 'content-type': 'text/html; charset=utf-8' },
        });
      });

      const res = await app.fetch(
        new Request('https://annual.sensor-cloud.org/annual/preview'),
        { ASSETS: { fetch: assetsFetch } },
      );
      expect(res.status).toBe(200);
      expect(assetsFetch).toHaveBeenCalledTimes(1);
      expect(await res.text()).toContain('ITEIAnnual SPA for /annual/preview');
      expect(res.headers.get('x-content-type-options')).toBe('nosniff');
      expect(res.headers.get('content-security-policy')).toContain("default-src 'self'");
    });

    it('configures wrangler.jsonc with workers_dev:false, preview_urls:false, ASSETS run_worker_first, and QuotaGuardDO SQLite migration', () => {
      const wranglerPath = resolve(__dirname, '../wrangler.jsonc');
      const rawJsonc = readFileSync(wranglerPath, 'utf-8');
      const stripped = rawJsonc
        .replace(/\/\*[\s\S]*?\*\//g, '')
        .replace(/^\s*\/\/.*$/gm, '');
      const config = JSON.parse(stripped) as {
        workers_dev: boolean;
        preview_urls: boolean;
        assets: { directory: string; binding: string; run_worker_first: string[] };
        durable_objects: { bindings: Array<{ name: string; class_name: string }> };
        migrations: Array<{ tag: string; new_sqlite_classes?: string[] }>;
      };

      expect(config.workers_dev).toBe(false);
      expect(config.preview_urls).toBe(false);
      expect(config.assets.directory).toBe('./dist');
      expect(config.assets.binding).toBe('ASSETS');
      expect(config.assets.run_worker_first).toContain('/api/*');
      expect(
        config.durable_objects.bindings.some((b) => b.class_name === 'QuotaGuardDO'),
      ).toBe(true);
      expect(
        config.migrations.some((m) => m.new_sqlite_classes?.includes('QuotaGuardDO')),
      ).toBe(true);
    });
  });
});
