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
import {
  clearJwksCache,
  signBetterAuthCookieValue,
  validateContextUserAccess,
  type IdentityDirectoryAccount,
  type IdentityDirectoryBinding,
} from '../worker/src/auth';
import {
  handleIteiAnnualSubpath,
  mountIteiAnnualIntoNav,
  type TeamAccount,
} from '../iteinav-integration/iteinav-hono-mount';
import app, {
  createAnnualApiRouter,
  createStandaloneWorkerApp,
  QuotaGuardDO,
  STRICT_CSP_HEADER,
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
        { DEV_BYPASS_AUTH: 'true', ENVIRONMENT: 'development' },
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

    it('allows local development requests when DEV_BYPASS_AUTH=true on localhost or ENVIRONMENT=development, and rejects non-localhost or production', async () => {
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

      // Non-localhost with DEV_BYPASS_AUTH=true MUST be rejected unless ENVIRONMENT === 'development'
      const nonLocalNoEnvRes = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://annual.sensor-cloud.org',
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        { DEV_BYPASS_AUTH: 'true' },
      );
      expect(nonLocalNoEnvRes.status).toBe(401);

      // Explicit ENVIRONMENT === 'development' permits DEV_BYPASS_AUTH=true
      const explicitDevEnvRes = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://annual.sensor-cloud.org',
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        { DEV_BYPASS_AUTH: 'true', ENVIRONMENT: 'development' },
      );
      expect(explicitDevEnvRes.status).toBe(200);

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

      // Production must block DEV_BYPASS_AUTH even on localhost hostnames
      const prodLocalhostRes = await app.fetch(
        new Request('http://localhost:3000/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'http://localhost:3000',
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        { DEV_BYPASS_AUTH: 'true', ENVIRONMENT: 'production' },
      );
      expect(prodLocalhostRes.status).toBe(401);
    });

    it('rejects revoked session cookies with valid HMAC BETTER_AUTH_SECRET when ITEINAV_AUTH_VERIFY_URL returns 401, and skips upstream probe on forged HMAC', async () => {
      const secret = 'iteinav-better-auth-prod-secret-key-2026';
      const verifyUrl = 'https://nav.sensor-cloud.org/api/auth/get-session';
      const validSignedCookie = await signBetterAuthCookieValue(
        'sess_REVOKED_LOGGED_OUT_TOKEN_2026',
        secret,
      );

      let verifyEndpointCalls = 0;
      let shouldAcceptRemote = false;
      vi.spyOn(globalThis, 'fetch').mockImplementation(async (input) => {
        const url = typeof input === 'string' ? input : input instanceof URL ? input.toString() : input.url;
        if (url === verifyUrl) {
          verifyEndpointCalls += 1;
          if (!shouldAcceptRemote) {
            return new Response(JSON.stringify({ error: 'session_revoked' }), { status: 401 });
          }
          return new Response(
            JSON.stringify({
              user: { id: 'u-bob', email: 'bob@itei.cn', name: '鲍勃' },
              session: { id: 's-bob', userId: 'u-bob' },
            }),
            { status: 200, headers: { 'content-type': 'application/json' } },
          );
        }
        throw new Error(`Unexpected fetch URL: ${url}`);
      });

      const envBoth: AnnualWorkerEnv = {
        ENVIRONMENT: 'production',
        BETTER_AUTH_SECRET: secret,
        ITEINAV_AUTH_VERIFY_URL: verifyUrl,
        ALLOW_MEMORY_QUOTA_FALLBACK: 'true',
      };

      // 1. Forged HMAC cookie fails immediately WITHOUT calling upstream verify endpoint
      const forgedRes = await app.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://nav.sensor-cloud.org',
            cookie: `__Secure-better-auth.session_token=sess_REVOKED_LOGGED_OUT_TOKEN_2026.forgedSig12345678901234567890123456789012==`,
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        envBoth,
      );
      expect(forgedRes.status).toBe(401);
      expect(verifyEndpointCalls).toBe(0);

      // 2. Valid HMAC signature + revoked upstream session (401) MUST NOT short-circuit -> rejected 401!
      const revokedRes = await app.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://nav.sensor-cloud.org',
            cookie: `__Secure-better-auth.session_token=${encodeURIComponent(validSignedCookie)}`,
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        envBoth,
      );
      expect(revokedRes.status).toBe(401);
      expect(verifyEndpointCalls).toBe(1);

      // 3. Valid HMAC signature + active upstream session (200) -> succeeds and surfaces viewer name/email on /health
      shouldAcceptRemote = true;
      const activeRes = await app.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://nav.sensor-cloud.org',
            cookie: `__Secure-better-auth.session_token=${encodeURIComponent(validSignedCookie)}`,
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        envBoth,
      );
      expect(activeRes.status).toBe(200);
      expect(verifyEndpointCalls).toBe(2);

      const healthRes = await app.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/health', {
          headers: {
            cookie: `__Secure-better-auth.session_token=${encodeURIComponent(validSignedCookie)}`,
          },
        }),
        envBoth,
      );
      expect(healthRes.status).toBe(200);
      const healthJson = (await healthRes.json()) as {
        viewer: { authenticated: boolean; subject?: string; email?: string; name?: string; method?: string };
      };
      expect(healthJson.viewer).toEqual({
        authenticated: true,
        subject: 'bob@itei.cn',
        email: 'bob@itei.cn',
        name: '鲍勃',
        method: 'iteinav-session',
      });
    });

    it('rejects bare BETTER_AUTH_SECRET HMAC cookie without ITEINAV_AUTH_VERIFY_URL when ENVIRONMENT=production', async () => {
      const secret = 'iteinav-better-auth-prod-secret-key-2026';
      const signedCookieVal = await signBetterAuthCookieValue(
        'sess_01JFM9ITEINAVSESSIONTOKEN8899',
        secret,
      );

      const prodBareHmacRes = await app.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://nav.sensor-cloud.org',
            cookie: `__Secure-better-auth.session_token=${encodeURIComponent(signedCookieVal)}`,
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        {
          ENVIRONMENT: 'production',
          BETTER_AUTH_SECRET: secret,
          ALLOW_MEMORY_QUOTA_FALLBACK: 'true',
        },
      );
      expect(prodBareHmacRes.status).toBe(401);
    });

    it('inherits upstream ITEINav Hono context user c.set("user", ...) seamlessly and surfaces viewer in /api/annual/health', async () => {
      type NavVars = { user: { id: string; email?: string; name?: string } | null };
      const navApp = new Hono<{ Bindings: AnnualWorkerEnv; Variables: NavVars }>();
      let injectedUser: NavVars['user'] = {
        id: 'u1',
        email: 'alice@itei.cn',
        name: 'Alice',
      };
      navApp.use('*', async (c, next) => {
        c.set('user', injectedUser);
        await next();
      });
      mountIteiAnnualIntoNav(navApp, { now: () => FIXED_NOW_MS });

      const env: AnnualWorkerEnv = {
        ENVIRONMENT: 'production',
        ALLOW_MEMORY_QUOTA_FALLBACK: 'true',
      };

      // 1. Authenticated viewer on /api/annual/health
      const healthRes = await navApp.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/health'),
        env,
      );
      expect(healthRes.status).toBe(200);
      const healthJson = (await healthRes.json()) as {
        ok: boolean;
        viewer: { authenticated: boolean; subject?: string; email?: string; name?: string; method?: string };
      };
      expect(healthJson.ok).toBe(true);
      expect(healthJson.viewer).toEqual({
        authenticated: true,
        subject: 'alice@itei.cn',
        email: 'alice@itei.cn',
        name: 'Alice',
        method: 'iteinav-session',
      });

      // 2. Mutating POST /api/annual/disambiguate succeeds via inherited context user without cookies/JWTs
      const postRes = await navApp.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://nav.sensor-cloud.org',
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        env,
      );
      expect(postRes.status).toBe(200);

      // 3. Unauthenticated request (user = null) still returns 200 on /health with authenticated: false, and 401 on POST
      injectedUser = null;
      const anonHealthRes = await navApp.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/health'),
        env,
      );
      expect(anonHealthRes.status).toBe(200);
      const anonHealthJson = (await anonHealthRes.json()) as {
        viewer: { authenticated: boolean; code?: string };
      };
      expect(anonHealthJson.viewer).toEqual({ authenticated: false, code: 'unauthorized' });

      const anonPostRes = await navApp.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://nav.sensor-cloud.org',
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        env,
      );
      expect(anonPostRes.status).toBe(401);
    });
  });

  describe('5. QuotaGuard Circuit Breaker (SQLite Durable Object & 429 Chinese Error JSON)', () => {
    it('enforces daily request cap via QuotaGuardDO SQLite storage and returns 429 with Chinese error JSON when exceeded', async () => {
      const { namespace, inspectRows } = createMockSqliteDoNamespace();
      const env: AnnualWorkerEnv = {
        DEV_BYPASS_AUTH: 'true',
        ENVIRONMENT: 'development',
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

    it('validates business payloads BEFORE consuming quota so invalid 400 requests never deduct quota', async () => {
      const { namespace, inspectRows } = createMockSqliteDoNamespace();
      const env: AnnualWorkerEnv = {
        DEV_BYPASS_AUTH: 'true',
        ENVIRONMENT: 'development',
        ANNUAL_DAILY_QUOTA: '1',
        QUOTA_GUARD: namespace,
      };

      // Send multiple invalid 400 business payloads to /disambiguate and /synthesize
      const badDisambiguate = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://annual.sensor-cloud.org',
            'content-type': 'application/json',
          },
          body: JSON.stringify({ year: 1990, clusters: 'not-an-array' }),
        }),
        env,
      );
      expect(badDisambiguate.status).toBe(400);

      const badSynthesize = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/synthesize', {
          method: 'POST',
          headers: {
            origin: 'https://annual.sensor-cloud.org',
            'content-type': 'application/json',
          },
          body: JSON.stringify({ year: 2026, employeeName: '', totalAnnualDays: -5, categories: [] }),
        }),
        env,
      );
      expect(badSynthesize.status).toBe(400);

      // Zero quota rows should have been consumed by invalid 400 requests
      expect(inspectRows()).toEqual([]);

      // The single allowed daily request (quota = 1) must still succeed!
      const validRes = await app.fetch(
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
      expect(validRes.status).toBe(200);
      expect(validRes.headers.get('x-ratelimit-remaining')).toBe('0');

      // Subsequent valid request now hits 429
      const overQuotaRes = await app.fetch(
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
      expect(overQuotaRes.status).toBe(429);
    });

    it('isolates per-account quota via ANNUAL_USER_DAILY_QUOTA so User A hitting 429 never blocks User B', async () => {
      const { namespace, inspectRows } = createMockSqliteDoNamespace();
      type NavVars = { user: { id: string; email: string; name: string } };
      const navApp = new Hono<{ Bindings: AnnualWorkerEnv; Variables: NavVars }>();
      navApp.use('*', async (c, next) => {
        const actor = c.req.header('x-test-actor') ?? 'alice';
        if (actor === 'alice') {
          c.set('user', { id: 'u-alice', email: 'user-a@itei.cn', name: 'Alice' });
        } else {
          c.set('user', { id: 'u-bob', email: 'user-b@itei.cn', name: 'Bob' });
        }
        await next();
      });
      mountIteiAnnualIntoNav(navApp, { now: () => FIXED_NOW_MS });

      const env: AnnualWorkerEnv = {
        ENVIRONMENT: 'production',
        ANNUAL_DAILY_QUOTA: '200',
        ANNUAL_USER_DAILY_QUOTA: '2',
        QUOTA_GUARD: namespace,
      };

      const sendForActor = (actor: 'alice' | 'bob') =>
        navApp.fetch(
          new Request('https://nav.sensor-cloud.org/api/annual/disambiguate', {
            method: 'POST',
            headers: {
              origin: 'https://nav.sensor-cloud.org',
              'content-type': 'application/json',
              'x-test-actor': actor,
            },
            body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
          }),
          env,
        );

      // User A consumes her 2 daily requests
      expect((await sendForActor('alice')).status).toBe(200);
      expect((await sendForActor('alice')).status).toBe(200);
      // User A's 3rd and 4th requests hit 429
      const aliceDenied = await sendForActor('alice');
      expect(aliceDenied.status).toBe(429);
      expect((await sendForActor('alice')).status).toBe(429);

      // User B still succeeds independently with his own 2-request allowance!
      const bobOk1 = await sendForActor('bob');
      expect(bobOk1.status).toBe(200);
      expect(bobOk1.headers.get('x-ratelimit-limit')).toBe('2');
      expect(bobOk1.headers.get('x-ratelimit-remaining')).toBe('1');
      const bobOk2 = await sendForActor('bob');
      expect(bobOk2.status).toBe(200);
      expect(bobOk2.headers.get('x-ratelimit-remaining')).toBe('0');
      expect((await sendForActor('bob')).status).toBe(429);

      // Global counter must only equal 4 (2 from Alice + 2 from Bob; denied 429s never increment global!)
      const globalRow = inspectRows().find((r) => r.scope_key === 'global');
      expect(globalRow?.used_count).toBe(4);
    });

    it('fails closed with 503 in ENVIRONMENT=production when QUOTA_GUARD DO binding is missing unless ALLOW_MEMORY_QUOTA_FALLBACK=true', async () => {
      type NavVars = { user: { id: string; email: string } };
      const navApp = new Hono<{ Bindings: AnnualWorkerEnv; Variables: NavVars }>();
      navApp.use('*', async (c, next) => {
        c.set('user', { id: 'u1', email: 'alice@itei.cn' });
        await next();
      });
      mountIteiAnnualIntoNav(navApp);

      const resMissingDo = await navApp.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://nav.sensor-cloud.org',
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        { ENVIRONMENT: 'production' },
      );
      expect(resMissingDo.status).toBe(503);

      const resExplicitFallback = await navApp.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://nav.sensor-cloud.org',
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        { ENVIRONMENT: 'production', ALLOW_MEMORY_QUOTA_FALLBACK: 'true' },
      );
      expect(resExplicitFallback.status).toBe(200);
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
          ENVIRONMENT: 'development',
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
      let capturedRawRequestBody = '';

      vi.spyOn(globalThis, 'fetch').mockImplementation(async (input, init) => {
        const req = input instanceof Request ? input : new Request(input, init);
        capturedUrl = req.url;
        capturedAuthHeader = req.headers.get('authorization');
        capturedRawRequestBody = await req.text();
        const parsedReq = JSON.parse(capturedRawRequestBody) as { model: string };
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
          ENVIRONMENT: 'development',
          LLM_BASE_URL: 'http://192.168.10.40:8000/v1',
          LLM_API_KEY: 'local-vllm-key',
          LLM_MODEL: 'Qwen2.5-72B-Instruct',
        },
      );

      expect(res.status).toBe(200);
      expect(capturedUrl).toBe('http://192.168.10.40:8000/v1/chat/completions');
      expect(capturedAuthHeader).toBe('Bearer local-vllm-key');
      expect(capturedModel).toBe('Qwen2.5-72B-Instruct');
      // Privacy invariant (Link-P1-04): employeeName MUST NEVER be forwarded to upstream LLM!
      expect(capturedRawRequestBody).not.toContain('employeeName');
      expect(capturedRawRequestBody).not.toContain(SAMPLE_SYNTHESIZE_REQ.employeeName);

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
          ENVIRONMENT: 'development',
          GEMINI_API_KEY: secretKey,
        },
      );
      expect(res.status).toBe(502);
      const errText = await res.text();
      expect(errText).not.toContain(secretKey);
    });

    it('omits employeeName from Gemini /synthesize upstream payload and aborts hanging LLM calls with 504 when LLM_TIMEOUT_MS expires', async () => {
      let geminiRawPayload = '';
      const fastRouter = createAnnualApiRouter({
        fetchImpl: async (_input, init) => {
          geminiRawPayload = String(init?.body ?? '');
          return new Response(
            JSON.stringify({
              candidates: [
                {
                  content: {
                    parts: [{ text: JSON.stringify({ goalsOverview: '推进智能传感器技术攻关' }) }],
                  },
                },
              ],
            }),
            { status: 200, headers: { 'content-type': 'application/json' } },
          );
        },
      });

      const okRes = await fastRouter.fetch(
        new Request('https://annual.sensor-cloud.org/synthesize', {
          method: 'POST',
          headers: {
            origin: 'https://annual.sensor-cloud.org',
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_SYNTHESIZE_REQ),
        }),
        {
          DEV_BYPASS_AUTH: 'true',
          ENVIRONMENT: 'development',
          GEMINI_API_KEY: 'AIzaSy_TEST_PRIVACY_KEY',
        },
      );
      expect(okRes.status).toBe(200);
      expect(geminiRawPayload).not.toContain('employeeName');
      expect(geminiRawPayload).not.toContain(SAMPLE_SYNTHESIZE_REQ.employeeName);

      // Now simulate a hanging upstream LLM endpoint that waits on AbortSignal
      let signalAborted = false;
      const hangingRouter = createAnnualApiRouter({
        fetchImpl: (_input, init) =>
          new Promise<Response>((_resolve, reject) => {
            init?.signal?.addEventListener('abort', () => {
              signalAborted = true;
              const abortErr = new Error('The operation was aborted.');
              abortErr.name = 'AbortError';
              reject(abortErr);
            });
          }),
      });

      const geminiTimeoutRes = await hangingRouter.fetch(
        new Request('https://annual.sensor-cloud.org/synthesize', {
          method: 'POST',
          headers: {
            origin: 'https://annual.sensor-cloud.org',
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_SYNTHESIZE_REQ),
        }),
        {
          DEV_BYPASS_AUTH: 'true',
          ENVIRONMENT: 'development',
          GEMINI_API_KEY: 'AIzaSy_TEST_TIMEOUT_KEY',
          LLM_TIMEOUT_MS: '25',
        },
      );
      expect(geminiTimeoutRes.status).toBe(504);
      expect(signalAborted).toBe(true);
      const timeoutJson = (await geminiTimeoutRes.json()) as {
        ok: boolean;
        error: { code: string; message: string };
      };
      expect(timeoutJson.ok).toBe(false);
      expect(timeoutJson.error.code).toBe('llm_upstream_error');
      expect(timeoutJson.error.message).toContain('超时');

      // Also verify OpenAI-compatible upstream timeout returns 504 even if fetch delays past timeout
      let cleanupStubbornTimer: ReturnType<typeof setTimeout> | undefined;
      const stubbornHangingRouter = createAnnualApiRouter({
        fetchImpl: () =>
          new Promise<Response>((resolve) => {
            cleanupStubbornTimer = setTimeout(() => {
              resolve(new Response('{}', { status: 200 }));
            }, 200);
          }),
      });
      const qwenTimeoutRes = await stubbornHangingRouter.fetch(
        new Request('https://annual.sensor-cloud.org/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://annual.sensor-cloud.org',
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        {
          DEV_BYPASS_AUTH: 'true',
          ENVIRONMENT: 'development',
          LLM_BASE_URL: 'http://192.168.10.40:8000/v1',
          LLM_TIMEOUT_MS: '25',
        },
      );
      if (cleanupStubbornTimer !== undefined) {
        clearTimeout(cleanupStubbornTimer);
      }
      expect(qwenTimeoutRes.status).toBe(504);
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
        { DEV_BYPASS_AUTH: 'true', ENVIRONMENT: 'development', GEMINI_API_KEY: 'test-key' },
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

    it('configures wrangler.jsonc with workers_dev:false, preview_urls:false, ASSETS run_worker_first:true, IDENTITY RPC binding, session auth vars, and QuotaGuardDO SQLite migration', () => {
      const wranglerPath = resolve(__dirname, '../wrangler.jsonc');
      const rawJsonc = readFileSync(wranglerPath, 'utf-8');
      const stripped = rawJsonc
        .replace(/\/\*[\s\S]*?\*\//g, '')
        .replace(/^\s*\/\/.*$/gm, '');
      const config = JSON.parse(stripped) as {
        workers_dev: boolean;
        preview_urls: boolean;
        assets: { directory: string; binding: string; run_worker_first: boolean | string[] };
        services?: Array<{ binding: string; service: string; entrypoint?: string }>;
        durable_objects: { bindings: Array<{ name: string; class_name: string }> };
        migrations: Array<{ tag: string; new_sqlite_classes?: string[] }>;
        vars: Record<string, string>;
      };

      expect(config.workers_dev).toBe(false);
      expect(config.preview_urls).toBe(false);
      expect(config.vars.ENVIRONMENT).toBe('production');
      expect(config.vars.AUTH_MODE).toBe('session');
      expect(config.vars.ITEINAV_LOGIN_URL).toBe(
        'https://nav.sensor-cloud.org/sign-in?return_to=https%3A%2F%2Fannual.sensor-cloud.org%2F',
      );
      expect(config.vars.ITEINAV_LOGOUT_URL).toBe('https://nav.sensor-cloud.org/logout');
      expect(config.assets.directory).toBe('./dist');
      expect(config.assets.binding).toBe('ASSETS');
      expect(config.assets.run_worker_first).toBe(true);
      expect(config.services).toContainEqual({
        binding: 'IDENTITY',
        service: 'iteinav-identity',
        entrypoint: 'IdentityDirectory',
      });
      expect(
        config.durable_objects.bindings.some((b) => b.class_name === 'QuotaGuardDO'),
      ).toBe(true);
      expect(
        config.migrations.some((m) => m.new_sqlite_classes?.includes('QuotaGuardDO')),
      ).toBe(true);
    });

    it('configures public/_headers with strict security headers matching STRICT_CSP_HEADER and standalone .github/workflows/ci.yml without Cloudflare secrets', () => {
      const headersPath = resolve(__dirname, '../public/_headers');
      const headersRaw = readFileSync(headersPath, 'utf-8');
      expect(headersRaw).toContain('/*');
      expect(headersRaw).toContain('X-Content-Type-Options: nosniff');
      expect(headersRaw).toContain('X-Frame-Options: DENY');
      expect(headersRaw).toContain('Referrer-Policy: strict-origin-when-cross-origin');
      expect(headersRaw).toContain(`Content-Security-Policy: ${STRICT_CSP_HEADER}`);

      const ciPath = resolve(__dirname, '../.github/workflows/ci.yml');
      const ciRaw = readFileSync(ciPath, 'utf-8');
      expect(ciRaw).toContain('pull_request');
      expect(ciRaw).toContain('npm run typecheck');
      expect(ciRaw).toContain('npm test');
      expect(ciRaw).toContain('npm run build:iteinav');
      expect(ciRaw).toContain('test -f dist/_headers');
      expect(ciRaw).not.toContain('CLOUDFLARE_API_TOKEN');
    });
  });

  describe('8. ITEINav Host Subpath Auth, IdentityDirectory RPC & OWASP Logout', () => {
    it('validates TeamAccount contextUser with username/role/name and fails closed 403 on inactive, banned, or forbidden role', async () => {
      expect(validateContextUserAccess(null)).toBeNull();
      expect(validateContextUserAccess(undefined)).toBeNull();
      expect(validateContextUserAccess('not-an-object')).toBeNull();
      expect(validateContextUserAccess({})).toBeNull();
      expect(validateContextUserAccess({ id: 'u-banned', email: 'b@itei.cn', banned: true })).toEqual({
        ok: false,
        status: 403,
        code: 'account_disabled',
        message: '当前 ITEINav 账号已停用或未激活，无法访问。',
      });
      expect(validateContextUserAccess({ id: 'u-banned-num', email: 'b2@itei.cn', banned: 1 })).toEqual({
        ok: false,
        status: 403,
        code: 'account_disabled',
        message: '当前 ITEINav 账号已停用或未激活，无法访问。',
      });
      expect(
        validateContextUserAccess({
          id: 'u-guest',
          username: 'guest01',
          email: 'guest@itei.cn',
          role: 'guest',
          active: true,
        }),
      ).toEqual({
        ok: false,
        status: 403,
        code: 'forbidden_role',
        message: '当前账号无访问年度工作总结应用的权限。',
      });
      expect(validateContextUserAccess({ username: 'chenshi', role: 'user', active: true })).toEqual({
        ok: true,
        subject: 'chenshi',
        username: 'chenshi',
        role: 'user',
      });

      type NavVars = { user: TeamAccount | null };
      const navApp = new Hono<{ Bindings: AnnualWorkerEnv; Variables: NavVars }>();
      let currentAccount: TeamAccount | null = {
        id: 'acc-chenshi',
        username: 'chenshi',
        email: 'chenshi@itei.cn',
        role: 'admin',
        active: true,
        name: '陈实',
      };
      navApp.use('*', async (c, next) => {
        c.set('user', currentAccount);
        await next();
      });
      mountIteiAnnualIntoNav(navApp, { now: () => FIXED_NOW_MS });

      const env: AnnualWorkerEnv = {
        ENVIRONMENT: 'production',
        ALLOW_MEMORY_QUOTA_FALLBACK: 'true',
      };

      // Active TeamAccount -> 200 on /health with username, role, name and 200 on /disambiguate
      const okHealth = await navApp.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/health'),
        env,
      );
      expect(okHealth.status).toBe(200);
      const okHealthJson = (await okHealth.json()) as {
        viewer: {
          authenticated: boolean;
          subject?: string;
          email?: string;
          username?: string;
          name?: string;
          role?: string;
          method?: string;
        };
      };
      expect(okHealthJson.viewer).toEqual({
        authenticated: true,
        subject: 'chenshi@itei.cn',
        email: 'chenshi@itei.cn',
        username: 'chenshi',
        name: '陈实',
        role: 'admin',
        method: 'iteinav-session',
      });

      const okPost = await navApp.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://nav.sensor-cloud.org',
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        env,
      );
      expect(okPost.status).toBe(200);

      // Inactive TeamAccount (active: false) -> fail-closed 403 on /disambiguate and authenticated: false on /health
      currentAccount = {
        id: 'acc-disabled',
        username: 'inactive_user',
        email: 'inactive@itei.cn',
        role: 'user',
        active: false,
        name: '停用账号',
      };
      const disabledHealth = await navApp.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/health'),
        env,
      );
      expect(disabledHealth.status).toBe(200);
      const disabledHealthJson = (await disabledHealth.json()) as {
        viewer: { authenticated: boolean; code?: string };
      };
      expect(disabledHealthJson.viewer).toEqual({
        authenticated: false,
        code: 'account_disabled',
      });

      const disabledPost = await navApp.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://nav.sensor-cloud.org',
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        env,
      );
      expect(disabledPost.status).toBe(403);
      const disabledErr = (await disabledPost.json()) as { ok: boolean; error: { code: string } };
      expect(disabledErr.ok).toBe(false);
      expect(disabledErr.error.code).toBe('account_disabled');

      // Forbidden role -> fail-closed 403
      currentAccount = {
        id: 'acc-viewer',
        username: 'readonly_guest',
        email: 'guest@itei.cn',
        role: 'guest',
        active: true,
      };
      const badRolePost = await navApp.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://nav.sensor-cloud.org',
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        env,
      );
      expect(badRolePost.status).toBe(403);
      const badRoleErr = (await badRolePost.json()) as { ok: boolean; error: { code: string } };
      expect(badRoleErr.error.code).toBe('forbidden_role');
    });

    it('authenticates via env.IDENTITY.getAccountBySession in AUTH_MODE=session (active -> 200, banned -> 403, null -> 401, throw -> 503)', async () => {
      let mode: 'active' | 'banned' | 'null' | 'throw' = 'active';
      const activeAccount: IdentityDirectoryAccount = {
        id: 'id-wang',
        username: 'wangming',
        email: 'wangming@itei.cn',
        role: 'user',
        active: true,
        name: '王明',
      };
      const bannedAccount: IdentityDirectoryAccount = {
        id: 'id-banned',
        username: 'banned_u',
        email: 'banned@itei.cn',
        role: 'user',
        active: false,
        name: '已停用',
      };

      const getAccountBySession = vi.fn(async (_cookie: string) => {
        if (mode === 'active') return activeAccount;
        if (mode === 'banned') return bannedAccount;
        if (mode === 'null') return null;
        throw new Error('RPC connection refused');
      });
      const identity: IdentityDirectoryBinding = {
        getAccountByEmail: vi.fn(async () => null),
        getAccountBySession,
      };

      const env: AnnualWorkerEnv = {
        ENVIRONMENT: 'production',
        AUTH_MODE: 'session',
        IDENTITY: identity,
        ALLOW_MEMORY_QUOTA_FALLBACK: 'true',
      };

      const makePost = () =>
        app.fetch(
          new Request('https://nav.sensor-cloud.org/api/annual/disambiguate', {
            method: 'POST',
            headers: {
              origin: 'https://nav.sensor-cloud.org',
              cookie: '__Secure-better-auth.session_token=sess_live_token_abc123',
              'content-type': 'application/json',
            },
            body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
          }),
          env,
        );

      // 1. Active account -> 200 + viewer metadata on /health
      mode = 'active';
      const activeRes = await makePost();
      expect(activeRes.status).toBe(200);
      expect(getAccountBySession).toHaveBeenCalledWith(
        '__Secure-better-auth.session_token=sess_live_token_abc123',
      );

      const healthRes = await app.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/health', {
          headers: { cookie: '__Secure-better-auth.session_token=sess_live_token_abc123' },
        }),
        env,
      );
      expect(healthRes.status).toBe(200);
      const healthJson = (await healthRes.json()) as {
        auth: { identityBound: boolean; authMode: string | null; iteiNavSessionConfigured: boolean };
        viewer: {
          authenticated: boolean;
          subject?: string;
          email?: string;
          username?: string;
          name?: string;
          role?: string;
          method?: string;
        };
      };
      expect(healthJson.auth.identityBound).toBe(true);
      expect(healthJson.auth.authMode).toBe('session');
      expect(healthJson.auth.iteiNavSessionConfigured).toBe(true);
      expect(healthJson.viewer).toEqual({
        authenticated: true,
        subject: 'wangming@itei.cn',
        email: 'wangming@itei.cn',
        username: 'wangming',
        name: '王明',
        role: 'user',
        method: 'iteinav-session',
      });

      // 2. Banned / inactive account -> 403 account_disabled
      mode = 'banned';
      const bannedRes = await makePost();
      expect(bannedRes.status).toBe(403);
      const bannedJson = (await bannedRes.json()) as { error: { code: string } };
      expect(bannedJson.error.code).toBe('account_disabled');

      // 3. Null (unauthenticated / expired session) -> 401 unauthorized
      mode = 'null';
      const nullRes = await makePost();
      expect(nullRes.status).toBe(401);

      // 4. RPC throws -> 503 identity_unavailable
      mode = 'throw';
      const errRes = await makePost();
      expect(errRes.status).toBe(503);
      const errJson = (await errRes.json()) as { error: { code: string } };
      expect(errJson.error.code).toBe('identity_unavailable');
    });

    it('enforces env.IDENTITY.getAccountByEmail on valid CF Access JWT (active -> 200 enriched, active:false / null -> 403, throw -> 503)', async () => {
      vi.spyOn(globalThis, 'fetch').mockImplementation(async (input) => {
        const url =
          typeof input === 'string' ? input : input instanceof URL ? input.toString() : input.url;
        if (url === `${TEAM_DOMAIN}/cdn-cgi/access/certs`) {
          return new Response(JSON.stringify(jwksPayload), { status: 200 });
        }
        throw new Error(`Unexpected fetch URL: ${url}`);
      });

      const validJwt = await signAccessJwt(validClaims({ email: 'chenshi@itei.cn' }));
      let lookupResult: IdentityDirectoryAccount | null | 'throw' = {
        id: 'id-chenshi',
        username: 'chenshi',
        email: 'chenshi@itei.cn',
        role: 'admin',
        active: true,
        name: '陈实',
      };

      const identity: IdentityDirectoryBinding = {
        getAccountByEmail: vi.fn(async () => {
          if (lookupResult === 'throw') {
            throw new Error('Identity directory RPC timeout');
          }
          return lookupResult;
        }),
      };

      const env: AnnualWorkerEnv = {
        ENVIRONMENT: 'production',
        AUTH_MODE: 'access',
        CF_ACCESS_TEAM_DOMAIN: TEAM_DOMAIN,
        CF_ACCESS_AUD: ACCESS_AUD,
        IDENTITY: identity,
        ALLOW_MEMORY_QUOTA_FALLBACK: 'true',
      };

      // 1. Active account in directory -> 200 and enriched /health viewer
      const okPost = await app.fetch(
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
      expect(okPost.status).toBe(200);
      expect(identity.getAccountByEmail).toHaveBeenCalledWith('chenshi@itei.cn');

      const okHealth = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/health', {
          headers: { 'cf-access-jwt-assertion': validJwt },
        }),
        env,
      );
      const okHealthJson = (await okHealth.json()) as {
        viewer: {
          authenticated: boolean;
          subject?: string;
          email?: string;
          username?: string;
          name?: string;
          role?: string;
          method?: string;
        };
      };
      expect(okHealthJson.viewer).toEqual({
        authenticated: true,
        subject: 'chenshi@itei.cn',
        email: 'chenshi@itei.cn',
        username: 'chenshi',
        name: '陈实',
        role: 'admin',
        method: 'cf-access-jwt',
      });

      // 2. Inactive account (active: false) -> 403 fail-closed!
      lookupResult = {
        id: 'id-chenshi',
        username: 'chenshi',
        email: 'chenshi@itei.cn',
        role: 'admin',
        active: false,
      };
      const disabledPost = await app.fetch(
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
      expect(disabledPost.status).toBe(403);
      const disabledErr = (await disabledPost.json()) as { error: { code: string } };
      expect(disabledErr.error.code).toBe('account_disabled');

      // 3. Unknown account (null) -> 403 fail-closed
      lookupResult = null;
      const missingPost = await app.fetch(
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
      expect(missingPost.status).toBe(403);

      // 4. RPC failure -> 503 identity_unavailable
      lookupResult = 'throw';
      const outagePost = await app.fetch(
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
      expect(outagePost.status).toBe(503);
      const outageErr = (await outagePost.json()) as { error: { code: string } };
      expect(outageErr.error.code).toBe('identity_unavailable');
    });

    it('fails closed with 403 when env.IDENTITY.getAccountByEmail is bound and a valid CF Access JWT lacks an email claim (Service Token)', async () => {
      vi.spyOn(globalThis, 'fetch').mockImplementation(async (input) => {
        const url =
          typeof input === 'string' ? input : input instanceof URL ? input.toString() : input.url;
        if (url === `${TEAM_DOMAIN}/cdn-cgi/access/certs`) {
          return new Response(JSON.stringify(jwksPayload), { status: 200 });
        }
        throw new Error(`Unexpected fetch URL: ${url}`);
      });

      const serviceTokenClaims = validClaims();
      delete serviceTokenClaims.email;
      serviceTokenClaims.sub = 'service-token-ci-runner-01';
      const serviceTokenJwt = await signAccessJwt(serviceTokenClaims);

      const getAccountByEmail = vi.fn(async () => ({
        id: 'id-should-not-be-called',
        username: 'unexpected',
        email: 'unexpected@itei.cn',
        role: 'admin',
        active: true,
      }));
      const env: AnnualWorkerEnv = {
        ENVIRONMENT: 'production',
        AUTH_MODE: 'access',
        CF_ACCESS_TEAM_DOMAIN: TEAM_DOMAIN,
        CF_ACCESS_AUD: ACCESS_AUD,
        IDENTITY: { getAccountByEmail },
        ALLOW_MEMORY_QUOTA_FALLBACK: 'true',
      };

      const postRes = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://annual.sensor-cloud.org',
            'cf-access-jwt-assertion': serviceTokenJwt,
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        env,
      );
      expect(postRes.status).toBe(403);
      const postJson = (await postRes.json()) as { ok: boolean; error: { code: string; message: string } };
      expect(postJson.ok).toBe(false);
      expect(postJson.error.code).toBe('account_disabled');
      expect(postJson.error.message).toContain('邮箱声明');
      expect(getAccountByEmail).not.toHaveBeenCalled();

      const healthRes = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/health', {
          headers: { 'cf-access-jwt-assertion': serviceTokenJwt },
        }),
        env,
      );
      expect(healthRes.status).toBe(200);
      const healthJson = (await healthRes.json()) as {
        viewer: { authenticated: boolean; code?: string };
      };
      expect(healthJson.viewer).toEqual({
        authenticated: false,
        code: 'account_disabled',
      });
    });

    it('returns HTTP 503 on GET /api/annual/health when auth backend has a transient 503 outage (identity_unavailable / access_unavailable)', async () => {
      const sessionEnv: AnnualWorkerEnv = {
        ENVIRONMENT: 'production',
        AUTH_MODE: 'session',
        IDENTITY: {
          getAccountByEmail: vi.fn(async () => null),
          getAccountBySession: vi.fn(async () => {
            throw new Error('D1 identity RPC temporarily unreachable');
          }),
        },
      };

      const sessionHealthRes = await app.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/health', {
          headers: {
            cookie: '__Secure-better-auth.session_token=sess_live_token_abc123',
          },
        }),
        sessionEnv,
      );
      expect(sessionHealthRes.status).toBe(503);
      expect(sessionHealthRes.headers.get('cache-control')).toBe('no-store');
      const sessionHealthJson = (await sessionHealthRes.json()) as {
        ok: boolean;
        degraded?: boolean;
        service?: string;
        viewer: { authenticated: boolean; code?: string };
        error?: { code: string; message: string };
      };
      expect(sessionHealthJson.ok).toBe(false);
      expect(sessionHealthJson.degraded).toBe(true);
      expect(sessionHealthJson.service).toBe('itei-annual-worker');
      expect(sessionHealthJson.viewer).toEqual({
        authenticated: false,
        code: 'identity_unavailable',
      });
      expect(sessionHealthJson.error?.code).toBe('identity_unavailable');

      // Also verify CF Access JWKS transient 503 outage returns HTTP 503 with access_unavailable
      vi.spyOn(globalThis, 'fetch').mockImplementation(async () => {
        return new Response('JWKS upstream outage', { status: 500 });
      });
      const validJwt = await signAccessJwt(validClaims());
      const accessHealthRes = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/health', {
          headers: { 'cf-access-jwt-assertion': validJwt },
        }),
        {
          ENVIRONMENT: 'production',
          CF_ACCESS_TEAM_DOMAIN: TEAM_DOMAIN,
          CF_ACCESS_AUD: ACCESS_AUD,
        },
      );
      expect(accessHealthRes.status).toBe(503);
      const accessHealthJson = (await accessHealthRes.json()) as {
        ok: boolean;
        degraded?: boolean;
        viewer: { authenticated: boolean; code?: string };
        error?: { code: string };
      };
      expect(accessHealthJson.ok).toBe(false);
      expect(accessHealthJson.degraded).toBe(true);
      expect(accessHealthJson.viewer).toEqual({
        authenticated: false,
        code: 'access_unavailable',
      });
      expect(accessHealthJson.error?.code).toBe('access_unavailable');
    });

    it('returns 403 forbidden_role (not account_disabled) for active IDENTITY accounts with disallowed role, while preserving account_disabled for inactive accounts', async () => {
      vi.spyOn(globalThis, 'fetch').mockImplementation(async (input) => {
        const url =
          typeof input === 'string' ? input : input instanceof URL ? input.toString() : input.url;
        if (url === `${TEAM_DOMAIN}/cdn-cgi/access/certs`) {
          return new Response(JSON.stringify(jwksPayload), { status: 200 });
        }
        throw new Error(`Unexpected fetch URL: ${url}`);
      });

      const activeGuestAccount: IdentityDirectoryAccount = {
        id: 'id-guest',
        username: 'guest_user',
        email: 'guest@itei.cn',
        role: 'guest',
        active: true,
        name: '访客账号',
      };
      const inactiveGuestAccount: IdentityDirectoryAccount = {
        ...activeGuestAccount,
        active: false,
      };

      // 1. Session RPC path: active + role:'guest' -> 403 forbidden_role
      const sessionEnv: AnnualWorkerEnv = {
        ENVIRONMENT: 'production',
        AUTH_MODE: 'session',
        IDENTITY: {
          getAccountByEmail: vi.fn(async () => activeGuestAccount),
          getAccountBySession: vi.fn(async () => activeGuestAccount),
        },
        ALLOW_MEMORY_QUOTA_FALLBACK: 'true',
      };
      const sessionPostRes = await app.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://nav.sensor-cloud.org',
            cookie: '__Secure-better-auth.session_token=sess_guest_token_001',
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        sessionEnv,
      );
      expect(sessionPostRes.status).toBe(403);
      const sessionErr = (await sessionPostRes.json()) as { ok: boolean; error: { code: string; message: string } };
      expect(sessionErr.ok).toBe(false);
      expect(sessionErr.error.code).toBe('forbidden_role');
      expect(sessionErr.error.message).toBe('当前账号无访问年度工作总结应用的权限。');

      const sessionHealthRes = await app.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/health', {
          headers: { cookie: '__Secure-better-auth.session_token=sess_guest_token_001' },
        }),
        sessionEnv,
      );
      expect(sessionHealthRes.status).toBe(200);
      const sessionHealthJson = (await sessionHealthRes.json()) as {
        viewer: { authenticated: boolean; code?: string };
      };
      expect(sessionHealthJson.viewer).toEqual({
        authenticated: false,
        code: 'forbidden_role',
      });

      // 2. Email RPC path (CF Access JWT): active + role:'guest' -> 403 forbidden_role
      const validJwt = await signAccessJwt(validClaims({ email: 'guest@itei.cn' }));
      const emailEnv: AnnualWorkerEnv = {
        ENVIRONMENT: 'production',
        AUTH_MODE: 'access',
        CF_ACCESS_TEAM_DOMAIN: TEAM_DOMAIN,
        CF_ACCESS_AUD: ACCESS_AUD,
        IDENTITY: {
          getAccountByEmail: vi.fn(async () => activeGuestAccount),
        },
        ALLOW_MEMORY_QUOTA_FALLBACK: 'true',
      };
      const emailPostRes = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://annual.sensor-cloud.org',
            'cf-access-jwt-assertion': validJwt,
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        emailEnv,
      );
      expect(emailPostRes.status).toBe(403);
      const emailErr = (await emailPostRes.json()) as { ok: boolean; error: { code: string; message: string } };
      expect(emailErr.ok).toBe(false);
      expect(emailErr.error.code).toBe('forbidden_role');
      expect(emailErr.error.message).toBe('当前账号无访问年度工作总结应用的权限。');

      // 3. Precedence: inactive + role:'guest' -> active check runs FIRST -> 403 account_disabled
      const inactiveEnv: AnnualWorkerEnv = {
        ENVIRONMENT: 'production',
        AUTH_MODE: 'session',
        IDENTITY: {
          getAccountByEmail: vi.fn(async () => inactiveGuestAccount),
          getAccountBySession: vi.fn(async () => inactiveGuestAccount),
        },
        ALLOW_MEMORY_QUOTA_FALLBACK: 'true',
      };
      const inactivePostRes = await app.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://nav.sensor-cloud.org',
            cookie: '__Secure-better-auth.session_token=sess_inactive_guest_001',
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        inactiveEnv,
      );
      expect(inactivePostRes.status).toBe(403);
      const inactiveErr = (await inactivePostRes.json()) as { ok: boolean; error: { code: string; message: string } };
      expect(inactiveErr.error.code).toBe('account_disabled');
      expect(inactiveErr.error.message).toBe('当前 ITEINav 账号已停用或未激活，无法访问。');
    });

    it('returns default auth.loginUrl, auth.logoutUrl, auth.identityBound, auth.authMode on GET /api/annual/health and supports custom URLs', async () => {
      const defaultRes = await app.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/health'),
        {},
      );
      expect(defaultRes.status).toBe(200);
      const defaultJson = (await defaultRes.json()) as {
        auth: {
          loginUrl: string;
          logoutUrl: string;
          identityBound: boolean;
          authMode: string | null;
        };
      };
      expect(defaultJson.auth.loginUrl).toBe('/sign-in');
      expect(defaultJson.auth.logoutUrl).toBe('/logout');
      expect(defaultJson.auth.identityBound).toBe(false);
      expect(defaultJson.auth.authMode).toBeNull();

      const customRes = await app.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/health'),
        {
          ITEINAV_LOGIN_URL: 'https://nav.sensor-cloud.org/sign-in',
          ITEINAV_LOGOUT_URL: 'https://nav.sensor-cloud.org/logout',
          AUTH_MODE: 'session',
          IDENTITY: { getAccountByEmail: async () => null },
        },
      );
      expect(customRes.status).toBe(200);
      const customJson = (await customRes.json()) as {
        auth: {
          loginUrl: string;
          logoutUrl: string;
          identityBound: boolean;
          authMode: string | null;
        };
      };
      expect(customJson.auth.loginUrl).toBe('https://nav.sensor-cloud.org/sign-in');
      expect(customJson.auth.logoutUrl).toBe('https://nav.sensor-cloud.org/logout');
      expect(customJson.auth.identityBound).toBe(true);
      expect(customJson.auth.authMode).toBe('session');
    });

    it('supports OWASP POST /api/annual/logout with Clear-Site-Data and no-store on same-origin, rejecting untrusted Origin with 403', async () => {
      const okRes = await app.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/logout', {
          method: 'POST',
          headers: { origin: 'https://nav.sensor-cloud.org' },
        }),
        {},
      );
      expect(okRes.status).toBe(200);
      const clearSiteData = okRes.headers.get('clear-site-data');
      expect(clearSiteData).toBe('"cache", "storage"');
      expect(clearSiteData).not.toContain('cookies');
      expect(okRes.headers.get('cache-control')).toBe('no-store');
      expect(okRes.headers.get('x-content-type-options')).toBe('nosniff');
      expect(await okRes.json()).toEqual({
        ok: true,
        logoutUrl: '/logout',
      });

      // Custom logoutUrl override
      const customLogoutRes = await app.fetch(
        new Request('https://annual.sensor-cloud.org/api/annual/logout', {
          method: 'POST',
          headers: { origin: 'https://annual.sensor-cloud.org' },
        }),
        { ITEINAV_LOGOUT_URL: 'https://nav.sensor-cloud.org/logout' },
      );
      expect(customLogoutRes.status).toBe(200);
      expect(await customLogoutRes.json()).toEqual({
        ok: true,
        logoutUrl: 'https://nav.sensor-cloud.org/logout',
      });

      // Cross-origin untrusted request -> 403 and NO Clear-Site-Data header
      const badOriginRes = await app.fetch(
        new Request('https://nav.sensor-cloud.org/api/annual/logout', {
          method: 'POST',
          headers: { origin: 'https://evil.attacker.example' },
        }),
        {},
      );
      expect(badOriginRes.status).toBe(403);
      expect(badOriginRes.headers.get('clear-site-data')).toBeNull();
    });

    it('handles zero-Hono ITEINav host subpath requests via handleIteiAnnualSubpath for /api/annual/* and /annual/* assets', async () => {
      const teamAccount: TeamAccount = {
        id: 'team-007',
        username: 'liwei',
        email: 'liwei@itei.cn',
        role: 'user',
        active: true,
        name: '李伟',
      };
      const assetsFetch = vi.fn(async (req: Request) => {
        return new Response(`<html>Annual SPA: ${new URL(req.url).pathname}</html>`, {
          status: 200,
          headers: { 'content-type': 'text/html; charset=utf-8' },
        });
      });
      const env: AnnualWorkerEnv = {
        ENVIRONMENT: 'production',
        ALLOW_MEMORY_QUOTA_FALLBACK: 'true',
        ASSETS: { fetch: assetsFetch },
      };

      // 1. /api/annual/health with pre-authenticated TeamAccount
      const healthRes = await handleIteiAnnualSubpath(
        new Request('https://nav.sensor-cloud.org/api/annual/health'),
        env,
        teamAccount,
        { now: () => FIXED_NOW_MS },
      );
      expect(healthRes).not.toBeNull();
      expect(healthRes!.status).toBe(200);
      expect(healthRes!.headers.get('cache-control')).toBe('no-store');
      expect(healthRes!.headers.get('x-content-type-options')).toBe('nosniff');
      expect(healthRes!.headers.get('x-frame-options')).toBe('DENY');
      expect(healthRes!.headers.get('content-security-policy')).toBe(STRICT_CSP_HEADER);
      const healthJson = (await healthRes!.json()) as {
        ok: boolean;
        auth: { loginUrl: string; logoutUrl: string };
        viewer: {
          authenticated: boolean;
          subject?: string;
          email?: string;
          username?: string;
          name?: string;
          role?: string;
          method?: string;
        };
      };
      expect(healthJson.ok).toBe(true);
      expect(healthJson.auth.loginUrl).toBe('/sign-in');
      expect(healthJson.auth.logoutUrl).toBe('/logout');
      expect(healthJson.viewer).toEqual({
        authenticated: true,
        subject: 'liwei@itei.cn',
        email: 'liwei@itei.cn',
        username: 'liwei',
        name: '李伟',
        role: 'user',
        method: 'iteinav-session',
      });

      // 2. POST /api/annual/logout via handleIteiAnnualSubpath
      const logoutRes = await handleIteiAnnualSubpath(
        new Request('https://nav.sensor-cloud.org/api/annual/logout', {
          method: 'POST',
          headers: { origin: 'https://nav.sensor-cloud.org' },
        }),
        env,
        teamAccount,
      );
      expect(logoutRes).not.toBeNull();
      expect(logoutRes!.status).toBe(200);
      const subpathClearSiteData = logoutRes!.headers.get('clear-site-data');
      expect(subpathClearSiteData).toBe('"cache", "storage"');
      expect(subpathClearSiteData).not.toContain('cookies');
      expect(logoutRes!.headers.get('cache-control')).toBe('no-store');
      expect(await logoutRes!.json()).toEqual({ ok: true, logoutUrl: '/logout' });

      // 3. Inactive TeamAccount fails closed with 403 on /api/annual/disambiguate
      const disabledRes = await handleIteiAnnualSubpath(
        new Request('https://nav.sensor-cloud.org/api/annual/disambiguate', {
          method: 'POST',
          headers: {
            origin: 'https://nav.sensor-cloud.org',
            'content-type': 'application/json',
          },
          body: JSON.stringify(SAMPLE_DISAMBIGUATE_REQ),
        }),
        env,
        { ...teamAccount, active: false },
      );
      expect(disabledRes).not.toBeNull();
      expect(disabledRes!.status).toBe(403);

      // 4. /annual/* static asset request delegates to env.ASSETS with strict security headers
      const assetRes = await handleIteiAnnualSubpath(
        new Request('https://nav.sensor-cloud.org/annual/index.html'),
        env,
        teamAccount,
      );
      expect(assetRes).not.toBeNull();
      expect(assetRes!.status).toBe(200);
      expect(assetsFetch).toHaveBeenCalledTimes(1);
      expect(await assetRes!.text()).toContain('Annual SPA: /annual/index.html');
      expect(assetRes!.headers.get('content-security-policy')).toBe(STRICT_CSP_HEADER);
      expect(assetRes!.headers.get('x-content-type-options')).toBe('nosniff');
      expect(assetRes!.headers.get('x-frame-options')).toBe('DENY');
      expect(assetRes!.headers.get('referrer-policy')).toBe('strict-origin-when-cross-origin');

      // 5. Unrelated ITEINav host paths return null so host router continues
      const unrelatedRes = await handleIteiAnnualSubpath(
        new Request('https://nav.sensor-cloud.org/team/dashboard'),
        env,
        teamAccount,
      );
      expect(unrelatedRes).toBeNull();
    });

    it('redirects unauthenticated GET/HEAD document visits with 302, blocks unauthenticated static assets with 401, serves authenticated SPA with no-store, and avoids redirect loops on 403/503 in standalone AUTH_MODE=session', async () => {
      const loginUrl =
        'https://nav.sensor-cloud.org/sign-in?return_to=https%3A%2F%2Fannual.sensor-cloud.org%2F';
      let mode: 'unauth' | 'active' | 'disabled' | 'forbidden_role' | 'throw' = 'unauth';

      const getAccountBySession = vi.fn(async (_cookie: string) => {
        if (mode === 'active') {
          return {
            id: 'acc-test-01',
            username: 'teststaff',
            email: 'teststaff@itei.cn',
            role: 'user',
            active: true,
            name: '测试员工',
          } satisfies IdentityDirectoryAccount;
        }
        if (mode === 'disabled') {
          return {
            id: 'acc-disabled-01',
            username: 'disabledstaff',
            email: 'disabled@itei.cn',
            role: 'user',
            active: false,
            name: '停用员工',
          } satisfies IdentityDirectoryAccount;
        }
        if (mode === 'forbidden_role') {
          return {
            id: 'acc-guest-01',
            username: 'gueststaff',
            email: 'guest@itei.cn',
            role: 'guest',
            active: true,
            name: '访客员工',
          } satisfies IdentityDirectoryAccount;
        }
        if (mode === 'throw') {
          throw new Error('IdentityDirectory RPC temporarily unavailable');
        }
        return null;
      });

      const assetsFetch = vi.fn(async (req: Request) => {
        const pathname = new URL(req.url).pathname;
        if (pathname.startsWith('/assets/')) {
          return new Response('console.log("app");', {
            status: 200,
            headers: {
              'content-type': 'application/javascript; charset=utf-8',
              'cache-control': 'public, max-age=31536000, immutable',
            },
          });
        }
        return new Response(`<html><body>SPA:${pathname}</body></html>`, {
          status: 200,
          headers: { 'content-type': 'text/html; charset=utf-8' },
        });
      });

      const standalone = createStandaloneWorkerApp({ now: () => FIXED_NOW_MS });
      const baseEnv: AnnualWorkerEnv = {
        ENVIRONMENT: 'production',
        AUTH_MODE: 'session',
        ITEINAV_LOGIN_URL: loginUrl,
        IDENTITY: {
          getAccountByEmail: vi.fn(async () => null),
          getAccountBySession,
        },
        ASSETS: { fetch: assetsFetch },
      };

      // 1. Unauthenticated GET / -> 302 redirect to ITEINAV_LOGIN_URL, no-store, security headers, ASSETS not called
      mode = 'unauth';
      const unauthDocRes = await standalone.fetch(
        new Request('https://annual.sensor-cloud.org/'),
        baseEnv,
      );
      expect(unauthDocRes.status).toBe(302);
      expect(unauthDocRes.headers.get('location')).toBe(loginUrl);
      expect(unauthDocRes.headers.get('cache-control')).toBe('no-store');
      expect(unauthDocRes.headers.get('x-content-type-options')).toBe('nosniff');
      expect(unauthDocRes.headers.get('x-frame-options')).toBe('DENY');
      expect(unauthDocRes.headers.get('content-security-policy')).toBe(STRICT_CSP_HEADER);
      expect(await unauthDocRes.text()).toBe('');
      expect(assetsFetch).not.toHaveBeenCalled();

      // Unauthenticated HEAD / and SPA subpath also redirect 302
      const unauthHeadRes = await standalone.fetch(
        new Request('https://annual.sensor-cloud.org/workspace/2026', { method: 'HEAD' }),
        baseEnv,
      );
      expect(unauthHeadRes.status).toBe(302);
      expect(unauthHeadRes.headers.get('location')).toBe(loginUrl);
      expect(assetsFetch).not.toHaveBeenCalled();

      // 2. Unauthenticated static asset (/assets/app.js) and non-GET/HEAD -> 401 JSON, no-store, ASSETS not called
      const unauthAssetRes = await standalone.fetch(
        new Request('https://annual.sensor-cloud.org/assets/app.js'),
        baseEnv,
      );
      expect(unauthAssetRes.status).toBe(401);
      expect(unauthAssetRes.headers.get('cache-control')).toBe('no-store');
      expect(unauthAssetRes.headers.get('x-content-type-options')).toBe('nosniff');
      expect(unauthAssetRes.headers.get('content-security-policy')).toBe(STRICT_CSP_HEADER);
      const unauthAssetJson = (await unauthAssetRes.json()) as {
        ok: boolean;
        error: { code: string; message: string };
      };
      expect(unauthAssetJson.ok).toBe(false);
      expect(unauthAssetJson.error.code).toBe('unauthorized');
      expect(assetsFetch).not.toHaveBeenCalled();

      const unauthPostRes = await standalone.fetch(
        new Request('https://annual.sensor-cloud.org/', { method: 'POST' }),
        baseEnv,
      );
      expect(unauthPostRes.status).toBe(401);
      expect(unauthPostRes.headers.get('cache-control')).toBe('no-store');
      expect(assetsFetch).not.toHaveBeenCalled();

      // 3. Authenticated GET / -> calls env.ASSETS.fetch, returns 200 with security headers & Cache-Control: no-store
      mode = 'active';
      const authDocRes = await standalone.fetch(
        new Request('https://annual.sensor-cloud.org/', {
          headers: { cookie: '__Secure-better-auth.session_token=sess_active_001' },
        }),
        baseEnv,
      );
      expect(authDocRes.status).toBe(200);
      expect(assetsFetch).toHaveBeenCalledTimes(1);
      expect(authDocRes.headers.get('cache-control')).toBe('no-store');
      expect(authDocRes.headers.get('x-content-type-options')).toBe('nosniff');
      expect(authDocRes.headers.get('x-frame-options')).toBe('DENY');
      expect(authDocRes.headers.get('content-security-policy')).toBe(STRICT_CSP_HEADER);
      expect(await authDocRes.text()).toContain('SPA:/');

      // Authenticated GET /assets/app.js -> serves asset preserving immutable cache-control + security headers
      const authAssetRes = await standalone.fetch(
        new Request('https://annual.sensor-cloud.org/assets/app.js', {
          headers: { cookie: '__Secure-better-auth.session_token=sess_active_001' },
        }),
        baseEnv,
      );
      expect(authAssetRes.status).toBe(200);
      expect(assetsFetch).toHaveBeenCalledTimes(2);
      expect(authAssetRes.headers.get('cache-control')).toBe('public, max-age=31536000, immutable');
      expect(authAssetRes.headers.get('content-security-policy')).toBe(STRICT_CSP_HEADER);

      // 4. Disabled account (403), forbidden_role (403), and transient IDENTITY throw (503) -> NO 302 redirect loop; serve SPA document AND /assets/*
      mode = 'disabled';
      const disabledDocRes = await standalone.fetch(
        new Request('https://annual.sensor-cloud.org/', {
          headers: { cookie: '__Secure-iteinav.session_token=sess_disabled_001' },
        }),
        baseEnv,
      );
      expect(disabledDocRes.status).toBe(200);
      expect(disabledDocRes.headers.get('location')).toBeNull();
      expect(disabledDocRes.headers.get('cache-control')).toBe('no-store');
      expect(assetsFetch).toHaveBeenCalledTimes(3);

      const disabledAssetRes = await standalone.fetch(
        new Request('https://annual.sensor-cloud.org/assets/app.js', {
          headers: { cookie: '__Secure-iteinav.session_token=sess_disabled_001' },
        }),
        baseEnv,
      );
      expect(disabledAssetRes.status).toBe(200);
      expect(assetsFetch).toHaveBeenCalledTimes(4);

      mode = 'forbidden_role';
      const forbiddenDocRes = await standalone.fetch(
        new Request('https://annual.sensor-cloud.org/', {
          headers: { cookie: '__Secure-iteinav.session_token=sess_guest_001' },
        }),
        baseEnv,
      );
      expect(forbiddenDocRes.status).toBe(200);
      expect(forbiddenDocRes.headers.get('location')).toBeNull();
      expect(assetsFetch).toHaveBeenCalledTimes(5);

      const forbiddenAssetRes = await standalone.fetch(
        new Request('https://annual.sensor-cloud.org/assets/app.js', {
          headers: { cookie: '__Secure-iteinav.session_token=sess_guest_001' },
        }),
        baseEnv,
      );
      expect(forbiddenAssetRes.status).toBe(200);
      expect(assetsFetch).toHaveBeenCalledTimes(6);

      mode = 'throw';
      const outageDocRes = await standalone.fetch(
        new Request('https://annual.sensor-cloud.org/', {
          headers: { cookie: '__Secure-iteinav.session_token=sess_outage_001' },
        }),
        baseEnv,
      );
      expect(outageDocRes.status).toBe(200);
      expect(outageDocRes.headers.get('location')).toBeNull();
      expect(outageDocRes.headers.get('cache-control')).toBe('no-store');
      expect(assetsFetch).toHaveBeenCalledTimes(7);

      const outageAssetRes = await standalone.fetch(
        new Request('https://annual.sensor-cloud.org/assets/app.js', {
          headers: { cookie: '__Secure-iteinav.session_token=sess_outage_001' },
        }),
        baseEnv,
      );
      expect(outageAssetRes.status).toBe(200);
      expect(assetsFetch).toHaveBeenCalledTimes(8);
    });
  });
});
