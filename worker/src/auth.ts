/**
 * Zero-Trust Authentication & Origin Verification for ITEIAnnual Worker.
 *
 * Supported authentication pathways (fail-closed):
 * 1. Cloudflare Access JWT (`Cf-Access-Jwt-Assertion`) RS256 / JWKS verification.
 * 2. `ITEINav` Better Auth HMAC-SHA256 signed session cookie (or upstream session endpoint).
 * 3. Local development explicit flag (`DEV_BYPASS_AUTH === 'true'`, disabled when `ENVIRONMENT === 'production'`).
 */

export interface IdentityDirectoryAccount {
  id: string;
  username: string;
  email: string;
  role: string;
  active: boolean;
  name?: string;
}

export interface IdentityDirectoryBinding {
  getAccountByEmail(email: string): Promise<IdentityDirectoryAccount | null>;
  getAccountBySession?(cookie: string): Promise<IdentityDirectoryAccount | null>;
}

export interface AuthEnv {
  CF_ACCESS_TEAM_DOMAIN?: string;
  ACCESS_TEAM_DOMAIN?: string;
  CF_ACCESS_AUD?: string;
  ACCESS_AUD?: string;
  BETTER_AUTH_SECRET?: string;
  ITEINAV_AUTH_VERIFY_URL?: string;
  DEV_BYPASS_AUTH?: string;
  ENVIRONMENT?: string;
  ALLOWED_ORIGINS?: string;
  IDENTITY?: IdentityDirectoryBinding;
  AUTH_MODE?: 'access' | 'session';
  ITEINAV_LOGIN_URL?: string;
  ITEINAV_LOGOUT_URL?: string;
}

export type AuthMethod = 'cf-access-jwt' | 'iteinav-session' | 'dev-bypass';

export type AuthResult =
  | {
      ok: true;
      method: AuthMethod;
      subject: string;
      email?: string;
      username?: string;
      name?: string;
      role?: string;
    }
  | {
      ok: false;
      status: 401 | 403 | 503;
      code: string;
      message: string;
    };

export interface AuthVerifyOptions {
  fetchImpl?: typeof fetch;
  now?: () => number;
  contextUser?: unknown;
  verifyTimeoutMs?: number;
}

const ALLOWED_ACCOUNT_ROLES = new Set(['admin', 'user']);

export interface ValidatedContextUser {
  subject: string;
  email?: string;
  username?: string;
  name?: string;
  role?: string;
}

export type ContextUserAccessResult =
  | ({ ok: true } & ValidatedContextUser)
  | {
      ok: false;
      status: 403;
      code: 'account_disabled' | 'forbidden_role';
      message: string;
    };

export function validateContextUserAccess(raw: unknown): ContextUserAccessResult | null {
  if (raw === null || typeof raw !== 'object' || Array.isArray(raw)) {
    return null;
  }
  const rec = raw as Record<string, unknown>;
  if (rec.active === false || rec.active === 0 || rec.banned === true || rec.banned === 1) {
    return {
      ok: false,
      status: 403,
      code: 'account_disabled',
      message: '当前 ITEINav 账号已停用或未激活，无法访问。',
    };
  }

  const rawRole = typeof rec.role === 'string' ? rec.role.trim() : '';
  if (rawRole !== '' && !ALLOWED_ACCOUNT_ROLES.has(rawRole)) {
    return {
      ok: false,
      status: 403,
      code: 'forbidden_role',
      message: '当前账号无访问年度工作总结应用的权限。',
    };
  }

  const id = typeof rec.id === 'string' && rec.id.trim().length > 0 ? rec.id.trim() : undefined;
  const email =
    typeof rec.email === 'string' && rec.email.trim().length > 0 ? rec.email.trim() : undefined;
  const username =
    typeof rec.username === 'string' && rec.username.trim().length > 0
      ? rec.username.trim()
      : undefined;
  const name =
    typeof rec.name === 'string' && rec.name.trim().length > 0 ? rec.name.trim() : undefined;
  const role = rawRole !== '' ? rawRole : undefined;

  if (!email && !id && !username) {
    return null;
  }

  return {
    ok: true,
    subject: email ?? id ?? username!,
    ...(email ? { email } : {}),
    ...(username ? { username } : {}),
    ...(name ? { name } : {}),
    ...(role ? { role } : {}),
  };
}

export function extractContextUser(raw: unknown): ValidatedContextUser | null {
  const validated = validateContextUserAccess(raw);
  if (!validated || !validated.ok) {
    return null;
  }
  return {
    subject: validated.subject,
    ...(validated.email ? { email: validated.email } : {}),
    ...(validated.username ? { username: validated.username } : {}),
    ...(validated.name ? { name: validated.name } : {}),
    ...(validated.role ? { role: validated.role } : {}),
  };
}

export function isDevBypassAllowed(
  request: Request,
  env: Pick<AuthEnv, 'DEV_BYPASS_AUTH' | 'ENVIRONMENT'>,
): boolean {
  if (env.DEV_BYPASS_AUTH !== 'true') {
    return false;
  }
  if (env.ENVIRONMENT === 'production') {
    return false;
  }
  if (env.ENVIRONMENT === 'development') {
    return true;
  }
  try {
    const hostname = new URL(request.url).hostname.toLowerCase();
    return hostname === 'localhost' || hostname === '127.0.0.1';
  } catch {
    return false;
  }
}

interface JwkRecord {
  kid?: string;
  kty?: string;
  n?: string;
  e?: string;
  alg?: string;
}

interface CachedTeamKeys {
  fetchedAt: number;
  keys: Map<string, CryptoKey>;
}

const JWKS_CACHE_TTL_MS = 10 * 60 * 1000;
const JWT_CLOCK_SKEW_SEC = 60;

const BETTER_AUTH_COOKIE_NAMES = [
  '__Secure-iteinav.session_token',
  'iteinav.session_token',
  '__Secure-better-auth.session_token',
  'better-auth.session_token',
] as const;

const TRUSTED_ITEI_ORIGINS = new Set([
  'https://annual.sensor-cloud.org',
  'https://nav.sensor-cloud.org',
]);

const LOCAL_DEV_ORIGINS = new Set([
  'http://localhost:3000',
  'http://localhost:5173',
  'http://localhost:8787',
  'http://127.0.0.1:3000',
  'http://127.0.0.1:5173',
  'http://127.0.0.1:8787',
]);

const jwksCache = new Map<string, CachedTeamKeys>();

async function getSubtleCrypto(): Promise<SubtleCrypto> {
  if (typeof globalThis.crypto !== 'undefined' && globalThis.crypto?.subtle) {
    return globalThis.crypto.subtle;
  }
  const nodeCrypto = await import('node:crypto');
  return nodeCrypto.webcrypto.subtle as unknown as SubtleCrypto;
}

export function clearJwksCache(): void {
  jwksCache.clear();
}

export function normalizeTeamDomain(value: string): string {
  const trimmed = value.trim().replace(/\/+$/, '');
  return /^https?:\/\//i.test(trimmed) ? trimmed : `https://${trimmed}`;
}

function base64OrUrlToBytes(input: string): Uint8Array<ArrayBuffer> | null {
  try {
    const normalized = input.replace(/-/g, '+').replace(/_/g, '/');
    const padded = normalized.padEnd(Math.ceil(normalized.length / 4) * 4, '=');
    const binary = atob(padded);
    const bytes = new Uint8Array(new ArrayBuffer(binary.length));
    for (let i = 0; i < binary.length; i += 1) {
      bytes[i] = binary.charCodeAt(i);
    }
    return bytes;
  } catch {
    return null;
  }
}

function bytesToBase64(bytes: Uint8Array): string {
  let binary = '';
  for (let i = 0; i < bytes.length; i += 1) {
    binary += String.fromCharCode(bytes[i]);
  }
  return btoa(binary);
}

function decodeJwtJsonSegment(segment: string): Record<string, unknown> | null {
  const bytes = base64OrUrlToBytes(segment);
  if (!bytes) {
    return null;
  }
  try {
    const parsed: unknown = JSON.parse(new TextDecoder().decode(bytes));
    return parsed !== null && typeof parsed === 'object' && !Array.isArray(parsed)
      ? (parsed as Record<string, unknown>)
      : null;
  } catch {
    return null;
  }
}

async function resolveSigningKey(
  teamDomain: string,
  kid: string,
  fetchImpl: typeof fetch,
  nowMs: number,
): Promise<CryptoKey | undefined> {
  const cached = jwksCache.get(teamDomain);
  if (cached && nowMs - cached.fetchedAt <= JWKS_CACHE_TTL_MS && cached.keys.has(kid)) {
    return cached.keys.get(kid);
  }

  const response = await fetchImpl(`${teamDomain}/cdn-cgi/access/certs`);
  if (!response.ok) {
    throw new Error(`jwks_unavailable:${response.status}`);
  }

  const subtle = await getSubtleCrypto();
  const body = (await response.json()) as { keys?: JwkRecord[] };
  const nextKeys = new Map<string, CryptoKey>();
  for (const jwk of body.keys ?? []) {
    if (!jwk.kid || jwk.kty !== 'RSA' || !jwk.n || !jwk.e) {
      continue;
    }
    const cryptoKey = await subtle.importKey(
      'jwk',
      { kty: 'RSA', n: jwk.n, e: jwk.e, alg: 'RS256', ext: true },
      { name: 'RSASSA-PKCS1-v1_5', hash: 'SHA-256' },
      false,
      ['verify'],
    );
    nextKeys.set(jwk.kid, cryptoKey);
  }

  jwksCache.set(teamDomain, {
    fetchedAt: nowMs,
    keys: nextKeys,
  });

  return nextKeys.get(kid);
}

async function verifyCloudflareAccessToken(
  token: string,
  rawTeamDomain: string,
  rawAudience: string,
  options: AuthVerifyOptions,
): Promise<AuthResult> {
  const teamDomain = normalizeTeamDomain(rawTeamDomain);
  const audience = rawAudience.trim();
  const fetchImpl = options.fetchImpl ?? ((input, init) => globalThis.fetch(input, init));
  const nowMs = options.now ? options.now() : Date.now();

  const parts = token.split('.');
  if (parts.length !== 3) {
    return {
      ok: false,
      status: 401,
      code: 'invalid_access_token',
      message: 'Cloudflare Access 令牌格式非法。',
    };
  }

  const header = decodeJwtJsonSegment(parts[0]);
  const payload = decodeJwtJsonSegment(parts[1]);
  const signatureBytes = base64OrUrlToBytes(parts[2]);

  if (
    !header ||
    !payload ||
    !signatureBytes ||
    signatureBytes.byteLength === 0 ||
    header.alg !== 'RS256' ||
    typeof header.kid !== 'string' ||
    header.kid.trim().length === 0
  ) {
    return {
      ok: false,
      status: 401,
      code: 'invalid_access_token',
      message: 'Cloudflare Access 令牌算法或签名头非法。',
    };
  }

  let verifyKey: CryptoKey | undefined;
  try {
    verifyKey = await resolveSigningKey(teamDomain, header.kid, fetchImpl, nowMs);
  } catch {
    return {
      ok: false,
      status: 503,
      code: 'access_unavailable',
      message: '无法加载 Cloudflare Access 公钥证书，请稍后重试。',
    };
  }

  if (!verifyKey) {
    return {
      ok: false,
      status: 401,
      code: 'unknown_access_key',
      message: 'Cloudflare Access 令牌由未知密钥签发。',
    };
  }

  const subtle = await getSubtleCrypto();
  const signingData = new TextEncoder().encode(`${parts[0]}.${parts[1]}`);
  const signatureValid = await subtle.verify(
    'RSASSA-PKCS1-v1_5',
    verifyKey,
    signatureBytes,
    signingData,
  );
  if (!signatureValid) {
    return {
      ok: false,
      status: 401,
      code: 'invalid_access_signature',
      message: 'Cloudflare Access 令牌签名校验失败。',
    };
  }

  const audiences = Array.isArray(payload.aud) ? payload.aud : [payload.aud];
  if (!audiences.includes(audience)) {
    return {
      ok: false,
      status: 401,
      code: 'invalid_access_audience',
      message: 'Cloudflare Access 令牌受众（AUD）不匹配。',
    };
  }

  if (typeof payload.iss !== 'string' || normalizeTeamDomain(payload.iss) !== teamDomain) {
    return {
      ok: false,
      status: 401,
      code: 'invalid_access_issuer',
      message: 'Cloudflare Access 令牌签发方（ISS）不匹配。',
    };
  }

  const nowSec = nowMs / 1000;
  if (typeof payload.exp !== 'number' || payload.exp + JWT_CLOCK_SKEW_SEC < nowSec) {
    return {
      ok: false,
      status: 401,
      code: 'expired_access_token',
      message: 'Cloudflare Access 令牌已过期。',
    };
  }

  if (typeof payload.nbf === 'number' && payload.nbf - JWT_CLOCK_SKEW_SEC > nowSec) {
    return {
      ok: false,
      status: 401,
      code: 'premature_access_token',
      message: 'Cloudflare Access 令牌尚未生效。',
    };
  }

  const email = typeof payload.email === 'string' && payload.email.trim() ? payload.email.trim() : undefined;
  const sub = typeof payload.sub === 'string' && payload.sub.trim() ? payload.sub.trim() : undefined;

  return {
    ok: true,
    method: 'cf-access-jwt',
    subject: email ?? sub ?? 'cf-access-authenticated',
    email,
  };
}

function parseCookies(cookieHeader: string | null): Map<string, string> {
  const map = new Map<string, string>();
  if (!cookieHeader) {
    return map;
  }
  for (const rawPair of cookieHeader.split(';')) {
    const eqIndex = rawPair.indexOf('=');
    if (eqIndex <= 0) {
      continue;
    }
    const key = rawPair.slice(0, eqIndex).trim();
    const rawVal = rawPair.slice(eqIndex + 1).trim();
    if (!key) {
      continue;
    }
    try {
      map.set(key, decodeURIComponent(rawVal));
    } catch {
      map.set(key, rawVal);
    }
  }
  return map;
}

/**
 * Signs a session token value using Better Auth's HMAC-SHA256 `<token>.<base64Sig>` convention.
 */
export async function signBetterAuthCookieValue(token: string, secret: string): Promise<string> {
  const subtle = await getSubtleCrypto();
  const hmacKey = await subtle.importKey(
    'raw',
    new TextEncoder().encode(secret),
    { name: 'HMAC', hash: 'SHA-256' },
    false,
    ['sign'],
  );
  const sigBuffer = await subtle.sign('HMAC', hmacKey, new TextEncoder().encode(token));
  return `${token}.${bytesToBase64(new Uint8Array(sigBuffer))}`;
}

/**
 * Verifies an ITEINav Better Auth HMAC-SHA256 signed session cookie in constant time via Web Crypto.
 */
export async function verifyBetterAuthCookie(
  cookieHeader: string | null,
  secret: string,
): Promise<{ ok: true; tokenId: string } | { ok: false }> {
  const cookies = parseCookies(cookieHeader);
  let signedCookie: string | undefined;
  for (const cookieName of BETTER_AUTH_COOKIE_NAMES) {
    const candidate = cookies.get(cookieName);
    if (candidate) {
      signedCookie = candidate;
      break;
    }
  }

  if (!signedCookie) {
    return { ok: false };
  }

  const lastDot = signedCookie.lastIndexOf('.');
  if (lastDot <= 0 || lastDot === signedCookie.length - 1) {
    return { ok: false };
  }

  const tokenValue = signedCookie.slice(0, lastDot);
  const signatureSegment = signedCookie.slice(lastDot + 1);
  if (tokenValue.length < 8) {
    return { ok: false };
  }

  const signatureBytes = base64OrUrlToBytes(signatureSegment);
  if (!signatureBytes || signatureBytes.byteLength !== 32) {
    return { ok: false };
  }

  const subtle = await getSubtleCrypto();
  const hmacKey = await subtle.importKey(
    'raw',
    new TextEncoder().encode(secret),
    { name: 'HMAC', hash: 'SHA-256' },
    false,
    ['verify'],
  );

  const valid = await subtle.verify(
    'HMAC',
    hmacKey,
    signatureBytes,
    new TextEncoder().encode(tokenValue),
  );

  if (!valid) {
    return { ok: false };
  }

  return { ok: true, tokenId: tokenValue.slice(0, 24) };
}

const DEFAULT_AUTH_VERIFY_TIMEOUT_MS = 5_000;

async function verifyBetterAuthViaEndpoint(
  cookieHeader: string | null,
  verifyUrl: string,
  fetchImpl: typeof fetch,
  timeoutMs = DEFAULT_AUTH_VERIFY_TIMEOUT_MS,
): Promise<{ ok: true; subject: string; email?: string; name?: string } | { ok: false }> {
  if (!cookieHeader) {
    return { ok: false };
  }
  const cookies = parseCookies(cookieHeader);
  const hasSessionCookie = BETTER_AUTH_COOKIE_NAMES.some((name) => cookies.has(name));
  if (!hasSessionCookie) {
    return { ok: false };
  }

  const boundedTimeoutMs =
    typeof timeoutMs === 'number' && Number.isFinite(timeoutMs) && timeoutMs > 0
      ? timeoutMs
      : DEFAULT_AUTH_VERIFY_TIMEOUT_MS;
  const controller = new AbortController();
  let timer: ReturnType<typeof setTimeout> | undefined;

  try {
    const fetchTask = (async () => {
      const res = await fetchImpl(verifyUrl, {
        method: 'GET',
        headers: {
          accept: 'application/json',
          cookie: cookieHeader,
        },
        signal: controller.signal,
      });
      if (!res.ok) {
        return { ok: false as const };
      }
      const payload = (await res.json()) as {
        user?: { id?: string; email?: string; name?: string };
        session?: { userId?: string; id?: string };
      } | null;
      const userId =
        typeof payload?.user?.id === 'string' && payload.user.id.trim()
          ? payload.user.id.trim()
          : typeof payload?.session?.userId === 'string' && payload.session.userId.trim()
            ? payload.session.userId.trim()
            : undefined;
      const email =
        typeof payload?.user?.email === 'string' && payload.user.email.trim()
          ? payload.user.email.trim()
          : undefined;
      const name =
        typeof payload?.user?.name === 'string' && payload.user.name.trim()
          ? payload.user.name.trim()
          : undefined;
      if (!userId && !email) {
        return { ok: false as const };
      }
      return {
        ok: true as const,
        subject: email ?? userId ?? 'iteinav-user',
        ...(email ? { email } : {}),
        ...(name ? { name } : {}),
      };
    })();
    fetchTask.catch(() => undefined);

    const timeoutTask = new Promise<{ ok: false }>((resolve) => {
      timer = setTimeout(() => {
        controller.abort();
        resolve({ ok: false });
      }, boundedTimeoutMs);
    });

    return await Promise.race([fetchTask, timeoutTask]);
  } catch {
    return { ok: false };
  } finally {
    if (timer !== undefined) {
      clearTimeout(timer);
    }
  }
}

function isAccountDisabledOrBanned(account: IdentityDirectoryAccount): boolean {
  const rec = account as unknown as Record<string, unknown>;
  return !account.active || rec.banned === true || rec.banned === 1;
}

function buildIdentityAuthSuccess(
  account: IdentityDirectoryAccount,
  method: AuthMethod,
  fallbackEmail?: string,
): AuthResult {
  if (isAccountDisabledOrBanned(account)) {
    return {
      ok: false,
      status: 403,
      code: 'account_disabled',
      message: '当前 ITEINav 账号已停用或未激活，无法访问。',
    };
  }
  const normalizedRole = typeof account.role === 'string' ? account.role.trim() : '';
  if (!ALLOWED_ACCOUNT_ROLES.has(normalizedRole)) {
    return {
      ok: false,
      status: 403,
      code: 'forbidden_role',
      message: '当前账号无访问年度工作总结应用的权限。',
    };
  }
  const email = account.email?.trim() || fallbackEmail;
  const id = account.id?.trim();
  const username = account.username?.trim();
  const name = account.name?.trim();
  return {
    ok: true,
    method,
    subject: email || id || username || 'iteinav-user',
    ...(email ? { email } : {}),
    ...(username ? { username } : {}),
    ...(name ? { name } : {}),
    role: normalizedRole,
  };
}

export async function verifyZeroTrustRequest(
  request: Request,
  env: AuthEnv,
  options: AuthVerifyOptions = {},
): Promise<AuthResult> {
  // 0. Upstream ITEINav pre-authenticated context user (c.get('user') / TeamAccount)
  const contextAccess = validateContextUserAccess(options.contextUser);
  if (contextAccess) {
    if (!contextAccess.ok) {
      return contextAccess;
    }
    return {
      ok: true,
      method: 'iteinav-session',
      subject: contextAccess.subject,
      ...(contextAccess.email ? { email: contextAccess.email } : {}),
      ...(contextAccess.username ? { username: contextAccess.username } : {}),
      ...(contextAccess.name ? { name: contextAccess.name } : {}),
      ...(contextAccess.role ? { role: contextAccess.role } : {}),
    };
  }

  // 1. Local dev explicit bypass (disabled in production; non-localhost requires ENVIRONMENT === 'development')
  if (isDevBypassAllowed(request, env)) {
    return {
      ok: true,
      method: 'dev-bypass',
      subject: 'dev-local-user',
    };
  }

  // 2. Cloudflare Access JWT (Cf-Access-Jwt-Assertion) + optional IdentityDirectory status gate
  const cfJwt = request.headers.get('cf-access-jwt-assertion')?.trim();
  const teamDomain = (env.CF_ACCESS_TEAM_DOMAIN ?? env.ACCESS_TEAM_DOMAIN ?? '').trim();
  const audience = (env.CF_ACCESS_AUD ?? env.ACCESS_AUD ?? '').trim();

  if (cfJwt && teamDomain && audience) {
    const cfResult = await verifyCloudflareAccessToken(cfJwt, teamDomain, audience, options);
    if (cfResult.ok) {
      if (env.IDENTITY && typeof env.IDENTITY.getAccountByEmail === 'function') {
        if (!cfResult.email) {
          return {
            ok: false,
            status: 403,
            code: 'account_disabled',
            message: 'Cloudflare Access 凭证缺少邮箱声明，无法完成 ITEINav 账号校验。',
          };
        }
        let account: IdentityDirectoryAccount | null;
        try {
          account = await env.IDENTITY.getAccountByEmail(cfResult.email);
        } catch {
          return {
            ok: false,
            status: 503,
            code: 'identity_unavailable',
            message: '无法连接 ITEINav 身份目录服务，请稍后重试。',
          };
        }
        if (!account) {
          return {
            ok: false,
            status: 403,
            code: 'account_disabled',
            message: '当前 ITEINav 账号不存在或已停用，无法访问。',
          };
        }
        return buildIdentityAuthSuccess(account, 'cf-access-jwt', cfResult.email);
      }
      return cfResult;
    }
    if (cfResult.status === 503) {
      return cfResult;
    }
    if (!request.headers.get('cookie')) {
      return cfResult;
    }
  }

  // 3. ITEINav IdentityDirectory RPC (`getAccountBySession`) & Better Auth cookie fallback
  const cookieHeader = request.headers.get('cookie');
  const sessionModeEnabled = env.AUTH_MODE === 'session' || !env.AUTH_MODE;

  if (cookieHeader && sessionModeEnabled) {
    if (env.IDENTITY && typeof env.IDENTITY.getAccountBySession === 'function') {
      let account: IdentityDirectoryAccount | null;
      try {
        account = await env.IDENTITY.getAccountBySession(cookieHeader);
      } catch {
        return {
          ok: false,
          status: 503,
          code: 'identity_unavailable',
          message: '无法连接 ITEINav 身份目录服务，请稍后重试。',
        };
      }
      if (account) {
        return buildIdentityAuthSuccess(account, 'iteinav-session');
      }
    } else {
      const betterAuthSecret = env.BETTER_AUTH_SECRET?.trim();
      const verifyUrl = env.ITEINAV_AUTH_VERIFY_URL?.trim();

      let cookieCheck: { ok: true; tokenId: string } | { ok: false } | null = null;
      if (betterAuthSecret) {
        cookieCheck = await verifyBetterAuthCookie(cookieHeader, betterAuthSecret);
      }

      // Fail cookie auth immediately when BETTER_AUTH_SECRET is configured and HMAC fails
      const hmacPassedOrUnconfigured = !betterAuthSecret || Boolean(cookieCheck?.ok);

      if (hmacPassedOrUnconfigured) {
        if (verifyUrl) {
          const fetchImpl = options.fetchImpl ?? ((input, init) => globalThis.fetch(input, init));
          const remoteCheck = await verifyBetterAuthViaEndpoint(
            cookieHeader,
            verifyUrl,
            fetchImpl,
            options.verifyTimeoutMs,
          );
          if (remoteCheck.ok) {
            return {
              ok: true,
              method: 'iteinav-session',
              subject: remoteCheck.subject,
              ...(remoteCheck.email ? { email: remoteCheck.email } : {}),
              ...(remoteCheck.name ? { name: remoteCheck.name } : {}),
            };
          }
        } else if (env.ENVIRONMENT !== 'production' && cookieCheck?.ok) {
          // Bare offline HMAC verification without live verifyUrl is permitted ONLY outside production
          return {
            ok: true,
            method: 'iteinav-session',
            subject: `iteinav:${cookieCheck.tokenId}`,
          };
        }
      }
    }
  }

  return {
    ok: false,
    status: 401,
    code: 'unauthorized',
    message: '未通过零信任身份认证（需携带合法的 Cloudflare Access 凭证或 ITEINav 会话 Cookie）。',
  };
}

/**
 * Validates `Origin` / `Sec-Fetch-Site` / `Referer` against allowed ITEI origins for mutating requests.
 */
export function verifyRequestOrigin(
  request: Request,
  env: Pick<AuthEnv, 'ALLOWED_ORIGINS' | 'DEV_BYPASS_AUTH' | 'ENVIRONMENT'>,
): { ok: true; matchedOrigin?: string } | { ok: false; message: string } {
  const reqUrl = new URL(request.url);
  const allowed = new Set<string>(TRUSTED_ITEI_ORIGINS);
  allowed.add(reqUrl.origin);

  const isLocalHostTarget =
    reqUrl.hostname === 'localhost' || reqUrl.hostname === '127.0.0.1';
  if (isLocalHostTarget || isDevBypassAllowed(request, env)) {
    for (const devOrigin of LOCAL_DEV_ORIGINS) {
      allowed.add(devOrigin);
    }
  }

  if (env.ALLOWED_ORIGINS) {
    for (const item of env.ALLOWED_ORIGINS.split(',')) {
      const trimmed = item.trim().replace(/\/+$/, '');
      if (trimmed) {
        allowed.add(trimmed);
      }
    }
  }

  const originHeader = request.headers.get('origin');
  if (originHeader !== null) {
    const normalizedOrigin = originHeader.trim().replace(/\/+$/, '');
    if (!normalizedOrigin || normalizedOrigin === 'null' || !allowed.has(normalizedOrigin)) {
      return {
        ok: false,
        message: '拒绝非法跨域请求（Origin 不在仪综所受信任域名白名单内）。',
      };
    }
    return { ok: true, matchedOrigin: normalizedOrigin };
  }

  const secFetchSite = request.headers.get('sec-fetch-site')?.trim().toLowerCase();
  if (secFetchSite === 'cross-site') {
    return {
      ok: false,
      message: '拒绝跨站请求（Sec-Fetch-Site: cross-site）。',
    };
  }

  const refererHeader = request.headers.get('referer');
  if (refererHeader) {
    try {
      const refererOrigin = new URL(refererHeader).origin;
      if (!allowed.has(refererOrigin)) {
        return {
          ok: false,
          message: '拒绝非法来源请求（Referer 不在受信任域名白名单内）。',
        };
      }
    } catch {
      return {
        ok: false,
        message: '请求 Referer 格式非法。',
      };
    }
  }

  return { ok: true };
}
