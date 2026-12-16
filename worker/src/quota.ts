/**
 * QuotaGuard Circuit Breaker & SQLite Durable Object (`QuotaGuardDO`).
 *
 * Protects Gemini API billing & local 4xRTX 4090 Qwen compute from runaway usage
 * by enforcing a strict daily request cap per UTC/Beijing day window.
 */

export interface QuotaCheckResult {
  allowed: boolean;
  day: string;
  limit: number;
  used: number;
  remaining: number;
  retryAfterSeconds: number;
  scope?: string;
}

export interface QuotaScopeSpec {
  scopeKey: string;
  limit: number;
}

export class QuotaConfigurationError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'QuotaConfigurationError';
  }
}

export interface DurableObjectSqlCursor {
  toArray(): Array<Record<string, unknown>>;
}

export interface DurableObjectStorageLike {
  sql?: {
    exec(query: string, ...bindings: unknown[]): DurableObjectSqlCursor;
  };
  get?<T = unknown>(key: string): Promise<T | undefined>;
  put?(key: string, value: unknown): Promise<void>;
}

export interface DurableObjectStateLike {
  storage: DurableObjectStorageLike;
}

export interface DurableObjectStubLike {
  fetch(input: RequestInfo | URL, init?: RequestInit): Promise<Response>;
}

export interface DurableObjectNamespaceLike {
  idFromName(name: string): unknown;
  get(id: unknown): DurableObjectStubLike;
}

export interface QuotaEnv {
  QUOTA_GUARD?: DurableObjectNamespaceLike;
  ANNUAL_DAILY_QUOTA?: string;
  ANNUAL_USER_DAILY_QUOTA?: string;
  QUOTA_DAILY_LIMIT?: string;
  DAILY_QUOTA_LIMIT?: string;
  ENVIRONMENT?: string;
  ALLOW_MEMORY_QUOTA_FALLBACK?: string;
}

const DEFAULT_DAILY_QUOTA = 200;

/**
 * Computes Beijing Time (UTC+8) calendar date key (`YYYY-MM-DD`) and seconds until midnight reset.
 */
export function getBeijingDayWindow(nowMs = Date.now()): {
  dayKey: string;
  retryAfterSeconds: number;
} {
  const utc8Ms = nowMs + 8 * 3600 * 1000;
  const d = new Date(utc8Ms);
  const year = d.getUTCFullYear();
  const month = String(d.getUTCMonth() + 1).padStart(2, '0');
  const day = String(d.getUTCDate()).padStart(2, '0');
  const dayKey = `${year}-${month}-${day}`;

  const elapsedSecInDay =
    d.getUTCHours() * 3600 + d.getUTCMinutes() * 60 + d.getUTCSeconds();
  const retryAfterSeconds = Math.max(60, 86400 - elapsedSecInDay);

  return { dayKey, retryAfterSeconds };
}

export function resolveDailyQuotaLimit(env: QuotaEnv): number {
  const raw =
    env.ANNUAL_DAILY_QUOTA ?? env.QUOTA_DAILY_LIMIT ?? env.DAILY_QUOTA_LIMIT;
  if (!raw) {
    return DEFAULT_DAILY_QUOTA;
  }
  const parsed = Number.parseInt(String(raw).trim(), 10);
  if (!Number.isFinite(parsed) || parsed < 0) {
    return DEFAULT_DAILY_QUOTA;
  }
  return parsed;
}

export function resolveUserDailyQuotaLimit(
  env: QuotaEnv,
  fallbackGlobalLimit = resolveDailyQuotaLimit(env),
): number {
  const raw = env.ANNUAL_USER_DAILY_QUOTA;
  if (!raw || !String(raw).trim()) {
    return fallbackGlobalLimit;
  }
  const parsed = Number.parseInt(String(raw).trim(), 10);
  if (!Number.isFinite(parsed) || parsed < 0) {
    return fallbackGlobalLimit;
  }
  return parsed;
}

function normalizeQuotaScopes(
  rawScopes: QuotaScopeSpec[] | undefined,
  fallbackScopeKey: string,
  fallbackLimit: number,
): QuotaScopeSpec[] {
  const source =
    Array.isArray(rawScopes) && rawScopes.length > 0
      ? rawScopes
      : [{ scopeKey: fallbackScopeKey, limit: fallbackLimit }];
  const deduped = new Map<string, number>();
  for (const item of source) {
    const key = typeof item.scopeKey === 'string' && item.scopeKey.trim() ? item.scopeKey.trim() : 'global';
    const lim =
      typeof item.limit === 'number' && Number.isFinite(item.limit) && item.limit >= 0
        ? item.limit
        : DEFAULT_DAILY_QUOTA;
    const prev = deduped.get(key);
    deduped.set(key, prev === undefined ? lim : Math.min(prev, lim));
  }
  return Array.from(deduped.entries()).map(([scopeKey, limit]) => ({ scopeKey, limit }));
}

/**
 * Cloudflare Durable Object backed by SQLite (`new_sqlite_classes: ["QuotaGuardDO"]`).
 */
export class QuotaGuardDO {
  private readonly state: DurableObjectStateLike;
  private tableInitialized = false;

  constructor(state: DurableObjectStateLike, _env?: Record<string, unknown>) {
    this.state = state;
  }

  private ensureSqlSchema(): void {
    if (this.tableInitialized || !this.state.storage.sql) {
      return;
    }
    this.state.storage.sql.exec(
      `CREATE TABLE IF NOT EXISTS daily_quota (
        day_key TEXT NOT NULL,
        scope_key TEXT NOT NULL,
        used_count INTEGER NOT NULL DEFAULT 0,
        updated_at INTEGER NOT NULL,
        PRIMARY KEY (day_key, scope_key)
      )`,
    );
    this.tableInitialized = true;
  }

  private async readCurrentCount(dayKey: string, scopeKey: string): Promise<number> {
    if (this.state.storage.sql) {
      this.ensureSqlSchema();
      const rows = this.state.storage.sql
        .exec(
          'SELECT used_count FROM daily_quota WHERE day_key = ? AND scope_key = ?',
          dayKey,
          scopeKey,
        )
        .toArray();
      if (rows.length === 0) {
        return 0;
      }
      const val = Number(rows[0].used_count ?? 0);
      return Number.isFinite(val) ? val : 0;
    }

    if (this.state.storage.get) {
      const val = await this.state.storage.get<number>(`quota:${dayKey}:${scopeKey}`);
      return typeof val === 'number' && Number.isFinite(val) ? val : 0;
    }

    return 0;
  }

  private async writeCount(
    dayKey: string,
    scopeKey: string,
    nextCount: number,
    nowMs: number,
  ): Promise<void> {
    if (this.state.storage.sql) {
      this.ensureSqlSchema();
      if (nextCount === 1) {
        this.state.storage.sql.exec(
          'INSERT INTO daily_quota (day_key, scope_key, used_count, updated_at) VALUES (?, ?, ?, ?) ON CONFLICT(day_key, scope_key) DO UPDATE SET used_count = used_count + 1, updated_at = excluded.updated_at',
          dayKey,
          scopeKey,
          1,
          nowMs,
        );
      } else {
        this.state.storage.sql.exec(
          'UPDATE daily_quota SET used_count = ?, updated_at = ? WHERE day_key = ? AND scope_key = ?',
          nextCount,
          nowMs,
          dayKey,
          scopeKey,
        );
      }
      return;
    }

    if (this.state.storage.put) {
      await this.state.storage.put(`quota:${dayKey}:${scopeKey}`, nextCount);
    }
  }

  async fetch(request: Request): Promise<Response> {
    const url = new URL(request.url);
    if (request.method === 'POST' && url.pathname === '/consume') {
      const body = (await request.json()) as {
        dayKey?: string;
        scopeKey?: string;
        limit?: number;
        scopes?: QuotaScopeSpec[];
        nowMs?: number;
      };
      const nowMs = typeof body.nowMs === 'number' ? body.nowMs : Date.now();
      const window = getBeijingDayWindow(nowMs);
      const dayKey = body.dayKey ?? window.dayKey;
      const fallbackScopeKey = body.scopeKey ?? 'global';
      const fallbackLimit =
        typeof body.limit === 'number' && Number.isFinite(body.limit) && body.limit >= 0
          ? body.limit
          : DEFAULT_DAILY_QUOTA;
      const scopes = normalizeQuotaScopes(body.scopes, fallbackScopeKey, fallbackLimit);

      // Phase 1: Atomically inspect all scopes BEFORE mutating any counter
      const snapshots: Array<{ scopeKey: string; limit: number; currentUsed: number }> = [];
      for (const spec of scopes) {
        const currentUsed = await this.readCurrentCount(dayKey, spec.scopeKey);
        snapshots.push({
          scopeKey: spec.scopeKey,
          limit: spec.limit,
          currentUsed,
        });
      }

      for (const snap of snapshots) {
        if (snap.currentUsed >= snap.limit) {
          const deniedResult: QuotaCheckResult = {
            allowed: false,
            day: dayKey,
            limit: snap.limit,
            used: snap.currentUsed,
            remaining: 0,
            retryAfterSeconds: window.retryAfterSeconds,
            scope: snap.scopeKey,
          };
          return new Response(JSON.stringify(deniedResult), {
            status: 429,
            headers: { 'content-type': 'application/json; charset=utf-8' },
          });
        }
      }

      // Phase 2: All scopes have available capacity -> atomically increment each scope
      let bottleneck: QuotaCheckResult | null = null;
      for (const snap of snapshots) {
        const nextUsed = snap.currentUsed + 1;
        await this.writeCount(dayKey, snap.scopeKey, nextUsed, nowMs);
        const remaining = Math.max(0, snap.limit - nextUsed);
        const candidate: QuotaCheckResult = {
          allowed: true,
          day: dayKey,
          limit: snap.limit,
          used: nextUsed,
          remaining,
          retryAfterSeconds: window.retryAfterSeconds,
          scope: snap.scopeKey,
        };
        if (
          !bottleneck ||
          candidate.remaining < bottleneck.remaining ||
          (candidate.remaining === bottleneck.remaining && candidate.limit < bottleneck.limit)
        ) {
          bottleneck = candidate;
        }
      }

      return new Response(JSON.stringify(bottleneck!), {
        status: 200,
        headers: { 'content-type': 'application/json; charset=utf-8' },
      });
    }

    return new Response(JSON.stringify({ ok: false, error: 'not_found' }), {
      status: 404,
      headers: { 'content-type': 'application/json; charset=utf-8' },
    });
  }
}

const inMemoryCounters = new Map<string, number>();

export function resetInMemoryQuotaStore(): void {
  inMemoryCounters.clear();
}

async function consumeQuotaScopes(
  env: QuotaEnv,
  scopes: QuotaScopeSpec[],
  nowMs: number,
): Promise<QuotaCheckResult> {
  const normalizedScopes = normalizeQuotaScopes(scopes, 'global', resolveDailyQuotaLimit(env));
  const { dayKey, retryAfterSeconds } = getBeijingDayWindow(nowMs);

  if (env.QUOTA_GUARD) {
    const id = env.QUOTA_GUARD.idFromName('itei-annual-daily-quota');
    const stub = env.QUOTA_GUARD.get(id);
    const res = await stub.fetch('https://quota-guard.internal/consume', {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({
        dayKey,
        scopeKey: normalizedScopes[0].scopeKey,
        limit: normalizedScopes[0].limit,
        scopes: normalizedScopes,
        nowMs,
      }),
    });
    return (await res.json()) as QuotaCheckResult;
  }

  // Link-P2-09: Fail-closed in production when QUOTA_GUARD DO binding is missing unless explicitly allowed
  if (env.ENVIRONMENT === 'production' && env.ALLOW_MEMORY_QUOTA_FALLBACK !== 'true') {
    throw new QuotaConfigurationError(
      '生产环境未绑定 QUOTA_GUARD 持久化配额熔断器（如需单实例内存降级请显式配置 ALLOW_MEMORY_QUOTA_FALLBACK=true），已安全阻断上游大模型调用。',
    );
  }

  const snapshots = normalizedScopes.map((spec) => ({
    ...spec,
    memKey: `${dayKey}::${spec.scopeKey}`,
    currentUsed: inMemoryCounters.get(`${dayKey}::${spec.scopeKey}`) ?? 0,
  }));

  for (const snap of snapshots) {
    if (snap.currentUsed >= snap.limit) {
      return {
        allowed: false,
        day: dayKey,
        limit: snap.limit,
        used: snap.currentUsed,
        remaining: 0,
        retryAfterSeconds,
        scope: snap.scopeKey,
      };
    }
  }

  let bottleneck: QuotaCheckResult | null = null;
  for (const snap of snapshots) {
    const nextUsed = snap.currentUsed + 1;
    inMemoryCounters.set(snap.memKey, nextUsed);
    const remaining = Math.max(0, snap.limit - nextUsed);
    const candidate: QuotaCheckResult = {
      allowed: true,
      day: dayKey,
      limit: snap.limit,
      used: nextUsed,
      remaining,
      retryAfterSeconds,
      scope: snap.scopeKey,
    };
    if (
      !bottleneck ||
      candidate.remaining < bottleneck.remaining ||
      (candidate.remaining === bottleneck.remaining && candidate.limit < bottleneck.limit)
    ) {
      bottleneck = candidate;
    }
  }

  return bottleneck!;
}

/**
 * Checks and atomically consumes 1 request unit against `QuotaGuardDO` (when bound)
 * or isolate-level memory fallback (when mounted without DO binding outside strict production).
 */
export async function checkAndConsumeQuota(
  env: QuotaEnv,
  scopeKey = 'global',
  nowMs = Date.now(),
): Promise<QuotaCheckResult> {
  const limit = resolveDailyQuotaLimit(env);
  return consumeQuotaScopes(env, [{ scopeKey, limit }], nowMs);
}

/**
 * Enforces BOTH global circuit-breaker quota (`'global'`) AND per-account daily quota (`user:<subject>`)
 * in a single atomic check-then-increment pass so one employee exhausting their personal quota never
 * blocks other authenticated ITEINav employees.
 */
export async function checkAndConsumeAccountQuota(
  env: QuotaEnv,
  subject: string,
  nowMs = Date.now(),
): Promise<QuotaCheckResult> {
  const globalLimit = resolveDailyQuotaLimit(env);
  const userLimit = resolveUserDailyQuotaLimit(env, globalLimit);
  const cleanSubject = subject.trim() || 'anonymous';
  return consumeQuotaScopes(
    env,
    [
      { scopeKey: 'global', limit: globalLimit },
      { scopeKey: `user:${cleanSubject}`, limit: userLimit },
    ],
    nowMs,
  );
}
