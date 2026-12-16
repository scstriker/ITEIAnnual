/**
 * Dual-LLM Structured Proxy & Output Sanitizer for ITEIAnnual (`worker/src/llmProxy.ts`).
 *
 * Provider 1: Google Gemini REST API (`x-goog-api-key` header ONLY — never in URL query string;
 *             `generationConfig.responseMimeType = 'application/json'`).
 * Provider 2: Local 4xRTX 4090 Qwen / OpenAI-compatible endpoint (`LLM_BASE_URL` + optional `LLM_API_KEY` + `LLM_MODEL`).
 * Fallback:   `offline-deterministic` (returns empty no-op patch `{}` so local engine stays 100% functional).
 *
 * Strictly validates incoming domain requests and whitelist-sanitizes outgoing `LlmDisambiguationPatch`
 * and `LlmSynthesisPatch` — preventing open `/api/chat` abuse, secret leakage, and prototype pollution.
 */

import type {
  ITEICategoryId,
  LlmDisambiguationPatch,
  LlmSynthesisPatch,
  ProjectPhase,
  WorkerDisambiguateRequest,
  WorkerSynthesizeRequest,
} from '../../src/core/contract';
import { PROJECT_PHASE_ORDER } from '../../src/core/contract';

export type LlmProviderKind = 'gemini' | 'openai-compatible' | 'offline-deterministic';

export interface LlmEnv {
  LLM_PROVIDER?: string;
  GEMINI_API_KEY?: string;
  GEMINI_BASE_URL?: string;
  GEMINI_MODEL?: string;
  LLM_BASE_URL?: string;
  LLM_API_KEY?: string;
  LLM_MODEL?: string;
  LLM_TIMEOUT_MS?: string;
}

export class LlmInputValidationError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'LlmInputValidationError';
  }
}

export class LlmUpstreamError extends Error {
  readonly status: number;

  constructor(message: string, status = 502) {
    super(message);
    this.name = 'LlmUpstreamError';
    this.status = status;
  }
}

const DEFAULT_GEMINI_BASE_URL = 'https://generativelanguage.googleapis.com/v1beta';
const DEFAULT_GEMINI_MODEL = 'gemini-2.5-flash';
const DEFAULT_OPENAI_MODEL = 'Qwen2.5-72B-Instruct';
const DEFAULT_LLM_TIMEOUT_MS = 25_000;
const LLM_TIMEOUT_ERROR_MESSAGE = '上游大模型响应超时，请稍后重试或使用本地确定性引擎。';

class UpstreamTimeoutAbort extends Error {
  constructor() {
    super('upstream_timeout');
    this.name = 'UpstreamTimeoutAbort';
  }
}

function resolveLlmTimeoutMs(env: LlmEnv): number {
  const parsed = Number(env.LLM_TIMEOUT_MS);
  return Number.isFinite(parsed) && parsed > 0 ? parsed : DEFAULT_LLM_TIMEOUT_MS;
}

async function fetchUpstreamTextWithTimeout(
  endpointUrl: string,
  init: RequestInit,
  env: LlmEnv,
  fetchImpl: typeof fetch,
): Promise<{ res: Response; rawBody: string }> {
  const timeoutMs = resolveLlmTimeoutMs(env);
  const controller = new AbortController();
  let timer: ReturnType<typeof setTimeout> | undefined;

  try {
    const fetchTask = (async () => {
      const res = await fetchImpl(endpointUrl, {
        ...init,
        signal: controller.signal,
      });
      const rawBody = await res.text();
      return { res, rawBody };
    })();
    fetchTask.catch(() => undefined);

    const timeoutTask = new Promise<never>((_, reject) => {
      timer = setTimeout(() => {
        controller.abort();
        reject(new UpstreamTimeoutAbort());
      }, timeoutMs);
    });

    return await Promise.race([fetchTask, timeoutTask]);
  } catch (err) {
    if (
      err instanceof UpstreamTimeoutAbort ||
      controller.signal.aborted ||
      (err instanceof Error && err.name === 'AbortError')
    ) {
      throw new LlmUpstreamError(LLM_TIMEOUT_ERROR_MESSAGE, 504);
    }
    if (err instanceof LlmUpstreamError) {
      throw err;
    }
    const detail = err instanceof Error ? err.message : String(err);
    throw new LlmUpstreamError(redactSecrets(`上游大模型网络请求异常: ${detail}`, env), 502);
  } finally {
    if (timer !== undefined) {
      clearTimeout(timer);
    }
  }
}

const FORBIDDEN_OBJECT_KEYS = new Set(['__proto__', 'constructor', 'prototype']);

function isPlainRecord(value: unknown): value is Record<string, unknown> {
  return value !== null && typeof value === 'object' && !Array.isArray(value);
}

function isValidCategoryId(value: unknown): value is ITEICategoryId {
  return (
    typeof value === 'number' &&
    Number.isInteger(value) &&
    value >= 1 &&
    value <= 8
  );
}

function isValidPhase(value: unknown): value is ProjectPhase {
  return typeof value === 'string' && Object.prototype.hasOwnProperty.call(PROJECT_PHASE_ORDER, value);
}

/**
 * Scrubs any configured secret tokens from error messages so secrets can never leak.
 */
export function redactSecrets(message: string, env: LlmEnv): string {
  let out = message;
  for (const secret of [env.GEMINI_API_KEY, env.LLM_API_KEY]) {
    const trimmed = secret?.trim();
    if (trimmed && trimmed.length >= 4) {
      out = out.split(trimmed).join('[REDACTED]');
    }
  }
  return out;
}

export function detectProviderAvailability(env: LlmEnv): {
  activeProvider: LlmProviderKind;
  providers: {
    gemini: boolean;
    'openai-compatible': boolean;
    'offline-deterministic': true;
  };
} {
  const hasGemini = Boolean(env.GEMINI_API_KEY && env.GEMINI_API_KEY.trim().length > 0);
  const hasOpenAiCompat = Boolean(env.LLM_BASE_URL && env.LLM_BASE_URL.trim().length > 0);

  const preferred = env.LLM_PROVIDER?.trim().toLowerCase();
  let activeProvider: LlmProviderKind = 'offline-deterministic';

  if (preferred === 'offline-deterministic') {
    activeProvider = 'offline-deterministic';
  } else if (preferred === 'openai-compatible' && hasOpenAiCompat) {
    activeProvider = 'openai-compatible';
  } else if (preferred === 'gemini' && hasGemini) {
    activeProvider = 'gemini';
  } else if (hasGemini) {
    activeProvider = 'gemini';
  } else if (hasOpenAiCompat) {
    activeProvider = 'openai-compatible';
  }

  return {
    activeProvider,
    providers: {
      gemini: hasGemini,
      'openai-compatible': hasOpenAiCompat,
      'offline-deterministic': true,
    },
  };
}

/**
 * Strictly validates `WorkerDisambiguateRequest` to reject arbitrary chat/prompt abuse.
 */
export function validateDisambiguateRequest(raw: unknown): WorkerDisambiguateRequest {
  if (!isPlainRecord(raw)) {
    throw new LlmInputValidationError('请求体必须为符合 WorkerDisambiguateRequest 契约的 JSON 对象。');
  }
  if ('messages' in raw || 'prompt' in raw) {
    throw new LlmInputValidationError('严禁将年度总结专用接口作为通用对话代理调用。');
  }

  const year = raw.year;
  if (typeof year !== 'number' || !Number.isInteger(year) || year < 2000 || year > 2100) {
    throw new LlmInputValidationError('year 字段必须为 2000~2100 之间的合法年份整数。');
  }

  if (!Array.isArray(raw.clusters) || raw.clusters.length > 250) {
    throw new LlmInputValidationError('clusters 字段必须为长度不超过 250 的项目聚类数组。');
  }

  const clusters: WorkerDisambiguateRequest['clusters'] = raw.clusters.map((item, idx) => {
    if (!isPlainRecord(item)) {
      throw new LlmInputValidationError(`clusters[${idx}] 必须为对象。`);
    }
    const projectId = typeof item.projectId === 'string' ? item.projectId.trim() : '';
    const canonicalName = typeof item.canonicalName === 'string' ? item.canonicalName.trim() : '';
    if (!projectId || !canonicalName) {
      throw new LlmInputValidationError(`clusters[${idx}] 缺少有效的 projectId 或 canonicalName。`);
    }
    if (!isValidCategoryId(item.primaryCategoryId)) {
      throw new LlmInputValidationError(`clusters[${idx}].primaryCategoryId 必须为 1..8。`);
    }
    const aliases = Array.isArray(item.aliases)
      ? item.aliases.filter((a): a is string => typeof a === 'string').map((a) => a.trim()).filter(Boolean)
      : [];
    const sampleTexts = Array.isArray(item.sampleTexts)
      ? item.sampleTexts.filter((s): s is string => typeof s === 'string').map((s) => s.slice(0, 1000))
      : [];
    const months = Array.isArray(item.months)
      ? item.months.filter((m): m is number => typeof m === 'number' && Number.isInteger(m) && m >= 1 && m <= 12)
      : [];

    return {
      projectId,
      canonicalName,
      primaryCategoryId: item.primaryCategoryId,
      aliases,
      sampleTexts,
      months,
    };
  });

  return { year, clusters };
}

/**
 * Strictly validates `WorkerSynthesizeRequest` to reject arbitrary chat/prompt abuse.
 */
export function validateSynthesizeRequest(raw: unknown): WorkerSynthesizeRequest {
  if (!isPlainRecord(raw)) {
    throw new LlmInputValidationError('请求体必须为符合 WorkerSynthesizeRequest 契约的 JSON 对象。');
  }
  if ('messages' in raw || 'prompt' in raw) {
    throw new LlmInputValidationError('严禁将年度总结专用接口作为通用对话代理调用。');
  }

  const year = raw.year;
  if (typeof year !== 'number' || !Number.isInteger(year) || year < 2000 || year > 2100) {
    throw new LlmInputValidationError('year 字段必须为 2000~2100 之间的合法年份整数。');
  }

  const employeeName = typeof raw.employeeName === 'string' ? raw.employeeName.trim() : '';
  const department = typeof raw.department === 'string' ? raw.department.trim() : '';
  if (!employeeName) {
    throw new LlmInputValidationError('employeeName 不能为空。');
  }

  if (
    typeof raw.totalAnnualDays !== 'number' ||
    !Number.isFinite(raw.totalAnnualDays) ||
    raw.totalAnnualDays < 0 ||
    raw.totalAnnualDays > 400
  ) {
    throw new LlmInputValidationError('totalAnnualDays 必须为合法非负工时数值。');
  }

  if (!Array.isArray(raw.categories) || raw.categories.length > 8) {
    throw new LlmInputValidationError('categories 字段必须为不超过 8 类的业务分类数组。');
  }

  const categories: WorkerSynthesizeRequest['categories'] = raw.categories.map((cat, idx) => {
    if (!isPlainRecord(cat) || !isValidCategoryId(cat.categoryId)) {
      throw new LlmInputValidationError(`categories[${idx}].categoryId 必须为 1..8。`);
    }
    const categoryName = typeof cat.categoryName === 'string' ? cat.categoryName.trim() : '';
    const reconciledDays =
      typeof cat.reconciledDays === 'number' && Number.isFinite(cat.reconciledDays) && cat.reconciledDays >= 0
        ? cat.reconciledDays
        : 0;
    if (!Array.isArray(cat.projects)) {
      throw new LlmInputValidationError(`categories[${idx}].projects 必须为数组。`);
    }

    const projects = cat.projects.map((p, pIdx) => {
      if (!isPlainRecord(p)) {
        throw new LlmInputValidationError(`categories[${idx}].projects[${pIdx}] 必须为对象。`);
      }
      const projectId = typeof p.projectId === 'string' ? p.projectId.trim() : '';
      const canonicalName = typeof p.canonicalName === 'string' ? p.canonicalName.trim() : '';
      if (!projectId || !canonicalName) {
        throw new LlmInputValidationError(`项目缺少 projectId 或 canonicalName。`);
      }
      const shortCode =
        typeof p.shortCode === 'string' && p.shortCode.trim() ? p.shortCode.trim() : undefined;
      const activeMonths = Array.isArray(p.activeMonths)
        ? p.activeMonths.filter((m): m is number => typeof m === 'number' && m >= 1 && m <= 12)
        : [];
      const startPhase: ProjectPhase = isValidPhase(p.startPhase) ? p.startPhase : '调研设计';
      const currentPhase: ProjectPhase = isValidPhase(p.currentPhase) ? p.currentPhase : '系统迭代';
      const totalDays =
        typeof p.totalDays === 'number' && Number.isFinite(p.totalDays) && p.totalDays >= 0
          ? p.totalDays
          : 0;
      const monthlySummaries = Array.isArray(p.monthlySummaries)
        ? p.monthlySummaries
            .filter(isPlainRecord)
            .filter((m) => typeof m.month === 'number' && typeof m.text === 'string')
            .map((m) => ({
              month: Number(m.month),
              text: String(m.text).slice(0, 1200),
            }))
        : [];

      return {
        projectId,
        canonicalName,
        ...(shortCode ? { shortCode } : {}),
        activeMonths,
        startPhase,
        currentPhase,
        totalDays,
        monthlySummaries,
      };
    });

    return {
      categoryId: cat.categoryId,
      categoryName,
      reconciledDays,
      projects,
    };
  });

  return {
    year,
    employeeName,
    department,
    totalAnnualDays: raw.totalAnnualDays,
    categories,
  };
}

function sanitizeOfficialText(value: string, maxLen = 6000): string {
  return value
    .replace(/\u0000/g, '')
    .replace(/<\s*\/?\s*script\b[^>]*>/gi, '')
    .replace(/卡脖子/g, '关键核心技术')
    .trim()
    .slice(0, maxLen);
}

/**
 * Whitelist-reconstructs `LlmDisambiguationPatch` so zero extra fields or invalid IDs pass through.
 */
export function sanitizeDisambiguationPatch(
  raw: unknown,
  validProjectIds?: ReadonlySet<string>,
): LlmDisambiguationPatch {
  if (!isPlainRecord(raw)) {
    throw new LlmUpstreamError('大模型返回的消歧结果不是合法的 JSON 对象。');
  }

  const checkId = (id: string): boolean =>
    Boolean(id) &&
    !FORBIDDEN_OBJECT_KEYS.has(id) &&
    (!validProjectIds || validProjectIds.size === 0 || validProjectIds.has(id));

  const patch: LlmDisambiguationPatch = {};

  if (Array.isArray(raw.merges)) {
    const merges: NonNullable<LlmDisambiguationPatch['merges']> = [];
    for (const item of raw.merges) {
      if (!isPlainRecord(item)) {
        continue;
      }
      const targetCanonicalName =
        typeof item.targetCanonicalName === 'string'
          ? sanitizeOfficialText(item.targetCanonicalName, 200)
          : '';
      if (!targetCanonicalName || !Array.isArray(item.sourceProjectIds)) {
        continue;
      }
      const sourceProjectIds = Array.from(
        new Set(
          item.sourceProjectIds
            .filter((id): id is string => typeof id === 'string')
            .map((id) => id.trim())
            .filter(checkId),
        ),
      );
      if (sourceProjectIds.length < 2) {
        continue;
      }
      const shortCode =
        typeof item.shortCode === 'string' && item.shortCode.trim()
          ? sanitizeOfficialText(item.shortCode, 60)
          : undefined;
      const primaryCategoryId = isValidCategoryId(item.primaryCategoryId)
        ? item.primaryCategoryId
        : undefined;
      const rationale =
        typeof item.rationale === 'string' && item.rationale.trim()
          ? sanitizeOfficialText(item.rationale, 500)
          : '跨月同源项目语义消歧合并';

      merges.push({
        targetCanonicalName,
        ...(shortCode ? { shortCode } : {}),
        sourceProjectIds,
        ...(primaryCategoryId ? { primaryCategoryId } : {}),
        rationale,
      });
    }
    if (merges.length > 0) {
      patch.merges = merges;
    }
  }

  if (Array.isArray(raw.renames)) {
    const renames: NonNullable<LlmDisambiguationPatch['renames']> = [];
    for (const item of raw.renames) {
      if (!isPlainRecord(item)) {
        continue;
      }
      const projectId = typeof item.projectId === 'string' ? item.projectId.trim() : '';
      const canonicalName =
        typeof item.canonicalName === 'string'
          ? sanitizeOfficialText(item.canonicalName, 200)
          : '';
      if (!checkId(projectId) || !canonicalName) {
        continue;
      }
      const shortCode =
        typeof item.shortCode === 'string' && item.shortCode.trim()
          ? sanitizeOfficialText(item.shortCode, 60)
          : undefined;
      renames.push({
        projectId,
        canonicalName,
        ...(shortCode ? { shortCode } : {}),
      });
    }
    if (renames.length > 0) {
      patch.renames = renames;
    }
  }

  if (Array.isArray(raw.fissions)) {
    const fissions: NonNullable<LlmDisambiguationPatch['fissions']> = [];
    for (const item of raw.fissions) {
      if (!isPlainRecord(item)) {
        continue;
      }
      const parentProjectId =
        typeof item.parentProjectId === 'string' ? item.parentProjectId.trim() : '';
      if (!checkId(parentProjectId) || !Array.isArray(item.childProjectIds)) {
        continue;
      }
      const childProjectIds = Array.from(
        new Set(
          item.childProjectIds
            .filter((id): id is string => typeof id === 'string')
            .map((id) => id.trim())
            .filter((id) => id !== parentProjectId && checkId(id)),
        ),
      );
      if (childProjectIds.length === 0) {
        continue;
      }
      const rationale =
        typeof item.rationale === 'string' && item.rationale.trim()
          ? sanitizeOfficialText(item.rationale, 500)
          : '早期原型年中裂变演进为独立子系统';
      fissions.push({
        parentProjectId,
        childProjectIds,
        rationale,
      });
    }
    if (fissions.length > 0) {
      patch.fissions = fissions;
    }
  }

  return patch;
}

const SYNTHESIS_STRING_KEYS = [
  'goalsOverview',
  'reportOverviewIntro',
  'reportOverviewPillars',
  'flagshipSupportAchievements',
  'flagshipTechAchievements',
  'selfEvaluation',
  'effortDirections',
  'suggestions',
] as const;

/**
 * Whitelist-reconstructs `LlmSynthesisPatch` with official style normalization & prototype-pollution defense.
 */
export function sanitizeSynthesisPatch(
  raw: unknown,
  validProjectIds?: ReadonlySet<string>,
): LlmSynthesisPatch {
  if (!isPlainRecord(raw)) {
    throw new LlmUpstreamError('大模型返回的公文合成结果不是合法的 JSON 对象。');
  }

  const patch: LlmSynthesisPatch = {};

  for (const key of SYNTHESIS_STRING_KEYS) {
    const val = raw[key];
    if (typeof val === 'string') {
      const cleaned = sanitizeOfficialText(val);
      if (cleaned.length > 0) {
        patch[key] = cleaned;
      }
    }
  }

  if (isPlainRecord(raw.projectRewrites)) {
    const cleanRewrites: NonNullable<LlmSynthesisPatch['projectRewrites']> = {};
    let count = 0;

    for (const [projectId, entry] of Object.entries(raw.projectRewrites)) {
      const trimmedId = projectId.trim();
      if (!trimmedId || FORBIDDEN_OBJECT_KEYS.has(trimmedId)) {
        continue;
      }
      if (validProjectIds && validProjectIds.size > 0 && !validProjectIds.has(trimmedId)) {
        continue;
      }
      if (!isPlainRecord(entry) || typeof entry.insertedFinalText !== 'string') {
        continue;
      }
      const insertedFinalText = sanitizeOfficialText(entry.insertedFinalText, 3000);
      if (!insertedFinalText) {
        continue;
      }
      const conciseFinalText =
        typeof entry.conciseFinalText === 'string' && entry.conciseFinalText.trim()
          ? sanitizeOfficialText(entry.conciseFinalText, 1000)
          : undefined;
      const deletedEarlyText =
        typeof entry.deletedEarlyText === 'string' && entry.deletedEarlyText.trim()
          ? sanitizeOfficialText(entry.deletedEarlyText, 1500)
          : undefined;
      const rationale =
        typeof entry.rationale === 'string' && entry.rationale.trim()
          ? sanitizeOfficialText(entry.rationale, 600)
          : undefined;

      Object.defineProperty(cleanRewrites, trimmedId, {
        value: {
          insertedFinalText,
          ...(conciseFinalText ? { conciseFinalText } : {}),
          ...(deletedEarlyText ? { deletedEarlyText } : {}),
          ...(rationale ? { rationale } : {}),
        },
        enumerable: true,
        configurable: true,
        writable: true,
      });
      count += 1;
    }

    if (count > 0) {
      patch.projectRewrites = cleanRewrites;
    }
  }

  return patch;
}

function extractBalancedJsonObject(rawText: string): string {
  // Strip optional <think>...</think> blocks from local reasoning models and markdown fences
  const withoutThink = rawText.replace(/<think>[\s\S]*?<\/think>/gi, '').trim();
  const unfenced = withoutThink.startsWith('```')
    ? withoutThink.replace(/^```(?:json)?/i, '').replace(/```$/i, '').trim()
    : withoutThink;

  const firstBrace = unfenced.indexOf('{');
  if (firstBrace < 0) {
    return unfenced;
  }

  let depth = 0;
  let inString = false;
  let escaped = false;
  for (let i = firstBrace; i < unfenced.length; i += 1) {
    const ch = unfenced[i];
    if (inString) {
      if (escaped) {
        escaped = false;
      } else if (ch === '\\') {
        escaped = true;
      } else if (ch === '"') {
        inString = false;
      }
      continue;
    }
    if (ch === '"') {
      inString = true;
    } else if (ch === '{') {
      depth += 1;
    } else if (ch === '}') {
      depth -= 1;
      if (depth === 0) {
        return unfenced.slice(firstBrace, i + 1);
      }
    }
  }

  return unfenced;
}

function parseLlmJsonText(rawText: string): unknown {
  const candidate = extractBalancedJsonObject(rawText);
  try {
    return JSON.parse(candidate) as unknown;
  } catch {
    throw new LlmUpstreamError('大模型未返回可解析的 JSON 结构。');
  }
}

async function callGeminiStructuredJson(
  systemPrompt: string,
  userPrompt: string,
  env: LlmEnv,
  fetchImpl: typeof fetch,
): Promise<{ model: string; parsed: unknown }> {
  const apiKey = env.GEMINI_API_KEY?.trim();
  if (!apiKey) {
    throw new LlmUpstreamError('服务端未配置 GEMINI_API_KEY。', 503);
  }

  const baseUrl = (env.GEMINI_BASE_URL?.trim() || DEFAULT_GEMINI_BASE_URL).replace(/\/+$/, '');
  const model = env.GEMINI_MODEL?.trim() || DEFAULT_GEMINI_MODEL;
  const endpointUrl = `${baseUrl}/models/${encodeURIComponent(model)}:generateContent`;

  // SECURITY INVARIANT: GEMINI_API_KEY is transmitted ONLY via `x-goog-api-key` header, NEVER in URL!
  const { res, rawBody } = await fetchUpstreamTextWithTimeout(
    endpointUrl,
    {
      method: 'POST',
      headers: {
        accept: 'application/json',
        'content-type': 'application/json',
        'x-goog-api-key': apiKey,
      },
      body: JSON.stringify({
        systemInstruction: {
          parts: [{ text: systemPrompt }],
        },
        contents: [
          {
            role: 'user',
            parts: [{ text: userPrompt }],
          },
        ],
        generationConfig: {
          temperature: 0.2,
          responseMimeType: 'application/json',
        },
      }),
    },
    env,
    fetchImpl,
  );

  if (!res.ok) {
    throw new LlmUpstreamError(
      redactSecrets(`Gemini 上游请求失败 (HTTP ${res.status})`, env),
      502,
    );
  }

  let payload: unknown;
  try {
    payload = JSON.parse(rawBody) as unknown;
  } catch {
    throw new LlmUpstreamError('Gemini 上游响应不是有效 JSON。', 502);
  }

  if (!isPlainRecord(payload) || !Array.isArray(payload.candidates) || payload.candidates.length === 0) {
    throw new LlmUpstreamError('Gemini 响应缺少有效 candidates。', 502);
  }

  const firstCandidate = payload.candidates[0];
  if (
    !isPlainRecord(firstCandidate) ||
    !isPlainRecord(firstCandidate.content) ||
    !Array.isArray(firstCandidate.content.parts)
  ) {
    throw new LlmUpstreamError('Gemini 候选内容结构异常。', 502);
  }

  const textPart = firstCandidate.content.parts.find(
    (part): part is { text: string } => isPlainRecord(part) && typeof part.text === 'string',
  );
  if (!textPart) {
    throw new LlmUpstreamError('Gemini 候选文本为空。', 502);
  }

  return {
    model,
    parsed: parseLlmJsonText(textPart.text),
  };
}

function buildOpenAiChatCompletionsUrl(rawBaseUrl: string): string {
  const base = rawBaseUrl.trim().replace(/\/+$/, '');
  if (base.endsWith('/chat/completions')) {
    return base;
  }
  if (base.endsWith('/v1')) {
    return `${base}/chat/completions`;
  }
  return `${base}/v1/chat/completions`;
}

async function callOpenAiCompatibleStructuredJson(
  systemPrompt: string,
  userPrompt: string,
  env: LlmEnv,
  fetchImpl: typeof fetch,
): Promise<{ model: string; parsed: unknown }> {
  const rawBaseUrl = env.LLM_BASE_URL?.trim();
  if (!rawBaseUrl) {
    throw new LlmUpstreamError('服务端未配置 LLM_BASE_URL。', 503);
  }

  const endpointUrl = buildOpenAiChatCompletionsUrl(rawBaseUrl);
  const model = env.LLM_MODEL?.trim() || DEFAULT_OPENAI_MODEL;
  const headers: Record<string, string> = {
    accept: 'application/json',
    'content-type': 'application/json',
  };
  const apiKey = env.LLM_API_KEY?.trim();
  if (apiKey) {
    headers.authorization = `Bearer ${apiKey}`;
  }

  const { res, rawBody } = await fetchUpstreamTextWithTimeout(
    endpointUrl,
    {
      method: 'POST',
      headers,
      body: JSON.stringify({
        model,
        temperature: 0.2,
        response_format: { type: 'json_object' },
        messages: [
          { role: 'system', content: systemPrompt },
          { role: 'user', content: userPrompt },
        ],
      }),
    },
    env,
    fetchImpl,
  );

  if (!res.ok) {
    throw new LlmUpstreamError(
      redactSecrets(`本地大模型上游请求失败 (HTTP ${res.status})`, env),
      502,
    );
  }

  let payload: unknown;
  try {
    payload = JSON.parse(rawBody) as unknown;
  } catch {
    throw new LlmUpstreamError('本地大模型响应不是有效 JSON。', 502);
  }

  if (!isPlainRecord(payload) || !Array.isArray(payload.choices) || payload.choices.length === 0) {
    throw new LlmUpstreamError('本地大模型响应缺少 choices。', 502);
  }

  const firstChoice = payload.choices[0];
  const content =
    isPlainRecord(firstChoice) &&
    isPlainRecord(firstChoice.message) &&
    typeof firstChoice.message.content === 'string'
      ? firstChoice.message.content
      : null;

  if (!content) {
    throw new LlmUpstreamError('本地大模型响应文本为空。', 502);
  }

  return {
    model,
    parsed: parseLlmJsonText(content),
  };
}

function buildDisambiguationPrompts(req: WorkerDisambiguateRequest): {
  systemPrompt: string;
  userPrompt: string;
} {
  const systemPrompt = [
    '你是机械工业仪器仪表综合技术经济研究所（仪综所，ITEI）年度工作台账实体消歧引擎。',
    '请仅依据输入的月度项目聚类摘要，识别跨月更名合并（merges）、规范化命名（renames）以及原型裂变为多个子系统（fissions）的确定性关联。',
    '严禁编造输入中不存在的 projectId，primaryCategoryId 必须为 1~8 的整数。',
    '只输出严格的 JSON 对象，结构为 { "merges"?: [...], "renames"?: [...], "fissions"?: [...] }，不要输出任何额外解释。',
  ].join('\n');

  const userPrompt = JSON.stringify({
    task: 'disambiguate_annual_clusters',
    year: req.year,
    clusters: req.clusters,
  });

  return { systemPrompt, userPrompt };
}

function buildSynthesisPrompts(req: WorkerSynthesizeRequest): {
  systemPrompt: string;
  userPrompt: string;
} {
  const systemPrompt = [
    '你是机械工业仪器仪表综合技术经济研究所（仪综所，ITEI）《年度考核表》公文润色与终态合成引擎。',
    '严格遵循仪综所考核表公文体裁规范：',
    '1. 算术守恒铁律：全年总工时（totalAnnualDays）与各业务大类核定工时（reconciledDays）由代码状态机锁定，严禁篡改或自行口算工时总和。',
    '2. 时态归并铁律：阶段性中间指标以年末终态覆盖（deletedEarlyText 记录被覆盖的早期表述，insertedFinalText 记录年度终态合成表述），累积交付成果去重保留。',
    '3. 公文用语规范：禁用口语化词汇（如将“卡脖子”统一规范为“关键核心技术”），不输出任何 HTML 标签或 Emoji。',
    '只输出严格符合 LlmSynthesisPatch 的 JSON 对象。',
  ].join('\n');

  // Privacy invariant (Link-P1-04): NEVER send employeeName (PII) to upstream LLM providers.
  const userPrompt = JSON.stringify({
    task: 'synthesize_annual_assessment',
    year: req.year,
    department: req.department,
    totalAnnualDays: req.totalAnnualDays,
    categories: req.categories,
  });

  return { systemPrompt, userPrompt };
}

export async function proxyDisambiguate(
  req: WorkerDisambiguateRequest,
  env: LlmEnv,
  fetchImpl: typeof fetch = (input, init) => globalThis.fetch(input, init),
): Promise<{
  provider: LlmProviderKind;
  model: string;
  patch: LlmDisambiguationPatch;
}> {
  const { activeProvider } = detectProviderAvailability(env);
  if (activeProvider === 'offline-deterministic') {
    return {
      provider: 'offline-deterministic',
      model: 'offline-deterministic',
      patch: {},
    };
  }

  const validIds = new Set(req.clusters.map((c) => c.projectId));
  const { systemPrompt, userPrompt } = buildDisambiguationPrompts(req);

  const rawResult =
    activeProvider === 'gemini'
      ? await callGeminiStructuredJson(systemPrompt, userPrompt, env, fetchImpl)
      : await callOpenAiCompatibleStructuredJson(systemPrompt, userPrompt, env, fetchImpl);

  return {
    provider: activeProvider,
    model: rawResult.model,
    patch: sanitizeDisambiguationPatch(rawResult.parsed, validIds),
  };
}

export async function proxySynthesize(
  req: WorkerSynthesizeRequest,
  env: LlmEnv,
  fetchImpl: typeof fetch = (input, init) => globalThis.fetch(input, init),
): Promise<{
  provider: LlmProviderKind;
  model: string;
  patch: LlmSynthesisPatch;
}> {
  const { activeProvider } = detectProviderAvailability(env);
  if (activeProvider === 'offline-deterministic') {
    return {
      provider: 'offline-deterministic',
      model: 'offline-deterministic',
      patch: {},
    };
  }

  const validIds = new Set<string>();
  for (const cat of req.categories) {
    for (const proj of cat.projects) {
      validIds.add(proj.projectId);
    }
  }

  const { systemPrompt, userPrompt } = buildSynthesisPrompts(req);

  const rawResult =
    activeProvider === 'gemini'
      ? await callGeminiStructuredJson(systemPrompt, userPrompt, env, fetchImpl)
      : await callOpenAiCompatibleStructuredJson(systemPrompt, userPrompt, env, fetchImpl);

  return {
    provider: activeProvider,
    model: rawResult.model,
    patch: sanitizeSynthesisPatch(rawResult.parsed, validIds),
  };
}
