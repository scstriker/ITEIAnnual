import type {
  ArbitrationItem,
  CanonicalAnnualLedger,
  DisambiguationResult,
  IngestionBundle,
  ITEICategoryId,
  LlmDisambiguationPatch,
  LlmSynthesisPatch,
  MonthlyFileInput,
  MonthlyReportParsed,
  PriorDocxBaseline,
  RevisionDecisionMode,
  UserMetaSupplement,
} from './contract';

export interface PersistedMonthInlineDraft {
  catId: ITEICategoryId;
  days: string;
  content: string;
  stagedEntries: Partial<Record<ITEICategoryId, { content: string; days: number }>>;
}

export interface PersistedSegmentOverride {
  mode?: RevisionDecisionMode;
  customText?: string;
  anchorSpanIds?: string[];
  canonicalName?: string;
}

export interface PersistedPartitionRecord {
  key: string;
  label: string;
  employeeName: string;
  year: number;
  yearLocked: boolean;
  seedReports: MonthlyReportParsed[];
  monthlyFiles: MonthlyFileInput[];
  filesByMonth: Record<number, MonthlyFileInput>;
  priorFileName: string | null;
  priorBuffer: Uint8Array | null;
  priorBaseline: PriorDocxBaseline | null;
  meta: UserMetaSupplement;
  bundle: IngestionBundle | null;
  baseDisambiguation: DisambiguationResult | null;
  disambiguation: DisambiguationResult | null;
  selectedOptions: Record<string, string>;
  confirmedArbitrations?: Record<string, string>;
  userDisambigPatches: LlmDisambiguationPatch[];
  llmDisambigPatch: LlmDisambiguationPatch | null;
  llmSynthPatch: LlmSynthesisPatch | null;
  docFieldOverrides: Record<string, string | undefined>;
  segmentOverrides: Record<string, PersistedSegmentOverride>;
  draftsByMonth: Record<number, PersistedMonthInlineDraft>;
  ledger: CanonicalAnnualLedger | null;
  isFrozen?: boolean;
  updatedAt: number;
}

export const AVAILABLE_SUMMARY_YEARS = [2024, 2025, 2026, 2027] as const;

export function yearKey(year: number): string {
  return `year:${year}`;
}

export interface PersistedAccountState {
  schemaVersion: 1;
  accountScope: string;
  selectedYear?: number;
  activePartitionKey: string | null;
  partitionsByKey: Record<string, PersistedPartitionRecord>;
  landingDraftsByMonth?: Record<number, PersistedMonthInlineDraft>;
  hasEnteredWorkbench?: boolean;
  updatedAt: number;
}

export type AccountSyncEvent =
  | { type: 'ACCOUNT_CLEARED'; accountScope: string; senderId: string }
  | { type: 'ACCOUNT_LOGGED_OUT'; accountScope: string; senderId: string }
  | { type: 'ACCOUNT_UPDATED'; accountScope: string; updatedAt: number; senderId: string };

interface StoredRootRecord {
  id: 'workspace_root';
  payload: PersistedAccountState;
}

const DB_NAME_PREFIX = 'itei_annual_v1_';
const DB_VERSION = 1;
const STORE_NAME = 'workspace';
const ROOT_RECORD_ID = 'workspace_root';
const SYNC_CHANNEL_NAME = 'itei_annual_account_sync_v1';
const OFFLINE_ACCOUNT_SCOPE = 'local-offline';
const DELETE_BLOCKED_GRACE_MS = 60;

function createTabSenderId(): string {
  try {
    const cryptoObj = globalThis.crypto;
    if (cryptoObj && typeof cryptoObj.randomUUID === 'function') {
      return `tab_${cryptoObj.randomUUID()}`;
    }
    if (cryptoObj && typeof cryptoObj.getRandomValues === 'function') {
      const bytes = new Uint8Array(16);
      cryptoObj.getRandomValues(bytes);
      let hex = '';
      for (let i = 0; i < bytes.length; i += 1) {
        hex += bytes[i].toString(16).padStart(2, '0');
      }
      return `tab_${hex}`;
    }
  } catch {
    // Fallback below if crypto access is restricted
  }
  return `tab_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 12)}`;
}

const TAB_SENDER_ID = createTabSenderId();

export function getTabSenderId(): string {
  return TAB_SENDER_ID;
}

/**
 * Resolves worker API endpoints to root-anchored `/api/annual/...` paths so
 * both standalone (`/`) and subpath (`/annual/` inside ITEINav) deployments
 * address the exact same origin `/api/annual/*` routes.
 */
export function resolveAnnualApiUrl(endpointPath: string): string {
  let clean = typeof endpointPath === 'string' ? endpointPath.trim() : '';
  let changed = true;
  while (changed) {
    changed = false;
    if (clean.startsWith('./')) {
      clean = clean.slice(2);
      changed = true;
    }
    if (clean.startsWith('/')) {
      clean = clean.slice(1);
      changed = true;
    }
    if (clean.startsWith('annual/api/annual/')) {
      clean = clean.slice('annual/api/annual/'.length);
      changed = true;
    } else if (clean.startsWith('api/annual/')) {
      clean = clean.slice('api/annual/'.length);
      changed = true;
    } else if (clean === 'api/annual' || clean === 'annual/api/annual') {
      clean = '';
      changed = true;
    }
  }
  return clean.length > 0 ? `/api/annual/${clean}` : '/api/annual';
}

/**
 * Normalizes an authenticated viewer subject into a canonical per-account scope,
 * falling back to `'local-offline'` when unauthenticated/offline.
 */
export function normalizeAccountScope(subject: string | null | undefined): string {
  if (typeof subject === 'string') {
    const trimmed = subject.trim();
    if (trimmed.length > 0) {
      return `acct:${trimmed.toLowerCase()}`;
    }
  }
  return OFFLINE_ACCOUNT_SCOPE;
}

function encodeUtf8Bytes(text: string): Uint8Array {
  if (typeof TextEncoder !== 'undefined') {
    return new TextEncoder().encode(text);
  }
  const bytes: number[] = [];
  for (let i = 0; i < text.length; i += 1) {
    const code = text.charCodeAt(i);
    bytes.push(code & 0xff, (code >>> 8) & 0xff);
  }
  return Uint8Array.from(bytes);
}

function fnv1a32(bytes: Uint8Array, offsetBasis: number): number {
  let hash = offsetBasis >>> 0;
  for (let i = 0; i < bytes.length; i += 1) {
    hash ^= bytes[i];
    hash = Math.imul(hash, 0x01000193) >>> 0;
  }
  return hash >>> 0;
}

/**
 * Computes a deterministic dual-32-bit FNV-1a 16-hex-char IndexedDB database name
 * per accountScope so distinct accounts are physically isolated without exposing
 * raw subjects/emails in browser storage filenames.
 */
export function getAccountDbName(accountScope: string): string {
  const scope = typeof accountScope === 'string' ? accountScope : '';
  const lane1 = fnv1a32(encodeUtf8Bytes(`itei_lane1:${scope}`), 0x811c9dc5);
  const lane2 = fnv1a32(encodeUtf8Bytes(`itei_lane2:${scope}:v1`), 0x050c5d1f);
  const hex16 = `${lane1.toString(16).padStart(8, '0')}${lane2.toString(16).padStart(8, '0')}`;
  return `${DB_NAME_PREFIX}${hex16}`;
}

function isSafeRecordKey(key: string): boolean {
  return key !== '__proto__' && key !== 'constructor' && key !== 'prototype';
}

function canonicalizeArbitrationPayload(
  payload: Record<string, string | number | boolean> | undefined | null,
): string {
  if (!payload || typeof payload !== 'object') return '{}';
  const ordered: Record<string, string | number | boolean> = {};
  for (const key of Object.keys(payload).sort()) {
    ordered[key] = payload[key];
  }
  return JSON.stringify(ordered);
}

/**
 * Computes a pure, deterministic fingerprint over an arbitration item's underlying
 * conflict evidence (ID, kind, month/category/project scope, title, summary,
 * recommended option, sorted evidence spans, evidence quotes, and option payloads).
 * Intentionally excludes selectedOptionId so changing only the user's choice does
 * not alter the evidence identity, while any change to underlying conflict numbers,
 * options, quotes, or spans invalidates prior confirmations.
 */
export function computeArbitrationEvidenceFingerprint(arb: ArbitrationItem): string {
  const sortedSpans = [...(arb.evidenceSpans ?? [])].sort();
  const quotes = [...(arb.evidenceQuotes ?? [])];
  const optionSignatures = (arb.options ?? []).map(
    (o) =>
      `${o.optionId}:${o.label}:${o.description ?? ''}:${canonicalizeArbitrationPayload(o.payload)}`,
  );
  const canonical = JSON.stringify([
    arb.id,
    arb.kind,
    arb.month ?? '',
    arb.categoryId ?? '',
    arb.projectId ?? '',
    arb.title,
    arb.summary,
    arb.recommendedOptionId,
    sortedSpans,
    quotes,
    optionSignatures,
  ]);
  const bytes = encodeUtf8Bytes(canonical);
  const lane1 = fnv1a32(bytes, 0x811c9dc5);
  const lane2 = fnv1a32(encodeUtf8Bytes(`arb_fp_v1:${canonical}`), 0x050c5d1f);
  return `fp_${bytes.length.toString(36)}_${lane1.toString(16).padStart(8, '0')}${lane2.toString(16).padStart(8, '0')}`;
}

export function sanitizeConfirmedArbitrations(raw: unknown): Record<string, string> {
  const sanitized: Record<string, string> = {};
  if (!raw || typeof raw !== 'object') {
    return sanitized;
  }
  for (const [arbId, fingerprint] of Object.entries(raw as Record<string, unknown>)) {
    if (!isSafeRecordKey(arbId) || typeof fingerprint !== 'string' || fingerprint.length === 0) {
      continue;
    }
    sanitized[arbId] = fingerprint;
  }
  return sanitized;
}

function toUint8Array(value: unknown): Uint8Array | null {
  if (value == null) return null;
  if (value instanceof Uint8Array) {
    return new Uint8Array(value.buffer, value.byteOffset, value.byteLength).slice();
  }
  if (value instanceof ArrayBuffer) {
    return new Uint8Array(value.slice(0));
  }
  if (ArrayBuffer.isView(value)) {
    return new Uint8Array(value.buffer, value.byteOffset, value.byteLength).slice();
  }
  const tag = Object.prototype.toString.call(value);
  if (tag === '[object ArrayBuffer]') {
    return new Uint8Array((value as ArrayBuffer).slice(0));
  }
  if (tag === '[object Uint8Array]') {
    const viewLike = value as { buffer: ArrayBuffer; byteOffset: number; byteLength: number };
    return new Uint8Array(viewLike.buffer, viewLike.byteOffset, viewLike.byteLength).slice();
  }
  if (Array.isArray(value)) {
    return Uint8Array.from(value);
  }
  return null;
}

function rehydrateMonthlyFile(file: MonthlyFileInput): MonthlyFileInput {
  return {
    ...file,
    buffer: toUint8Array(file.buffer) ?? new Uint8Array(0),
  };
}

function rehydrateUserMeta(meta: UserMetaSupplement): UserMetaSupplement {
  if (!meta || typeof meta !== 'object' || !Array.isArray(meta.attachments)) {
    return meta;
  }
  return {
    ...meta,
    attachments: meta.attachments.map((att) => ({
      ...att,
      data: toUint8Array(att.data) ?? new Uint8Array(0),
    })),
  };
}

function rehydratePartitionRecord(part: PersistedPartitionRecord): PersistedPartitionRecord {
  const monthlyFiles = Array.isArray(part.monthlyFiles)
    ? part.monthlyFiles.map((f) => rehydrateMonthlyFile(f))
    : [];

  const filesByMonth: Record<number, MonthlyFileInput> = {};
  if (part.filesByMonth && typeof part.filesByMonth === 'object') {
    for (const [monthKey, fileVal] of Object.entries(part.filesByMonth)) {
      if (!isSafeRecordKey(monthKey) || !fileVal || typeof fileVal !== 'object') continue;
      const monthNum = Number(monthKey);
      if (Number.isInteger(monthNum)) {
        const rehydratedFile = rehydrateMonthlyFile(fileVal);
        filesByMonth[monthNum] =
          monthNum >= 1 && monthNum <= 12
            ? {
                ...rehydratedFile,
                targetMonth: rehydratedFile.targetMonth ?? monthNum,
              }
            : rehydratedFile;
      }
    }
  }

  const priorBuffer = part.priorBuffer != null ? toUint8Array(part.priorBuffer) : null;
  const meta = rehydrateUserMeta(part.meta);
  const confirmedArbitrations = sanitizeConfirmedArbitrations(part.confirmedArbitrations);
  const ledger =
    part.ledger && typeof part.ledger === 'object' && part.ledger.meta
      ? {
          ...part.ledger,
          meta: rehydrateUserMeta(part.ledger.meta),
        }
      : part.ledger;

  return {
    ...part,
    monthlyFiles,
    filesByMonth,
    priorBuffer,
    meta,
    confirmedArbitrations,
    ledger,
    ...(part.isFrozen !== undefined ? { isFrozen: Boolean(part.isFrozen) } : {}),
  };
}

function isValidSummaryYear(value: unknown): value is number {
  return typeof value === 'number' && Number.isInteger(value) && value >= 2000 && value <= 2100;
}

function extractYearFromPartitionKey(partKey: string): number | null {
  const canonicalMatch = partKey.match(/^year:(20\d{2})$/);
  if (canonicalMatch) return Number(canonicalMatch[1]);
  const suffixMatch = partKey.match(/::(20\d{2})$/);
  if (suffixMatch) return Number(suffixMatch[1]);
  const prefixMatch = partKey.match(/^(20\d{2})::/);
  if (prefixMatch) return Number(prefixMatch[1]);
  return null;
}

function shouldReplaceMigratedRecord(
  existing: PersistedPartitionRecord,
  existingIsActive: boolean,
  existingIsCanonical: boolean,
  candidate: PersistedPartitionRecord,
  candidateIsActive: boolean,
  candidateIsCanonical: boolean,
): boolean {
  const existingFrozen = existing.isFrozen === true;
  const candidateFrozen = candidate.isFrozen === true;
  if (candidateFrozen !== existingFrozen) {
    return candidateFrozen;
  }
  if (candidateIsActive !== existingIsActive) {
    return candidateIsActive;
  }
  const existingUpdated =
    typeof existing.updatedAt === 'number' && Number.isFinite(existing.updatedAt)
      ? existing.updatedAt
      : 0;
  const candidateUpdated =
    typeof candidate.updatedAt === 'number' && Number.isFinite(candidate.updatedAt)
      ? candidate.updatedAt
      : 0;
  if (candidateUpdated !== existingUpdated) {
    return candidateUpdated > existingUpdated;
  }
  return candidateIsCanonical && !existingIsCanonical;
}

function validateAndRehydrateAccountState(
  rawRecord: unknown,
  expectedAccountScope: string,
): PersistedAccountState | null {
  if (!rawRecord || typeof rawRecord !== 'object') {
    return null;
  }
  const candidatePayload = (rawRecord as { payload?: unknown }).payload;
  if (!candidatePayload || typeof candidatePayload !== 'object') {
    return null;
  }
  const state = candidatePayload as PersistedAccountState;
  if (state.schemaVersion !== 1 || state.accountScope !== expectedAccountScope) {
    return null;
  }
  if (!state.partitionsByKey || typeof state.partitionsByKey !== 'object') {
    return null;
  }

  const partitionsByKey: Record<string, PersistedPartitionRecord> = {};
  const activeSourceFlags: Record<string, boolean> = {};
  const canonicalSourceFlags: Record<string, boolean> = {};
  const keyMigrationMap = new Map<string, string>();

  for (const [partKey, partVal] of Object.entries(state.partitionsByKey)) {
    if (!isSafeRecordKey(partKey) || !partVal || typeof partVal !== 'object') continue;
    const rehydrated = rehydratePartitionRecord(partVal);
    const resolvedYear = isValidSummaryYear(rehydrated.year)
      ? rehydrated.year
      : (extractYearFromPartitionKey(partKey) ?? 2026);
    const canonicalKey = yearKey(resolvedYear);
    const normalizedRecord: PersistedPartitionRecord = {
      ...rehydrated,
      key: canonicalKey,
      year: resolvedYear,
    };
    const candidateIsActive =
      typeof state.activePartitionKey === 'string' && state.activePartitionKey === partKey;
    const candidateIsCanonical = partKey === canonicalKey;
    keyMigrationMap.set(partKey, canonicalKey);

    const existing = partitionsByKey[canonicalKey];
    if (
      !existing ||
      shouldReplaceMigratedRecord(
        existing,
        Boolean(activeSourceFlags[canonicalKey]),
        Boolean(canonicalSourceFlags[canonicalKey]),
        normalizedRecord,
        candidateIsActive,
        candidateIsCanonical,
      )
    ) {
      partitionsByKey[canonicalKey] = normalizedRecord;
      activeSourceFlags[canonicalKey] = candidateIsActive;
      canonicalSourceFlags[canonicalKey] = candidateIsCanonical;
    }
  }

  let migratedActiveKey: string | null = null;
  if (typeof state.activePartitionKey === 'string' && state.activePartitionKey.length > 0) {
    const mapped = keyMigrationMap.get(state.activePartitionKey);
    if (mapped) {
      migratedActiveKey = mapped;
    } else if (/^year:20\d{2}$/.test(state.activePartitionKey)) {
      migratedActiveKey = state.activePartitionKey;
    } else {
      const parsedYr = extractYearFromPartitionKey(state.activePartitionKey);
      migratedActiveKey = parsedYr !== null ? yearKey(parsedYr) : null;
    }
  }

  const { selectedYear: rawSelectedYear, ...restState } = state;
  const validSelectedYear = isValidSummaryYear(rawSelectedYear) ? rawSelectedYear : undefined;

  return {
    ...restState,
    activePartitionKey: migratedActiveKey,
    partitionsByKey,
    ...(validSelectedYear !== undefined ? { selectedYear: validSelectedYear } : {}),
  };
}

function getIndexedDbFactory(): IDBFactory | null {
  try {
    const idb = globalThis.indexedDB;
    if (!idb || typeof idb.open !== 'function') {
      return null;
    }
    return idb;
  } catch {
    return null;
  }
}

function openAccountDatabase(idb: IDBFactory, dbName: string): Promise<IDBDatabase | null> {
  return new Promise((resolve) => {
    let settled = false;
    const finish = (db: IDBDatabase | null) => {
      if (settled) {
        if (db) {
          try {
            db.close();
          } catch {
            // Ignore close errors on late open callbacks
          }
        }
        return;
      }
      settled = true;
      resolve(db);
    };

    try {
      const openReq = idb.open(dbName, DB_VERSION);
      openReq.onupgradeneeded = () => {
        try {
          const db = openReq.result;
          if (db && !db.objectStoreNames.contains(STORE_NAME)) {
            db.createObjectStore(STORE_NAME, { keyPath: 'id' });
          }
        } catch {
          // Handled by subsequent error or store check
        }
      };
      openReq.onsuccess = () => {
        const db = openReq.result;
        if (!db) {
          finish(null);
          return;
        }
        try {
          db.onversionchange = () => {
            try {
              db.close();
            } catch {
              // Ignore close errors
            }
          };
        } catch {
          // Ignore if mock database marks onversionchange read-only
        }
        finish(db);
      };
      openReq.onerror = () => {
        finish(null);
      };
      openReq.onblocked = () => {
        finish(null);
      };
    } catch {
      finish(null);
    }
  });
}

export async function loadAccountWorkspaceState(
  accountScope: string,
): Promise<PersistedAccountState | null> {
  try {
    if (typeof accountScope !== 'string' || accountScope.trim().length === 0) {
      return null;
    }
    const idb = getIndexedDbFactory();
    if (!idb) return null;

    const dbName = getAccountDbName(accountScope);
    const db = await openAccountDatabase(idb, dbName);
    if (!db) return null;

    const rawRecord = await new Promise<unknown>((resolve) => {
      let closed = false;
      let settled = false;
      let fallbackTimer: ReturnType<typeof setTimeout> | null = null;
      let fetchedResult: unknown = undefined;

      const closeDb = () => {
        if (closed) return;
        closed = true;
        try {
          db.close();
        } catch {
          // Ignore close errors
        }
      };

      const finish = (value: unknown) => {
        if (fallbackTimer !== null) {
          clearTimeout(fallbackTimer);
          fallbackTimer = null;
        }
        closeDb();
        if (settled) return;
        settled = true;
        resolve(value);
      };

      try {
        if (!db.objectStoreNames.contains(STORE_NAME)) {
          finish(null);
          return;
        }
        const tx = db.transaction(STORE_NAME, 'readonly');
        tx.oncomplete = () => {
          closeDb();
          finish(fetchedResult);
        };
        tx.onerror = () => {
          closeDb();
          finish(null);
        };
        tx.onabort = () => {
          closeDb();
          finish(null);
        };

        const store = tx.objectStore(STORE_NAME);
        const req = store.get(ROOT_RECORD_ID);
        req.onsuccess = () => {
          fetchedResult = req.result;
          fallbackTimer = setTimeout(() => {
            finish(fetchedResult);
          }, 20);
        };
        req.onerror = () => {
          finish(null);
        };
      } catch {
        finish(null);
      }
    });

    return validateAndRehydrateAccountState(rawRecord, accountScope);
  } catch {
    return null;
  }
}

export async function saveAccountWorkspaceState(
  state: PersistedAccountState,
): Promise<boolean> {
  try {
    if (
      !state ||
      typeof state !== 'object' ||
      state.schemaVersion !== 1 ||
      typeof state.accountScope !== 'string' ||
      state.accountScope.trim().length === 0 ||
      !state.partitionsByKey ||
      typeof state.partitionsByKey !== 'object'
    ) {
      return false;
    }

    const idb = getIndexedDbFactory();
    if (!idb) return false;

    const dbName = getAccountDbName(state.accountScope);
    const db = await openAccountDatabase(idb, dbName);
    if (!db) return false;

    return await new Promise<boolean>((resolve) => {
      let closed = false;
      let settled = false;
      let fallbackTimer: ReturnType<typeof setTimeout> | null = null;
      let putSucceeded = false;

      const closeDb = () => {
        if (closed) return;
        closed = true;
        try {
          db.close();
        } catch {
          // Ignore close errors
        }
      };

      const finish = (ok: boolean) => {
        if (fallbackTimer !== null) {
          clearTimeout(fallbackTimer);
          fallbackTimer = null;
        }
        closeDb();
        if (settled) return;
        settled = true;
        resolve(ok);
      };

      try {
        if (!db.objectStoreNames.contains(STORE_NAME)) {
          finish(false);
          return;
        }
        const tx = db.transaction(STORE_NAME, 'readwrite');
        tx.oncomplete = () => {
          closeDb();
          finish(true);
        };
        tx.onerror = () => {
          closeDb();
          finish(false);
        };
        tx.onabort = () => {
          closeDb();
          finish(false);
        };

        const store = tx.objectStore(STORE_NAME);
        const rootRecord: StoredRootRecord = {
          id: ROOT_RECORD_ID,
          payload: state,
        };
        const req = store.put(rootRecord);
        req.onsuccess = () => {
          putSucceeded = true;
          fallbackTimer = setTimeout(() => {
            finish(putSucceeded);
          }, 20);
        };
        req.onerror = () => {
          finish(false);
        };
      } catch {
        finish(false);
      }
    });
  } catch {
    return false;
  }
}

export async function purgeAccountWorkspaceState(accountScope: string): Promise<boolean> {
  try {
    if (typeof accountScope !== 'string' || accountScope.trim().length === 0) {
      return false;
    }
    const idb = getIndexedDbFactory();
    if (!idb || typeof idb.deleteDatabase !== 'function') {
      return false;
    }

    const dbName = getAccountDbName(accountScope);
    return await new Promise<boolean>((resolve) => {
      let settled = false;
      let blockedTimer: ReturnType<typeof setTimeout> | null = null;

      const finish = (ok: boolean) => {
        if (blockedTimer !== null) {
          clearTimeout(blockedTimer);
          blockedTimer = null;
        }
        if (settled) return;
        settled = true;
        resolve(ok);
      };

      try {
        const deleteReq = idb.deleteDatabase(dbName);
        deleteReq.onsuccess = () => {
          finish(true);
        };
        deleteReq.onerror = () => {
          finish(false);
        };
        deleteReq.onblocked = () => {
          if (blockedTimer === null) {
            blockedTimer = setTimeout(() => {
              finish(false);
            }, DELETE_BLOCKED_GRACE_MS);
          }
        };
      } catch {
        finish(false);
      }
    });
  } catch {
    return false;
  }
}

function isValidAccountSyncEvent(raw: unknown): raw is AccountSyncEvent {
  if (!raw || typeof raw !== 'object') return false;
  const candidate = raw as Record<string, unknown>;
  if (typeof candidate.accountScope !== 'string' || candidate.accountScope.trim().length === 0) {
    return false;
  }
  if (typeof candidate.senderId !== 'string' || candidate.senderId.trim().length === 0) {
    return false;
  }
  if (candidate.type === 'ACCOUNT_CLEARED' || candidate.type === 'ACCOUNT_LOGGED_OUT') {
    return true;
  }
  if (candidate.type === 'ACCOUNT_UPDATED') {
    return typeof candidate.updatedAt === 'number' && Number.isFinite(candidate.updatedAt);
  }
  return false;
}

export function subscribeAccountSync(onEvent: (ev: AccountSyncEvent) => void): () => void {
  try {
    const ChannelCtor = globalThis.BroadcastChannel;
    if (typeof ChannelCtor !== 'function') {
      return () => {};
    }
    const channel = new ChannelCtor(SYNC_CHANNEL_NAME);
    channel.onmessage = (msgEvent: MessageEvent) => {
      try {
        const payload = msgEvent?.data;
        if (!isValidAccountSyncEvent(payload)) return;
        if (payload.senderId === TAB_SENDER_ID) return;
        onEvent(payload);
      } catch {
        // Ignore subscriber or malformed message errors
      }
    };
    return () => {
      try {
        channel.onmessage = null;
        channel.close();
      } catch {
        // Ignore close errors
      }
    };
  } catch {
    return () => {};
  }
}

export function broadcastAccountSync(ev: AccountSyncEvent): void {
  try {
    if (!isValidAccountSyncEvent(ev)) return;
    const ChannelCtor = globalThis.BroadcastChannel;
    if (typeof ChannelCtor !== 'function') return;
    const channel = new ChannelCtor(SYNC_CHANNEL_NAME);
    try {
      channel.postMessage(ev);
    } finally {
      try {
        channel.close();
      } catch {
        // Ignore close errors
      }
    }
  } catch {
    // No-op fallback if BroadcastChannel is unavailable or throws
  }
}
