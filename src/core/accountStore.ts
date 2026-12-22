import {
  DEFAULT_NEXT_YEAR_MOTTO,
  SUMMARY_YEARS,
  type ArbitrationItem,
  type CanonicalAnnualLedger,
  type DisambiguationResult,
  type EntityPartitionState,
  type FinalizedDocument,
  type IngestionBundle,
  type ITEICategoryId,
  type LlmDisambiguationPatch,
  type LlmSynthesisPatch,
  type LockedTrackMode,
  type MonthlyFileInput,
  type MonthlyReportParsed,
  type MonthInferenceSource,
  type OrphanedDraftReference,
  type PptDisplayOptions,
  type PriorDocxBaseline,
  type QuickPresetSelections,
  type RevisionDecisionMode,
  type SegmentRoleKind,
  type SourceMonthManifestEntry,
  type SummaryYear,
  type UserMetaSupplement,
  type YearInferenceSource,
  type YearKey,
  type YearSessionState,
} from './contract';

export const ACCOUNT_DB_VERSION = 2;
export const ACCOUNT_SCHEMA_VERSION = 2;
export const DEFAULT_ENGINE_VERSION = '2.0.0';
export const DEFAULT_TEMPLATE_VERSION = '2026.1';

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
  storageKey?: string;
  accountScope?: string;
  yearKey?: YearKey;
  sessionEpoch?: number;
  role?: SegmentRoleKind;
  categoryId?: ITEICategoryId;
  spanSignature?: string;
  originalProjectName?: string;
  months?: number[];
  updatedAtRevision?: number;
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

export const AVAILABLE_SUMMARY_YEARS = SUMMARY_YEARS;

export function isValidSummaryYear(value: unknown): value is SummaryYear {
  return value === 2024 || value === 2025 || value === 2026 || value === 2027;
}

export function isValidYearKey(value: unknown): value is YearKey {
  return (
    value === 'year:2024' ||
    value === 'year:2025' ||
    value === 'year:2026' ||
    value === 'year:2027'
  );
}

export function parseYearFromYearKey(key: YearKey): SummaryYear {
  return Number(key.slice(5)) as SummaryYear;
}

export function yearKey(year: SummaryYear): YearKey;
export function yearKey(year: number): string;
export function yearKey(year: number): string {
  return `year:${year}`;
}

export function createDefaultQuickPresetSelections(): QuickPresetSelections {
  return {
    roleFocus: 'balanced',
    proseVerbosity: 'full_preserve',
    pptDensity: 'comprehensive',
    flagshipProjectIds: [],
    selfEvalTags: [],
    nextYearMotto: DEFAULT_NEXT_YEAR_MOTTO,
  };
}

export function createDefaultPptDisplayOptions(): PptDisplayOptions {
  return {
    pptDensity: 'comprehensive',
    nextYearMotto: DEFAULT_NEXT_YEAR_MOTTO,
  };
}

export interface PersistedSourceMonthRecord {
  month: number;
  filename: string;
  buffer: Uint8Array;
  fileHash: string;
  sheetName?: string;
  confirmedMonth: number;
  monthSource: MonthInferenceSource;
  sourceEmployeeName: string;
  sourceYear: number;
  yearSource?: YearInferenceSource;
  targetMonth?: number;
  lastModified?: number;
}

export interface PersistedPartitionSourcesRecord {
  schemaVersion: 2;
  accountScope: string;
  yearKey: YearKey;
  year: SummaryYear;
  sourceEmployeeName: string;
  filesByMonth: Partial<Record<number, PersistedSourceMonthRecord>>;
  sourceManifestHash: string | null;
  updatedAt: number;
}

export interface PersistedPartitionStateRecord {
  schemaVersion: 2;
  accountScope: string;
  dbInstanceId: string;
  yearKey: YearKey;
  year: SummaryYear;
  state: YearSessionState;
  sessionEpoch: number;
  revision: number;
  documentRevision: number;
  optionsRevision: number;
  sourceManifestHash: string | null;
  hasRawSources: boolean;
  needsEngineRebuild?: boolean;
  engineVersion: string;
  templateVersion: string;
  generatedDate: string;
  updatedAt: number;
  // User state
  label: string;
  employeeName: string;
  meta: UserMetaSupplement;
  selectedOptions: Record<string, string>;
  confirmedArbitrations: Record<string, string>;
  userDisambigPatches: LlmDisambiguationPatch[];
  cannotLinkPairs: string[];
  entityPartition?: EntityPartitionState | null;
  quickSelections: QuickPresetSelections;
  docFieldOverrides: Record<string, string | undefined>;
  segmentOverrides: Record<string, PersistedSegmentOverride>;
  orphanedDrafts: OrphanedDraftReference[];
  finalizedDocument?: FinalizedDocument | null;
  pptOptions: PptDisplayOptions;
  // Transitional/legacy cached fields
  seedReports: MonthlyReportParsed[];
  bundle: IngestionBundle | null;
  baseDisambiguation: DisambiguationResult | null;
  disambiguation: DisambiguationResult | null;
  llmDisambigPatch: LlmDisambiguationPatch | null;
  llmSynthPatch: LlmSynthesisPatch | null;
  ledger: CanonicalAnnualLedger | null;
}

export interface PersistedAccountMetaRecord {
  id: 'account_meta';
  schemaVersion: 2;
  accountScope: string;
  dbInstanceId: string;
  selectedYear: SummaryYear;
  migrationByYear: Partial<Record<YearKey, 'migrated' | 'corrupted'>>;
  quarantinedLegacyKeys: string[];
  engineVersion: string;
  updatedAt: number;
}

export interface LoadedYearPartitionV2 {
  state: PersistedPartitionStateRecord;
  sources: PersistedPartitionSourcesRecord | null;
}

export type AccountStoreErrorStatus =
  | 'upgrade_blocked'
  | 'unsupported_version'
  | 'tampered_account'
  | 'storage_unavailable'
  | 'read_failed';

export type AccountStoreLoadResult =
  | {
      status: 'ok';
      isEmpty: boolean;
      meta: PersistedAccountMetaRecord;
      partitions: Partial<Record<YearKey, LoadedYearPartitionV2>>;
    }
  | {
      status: AccountStoreErrorStatus;
      reason: string;
    };

export interface YearPartitionLoadOkResult {
  status: 'ok';
  meta: PersistedAccountMetaRecord;
  partition: LoadedYearPartitionV2 | null;
}

export type YearPartitionLoadResult =
  | YearPartitionLoadOkResult
  | {
      status: AccountStoreErrorStatus;
      reason: string;
    };

export interface PartitionSourcesPatchInput {
  sourceEmployeeName: string;
  filesByMonth: Partial<Record<number, PersistedSourceMonthRecord>>;
  sourceManifestHash?: string | null;
}

export type PartitionStatePatchInput = Partial<
  Omit<
    PersistedPartitionStateRecord,
    | 'schemaVersion'
    | 'accountScope'
    | 'dbInstanceId'
    | 'yearKey'
    | 'year'
    | 'sessionEpoch'
    | 'revision'
  >
>;

export interface CommitYearPartitionCasInput {
  accountScope: string;
  yearKey: YearKey;
  expectedDbInstanceId?: string;
  requireExistingDbInstance?: boolean;
  expectedSessionEpoch: number;
  expectedRevision: number;
  statePatch?: PartitionStatePatchInput;
  sourcesPatch?: PartitionSourcesPatchInput | null;
  bumpDocumentRevision?: boolean;
  bumpOptionsRevision?: boolean;
  selectedYear?: SummaryYear;
}

export type CommitYearPartitionFailureReason =
  | 'invalid_input'
  | 'storage_unavailable'
  | 'upgrade_blocked'
  | 'unsupported_version'
  | 'tampered_account'
  | 'db_not_initialized'
  | 'instance_mismatch'
  | 'epoch_mismatch'
  | 'cas_conflict'
  | 'sources_locked'
  | 'manifest_mismatch'
  | 'mode_mismatch'
  | 'recovery_required'
  | 'invalid_transition'
  | 'quota_exceeded'
  | 'tx_aborted';

export type CommitYearPartitionCasResult =
  | {
      ok: true;
      dbInstanceId: string;
      stateRecord: PersistedPartitionStateRecord;
      sourcesRecord: PersistedPartitionSourcesRecord | null;
    }
  | {
      ok: false;
      reason: CommitYearPartitionFailureReason;
      dbInstanceId?: string;
      currentState?: PersistedPartitionStateRecord | null;
    };

export interface ResetYearPartitionCasInput {
  accountScope: string;
  yearKey: YearKey;
  expectedDbInstanceId?: string;
  expectedSessionEpoch?: number;
  requireExistingDbInstance?: boolean;
}

export type ResetYearPartitionCasResult =
  | {
      ok: true;
      dbInstanceId: string;
      stateRecord: PersistedPartitionStateRecord;
    }
  | {
      ok: false;
      reason: CommitYearPartitionFailureReason;
      dbInstanceId?: string;
      currentState?: PersistedPartitionStateRecord | null;
    };

export type UpdateSelectedYearMetaResult =
  | {
      ok: true;
      dbInstanceId: string;
      meta: PersistedAccountMetaRecord;
    }
  | {
      ok: false;
      reason: CommitYearPartitionFailureReason;
      dbInstanceId?: string;
    };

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
  | { type: 'ACCOUNT_UPDATED'; accountScope: string; updatedAt: number; senderId: string }
  | {
      type: 'PARTITION_UPDATED';
      accountScope: string;
      dbInstanceId: string;
      yearKey: YearKey;
      sessionEpoch: number;
      revision: number;
      documentRevision?: number;
      optionsRevision?: number;
      senderId: string;
    }
  | {
      type: 'PARTITION_RESET';
      accountScope: string;
      dbInstanceId: string;
      yearKey: YearKey;
      sessionEpoch: number;
      revision: 0;
      senderId: string;
    }
  | {
      type: 'YEAR_SELECTED';
      accountScope: string;
      dbInstanceId: string;
      selectedYear: SummaryYear;
      senderId: string;
    };

interface StoredRootRecord {
  id: 'workspace_root';
  payload: PersistedAccountState;
}

const DB_NAME_PREFIX = 'itei_annual_v1_';
const DB_VERSION = ACCOUNT_DB_VERSION;
const STORE_NAME = 'workspace';
const ROOT_RECORD_ID = 'workspace_root';
const PARTITION_SOURCES_STORE = 'partition_sources';
const PARTITION_STATE_STORE = 'partition_state';
const ACCOUNT_META_STORE = 'account_meta';
const ACCOUNT_META_RECORD_ID = 'account_meta';
const SYNC_CHANNEL_NAME = 'itei_annual_account_sync_v1';
const OFFLINE_ACCOUNT_SCOPE = 'local-offline';
const DELETE_BLOCKED_GRACE_MS = 60;
const UPGRADE_BLOCKED_GRACE_MS = 50;

function createUniqueRandomToken(prefix: string): string {
  try {
    const cryptoObj = globalThis.crypto;
    if (cryptoObj && typeof cryptoObj.randomUUID === 'function') {
      return `${prefix}_${cryptoObj.randomUUID()}`;
    }
    if (cryptoObj && typeof cryptoObj.getRandomValues === 'function') {
      const bytes = new Uint8Array(16);
      cryptoObj.getRandomValues(bytes);
      let hex = '';
      for (let i = 0; i < bytes.length; i += 1) {
        hex += bytes[i].toString(16).padStart(2, '0');
      }
      return `${prefix}_${hex}`;
    }
  } catch {
    // Fallback below if crypto access is restricted
  }
  return `${prefix}_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 12)}`;
}

function createTabSenderId(): string {
  return createUniqueRandomToken('tab');
}

export function createDbInstanceId(): string {
  return createUniqueRandomToken('dbi');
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

export function computeBufferContentHash(bytes: Uint8Array): string {
  const lane1 = fnv1a32(bytes, 0x811c9dc5);
  const saltPrefix = encodeUtf8Bytes(`itei_buf_v2:${bytes.byteLength}:`);
  let lane2 = fnv1a32(saltPrefix, 0x050c5d1f);
  for (let i = 0; i < bytes.length; i += 1) {
    lane2 ^= bytes[i];
    lane2 = Math.imul(lane2, 0x01000193) >>> 0;
  }
  return `bf_${bytes.byteLength.toString(36)}_${lane1.toString(16).padStart(8, '0')}${lane2.toString(16).padStart(8, '0')}`;
}

export function computeSourceManifestHash(
  entriesByMonth: Partial<Record<number, SourceMonthManifestEntry>>,
): string {
  if (!entriesByMonth || typeof entriesByMonth !== 'object') {
    return '';
  }
  const monthEntries: Array<[number, SourceMonthManifestEntry]> = [];
  for (const [monthKey, entry] of Object.entries(entriesByMonth)) {
    if (!isSafeRecordKey(monthKey) || !entry || typeof entry !== 'object') continue;
    const monthNum = Number(monthKey);
    if (!Number.isInteger(monthNum) || monthNum < 1 || monthNum > 12) continue;
    monthEntries.push([monthNum, entry]);
  }
  if (monthEntries.length === 0) {
    return '';
  }
  monthEntries.sort((a, b) => a[0] - b[0]);
  const tuples = monthEntries.map(([month, entry]) => [
    month,
    entry.fileHash ?? '',
    entry.confirmedMonth,
    entry.monthSource,
    entry.sourceEmployeeName ?? '',
    entry.sourceYear,
  ]);
  const canonical = JSON.stringify(tuples);
  const bytes = encodeUtf8Bytes(canonical);
  const lane1 = fnv1a32(bytes, 0x811c9dc5);
  const lane2 = fnv1a32(encodeUtf8Bytes(`src_manifest_v2:${canonical}`), 0x050c5d1f);
  return `smh_${monthEntries.length}_${lane1.toString(16).padStart(8, '0')}${lane2.toString(16).padStart(8, '0')}`;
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

function extractYearFromPartitionKey(partKey: string): number | null {
  const canonicalMatch = partKey.match(/^year:(\d{4})$/);
  if (canonicalMatch) return Number(canonicalMatch[1]);
  const suffixMatch = partKey.match(/::(\d{4})$/);
  if (suffixMatch) return Number(suffixMatch[1]);
  const prefixMatch = partKey.match(/^(\d{4})::/);
  if (prefixMatch) return Number(prefixMatch[1]);
  return null;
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

type OpenDatabaseV2Result =
  | { kind: 'opened'; db: IDBDatabase }
  | { kind: 'not_found' }
  | {
      kind: 'upgrade_blocked' | 'unsupported_version' | 'storage_unavailable';
      reason: string;
    };

function safeCloseDb(db: IDBDatabase | null | undefined): void {
  if (!db) return;
  try {
    db.close();
  } catch {
    // Ignore close errors
  }
}

function openAccountDatabaseV2(
  idb: IDBFactory,
  dbName: string,
  options?: { createIfMissing?: boolean },
): Promise<OpenDatabaseV2Result> {
  const createIfMissing = options?.createIfMissing ?? true;
  return new Promise((resolve) => {
    let settled = false;
    let abortedMissing = false;
    let blockedTimer: ReturnType<typeof setTimeout> | null = null;

    const finish = (res: OpenDatabaseV2Result) => {
      if (blockedTimer !== null) {
        clearTimeout(blockedTimer);
        blockedTimer = null;
      }
      if (settled) {
        if (res.kind === 'opened') {
          safeCloseDb(res.db);
        }
        return;
      }
      settled = true;
      resolve(res);
    };

    try {
      const openReq = idb.open(dbName, DB_VERSION);
      openReq.onupgradeneeded = (ev) => {
        try {
          const oldVersion =
            ev && typeof (ev as IDBVersionChangeEvent).oldVersion === 'number'
              ? (ev as IDBVersionChangeEvent).oldVersion
              : 0;
          if (!createIfMissing && oldVersion === 0) {
            abortedMissing = true;
            openReq.transaction?.abort();
            return;
          }
          const db = openReq.result;
          if (!db) return;
          if (!db.objectStoreNames.contains(PARTITION_SOURCES_STORE)) {
            db.createObjectStore(PARTITION_SOURCES_STORE, { keyPath: 'yearKey' });
          }
          if (!db.objectStoreNames.contains(PARTITION_STATE_STORE)) {
            db.createObjectStore(PARTITION_STATE_STORE, { keyPath: 'yearKey' });
          }
          if (!db.objectStoreNames.contains(ACCOUNT_META_STORE)) {
            db.createObjectStore(ACCOUNT_META_STORE, { keyPath: 'id' });
          }
          if (!db.objectStoreNames.contains(STORE_NAME)) {
            db.createObjectStore(STORE_NAME, { keyPath: 'id' });
          }
        } catch {
          // Handled by subsequent error or store check
        }
      };
      openReq.onsuccess = () => {
        const db = openReq.result;
        if (!db) {
          finish({ kind: 'storage_unavailable', reason: '无法打开本地账号数据库句柄' });
          return;
        }
        try {
          db.onversionchange = () => {
            safeCloseDb(db);
          };
        } catch {
          // Ignore if mock database marks onversionchange read-only
        }
        finish({ kind: 'opened', db });
      };
      openReq.onerror = () => {
        if (abortedMissing) {
          finish({ kind: 'not_found' });
          return;
        }
        const errName = openReq.error?.name ?? '';
        if (errName === 'VersionError') {
          finish({
            kind: 'unsupported_version',
            reason: '本地账号数据库版本高于当前页面支持版本，已拒绝写入以保护数据',
          });
          return;
        }
        finish({
          kind: 'storage_unavailable',
          reason: '浏览器本地存储不可用或访问受限',
        });
      };
      openReq.onblocked = () => {
        if (blockedTimer === null) {
          blockedTimer = setTimeout(() => {
            finish({
              kind: 'upgrade_blocked',
              reason: '数据库升级被其他打开的旧版标签页阻塞，请关闭或刷新其他标签页后重试',
            });
          }, UPGRADE_BLOCKED_GRACE_MS);
        }
      };
    } catch (err) {
      const errName = err instanceof Error ? err.name : '';
      if (errName === 'VersionError') {
        finish({
          kind: 'unsupported_version',
          reason: '本地账号数据库版本高于当前页面支持版本',
        });
        return;
      }
      finish({
        kind: 'storage_unavailable',
        reason: '浏览器本地存储不可用或被安全策略阻止',
      });
    }
  });
}

function formatGeneratedDate(timestampMs: number): string {
  const d = new Date(Number.isFinite(timestampMs) ? timestampMs : Date.now());
  const yyyy = d.getFullYear();
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const dd = String(d.getDate()).padStart(2, '0');
  return `${yyyy}-${mm}-${dd}`;
}

export function createEmptyPartitionStateRecord(params: {
  accountScope: string;
  dbInstanceId: string;
  year: SummaryYear;
  sessionEpoch?: number;
  now?: number;
  generatedDate?: string;
}): PersistedPartitionStateRecord {
  const now = params.now ?? Date.now();
  const yk = yearKey(params.year);
  return {
    schemaVersion: ACCOUNT_SCHEMA_VERSION,
    accountScope: params.accountScope,
    dbInstanceId: params.dbInstanceId,
    yearKey: yk,
    year: params.year,
    state: { status: 'uploading' },
    sessionEpoch: params.sessionEpoch ?? 0,
    revision: 0,
    documentRevision: 0,
    optionsRevision: 0,
    sourceManifestHash: null,
    hasRawSources: true,
    needsEngineRebuild: false,
    engineVersion: DEFAULT_ENGINE_VERSION,
    templateVersion: DEFAULT_TEMPLATE_VERSION,
    generatedDate: params.generatedDate ?? formatGeneratedDate(now),
    updatedAt: now,
    label: `${params.year} 年度`,
    employeeName: '',
    meta: {
      year: params.year,
      employeeName: '',
      department: '',
      jobTitle: '',
    },
    selectedOptions: {},
    confirmedArbitrations: {},
    userDisambigPatches: [],
    cannotLinkPairs: [],
    entityPartition: null,
    quickSelections: createDefaultQuickPresetSelections(),
    docFieldOverrides: {},
    segmentOverrides: {},
    orphanedDrafts: [],
    finalizedDocument: null,
    pptOptions: createDefaultPptDisplayOptions(),
    seedReports: [],
    bundle: null,
    baseDisambiguation: null,
    disambiguation: null,
    llmDisambigPatch: null,
    llmSynthPatch: null,
    ledger: null,
  };
}

function computeLegacyFallbackManifestHash(
  year: SummaryYear,
  employeeName: string,
  seedReports: MonthlyReportParsed[],
  ledger: CanonicalAnnualLedger | null,
): string {
  const reportSig = [...seedReports]
    .sort((a, b) => a.month - b.month)
    .map((r) => [r.month, r.filename ?? '', r.fileHash ?? '', r.reportedTotalDays ?? 0]);
  const ledgerSig = ledger
    ? [ledger.coveredMonths ?? [], ledger.totalAnnualDays ?? 0, (ledger.projects ?? []).length]
    : null;
  const canonical = JSON.stringify(['legacy_no_raw_v1', year, employeeName, reportSig, ledgerSig]);
  const bytes = encodeUtf8Bytes(canonical);
  const lane1 = fnv1a32(bytes, 0x811c9dc5);
  const lane2 = fnv1a32(encodeUtf8Bytes(`legacy_manifest_v2:${canonical}`), 0x050c5d1f);
  return `smh_legacy_${lane1.toString(16).padStart(8, '0')}${lane2.toString(16).padStart(8, '0')}`;
}

interface LegacyCandidateEntry {
  rawKey: string;
  rawVal: unknown;
  year: SummaryYear;
  explicitFrozen: boolean;
  isActive: boolean;
  updatedAt: number;
  isCanonical: boolean;
  forcedCorruptionReason?: string;
}

function shouldPreferLegacyCandidate(
  existing: LegacyCandidateEntry,
  candidate: LegacyCandidateEntry,
): boolean {
  if (candidate.explicitFrozen !== existing.explicitFrozen) {
    return candidate.explicitFrozen;
  }
  if (candidate.isActive !== existing.isActive) {
    return candidate.isActive;
  }
  if (candidate.updatedAt !== existing.updatedAt) {
    return candidate.updatedAt > existing.updatedAt;
  }
  return candidate.isCanonical && !existing.isCanonical;
}

function sanitizeStringMap(raw: unknown): Record<string, string> {
  const out: Record<string, string> = {};
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return out;
  for (const [k, v] of Object.entries(raw as Record<string, unknown>)) {
    if (!isSafeRecordKey(k) || typeof v !== 'string') continue;
    out[k] = v;
  }
  return out;
}

function sanitizeOptionalStringMap(raw: unknown): Record<string, string | undefined> {
  const out: Record<string, string | undefined> = {};
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return out;
  for (const [k, v] of Object.entries(raw as Record<string, unknown>)) {
    if (!isSafeRecordKey(k)) continue;
    if (typeof v === 'string' || v === undefined) {
      out[k] = v;
    }
  }
  return out;
}

function sanitizeSegmentOverridesMap(raw: unknown): Record<string, PersistedSegmentOverride> {
  const out: Record<string, PersistedSegmentOverride> = {};
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return out;
  for (const [k, v] of Object.entries(raw as Record<string, unknown>)) {
    if (!isSafeRecordKey(k) || !v || typeof v !== 'object' || Array.isArray(v)) continue;
    out[k] = { ...(v as PersistedSegmentOverride) };
  }
  return out;
}

function buildMigratedYearRecords(params: {
  accountScope: string;
  dbInstanceId: string;
  year: SummaryYear;
  winner: LegacyCandidateEntry;
  hasEnteredWorkbench: boolean;
}): {
  outcome: 'migrated' | 'corrupted';
  stateRecord: PersistedPartitionStateRecord;
  sourcesRecord: PersistedPartitionSourcesRecord | null;
} {
  const { accountScope, dbInstanceId, year, winner, hasEnteredWorkbench } = params;
  const yk = yearKey(year);
  const now = winner.updatedAt > 0 ? winner.updatedAt : Date.now();

  if (
    winner.forcedCorruptionReason ||
    !winner.rawVal ||
    typeof winner.rawVal !== 'object' ||
    Array.isArray(winner.rawVal)
  ) {
    const base = createEmptyPartitionStateRecord({
      accountScope,
      dbInstanceId,
      year,
      now,
    });
    return {
      outcome: 'corrupted',
      stateRecord: {
        ...base,
        state: {
          status: 'recoveryRequired',
          previousMode: 'advanced',
          reason: winner.forcedCorruptionReason ?? '旧版年度分区记录结构损坏',
        },
        hasRawSources: false,
      },
      sourcesRecord: null,
    };
  }

  const rec = winner.rawVal as Partial<PersistedPartitionRecord> & Record<string, unknown>;
  let corruptionReason: string | null = null;

  if (
    rec.bundle != null &&
    (typeof rec.bundle !== 'object' ||
      Array.isArray(rec.bundle) ||
      (typeof (rec.bundle as IngestionBundle).year === 'number' &&
        (rec.bundle as IngestionBundle).year !== year))
  ) {
    corruptionReason = '旧版年度解析包与目标年份不一致或已损坏';
  }
  if (rec.ledger != null && (typeof rec.ledger !== 'object' || Array.isArray(rec.ledger))) {
    corruptionReason = '旧版年度台账快照结构损坏';
  }
  if (
    rec.filesByMonth != null &&
    (typeof rec.filesByMonth !== 'object' || Array.isArray(rec.filesByMonth))
  ) {
    corruptionReason = '旧版月份文件映射结构损坏';
  }

  const employeeName =
    typeof rec.employeeName === 'string'
      ? rec.employeeName
      : typeof rec.meta?.employeeName === 'string'
        ? rec.meta.employeeName
        : '';
  const label =
    typeof rec.label === 'string' && rec.label.trim().length > 0
      ? rec.label
      : employeeName
        ? `${employeeName} · ${year} 年度`
        : `${year} 年度`;

  const seedReports: MonthlyReportParsed[] = Array.isArray(rec.seedReports)
    ? rec.seedReports.filter((r): r is MonthlyReportParsed => Boolean(r && typeof r === 'object'))
    : [];
  const bundle: IngestionBundle | null =
    rec.bundle && typeof rec.bundle === 'object' && !Array.isArray(rec.bundle)
      ? (rec.bundle as IngestionBundle)
      : null;
  const reportByMonth = new Map<number, MonthlyReportParsed>();
  for (const r of bundle?.reports ?? seedReports) {
    if (r && typeof r === 'object' && Number.isInteger(r.month)) {
      reportByMonth.set(r.month, r);
    }
  }

  const v2FilesByMonth: Partial<Record<number, PersistedSourceMonthRecord>> = {};
  if (!corruptionReason && rec.filesByMonth && typeof rec.filesByMonth === 'object') {
    for (const [mKey, fVal] of Object.entries(rec.filesByMonth as Record<string, unknown>)) {
      if (!isSafeRecordKey(mKey)) continue;
      const monthNum = Number(mKey);
      if (!Number.isInteger(monthNum) || monthNum < 1 || monthNum > 12) {
        corruptionReason = `旧版月份槽位键异常 (${mKey})`;
        break;
      }
      if (!fVal || typeof fVal !== 'object' || Array.isArray(fVal)) {
        corruptionReason = `旧版 ${monthNum} 月文件记录损坏`;
        break;
      }
      const typedFile = fVal as MonthlyFileInput & {
        fileHash?: string;
        sheetName?: string;
        monthSource?: MonthInferenceSource;
        yearSource?: YearInferenceSource;
        sourceEmployeeName?: string;
        sourceYear?: number;
      };
      const rawBuf = (typedFile as { buffer?: unknown }).buffer;
      const bytes = toUint8Array(rawBuf);
      if (rawBuf != null && bytes === null) {
        corruptionReason = `旧版 ${monthNum} 月二进制字节损坏`;
        break;
      }
      if (!bytes || bytes.byteLength === 0) {
        continue;
      }
      const confirmedMonth =
        typeof typedFile.targetMonth === 'number' &&
        Number.isInteger(typedFile.targetMonth) &&
        typedFile.targetMonth >= 1 &&
        typedFile.targetMonth <= 12
          ? typedFile.targetMonth
          : monthNum;
      const matchedReport = reportByMonth.get(monthNum);
      const fileHash =
        typeof typedFile.fileHash === 'string' && typedFile.fileHash.length > 0
          ? typedFile.fileHash
          : typeof matchedReport?.fileHash === 'string' && matchedReport.fileHash.length > 0
            ? matchedReport.fileHash
            : computeBufferContentHash(bytes);
      const monthSource: MonthInferenceSource =
        typedFile.monthSource ??
        matchedReport?.monthSource ??
        (typedFile.targetMonth !== undefined ? 'slot' : 'fallback');
      const sourceEmp =
        typedFile.sourceEmployeeName ?? matchedReport?.employeeName ?? employeeName;
      const sourceYear =
        typeof typedFile.sourceYear === 'number' && Number.isInteger(typedFile.sourceYear)
          ? typedFile.sourceYear
          : typeof matchedReport?.yearHint === 'number' && Number.isInteger(matchedReport.yearHint)
            ? matchedReport.yearHint
            : year;

      v2FilesByMonth[monthNum] = {
        month: monthNum,
        filename: typeof typedFile.filename === 'string' ? typedFile.filename : `${year}-${String(monthNum).padStart(2, '0')}.xlsx`,
        buffer: bytes,
        fileHash,
        ...(typedFile.sheetName ? { sheetName: typedFile.sheetName } : {}),
        confirmedMonth,
        monthSource,
        sourceEmployeeName: sourceEmp,
        sourceYear,
        ...(typedFile.yearSource ?? matchedReport?.yearSource
          ? { yearSource: typedFile.yearSource ?? matchedReport?.yearSource }
          : {}),
        targetMonth: confirmedMonth,
        ...(typeof typedFile.lastModified === 'number'
          ? { lastModified: typedFile.lastModified }
          : {}),
      };
    }
  }

  const isFrozen =
    rec.isFrozen !== undefined
      ? Boolean(rec.isFrozen)
      : Boolean(winner.isActive && hasEnteredWorkbench);

  const validFileCount = Object.keys(v2FilesByMonth).length;
  const cleanLedger: CanonicalAnnualLedger | null =
    !corruptionReason && rec.ledger && typeof rec.ledger === 'object' && !Array.isArray(rec.ledger)
      ? (() => {
          const l = rec.ledger as CanonicalAnnualLedger;
          if (!l.meta || typeof l.meta !== 'object') return l;
          const lm = { ...l.meta, attachments: undefined };
          delete lm.attachments;
          return { ...l, meta: lm };
        })()
      : null;

  if (!corruptionReason && isFrozen && validFileCount === 0 && cleanLedger === null && seedReports.length === 0) {
    corruptionReason = '旧版已锁定分区既无原始月报字节也无有效台账快照';
  }

  const cleanMeta: UserMetaSupplement =
    rec.meta && typeof rec.meta === 'object' && !Array.isArray(rec.meta)
      ? {
          ...(rec.meta as UserMetaSupplement),
          year,
          employeeName:
            typeof rec.meta.employeeName === 'string' ? rec.meta.employeeName : employeeName,
          department: typeof rec.meta.department === 'string' ? rec.meta.department : '',
          jobTitle: typeof rec.meta.jobTitle === 'string' ? rec.meta.jobTitle : '',
          attachments: undefined,
        }
      : {
          year,
          employeeName,
          department: '',
          jobTitle: '',
        };
  delete cleanMeta.attachments;
  delete (cleanMeta as unknown as Record<string, unknown>).horizontalContractCount;
  delete (cleanMeta as unknown as Record<string, unknown>).horizontalRevenueWan;

  const computedManifestHash =
    validFileCount > 0 ? computeManifestHashFromSourcesRecord(v2FilesByMonth) : '';

  const sourcesRecord: PersistedPartitionSourcesRecord | null =
    !corruptionReason && validFileCount > 0
      ? {
          schemaVersion: ACCOUNT_SCHEMA_VERSION,
          accountScope,
          yearKey: yk,
          year,
          sourceEmployeeName: employeeName,
          filesByMonth: v2FilesByMonth,
          sourceManifestHash: computedManifestHash || null,
          updatedAt: now,
        }
      : null;

  const baseRecord = createEmptyPartitionStateRecord({
    accountScope,
    dbInstanceId,
    year,
    now,
  });

  const sharedUserFields = {
    label,
    employeeName,
    meta: cleanMeta,
    selectedOptions: sanitizeStringMap(rec.selectedOptions),
    confirmedArbitrations: sanitizeConfirmedArbitrations(rec.confirmedArbitrations),
    userDisambigPatches: Array.isArray(rec.userDisambigPatches) ? rec.userDisambigPatches : [],
    docFieldOverrides: sanitizeOptionalStringMap(rec.docFieldOverrides),
    segmentOverrides: sanitizeSegmentOverridesMap(rec.segmentOverrides),
    seedReports,
    bundle,
    baseDisambiguation:
      rec.baseDisambiguation && typeof rec.baseDisambiguation === 'object'
        ? (rec.baseDisambiguation as DisambiguationResult)
        : null,
    disambiguation:
      rec.disambiguation && typeof rec.disambiguation === 'object'
        ? (rec.disambiguation as DisambiguationResult)
        : null,
    llmDisambigPatch:
      rec.llmDisambigPatch && typeof rec.llmDisambigPatch === 'object'
        ? (rec.llmDisambigPatch as LlmDisambiguationPatch)
        : null,
    llmSynthPatch:
      rec.llmSynthPatch && typeof rec.llmSynthPatch === 'object'
        ? (rec.llmSynthPatch as LlmSynthesisPatch)
        : null,
    ledger: cleanLedger,
  };

  if (corruptionReason) {
    return {
      outcome: 'corrupted',
      stateRecord: {
        ...baseRecord,
        ...sharedUserFields,
        state: {
          status: 'recoveryRequired',
          previousMode: 'advanced',
          reason: corruptionReason,
        },
        hasRawSources: false,
        sourceManifestHash: null,
      },
      sourcesRecord: null,
    };
  }

  if (isFrozen) {
    const hasRawSources = validFileCount > 0;
    const effectiveManifestHash = hasRawSources
      ? computedManifestHash
      : computeLegacyFallbackManifestHash(year, employeeName, seedReports, cleanLedger);
    return {
      outcome: 'migrated',
      stateRecord: {
        ...baseRecord,
        ...sharedUserFields,
        state: { status: 'advancedLocked', step: 3 },
        revision: 1,
        documentRevision: 1,
        optionsRevision: 0,
        hasRawSources,
        needsEngineRebuild: true,
        sourceManifestHash: effectiveManifestHash,
      },
      sourcesRecord,
    };
  }

  return {
    outcome: 'migrated',
    stateRecord: {
      ...baseRecord,
      ...sharedUserFields,
      state: { status: 'uploading' },
      revision: validFileCount > 0 ? 1 : 0,
      documentRevision: 0,
      optionsRevision: 0,
      hasRawSources: true,
      needsEngineRebuild: false,
      sourceManifestHash: null,
    },
    sourcesRecord,
  };
}

async function migrateLegacyWorkspaceRootIfPresent(params: {
  idb: IDBFactory;
  dbName: string;
  accountScope: string;
  rawLegacyRoot: unknown;
  existingMeta: PersistedAccountMetaRecord | null;
}): Promise<{ ok: true } | { ok: false; status: AccountStoreErrorStatus; reason: string }> {
  const { idb, dbName, accountScope, rawLegacyRoot, existingMeta } = params;
  if (!rawLegacyRoot || typeof rawLegacyRoot !== 'object') {
    return { ok: false, status: 'read_failed', reason: '旧版根记录结构损坏' };
  }
  const payload = (rawLegacyRoot as { payload?: unknown }).payload;
  if (!payload || typeof payload !== 'object' || Array.isArray(payload)) {
    return { ok: false, status: 'read_failed', reason: '旧版根记录载荷损坏' };
  }
  const legacyState = payload as Partial<PersistedAccountState> & Record<string, unknown>;
  if (legacyState.accountScope !== accountScope) {
    return { ok: false, status: 'tampered_account', reason: '旧版缓存账号作用域不匹配' };
  }
  if (legacyState.schemaVersion !== 1) {
    return { ok: false, status: 'unsupported_version', reason: '旧版缓存版本号不受支持' };
  }
  if (
    !legacyState.partitionsByKey ||
    typeof legacyState.partitionsByKey !== 'object' ||
    Array.isArray(legacyState.partitionsByKey)
  ) {
    return { ok: false, status: 'read_failed', reason: '旧版分区映射结构损坏' };
  }

  const rawPartitionsMap = legacyState.partitionsByKey as Record<string, unknown>;
  const activeKey =
    typeof legacyState.activePartitionKey === 'string' ? legacyState.activePartitionKey : null;
  const hasEnteredWorkbench = Boolean(legacyState.hasEnteredWorkbench);

  const winnersByYear = new Map<SummaryYear, LegacyCandidateEntry>();
  const rawKeysByYear = new Map<SummaryYear, string[]>();
  const quarantinedKeys: string[] = [];

  for (const [rawKey, rawVal] of Object.entries(rawPartitionsMap)) {
    if (!isSafeRecordKey(rawKey)) continue;
    const keyYear = extractYearFromPartitionKey(rawKey);

    if (!rawVal || typeof rawVal !== 'object' || Array.isArray(rawVal)) {
      if (keyYear !== null && isValidSummaryYear(keyYear)) {
        const list = rawKeysByYear.get(keyYear) ?? [];
        list.push(rawKey);
        rawKeysByYear.set(keyYear, list);
        const entry: LegacyCandidateEntry = {
          rawKey,
          rawVal,
          year: keyYear,
          explicitFrozen: false,
          isActive: activeKey === rawKey,
          updatedAt: 0,
          isCanonical: rawKey === yearKey(keyYear),
          forcedCorruptionReason: '旧版年度分区记录不是有效对象',
        };
        const prev = winnersByYear.get(keyYear);
        if (!prev || shouldPreferLegacyCandidate(prev, entry)) {
          winnersByYear.set(keyYear, entry);
        }
      } else {
        quarantinedKeys.push(rawKey);
      }
      continue;
    }

    const objVal = rawVal as Record<string, unknown>;
    const recYear = objVal.year;
    const hasRecYear = recYear !== undefined && recYear !== null;

    if (keyYear !== null && hasRecYear && recYear !== keyYear) {
      if (isValidSummaryYear(keyYear)) {
        const list = rawKeysByYear.get(keyYear) ?? [];
        list.push(rawKey);
        rawKeysByYear.set(keyYear, list);
        const entry: LegacyCandidateEntry = {
          rawKey,
          rawVal,
          year: keyYear,
          explicitFrozen: false,
          isActive: activeKey === rawKey,
          updatedAt:
            typeof objVal.updatedAt === 'number' && Number.isFinite(objVal.updatedAt)
              ? objVal.updatedAt
              : 0,
          isCanonical: rawKey === yearKey(keyYear),
          forcedCorruptionReason: '旧版分区键年份与内部记录年份冲突',
        };
        const prev = winnersByYear.get(keyYear);
        if (!prev || shouldPreferLegacyCandidate(prev, entry)) {
          winnersByYear.set(keyYear, entry);
        }
      } else {
        quarantinedKeys.push(rawKey);
      }
      continue;
    }

    const resolvedYr = keyYear !== null ? keyYear : recYear;
    if (!isValidSummaryYear(resolvedYr)) {
      quarantinedKeys.push(rawKey);
      continue;
    }

    const list = rawKeysByYear.get(resolvedYr) ?? [];
    list.push(rawKey);
    rawKeysByYear.set(resolvedYr, list);

    const entry: LegacyCandidateEntry = {
      rawKey,
      rawVal,
      year: resolvedYr,
      explicitFrozen: objVal.isFrozen !== undefined && Boolean(objVal.isFrozen) === true,
      isActive: activeKey === rawKey,
      updatedAt:
        typeof objVal.updatedAt === 'number' && Number.isFinite(objVal.updatedAt)
          ? objVal.updatedAt
          : 0,
      isCanonical: rawKey === yearKey(resolvedYr),
    };
    const prev = winnersByYear.get(resolvedYr);
    if (!prev || shouldPreferLegacyCandidate(prev, entry)) {
      winnersByYear.set(resolvedYr, entry);
    }
  }

  // Determine initial selectedYear for fresh account_meta
  let inferredSelectedYear: SummaryYear = 2026;
  if (isValidSummaryYear(legacyState.selectedYear)) {
    inferredSelectedYear = legacyState.selectedYear;
  } else if (activeKey) {
    const activeKeyYr = extractYearFromPartitionKey(activeKey);
    if (isValidSummaryYear(activeKeyYr)) {
      inferredSelectedYear = activeKeyYr;
    } else {
      const activeObj = rawPartitionsMap[activeKey];
      const activeObjYr =
        activeObj && typeof activeObj === 'object'
          ? (activeObj as { year?: unknown }).year
          : undefined;
      if (isValidSummaryYear(activeObjYr)) {
        inferredSelectedYear = activeObjYr;
      }
    }
  }

  const fallbackDbInstanceId = existingMeta?.dbInstanceId || createDbInstanceId();

  // Execute one independent readwrite transaction per discovered valid year
  for (const yr of SUMMARY_YEARS) {
    const winner = winnersByYear.get(yr);
    const keysForYear = rawKeysByYear.get(yr);
    if (!winner || !keysForYear || keysForYear.length === 0) continue;

    const prepared = buildMigratedYearRecords({
      accountScope,
      dbInstanceId: fallbackDbInstanceId,
      year: yr,
      winner,
      hasEnteredWorkbench,
    });
    const yk = yearKey(yr);

    const openRes = await openAccountDatabaseV2(idb, dbName, { createIfMissing: true });
    if (openRes.kind !== 'opened') {
      return {
        ok: false,
        status: openRes.kind === 'not_found' ? 'read_failed' : openRes.kind,
        reason: openRes.kind === 'not_found' ? '迁移期间打开数据库失败' : openRes.reason,
      };
    }
    const db = openRes.db;
    const txOk = await new Promise<boolean>((resolve) => {
      let settled = false;
      const finish = (ok: boolean) => {
        safeCloseDb(db);
        if (settled) return;
        settled = true;
        resolve(ok);
      };

      try {
        const tx = db.transaction(
          [STORE_NAME, PARTITION_SOURCES_STORE, PARTITION_STATE_STORE, ACCOUNT_META_STORE],
          'readwrite',
        );
        tx.oncomplete = () => finish(true);
        tx.onerror = () => finish(false);
        tx.onabort = () => finish(false);

        const metaStore = tx.objectStore(ACCOUNT_META_STORE);
        const stateStore = tx.objectStore(PARTITION_STATE_STORE);
        const sourcesStore = tx.objectStore(PARTITION_SOURCES_STORE);
        const legacyStore = tx.objectStore(STORE_NAME);

        let gotMeta = false;
        let gotState = false;
        let gotRoot = false;
        let currentMeta: PersistedAccountMetaRecord | undefined;
        let currentState: PersistedPartitionStateRecord | undefined;
        let currentRoot: StoredRootRecord | undefined;

        const maybeApply = () => {
          if (!gotMeta || !gotState || !gotRoot) return;
          const activeMeta: PersistedAccountMetaRecord =
            currentMeta &&
            typeof currentMeta === 'object' &&
            currentMeta.accountScope === accountScope &&
            currentMeta.schemaVersion === ACCOUNT_SCHEMA_VERSION
              ? {
                  ...currentMeta,
                  migrationByYear: { ...(currentMeta.migrationByYear ?? {}) },
                  quarantinedLegacyKeys: [...(currentMeta.quarantinedLegacyKeys ?? [])],
                }
              : createFreshAccountMetaRecord(
                  accountScope,
                  fallbackDbInstanceId,
                  inferredSelectedYear,
                );

          const alreadyMigratedOrReset =
            activeMeta.migrationByYear[yk] !== undefined ||
            (currentState !== undefined && typeof currentState === 'object');

          if (!alreadyMigratedOrReset) {
            stateStore.put({
              ...prepared.stateRecord,
              dbInstanceId: activeMeta.dbInstanceId,
            });
            if (prepared.sourcesRecord) {
              sourcesStore.put(prepared.sourcesRecord);
            } else {
              sourcesStore.delete(yk);
            }
            activeMeta.migrationByYear[yk] = prepared.outcome;
          } else if (activeMeta.migrationByYear[yk] === undefined) {
            activeMeta.migrationByYear[yk] = 'migrated';
          }

          const legacyTs =
            typeof legacyState.updatedAt === 'number' && Number.isFinite(legacyState.updatedAt)
              ? legacyState.updatedAt
              : Date.now();
          activeMeta.updatedAt = legacyTs;
          metaStore.put(activeMeta);

          if (currentRoot && currentRoot.payload && currentRoot.payload.partitionsByKey) {
            const nextPartitions = { ...currentRoot.payload.partitionsByKey };
            for (const k of keysForYear) {
              delete nextPartitions[k];
            }
            if (Object.keys(nextPartitions).length === 0) {
              legacyStore.delete(ROOT_RECORD_ID);
            } else {
              legacyStore.put({
                ...currentRoot,
                payload: {
                  ...currentRoot.payload,
                  partitionsByKey: nextPartitions,
                },
              });
            }
          }
        };

        const mReq = metaStore.get(ACCOUNT_META_RECORD_ID);
        mReq.onsuccess = () => {
          gotMeta = true;
          currentMeta = mReq.result as PersistedAccountMetaRecord | undefined;
          maybeApply();
        };
        const sReq = stateStore.get(yk);
        sReq.onsuccess = () => {
          gotState = true;
          currentState = sReq.result as PersistedPartitionStateRecord | undefined;
          maybeApply();
        };
        const rReq = legacyStore.get(ROOT_RECORD_ID);
        rReq.onsuccess = () => {
          gotRoot = true;
          currentRoot = rReq.result as StoredRootRecord | undefined;
          maybeApply();
        };
      } catch {
        finish(false);
      }
    });

    if (!txOk) {
      return { ok: false, status: 'storage_unavailable', reason: `迁移 ${yk} 分区写入失败` };
    }
  }

  // Final cleanup transaction for quarantined keys or empty workspace_root
  const cleanupOpen = await openAccountDatabaseV2(idb, dbName, { createIfMissing: true });
  if (cleanupOpen.kind !== 'opened') {
    return {
      ok: false,
      status: cleanupOpen.kind === 'not_found' ? 'read_failed' : cleanupOpen.kind,
      reason: cleanupOpen.kind === 'not_found' ? '清理旧版根记录失败' : cleanupOpen.reason,
    };
  }
  const cleanDb = cleanupOpen.db;
  const cleanOk = await new Promise<boolean>((resolve) => {
    let settled = false;
    const finish = (ok: boolean) => {
      safeCloseDb(cleanDb);
      if (settled) return;
      settled = true;
      resolve(ok);
    };
    try {
      const tx = cleanDb.transaction([STORE_NAME, ACCOUNT_META_STORE], 'readwrite');
      tx.oncomplete = () => finish(true);
      tx.onerror = () => finish(false);
      tx.onabort = () => finish(false);

      const metaStore = tx.objectStore(ACCOUNT_META_STORE);
      const legacyStore = tx.objectStore(STORE_NAME);

      let gotMeta = false;
      let gotRoot = false;
      let currentMeta: PersistedAccountMetaRecord | undefined;
      let currentRoot: StoredRootRecord | undefined;

      const maybeFinishCleanup = () => {
        if (!gotMeta || !gotRoot) return;
        const activeMeta: PersistedAccountMetaRecord =
          currentMeta &&
          typeof currentMeta === 'object' &&
          currentMeta.accountScope === accountScope &&
          currentMeta.schemaVersion === ACCOUNT_SCHEMA_VERSION
            ? {
                ...currentMeta,
                quarantinedLegacyKeys: [...(currentMeta.quarantinedLegacyKeys ?? [])],
              }
            : createFreshAccountMetaRecord(
                accountScope,
                fallbackDbInstanceId,
                inferredSelectedYear,
              );

        const qSet = new Set(activeMeta.quarantinedLegacyKeys);
        for (const qk of quarantinedKeys) {
          qSet.add(qk);
        }
        activeMeta.quarantinedLegacyKeys = Array.from(qSet);
        const legacyTs =
          typeof legacyState.updatedAt === 'number' && Number.isFinite(legacyState.updatedAt)
            ? legacyState.updatedAt
            : Date.now();
        activeMeta.updatedAt = legacyTs;
        metaStore.put(activeMeta);

        if (currentRoot && currentRoot.payload && currentRoot.payload.partitionsByKey) {
          const nextPartitions = { ...currentRoot.payload.partitionsByKey };
          for (const qk of quarantinedKeys) {
            delete nextPartitions[qk];
          }
          if (Object.keys(nextPartitions).length === 0) {
            legacyStore.delete(ROOT_RECORD_ID);
          } else {
            legacyStore.put({
              ...currentRoot,
              payload: {
                ...currentRoot.payload,
                partitionsByKey: nextPartitions,
              },
            });
          }
        } else if (currentRoot) {
          legacyStore.delete(ROOT_RECORD_ID);
        }
      };

      const mReq = metaStore.get(ACCOUNT_META_RECORD_ID);
      mReq.onsuccess = () => {
        gotMeta = true;
        currentMeta = mReq.result as PersistedAccountMetaRecord | undefined;
        maybeFinishCleanup();
      };
      const rReq = legacyStore.get(ROOT_RECORD_ID);
      rReq.onsuccess = () => {
        gotRoot = true;
        currentRoot = rReq.result as StoredRootRecord | undefined;
        maybeFinishCleanup();
      };
    } catch {
      finish(false);
    }
  });

  if (!cleanOk) {
    return { ok: false, status: 'storage_unavailable', reason: '清理旧版缓存根记录事务失败' };
  }

  return { ok: true };
}

function createFreshAccountMetaRecord(
  accountScope: string,
  dbInstanceId: string,
  selectedYear: SummaryYear = 2026,
  now = Date.now(),
): PersistedAccountMetaRecord {
  return {
    id: ACCOUNT_META_RECORD_ID,
    schemaVersion: ACCOUNT_SCHEMA_VERSION,
    accountScope,
    dbInstanceId,
    selectedYear,
    migrationByYear: {},
    quarantinedLegacyKeys: [],
    engineVersion: DEFAULT_ENGINE_VERSION,
    updatedAt: now,
  };
}

function getLockedTrackMode(state: YearSessionState): LockedTrackMode | null {
  if (state.status === 'quickLocked' || state.status === 'quickResult') {
    return 'quick';
  }
  if (state.status === 'advancedLocked') {
    return 'advanced';
  }
  if (state.status === 'recoveryRequired') {
    return state.previousMode;
  }
  return null;
}

function isActivelyLockedState(state: YearSessionState): boolean {
  return (
    state.status === 'quickLocked' ||
    state.status === 'quickResult' ||
    state.status === 'advancedLocked'
  );
}

function computeManifestHashFromSourcesRecord(
  filesByMonth: Partial<Record<number, PersistedSourceMonthRecord>> | undefined | null,
): string {
  if (!filesByMonth || typeof filesByMonth !== 'object') return '';
  const manifestEntries: Partial<Record<number, SourceMonthManifestEntry>> = {};
  for (const [mKey, rec] of Object.entries(filesByMonth)) {
    if (!isSafeRecordKey(mKey) || !rec || typeof rec !== 'object') continue;
    const monthNum = Number(mKey);
    if (!Number.isInteger(monthNum) || monthNum < 1 || monthNum > 12) continue;
    const bytes = toUint8Array(rec.buffer);
    if (!bytes || bytes.byteLength === 0) continue;
    manifestEntries[monthNum] = {
      month: monthNum,
      filename: rec.filename,
      fileHash: rec.fileHash,
      sheetName: rec.sheetName,
      confirmedMonth: rec.confirmedMonth,
      monthSource: rec.monthSource,
      sourceEmployeeName: rec.sourceEmployeeName,
      sourceYear: rec.sourceYear,
      yearSource: rec.yearSource,
    };
  }
  return computeSourceManifestHash(manifestEntries);
}

function rehydrateSourcesRecord(
  raw: PersistedPartitionSourcesRecord,
): PersistedPartitionSourcesRecord {
  const filesByMonth: Partial<Record<number, PersistedSourceMonthRecord>> = {};
  if (raw.filesByMonth && typeof raw.filesByMonth === 'object') {
    for (const [mKey, rec] of Object.entries(raw.filesByMonth)) {
      if (!isSafeRecordKey(mKey) || !rec || typeof rec !== 'object') continue;
      const monthNum = Number(mKey);
      if (!Number.isInteger(monthNum) || monthNum < 1 || monthNum > 12) continue;
      filesByMonth[monthNum] = {
        ...rec,
        month: monthNum,
        confirmedMonth:
          typeof rec.confirmedMonth === 'number' &&
          Number.isInteger(rec.confirmedMonth) &&
          rec.confirmedMonth >= 1 &&
          rec.confirmedMonth <= 12
            ? rec.confirmedMonth
            : monthNum,
        targetMonth: rec.targetMonth ?? monthNum,
        buffer: toUint8Array(rec.buffer) ?? new Uint8Array(0),
      };
    }
  }
  return {
    ...raw,
    filesByMonth,
  };
}

function inferPreviousModeFromRawState(rawState: unknown): LockedTrackMode | null {
  if (!rawState || typeof rawState !== 'object') return null;
  const s = rawState as { status?: unknown; previousMode?: unknown };
  if (s.status === 'quickLocked' || s.status === 'quickResult') return 'quick';
  if (s.status === 'advancedLocked') return 'advanced';
  if (s.previousMode === 'quick' || s.previousMode === 'advanced') return s.previousMode;
  return null;
}

function sanitizePartitionStateRecordOnLoad(params: {
  raw: Partial<PersistedPartitionStateRecord> & Record<string, unknown>;
  sources: PersistedPartitionSourcesRecord | null;
  accountScope: string;
  dbInstanceId: string;
  year: SummaryYear;
  forcedCorruptionReason?: string | null;
}): PersistedPartitionStateRecord {
  const { raw, sources, accountScope, dbInstanceId, year, forcedCorruptionReason } = params;
  const fallbackBase = createEmptyPartitionStateRecord({
    accountScope,
    dbInstanceId:
      typeof raw.dbInstanceId === 'string' && raw.dbInstanceId.length > 0
        ? raw.dbInstanceId
        : dbInstanceId,
    year,
  });

  const cleanMeta: UserMetaSupplement =
    raw.meta && typeof raw.meta === 'object' && !Array.isArray(raw.meta)
      ? { ...(raw.meta as UserMetaSupplement), attachments: undefined }
      : {
          year,
          employeeName: typeof raw.employeeName === 'string' ? raw.employeeName : '',
          department: '',
          jobTitle: '',
        };
  delete cleanMeta.attachments;

  const cleanLedger =
    raw.ledger && typeof raw.ledger === 'object' && !Array.isArray(raw.ledger)
      ? raw.ledger.meta && typeof raw.ledger.meta === 'object'
        ? {
            ...raw.ledger,
            meta: (() => {
              const lm = { ...raw.ledger!.meta, attachments: undefined };
              delete lm.attachments;
              return lm;
            })(),
          }
        : raw.ledger
      : null;

  const hasValidRevisions =
    isNonNegativeSafeInt(raw.sessionEpoch) &&
    isNonNegativeSafeInt(raw.revision) &&
    isNonNegativeSafeInt(raw.documentRevision) &&
    isNonNegativeSafeInt(raw.optionsRevision);

  const safeSessionEpoch = isNonNegativeSafeInt(raw.sessionEpoch) ? raw.sessionEpoch : 0;
  const safeRevision = isNonNegativeSafeInt(raw.revision) ? raw.revision : 0;
  const safeDocumentRevision = isNonNegativeSafeInt(raw.documentRevision)
    ? raw.documentRevision
    : 0;
  const safeOptionsRevision = isNonNegativeSafeInt(raw.optionsRevision) ? raw.optionsRevision : 0;

  let effectiveState: YearSessionState;
  if (forcedCorruptionReason || !isValidYearSessionStateShape(raw.state) || !hasValidRevisions) {
    effectiveState = {
      status: 'recoveryRequired',
      previousMode: inferPreviousModeFromRawState(raw.state),
      reason: forcedCorruptionReason ?? '状态分区记录结构损坏',
    };
  } else {
    effectiveState = raw.state;
    if (isActivelyLockedState(effectiveState)) {
      const previousMode = getLockedTrackMode(effectiveState);
      if (raw.hasRawSources) {
        const actualHash = sources
          ? computeManifestHashFromSourcesRecord(sources.filesByMonth)
          : '';
        if (
          !raw.sourceManifestHash ||
          !sources ||
          !sources.sourceManifestHash ||
          sources.sourceManifestHash !== raw.sourceManifestHash ||
          actualHash !== raw.sourceManifestHash
        ) {
          effectiveState = {
            status: 'recoveryRequired',
            previousMode,
            reason: '源文件清单摘要缺失或不匹配',
          };
        }
      } else if (!raw.sourceManifestHash) {
        effectiveState = {
          status: 'recoveryRequired',
          previousMode,
          reason: '源文件清单摘要缺失或不匹配',
        };
      }
    }
  }

  return {
    ...fallbackBase,
    ...(raw as Partial<PersistedPartitionStateRecord>),
    yearKey: yearKey(year),
    schemaVersion: ACCOUNT_SCHEMA_VERSION,
    accountScope,
    year,
    state: effectiveState,
    sessionEpoch: safeSessionEpoch,
    revision: safeRevision,
    documentRevision: safeDocumentRevision,
    optionsRevision: safeOptionsRevision,
    sourceManifestHash:
      typeof raw.sourceManifestHash === 'string' && raw.sourceManifestHash.length > 0
        ? raw.sourceManifestHash
        : null,
    hasRawSources: Boolean(raw.hasRawSources && !forcedCorruptionReason),
    employeeName: typeof raw.employeeName === 'string' ? raw.employeeName : '',
    meta: cleanMeta,
    selectedOptions: sanitizeStringMap(raw.selectedOptions),
    confirmedArbitrations: sanitizeConfirmedArbitrations(raw.confirmedArbitrations),
    docFieldOverrides: sanitizeOptionalStringMap(raw.docFieldOverrides),
    segmentOverrides: sanitizeSegmentOverridesMap(raw.segmentOverrides),
    cannotLinkPairs: Array.isArray(raw.cannotLinkPairs)
      ? raw.cannotLinkPairs.filter((x): x is string => typeof x === 'string')
      : [],
    orphanedDrafts: Array.isArray(raw.orphanedDrafts) ? raw.orphanedDrafts : [],
    ledger: cleanLedger,
  };
}

function hydrateAndIsolateSingleV2Partition(params: {
  accountScope: string;
  dbInstanceId: string;
  year: SummaryYear;
  rawState: unknown;
  rawSrc: unknown;
}):
  | { kind: 'ok'; partition: LoadedYearPartitionV2 | null }
  | { kind: 'error'; status: 'tampered_account' | 'unsupported_version'; reason: string } {
  const { accountScope, dbInstanceId, year, rawState, rawSrc } = params;
  const yk = yearKey(year);

  let hydratedSrc: PersistedPartitionSourcesRecord | null = null;
  let sourcesCorruptedReason: string | null = null;

  if (rawSrc !== undefined) {
    if (!rawSrc || typeof rawSrc !== 'object' || Array.isArray(rawSrc)) {
      sourcesCorruptedReason = `${yk} 源文件分区记录损坏`;
    } else {
      const candidateSrc = rawSrc as Partial<PersistedPartitionSourcesRecord>;
      if (candidateSrc.accountScope !== accountScope) {
        return {
          kind: 'error',
          status: 'tampered_account',
          reason: `${yk} 源文件分区账号作用域不匹配`,
        };
      }
      if (
        typeof candidateSrc.schemaVersion === 'number' &&
        candidateSrc.schemaVersion > ACCOUNT_SCHEMA_VERSION
      ) {
        return {
          kind: 'error',
          status: 'unsupported_version',
          reason: `${yk} 源文件分区版本高于当前客户端`,
        };
      }
      hydratedSrc = rehydrateSourcesRecord(candidateSrc as PersistedPartitionSourcesRecord);
    }
  }

  if (rawState === undefined) {
    if (sourcesCorruptedReason) {
      const fallback = createEmptyPartitionStateRecord({ accountScope, dbInstanceId, year });
      return {
        kind: 'ok',
        partition: {
          state: {
            ...fallback,
            state: {
              status: 'recoveryRequired',
              previousMode: null,
              reason: sourcesCorruptedReason,
            },
            hasRawSources: false,
          },
          sources: null,
        },
      };
    }
    return { kind: 'ok', partition: null };
  }

  if (!rawState || typeof rawState !== 'object' || Array.isArray(rawState)) {
    const fallback = createEmptyPartitionStateRecord({ accountScope, dbInstanceId, year });
    return {
      kind: 'ok',
      partition: {
        state: {
          ...fallback,
          state: {
            status: 'recoveryRequired',
            previousMode: null,
            reason: sourcesCorruptedReason ?? `${yk} 状态分区记录损坏`,
          },
          hasRawSources: false,
        },
        sources: null,
      },
    };
  }

  const candidateState = rawState as Partial<PersistedPartitionStateRecord> &
    Record<string, unknown>;
  if (candidateState.accountScope !== accountScope) {
    return {
      kind: 'error',
      status: 'tampered_account',
      reason: `${yk} 状态分区账号作用域不匹配`,
    };
  }
  if (
    typeof candidateState.schemaVersion === 'number' &&
    candidateState.schemaVersion > ACCOUNT_SCHEMA_VERSION
  ) {
    return {
      kind: 'error',
      status: 'unsupported_version',
      reason: `${yk} 状态分区版本高于当前客户端`,
    };
  }

  return {
    kind: 'ok',
    partition: {
      state: sanitizePartitionStateRecordOnLoad({
        raw: candidateState,
        sources: hydratedSrc,
        accountScope,
        dbInstanceId,
        year,
        forcedCorruptionReason: sourcesCorruptedReason,
      }),
      sources: sourcesCorruptedReason ? null : hydratedSrc,
    },
  };
}

export async function loadAccountStoreV2(
  accountScope: string,
  options?: { createIfMissing?: boolean },
): Promise<AccountStoreLoadResult> {
  try {
    if (typeof accountScope !== 'string' || accountScope.trim().length === 0) {
      return { status: 'read_failed', reason: '账号作用域无效' };
    }
    const idb = getIndexedDbFactory();
    if (!idb) {
      return { status: 'storage_unavailable', reason: '浏览器未提供 IndexedDB 支持' };
    }

    const createIfMissing = options?.createIfMissing ?? true;
    const dbName = getAccountDbName(accountScope);
    const openRes = await openAccountDatabaseV2(idb, dbName, { createIfMissing });
    if (openRes.kind === 'not_found') {
      return {
        status: 'ok',
        isEmpty: true,
        meta: createFreshAccountMetaRecord(accountScope, ''),
        partitions: {},
      };
    }
    if (openRes.kind !== 'opened') {
      return { status: openRes.kind, reason: openRes.reason };
    }

    const db = openRes.db;
    const snapshot = await new Promise<{
      ok: boolean;
      rawMeta: unknown;
      rawLegacyRoot: unknown;
      rawStates: Partial<Record<YearKey, unknown>>;
      rawSources: Partial<Record<YearKey, unknown>>;
    }>((resolve) => {
      let settled = false;
      let rawMeta: unknown = undefined;
      let rawLegacyRoot: unknown = undefined;
      const rawStates: Partial<Record<YearKey, unknown>> = {};
      const rawSources: Partial<Record<YearKey, unknown>> = {};

      const finish = (ok: boolean) => {
        safeCloseDb(db);
        if (settled) return;
        settled = true;
        resolve({ ok, rawMeta, rawLegacyRoot, rawStates, rawSources });
      };

      try {
        const availableStores: string[] = [];
        for (const s of [
          ACCOUNT_META_STORE,
          PARTITION_STATE_STORE,
          PARTITION_SOURCES_STORE,
          STORE_NAME,
        ]) {
          if (db.objectStoreNames.contains(s)) {
            availableStores.push(s);
          }
        }
        if (
          !availableStores.includes(ACCOUNT_META_STORE) ||
          !availableStores.includes(PARTITION_STATE_STORE) ||
          !availableStores.includes(PARTITION_SOURCES_STORE)
        ) {
          finish(false);
          return;
        }

        const tx = db.transaction(availableStores, 'readonly');
        tx.oncomplete = () => {
          finish(true);
        };
        tx.onerror = () => {
          finish(false);
        };
        tx.onabort = () => {
          finish(false);
        };

        const metaReq = tx.objectStore(ACCOUNT_META_STORE).get(ACCOUNT_META_RECORD_ID);
        metaReq.onsuccess = () => {
          rawMeta = metaReq.result;
        };

        if (availableStores.includes(STORE_NAME)) {
          const legacyReq = tx.objectStore(STORE_NAME).get(ROOT_RECORD_ID);
          legacyReq.onsuccess = () => {
            rawLegacyRoot = legacyReq.result;
          };
        }

        const stateStore = tx.objectStore(PARTITION_STATE_STORE);
        const sourcesStore = tx.objectStore(PARTITION_SOURCES_STORE);
        for (const yr of SUMMARY_YEARS) {
          const yk = yearKey(yr);
          const sReq = stateStore.get(yk);
          sReq.onsuccess = () => {
            if (sReq.result !== undefined) {
              rawStates[yk] = sReq.result;
            }
          };
          const srcReq = sourcesStore.get(yk);
          srcReq.onsuccess = () => {
            if (srcReq.result !== undefined) {
              rawSources[yk] = srcReq.result;
            }
          };
        }
      } catch {
        finish(false);
      }
    });

    if (!snapshot.ok) {
      return { status: 'read_failed', reason: '读取账号数据库事务失败' };
    }

    // Validate stored account_meta if present
    let metaRecord: PersistedAccountMetaRecord | null = null;
    if (snapshot.rawMeta !== undefined) {
      if (!snapshot.rawMeta || typeof snapshot.rawMeta !== 'object') {
        return { status: 'read_failed', reason: '账号元数据记录结构损坏' };
      }
      const candidateMeta = snapshot.rawMeta as Partial<PersistedAccountMetaRecord> & {
        schemaVersion?: unknown;
        accountScope?: unknown;
      };
      if (candidateMeta.accountScope !== accountScope) {
        return { status: 'tampered_account', reason: '账号元数据作用域与当前登录身份不匹配' };
      }
      if (
        typeof candidateMeta.schemaVersion !== 'number' ||
        candidateMeta.schemaVersion !== ACCOUNT_SCHEMA_VERSION
      ) {
        return {
          status:
            typeof candidateMeta.schemaVersion === 'number' &&
            candidateMeta.schemaVersion > ACCOUNT_SCHEMA_VERSION
              ? 'unsupported_version'
              : 'read_failed',
          reason: '账号元数据版本不受支持',
        };
      }
      if (
        typeof candidateMeta.dbInstanceId !== 'string' ||
        candidateMeta.dbInstanceId.trim().length === 0
      ) {
        return { status: 'read_failed', reason: '账号数据库实例标识缺失' };
      }
      metaRecord = {
        id: ACCOUNT_META_RECORD_ID,
        schemaVersion: ACCOUNT_SCHEMA_VERSION,
        accountScope,
        dbInstanceId: candidateMeta.dbInstanceId,
        selectedYear: isValidSummaryYear(candidateMeta.selectedYear)
          ? candidateMeta.selectedYear
          : 2026,
        migrationByYear:
          candidateMeta.migrationByYear && typeof candidateMeta.migrationByYear === 'object'
            ? { ...candidateMeta.migrationByYear }
            : {},
        quarantinedLegacyKeys: Array.isArray(candidateMeta.quarantinedLegacyKeys)
          ? candidateMeta.quarantinedLegacyKeys.filter((k): k is string => typeof k === 'string')
          : [],
        engineVersion:
          typeof candidateMeta.engineVersion === 'string' && candidateMeta.engineVersion.length > 0
            ? candidateMeta.engineVersion
            : DEFAULT_ENGINE_VERSION,
        updatedAt:
          typeof candidateMeta.updatedAt === 'number' && Number.isFinite(candidateMeta.updatedAt)
            ? candidateMeta.updatedAt
            : Date.now(),
      };
    }

    // Validate & idempotently migrate legacy workspace_root if present
    if (snapshot.rawLegacyRoot !== undefined) {
      const migRes = await migrateLegacyWorkspaceRootIfPresent({
        idb,
        dbName,
        accountScope,
        rawLegacyRoot: snapshot.rawLegacyRoot,
        existingMeta: metaRecord,
      });
      if (!migRes.ok) {
        return { status: migRes.status, reason: migRes.reason };
      }
      // Re-read cleanly from v2 stores after migration completes
      return await loadAccountStoreV2(accountScope, { createIfMissing });
    }

    // Validate v2 partition records (isolating single-year structural corruption to recoveryRequired)
    const fallbackDbInstanceId = metaRecord?.dbInstanceId ?? '';
    const partitions: Partial<Record<YearKey, LoadedYearPartitionV2>> = {};
    for (const yr of SUMMARY_YEARS) {
      const yk = yearKey(yr);
      const partRes = hydrateAndIsolateSingleV2Partition({
        accountScope,
        dbInstanceId: fallbackDbInstanceId,
        year: yr,
        rawState: snapshot.rawStates[yk],
        rawSrc: snapshot.rawSources[yk],
      });
      if (partRes.kind === 'error') {
        return { status: partRes.status, reason: partRes.reason };
      }
      if (partRes.partition) {
        partitions[yk] = partRes.partition;
      }
    }

    // Initialize fresh account_meta when DB is brand new and createIfMissing !== false
    if (!metaRecord) {
      if (!createIfMissing) {
        return {
          status: 'ok',
          isEmpty: Object.keys(partitions).length === 0,
          meta: createFreshAccountMetaRecord(accountScope, ''),
          partitions,
        };
      }
      const freshMeta = createFreshAccountMetaRecord(accountScope, createDbInstanceId());
      const writeOpen = await openAccountDatabaseV2(idb, dbName, { createIfMissing: true });
      if (writeOpen.kind !== 'opened') {
        return {
          status: writeOpen.kind === 'not_found' ? 'read_failed' : writeOpen.kind,
          reason: writeOpen.kind === 'not_found' ? '无法初始化账号库' : writeOpen.reason,
        };
      }
      const writeDb = writeOpen.db;
      const persistedMeta = await new Promise<PersistedAccountMetaRecord | null>((resolve) => {
        let settled = false;
        let finalMeta: PersistedAccountMetaRecord | null = null;
        const finish = (val: PersistedAccountMetaRecord | null) => {
          safeCloseDb(writeDb);
          if (settled) return;
          settled = true;
          resolve(val);
        };
        try {
          const tx = writeDb.transaction(ACCOUNT_META_STORE, 'readwrite');
          tx.oncomplete = () => {
            finish(finalMeta);
          };
          tx.onerror = () => {
            finish(null);
          };
          tx.onabort = () => {
            finish(null);
          };
          const store = tx.objectStore(ACCOUNT_META_STORE);
          const getReq = store.get(ACCOUNT_META_RECORD_ID);
          getReq.onsuccess = () => {
            const existing = getReq.result as PersistedAccountMetaRecord | undefined;
            if (
              existing &&
              typeof existing === 'object' &&
              existing.accountScope === accountScope &&
              existing.schemaVersion === ACCOUNT_SCHEMA_VERSION &&
              typeof existing.dbInstanceId === 'string' &&
              existing.dbInstanceId.length > 0
            ) {
              finalMeta = existing;
              return;
            }
            finalMeta = freshMeta;
            store.put(freshMeta);
          };
        } catch {
          finish(null);
        }
      });
      if (!persistedMeta) {
        return { status: 'storage_unavailable', reason: '初始化账号元数据写入失败' };
      }
      metaRecord = persistedMeta;
    }

    return {
      status: 'ok',
      isEmpty: Object.keys(partitions).length === 0,
      meta: metaRecord,
      partitions,
    };
  } catch {
    return { status: 'read_failed', reason: '读取本地账号存储发生异常' };
  }
}

export async function loadYearPartitionV2(
  accountScope: string,
  targetYearKey: YearKey,
): Promise<YearPartitionLoadResult> {
  try {
    if (
      typeof accountScope !== 'string' ||
      accountScope.trim().length === 0 ||
      !isValidYearKey(targetYearKey)
    ) {
      return { status: 'read_failed', reason: '账号作用域或目标年度键无效' };
    }
    const idb = getIndexedDbFactory();
    if (!idb) {
      return { status: 'storage_unavailable', reason: '浏览器未提供 IndexedDB 支持' };
    }

    const dbName = getAccountDbName(accountScope);
    const openRes = await openAccountDatabaseV2(idb, dbName, { createIfMissing: false });
    if (openRes.kind === 'not_found') {
      return {
        status: 'ok',
        meta: createFreshAccountMetaRecord(accountScope, ''),
        partition: null,
      };
    }
    if (openRes.kind !== 'opened') {
      return { status: openRes.kind, reason: openRes.reason };
    }
    const db = openRes.db;

    const snapshot = await new Promise<{
      ok: boolean;
      rawMeta: unknown;
      rawLegacyRoot: unknown;
      rawState: unknown;
      rawSources: unknown;
    }>((resolve) => {
      let settled = false;
      let rawMeta: unknown = undefined;
      let rawLegacyRoot: unknown = undefined;
      let rawState: unknown = undefined;
      let rawSources: unknown = undefined;

      const finish = (ok: boolean) => {
        safeCloseDb(db);
        if (settled) return;
        settled = true;
        resolve({ ok, rawMeta, rawLegacyRoot, rawState, rawSources });
      };

      try {
        const stores: string[] = [
          ACCOUNT_META_STORE,
          PARTITION_STATE_STORE,
          PARTITION_SOURCES_STORE,
        ];
        if (db.objectStoreNames.contains(STORE_NAME)) {
          stores.push(STORE_NAME);
        }
        const tx = db.transaction(stores, 'readonly');
        tx.oncomplete = () => finish(true);
        tx.onerror = () => finish(false);
        tx.onabort = () => finish(false);

        const mReq = tx.objectStore(ACCOUNT_META_STORE).get(ACCOUNT_META_RECORD_ID);
        mReq.onsuccess = () => {
          rawMeta = mReq.result;
        };
        const sReq = tx.objectStore(PARTITION_STATE_STORE).get(targetYearKey);
        sReq.onsuccess = () => {
          rawState = sReq.result;
        };
        const srcReq = tx.objectStore(PARTITION_SOURCES_STORE).get(targetYearKey);
        srcReq.onsuccess = () => {
          rawSources = srcReq.result;
        };
        if (stores.includes(STORE_NAME)) {
          const lReq = tx.objectStore(STORE_NAME).get(ROOT_RECORD_ID);
          lReq.onsuccess = () => {
            rawLegacyRoot = lReq.result;
          };
        }
      } catch {
        finish(false);
      }
    });

    if (!snapshot.ok) {
      return { status: 'read_failed', reason: `读取 ${targetYearKey} 分区事务失败` };
    }

    if (snapshot.rawLegacyRoot !== undefined) {
      const fullRes = await loadAccountStoreV2(accountScope, { createIfMissing: false });
      if (fullRes.status !== 'ok') {
        return fullRes;
      }
      return {
        status: 'ok',
        meta: fullRes.meta,
        partition: fullRes.partitions[targetYearKey] ?? null,
      };
    }

    if (snapshot.rawMeta === undefined) {
      return {
        status: 'ok',
        meta: createFreshAccountMetaRecord(accountScope, ''),
        partition: null,
      };
    }
    if (!snapshot.rawMeta || typeof snapshot.rawMeta !== 'object') {
      return { status: 'read_failed', reason: '账号元数据损坏' };
    }
    const candidateMeta = snapshot.rawMeta as PersistedAccountMetaRecord;
    if (candidateMeta.accountScope !== accountScope) {
      return { status: 'tampered_account', reason: '账号元数据作用域不匹配' };
    }
    if (candidateMeta.schemaVersion !== ACCOUNT_SCHEMA_VERSION) {
      return {
        status:
          typeof candidateMeta.schemaVersion === 'number' &&
          candidateMeta.schemaVersion > ACCOUNT_SCHEMA_VERSION
            ? 'unsupported_version'
            : 'read_failed',
        reason: '账号元数据版本不受支持',
      };
    }

    const singleRes = hydrateAndIsolateSingleV2Partition({
      accountScope,
      dbInstanceId: candidateMeta.dbInstanceId,
      year: parseYearFromYearKey(targetYearKey),
      rawState: snapshot.rawState,
      rawSrc: snapshot.rawSources,
    });
    if (singleRes.kind === 'error') {
      return { status: singleRes.status, reason: singleRes.reason };
    }

    return {
      status: 'ok',
      meta: candidateMeta,
      partition: singleRes.partition,
    };
  } catch {
    return { status: 'read_failed', reason: `读取 ${targetYearKey} 分区异常` };
  }
}

function projectLoadedPartitionToLegacyV1(
  loaded: LoadedYearPartitionV2,
): PersistedPartitionRecord {
  const { state, sources } = loaded;
  const filesByMonth: Record<number, MonthlyFileInput> = {};
  const monthlyFiles: MonthlyFileInput[] = [];
  if (sources && sources.filesByMonth) {
    const sortedMonths = Object.keys(sources.filesByMonth)
      .map(Number)
      .filter((m) => Number.isInteger(m) && m >= 1 && m <= 12)
      .sort((a, b) => a - b);
    for (const m of sortedMonths) {
      const rec = sources.filesByMonth[m];
      if (!rec) continue;
      const buf = toUint8Array(rec.buffer) ?? new Uint8Array(0);
      const fileInput: MonthlyFileInput = {
        filename: rec.filename,
        buffer: buf,
        targetMonth: rec.targetMonth ?? rec.confirmedMonth ?? m,
        ...(rec.lastModified !== undefined ? { lastModified: rec.lastModified } : {}),
      };
      filesByMonth[m] = fileInput;
      monthlyFiles.push(fileInput);
    }
  }

  return {
    key: state.yearKey,
    label: state.label,
    employeeName: state.employeeName,
    year: state.year,
    yearLocked: true,
    seedReports: state.seedReports,
    monthlyFiles,
    filesByMonth,
    priorFileName: null,
    priorBuffer: null,
    priorBaseline: null,
    meta: { ...state.meta, attachments: undefined },
    bundle: state.bundle,
    baseDisambiguation: state.baseDisambiguation,
    disambiguation: state.disambiguation,
    selectedOptions: { ...state.selectedOptions },
    confirmedArbitrations: { ...state.confirmedArbitrations },
    userDisambigPatches: [...state.userDisambigPatches],
    llmDisambigPatch: state.llmDisambigPatch,
    llmSynthPatch: state.llmSynthPatch,
    docFieldOverrides: { ...state.docFieldOverrides },
    segmentOverrides: { ...state.segmentOverrides },
    draftsByMonth: {},
    ledger: state.ledger,
    isFrozen: state.state.status !== 'uploading',
    updatedAt: state.updatedAt,
  };
}

export async function loadAccountWorkspaceState(
  accountScope: string,
): Promise<PersistedAccountState | null> {
  try {
    if (typeof accountScope !== 'string' || accountScope.trim().length === 0) {
      return null;
    }
    const res = await loadAccountStoreV2(accountScope, { createIfMissing: false });
    if (res.status !== 'ok') {
      return null;
    }
    if (res.isEmpty && res.meta.dbInstanceId === '') {
      return null;
    }

    const partitionsByKey: Record<string, PersistedPartitionRecord> = {};
    let maxUpdatedAt = res.meta.updatedAt;
    for (const yr of SUMMARY_YEARS) {
      const yk = yearKey(yr);
      const part = res.partitions[yk];
      if (!part) continue;
      partitionsByKey[yk] = projectLoadedPartitionToLegacyV1(part);
      if (part.state.updatedAt > maxUpdatedAt) {
        maxUpdatedAt = part.state.updatedAt;
      }
    }

    const preferredActiveKey = yearKey(res.meta.selectedYear);
    const activePartitionKey = partitionsByKey[preferredActiveKey]
      ? preferredActiveKey
      : (Object.keys(partitionsByKey).sort()[0] ?? null);

    return {
      schemaVersion: 1,
      accountScope,
      selectedYear: res.meta.selectedYear,
      activePartitionKey,
      partitionsByKey,
      hasEnteredWorkbench: Object.values(partitionsByKey).some((p) => p.isFrozen === true),
      updatedAt: maxUpdatedAt,
    };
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
    const openRes = await openAccountDatabaseV2(idb, dbName, { createIfMissing: true });
    if (openRes.kind !== 'opened') return false;
    const db = openRes.db;

    return await new Promise<boolean>((resolve) => {
      let settled = false;

      const finish = (ok: boolean) => {
        safeCloseDb(db);
        if (settled) return;
        settled = true;
        resolve(ok);
      };

      try {
        const stores: string[] = [STORE_NAME];
        for (const extra of [
          PARTITION_SOURCES_STORE,
          PARTITION_STATE_STORE,
          ACCOUNT_META_STORE,
        ]) {
          if (db.objectStoreNames.contains(extra)) {
            stores.push(extra);
          }
        }
        if (!db.objectStoreNames.contains(STORE_NAME)) {
          finish(false);
          return;
        }

        const tx = db.transaction(stores, 'readwrite');
        tx.oncomplete = () => {
          finish(true);
        };
        tx.onerror = () => {
          finish(false);
        };
        tx.onabort = () => {
          finish(false);
        };

        if (stores.includes(PARTITION_SOURCES_STORE)) {
          tx.objectStore(PARTITION_SOURCES_STORE).clear();
        }
        if (stores.includes(PARTITION_STATE_STORE)) {
          tx.objectStore(PARTITION_STATE_STORE).clear();
        }
        if (stores.includes(ACCOUNT_META_STORE)) {
          const metaStore = tx.objectStore(ACCOUNT_META_STORE);
          const getMetaReq = metaStore.get(ACCOUNT_META_RECORD_ID);
          getMetaReq.onsuccess = () => {
            const existing = getMetaReq.result as PersistedAccountMetaRecord | undefined;
            if (
              existing &&
              typeof existing === 'object' &&
              existing.accountScope === state.accountScope &&
              existing.schemaVersion === ACCOUNT_SCHEMA_VERSION
            ) {
              metaStore.put({
                ...existing,
                selectedYear: isValidSummaryYear(state.selectedYear)
                  ? state.selectedYear
                  : existing.selectedYear,
                migrationByYear: {},
                quarantinedLegacyKeys: [],
                updatedAt:
                  typeof state.updatedAt === 'number' && Number.isFinite(state.updatedAt)
                    ? state.updatedAt
                    : Date.now(),
              });
            }
          };
        }

        const store = tx.objectStore(STORE_NAME);
        const rootRecord: StoredRootRecord = {
          id: ROOT_RECORD_ID,
          payload: state,
        };
        const req = store.put(rootRecord);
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

function isValidYearSessionStateShape(state: unknown): state is YearSessionState {
  if (!state || typeof state !== 'object') return false;
  const s = state as YearSessionState;
  switch (s.status) {
    case 'uploading':
      return true;
    case 'quickLocked':
      return s.step === 1 || s.step === 2 || s.step === 3 || s.step === 4 || s.step === 5;
    case 'quickResult':
      return isNonNegativeSafeInt(s.finalizedRevision);
    case 'advancedLocked':
      if (s.step === 2 || s.step === 3) return true;
      if (s.step === 4) {
        return isNonNegativeSafeInt(s.finalizedRevision);
      }
      return false;
    case 'recoveryRequired':
      return (
        (s.previousMode === 'quick' || s.previousMode === 'advanced' || s.previousMode === null) &&
        typeof s.reason === 'string' &&
        s.reason.length > 0
      );
    default:
      return false;
  }
}

export async function commitYearPartitionCas(
  input: CommitYearPartitionCasInput,
): Promise<CommitYearPartitionCasResult> {
  try {
    if (
      !input ||
      typeof input !== 'object' ||
      typeof input.accountScope !== 'string' ||
      input.accountScope.trim().length === 0 ||
      !isValidYearKey(input.yearKey) ||
      !isNonNegativeSafeInt(input.expectedSessionEpoch) ||
      !isNonNegativeSafeInt(input.expectedRevision) ||
      (input.selectedYear !== undefined && !isValidSummaryYear(input.selectedYear))
    ) {
      return { ok: false, reason: 'invalid_input' };
    }

    if (
      input.statePatch?.state !== undefined &&
      !isValidYearSessionStateShape(input.statePatch.state)
    ) {
      return { ok: false, reason: 'invalid_transition' };
    }

    const idb = getIndexedDbFactory();
    if (!idb) {
      return { ok: false, reason: 'storage_unavailable' };
    }

    const { accountScope, yearKey: targetYearKey } = input;
    const yr = parseYearFromYearKey(targetYearKey);
    const requireExisting =
      input.requireExistingDbInstance === true ||
      (typeof input.expectedDbInstanceId === 'string' && input.expectedDbInstanceId.length > 0);

    const dbName = getAccountDbName(accountScope);
    const openRes = await openAccountDatabaseV2(idb, dbName, {
      createIfMissing: !requireExisting,
    });
    if (openRes.kind === 'not_found') {
      return { ok: false, reason: 'db_not_initialized' };
    }
    if (openRes.kind !== 'opened') {
      return { ok: false, reason: openRes.kind };
    }

    const db = openRes.db;
    const needsSourcesStore =
      input.sourcesPatch !== undefined ||
      (input.statePatch?.state !== undefined && isActivelyLockedState(input.statePatch.state));

    const txStores = needsSourcesStore
      ? [PARTITION_SOURCES_STORE, PARTITION_STATE_STORE, ACCOUNT_META_STORE]
      : [PARTITION_STATE_STORE, ACCOUNT_META_STORE];

    return await new Promise<CommitYearPartitionCasResult>((resolve) => {
      let settled = false;
      let outcome: CommitYearPartitionCasResult | null = null;
      let requestErrName = '';

      const finish = (res: CommitYearPartitionCasResult) => {
        safeCloseDb(db);
        if (settled) return;
        settled = true;
        resolve(res);
      };

      try {
        for (const s of txStores) {
          if (!db.objectStoreNames.contains(s)) {
            finish({ ok: false, reason: 'storage_unavailable' });
            return;
          }
        }

        const tx = db.transaction(txStores, 'readwrite');
        tx.oncomplete = () => {
          finish(outcome ?? { ok: false, reason: 'tx_aborted' });
        };
        tx.onerror = () => {
          const errName = tx.error?.name || requestErrName;
          if (outcome && !outcome.ok) {
            finish(outcome);
            return;
          }
          finish({
            ok: false,
            reason: errName === 'QuotaExceededError' ? 'quota_exceeded' : 'tx_aborted',
          });
        };
        tx.onabort = () => {
          const errName = tx.error?.name || requestErrName;
          if (outcome && !outcome.ok) {
            finish(outcome);
            return;
          }
          finish({
            ok: false,
            reason: errName === 'QuotaExceededError' ? 'quota_exceeded' : 'tx_aborted',
          });
        };

        const metaStore = tx.objectStore(ACCOUNT_META_STORE);
        const stateStore = tx.objectStore(PARTITION_STATE_STORE);
        const sourcesStore = needsSourcesStore ? tx.objectStore(PARTITION_SOURCES_STORE) : null;

        let gotMeta = false;
        let gotState = false;
        let gotSources = !needsSourcesStore;

        let currentMeta: PersistedAccountMetaRecord | undefined;
        let currentState: PersistedPartitionStateRecord | undefined;
        let currentSources: PersistedPartitionSourcesRecord | undefined;

        const evaluateAndWrite = () => {
          if (!gotMeta || !gotState || !gotSources) return;

          // 1. Validate account_meta & dbInstanceId
          let activeMeta: PersistedAccountMetaRecord;
          let metaNeedsPut = false;

          if (!currentMeta) {
            if (requireExisting) {
              outcome = { ok: false, reason: 'db_not_initialized' };
              return;
            }
            activeMeta = createFreshAccountMetaRecord(
              accountScope,
              createDbInstanceId(),
              input.selectedYear ?? yr,
            );
            metaNeedsPut = true;
          } else {
            if (typeof currentMeta !== 'object') {
              outcome = { ok: false, reason: 'tx_aborted' };
              return;
            }
            if (currentMeta.accountScope !== accountScope) {
              outcome = { ok: false, reason: 'tampered_account' };
              return;
            }
            if (currentMeta.schemaVersion !== ACCOUNT_SCHEMA_VERSION) {
              outcome = { ok: false, reason: 'unsupported_version' };
              return;
            }
            if (
              input.expectedDbInstanceId !== undefined &&
              currentMeta.dbInstanceId !== input.expectedDbInstanceId
            ) {
              outcome = {
                ok: false,
                reason: 'instance_mismatch',
                dbInstanceId: currentMeta.dbInstanceId,
              };
              return;
            }
            activeMeta = { ...currentMeta };
          }

          // 2. Validate existing partition_state & CAS epoch/revision
          if (currentState !== undefined) {
            if (!currentState || typeof currentState !== 'object') {
              outcome = { ok: false, reason: 'tx_aborted', dbInstanceId: activeMeta.dbInstanceId };
              return;
            }
            if (currentState.accountScope !== accountScope) {
              outcome = { ok: false, reason: 'tampered_account' };
              return;
            }
            if (
              typeof currentState.schemaVersion === 'number' &&
              currentState.schemaVersion > ACCOUNT_SCHEMA_VERSION
            ) {
              outcome = { ok: false, reason: 'unsupported_version' };
              return;
            }
          }

          const actualEpoch = currentState?.sessionEpoch ?? 0;
          const actualRevision = currentState?.revision ?? 0;

          if (actualEpoch !== input.expectedSessionEpoch) {
            outcome = {
              ok: false,
              reason: 'epoch_mismatch',
              dbInstanceId: activeMeta.dbInstanceId,
              currentState: currentState ?? null,
            };
            return;
          }
          if (actualRevision !== input.expectedRevision) {
            outcome = {
              ok: false,
              reason: 'cas_conflict',
              dbInstanceId: activeMeta.dbInstanceId,
              currentState: currentState ?? null,
            };
            return;
          }

          // 3. Enforce state machine & source lock rules
          const prevState: YearSessionState = currentState?.state ?? { status: 'uploading' };
          const nextState: YearSessionState = input.statePatch?.state ?? prevState;

          if (prevState.status === 'recoveryRequired') {
            outcome = {
              ok: false,
              reason: 'recovery_required',
              dbInstanceId: activeMeta.dbInstanceId,
              currentState: currentState ?? null,
            };
            return;
          }

          if (nextState.status === 'recoveryRequired') {
            outcome = {
              ok: false,
              reason: 'invalid_transition',
              dbInstanceId: activeMeta.dbInstanceId,
              currentState: currentState ?? null,
            };
            return;
          }

          if (input.sourcesPatch !== undefined && prevState.status !== 'uploading') {
            outcome = {
              ok: false,
              reason: 'sources_locked',
              dbInstanceId: activeMeta.dbInstanceId,
              currentState: currentState ?? null,
            };
            return;
          }

          if (prevState.status !== 'uploading' && nextState.status === 'uploading') {
            outcome = {
              ok: false,
              reason: 'invalid_transition',
              dbInstanceId: activeMeta.dbInstanceId,
              currentState: currentState ?? null,
            };
            return;
          }

          const prevMode = getLockedTrackMode(prevState);
          const nextMode = getLockedTrackMode(nextState);
          if (prevMode !== null && nextMode !== prevMode) {
            outcome = {
              ok: false,
              reason: 'mode_mismatch',
              dbInstanceId: activeMeta.dbInstanceId,
              currentState: currentState ?? null,
            };
            return;
          }

          const now =
            typeof input.statePatch?.updatedAt === 'number' &&
            Number.isFinite(input.statePatch.updatedAt)
              ? input.statePatch.updatedAt
              : Date.now();

          // Prepare effective sources record if touched or verified
          let effectiveSourcesRecord: PersistedPartitionSourcesRecord | null = currentSources
            ? rehydrateSourcesRecord(currentSources)
            : null;

          if (input.sourcesPatch !== undefined) {
            if (input.sourcesPatch === null) {
              effectiveSourcesRecord = null;
            } else {
              const cleanFiles: Partial<Record<number, PersistedSourceMonthRecord>> = {};
              if (
                input.sourcesPatch.filesByMonth &&
                typeof input.sourcesPatch.filesByMonth === 'object'
              ) {
                for (const [mKey, rec] of Object.entries(input.sourcesPatch.filesByMonth)) {
                  if (!isSafeRecordKey(mKey) || !rec || typeof rec !== 'object') continue;
                  const monthNum = Number(mKey);
                  if (!Number.isInteger(monthNum) || monthNum < 1 || monthNum > 12) continue;
                  const bytes = toUint8Array(rec.buffer);
                  if (!bytes || bytes.byteLength === 0) continue;
                  const confirmedMonth =
                    typeof rec.confirmedMonth === 'number' &&
                    Number.isInteger(rec.confirmedMonth) &&
                    rec.confirmedMonth >= 1 &&
                    rec.confirmedMonth <= 12
                      ? rec.confirmedMonth
                      : monthNum;
                  cleanFiles[monthNum] = {
                    ...rec,
                    month: monthNum,
                    confirmedMonth,
                    targetMonth: rec.targetMonth ?? confirmedMonth,
                    buffer: bytes,
                    fileHash:
                      typeof rec.fileHash === 'string' && rec.fileHash.length > 0
                        ? rec.fileHash
                        : computeBufferContentHash(bytes),
                  };
                }
              }
              const computedHash = computeManifestHashFromSourcesRecord(cleanFiles);
              if (
                input.sourcesPatch.sourceManifestHash !== undefined &&
                input.sourcesPatch.sourceManifestHash !== null &&
                input.sourcesPatch.sourceManifestHash !== computedHash
              ) {
                outcome = {
                  ok: false,
                  reason: 'manifest_mismatch',
                  dbInstanceId: activeMeta.dbInstanceId,
                  currentState: currentState ?? null,
                };
                return;
              }
              effectiveSourcesRecord =
                Object.keys(cleanFiles).length > 0
                  ? {
                      schemaVersion: ACCOUNT_SCHEMA_VERSION,
                      accountScope,
                      yearKey: targetYearKey,
                      year: yr,
                      sourceEmployeeName: input.sourcesPatch.sourceEmployeeName ?? '',
                      filesByMonth: cleanFiles,
                      sourceManifestHash: computedHash || null,
                      updatedAt: now,
                    }
                  : null;
            }
          }

          let nextManifestHash: string | null = currentState?.sourceManifestHash ?? null;
          let nextHasRawSources: boolean = currentState?.hasRawSources ?? true;

          if (prevState.status === 'uploading' && nextState.status === 'uploading') {
            nextManifestHash = null;
            nextHasRawSources = true;
          } else if (prevState.status === 'uploading' && nextState.status !== 'uploading') {
            // Locking transition: must go to quickLocked(1..5) or advancedLocked(2|3)
            const validInitialLockTarget =
              nextState.status === 'quickLocked' ||
              (nextState.status === 'advancedLocked' &&
                (nextState.step === 2 || nextState.step === 3));
            if (!validInitialLockTarget) {
              outcome = {
                ok: false,
                reason: 'invalid_transition',
                dbInstanceId: activeMeta.dbInstanceId,
                currentState: currentState ?? null,
              };
              return;
            }

            const verifiedHash = effectiveSourcesRecord
              ? computeManifestHashFromSourcesRecord(effectiveSourcesRecord.filesByMonth)
              : '';
            const requestedHash = input.statePatch?.sourceManifestHash ?? null;

            if (
              !effectiveSourcesRecord ||
              verifiedHash.length === 0 ||
              effectiveSourcesRecord.sourceManifestHash !== verifiedHash ||
              !requestedHash ||
              requestedHash !== verifiedHash
            ) {
              outcome = {
                ok: false,
                reason: 'manifest_mismatch',
                dbInstanceId: activeMeta.dbInstanceId,
                currentState: currentState ?? null,
              };
              return;
            }
            nextManifestHash = verifiedHash;
            nextHasRawSources = true;
          } else {
            // Already locked transition within same mode
            if (
              input.statePatch?.sourceManifestHash !== undefined &&
              input.statePatch.sourceManifestHash !== currentState?.sourceManifestHash
            ) {
              outcome = {
                ok: false,
                reason: 'manifest_mismatch',
                dbInstanceId: activeMeta.dbInstanceId,
                currentState: currentState ?? null,
              };
              return;
            }
            if (
              input.statePatch?.hasRawSources !== undefined &&
              input.statePatch.hasRawSources !== currentState?.hasRawSources
            ) {
              outcome = {
                ok: false,
                reason: 'sources_locked',
                dbInstanceId: activeMeta.dbInstanceId,
                currentState: currentState ?? null,
              };
              return;
            }
            if (prevState.status === 'quickResult' && nextState.status === 'quickLocked') {
              outcome = {
                ok: false,
                reason: 'invalid_transition',
                dbInstanceId: activeMeta.dbInstanceId,
                currentState: currentState ?? null,
              };
              return;
            }
            if (
              prevState.status === 'advancedLocked' &&
              nextState.status === 'advancedLocked' &&
              prevState.step === 2 &&
              nextState.step === 4
            ) {
              outcome = {
                ok: false,
                reason: 'invalid_transition',
                dbInstanceId: activeMeta.dbInstanceId,
                currentState: currentState ?? null,
              };
              return;
            }
          }

          // 4. Construct updated PersistedPartitionStateRecord
          const base =
            currentState ??
            createEmptyPartitionStateRecord({
              accountScope,
              dbInstanceId: activeMeta.dbInstanceId,
              year: yr,
              sessionEpoch: actualEpoch,
              now,
            });
          const patch = input.statePatch ?? {};

          const nextRevision = actualRevision + 1;
          const nextDocumentRevision =
            patch.documentRevision !== undefined && isNonNegativeSafeInt(patch.documentRevision)
              ? patch.documentRevision
              : base.documentRevision + (input.bumpDocumentRevision ? 1 : 0);
          const nextOptionsRevision =
            patch.optionsRevision !== undefined && isNonNegativeSafeInt(patch.optionsRevision)
              ? patch.optionsRevision
              : base.optionsRevision + (input.bumpOptionsRevision ? 1 : 0);

          const rawMeta = patch.meta ?? base.meta;
          const cleanMeta: UserMetaSupplement = {
            ...rawMeta,
            year: yr,
            attachments: undefined,
          };
          delete cleanMeta.attachments;

          const rawLedger = patch.ledger !== undefined ? patch.ledger : base.ledger;
          const cleanLedger: CanonicalAnnualLedger | null =
            rawLedger && typeof rawLedger === 'object' && rawLedger.meta
              ? {
                  ...rawLedger,
                  meta: (() => {
                    const lm = { ...rawLedger.meta, attachments: undefined };
                    delete lm.attachments;
                    return lm;
                  })(),
                }
              : rawLedger;

          const nextStateRecord: PersistedPartitionStateRecord = {
            ...base,
            ...patch,
            schemaVersion: ACCOUNT_SCHEMA_VERSION,
            accountScope,
            dbInstanceId: activeMeta.dbInstanceId,
            yearKey: targetYearKey,
            year: yr,
            state: nextState,
            sessionEpoch: actualEpoch,
            revision: nextRevision,
            documentRevision: nextDocumentRevision,
            optionsRevision: nextOptionsRevision,
            sourceManifestHash: nextManifestHash,
            hasRawSources: nextHasRawSources,
            updatedAt: now,
            meta: cleanMeta,
            selectedOptions:
              patch.selectedOptions !== undefined
                ? sanitizeStringMap(patch.selectedOptions)
                : base.selectedOptions,
            confirmedArbitrations:
              patch.confirmedArbitrations !== undefined
                ? sanitizeConfirmedArbitrations(patch.confirmedArbitrations)
                : base.confirmedArbitrations,
            docFieldOverrides:
              patch.docFieldOverrides !== undefined
                ? sanitizeOptionalStringMap(patch.docFieldOverrides)
                : base.docFieldOverrides,
            segmentOverrides:
              patch.segmentOverrides !== undefined
                ? sanitizeSegmentOverridesMap(patch.segmentOverrides)
                : base.segmentOverrides,
            ledger: cleanLedger,
          };

          const putStateReq = stateStore.put(nextStateRecord);
          putStateReq.onerror = () => {
            requestErrName = putStateReq.error?.name ?? '';
          };

          if (input.sourcesPatch !== undefined && sourcesStore) {
            if (effectiveSourcesRecord) {
              const putSrcReq = sourcesStore.put(effectiveSourcesRecord);
              putSrcReq.onerror = () => {
                requestErrName = putSrcReq.error?.name ?? '';
              };
            } else {
              const delSrcReq = sourcesStore.delete(targetYearKey);
              delSrcReq.onerror = () => {
                requestErrName = delSrcReq.error?.name ?? '';
              };
            }
          }

          if (input.selectedYear !== undefined && activeMeta.selectedYear !== input.selectedYear) {
            activeMeta.selectedYear = input.selectedYear;
            metaNeedsPut = true;
          }
          if (metaNeedsPut) {
            activeMeta.updatedAt = now;
            const putMetaReq = metaStore.put(activeMeta);
            putMetaReq.onerror = () => {
              requestErrName = putMetaReq.error?.name ?? '';
            };
          }

          outcome = {
            ok: true,
            dbInstanceId: activeMeta.dbInstanceId,
            stateRecord: nextStateRecord,
            sourcesRecord: effectiveSourcesRecord,
          };
        };

        const mReq = metaStore.get(ACCOUNT_META_RECORD_ID);
        mReq.onsuccess = () => {
          gotMeta = true;
          currentMeta = mReq.result as PersistedAccountMetaRecord | undefined;
          evaluateAndWrite();
        };
        mReq.onerror = () => {
          requestErrName = mReq.error?.name ?? '';
        };

        const sReq = stateStore.get(targetYearKey);
        sReq.onsuccess = () => {
          gotState = true;
          currentState = sReq.result as PersistedPartitionStateRecord | undefined;
          evaluateAndWrite();
        };
        sReq.onerror = () => {
          requestErrName = sReq.error?.name ?? '';
        };

        if (sourcesStore) {
          const srcReq = sourcesStore.get(targetYearKey);
          srcReq.onsuccess = () => {
            gotSources = true;
            currentSources = srcReq.result as PersistedPartitionSourcesRecord | undefined;
            evaluateAndWrite();
          };
          srcReq.onerror = () => {
            requestErrName = srcReq.error?.name ?? '';
          };
        }
      } catch (err) {
        const errName = err instanceof Error ? err.name : '';
        finish({
          ok: false,
          reason: errName === 'QuotaExceededError' ? 'quota_exceeded' : 'tx_aborted',
        });
      }
    });
  } catch (err) {
    const errName = err instanceof Error ? err.name : '';
    return {
      ok: false,
      reason: errName === 'QuotaExceededError' ? 'quota_exceeded' : 'tx_aborted',
    };
  }
}

export async function resetYearPartitionCas(
  input: ResetYearPartitionCasInput,
): Promise<ResetYearPartitionCasResult> {
  try {
    if (
      !input ||
      typeof input !== 'object' ||
      typeof input.accountScope !== 'string' ||
      input.accountScope.trim().length === 0 ||
      !isValidYearKey(input.yearKey) ||
      (input.expectedSessionEpoch !== undefined &&
        !isNonNegativeSafeInt(input.expectedSessionEpoch))
    ) {
      return { ok: false, reason: 'invalid_input' };
    }

    const idb = getIndexedDbFactory();
    if (!idb) {
      return { ok: false, reason: 'storage_unavailable' };
    }

    const { accountScope, yearKey: targetYearKey } = input;
    const yr = parseYearFromYearKey(targetYearKey);
    const requireExisting =
      input.requireExistingDbInstance === true ||
      (typeof input.expectedDbInstanceId === 'string' && input.expectedDbInstanceId.length > 0);

    const dbName = getAccountDbName(accountScope);
    const openRes = await openAccountDatabaseV2(idb, dbName, {
      createIfMissing: !requireExisting,
    });
    if (openRes.kind === 'not_found') {
      return { ok: false, reason: 'db_not_initialized' };
    }
    if (openRes.kind !== 'opened') {
      return { ok: false, reason: openRes.kind };
    }

    const db = openRes.db;

    return await new Promise<ResetYearPartitionCasResult>((resolve) => {
      let settled = false;
      let outcome: ResetYearPartitionCasResult | null = null;
      let requestErrName = '';

      const finish = (res: ResetYearPartitionCasResult) => {
        safeCloseDb(db);
        if (settled) return;
        settled = true;
        resolve(res);
      };

      try {
        const requiredStores = [
          PARTITION_SOURCES_STORE,
          PARTITION_STATE_STORE,
          ACCOUNT_META_STORE,
        ];
        for (const s of requiredStores) {
          if (!db.objectStoreNames.contains(s)) {
            finish({ ok: false, reason: 'storage_unavailable' });
            return;
          }
        }
        const hasLegacyWorkspaceStore = db.objectStoreNames.contains(STORE_NAME);
        const txStores = hasLegacyWorkspaceStore
          ? [...requiredStores, STORE_NAME]
          : requiredStores;

        const tx = db.transaction(txStores, 'readwrite');
        tx.oncomplete = () => {
          finish(outcome ?? { ok: false, reason: 'tx_aborted' });
        };
        tx.onerror = () => {
          if (outcome && !outcome.ok) {
            finish(outcome);
            return;
          }
          const errName = tx.error?.name || requestErrName;
          finish({
            ok: false,
            reason: errName === 'QuotaExceededError' ? 'quota_exceeded' : 'tx_aborted',
          });
        };
        tx.onabort = () => {
          if (outcome && !outcome.ok) {
            finish(outcome);
            return;
          }
          const errName = tx.error?.name || requestErrName;
          finish({
            ok: false,
            reason: errName === 'QuotaExceededError' ? 'quota_exceeded' : 'tx_aborted',
          });
        };

        const metaStore = tx.objectStore(ACCOUNT_META_STORE);
        const stateStore = tx.objectStore(PARTITION_STATE_STORE);
        const sourcesStore = tx.objectStore(PARTITION_SOURCES_STORE);
        const legacyStore = hasLegacyWorkspaceStore ? tx.objectStore(STORE_NAME) : null;

        let gotMeta = false;
        let gotState = false;
        let gotLegacy = !legacyStore;

        let currentMeta: PersistedAccountMetaRecord | undefined;
        let currentState: PersistedPartitionStateRecord | undefined;
        let currentLegacyRoot: StoredRootRecord | undefined;

        const executeReset = () => {
          if (!gotMeta || !gotState || !gotLegacy) return;

          let activeMeta: PersistedAccountMetaRecord;
          if (!currentMeta) {
            if (requireExisting) {
              outcome = { ok: false, reason: 'db_not_initialized' };
              return;
            }
            activeMeta = createFreshAccountMetaRecord(accountScope, createDbInstanceId(), yr);
          } else {
            if (typeof currentMeta !== 'object') {
              outcome = { ok: false, reason: 'tx_aborted' };
              return;
            }
            if (currentMeta.accountScope !== accountScope) {
              outcome = { ok: false, reason: 'tampered_account' };
              return;
            }
            if (currentMeta.schemaVersion !== ACCOUNT_SCHEMA_VERSION) {
              outcome = { ok: false, reason: 'unsupported_version' };
              return;
            }
            if (
              input.expectedDbInstanceId !== undefined &&
              currentMeta.dbInstanceId !== input.expectedDbInstanceId
            ) {
              outcome = {
                ok: false,
                reason: 'instance_mismatch',
                dbInstanceId: currentMeta.dbInstanceId,
              };
              return;
            }
            activeMeta = {
              ...currentMeta,
              migrationByYear: { ...(currentMeta.migrationByYear ?? {}) },
            };
          }

          if (currentState !== undefined) {
            if (!currentState || typeof currentState !== 'object') {
              outcome = { ok: false, reason: 'tx_aborted', dbInstanceId: activeMeta.dbInstanceId };
              return;
            }
            if (currentState.accountScope !== accountScope) {
              outcome = { ok: false, reason: 'tampered_account' };
              return;
            }
            if (
              typeof currentState.schemaVersion === 'number' &&
              currentState.schemaVersion > ACCOUNT_SCHEMA_VERSION
            ) {
              outcome = { ok: false, reason: 'unsupported_version' };
              return;
            }
          }

          const currentEpoch = currentState?.sessionEpoch ?? 0;
          if (
            input.expectedSessionEpoch !== undefined &&
            currentEpoch !== input.expectedSessionEpoch
          ) {
            outcome = {
              ok: false,
              reason: 'epoch_mismatch',
              dbInstanceId: activeMeta.dbInstanceId,
              currentState: currentState ?? null,
            };
            return;
          }

          const now = Date.now();
          const tombstoneState = createEmptyPartitionStateRecord({
            accountScope,
            dbInstanceId: activeMeta.dbInstanceId,
            year: yr,
            sessionEpoch: currentEpoch + 1,
            now,
          });

          const delSrcReq = sourcesStore.delete(targetYearKey);
          delSrcReq.onerror = () => {
            requestErrName = delSrcReq.error?.name ?? '';
          };

          const putStateReq = stateStore.put(tombstoneState);
          putStateReq.onerror = () => {
            requestErrName = putStateReq.error?.name ?? '';
          };

          activeMeta.migrationByYear[targetYearKey] = 'migrated';
          activeMeta.updatedAt = now;
          const putMetaReq = metaStore.put(activeMeta);
          putMetaReq.onerror = () => {
            requestErrName = putMetaReq.error?.name ?? '';
          };

          if (
            legacyStore &&
            currentLegacyRoot &&
            currentLegacyRoot.payload &&
            currentLegacyRoot.payload.partitionsByKey &&
            typeof currentLegacyRoot.payload.partitionsByKey === 'object'
          ) {
            const nextLegacyMap = { ...currentLegacyRoot.payload.partitionsByKey };
            let mutated = false;
            for (const [k, v] of Object.entries(nextLegacyMap)) {
              const ky = extractYearFromPartitionKey(k);
              const ry =
                v && typeof v === 'object' ? (v as { year?: unknown }).year : undefined;
              const resolved = ky ?? ry;
              if (resolved === yr) {
                delete nextLegacyMap[k];
                mutated = true;
              }
            }
            if (mutated) {
              if (Object.keys(nextLegacyMap).length === 0) {
                const delRootReq = legacyStore.delete(ROOT_RECORD_ID);
                delRootReq.onerror = () => {
                  requestErrName = delRootReq.error?.name ?? '';
                };
              } else {
                const putRootReq = legacyStore.put({
                  ...currentLegacyRoot,
                  payload: {
                    ...currentLegacyRoot.payload,
                    partitionsByKey: nextLegacyMap,
                  },
                });
                putRootReq.onerror = () => {
                  requestErrName = putRootReq.error?.name ?? '';
                };
              }
            }
          }

          outcome = {
            ok: true,
            dbInstanceId: activeMeta.dbInstanceId,
            stateRecord: tombstoneState,
          };
        };

        const mReq = metaStore.get(ACCOUNT_META_RECORD_ID);
        mReq.onsuccess = () => {
          gotMeta = true;
          currentMeta = mReq.result as PersistedAccountMetaRecord | undefined;
          executeReset();
        };
        mReq.onerror = () => {
          requestErrName = mReq.error?.name ?? '';
        };

        const sReq = stateStore.get(targetYearKey);
        sReq.onsuccess = () => {
          gotState = true;
          currentState = sReq.result as PersistedPartitionStateRecord | undefined;
          executeReset();
        };
        sReq.onerror = () => {
          requestErrName = sReq.error?.name ?? '';
        };

        if (legacyStore) {
          const lReq = legacyStore.get(ROOT_RECORD_ID);
          lReq.onsuccess = () => {
            gotLegacy = true;
            currentLegacyRoot = lReq.result as StoredRootRecord | undefined;
            executeReset();
          };
          lReq.onerror = () => {
            requestErrName = lReq.error?.name ?? '';
          };
        }
      } catch (err) {
        const errName = err instanceof Error ? err.name : '';
        finish({
          ok: false,
          reason: errName === 'QuotaExceededError' ? 'quota_exceeded' : 'tx_aborted',
        });
      }
    });
  } catch (err) {
    const errName = err instanceof Error ? err.name : '';
    return {
      ok: false,
      reason: errName === 'QuotaExceededError' ? 'quota_exceeded' : 'tx_aborted',
    };
  }
}

export interface MarkMigratedYearRecoveryCasInput {
  accountScope: string;
  yearKey: YearKey;
  expectedDbInstanceId?: string;
  requireExistingDbInstance?: boolean;
  expectedSessionEpoch: number;
  expectedRevision: number;
  reason: string;
}

/**
 * 仅供旧版迁移分区的真实新引擎重建返回 `recovery_required` 时使用：
 * 在严格 CAS 校验下将目标年度单独标记为 `recoveryRequired`（保留原模式），绝不开放普通写入越权跳转。
 */
export async function markMigratedYearRecoveryCas(
  input: MarkMigratedYearRecoveryCasInput,
): Promise<CommitYearPartitionCasResult> {
  try {
    if (
      !input ||
      typeof input !== 'object' ||
      typeof input.accountScope !== 'string' ||
      input.accountScope.trim().length === 0 ||
      !isValidYearKey(input.yearKey) ||
      !isNonNegativeSafeInt(input.expectedSessionEpoch) ||
      !isNonNegativeSafeInt(input.expectedRevision)
    ) {
      return { ok: false, reason: 'invalid_input' };
    }
    const idb = getIndexedDbFactory();
    if (!idb) return { ok: false, reason: 'storage_unavailable' };
    const accountScope = input.accountScope;
    const targetYearKey = input.yearKey;
    const requireExisting = input.requireExistingDbInstance !== false;
    const dbName = getAccountDbName(accountScope);
    const openRes = await openAccountDatabaseV2(idb, dbName, { createIfMissing: !requireExisting });
    if (openRes.kind === 'not_found') return { ok: false, reason: 'db_not_initialized' };
    if (openRes.kind !== 'opened') return { ok: false, reason: openRes.kind };
    const db = openRes.db;

    const requiredStores = [ACCOUNT_META_STORE, PARTITION_STATE_STORE, PARTITION_SOURCES_STORE];
    if (requiredStores.some((s) => !db.objectStoreNames.contains(s))) {
      safeCloseDb(db);
      return { ok: false, reason: 'tx_aborted' };
    }

    return await new Promise<CommitYearPartitionCasResult>((resolve) => {
      let settled = false;
      let outcome: CommitYearPartitionCasResult | null = null;
      let requestErrName = '';
      const finish = (res: CommitYearPartitionCasResult) => {
        safeCloseDb(db);
        if (settled) return;
        settled = true;
        resolve(res);
      };

      try {
        const tx = db.transaction(requiredStores, 'readwrite');
        tx.oncomplete = () => finish(outcome ?? { ok: false, reason: 'tx_aborted' });
        tx.onerror = () => {
          if (outcome && !outcome.ok) {
            finish(outcome);
            return;
          }
          const errName = tx.error?.name || requestErrName;
          finish({ ok: false, reason: errName === 'QuotaExceededError' ? 'quota_exceeded' : 'tx_aborted' });
        };
        tx.onabort = () => {
          if (outcome && !outcome.ok) {
            finish(outcome);
            return;
          }
          const errName = tx.error?.name || requestErrName;
          finish({ ok: false, reason: errName === 'QuotaExceededError' ? 'quota_exceeded' : 'tx_aborted' });
        };

        const metaStore = tx.objectStore(ACCOUNT_META_STORE);
        const stateStore = tx.objectStore(PARTITION_STATE_STORE);
        const sourcesStore = tx.objectStore(PARTITION_SOURCES_STORE);

        let gotMeta = false;
        let gotState = false;
        let gotSrc = false;
        let currentMeta: PersistedAccountMetaRecord | undefined;
        let currentState: PersistedPartitionStateRecord | undefined;
        let currentSrc: PersistedPartitionSourcesRecord | null = null;

        const maybeApply = () => {
          if (!gotMeta || !gotState || !gotSrc) return;
          if (!currentMeta || typeof currentMeta !== 'object') {
            outcome = { ok: false, reason: 'db_not_initialized' };
            return;
          }
          if (currentMeta.accountScope !== accountScope) {
            outcome = { ok: false, reason: 'tampered_account' };
            return;
          }
          if (currentMeta.schemaVersion !== ACCOUNT_SCHEMA_VERSION) {
            outcome = { ok: false, reason: 'unsupported_version' };
            return;
          }
          if (
            input.expectedDbInstanceId !== undefined &&
            currentMeta.dbInstanceId !== input.expectedDbInstanceId
          ) {
            outcome = { ok: false, reason: 'instance_mismatch', dbInstanceId: currentMeta.dbInstanceId };
            return;
          }
          if (!currentState || typeof currentState !== 'object') {
            outcome = { ok: false, reason: 'cas_conflict', dbInstanceId: currentMeta.dbInstanceId, currentState: null };
            return;
          }
          if (currentState.accountScope !== accountScope) {
            outcome = { ok: false, reason: 'tampered_account' };
            return;
          }
          if (currentState.sessionEpoch !== input.expectedSessionEpoch) {
            outcome = { ok: false, reason: 'epoch_mismatch', dbInstanceId: currentMeta.dbInstanceId, currentState };
            return;
          }
          if (currentState.revision !== input.expectedRevision) {
            outcome = { ok: false, reason: 'cas_conflict', dbInstanceId: currentMeta.dbInstanceId, currentState };
            return;
          }
          if (currentState.state.status === 'uploading') {
            outcome = { ok: false, reason: 'invalid_transition', dbInstanceId: currentMeta.dbInstanceId, currentState };
            return;
          }
          if (currentState.state.status === 'recoveryRequired') {
            outcome = {
              ok: true,
              dbInstanceId: currentMeta.dbInstanceId,
              stateRecord: currentState,
              sourcesRecord: currentSrc,
            };
            return;
          }

          const now = Date.now();
          const nextStateRecord: PersistedPartitionStateRecord = {
            ...currentState,
            state: {
              status: 'recoveryRequired',
              previousMode: getLockedTrackMode(currentState.state),
              reason: input.reason || '旧版年度缓存无法安全重建',
            },
            needsEngineRebuild: false,
            revision: currentState.revision + 1,
            updatedAt: now,
          };
          const nextMeta: PersistedAccountMetaRecord = {
            ...currentMeta,
            migrationByYear: {
              ...(currentMeta.migrationByYear ?? {}),
              [targetYearKey]: 'corrupted',
            },
            updatedAt: now,
          };

          const putState = stateStore.put(nextStateRecord);
          putState.onerror = () => { requestErrName = putState.error?.name ?? ''; };
          const putMeta = metaStore.put(nextMeta);
          putMeta.onerror = () => { requestErrName = putMeta.error?.name ?? ''; };

          outcome = {
            ok: true,
            dbInstanceId: currentMeta.dbInstanceId,
            stateRecord: nextStateRecord,
            sourcesRecord: currentSrc,
          };
        };

        const mReq = metaStore.get(ACCOUNT_META_RECORD_ID);
        mReq.onsuccess = () => { gotMeta = true; currentMeta = mReq.result as PersistedAccountMetaRecord | undefined; maybeApply(); };
        mReq.onerror = () => { requestErrName = mReq.error?.name ?? ''; };
        const sReq = stateStore.get(targetYearKey);
        sReq.onsuccess = () => { gotState = true; currentState = sReq.result as PersistedPartitionStateRecord | undefined; maybeApply(); };
        sReq.onerror = () => { requestErrName = sReq.error?.name ?? ''; };
        const srcReq = sourcesStore.get(targetYearKey);
        srcReq.onsuccess = () => { gotSrc = true; currentSrc = (srcReq.result as PersistedPartitionSourcesRecord | undefined) ?? null; maybeApply(); };
        srcReq.onerror = () => { requestErrName = srcReq.error?.name ?? ''; };
      } catch (err) {
        const errName = err instanceof Error ? err.name : '';
        finish({ ok: false, reason: errName === 'QuotaExceededError' ? 'quota_exceeded' : 'tx_aborted' });
      }
    });
  } catch (err) {
    const errName = err instanceof Error ? err.name : '';
    return { ok: false, reason: errName === 'QuotaExceededError' ? 'quota_exceeded' : 'tx_aborted' };
  }
}

export async function updateSelectedYearMeta(
  accountScope: string,
  selectedYear: SummaryYear,
  expectedDbInstanceId?: string,
): Promise<UpdateSelectedYearMetaResult> {
  try {
    if (
      typeof accountScope !== 'string' ||
      accountScope.trim().length === 0 ||
      !isValidSummaryYear(selectedYear)
    ) {
      return { ok: false, reason: 'invalid_input' };
    }

    const idb = getIndexedDbFactory();
    if (!idb) {
      return { ok: false, reason: 'storage_unavailable' };
    }

    const requireExisting =
      typeof expectedDbInstanceId === 'string' && expectedDbInstanceId.length > 0;
    const dbName = getAccountDbName(accountScope);
    const openRes = await openAccountDatabaseV2(idb, dbName, {
      createIfMissing: !requireExisting,
    });
    if (openRes.kind === 'not_found') {
      return { ok: false, reason: 'db_not_initialized' };
    }
    if (openRes.kind !== 'opened') {
      return { ok: false, reason: openRes.kind };
    }
    const db = openRes.db;

    return await new Promise<UpdateSelectedYearMetaResult>((resolve) => {
      let settled = false;
      let outcome: UpdateSelectedYearMetaResult | null = null;
      let requestErrName = '';

      const finish = (res: UpdateSelectedYearMetaResult) => {
        safeCloseDb(db);
        if (settled) return;
        settled = true;
        resolve(res);
      };

      try {
        if (!db.objectStoreNames.contains(ACCOUNT_META_STORE)) {
          finish({ ok: false, reason: 'storage_unavailable' });
          return;
        }
        const tx = db.transaction(ACCOUNT_META_STORE, 'readwrite');
        tx.oncomplete = () => {
          finish(outcome ?? { ok: false, reason: 'tx_aborted' });
        };
        tx.onerror = () => {
          if (outcome && !outcome.ok) {
            finish(outcome);
            return;
          }
          const errName = tx.error?.name || requestErrName;
          finish({
            ok: false,
            reason: errName === 'QuotaExceededError' ? 'quota_exceeded' : 'tx_aborted',
          });
        };
        tx.onabort = () => {
          if (outcome && !outcome.ok) {
            finish(outcome);
            return;
          }
          const errName = tx.error?.name || requestErrName;
          finish({
            ok: false,
            reason: errName === 'QuotaExceededError' ? 'quota_exceeded' : 'tx_aborted',
          });
        };

        const metaStore = tx.objectStore(ACCOUNT_META_STORE);
        const getReq = metaStore.get(ACCOUNT_META_RECORD_ID);
        getReq.onsuccess = () => {
          const existing = getReq.result as PersistedAccountMetaRecord | undefined;
          if (!existing) {
            if (requireExisting) {
              outcome = { ok: false, reason: 'db_not_initialized' };
              return;
            }
            const fresh = createFreshAccountMetaRecord(
              accountScope,
              createDbInstanceId(),
              selectedYear,
            );
            const putReq = metaStore.put(fresh);
            putReq.onerror = () => {
              requestErrName = putReq.error?.name ?? '';
            };
            outcome = { ok: true, dbInstanceId: fresh.dbInstanceId, meta: fresh };
            return;
          }
          if (existing.accountScope !== accountScope) {
            outcome = { ok: false, reason: 'tampered_account' };
            return;
          }
          if (existing.schemaVersion !== ACCOUNT_SCHEMA_VERSION) {
            outcome = { ok: false, reason: 'unsupported_version' };
            return;
          }
          if (expectedDbInstanceId !== undefined && existing.dbInstanceId !== expectedDbInstanceId) {
            outcome = {
              ok: false,
              reason: 'instance_mismatch',
              dbInstanceId: existing.dbInstanceId,
            };
            return;
          }
          const updated: PersistedAccountMetaRecord = {
            ...existing,
            selectedYear,
            updatedAt: Date.now(),
          };
          const putReq = metaStore.put(updated);
          putReq.onerror = () => {
            requestErrName = putReq.error?.name ?? '';
          };
          outcome = { ok: true, dbInstanceId: updated.dbInstanceId, meta: updated };
        };
        getReq.onerror = () => {
          requestErrName = getReq.error?.name ?? '';
        };
      } catch (err) {
        const errName = err instanceof Error ? err.name : '';
        finish({
          ok: false,
          reason: errName === 'QuotaExceededError' ? 'quota_exceeded' : 'tx_aborted',
        });
      }
    });
  } catch (err) {
    const errName = err instanceof Error ? err.name : '';
    return {
      ok: false,
      reason: errName === 'QuotaExceededError' ? 'quota_exceeded' : 'tx_aborted',
    };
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

function isNonNegativeSafeInt(value: unknown): value is number {
  return (
    typeof value === 'number' &&
    Number.isInteger(value) &&
    Number.isSafeInteger(value) &&
    value >= 0
  );
}

export function isValidAccountSyncEvent(raw: unknown): raw is AccountSyncEvent {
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
  if (
    candidate.type === 'PARTITION_UPDATED' ||
    candidate.type === 'PARTITION_RESET' ||
    candidate.type === 'YEAR_SELECTED'
  ) {
    if (
      typeof candidate.dbInstanceId !== 'string' ||
      candidate.dbInstanceId.trim().length === 0
    ) {
      return false;
    }
    if (candidate.type === 'PARTITION_UPDATED') {
      if (!isValidYearKey(candidate.yearKey)) return false;
      if (!isNonNegativeSafeInt(candidate.sessionEpoch)) return false;
      if (!isNonNegativeSafeInt(candidate.revision)) return false;
      if (
        candidate.documentRevision !== undefined &&
        !isNonNegativeSafeInt(candidate.documentRevision)
      ) {
        return false;
      }
      if (
        candidate.optionsRevision !== undefined &&
        !isNonNegativeSafeInt(candidate.optionsRevision)
      ) {
        return false;
      }
      return true;
    }
    if (candidate.type === 'PARTITION_RESET') {
      if (!isValidYearKey(candidate.yearKey)) return false;
      if (!isNonNegativeSafeInt(candidate.sessionEpoch)) return false;
      return candidate.revision === 0;
    }
    if (candidate.type === 'YEAR_SELECTED') {
      return isValidSummaryYear(candidate.selectedYear);
    }
  }
  return false;
}

export function subscribeAccountSync(
  onEvent: (ev: AccountSyncEvent) => void,
  localSenderId: string = TAB_SENDER_ID,
): () => void {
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
        if (payload.senderId === localSenderId) return;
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
