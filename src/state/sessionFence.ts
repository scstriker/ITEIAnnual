import {
  SUMMARY_YEARS,
  type AuthLifecycleStatus,
  type SessionFenceSnapshot,
  type YearKey,
} from '../core/contract';
import { normalizeAccountScope } from '../core/accountStore';
import { isValidYearKey } from './sessionStateMachine';

export type { AuthLifecycleStatus, SessionFenceSnapshot, YearKey };

const TRUSTED_AUTH_ORIGINS = new Set<string>(['https://nav.sensor-cloud.org']);

export function sanitizeSameOriginAuthPath(
  raw: unknown,
  fallback: '/sign-in' | '/logout',
): string {
  if (typeof raw !== 'string' || raw.length === 0) {
    return fallback;
  }
  if (/[\u0000-\u001f\u007f\s]/.test(raw)) {
    return fallback;
  }
  if (raw.startsWith('/')) {
    if (raw.startsWith('//') || raw.startsWith('/\\')) {
      return fallback;
    }
    const queryOrHashIdx = raw.search(/[?#]/);
    const pathPart = queryOrHashIdx === -1 ? raw : raw.slice(0, queryOrHashIdx);
    if (pathPart.includes('\\')) {
      return fallback;
    }
    try {
      const sentinelOrigin = 'https://itei-same-origin.invalid';
      const parsed = new URL(raw, sentinelOrigin);
      if (parsed.origin !== sentinelOrigin) {
        return fallback;
      }
    } catch {
      return fallback;
    }
    return raw;
  }

  try {
    const parsed = new URL(raw);
    if (
      parsed.protocol !== 'https:' ||
      !TRUSTED_AUTH_ORIGINS.has(parsed.origin) ||
      parsed.username !== '' ||
      parsed.password !== ''
    ) {
      return fallback;
    }
    if (!raw.startsWith(`${parsed.origin}/`)) {
      return fallback;
    }
    const afterOrigin = raw.slice(parsed.origin.length);
    if (afterOrigin.startsWith('//') || afterOrigin.startsWith('/\\')) {
      return fallback;
    }
    const queryOrHashIdx = afterOrigin.search(/[?#]/);
    const pathPart = queryOrHashIdx === -1 ? afterOrigin : afterOrigin.slice(0, queryOrHashIdx);
    if (pathPart.includes('\\')) {
      return fallback;
    }
    return raw;
  } catch {
    return fallback;
  }
}

export interface WorkerAuthProbeEnv {
  isProdBuild: boolean;
  isCanvasStandalone?: boolean;
  protocol?: string;
  hostname?: string;
  pathname?: string;
  hasFetchMock?: boolean;
}

export function shouldRequireWorkerAuthProbe(env: WorkerAuthProbeEnv): boolean {
  if (env.isProdBuild) {
    return true;
  }
  if (env.isCanvasStandalone) {
    return false;
  }
  const proto = env.protocol ?? '';
  if (proto !== 'http:' && proto !== 'https:') {
    return false;
  }
  const host = (env.hostname ?? '').toLowerCase();
  if (host.endsWith('sensor-cloud.org')) {
    return true;
  }
  const pathname = env.pathname ?? '';
  if (pathname.startsWith('/annual')) {
    return true;
  }
  return Boolean(env.hasFetchMock);
}

export type GateAuthStatus = Extract<
  AuthLifecycleStatus,
  'unauthorized' | 'account_disabled' | 'forbidden_role' | 'service_unavailable'
>;

export interface AuthenticatedViewerInfo {
  authenticated: true;
  subject: string;
  username?: string;
  name?: string;
  email?: string;
  role?: string;
}

export interface HealthProbeViewerPayload {
  authenticated?: unknown;
  subject?: unknown;
  username?: unknown;
  name?: unknown;
  email?: unknown;
  role?: unknown;
  code?: unknown;
}

export interface HealthProbeResponseBody {
  llmConfigured?: unknown;
  activeProvider?: unknown;
  auth?: {
    loginUrl?: unknown;
    logoutUrl?: unknown;
  } | null;
  viewer?: HealthProbeViewerPayload | null;
  error?: { code?: unknown; message?: unknown } | string | null;
}

export interface HealthProbeEvaluationParams {
  hasAuthenticatedSession: boolean;
  currentSubject?: string | null;
  currentAccountScope?: string | null;
  storedSessionSubject?: string | null;
  previousLoginUrl?: string;
  previousLogoutUrl?: string;
  networkError?: boolean;
  httpStatus?: number;
  invalidJson?: boolean;
  body?: HealthProbeResponseBody | unknown;
  normalizeScope?: (subject: string) => string;
}

export type HealthProbeOutcome =
  | {
      kind: 'authenticated';
      accountScope: string;
      viewer: AuthenticatedViewerInfo;
      loginUrl: string;
      logoutUrl: string;
      switchedAccount: boolean;
    }
  | {
      kind: 'gate';
      status: GateAuthStatus;
      loginUrl: string;
      logoutUrl: string;
    }
  | {
      kind: 'preserve_session';
      reason: 'transient_outage';
      loginUrl: string;
      logoutUrl: string;
    };

function resolveExplicitAuthDenialStatus(
  rawCode: unknown,
  httpStatus?: number,
): Extract<GateAuthStatus, 'unauthorized' | 'account_disabled' | 'forbidden_role'> {
  if (rawCode === 'forbidden_role') {
    return 'forbidden_role';
  }
  if (rawCode === 'account_disabled' || httpStatus === 403) {
    return 'account_disabled';
  }
  return 'unauthorized';
}

function isPlainRecord(val: unknown): val is Record<string, unknown> {
  return typeof val === 'object' && val !== null && !Array.isArray(val);
}

export function evaluateHealthProbeOutcome(
  params: HealthProbeEvaluationParams,
): HealthProbeOutcome {
  let loginUrl = sanitizeSameOriginAuthPath(params.previousLoginUrl, '/sign-in');
  let logoutUrl = sanitizeSameOriginAuthPath(params.previousLogoutUrl, '/logout');

  const bodyObj = isPlainRecord(params.body) ? params.body : null;
  const authObj = bodyObj && isPlainRecord(bodyObj.auth) ? bodyObj.auth : null;
  if (authObj) {
    if (authObj.loginUrl !== undefined) {
      loginUrl = sanitizeSameOriginAuthPath(authObj.loginUrl, '/sign-in');
    }
    if (authObj.logoutUrl !== undefined) {
      logoutUrl = sanitizeSameOriginAuthPath(authObj.logoutUrl, '/logout');
    }
  }

  const viewerObj = bodyObj && isPlainRecord(bodyObj.viewer) ? bodyObj.viewer : null;
  const errorObj = bodyObj && isPlainRecord(bodyObj.error) ? bodyObj.error : null;
  const rawCode = viewerObj?.code ?? errorObj?.code;

  const transientFailureOutcome = (): HealthProbeOutcome =>
    params.hasAuthenticatedSession
      ? {
          kind: 'preserve_session',
          reason: 'transient_outage',
          loginUrl,
          logoutUrl,
        }
      : {
          kind: 'gate',
          status: 'service_unavailable',
          loginUrl,
          logoutUrl,
        };

  if (params.networkError || typeof params.httpStatus !== 'number') {
    return transientFailureOutcome();
  }

  const status = params.httpStatus;

  if (status === 401 || status === 403) {
    return {
      kind: 'gate',
      status: resolveExplicitAuthDenialStatus(rawCode, status),
      loginUrl,
      logoutUrl,
    };
  }

  if (status >= 500 || status !== 200 || params.invalidJson || !bodyObj || !viewerObj) {
    return transientFailureOutcome();
  }

  if (viewerObj.authenticated === true) {
    const rawSubject = typeof viewerObj.subject === 'string' ? viewerObj.subject.trim() : '';
    if (rawSubject.length === 0) {
      return transientFailureOutcome();
    }
    const normalize = params.normalizeScope ?? normalizeAccountScope;
    const accountScope = normalize(rawSubject);
    if (!accountScope || accountScope === 'local-offline') {
      return transientFailureOutcome();
    }

    const switchedAccount =
      Boolean(params.storedSessionSubject && params.storedSessionSubject !== rawSubject) ||
      Boolean(params.currentSubject && params.currentSubject !== rawSubject) ||
      Boolean(params.currentAccountScope && params.currentAccountScope !== accountScope);

    const viewer: AuthenticatedViewerInfo = {
      authenticated: true,
      subject: rawSubject,
      ...(typeof viewerObj.username === 'string' ? { username: viewerObj.username } : {}),
      ...(typeof viewerObj.name === 'string' ? { name: viewerObj.name } : {}),
      ...(typeof viewerObj.email === 'string' ? { email: viewerObj.email } : {}),
      ...(typeof viewerObj.role === 'string' ? { role: viewerObj.role } : {}),
    };

    return {
      kind: 'authenticated',
      accountScope,
      viewer,
      loginUrl,
      logoutUrl,
      switchedAccount,
    };
  }

  if (viewerObj.authenticated === false) {
    if (rawCode === 'identity_unavailable' || rawCode === 'access_unavailable') {
      return transientFailureOutcome();
    }
    return {
      kind: 'gate',
      status: resolveExplicitAuthDenialStatus(rawCode, status),
      loginUrl,
      logoutUrl,
    };
  }

  return transientFailureOutcome();
}

export interface PartitionFenceMeta {
  sessionEpoch: number;
  revision: number;
  documentRevision: number;
  optionsRevision: number;
}

export interface CommittedFenceRecord {
  dbInstanceId?: string | null;
  sessionEpoch: number;
  documentRevision?: number;
  optionsRevision?: number;
}

export interface CaptureSessionFenceOptions {
  yearKey?: YearKey;
  requireDocumentRevision?: boolean;
  requireOptionsRevision?: boolean;
}

export interface CapturedSessionFence {
  readonly snapshot: SessionFenceSnapshot;
  readonly signal: AbortSignal;
  isValid(committedRecord?: CommittedFenceRecord | null): boolean;
}

export interface SessionFenceControllerState {
  sessionToken: number;
  accountScope: string | null;
  dbInstanceId: string | null;
  activeYearKey: YearKey;
  workspaceEpoch: number;
  logoutLocked: boolean;
}

const DEFAULT_ACTIVE_YEAR_KEY: YearKey = 'year:2026';

function createDefaultPartitionFenceMeta(): PartitionFenceMeta {
  return {
    sessionEpoch: 0,
    revision: 0,
    documentRevision: 0,
    optionsRevision: 0,
  };
}

function createPreAbortedSignal(): AbortSignal {
  const ctrl = new AbortController();
  ctrl.abort();
  return ctrl.signal;
}

function createCombinedAbortSignal(a: AbortSignal, b: AbortSignal): AbortSignal {
  if (a.aborted) return a;
  if (b.aborted) return b;
  const anyFn = (AbortSignal as unknown as { any?: (signals: AbortSignal[]) => AbortSignal }).any;
  if (typeof anyFn === 'function') {
    return anyFn.call(AbortSignal, [a, b]);
  }
  const combined = new AbortController();
  const onAbortA = () => {
    b.removeEventListener('abort', onAbortB);
    combined.abort(a.reason);
  };
  const onAbortB = () => {
    a.removeEventListener('abort', onAbortA);
    combined.abort(b.reason);
  };
  a.addEventListener('abort', onAbortA, { once: true });
  b.addEventListener('abort', onAbortB, { once: true });
  return combined.signal;
}

function isCapturedSessionFence(
  fence: CapturedSessionFence | SessionFenceSnapshot,
): fence is CapturedSessionFence {
  return typeof (fence as CapturedSessionFence).snapshot === 'object' && 'signal' in fence;
}

export class SessionFenceController {
  private sessionToken = 0;
  private accountScope: string | null = null;
  private dbInstanceId: string | null = null;
  private activeYearKey: YearKey;
  private workspaceEpoch = 0;
  private logoutLocked = false;
  private pendingHydrationYearKey: YearKey | null = null;
  private readonly partitionsMeta = new Map<YearKey, PartitionFenceMeta>();
  private readonly retiredDbInstanceIds = new Set<string>();
  private readonly invalidCapturedFences = new WeakSet<CapturedSessionFence>();
  private accountAbortController = new AbortController();
  private workspaceAbortController = new AbortController();

  constructor(opts?: { initialYearKey?: YearKey }) {
    this.activeYearKey =
      opts?.initialYearKey && isValidYearKey(opts.initialYearKey)
        ? opts.initialYearKey
        : DEFAULT_ACTIVE_YEAR_KEY;
  }

  getState(): SessionFenceControllerState {
    return {
      sessionToken: this.sessionToken,
      accountScope: this.accountScope,
      dbInstanceId: this.dbInstanceId,
      activeYearKey: this.activeYearKey,
      workspaceEpoch: this.workspaceEpoch,
      logoutLocked: this.logoutLocked,
    };
  }

  getPartitionMeta(yearKey: YearKey): PartitionFenceMeta {
    const found = this.partitionsMeta.get(yearKey);
    return found ? { ...found } : createDefaultPartitionFenceMeta();
  }

  isLogoutLocked(): boolean {
    return this.logoutLocked;
  }

  canRunHealthProbe(trigger: 'initial' | 'visibilitychange' | 'manual'): boolean {
    if (this.logoutLocked && trigger === 'visibilitychange') {
      return false;
    }
    return true;
  }

  stagePendingHydrationYear(yearKey: YearKey): void {
    if (!isValidYearKey(yearKey)) {
      throw new Error('错误：无效的年度分区键。');
    }
    this.pendingHydrationYearKey = yearKey;
  }

  consumePendingHydrationYear(): YearKey | null {
    const pending = this.pendingHydrationYearKey;
    this.pendingHydrationYearKey = null;
    return pending;
  }

  setAuthenticatedAccount(params: {
    accountScope: string;
    dbInstanceId: string | null;
    yearKey?: YearKey;
  }): void {
    const trimmedScope = params.accountScope.trim();
    if (!trimmedScope) {
      throw new Error('错误：认证账号作用域不能为空。');
    }
    if (params.dbInstanceId !== null && this.retiredDbInstanceIds.has(params.dbInstanceId)) {
      throw new Error('错误：旧库实例标识已注销，禁止复用。');
    }
    if (params.yearKey !== undefined && !isValidYearKey(params.yearKey)) {
      throw new Error('错误：无效的年度分区键。');
    }

    const scopeChanged = this.accountScope !== trimmedScope;
    const existingDbChanged =
      this.dbInstanceId !== null && this.dbInstanceId !== params.dbInstanceId;

    if (scopeChanged || existingDbChanged || this.logoutLocked) {
      if (this.dbInstanceId !== null && this.dbInstanceId !== params.dbInstanceId) {
        this.retiredDbInstanceIds.add(this.dbInstanceId);
      }
      this.sessionToken += 1;
      this.workspaceEpoch += 1;
      this.partitionsMeta.clear();
      this.pendingHydrationYearKey = null;
      this.abortAndResetAccountController();
      this.abortAndResetWorkspaceController();
    } else if (params.yearKey !== undefined && params.yearKey !== this.activeYearKey) {
      this.workspaceEpoch += 1;
      this.abortAndResetWorkspaceController();
    }

    this.accountScope = trimmedScope;
    this.dbInstanceId = params.dbInstanceId;
    this.logoutLocked = false;
    if (params.yearKey !== undefined) {
      this.activeYearKey = params.yearKey;
    }
  }

  enterGateOrLogout(opts?: { lockLogout?: boolean }): void {
    if (opts?.lockLogout && this.dbInstanceId !== null) {
      this.retiredDbInstanceIds.add(this.dbInstanceId);
    }
    this.sessionToken += 1;
    this.workspaceEpoch += 1;
    this.accountScope = null;
    this.dbInstanceId = null;
    this.partitionsMeta.clear();
    this.pendingHydrationYearKey = null;
    if (opts?.lockLogout) {
      this.logoutLocked = true;
    }
    this.abortAndResetAccountController();
    this.abortAndResetWorkspaceController();
  }

  enterLogoutLock(): void {
    this.enterGateOrLogout({ lockLogout: true });
  }

  handleRemoteAccountLoggedOut(incomingAccountScope: string): boolean {
    if (this.accountScope === null || this.accountScope !== incomingAccountScope) {
      return false;
    }
    this.enterLogoutLock();
    return true;
  }

  switchYear(nextYearKey: YearKey): YearKey {
    if (!isValidYearKey(nextYearKey)) {
      throw new Error('错误：无效的年度分区键。');
    }
    this.activeYearKey = nextYearKey;
    this.workspaceEpoch += 1;
    this.abortAndResetWorkspaceController();
    return this.activeYearKey;
  }

  recordPartitionReset(yearKey: YearKey, newSessionEpoch?: number): PartitionFenceMeta {
    if (!isValidYearKey(yearKey)) {
      throw new Error('错误：无效的年度分区键。');
    }
    const prev = this.getPartitionMeta(yearKey);
    const nextEpoch = newSessionEpoch ?? prev.sessionEpoch + 1;
    if (!Number.isInteger(nextEpoch) || nextEpoch <= prev.sessionEpoch) {
      throw new Error('错误：重置后的会话代次必须严格递增。');
    }
    const resetMeta: PartitionFenceMeta = {
      sessionEpoch: nextEpoch,
      revision: 0,
      documentRevision: 0,
      optionsRevision: 0,
    };
    this.partitionsMeta.set(yearKey, resetMeta);
    if (yearKey === this.activeYearKey) {
      this.workspaceEpoch += 1;
      this.abortAndResetWorkspaceController();
    }
    return { ...resetMeta };
  }

  syncPartitionMeta(yearKey: YearKey, meta: Partial<PartitionFenceMeta>): PartitionFenceMeta {
    if (!isValidYearKey(yearKey)) {
      throw new Error('错误：无效的年度分区键。');
    }
    const prev = this.getPartitionMeta(yearKey);
    const next: PartitionFenceMeta = {
      sessionEpoch: meta.sessionEpoch ?? prev.sessionEpoch,
      revision: meta.revision ?? prev.revision,
      documentRevision: meta.documentRevision ?? prev.documentRevision,
      optionsRevision: meta.optionsRevision ?? prev.optionsRevision,
    };
    this.partitionsMeta.set(yearKey, next);
    return { ...next };
  }

  capture(opts?: CaptureSessionFenceOptions): CapturedSessionFence {
    const targetYearKey = opts?.yearKey ?? this.activeYearKey;
    const meta = this.getPartitionMeta(targetYearKey);
    const snapshot: SessionFenceSnapshot = {
      sessionToken: this.sessionToken,
      accountScope: this.accountScope,
      dbInstanceId: this.dbInstanceId,
      yearKey: targetYearKey,
      sessionEpoch: meta.sessionEpoch,
      workspaceEpoch: this.workspaceEpoch,
      ...(opts?.requireDocumentRevision ? { documentRevision: meta.documentRevision } : {}),
      ...(opts?.requireOptionsRevision ? { optionsRevision: meta.optionsRevision } : {}),
    };

    const immediatelyInvalid =
      this.logoutLocked ||
      this.accountScope === null ||
      !isValidYearKey(targetYearKey) ||
      targetYearKey !== this.activeYearKey;

    const signal = immediatelyInvalid
      ? createPreAbortedSignal()
      : createCombinedAbortSignal(
          this.accountAbortController.signal,
          this.workspaceAbortController.signal,
        );

    const captured: CapturedSessionFence = {
      snapshot,
      signal,
      isValid: (committedRecord?: CommittedFenceRecord | null) =>
        committedRecord === undefined
          ? this.validate(captured)
          : this.validate(captured, committedRecord),
    };

    if (immediatelyInvalid) {
      this.invalidCapturedFences.add(captured);
    }

    return captured;
  }

  validate(
    fence: CapturedSessionFence | SessionFenceSnapshot,
    committedRecord?: CommittedFenceRecord | null,
  ): boolean {
    if (this.logoutLocked || this.accountScope === null) {
      return false;
    }

    let snapshot: SessionFenceSnapshot;
    if (isCapturedSessionFence(fence)) {
      if (this.invalidCapturedFences.has(fence) || fence.signal.aborted) {
        return false;
      }
      snapshot = fence.snapshot;
    } else {
      snapshot = fence;
    }

    if (
      snapshot.accountScope === null ||
      snapshot.accountScope.trim().length === 0 ||
      snapshot.accountScope !== this.accountScope
    ) {
      return false;
    }
    if (snapshot.sessionToken !== this.sessionToken) {
      return false;
    }
    if (snapshot.dbInstanceId !== this.dbInstanceId) {
      return false;
    }
    if (snapshot.dbInstanceId !== null && this.retiredDbInstanceIds.has(snapshot.dbInstanceId)) {
      return false;
    }
    if (snapshot.yearKey !== this.activeYearKey) {
      return false;
    }
    if (snapshot.workspaceEpoch !== this.workspaceEpoch) {
      return false;
    }

    const liveMeta = this.getPartitionMeta(snapshot.yearKey);
    if (snapshot.sessionEpoch !== liveMeta.sessionEpoch) {
      return false;
    }
    if (
      snapshot.documentRevision !== undefined &&
      snapshot.documentRevision !== liveMeta.documentRevision
    ) {
      return false;
    }
    if (
      snapshot.optionsRevision !== undefined &&
      snapshot.optionsRevision !== liveMeta.optionsRevision
    ) {
      return false;
    }

    if (committedRecord === null) {
      return false;
    }
    if (committedRecord !== undefined) {
      if (committedRecord.dbInstanceId !== undefined) {
        if (
          committedRecord.dbInstanceId !== this.dbInstanceId ||
          committedRecord.dbInstanceId !== snapshot.dbInstanceId
        ) {
          return false;
        }
        if (
          committedRecord.dbInstanceId !== null &&
          this.retiredDbInstanceIds.has(committedRecord.dbInstanceId)
        ) {
          return false;
        }
      }
      if (committedRecord.sessionEpoch !== snapshot.sessionEpoch) {
        return false;
      }
      if (snapshot.documentRevision !== undefined) {
        if (
          committedRecord.documentRevision === undefined ||
          committedRecord.documentRevision !== snapshot.documentRevision
        ) {
          return false;
        }
      }
      if (snapshot.optionsRevision !== undefined) {
        if (
          committedRecord.optionsRevision === undefined ||
          committedRecord.optionsRevision !== snapshot.optionsRevision
        ) {
          return false;
        }
      }
    }

    return true;
  }

  private abortAndResetAccountController(): void {
    const prev = this.accountAbortController;
    this.accountAbortController = new AbortController();
    prev.abort();
  }

  private abortAndResetWorkspaceController(): void {
    const prev = this.workspaceAbortController;
    this.workspaceAbortController = new AbortController();
    prev.abort();
  }
}

export type AccountPurgeOutcome =
  | boolean
  | {
      ok?: boolean;
      status?: 'cleared' | 'blocked' | 'timeout' | 'failed';
    };

export interface ExecuteLogoutSequenceParams {
  fenceController: SessionFenceController;
  fallbackLogoutUrl?: unknown;
  cancelPendingSaves?: () => void;
  clearSessionIdentity?: () => void;
  broadcastAccountLoggedOut?: (accountScope: string) => void;
  purgeAccountDb?: (accountScope: string) => Promise<AccountPurgeOutcome> | AccountPurgeOutcome;
  broadcastAccountCleared?: (accountScope: string) => void;
  postServerLogout?: () => Promise<{ logoutUrl?: unknown } | null | undefined>;
  navigateTo?: (safeLogoutUrl: string) => void;
}

export interface ExecuteLogoutSequenceResult {
  previousAccountScope: string | null;
  logoutLocked: true;
  purgeCompleted: boolean;
  finalLogoutUrl: string;
}

function isPurgeConfirmedClean(outcome: AccountPurgeOutcome): boolean {
  if (typeof outcome === 'boolean') {
    return outcome;
  }
  if (isPlainRecord(outcome)) {
    if (outcome.ok === false) return false;
    if (outcome.status !== undefined) {
      return outcome.status === 'cleared';
    }
    return outcome.ok === true;
  }
  return false;
}

export async function executeLogoutSequence(
  params: ExecuteLogoutSequenceParams,
): Promise<ExecuteLogoutSequenceResult> {
  const previousAccountScope = params.fenceController.getState().accountScope;

  params.cancelPendingSaves?.();
  params.fenceController.enterLogoutLock();

  try {
    params.clearSessionIdentity?.();
  } catch {
    // Ignore storage errors during logout identity wipe
  }

  let purgeCompleted = previousAccountScope === null;
  if (previousAccountScope !== null) {
    params.broadcastAccountLoggedOut?.(previousAccountScope);

    if (params.purgeAccountDb) {
      try {
        const outcome = await params.purgeAccountDb(previousAccountScope);
        purgeCompleted = isPurgeConfirmedClean(outcome);
      } catch {
        purgeCompleted = false;
      }
    } else {
      purgeCompleted = false;
    }

    if (purgeCompleted) {
      params.broadcastAccountCleared?.(previousAccountScope);
    }
  }

  let finalLogoutUrl = sanitizeSameOriginAuthPath(params.fallbackLogoutUrl, '/logout');
  if (params.postServerLogout) {
    try {
      const payload = await params.postServerLogout();
      if (payload && payload.logoutUrl !== undefined) {
        finalLogoutUrl = sanitizeSameOriginAuthPath(payload.logoutUrl, '/logout');
      }
    } catch {
      // Network or server error must not block trusted client logout redirect
    }
  }

  params.navigateTo?.(finalLogoutUrl);

  return {
    previousAccountScope,
    logoutLocked: true,
    purgeCompleted,
    finalLogoutUrl,
  };
}

export interface PartitionVersionPair {
  sessionEpoch: number;
  revision: number;
}

export interface IncomingPartitionSyncEvent {
  type: 'PARTITION_UPDATED' | 'PARTITION_RESET';
  accountScope: string;
  dbInstanceId: string;
  yearKey: YearKey;
  sessionEpoch: number;
  revision: number;
  senderId: string;
  updatedAt?: number;
}

export interface PartitionSyncEvaluationContext {
  currentAccountScope: string | null;
  currentDbInstanceId: string | null;
  localTabId: string;
  isBusy: boolean;
  hasUnsavedLocalDraftForYear: (yearKey: YearKey) => boolean;
  allowDbInstanceRecheck?: boolean;
}

export type PartitionSyncIgnoreReason =
  | 'malformed_event'
  | 'invalid_year'
  | 'self_event'
  | 'account_mismatch'
  | 'db_instance_mismatch'
  | 'stale_or_equal';

export type PartitionSyncApplyAction =
  | { action: 'immediate_reset'; yearKey: YearKey }
  | {
      action: 'defer_dirty';
      yearKey: YearKey;
      preserveLocalDraftForComparison: boolean;
    }
  | { action: 'reload_now'; yearKey: YearKey };

export type PartitionSyncDecision =
  | { action: 'ignore'; reason: PartitionSyncIgnoreReason }
  | { action: 'recheck_db_instance'; yearKey: YearKey; incomingDbInstanceId: string }
  | PartitionSyncApplyAction;

function isNonNegativeSafeInteger(val: unknown): val is number {
  return typeof val === 'number' && Number.isSafeInteger(val) && val >= 0;
}

function isVersionNewer(candidate: PartitionVersionPair, baseline: PartitionVersionPair): boolean {
  return (
    candidate.sessionEpoch > baseline.sessionEpoch ||
    (candidate.sessionEpoch === baseline.sessionEpoch && candidate.revision > baseline.revision)
  );
}

function isVersionAtLeast(
  candidate: PartitionVersionPair,
  baseline: PartitionVersionPair,
): boolean {
  return (
    candidate.sessionEpoch > baseline.sessionEpoch ||
    (candidate.sessionEpoch === baseline.sessionEpoch && candidate.revision >= baseline.revision)
  );
}

export class DirtyYearSyncTracker {
  private readonly knownVersions = new Map<YearKey, PartitionVersionPair>();
  private readonly dirtyYears = new Set<YearKey>();
  private readonly maxObservedDirtyVersions = new Map<YearKey, PartitionVersionPair>();

  getKnownVersion(yearKey: YearKey): PartitionVersionPair {
    const found = this.knownVersions.get(yearKey);
    return found ? { ...found } : { sessionEpoch: 0, revision: 0 };
  }

  getDirtyYears(): YearKey[] {
    const ordered: YearKey[] = [];
    for (const year of SUMMARY_YEARS) {
      const yk: YearKey = `year:${year}`;
      if (this.dirtyYears.has(yk)) {
        ordered.push(yk);
      }
    }
    return ordered;
  }

  consumeDirtyYears(): YearKey[] {
    const list = this.getDirtyYears();
    this.dirtyYears.clear();
    this.maxObservedDirtyVersions.clear();
    return list;
  }

  markSynced(yearKey: YearKey, sessionEpoch: number, revision: number): void {
    if (!isValidYearKey(yearKey)) {
      throw new Error('错误：无效的年度分区键。');
    }
    if (!isNonNegativeSafeInteger(sessionEpoch) || !isNonNegativeSafeInteger(revision)) {
      throw new Error('错误：同步版本号必须为非负整数。');
    }
    const prev = this.getKnownVersion(yearKey);
    const incoming: PartitionVersionPair = { sessionEpoch, revision };
    if (isVersionAtLeast(incoming, prev)) {
      this.knownVersions.set(yearKey, incoming);
    }
    const pendingMax = this.maxObservedDirtyVersions.get(yearKey);
    if (pendingMax && isVersionAtLeast(incoming, pendingMax)) {
      this.dirtyYears.delete(yearKey);
      this.maxObservedDirtyVersions.delete(yearKey);
    }
  }

  resetAll(): void {
    this.knownVersions.clear();
    this.dirtyYears.clear();
    this.maxObservedDirtyVersions.clear();
  }

  evaluateIncomingPartitionEvent(
    rawEvent: IncomingPartitionSyncEvent | unknown,
    context: PartitionSyncEvaluationContext,
  ): PartitionSyncDecision {
    if (!isPlainRecord(rawEvent)) {
      return { action: 'ignore', reason: 'malformed_event' };
    }
    const type = rawEvent.type;
    if (type !== 'PARTITION_UPDATED' && type !== 'PARTITION_RESET') {
      return { action: 'ignore', reason: 'malformed_event' };
    }
    if (typeof rawEvent.yearKey !== 'string') {
      return { action: 'ignore', reason: 'malformed_event' };
    }
    if (!isValidYearKey(rawEvent.yearKey)) {
      return { action: 'ignore', reason: 'invalid_year' };
    }
    const yearKey = rawEvent.yearKey;

    if (
      typeof rawEvent.accountScope !== 'string' ||
      rawEvent.accountScope.trim().length === 0 ||
      typeof rawEvent.dbInstanceId !== 'string' ||
      rawEvent.dbInstanceId.trim().length === 0 ||
      typeof rawEvent.senderId !== 'string' ||
      rawEvent.senderId.trim().length === 0 ||
      !isNonNegativeSafeInteger(rawEvent.sessionEpoch) ||
      !isNonNegativeSafeInteger(rawEvent.revision)
    ) {
      return { action: 'ignore', reason: 'malformed_event' };
    }

    if (rawEvent.senderId === context.localTabId) {
      return { action: 'ignore', reason: 'self_event' };
    }
    if (!context.currentAccountScope || rawEvent.accountScope !== context.currentAccountScope) {
      return { action: 'ignore', reason: 'account_mismatch' };
    }
    if (
      context.currentDbInstanceId !== null &&
      rawEvent.dbInstanceId !== context.currentDbInstanceId
    ) {
      if (context.allowDbInstanceRecheck) {
        return {
          action: 'recheck_db_instance',
          yearKey,
          incomingDbInstanceId: rawEvent.dbInstanceId,
        };
      }
      return { action: 'ignore', reason: 'db_instance_mismatch' };
    }

    const known = this.getKnownVersion(yearKey);
    const incoming: PartitionVersionPair = {
      sessionEpoch: rawEvent.sessionEpoch,
      revision: rawEvent.revision,
    };

    if (type === 'PARTITION_RESET') {
      if (incoming.sessionEpoch <= known.sessionEpoch) {
        return { action: 'ignore', reason: 'stale_or_equal' };
      }
      this.dirtyYears.delete(yearKey);
      this.maxObservedDirtyVersions.delete(yearKey);
      return { action: 'immediate_reset', yearKey };
    }

    if (!isVersionNewer(incoming, known)) {
      return { action: 'ignore', reason: 'stale_or_equal' };
    }

    if (incoming.sessionEpoch > known.sessionEpoch) {
      this.dirtyYears.delete(yearKey);
      this.maxObservedDirtyVersions.delete(yearKey);
      return { action: 'immediate_reset', yearKey };
    }

    const hasDraft = Boolean(context.hasUnsavedLocalDraftForYear(yearKey));
    if (context.isBusy || hasDraft) {
      this.recordDirtyObservation(yearKey, incoming);
      return {
        action: 'defer_dirty',
        yearKey,
        preserveLocalDraftForComparison: hasDraft,
      };
    }

    return { action: 'reload_now', yearKey };
  }

  reconcileObservedVersions(
    observedByYear: Partial<Record<YearKey, PartitionVersionPair>>,
    context: Pick<PartitionSyncEvaluationContext, 'isBusy' | 'hasUnsavedLocalDraftForYear'>,
  ): PartitionSyncApplyAction[] {
    const actions: PartitionSyncApplyAction[] = [];
    for (const year of SUMMARY_YEARS) {
      const yearKey: YearKey = `year:${year}`;
      const observed = observedByYear[yearKey];
      if (
        !observed ||
        !isNonNegativeSafeInteger(observed.sessionEpoch) ||
        !isNonNegativeSafeInteger(observed.revision)
      ) {
        continue;
      }
      const known = this.getKnownVersion(yearKey);
      if (!isVersionNewer(observed, known)) {
        continue;
      }
      if (observed.sessionEpoch > known.sessionEpoch) {
        this.dirtyYears.delete(yearKey);
        this.maxObservedDirtyVersions.delete(yearKey);
        actions.push({ action: 'immediate_reset', yearKey });
        continue;
      }
      const hasDraft = Boolean(context.hasUnsavedLocalDraftForYear(yearKey));
      if (context.isBusy || hasDraft) {
        this.recordDirtyObservation(yearKey, observed);
        actions.push({
          action: 'defer_dirty',
          yearKey,
          preserveLocalDraftForComparison: hasDraft,
        });
      } else {
        actions.push({ action: 'reload_now', yearKey });
      }
    }
    return actions;
  }

  private recordDirtyObservation(yearKey: YearKey, incoming: PartitionVersionPair): void {
    this.dirtyYears.add(yearKey);
    const prevDirtyMax = this.maxObservedDirtyVersions.get(yearKey);
    if (!prevDirtyMax || isVersionNewer(incoming, prevDirtyMax)) {
      this.maxObservedDirtyVersions.set(yearKey, incoming);
    }
  }
}
