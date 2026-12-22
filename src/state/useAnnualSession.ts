declare const __ITEI_CANVAS_STANDALONE__: boolean | undefined;

import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  SUMMARY_YEARS,
  type AuthLifecycleStatus,
  type LockedTrackMode,
  type SummaryYear,
  type YearKey,
  type YearSessionState,
} from '../core/contract';
import {
  broadcastAccountSync,
  commitYearPartitionCas,
  computeBufferContentHash,
  computeSourceManifestHash,
  createEmptyPartitionStateRecord,
  getTabSenderId,
  isValidSummaryYear,
  isValidYearKey,
  loadAccountStoreV2,
  loadYearPartitionV2,
  markMigratedYearRecoveryCas,
  parseYearFromYearKey,
  purgeAccountWorkspaceState,
  resetYearPartitionCas,
  resolveAnnualApiUrl,
  subscribeAccountSync,
  updateSelectedYearMeta,
  yearKey,
  type AccountSyncEvent,
  type CommitYearPartitionFailureReason,
  type LoadedYearPartitionV2,
  type PartitionSourcesPatchInput,
  type PartitionStatePatchInput,
  type PersistedPartitionStateRecord,
  type PersistedSourceMonthRecord,
} from '../core/accountStore';
import {
  DirtyYearSyncTracker,
  SessionFenceController,
  evaluateHealthProbeOutcome,
  executeLogoutSequence,
  sanitizeSameOriginAuthPath,
  shouldRequireWorkerAuthProbe,
  type AuthenticatedViewerInfo,
  type CaptureSessionFenceOptions,
  type CapturedSessionFence,
  type GateAuthStatus,
} from './sessionFence';
import {
  canExportDocxInState,
  canExportPptxOrZipInState,
  getYearTrackMode,
  isYearSourceEditable,
  isYearSourceLocked,
  transitionYearSessionState,
  validateExportInState,
  type DeliverableExportKind,
  type YearSessionCommand,
} from './sessionStateMachine';
import { rebuildMigratedPartitionWithEngine } from '../core/pipeline';

export function needsLegacyEngineRebuild(
  part: LoadedYearPartitionV2,
  meta?: { migrationByYear?: Partial<Record<YearKey, 'migrated' | 'corrupted'>> },
): boolean {
  const st = part.state.state;
  // Unlocked uploading partitions stay in uploading state (§3.2 #4); never trap them in recoveryRequired
  if (st.status === 'uploading' || st.status === 'recoveryRequired') return false;
  if (part.state.needsEngineRebuild === false) return false;
  if (part.state.needsEngineRebuild === true) return true;
  const hasLegacyOverrides = Object.values(part.state.segmentOverrides ?? {}).some(
    (rec) =>
      rec &&
      typeof rec === 'object' &&
      (rec.mode === 'custom' || rec.customText !== undefined) &&
      (!rec.storageKey || !rec.spanSignature),
  );
  if (hasLegacyOverrides) return true;
  const wasMigrated = meta?.migrationByYear?.[part.state.yearKey] === 'migrated';
  if (wasMigrated && (!part.state.entityPartition || !part.state.bundle)) {
    return true;
  }
  return false;
}

export const ACTIVE_SUBJECT_STORAGE_KEY = 'itei-annual-active-subject';
export const SESSION_AUTO_SAVE_DEBOUNCE_MS = 180;
export const MAX_MEMORY_HISTORY_STEPS = 30;
const DEFAULT_SUMMARY_YEAR: SummaryYear = 2026;

export type SessionSaveStatus = 'idle' | 'saving' | 'saved' | 'failed';

export interface AuthGateViewState {
  loginUrl: string;
  reason: GateAuthStatus;
}

export interface UnsavedConflictDraft {
  yearKey: YearKey;
  sessionEpoch: number;
  baseRevision: number;
  remoteRevision: number;
  localPatch: PartitionStatePatchInput;
  bumpDocumentRevision: boolean;
  bumpOptionsRevision: boolean;
  capturedAt: number;
}

export interface SessionOperationResult {
  ok: boolean;
  error?: string;
  reason?: CommitYearPartitionFailureReason | 'invalid_command' | 'not_ready' | 'fence_invalid';
  stateRecord?: PersistedPartitionStateRecord;
}

export interface CommitSourcesOptions {
  targetYearKey?: YearKey;
  expectedAccountScope?: string;
  expectedDbInstanceId?: string | null;
  expectedSessionEpoch?: number;
  expectedWorkspaceEpoch?: number;
  fence?: CapturedSessionFence;
}

export interface UseAnnualSessionOptions {
  tabSenderId?: string;
  isProdBuild?: boolean;
  autoSaveDebounceMs?: number;
  onNavigateToUrl?: (url: string) => void;
}

interface FailedOperationEntry {
  accountScope: string;
  dbInstanceId: string | null;
  yearKey: YearKey;
  sessionEpoch: number;
  kind: 'cas_write' | 'reset_year';
  run: () => Promise<SessionOperationResult>;
}

export interface SessionHistorySnapshot {
  yearKey: YearKey;
  sessionEpoch: number;
  statePatch: PartitionStatePatchInput;
}

export interface UseAnnualSessionReturn {
  authStatus: AuthLifecycleStatus;
  viewer: (AuthenticatedViewerInfo | { authenticated: false }) | null;
  authGateState: AuthGateViewState | null;
  accountScope: string | null;
  dbInstanceId: string | null;
  isHydrated: boolean;
  isLoggingOut: boolean;
  purgeIncomplete: boolean;
  llmConfigured: boolean;
  selectedYear: SummaryYear;
  activeYearKey: YearKey;
  activePartition: LoadedYearPartitionV2;
  partitionsByYear: Partial<Record<YearKey, LoadedYearPartitionV2>>;
  saveStatus: SessionSaveStatus;
  storeError: string | null;
  isBusy: boolean;
  conflictDraft: UnsavedConflictDraft | null;
  canUndo: boolean;
  canRedo: boolean;
  isSourceEditable: boolean;
  isSourceLocked: boolean;
  lockedTrackMode: LockedTrackMode | null;
  canExportDocx: boolean;
  canExportPptxOrZip: boolean;
  setBusy: (busy: boolean) => void;
  retryHealthProbe: () => void;
  retryHydration: () => Promise<void>;
  handleLogout: () => Promise<void>;
  navigateToLogin: () => void;
  selectYear: (nextYear: number) => Promise<void>;
  commitSourcesInUploading: (
    sourcesPatch: PartitionSourcesPatchInput | null,
    statePatch?: PartitionStatePatchInput,
    options?: CommitSourcesOptions,
  ) => Promise<SessionOperationResult>;
  lockCurrentYearTrack: (
    mode: LockedTrackMode,
    options?: {
      hasPendingSourceOps?: boolean;
      sourcesPatch?: PartitionSourcesPatchInput;
      statePatch?: PartitionStatePatchInput;
    },
  ) => Promise<SessionOperationResult>;
  commitYearCommand: (
    command: YearSessionCommand,
    statePatch?: PartitionStatePatchInput,
    options?: { bumpDocumentRevision?: boolean; bumpOptionsRevision?: boolean },
  ) => Promise<SessionOperationResult>;
  scheduleDebouncedStateSave: (
    statePatch: PartitionStatePatchInput,
    options?: { bumpDocumentRevision?: boolean; bumpOptionsRevision?: boolean },
  ) => void;
  flushPendingSave: (targetYearKey?: YearKey) => Promise<SessionOperationResult | null>;
  retryFailedSave: () => Promise<SessionOperationResult | null>;
  applyConflictDraft: () => Promise<SessionOperationResult>;
  dismissConflictDraft: () => void;
  resetCurrentYear: () => Promise<SessionOperationResult>;
  pushHistorySnapshot: (snapshotPatch: PartitionStatePatchInput) => void;
  undo: () => Promise<SessionOperationResult>;
  redo: () => Promise<SessionOperationResult>;
  captureFence: (opts?: CaptureSessionFenceOptions) => CapturedSessionFence;
  verifyExportBeforeDownload: (
    fence: CapturedSessionFence,
    kind: DeliverableExportKind,
  ) => Promise<{ ok: true } | { ok: false; error: string }>;
}

function detectRequiresWorkerProbe(isProdOverride?: boolean): boolean {
  const metaEnv = (import.meta as unknown as { env?: { PROD?: boolean } }).env;
  const isProdBuild = isProdOverride ?? Boolean(metaEnv?.PROD);
  const standalone =
    typeof __ITEI_CANVAS_STANDALONE__ === 'boolean' ? __ITEI_CANVAS_STANDALONE__ : false;
  const proto = typeof window !== 'undefined' ? (window.location?.protocol ?? '') : '';
  const host = typeof window !== 'undefined' ? (window.location?.hostname ?? '') : '';
  const pathname = typeof window !== 'undefined' ? (window.location?.pathname ?? '') : '';
  const hasFetchMock =
    typeof (globalThis.fetch as unknown as { mock?: unknown })?.mock === 'object';

  return shouldRequireWorkerAuthProbe({
    isProdBuild,
    isCanvasStandalone: standalone,
    protocol: proto,
    hostname: host,
    pathname,
    hasFetchMock,
  });
}

function ensureError(err: unknown): string {
  const raw = err instanceof Error ? err.message : String(err ?? '');
  const trimmed = raw.trim();
  if (!trimmed) {
    return '错误：读取本地账号数据库失败，请稍后重试。';
  }
  return trimmed.startsWith('错误：') ? trimmed : `错误：${trimmed}`;
}

function makeEmptyLoadedPartition(
  accountScope: string,
  dbInstanceId: string,
  year: SummaryYear,
): LoadedYearPartitionV2 {
  return {
    state: createEmptyPartitionStateRecord({
      accountScope: accountScope || 'uninitialized',
      dbInstanceId,
      year,
    }),
    sources: null,
  };
}

export function useAnnualSession(options?: UseAnnualSessionOptions): UseAnnualSessionReturn {
  const senderId = options?.tabSenderId ?? getTabSenderId();
  const debounceMs = options?.autoSaveDebounceMs ?? SESSION_AUTO_SAVE_DEBOUNCE_MS;
  const onNavigateToUrl = options?.onNavigateToUrl;

  const requiresProbeInit = detectRequiresWorkerProbe(options?.isProdBuild);

  const fenceRef = useRef<SessionFenceController | null>(null);
  if (!fenceRef.current) {
    fenceRef.current = new SessionFenceController({ initialYearKey: yearKey(DEFAULT_SUMMARY_YEAR) });
    if (!requiresProbeInit) {
      fenceRef.current.setAuthenticatedAccount({
        accountScope: 'local-offline',
        dbInstanceId: null,
        yearKey: yearKey(DEFAULT_SUMMARY_YEAR),
      });
    }
  }

  const dirtyTrackerRef = useRef<DirtyYearSyncTracker | null>(null);
  if (!dirtyTrackerRef.current) {
    dirtyTrackerRef.current = new DirtyYearSyncTracker();
  }

  const [authStatus, setAuthStatus] = useState<AuthLifecycleStatus>(
    requiresProbeInit ? 'checking' : 'authenticated',
  );
  const [viewer, setViewer] = useState<(AuthenticatedViewerInfo | { authenticated: false }) | null>(
    null,
  );
  const [authGateState, setAuthGateState] = useState<AuthGateViewState | null>(null);
  const [accountScope, setAccountScope] = useState<string | null>(
    requiresProbeInit ? null : 'local-offline',
  );
  const [dbInstanceId, setDbInstanceId] = useState<string | null>(null);
  const [isHydrated, setIsHydrated] = useState<boolean>(false);
  const [canWriteDb, setCanWriteDb] = useState<boolean>(false);
  const [lockingYears, setLockingYears] = useState<Partial<Record<YearKey, boolean>>>({});
  const [isLoggingOut, setIsLoggingOut] = useState<boolean>(false);
  const [purgeIncomplete, setPurgeIncomplete] = useState<boolean>(false);
  const [llmConfigured, setLlmConfigured] = useState<boolean>(false);

  const [selectedYear, setSelectedYear] = useState<SummaryYear>(DEFAULT_SUMMARY_YEAR);
  const [partitionsByYear, setPartitionsByYear] = useState<
    Partial<Record<YearKey, LoadedYearPartitionV2>>
  >({});
  const [saveStatus, setSaveStatus] = useState<SessionSaveStatus>('idle');
  const [storeError, setStoreError] = useState<string | null>(null);
  const [isBusy, setIsBusyState] = useState<boolean>(false);
  const [conflictDraftsByYear, setConflictDraftsByYear] = useState<
    Partial<Record<YearKey, UnsavedConflictDraft>>
  >({});
  const [historyVersionTick, setHistoryVersionTick] = useState<number>(0);

  const accountScopeRef = useRef<string | null>(accountScope);
  accountScopeRef.current = accountScope;
  const dbInstanceIdRef = useRef<string | null>(dbInstanceId);
  dbInstanceIdRef.current = dbInstanceId;
  const isHydratedRef = useRef<boolean>(isHydrated);
  isHydratedRef.current = isHydrated;
  const canWriteDbRef = useRef<boolean>(false);
  const lockingYearsRef = useRef<Partial<Record<YearKey, boolean>>>({});
  const selectedYearRef = useRef<SummaryYear>(selectedYear);
  selectedYearRef.current = selectedYear;
  const partitionsRef = useRef<Partial<Record<YearKey, LoadedYearPartitionV2>>>(partitionsByYear);
  partitionsRef.current = partitionsByYear;
  const isBusyRef = useRef<boolean>(false);
  const isLoggingOutRef = useRef<boolean>(false);
  const isMountedRef = useRef<boolean>(true);
  const viewerSubjectRef = useRef<string | null>(null);
  const hasAuthenticatedRef = useRef<boolean>(!requiresProbeInit);
  const authUrlsRef = useRef<{ loginUrl: string; logoutUrl: string }>({
    loginUrl: '/sign-in',
    logoutUrl: '/logout',
  });
  const probeSeqRef = useRef<number>(0);

  // Per-year pending debounced writes & last failed write for retry
  const pendingDebouncedByYearRef = useRef<
    Map<
      YearKey,
      {
        timer: ReturnType<typeof setTimeout>;
        patch: PartitionStatePatchInput;
        bumpDocumentRevision: boolean;
        bumpOptionsRevision: boolean;
        capturedEpoch: number;
      }
    >
  >(new Map());

  const storeErrorRef = useRef<string | null>(storeError);
  storeErrorRef.current = storeError;
  const hydrationFailedRef = useRef<boolean>(false);
  const failedOperationRef = useRef<FailedOperationEntry | null>(null);
  const inFlightRetryRef = useRef<Promise<SessionOperationResult | null> | null>(null);
  const yearCommitMutexRef = useRef<Map<YearKey, Promise<unknown>>>(new Map());

  // 30-step in-memory Undo/Redo stack per active year
  const undoStackRef = useRef<SessionHistorySnapshot[]>([]);
  const redoStackRef = useRef<SessionHistorySnapshot[]>([]);

  useEffect(() => {
    isMountedRef.current = true;
    return () => {
      isMountedRef.current = false;
      for (const entry of pendingDebouncedByYearRef.current.values()) {
        clearTimeout(entry.timer);
      }
      pendingDebouncedByYearRef.current.clear();
    };
  }, []);

  const navigateTo = useCallback(
    (url: string) => {
      if (onNavigateToUrl) {
        onNavigateToUrl(url);
        return;
      }
      if (typeof window !== 'undefined' && typeof window.location?.assign === 'function') {
        window.location.assign(url);
      }
    },
    [onNavigateToUrl],
  );

  const clearInMemoryHistory = useCallback(() => {
    undoStackRef.current = [];
    redoStackRef.current = [];
    if (isMountedRef.current) {
      setHistoryVersionTick((t) => t + 1);
    }
  }, []);

  const cancelAllPendingDebouncedSaves = useCallback(() => {
    for (const entry of pendingDebouncedByYearRef.current.values()) {
      clearTimeout(entry.timer);
    }
    pendingDebouncedByYearRef.current.clear();
  }, []);

  const cancelPendingDebouncedSaveForYear = useCallback((yk: YearKey) => {
    const existing = pendingDebouncedByYearRef.current.get(yk);
    if (existing) {
      clearTimeout(existing.timer);
      pendingDebouncedByYearRef.current.delete(yk);
    }
  }, []);

  const updateCanWriteDb = useCallback((nextVal: boolean) => {
    canWriteDbRef.current = nextVal;
    if (isMountedRef.current) {
      setCanWriteDb(nextVal);
    }
  }, []);

  const updateStoreError = useCallback((nextErr: string | null) => {
    storeErrorRef.current = nextErr;
    if (isMountedRef.current) {
      setStoreError(nextErr);
    }
  }, []);

  const setYearLockInFlight = useCallback((yk: YearKey, inFlight: boolean) => {
    if (inFlight) {
      lockingYearsRef.current = { ...lockingYearsRef.current, [yk]: true };
    } else if (lockingYearsRef.current[yk]) {
      const next = { ...lockingYearsRef.current };
      delete next[yk];
      lockingYearsRef.current = next;
    }
    if (isMountedRef.current) {
      setLockingYears({ ...lockingYearsRef.current });
    }
  }, []);

  const clearConflictDraftForYear = useCallback((yk: YearKey) => {
    if (!isMountedRef.current) return;
    setConflictDraftsByYear((prev) => {
      if (!prev[yk]) return prev;
      const copy = { ...prev };
      delete copy[yk];
      return copy;
    });
  }, []);

  const resetAllInMemoryWorkspace = useCallback(() => {
    cancelAllPendingDebouncedSaves();
    failedOperationRef.current = null;
    hydrationFailedRef.current = false;
    storeErrorRef.current = null;
    canWriteDbRef.current = false;
    lockingYearsRef.current = {};
    clearInMemoryHistory();
    dirtyTrackerRef.current?.resetAll();
    partitionsRef.current = {};
    dbInstanceIdRef.current = null;
    isHydratedRef.current = false;
    selectedYearRef.current = DEFAULT_SUMMARY_YEAR;
    if (isMountedRef.current) {
      setCanWriteDb(false);
      setLockingYears({});
      setPartitionsByYear({});
      setDbInstanceId(null);
      setIsHydrated(false);
      setSelectedYear(DEFAULT_SUMMARY_YEAR);
      setSaveStatus('idle');
      setStoreError(null);
      setConflictDraftsByYear({});
      setIsBusyState(false);
    }
    isBusyRef.current = false;
  }, [cancelAllPendingDebouncedSaves, clearInMemoryHistory]);

  const syncLoadedPartitionToTrackers = useCallback(
    (yk: YearKey, part: LoadedYearPartitionV2, instanceId: string) => {
      fenceRef.current?.syncPartitionMeta(yk, {
        sessionEpoch: part.state.sessionEpoch,
        revision: part.state.revision,
        documentRevision: part.state.documentRevision,
        optionsRevision: part.state.optionsRevision,
      });
      dirtyTrackerRef.current?.markSynced(yk, part.state.sessionEpoch, part.state.revision);
      if (instanceId && dbInstanceIdRef.current !== instanceId) {
        dbInstanceIdRef.current = instanceId;
        if (isMountedRef.current) {
          setDbInstanceId(instanceId);
        }
      }
    },
    [],
  );

  const enqueueYearSerial = useCallback(
    <T,>(yk: YearKey, task: () => Promise<T>): Promise<T> => {
      const prev = yearCommitMutexRef.current.get(yk) ?? Promise.resolve();
      const next = prev.catch(() => undefined).then(task);
      yearCommitMutexRef.current.set(yk, next);
      return next;
    },
    [],
  );

  const reloadSingleYearFromDb = useCallback(
    async (yk: YearKey, preserveUnsavedForCompare = false): Promise<void> => {
      const scope = accountScopeRef.current;
      if (!scope) return;
      const pendingLocal = pendingDebouncedByYearRef.current.get(yk);
      if (pendingLocal && preserveUnsavedForCompare) {
        clearTimeout(pendingLocal.timer);
        pendingDebouncedByYearRef.current.delete(yk);
      }

      const res = await loadYearPartitionV2(scope, yk);
      if (!isMountedRef.current || accountScopeRef.current !== scope) return;

      if (res.status !== 'ok') {
        hydrationFailedRef.current = true;
        updateCanWriteDb(false);
        updateStoreError(`错误：${res.reason}`);
        setSaveStatus('failed');
        return;
      }

      const loadedPart =
        res.partition ??
        makeEmptyLoadedPartition(scope, res.meta.dbInstanceId, parseYearFromYearKey(yk));

      const prevKnown = partitionsRef.current[yk];
      const prevEpoch = prevKnown?.state.sessionEpoch ?? 0;
      if (loadedPart.state.sessionEpoch > prevEpoch) {
        clearConflictDraftForYear(yk);
      } else if (
        pendingLocal &&
        preserveUnsavedForCompare &&
        pendingLocal.capturedEpoch === loadedPart.state.sessionEpoch
      ) {
        setConflictDraftsByYear((prev) => ({
          ...prev,
          [yk]: {
            yearKey: yk,
            sessionEpoch: loadedPart.state.sessionEpoch,
            baseRevision: prevKnown?.state.revision ?? 0,
            remoteRevision: loadedPart.state.revision,
            localPatch: pendingLocal.patch,
            bumpDocumentRevision: pendingLocal.bumpDocumentRevision,
            bumpOptionsRevision: pendingLocal.bumpOptionsRevision,
            capturedAt: Date.now(),
          },
        }));
      }

      syncLoadedPartitionToTrackers(yk, loadedPart, res.meta.dbInstanceId);
      const nextMap = { ...partitionsRef.current, [yk]: loadedPart };
      partitionsRef.current = nextMap;
      setPartitionsByYear(nextMap);
      if (yk === yearKey(selectedYearRef.current)) {
        clearInMemoryHistory();
      }
    },
    [clearInMemoryHistory, syncLoadedPartitionToTrackers, updateCanWriteDb, updateStoreError],
  );

  const drainDirtyYearsIfIdle = useCallback(async () => {
    if (isBusyRef.current || !accountScopeRef.current || !isHydratedRef.current) return;
    const tracker = dirtyTrackerRef.current;
    if (!tracker) return;
    const dirtyList = tracker.getDirtyYears();
    for (const yk of dirtyList) {
      const hasPending = pendingDebouncedByYearRef.current.has(yk);
      if (hasPending) {
        continue;
      }
      await reloadSingleYearFromDb(yk, false);
    }
  }, [reloadSingleYearFromDb]);

  const setBusy = useCallback(
    (busy: boolean) => {
      isBusyRef.current = busy;
      if (isMountedRef.current) {
        setIsBusyState(busy);
      }
      if (!busy) {
        void drainDirtyYearsIfIdle();
      }
    },
    [drainDirtyYearsIfIdle],
  );

  // ============================================================================
  // 1. Health Probe & Auth Gate (S06)
  // ============================================================================
  const runHealthProbe = useCallback(
    async (trigger: 'initial' | 'visibilitychange' | 'manual') => {
      const fence = fenceRef.current!;
      if (!detectRequiresWorkerProbe(options?.isProdBuild)) {
        return;
      }
      if (isLoggingOutRef.current || !fence.canRunHealthProbe(trigger)) {
        return;
      }

      const seq = ++probeSeqRef.current;
      let storedSubject: string | null = null;
      try {
        storedSubject = window.sessionStorage?.getItem(ACTIVE_SUBJECT_STORAGE_KEY) ?? null;
      } catch {
        storedSubject = null;
      }

      let outcome;
      try {
        const res = await fetch(resolveAnnualApiUrl('/health'));
        if (!isMountedRef.current || probeSeqRef.current !== seq) return;
        let parsedBody: unknown = undefined;
        let invalidJson = false;
        try {
          parsedBody = await res.json();
        } catch {
          invalidJson = true;
        }
        if (!isMountedRef.current || probeSeqRef.current !== seq) return;

        if (
          parsedBody &&
          typeof parsedBody === 'object' &&
          !Array.isArray(parsedBody) &&
          res.ok
        ) {
          const b = parsedBody as { llmConfigured?: unknown; activeProvider?: unknown };
          const hasLlm =
            Boolean(b.llmConfigured) ||
            (typeof b.activeProvider === 'string' && b.activeProvider !== 'offline-deterministic');
          setLlmConfigured(hasLlm);
        }

        outcome = evaluateHealthProbeOutcome({
          hasAuthenticatedSession: hasAuthenticatedRef.current,
          currentSubject: viewerSubjectRef.current,
          currentAccountScope: accountScopeRef.current,
          storedSessionSubject: storedSubject,
          previousLoginUrl: authUrlsRef.current.loginUrl,
          previousLogoutUrl: authUrlsRef.current.logoutUrl,
          httpStatus: res.status,
          invalidJson,
          body: parsedBody,
        });
      } catch {
        if (!isMountedRef.current || probeSeqRef.current !== seq) return;
        outcome = evaluateHealthProbeOutcome({
          hasAuthenticatedSession: hasAuthenticatedRef.current,
          currentSubject: viewerSubjectRef.current,
          currentAccountScope: accountScopeRef.current,
          storedSessionSubject: storedSubject,
          previousLoginUrl: authUrlsRef.current.loginUrl,
          previousLogoutUrl: authUrlsRef.current.logoutUrl,
          networkError: true,
        });
      }

      authUrlsRef.current = {
        loginUrl: outcome.loginUrl,
        logoutUrl: outcome.logoutUrl,
      };

      if (outcome.kind === 'preserve_session') {
        return;
      }

      if (outcome.kind === 'gate') {
        hasAuthenticatedRef.current = false;
        viewerSubjectRef.current = null;
        accountScopeRef.current = null;
        fence.enterGateOrLogout({ lockLogout: false });
        try {
          window.sessionStorage?.removeItem(ACTIVE_SUBJECT_STORAGE_KEY);
        } catch {
          // ignore
        }
        resetAllInMemoryWorkspace();
        setAccountScope(null);
        setViewer({ authenticated: false });
        setAuthStatus(outcome.status);
        setAuthGateState({
          loginUrl: outcome.loginUrl,
          reason: outcome.status,
        });
        return;
      }

      // outcome.kind === 'authenticated'
      try {
        window.sessionStorage?.setItem(ACTIVE_SUBJECT_STORAGE_KEY, outcome.viewer.subject);
      } catch {
        // ignore
      }

      if (outcome.switchedAccount) {
        resetAllInMemoryWorkspace();
      }
      hasAuthenticatedRef.current = true;
      viewerSubjectRef.current = outcome.viewer.subject;
      accountScopeRef.current = outcome.accountScope;
      fence.setAuthenticatedAccount({
        accountScope: outcome.accountScope,
        dbInstanceId: outcome.switchedAccount ? null : dbInstanceIdRef.current,
        yearKey: yearKey(selectedYearRef.current),
      });
      setPurgeIncomplete(false);
      setAuthGateState(null);
      setAuthStatus('authenticated');
      setViewer(outcome.viewer);
      setAccountScope(outcome.accountScope);
    },
    [options?.isProdBuild, resetAllInMemoryWorkspace],
  );

  useEffect(() => {
    if (!detectRequiresWorkerProbe(options?.isProdBuild)) return;
    void runHealthProbe('initial');
  }, [options?.isProdBuild, runHealthProbe]);

  const retryHealthProbe = useCallback(() => {
    void runHealthProbe('manual');
  }, [runHealthProbe]);

  const navigateToLogin = useCallback(() => {
    const safeUrl = sanitizeSameOriginAuthPath(
      authGateState?.loginUrl ?? authUrlsRef.current.loginUrl,
      '/sign-in',
    );
    navigateTo(safeUrl);
  }, [authGateState?.loginUrl, navigateTo]);

  // ============================================================================
  // 2. Per-Account V2 Store Hydration (S04, S05, S06)
  // ============================================================================
  const hydrateAccountStore = useCallback(
    async (targetScope: string) => {
      const fence = fenceRef.current!;
      const startToken = fence.getState().sessionToken;
      isHydratedRef.current = false;
      updateCanWriteDb(false);
      setIsHydrated(false);
      updateStoreError(null);

      try {
        const loadRes = await loadAccountStoreV2(targetScope, { createIfMissing: true });
        if (
          !isMountedRef.current ||
          accountScopeRef.current !== targetScope ||
          fence.getState().sessionToken !== startToken ||
          fence.isLogoutLocked()
        ) {
          return;
        }

        if (loadRes.status !== 'ok') {
          hydrationFailedRef.current = true;
          updateCanWriteDb(false);
          updateStoreError(`错误：${loadRes.reason}`);
          setSaveStatus('failed');
          isHydratedRef.current = true;
          setIsHydrated(true);
          return;
        }

        const queuedYearKey = fence.consumePendingHydrationYear();
        const targetYear: SummaryYear = queuedYearKey
          ? parseYearFromYearKey(queuedYearKey)
          : loadRes.meta.selectedYear;
        const targetYearKey = yearKey(targetYear);

        fence.setAuthenticatedAccount({
          accountScope: targetScope,
          dbInstanceId: loadRes.meta.dbInstanceId,
          yearKey: targetYearKey,
        });
        dbInstanceIdRef.current = loadRes.meta.dbInstanceId;
        setDbInstanceId(loadRes.meta.dbInstanceId);

        const nextPartitions: Partial<Record<YearKey, LoadedYearPartitionV2>> = {
          ...loadRes.partitions,
        };
        let rebuildWarning: string | null = null;
        for (const yr of SUMMARY_YEARS) {
          const yk = yearKey(yr);
          const loadedPart = nextPartitions[yk];
          if (!loadedPart || !needsLegacyEngineRebuild(loadedPart, loadRes.meta)) continue;

          const rebuilt = await rebuildMigratedPartitionWithEngine(loadedPart);
          if (
            !isMountedRef.current ||
            accountScopeRef.current !== targetScope ||
            fence.getState().sessionToken !== startToken ||
            fence.isLogoutLocked()
          ) {
            return;
          }

          if (rebuilt.status === 'ok') {
            const rebuildPatch: PartitionStatePatchInput = {
              ...rebuilt.statePatch,
              needsEngineRebuild: false,
            };
            const casRes = await commitYearPartitionCas({
              accountScope: targetScope,
              yearKey: yk,
              expectedDbInstanceId: loadRes.meta.dbInstanceId,
              requireExistingDbInstance: true,
              expectedSessionEpoch: loadedPart.state.sessionEpoch,
              expectedRevision: loadedPart.state.revision,
              statePatch: rebuildPatch,
            });
            if (
              !isMountedRef.current ||
              accountScopeRef.current !== targetScope ||
              fence.getState().sessionToken !== startToken ||
              fence.isLogoutLocked()
            ) {
              return;
            }
            if (casRes.ok) {
              nextPartitions[yk] = { state: casRes.stateRecord, sources: loadedPart.sources };
              broadcastAccountSync({
                type: 'PARTITION_UPDATED',
                accountScope: targetScope,
                dbInstanceId: casRes.dbInstanceId,
                yearKey: yk,
                sessionEpoch: casRes.stateRecord.sessionEpoch,
                revision: casRes.stateRecord.revision,
                documentRevision: casRes.stateRecord.documentRevision,
                optionsRevision: casRes.stateRecord.optionsRevision,
                senderId,
              });
            } else if (casRes.reason === 'cas_conflict' || casRes.reason === 'epoch_mismatch') {
              const latest = await loadYearPartitionV2(targetScope, yk);
              if (latest.status === 'ok' && latest.partition) {
                nextPartitions[yk] = latest.partition;
              }
            } else {
              nextPartitions[yk] = {
                state: { ...loadedPart.state, ...rebuildPatch },
                sources: loadedPart.sources,
              };
              rebuildWarning = '错误：历史缓存重建结果未能写入本地存储，请及时导出备份。';
            }
          } else {
            const markRes = await markMigratedYearRecoveryCas({
              accountScope: targetScope,
              yearKey: yk,
              expectedDbInstanceId: loadRes.meta.dbInstanceId,
              requireExistingDbInstance: true,
              expectedSessionEpoch: loadedPart.state.sessionEpoch,
              expectedRevision: loadedPart.state.revision,
              reason: rebuilt.reason,
            });
            if (
              !isMountedRef.current ||
              accountScopeRef.current !== targetScope ||
              fence.getState().sessionToken !== startToken ||
              fence.isLogoutLocked()
            ) {
              return;
            }
            if (markRes.ok) {
              nextPartitions[yk] = { state: markRes.stateRecord, sources: loadedPart.sources };
              broadcastAccountSync({
                type: 'PARTITION_UPDATED',
                accountScope: targetScope,
                dbInstanceId: markRes.dbInstanceId,
                yearKey: yk,
                sessionEpoch: markRes.stateRecord.sessionEpoch,
                revision: markRes.stateRecord.revision,
                documentRevision: markRes.stateRecord.documentRevision,
                optionsRevision: markRes.stateRecord.optionsRevision,
                senderId,
              });
            } else if (markRes.reason === 'cas_conflict' || markRes.reason === 'epoch_mismatch') {
              const latest = await loadYearPartitionV2(targetScope, yk);
              if (latest.status === 'ok' && latest.partition) {
                nextPartitions[yk] = latest.partition;
              }
            } else {
              nextPartitions[yk] = {
                state: {
                  ...loadedPart.state,
                  state: {
                    status: 'recoveryRequired',
                    previousMode: getYearTrackMode(loadedPart.state.state),
                    reason: rebuilt.reason,
                  },
                  needsEngineRebuild: false,
                },
                sources: loadedPart.sources,
              };
              rebuildWarning = '错误：历史缓存恢复标记未能写入本地存储，请及时重试或重置该年度。';
            }
          }
        }

        dirtyTrackerRef.current?.resetAll();
        for (const yr of SUMMARY_YEARS) {
          const yk = yearKey(yr);
          const p = nextPartitions[yk];
          if (p) {
            syncLoadedPartitionToTrackers(yk, p, loadRes.meta.dbInstanceId);
          }
        }

        partitionsRef.current = nextPartitions;
        setPartitionsByYear(nextPartitions);
        selectedYearRef.current = targetYear;
        setSelectedYear(targetYear);
        hydrationFailedRef.current = false;
        if (rebuildWarning) {
          updateStoreError(rebuildWarning);
        }
        updateCanWriteDb(true);
        isHydratedRef.current = true;
        setIsHydrated(true);

        if (!loadRes.isEmpty) {
          setSaveStatus(rebuildWarning ? 'failed' : 'saved');
        } else {
          setSaveStatus('idle');
        }

        if (queuedYearKey && parseYearFromYearKey(queuedYearKey) !== loadRes.meta.selectedYear) {
          void updateSelectedYearMeta(targetScope, targetYear, loadRes.meta.dbInstanceId);
        }
      } catch (err) {
        if (
          !isMountedRef.current ||
          accountScopeRef.current !== targetScope ||
          fence.getState().sessionToken !== startToken ||
          fence.isLogoutLocked()
        ) {
          return;
        }
        hydrationFailedRef.current = true;
        updateCanWriteDb(false);
        updateStoreError(ensureError(err));
        setSaveStatus('failed');
        isHydratedRef.current = true;
        setIsHydrated(true);
      }
    },
    [senderId, syncLoadedPartitionToTrackers, updateCanWriteDb, updateStoreError],
  );

  useEffect(() => {
    if (!accountScope) {
      resetAllInMemoryWorkspace();
      return;
    }
    void hydrateAccountStore(accountScope);
  }, [accountScope, hydrateAccountStore, resetAllInMemoryWorkspace]);

  const retryHydration = useCallback(async () => {
    if (!accountScopeRef.current) return;
    await hydrateAccountStore(accountScopeRef.current);
  }, [hydrateAccountStore]);

  // ============================================================================
  // 3. Per-Year CAS Commits, Lock, Reset & Debounced Save (S01–S04)
  // ============================================================================
  const executeCasWrite = useCallback(
    async (params: {
      yearKey: YearKey;
      statePatch?: PartitionStatePatchInput;
      sourcesPatch?: PartitionSourcesPatchInput | null;
      bumpDocumentRevision?: boolean;
      bumpOptionsRevision?: boolean;
      preserveConflictDraft?: boolean;
      errorPrefix?: string;
      expectedAccountScope?: string;
      expectedDbInstanceId?: string | null;
      expectedSessionEpoch?: number;
      expectedWorkspaceEpoch?: number;
      fence?: CapturedSessionFence;
      prepareInMutex?: (
        liveLoaded: LoadedYearPartitionV2 | undefined,
      ) =>
        | {
            ok: true;
            statePatch?: PartitionStatePatchInput;
            sourcesPatch?: PartitionSourcesPatchInput | null;
          }
        | {
            ok: false;
            reason: SessionOperationResult['reason'];
            error: string;
          };
    }): Promise<SessionOperationResult> => {
      const scope = accountScopeRef.current;
      const fence = fenceRef.current!;
      if (!scope || !isHydratedRef.current || fence.isLogoutLocked()) {
        return { ok: false, reason: 'not_ready', error: '错误：会话尚未就绪，无法写入本地存储。' };
      }
      if (!canWriteDbRef.current) {
        return {
          ok: false,
          reason: 'storage_unavailable',
          error: storeErrorRef.current ?? '错误：当前数据库处于保护只读状态，请先重试恢复。',
        };
      }

      return enqueueYearSerial(params.yearKey, async () => {
        if (
          accountScopeRef.current !== scope ||
          fence.isLogoutLocked() ||
          (params.fence && !params.fence.isValid()) ||
          (params.expectedAccountScope !== undefined &&
            params.expectedAccountScope !== accountScopeRef.current) ||
          (params.expectedDbInstanceId !== undefined &&
            params.expectedDbInstanceId !== dbInstanceIdRef.current) ||
          (params.expectedWorkspaceEpoch !== undefined &&
            params.expectedWorkspaceEpoch !== fence.getState().workspaceEpoch)
        ) {
          return { ok: false, reason: 'fence_invalid', error: '错误：会话已变更，操作已取消。' };
        }

        const currentLoaded = partitionsRef.current[params.yearKey];
        if (
          params.expectedSessionEpoch !== undefined &&
          params.expectedSessionEpoch !== (currentLoaded?.state.sessionEpoch ?? 0)
        ) {
          return {
            ok: false,
            reason: 'epoch_mismatch',
            error: '错误：会话代次已变更，操作已取消。',
          };
        }
        let resolvedStatePatch = params.statePatch;
        let resolvedSourcesPatch = params.sourcesPatch;
        if (params.prepareInMutex) {
          const prepared = params.prepareInMutex(currentLoaded);
          if (!prepared.ok) {
            return {
              ok: false,
              reason: prepared.reason,
              error: prepared.error,
            };
          }
          if (prepared.statePatch !== undefined) {
            resolvedStatePatch = prepared.statePatch;
          }
          if (prepared.sourcesPatch !== undefined) {
            resolvedSourcesPatch = prepared.sourcesPatch;
          }
        }

        const expectedEpoch = currentLoaded?.state.sessionEpoch ?? 0;
        const expectedRevision = currentLoaded?.state.revision ?? 0;
        const expectedInstance = dbInstanceIdRef.current ?? undefined;

        if (isMountedRef.current) {
          setSaveStatus('saving');
        }

        const casRes = await commitYearPartitionCas({
          accountScope: scope,
          yearKey: params.yearKey,
          expectedDbInstanceId: expectedInstance,
          requireExistingDbInstance: Boolean(expectedInstance),
          expectedSessionEpoch: expectedEpoch,
          expectedRevision,
          statePatch: resolvedStatePatch,
          sourcesPatch: resolvedSourcesPatch,
          bumpDocumentRevision: params.bumpDocumentRevision,
          bumpOptionsRevision: params.bumpOptionsRevision,
        });

        if (!isMountedRef.current || accountScopeRef.current !== scope || fence.isLogoutLocked()) {
          return { ok: false, reason: 'fence_invalid', error: '错误：会话已失效。' };
        }

        if (casRes.ok) {
          failedOperationRef.current = null;
          const nextLoaded: LoadedYearPartitionV2 = {
            state: casRes.stateRecord,
            sources:
              resolvedSourcesPatch !== undefined
                ? casRes.sourcesRecord
                : (currentLoaded?.sources ?? casRes.sourcesRecord),
          };
          syncLoadedPartitionToTrackers(params.yearKey, nextLoaded, casRes.dbInstanceId);
          const nextMap = { ...partitionsRef.current, [params.yearKey]: nextLoaded };
          partitionsRef.current = nextMap;
          setPartitionsByYear(nextMap);
          clearConflictDraftForYear(params.yearKey);
          updateStoreError(null);
          setSaveStatus('saved');

          broadcastAccountSync({
            type: 'PARTITION_UPDATED',
            accountScope: scope,
            dbInstanceId: casRes.dbInstanceId,
            yearKey: params.yearKey,
            sessionEpoch: casRes.stateRecord.sessionEpoch,
            revision: casRes.stateRecord.revision,
            documentRevision: casRes.stateRecord.documentRevision,
            optionsRevision: casRes.stateRecord.optionsRevision,
            senderId,
          });

          return { ok: true, stateRecord: casRes.stateRecord };
        }

        // CAS conflict / stale epoch / already locked -> reload committed DB state!
        if (
          casRes.reason === 'cas_conflict' ||
          casRes.reason === 'epoch_mismatch' ||
          casRes.reason === 'mode_mismatch' ||
          casRes.reason === 'sources_locked'
        ) {
          if (casRes.reason === 'epoch_mismatch') {
            clearConflictDraftForYear(params.yearKey);
          } else if (
            params.preserveConflictDraft &&
            casRes.reason === 'cas_conflict' &&
            resolvedStatePatch
          ) {
            setConflictDraftsByYear((prev) => ({
              ...prev,
              [params.yearKey]: {
                yearKey: params.yearKey,
                sessionEpoch: expectedEpoch,
                baseRevision: expectedRevision,
                remoteRevision: casRes.currentState?.revision ?? expectedRevision + 1,
                localPatch: resolvedStatePatch!,
                bumpDocumentRevision: Boolean(params.bumpDocumentRevision),
                bumpOptionsRevision: Boolean(params.bumpOptionsRevision),
                capturedAt: Date.now(),
              },
            }));
          }
          await reloadSingleYearFromDb(params.yearKey, false);
          setSaveStatus('saved');
          return {
            ok: false,
            reason: casRes.reason,
            error: '错误：其他标签页已提交更新，已同步为最新已提交状态。',
          };
        }

        if (casRes.reason === 'unsupported_version' || casRes.reason === 'upgrade_blocked') {
          updateCanWriteDb(false);
        }

        const expectedInstanceForEntry = expectedInstance ?? null;
        failedOperationRef.current = {
          accountScope: scope,
          dbInstanceId: expectedInstanceForEntry,
          yearKey: params.yearKey,
          sessionEpoch: expectedEpoch,
          kind: 'cas_write',
          run: () =>
            executeCasWrite({
              ...params,
              expectedAccountScope: scope,
              expectedDbInstanceId: expectedInstanceForEntry,
              expectedSessionEpoch: expectedEpoch,
            }),
        };
        setSaveStatus('failed');
        const msg = params.errorPrefix ?? '错误：本地保存未完成，请重试。';
        updateStoreError(msg);
        return {
          ok: false,
          reason: casRes.reason,
          error: msg,
        };
      });
    },
    [
      clearConflictDraftForYear,
      enqueueYearSerial,
      reloadSingleYearFromDb,
      senderId,
      syncLoadedPartitionToTrackers,
      updateCanWriteDb,
      updateStoreError,
    ],
  );

  const flushPendingSave = useCallback(
    async (targetYearKey?: YearKey): Promise<SessionOperationResult | null> => {
      const yk = targetYearKey ?? yearKey(selectedYearRef.current);
      const pending = pendingDebouncedByYearRef.current.get(yk);
      if (!pending) return null;
      clearTimeout(pending.timer);
      pendingDebouncedByYearRef.current.delete(yk);

      const currentEpoch = partitionsRef.current[yk]?.state.sessionEpoch ?? 0;
      if (pending.capturedEpoch !== currentEpoch) {
        return { ok: false, reason: 'epoch_mismatch', error: '错误：会话代次已变更。' };
      }

      return executeCasWrite({
        yearKey: yk,
        statePatch: pending.patch,
        bumpDocumentRevision: pending.bumpDocumentRevision,
        bumpOptionsRevision: pending.bumpOptionsRevision,
        preserveConflictDraft: true,
      });
    },
    [executeCasWrite],
  );

  const scheduleDebouncedStateSave = useCallback(
    (
      statePatch: PartitionStatePatchInput,
      opts?: { bumpDocumentRevision?: boolean; bumpOptionsRevision?: boolean },
    ) => {
      const yk = yearKey(selectedYearRef.current);
      const scope = accountScopeRef.current;
      if (!scope || !isHydratedRef.current || fenceRef.current?.isLogoutLocked()) return;

      const currentLoaded = partitionsRef.current[yk];
      const currentEpoch = currentLoaded?.state.sessionEpoch ?? 0;
      const existing = pendingDebouncedByYearRef.current.get(yk);
      if (existing) {
        clearTimeout(existing.timer);
      }

      const mergedPatch: PartitionStatePatchInput =
        existing && existing.capturedEpoch === currentEpoch
          ? { ...existing.patch, ...statePatch }
          : statePatch;
      const bumpDoc = Boolean(existing?.bumpDocumentRevision || opts?.bumpDocumentRevision);
      const bumpOpt = Boolean(existing?.bumpOptionsRevision || opts?.bumpOptionsRevision);

      // Optimistically reflect draft text in local React view while waiting for 180ms commit
      if (currentLoaded) {
        const optimisticState: PersistedPartitionStateRecord = {
          ...currentLoaded.state,
          ...mergedPatch,
          state: currentLoaded.state.state, // state transitions must NEVER go through debounce
        };
        const nextMap = {
          ...partitionsRef.current,
          [yk]: {
            state: optimisticState,
            sources: currentLoaded.sources,
          },
        };
        partitionsRef.current = nextMap;
        setPartitionsByYear(nextMap);
      }

      setSaveStatus('saving');
      const timer = setTimeout(() => {
        pendingDebouncedByYearRef.current.delete(yk);
        void executeCasWrite({
          yearKey: yk,
          statePatch: mergedPatch,
          bumpDocumentRevision: bumpDoc,
          bumpOptionsRevision: bumpOpt,
          preserveConflictDraft: true,
        });
      }, debounceMs);

      pendingDebouncedByYearRef.current.set(yk, {
        timer,
        patch: mergedPatch,
        bumpDocumentRevision: bumpDoc,
        bumpOptionsRevision: bumpOpt,
        capturedEpoch: currentEpoch,
      });
    },
    [debounceMs, executeCasWrite],
  );

  const commitSourcesInUploading = useCallback(
    async (
      sourcesPatch: PartitionSourcesPatchInput | null,
      statePatch?: PartitionStatePatchInput,
      commitOpts?: CommitSourcesOptions,
    ): Promise<SessionOperationResult> => {
      const yk = commitOpts?.targetYearKey ?? yearKey(selectedYearRef.current);
      const validateCommitOpts = (
        liveLoaded: LoadedYearPartitionV2 | undefined,
      ):
        | { ok: true }
        | { ok: false; reason: SessionOperationResult['reason']; error: string } => {
        if (commitOpts?.fence && !commitOpts.fence.isValid()) {
          return {
            ok: false,
            reason: 'fence_invalid',
            error: '错误：上传期间会话或年度已变更，已取消写入。',
          };
        }
        if (commitOpts?.targetYearKey && commitOpts.targetYearKey !== yearKey(selectedYearRef.current)) {
          return {
            ok: false,
            reason: 'fence_invalid',
            error: '错误：上传期间目标年度已变更，已取消写入。',
          };
        }
        if (
          commitOpts?.expectedAccountScope !== undefined &&
          commitOpts.expectedAccountScope !== accountScopeRef.current
        ) {
          return {
            ok: false,
            reason: 'fence_invalid',
            error: '错误：上传期间账号已变更，已取消写入。',
          };
        }
        if (
          commitOpts?.expectedDbInstanceId !== undefined &&
          commitOpts.expectedDbInstanceId !== dbInstanceIdRef.current
        ) {
          return {
            ok: false,
            reason: 'fence_invalid',
            error: '错误：上传期间数据库实例已变更，已取消写入。',
          };
        }
        if (
          commitOpts?.expectedWorkspaceEpoch !== undefined &&
          commitOpts.expectedWorkspaceEpoch !== fenceRef.current?.getState().workspaceEpoch
        ) {
          return {
            ok: false,
            reason: 'fence_invalid',
            error: '错误：上传期间工作区代次已变更，已取消写入。',
          };
        }
        if (
          commitOpts?.expectedSessionEpoch !== undefined &&
          commitOpts.expectedSessionEpoch !== (liveLoaded?.state.sessionEpoch ?? 0)
        ) {
          return {
            ok: false,
            reason: 'epoch_mismatch',
            error: '错误：上传期间会话代次已变更，已取消写入。',
          };
        }
        return { ok: true };
      };

      const syncCheck = validateCommitOpts(partitionsRef.current[yk]);
      if (!syncCheck.ok) {
        return syncCheck;
      }
      if (lockingYearsRef.current[yk]) {
        return {
          ok: false,
          reason: 'sources_locked',
          error: '错误：当前年度正在确认锁定中，禁止修改源文件。',
        };
      }
      cancelPendingDebouncedSaveForYear(yk);
      return executeCasWrite({
        yearKey: yk,
        sourcesPatch,
        expectedAccountScope: commitOpts?.expectedAccountScope,
        expectedDbInstanceId: commitOpts?.expectedDbInstanceId,
        expectedSessionEpoch: commitOpts?.expectedSessionEpoch,
        expectedWorkspaceEpoch: commitOpts?.expectedWorkspaceEpoch,
        fence: commitOpts?.fence,
        prepareInMutex: (liveLoaded) => {
          const mutexCheck = validateCommitOpts(liveLoaded);
          if (!mutexCheck.ok) {
            return mutexCheck;
          }
          const liveState = liveLoaded?.state.state ?? { status: 'uploading' };
          const check = transitionYearSessionState(liveState, { type: 'MUTATE_SOURCE_FILES' });
          if (!check.ok) {
            return { ok: false, reason: 'sources_locked', error: check.error };
          }
          return {
            ok: true,
            statePatch: {
              ...(statePatch ?? {}),
              state: { status: 'uploading' },
            },
          };
        },
        errorPrefix: '错误：源文件保存未完成，请重试。',
      });
    },
    [cancelPendingDebouncedSaveForYear, executeCasWrite],
  );

  const lockCurrentYearTrack = useCallback(
    async (
      mode: LockedTrackMode,
      lockOpts?: {
        hasPendingSourceOps?: boolean;
        sourcesPatch?: PartitionSourcesPatchInput;
        statePatch?: PartitionStatePatchInput;
      },
    ): Promise<SessionOperationResult> => {
      const yk = yearKey(selectedYearRef.current);
      if (lockingYearsRef.current[yk]) {
        return {
          ok: false,
          reason: 'invalid_command',
          error: '错误：当前年度正在确认锁定中，请勿重复提交。',
        };
      }
      cancelPendingDebouncedSaveForYear(yk);

      // Normalize any empty fileHash on incoming sourcesPatch so manifestHash matches commitYearPartitionCas
      let normalizedSourcesPatch: PartitionSourcesPatchInput | undefined = lockOpts?.sourcesPatch;
      if (lockOpts?.sourcesPatch?.filesByMonth) {
        const normalizedFiles: Partial<Record<number, PersistedSourceMonthRecord>> = {};
        for (const [mStr, rec] of Object.entries(lockOpts.sourcesPatch.filesByMonth)) {
          if (!rec) continue;
          const m = Number(mStr);
          const bytes = rec.buffer instanceof Uint8Array ? rec.buffer : new Uint8Array(rec.buffer);
          normalizedFiles[m] = {
            ...rec,
            buffer: bytes,
            fileHash:
              typeof rec.fileHash === 'string' && rec.fileHash.length > 0
                ? rec.fileHash
                : computeBufferContentHash(bytes),
          };
        }
        normalizedSourcesPatch = {
          ...lockOpts.sourcesPatch,
          filesByMonth: normalizedFiles,
        };
      }

      setYearLockInFlight(yk, true);
      try {
        const res = await executeCasWrite({
          yearKey: yk,
          sourcesPatch: normalizedSourcesPatch,
          prepareInMutex: (liveLoaded) => {
            const liveState = liveLoaded?.state.state ?? { status: 'uploading' };
            const effectiveFiles =
              normalizedSourcesPatch?.filesByMonth ?? liveLoaded?.sources?.filesByMonth ?? {};
            const validMonthCount = Object.values(effectiveFiles).filter(
              (f) => f && f.buffer && f.buffer.byteLength > 0,
            ).length;

            const cmd: YearSessionCommand =
              mode === 'quick'
                ? {
                    type: 'CONFIRM_QUICK_LOCK',
                    validMonthCount,
                    hasPendingSourceOps: lockOpts?.hasPendingSourceOps,
                  }
                : {
                    type: 'CONFIRM_ADVANCED_LOCK',
                    validMonthCount,
                    hasPendingSourceOps: lockOpts?.hasPendingSourceOps,
                  };

            const trans = transitionYearSessionState(liveState, cmd);
            if (!trans.ok) {
              return { ok: false, reason: 'invalid_command', error: trans.error };
            }

            const manifestHash = computeSourceManifestHash(effectiveFiles);
            return {
              ok: true,
              sourcesPatch: normalizedSourcesPatch,
              statePatch: {
                ...(lockOpts?.statePatch ?? {}),
                state: trans.state,
                sourceManifestHash: manifestHash,
              },
            };
          },
          bumpDocumentRevision: true,
          errorPrefix: '错误：锁定未保存',
        });

        if (res.ok) {
          clearInMemoryHistory();
        }
        return res;
      } finally {
        setYearLockInFlight(yk, false);
      }
    },
    [cancelPendingDebouncedSaveForYear, clearInMemoryHistory, executeCasWrite, setYearLockInFlight],
  );

  const commitYearCommand = useCallback(
    async (
      command: YearSessionCommand,
      statePatch?: PartitionStatePatchInput,
      cmdOpts?: { bumpDocumentRevision?: boolean; bumpOptionsRevision?: boolean },
    ): Promise<SessionOperationResult> => {
      const yk = yearKey(selectedYearRef.current);
      const flushRes = await flushPendingSave(yk);
      if (flushRes && !flushRes.ok) {
        return flushRes;
      }

      return executeCasWrite({
        yearKey: yk,
        prepareInMutex: (liveLoaded) => {
          const liveState = liveLoaded?.state.state ?? { status: 'uploading' };
          const liveDocRev =
            (liveLoaded?.state.documentRevision ?? 0) + (cmdOpts?.bumpDocumentRevision ? 1 : 0);
          const effectiveCommand: YearSessionCommand =
            command.type === 'FINALIZE_QUICK_RESULT' || command.type === 'FINALIZE_ADVANCED_WORD'
              ? { ...command, documentRevision: liveDocRev }
              : command;

          const trans = transitionYearSessionState(liveState, effectiveCommand);
          if (!trans.ok) {
            return { ok: false, reason: 'invalid_command', error: trans.error };
          }
          return {
            ok: true,
            statePatch: {
              ...(statePatch ?? {}),
              state: trans.state,
            },
          };
        },
        bumpDocumentRevision: cmdOpts?.bumpDocumentRevision,
        bumpOptionsRevision: cmdOpts?.bumpOptionsRevision,
      });
    },
    [executeCasWrite, flushPendingSave],
  );

  const executeResetYear = useCallback(
    async (target: {
      accountScope: string;
      expectedDbInstanceId: string | null;
      yearKey: YearKey;
      expectedSessionEpoch: number;
    }): Promise<SessionOperationResult> => {
      const fence = fenceRef.current!;
      if (!target.accountScope || !isHydratedRef.current || fence.isLogoutLocked()) {
        return { ok: false, reason: 'not_ready', error: '错误：会话尚未就绪，无法重置。' };
      }
      if (
        accountScopeRef.current !== target.accountScope ||
        dbInstanceIdRef.current !== target.expectedDbInstanceId ||
        yearKey(selectedYearRef.current) !== target.yearKey
      ) {
        return {
          ok: false,
          reason: 'fence_invalid',
          error: '错误：重置目标年度或会话已变更，已取消操作。',
        };
      }
      if (!canWriteDbRef.current) {
        return {
          ok: false,
          reason: 'storage_unavailable',
          error: storeErrorRef.current ?? '错误：当前数据库处于保护状态，暂时无法写入。',
        };
      }

      cancelPendingDebouncedSaveForYear(target.yearKey);

      return enqueueYearSerial(target.yearKey, async () => {
        if (
          !isMountedRef.current ||
          accountScopeRef.current !== target.accountScope ||
          dbInstanceIdRef.current !== target.expectedDbInstanceId ||
          yearKey(selectedYearRef.current) !== target.yearKey ||
          fence.isLogoutLocked()
        ) {
          return {
            ok: false,
            reason: 'fence_invalid',
            error: '错误：重置目标年度或会话已变更，已取消操作。',
          };
        }
        const liveEpoch = partitionsRef.current[target.yearKey]?.state.sessionEpoch ?? 0;
        if (liveEpoch !== target.expectedSessionEpoch) {
          return {
            ok: false,
            reason: 'epoch_mismatch',
            error: '错误：当前年度会话代次已变更，已取消重置。',
          };
        }

        const expectedInstance = target.expectedDbInstanceId ?? undefined;
        setSaveStatus('saving');

        const resetRes = await resetYearPartitionCas({
          accountScope: target.accountScope,
          yearKey: target.yearKey,
          expectedDbInstanceId: expectedInstance,
          requireExistingDbInstance: Boolean(expectedInstance),
          expectedSessionEpoch: target.expectedSessionEpoch,
        });

        if (
          !isMountedRef.current ||
          accountScopeRef.current !== target.accountScope ||
          fence.isLogoutLocked()
        ) {
          return { ok: false, reason: 'fence_invalid', error: '错误：会话已失效。' };
        }

        if (!resetRes.ok) {
          if (resetRes.reason === 'unsupported_version' || resetRes.reason === 'upgrade_blocked') {
            hydrationFailedRef.current = true;
            updateCanWriteDb(false);
          }
          failedOperationRef.current = {
            accountScope: target.accountScope,
            dbInstanceId: target.expectedDbInstanceId,
            yearKey: target.yearKey,
            sessionEpoch: target.expectedSessionEpoch,
            kind: 'reset_year',
            run: () => executeResetYear(target),
          };
          setSaveStatus('failed');
          updateStoreError('错误：重新开始未保存，请重试。');
          return {
            ok: false,
            reason: resetRes.reason,
            error: '错误：重新开始未保存，请重试。',
          };
        }

        failedOperationRef.current = null;
        fence.recordPartitionReset(target.yearKey, resetRes.stateRecord.sessionEpoch);
        dirtyTrackerRef.current?.markSynced(target.yearKey, resetRes.stateRecord.sessionEpoch, 0);
        clearInMemoryHistory();

        const freshLoaded: LoadedYearPartitionV2 = {
          state: resetRes.stateRecord,
          sources: null,
        };
        const nextMap = { ...partitionsRef.current, [target.yearKey]: freshLoaded };
        partitionsRef.current = nextMap;
        setPartitionsByYear(nextMap);
        setConflictDraftsByYear((prev) => {
          if (!prev[target.yearKey]) return prev;
          const copy = { ...prev };
          delete copy[target.yearKey];
          return copy;
        });
        updateStoreError(null);
        setSaveStatus('saved');

        broadcastAccountSync({
          type: 'PARTITION_RESET',
          accountScope: target.accountScope,
          dbInstanceId: resetRes.dbInstanceId,
          yearKey: target.yearKey,
          sessionEpoch: resetRes.stateRecord.sessionEpoch,
          revision: 0,
          senderId,
        });

        return { ok: true, stateRecord: resetRes.stateRecord };
      });
    },
    [
      cancelPendingDebouncedSaveForYear,
      clearInMemoryHistory,
      enqueueYearSerial,
      senderId,
      updateCanWriteDb,
      updateStoreError,
    ],
  );

  const resetCurrentYear = useCallback(async (): Promise<SessionOperationResult> => {
    const scope = accountScopeRef.current;
    const fence = fenceRef.current!;
    const yk = yearKey(selectedYearRef.current);
    if (!scope || !isHydratedRef.current || fence.isLogoutLocked()) {
      return { ok: false, reason: 'not_ready', error: '错误：会话尚未就绪，无法重置。' };
    }
    return executeResetYear({
      accountScope: scope,
      expectedDbInstanceId: dbInstanceIdRef.current,
      yearKey: yk,
      expectedSessionEpoch: partitionsRef.current[yk]?.state.sessionEpoch ?? 0,
    });
  }, [executeResetYear]);

  const retryFailedSave = useCallback(async (): Promise<SessionOperationResult | null> => {
    if (inFlightRetryRef.current) {
      return inFlightRetryRef.current;
    }
    const needsHydrationRecovery =
      hydrationFailedRef.current ||
      (isHydratedRef.current &&
        !canWriteDbRef.current &&
        Boolean(accountScopeRef.current) &&
        !fenceRef.current?.isLogoutLocked());
    if (needsHydrationRecovery) {
      const promise = (async (): Promise<SessionOperationResult> => {
        await retryHydration();
        if (canWriteDbRef.current) {
          failedOperationRef.current = null;
          return { ok: true };
        }
        return {
          ok: false,
          reason: 'storage_unavailable',
          error: storeErrorRef.current ?? '错误：数据库读取仍未恢复，请稍后重试。',
        };
      })().finally(() => {
        inFlightRetryRef.current = null;
      });
      inFlightRetryRef.current = promise;
      return promise;
    }
    const entry = failedOperationRef.current;
    if (!entry) {
      return null;
    }
    failedOperationRef.current = null;
    const currentScope = accountScopeRef.current;
    const currentDbId = dbInstanceIdRef.current;
    const currentYk = yearKey(selectedYearRef.current);
    const liveSessionEpoch = partitionsRef.current[currentYk]?.state.sessionEpoch ?? 0;
    const matches =
      entry.accountScope === currentScope &&
      entry.dbInstanceId === currentDbId &&
      entry.yearKey === currentYk &&
      entry.sessionEpoch === liveSessionEpoch &&
      !fenceRef.current?.isLogoutLocked();
    if (!matches) {
      if (canWriteDbRef.current && !hydrationFailedRef.current) {
        const targetRev = partitionsRef.current[currentYk]?.state.revision ?? 0;
        updateStoreError(null);
        setSaveStatus(targetRev > 0 ? 'saved' : 'idle');
      } else if (!hydrationFailedRef.current) {
        setSaveStatus('idle');
      }
      return {
        ok: false,
        reason: 'fence_invalid',
        error: '错误：原失败操作所属年度或会话已变更，已取消重试。',
      };
    }
    const promise = entry.run().finally(() => {
      inFlightRetryRef.current = null;
    });
    inFlightRetryRef.current = promise;
    return promise;
  }, [retryHydration, updateStoreError]);

  const applyConflictDraft = useCallback(async (): Promise<SessionOperationResult> => {
    const yk = yearKey(selectedYearRef.current);
    const conflict = conflictDraftsByYear[yk];
    if (!conflict) {
      return { ok: false, reason: 'invalid_command', error: '错误：当前没有待合并的冲突草稿。' };
    }
    const currentEpoch = partitionsRef.current[yk]?.state.sessionEpoch ?? 0;
    if (conflict.sessionEpoch !== currentEpoch) {
      clearConflictDraftForYear(yk);
      return {
        ok: false,
        reason: 'epoch_mismatch',
        error: '错误：当前年度已重置，旧代次冲突草稿已作废。',
      };
    }
    return executeCasWrite({
      yearKey: yk,
      statePatch: conflict.localPatch,
      bumpDocumentRevision: conflict.bumpDocumentRevision,
      bumpOptionsRevision: conflict.bumpOptionsRevision,
      preserveConflictDraft: true,
    });
  }, [clearConflictDraftForYear, conflictDraftsByYear, executeCasWrite]);

  const dismissConflictDraft = useCallback(() => {
    const yk = yearKey(selectedYearRef.current);
    setConflictDraftsByYear((prev) => {
      if (!prev[yk]) return prev;
      const copy = { ...prev };
      delete copy[yk];
      return copy;
    });
  }, []);

  const selectYear = useCallback(
    async (nextYearInput: number): Promise<void> => {
      if (!isValidSummaryYear(nextYearInput)) return;
      const nextYear: SummaryYear = nextYearInput;
      const nextYk = yearKey(nextYear);
      const fence = fenceRef.current!;

      if (!accountScopeRef.current) return;
      if (!isHydratedRef.current) {
        fence.stagePendingHydrationYear(nextYk);
        selectedYearRef.current = nextYear;
        setSelectedYear(nextYear);
        return;
      }

      const prevYk = yearKey(selectedYearRef.current);
      if (prevYk !== nextYk) {
        await flushPendingSave(prevYk);
        const hadStaleFailure = Boolean(
          failedOperationRef.current && failedOperationRef.current.yearKey !== nextYk,
        );
        if (hadStaleFailure) {
          failedOperationRef.current = null;
        }
        if (canWriteDbRef.current && !hydrationFailedRef.current) {
          if (hadStaleFailure) {
            updateStoreError(null);
          }
          const targetRev = partitionsRef.current[nextYk]?.state.revision ?? 0;
          setSaveStatus(targetRev > 0 ? 'saved' : 'idle');
        }
      }

      // Always switch fence year (increments workspaceEpoch even if switching away and back!)
      fence.switchYear(nextYk);
      clearInMemoryHistory();
      selectedYearRef.current = nextYear;
      setSelectedYear(nextYear);

      const scope = accountScopeRef.current;
      const instanceId = dbInstanceIdRef.current;
      if (scope && canWriteDbRef.current) {
        const metaRes = await updateSelectedYearMeta(scope, nextYear, instanceId ?? undefined);
        if (metaRes.ok) {
          broadcastAccountSync({
            type: 'YEAR_SELECTED',
            accountScope: scope,
            dbInstanceId: metaRes.dbInstanceId,
            selectedYear: nextYear,
            senderId,
          });
        }
      }
    },
    [clearInMemoryHistory, flushPendingSave, senderId, updateStoreError],
  );

  // ============================================================================
  // 4. Logout Sequence & Cross-Tab BroadcastChannel / Visibility Sync (S03, S08)
  // ============================================================================
  const handleLogout = useCallback(async (): Promise<void> => {
    if (isLoggingOutRef.current) return;
    isLoggingOutRef.current = true;
    setIsLoggingOut(true);

    try {
      const fence = fenceRef.current!;
      const res = await executeLogoutSequence({
        fenceController: fence,
        fallbackLogoutUrl: authUrlsRef.current.logoutUrl,
        cancelPendingSaves: () => {
          probeSeqRef.current += 1;
          hasAuthenticatedRef.current = false;
          viewerSubjectRef.current = null;
          accountScopeRef.current = null;
          resetAllInMemoryWorkspace();
        },
        clearSessionIdentity: () => {
          window.sessionStorage?.removeItem(ACTIVE_SUBJECT_STORAGE_KEY);
          if (isMountedRef.current) {
            setAccountScope(null);
            setViewer({ authenticated: false });
            setAuthStatus('logged_out');
            setAuthGateState({
              loginUrl: authUrlsRef.current.loginUrl,
              reason: 'unauthorized',
            });
          }
        },
        broadcastAccountLoggedOut: (scope) => {
          broadcastAccountSync({
            type: 'ACCOUNT_LOGGED_OUT',
            accountScope: scope,
            senderId,
          });
        },
        purgeAccountDb: (scope) => purgeAccountWorkspaceState(scope),
        broadcastAccountCleared: (scope) => {
          broadcastAccountSync({
            type: 'ACCOUNT_CLEARED',
            accountScope: scope,
            senderId,
          });
        },
        postServerLogout: async () => {
          const resp = await fetch(resolveAnnualApiUrl('/logout'), { method: 'POST' });
          if (!resp.ok) return null;
          return (await resp.json()) as { logoutUrl?: unknown };
        },
        navigateTo,
      });

      if (isMountedRef.current) {
        authUrlsRef.current.logoutUrl = res.finalLogoutUrl;
        setPurgeIncomplete(!res.purgeCompleted);
      }
    } finally {
      isLoggingOutRef.current = false;
      if (isMountedRef.current) {
        setIsLoggingOut(false);
      }
    }
  }, [navigateTo, resetAllInMemoryWorkspace, senderId]);

  useEffect(() => {
    const unsubscribe = subscribeAccountSync((ev: AccountSyncEvent) => {
      const scope = accountScopeRef.current;
      if (!scope || ev.accountScope !== scope) return;
      const fence = fenceRef.current!;
      const tracker = dirtyTrackerRef.current!;

      if (ev.type === 'ACCOUNT_LOGGED_OUT') {
        if (fence.handleRemoteAccountLoggedOut(ev.accountScope)) {
          probeSeqRef.current += 1;
          hasAuthenticatedRef.current = false;
          viewerSubjectRef.current = null;
          accountScopeRef.current = null;
          try {
            window.sessionStorage?.removeItem(ACTIVE_SUBJECT_STORAGE_KEY);
          } catch {
            // ignore
          }
          resetAllInMemoryWorkspace();
          setAccountScope(null);
          setViewer({ authenticated: false });
          setAuthStatus('logged_out');
          setAuthGateState({
            loginUrl: authUrlsRef.current.loginUrl,
            reason: 'unauthorized',
          });
        }
        return;
      }

      if (ev.type === 'ACCOUNT_CLEARED') {
        resetAllInMemoryWorkspace();
        return;
      }

      if (ev.type === 'YEAR_SELECTED') {
        if (dbInstanceIdRef.current && ev.dbInstanceId !== dbInstanceIdRef.current) return;
        if (!isBusyRef.current && pendingDebouncedByYearRef.current.size === 0) {
          fence.switchYear(yearKey(ev.selectedYear));
          clearInMemoryHistory();
          selectedYearRef.current = ev.selectedYear;
          setSelectedYear(ev.selectedYear);
        }
        return;
      }

      if (ev.type === 'PARTITION_UPDATED' || ev.type === 'PARTITION_RESET') {
        const decision = tracker.evaluateIncomingPartitionEvent(ev, {
          currentAccountScope: scope,
          currentDbInstanceId: dbInstanceIdRef.current,
          localTabId: senderId,
          isBusy: isBusyRef.current,
          hasUnsavedLocalDraftForYear: (yk) => pendingDebouncedByYearRef.current.has(yk),
        });

        if (decision.action === 'immediate_reset') {
          cancelPendingDebouncedSaveForYear(decision.yearKey);
          clearConflictDraftForYear(decision.yearKey);
          fence.recordPartitionReset(decision.yearKey, ev.sessionEpoch);
          void reloadSingleYearFromDb(decision.yearKey, false);
        } else if (decision.action === 'reload_now') {
          void reloadSingleYearFromDb(decision.yearKey, false);
        }
      }
    }, senderId);

    return unsubscribe;
  }, [
    cancelPendingDebouncedSaveForYear,
    clearConflictDraftForYear,
    clearInMemoryHistory,
    reloadSingleYearFromDb,
    resetAllInMemoryWorkspace,
    senderId,
  ]);

  // Visibilitychange recovery for both Auth re-probe AND missed/no-channel DB updates (S03, S08)
  useEffect(() => {
    if (typeof document === 'undefined') return;
    const onVisibilityChange = () => {
      if (document.visibilityState !== 'visible') return;
      const fence = fenceRef.current!;
      if (fence.isLogoutLocked()) return;

      if (detectRequiresWorkerProbe(options?.isProdBuild)) {
        void runHealthProbe('visibilitychange');
      }

      const scope = accountScopeRef.current;
      if (!scope || !isHydratedRef.current) return;
      void loadAccountStoreV2(scope, { createIfMissing: false }).then(async (res) => {
        if (!isMountedRef.current || accountScopeRef.current !== scope || res.status !== 'ok') {
          return;
        }
        const observed: Partial<Record<YearKey, { sessionEpoch: number; revision: number }>> = {};
        for (const yr of SUMMARY_YEARS) {
          const yk = yearKey(yr);
          const p = res.partitions[yk];
          if (p) {
            observed[yk] = {
              sessionEpoch: p.state.sessionEpoch,
              revision: p.state.revision,
            };
          }
        }
        const actions =
          dirtyTrackerRef.current?.reconcileObservedVersions(observed, {
            isBusy: isBusyRef.current,
            hasUnsavedLocalDraftForYear: (yk) => pendingDebouncedByYearRef.current.has(yk),
          }) ?? [];

        for (const actItem of actions) {
          if (actItem.action === 'immediate_reset') {
            cancelPendingDebouncedSaveForYear(actItem.yearKey);
            clearConflictDraftForYear(actItem.yearKey);
            const nextEp = res.partitions[actItem.yearKey]?.state.sessionEpoch;
            fence.recordPartitionReset(actItem.yearKey, nextEp);
            await reloadSingleYearFromDb(actItem.yearKey, false);
          } else if (actItem.action === 'reload_now') {
            await reloadSingleYearFromDb(actItem.yearKey, false);
          }
        }
      });
    };

    document.addEventListener('visibilitychange', onVisibilityChange);
    return () => {
      document.removeEventListener('visibilitychange', onVisibilityChange);
    };
  }, [
    cancelPendingDebouncedSaveForYear,
    clearConflictDraftForYear,
    options?.isProdBuild,
    reloadSingleYearFromDb,
    runHealthProbe,
  ]);

  // ============================================================================
  // 5. 30-Step In-Memory Undo/Redo & Export Fence Verification (S07)
  // ============================================================================
  const pushHistorySnapshot = useCallback((snapshotPatch: PartitionStatePatchInput) => {
    const yk = yearKey(selectedYearRef.current);
    const epoch = partitionsRef.current[yk]?.state.sessionEpoch ?? 0;
    undoStackRef.current.push({
      yearKey: yk,
      sessionEpoch: epoch,
      statePatch: structuredClone(snapshotPatch),
    });
    if (undoStackRef.current.length > MAX_MEMORY_HISTORY_STEPS) {
      undoStackRef.current.shift();
    }
    redoStackRef.current = [];
    setHistoryVersionTick((t) => t + 1);
  }, []);

  const extractCurrentRestorablePatch = useCallback((yk: YearKey): PartitionStatePatchInput => {
    const s = partitionsRef.current[yk]?.state;
    if (!s) return {};
    return structuredClone({
      meta: s.meta,
      selectedOptions: s.selectedOptions,
      confirmedArbitrations: s.confirmedArbitrations,
      userDisambigPatches: s.userDisambigPatches,
      cannotLinkPairs: s.cannotLinkPairs,
      entityPartition: s.entityPartition,
      quickSelections: s.quickSelections,
      docFieldOverrides: s.docFieldOverrides,
      segmentOverrides: s.segmentOverrides,
      orphanedDrafts: s.orphanedDrafts,
      finalizedDocument: s.finalizedDocument,
    });
  }, []);

  const undo = useCallback(async (): Promise<SessionOperationResult> => {
    const yk = yearKey(selectedYearRef.current);
    const epoch = partitionsRef.current[yk]?.state.sessionEpoch ?? 0;
    const top = undoStackRef.current[undoStackRef.current.length - 1];
    if (!top || top.yearKey !== yk || top.sessionEpoch !== epoch) {
      return { ok: false, reason: 'invalid_command', error: '错误：当前没有可撤销的操作。' };
    }
    const flushRes = await flushPendingSave(yk);
    if (flushRes && !flushRes.ok) {
      return flushRes;
    }
    const currentSnapshot = extractCurrentRestorablePatch(yk);
    undoStackRef.current.pop();
    redoStackRef.current.push({
      yearKey: yk,
      sessionEpoch: epoch,
      statePatch: currentSnapshot,
    });
    setHistoryVersionTick((t) => t + 1);
    return executeCasWrite({
      yearKey: yk,
      statePatch: top.statePatch,
      bumpDocumentRevision: true,
    });
  }, [executeCasWrite, extractCurrentRestorablePatch, flushPendingSave]);

  const redo = useCallback(async (): Promise<SessionOperationResult> => {
    const yk = yearKey(selectedYearRef.current);
    const epoch = partitionsRef.current[yk]?.state.sessionEpoch ?? 0;
    const top = redoStackRef.current[redoStackRef.current.length - 1];
    if (!top || top.yearKey !== yk || top.sessionEpoch !== epoch) {
      return { ok: false, reason: 'invalid_command', error: '错误：当前没有可重做的操作。' };
    }
    const flushRes = await flushPendingSave(yk);
    if (flushRes && !flushRes.ok) {
      return flushRes;
    }
    const currentSnapshot = extractCurrentRestorablePatch(yk);
    redoStackRef.current.pop();
    undoStackRef.current.push({
      yearKey: yk,
      sessionEpoch: epoch,
      statePatch: currentSnapshot,
    });
    if (undoStackRef.current.length > MAX_MEMORY_HISTORY_STEPS) {
      undoStackRef.current.shift();
    }
    setHistoryVersionTick((t) => t + 1);
    return executeCasWrite({
      yearKey: yk,
      statePatch: top.statePatch,
      bumpDocumentRevision: true,
    });
  }, [executeCasWrite, extractCurrentRestorablePatch, flushPendingSave]);

  const captureFence = useCallback((opts?: CaptureSessionFenceOptions): CapturedSessionFence => {
    return fenceRef.current!.capture(opts);
  }, []);

  const verifyExportBeforeDownload = useCallback(
    async (
      fence: CapturedSessionFence,
      kind: DeliverableExportKind,
    ): Promise<{ ok: true } | { ok: false; error: string }> => {
      if (!fence.isValid()) {
        return { ok: false, error: '错误：当前会话、年度或文稿版本已变更，旧导出已作废。' };
      }
      if (fence.snapshot.documentRevision === undefined) {
        return { ok: false, error: '错误：导出操作缺少定稿版本号绑定。' };
      }
      if ((kind === 'pptx' || kind === 'zip') && fence.snapshot.optionsRevision === undefined) {
        return { ok: false, error: '错误：演示文稿导出缺少展示选项版本号绑定。' };
      }

      const scope = accountScopeRef.current;
      const yk = fence.snapshot.yearKey;
      if (
        !scope ||
        !isValidYearKey(yk) ||
        !isHydratedRef.current ||
        !canWriteDbRef.current ||
        fenceRef.current?.isLogoutLocked()
      ) {
        return { ok: false, error: '错误：会话未就绪或数据库处于保护状态，禁止下载过期文件。' };
      }

      const pendingDebounced = pendingDebouncedByYearRef.current.get(yk);
      if (
        pendingDebounced &&
        (pendingDebounced.bumpDocumentRevision ||
          ((kind === 'pptx' || kind === 'zip') && pendingDebounced.bumpOptionsRevision))
      ) {
        return { ok: false, error: '错误：存在尚未提交的文稿或展示选项变更，旧导出已作废。' };
      }

      const activeState = partitionsRef.current[yk]?.state;
      if (!activeState) {
        return { ok: false, error: '错误：未找到当前年度有效定稿快照。' };
      }
      const perm = validateExportInState(activeState.state, kind, activeState.documentRevision);
      if (!perm.ok) {
        return perm;
      }

      if (typeof globalThis.indexedDB !== 'undefined') {
        const dbCheck = await loadYearPartitionV2(scope, yk);
        if (
          !isMountedRef.current ||
          accountScopeRef.current !== scope ||
          fenceRef.current?.isLogoutLocked() ||
          !fence.isValid()
        ) {
          return { ok: false, error: '错误：会话在导出核验期间已变更，旧导出已作废。' };
        }
        if (dbCheck.status !== 'ok' || !dbCheck.partition) {
          return { ok: false, error: '错误：无法核实数据库中的已提交定稿版本，下载已中止。' };
        }
        const dbPerm = validateExportInState(
          dbCheck.partition.state.state,
          kind,
          dbCheck.partition.state.documentRevision,
        );
        if (!dbPerm.ok) {
          return dbPerm;
        }
        const validAgainstCommitted = fence.isValid({
          dbInstanceId: dbCheck.meta.dbInstanceId,
          sessionEpoch: dbCheck.partition.state.sessionEpoch,
          documentRevision: dbCheck.partition.state.documentRevision,
          optionsRevision: dbCheck.partition.state.optionsRevision,
        });
        if (!validAgainstCommitted) {
          return { ok: false, error: '错误：数据库定稿或展示选项版本已更新，过期导出结果已废弃。' };
        }
      }

      return { ok: true };
    },
    [],
  );

  const activeYearKey = yearKey(selectedYear);
  const activePartition = useMemo<LoadedYearPartitionV2>(() => {
    return (
      partitionsByYear[activeYearKey] ??
      makeEmptyLoadedPartition(accountScope ?? '', dbInstanceId ?? '', selectedYear)
    );
  }, [accountScope, activeYearKey, dbInstanceId, partitionsByYear, selectedYear]);

  const currentSessionState: YearSessionState = activePartition.state.state;
  const currentDocRevision = activePartition.state.documentRevision;

  // Compute undo/redo flags synced with historyVersionTick
  void historyVersionTick;
  const currentEpoch = activePartition.state.sessionEpoch;
  const topUndo = undoStackRef.current[undoStackRef.current.length - 1];
  const topRedo = redoStackRef.current[redoStackRef.current.length - 1];
  const canUndo = Boolean(
    topUndo && topUndo.yearKey === activeYearKey && topUndo.sessionEpoch === currentEpoch,
  );
  const canRedo = Boolean(
    topRedo && topRedo.yearKey === activeYearKey && topRedo.sessionEpoch === currentEpoch,
  );

  const isActiveLockInFlight = Boolean(lockingYears[activeYearKey]);
  const computedIsSourceEditable =
    authStatus === 'authenticated' &&
    isHydrated &&
    canWriteDb &&
    !isLoggingOut &&
    !isActiveLockInFlight &&
    isYearSourceEditable(currentSessionState);

  return {
    authStatus,
    viewer,
    authGateState,
    accountScope,
    dbInstanceId,
    isHydrated,
    isLoggingOut,
    purgeIncomplete,
    llmConfigured,
    selectedYear,
    activeYearKey,
    activePartition,
    partitionsByYear,
    saveStatus,
    storeError,
    isBusy,
    conflictDraft: conflictDraftsByYear[activeYearKey] ?? null,
    canUndo,
    canRedo,
    isSourceEditable: computedIsSourceEditable,
    isSourceLocked: isYearSourceLocked(currentSessionState),
    lockedTrackMode: getYearTrackMode(currentSessionState),
    canExportDocx: canExportDocxInState(currentSessionState),
    canExportPptxOrZip: canExportPptxOrZipInState(currentSessionState, currentDocRevision),
    setBusy,
    retryHealthProbe,
    retryHydration,
    handleLogout,
    navigateToLogin,
    selectYear,
    commitSourcesInUploading,
    lockCurrentYearTrack,
    commitYearCommand,
    scheduleDebouncedStateSave,
    flushPendingSave,
    retryFailedSave,
    applyConflictDraft,
    dismissConflictDraft,
    resetCurrentYear,
    pushHistorySnapshot,
    undo,
    redo,
    captureFence,
    verifyExportBeforeDownload,
  };
}
