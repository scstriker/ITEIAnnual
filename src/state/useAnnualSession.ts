declare const __ITEI_CANVAS_STANDALONE__: boolean | undefined;

import { useCallback, useEffect, useRef, useState } from 'react';
import {
  type AuthLifecycleStatus,
  type YearKey,
} from '../core/contract';
import {
  broadcastAccountSync,
  getTabSenderId,
  resolveAnnualApiUrl,
  subscribeAccountSync,
  type AccountSyncEvent,
} from '../core/accountStore';
import {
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
  acquireExclusiveTabLock,
  subscribeTabLockRelease,
  type TabLockHandle,
  type TabLockStatus,
} from './tabExclusivity';
import type { DeliverableExportKind } from './sessionStateMachine';

export const ACTIVE_SUBJECT_STORAGE_KEY = 'itei-annual-active-subject';
export const FIXED_YEAR_2026 = 2026;
export const FIXED_YEAR_KEY_2026: YearKey = 'year:2026';

export interface AuthGateViewState {
  loginUrl: string;
  reason: GateAuthStatus;
}

export interface UseAnnualSessionOptions {
  tabSenderId?: string;
  isProdBuild?: boolean;
  onNavigateToUrl?: (url: string) => void;
}

export interface SerialOpContext {
  generation: number;
  fence: CapturedSessionFence;
  isStillValid: () => boolean;
}

export interface UseAnnualSessionReturn {
  authStatus: AuthLifecycleStatus;
  viewer: (AuthenticatedViewerInfo | { authenticated: false }) | null;
  authGateState: AuthGateViewState | null;
  accountScope: string | null;
  tabLockStatus: TabLockStatus;
  isLoggingOut: boolean;
  selectedYear: 2026;
  activeYearKey: YearKey;
  sessionGeneration: number;
  documentRevision: number;
  isBusy: boolean;
  hasActiveWork: boolean;
  employeeName: string;
  department: string;
  setEmployeeName: (value: string) => void;
  setDepartment: (value: string) => void;
  setHasActiveWork: (hasWork: boolean) => void;
  bumpDocumentRevision: () => number;
  runSerialOp: <T>(task: (ctx: SerialOpContext) => Promise<T>) => Promise<{ ok: true; value: T } | { ok: false; skipped: true }>;
  resetInMemorySession: () => void;
  retryHealthProbe: () => void;
  retryTabLock: () => void;
  handleLogout: () => Promise<void>;
  navigateToLogin: () => void;
  captureFence: (opts?: CaptureSessionFenceOptions) => CapturedSessionFence;
  verifyExportBeforeDownload: (
    fence: CapturedSessionFence,
    kind: DeliverableExportKind,
    expectedGeneration: number,
  ) => { ok: true } | { ok: false; error: string };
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

/**
 * 2026 年度纯内存单页会话 Hook（T01–T05）：
 * - 保留 ITEINav 鉴权探测、登出序列与账户隔离
 * - 启动不读取、不迁移、不清空任何旧版 IndexedDB 业务库
 * - 同一浏览器、站点与账户仅允许 1 个工作页操作
 * - 仅在已持有工作锁且存在工作内容时注册浏览器原生 beforeunload 离开提醒
 * - 所有变更操作经 generation 隔离的串行互斥队列执行
 */
export function useAnnualSession(options?: UseAnnualSessionOptions): UseAnnualSessionReturn {
  const instanceTabIdRef = useRef<string | null>(null);
  if (!instanceTabIdRef.current) {
    instanceTabIdRef.current =
      options?.tabSenderId ??
      `tab-${Date.now()}-${Math.random().toString(36).slice(2, 10)}`;
  }
  const senderId = options?.tabSenderId ?? getTabSenderId();
  const lockTabId = instanceTabIdRef.current;
  const onNavigateToUrl = options?.onNavigateToUrl;

  const requiresProbeInit = detectRequiresWorkerProbe(options?.isProdBuild);

  const fenceRef = useRef<SessionFenceController | null>(null);
  if (!fenceRef.current) {
    fenceRef.current = new SessionFenceController({ initialYearKey: FIXED_YEAR_KEY_2026 });
    if (!requiresProbeInit) {
      fenceRef.current.setAuthenticatedAccount({
        accountScope: 'local-offline',
        dbInstanceId: null,
        yearKey: FIXED_YEAR_KEY_2026,
      });
    }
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
  const [tabLockStatus, setTabLockStatus] = useState<TabLockStatus>('acquiring');
  const [tabLockAttempt, setTabLockAttempt] = useState<number>(0);
  const [isLoggingOut, setIsLoggingOut] = useState<boolean>(false);

  const [sessionGeneration, setSessionGeneration] = useState<number>(1);
  const [documentRevision, setDocumentRevision] = useState<number>(1);
  const [isBusy, setIsBusy] = useState<boolean>(false);
  const [hasActiveWork, setHasActiveWorkState] = useState<boolean>(false);
  const [employeeName, setEmployeeNameState] = useState<string>('');
  const [department, setDepartmentState] = useState<string>('');

  const accountScopeRef = useRef<string | null>(accountScope);
  accountScopeRef.current = accountScope;
  const tabLockHandleRef = useRef<TabLockHandle | null>(null);
  const tabLockStatusRef = useRef<TabLockStatus>('acquiring');
  tabLockStatusRef.current = tabLockStatus;
  const sessionGenerationRef = useRef<number>(1);
  const documentRevisionRef = useRef<number>(1);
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
  const hasActiveWorkRef = useRef<boolean>(false);

  useEffect(() => {
    isMountedRef.current = true;
    return () => {
      isMountedRef.current = false;
      tabLockHandleRef.current?.release();
      tabLockHandleRef.current = null;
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

  const resetInMemorySession = useCallback(() => {
    sessionGenerationRef.current += 1;
    documentRevisionRef.current = 1;
    isBusyRef.current = false;
    hasActiveWorkRef.current = false;

    const fence = fenceRef.current!;
    fence.recordPartitionReset(FIXED_YEAR_KEY_2026, sessionGenerationRef.current);
    fence.syncPartitionMeta(FIXED_YEAR_KEY_2026, {
      sessionEpoch: sessionGenerationRef.current,
      revision: 1,
      documentRevision: 1,
      optionsRevision: 0,
    });

    if (isMountedRef.current) {
      setSessionGeneration(sessionGenerationRef.current);
      setDocumentRevision(1);
      setIsBusy(false);
      setHasActiveWorkState(false);
      setEmployeeNameState('');
      setDepartmentState('');
    }
  }, []);

  const releaseCurrentTabLock = useCallback(() => {
    if (tabLockHandleRef.current) {
      tabLockHandleRef.current.release();
      tabLockHandleRef.current = null;
    }
  }, []);

  // ============================================================================
  // 1. 单工作页独占锁（按 accountScope 隔离）
  // ============================================================================
  useEffect(() => {
    if (authStatus !== 'authenticated' || !accountScope) {
      releaseCurrentTabLock();
      setTabLockStatus('acquiring');
      return;
    }

    let cancelled = false;
    setTabLockStatus('acquiring');

    void acquireExclusiveTabLock(accountScope, { tabId: lockTabId }).then((handle) => {
      if (cancelled || !isMountedRef.current || accountScopeRef.current !== accountScope) {
        handle.release();
        return;
      }
      tabLockHandleRef.current = handle;
      setTabLockStatus(handle.status);
    });

    const unsubRelease = subscribeTabLockRelease(accountScope, () => {
      // 当原页释放且本页仍处于 blocked 状态时，允许用户点击重新进入
      // 此处不自动抢占以免多标签页抖动，由用户明确点击“重新进入”获取
    });

    return () => {
      cancelled = true;
      unsubRelease();
      releaseCurrentTabLock();
    };
  }, [accountScope, authStatus, lockTabId, releaseCurrentTabLock, tabLockAttempt]);

  const retryTabLock = useCallback(() => {
    releaseCurrentTabLock();
    setTabLockAttempt((n) => n + 1);
  }, [releaseCurrentTabLock]);

  // ============================================================================
  // 2. 浏览器原生 beforeunload 离开提醒（仅持有工作锁且存在工作时生效）
  // ============================================================================
  useEffect(() => {
    if (
      typeof window === 'undefined' ||
      authStatus !== 'authenticated' ||
      tabLockStatus !== 'acquired' ||
      !hasActiveWork
    ) {
      return;
    }
    const handleBeforeUnload = (e: BeforeUnloadEvent): string => {
      e.preventDefault();
      e.returnValue = '';
      return '';
    };
    window.addEventListener('beforeunload', handleBeforeUnload);
    return () => {
      window.removeEventListener('beforeunload', handleBeforeUnload);
    };
  }, [authStatus, hasActiveWork, tabLockStatus]);

  // ============================================================================
  // 3. 鉴权探测与账户切换隔离（零 IndexedDB 业务读写）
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
        releaseCurrentTabLock();
        resetInMemorySession();
        setAccountScope(null);
        setViewer({ authenticated: false });
        setAuthStatus(outcome.status);
        setAuthGateState({
          loginUrl: outcome.loginUrl,
          reason: outcome.status,
        });
        return;
      }

      try {
        window.sessionStorage?.setItem(ACTIVE_SUBJECT_STORAGE_KEY, outcome.viewer.subject);
      } catch {
        // ignore
      }

      if (outcome.switchedAccount) {
        releaseCurrentTabLock();
        resetInMemorySession();
      }
      hasAuthenticatedRef.current = true;
      viewerSubjectRef.current = outcome.viewer.subject;
      accountScopeRef.current = outcome.accountScope;
      fence.setAuthenticatedAccount({
        accountScope: outcome.accountScope,
        dbInstanceId: null,
        yearKey: FIXED_YEAR_KEY_2026,
      });
      setAuthGateState(null);
      setAuthStatus('authenticated');
      setViewer(outcome.viewer);
      setAccountScope(outcome.accountScope);
    },
    [options?.isProdBuild, releaseCurrentTabLock, resetInMemorySession],
  );

  useEffect(() => {
    if (!detectRequiresWorkerProbe(options?.isProdBuild)) return;
    void runHealthProbe('initial');
  }, [options?.isProdBuild, runHealthProbe]);

  useEffect(() => {
    if (typeof document === 'undefined') return;
    const onVisibilityChange = () => {
      if (document.visibilityState !== 'visible') return;
      if (fenceRef.current?.isLogoutLocked()) return;
      if (detectRequiresWorkerProbe(options?.isProdBuild)) {
        void runHealthProbe('visibilitychange');
      }
    };
    document.addEventListener('visibilitychange', onVisibilityChange);
    return () => {
      document.removeEventListener('visibilitychange', onVisibilityChange);
    };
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
          releaseCurrentTabLock();
          resetInMemorySession();
        },
        clearSessionIdentity: () => {
          try {
            window.sessionStorage?.removeItem(ACTIVE_SUBJECT_STORAGE_KEY);
          } catch {
            // ignore
          }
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
        // 纯内存模式：登出不读取也不清空旧版 IndexedDB 业务库
        purgeAccountDb: async () => ({ ok: true }),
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
      }
    } finally {
      isLoggingOutRef.current = false;
      if (isMountedRef.current) {
        setIsLoggingOut(false);
      }
    }
  }, [navigateTo, releaseCurrentTabLock, resetInMemorySession, senderId]);

  useEffect(() => {
    const unsubscribe = subscribeAccountSync((ev: AccountSyncEvent) => {
      const scope = accountScopeRef.current;
      if (!scope || ev.accountScope !== scope) return;
      const fence = fenceRef.current!;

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
          releaseCurrentTabLock();
          resetInMemorySession();
          setAccountScope(null);
          setViewer({ authenticated: false });
          setAuthStatus('logged_out');
          setAuthGateState({
            loginUrl: authUrlsRef.current.loginUrl,
            reason: 'unauthorized',
          });
        }
      }
    }, senderId);

    return unsubscribe;
  }, [releaseCurrentTabLock, resetInMemorySession, senderId]);

  // ============================================================================
  // 4. 串行互斥执行器与过期结果隔离（T03）
  // ============================================================================
  const setEmployeeName = useCallback((value: string) => {
    setEmployeeNameState(value);
  }, []);

  const setDepartment = useCallback((value: string) => {
    setDepartmentState(value);
  }, []);

  const setHasActiveWork = useCallback((hasWork: boolean) => {
    hasActiveWorkRef.current = hasWork;
    setHasActiveWorkState(hasWork);
  }, []);

  const bumpDocumentRevision = useCallback((): number => {
    documentRevisionRef.current += 1;
    const nextRev = documentRevisionRef.current;
    fenceRef.current?.syncPartitionMeta(FIXED_YEAR_KEY_2026, {
      sessionEpoch: sessionGenerationRef.current,
      revision: nextRev,
      documentRevision: nextRev,
      optionsRevision: 0,
    });
    if (isMountedRef.current) {
      setDocumentRevision(nextRev);
    }
    return nextRev;
  }, []);

  const captureFence = useCallback((opts?: CaptureSessionFenceOptions): CapturedSessionFence => {
    return fenceRef.current!.capture(opts);
  }, []);

  const runSerialOp = useCallback(
    async <T,>(
      task: (ctx: SerialOpContext) => Promise<T>,
    ): Promise<{ ok: true; value: T } | { ok: false; skipped: true }> => {
      if (isBusyRef.current || tabLockStatusRef.current !== 'acquired' || fenceRef.current?.isLogoutLocked()) {
        return { ok: false, skipped: true };
      }

      const startGeneration = sessionGenerationRef.current;
      const fence = fenceRef.current!.capture({ requireDocumentRevision: false });
      isBusyRef.current = true;
      if (isMountedRef.current) {
        setIsBusy(true);
      }

      const isStillValid = (): boolean =>
        isMountedRef.current &&
        sessionGenerationRef.current === startGeneration &&
        !fenceRef.current?.isLogoutLocked() &&
        fence.isValid();

      try {
        const value = await task({
          generation: startGeneration,
          fence,
          isStillValid,
        });
        if (!isStillValid()) {
          return { ok: false, skipped: true };
        }
        return { ok: true, value };
      } finally {
        // 仅当会话代次未变更时才解除 busy，防止旧任务收尾误解新会话的互斥锁
        if (sessionGenerationRef.current === startGeneration) {
          isBusyRef.current = false;
          if (isMountedRef.current) {
            setIsBusy(false);
          }
        }
      }
    },
    [],
  );

  const verifyExportBeforeDownload = useCallback(
    (
      fence: CapturedSessionFence,
      _kind: DeliverableExportKind,
      expectedGeneration: number,
    ): { ok: true } | { ok: false; error: string } => {
      if (
        !isMountedRef.current ||
        fenceRef.current?.isLogoutLocked() ||
        sessionGenerationRef.current !== expectedGeneration ||
        !fence.isValid()
      ) {
        return { ok: false, error: '错误：当前会话或月报清单已变更，过期导出结果已作废。' };
      }
      return { ok: true };
    },
    [],
  );

  return {
    authStatus,
    viewer,
    authGateState,
    accountScope,
    tabLockStatus,
    isLoggingOut,
    selectedYear: FIXED_YEAR_2026,
    activeYearKey: FIXED_YEAR_KEY_2026,
    sessionGeneration,
    documentRevision,
    isBusy,
    hasActiveWork,
    employeeName,
    department,
    setEmployeeName,
    setDepartment,
    setHasActiveWork,
    bumpDocumentRevision,
    runSerialOp,
    resetInMemorySession,
    retryHealthProbe,
    retryTabLock,
    handleLogout,
    navigateToLogin,
    captureFence,
    verifyExportBeforeDownload,
  };
}
