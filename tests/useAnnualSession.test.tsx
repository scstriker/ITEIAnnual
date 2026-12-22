// @vitest-environment happy-dom
import { act, renderHook, waitFor } from '@testing-library/react';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import * as accountStore from '../src/core/accountStore';
import {
  commitYearPartitionCas,
  computeBufferContentHash,
  computeSourceManifestHash,
  getAccountDbName,
  loadAccountStoreV2,
  normalizeAccountScope,
  resetYearPartitionCas,
  type AccountSyncEvent,
  type PersistedSourceMonthRecord,
} from '../src/core/accountStore';
import { useAnnualSession } from '../src/state/useAnnualSession';

// ============================================================================
// Spec-Accurate Multi-Store In-Memory IDB & BroadcastChannel Harness
// ============================================================================

interface StoreBacking {
  keyPath: string;
  records: Map<string, unknown>;
}

interface DbBacking {
  name: string;
  version: number;
  stores: Map<string, StoreBacking>;
  openConnections: Set<MockDbConn>;
  rwLockChain: Promise<void>;
}

interface HarnessFaults {
  delayAbortAfterPutSuccessMs?: number;
  keepStubbornConnectionOnDelete?: boolean;
  blockUpgradeOnOpen?: boolean;
}

class MockReq<T = unknown> {
  result!: T;
  error: DOMException | Error | null = null;
  onsuccess: ((ev: Event) => void) | null = null;
  onerror: ((ev: Event) => void) | null = null;
}

class MockOpenReq extends MockReq<MockDbConn> {
  transaction: { abort: () => void } | null = null;
  onupgradeneeded: ((ev: Event) => void) | null = null;
  onblocked: ((ev: Event) => void) | null = null;
}

class MockStore {
  constructor(
    private readonly backing: StoreBacking,
    private readonly tx: MockTx,
    private readonly faults: HarnessFaults,
  ) {}

  get(key: string): MockReq {
    this.tx.ensureActive();
    const req = new MockReq();
    this.tx.enqueueOp(() => {
      if (this.tx.aborted) return;
      const v = this.backing.records.get(String(key));
      req.result = v !== undefined ? structuredClone(v) : undefined;
      req.onsuccess?.(new Event('success'));
      this.tx.completeOne();
    });
    return req;
  }

  put(val: unknown): MockReq {
    this.tx.ensureActive();
    if (this.tx.mode !== 'readwrite') {
      throw new DOMException('ReadOnly', 'ReadOnlyError');
    }
    const req = new MockReq();
    this.tx.enqueueOp(() => {
      if (this.tx.aborted) return;
      const cloned = structuredClone(val) as Record<string, unknown>;
      const k = String(cloned[this.backing.keyPath]);
      req.result = k;

      const delayMs = this.faults.delayAbortAfterPutSuccessMs;
      if (typeof delayMs === 'number' && delayMs > 0) {
        req.onsuccess?.(new Event('success'));
        setTimeout(() => {
          this.tx.abortWithError(new DOMException('Delayed commit abort', 'QuotaExceededError'));
        }, delayMs);
        return;
      }

      this.tx.stageWrite(() => {
        this.backing.records.set(k, cloned);
      });
      req.onsuccess?.(new Event('success'));
      this.tx.completeOne();
    });
    return req;
  }

  delete(key: string): MockReq {
    this.tx.ensureActive();
    if (this.tx.mode !== 'readwrite') {
      throw new DOMException('ReadOnly', 'ReadOnlyError');
    }
    const req = new MockReq();
    this.tx.enqueueOp(() => {
      if (this.tx.aborted) return;
      this.tx.stageWrite(() => {
        this.backing.records.delete(String(key));
      });
      req.onsuccess?.(new Event('success'));
      this.tx.completeOne();
    });
    return req;
  }

  clear(): MockReq {
    this.tx.ensureActive();
    if (this.tx.mode !== 'readwrite') {
      throw new DOMException('ReadOnly', 'ReadOnlyError');
    }
    const req = new MockReq();
    this.tx.enqueueOp(() => {
      if (this.tx.aborted) return;
      this.tx.stageWrite(() => {
        this.backing.records.clear();
      });
      req.onsuccess?.(new Event('success'));
      this.tx.completeOne();
    });
    return req;
  }
}

class MockTx {
  private pending = 0;
  private finished = false;
  private started = false;
  private releaseRwLock: (() => void) | null = null;
  private readonly queuedOps: Array<() => void> = [];
  private readonly stagedMutations: Array<() => void> = [];
  private readonly scope: Set<string>;
  aborted = false;
  error: DOMException | Error | null = null;
  oncomplete: ((ev: Event) => void) | null = null;
  onerror: ((ev: Event) => void) | null = null;
  onabort: ((ev: Event) => void) | null = null;

  constructor(
    readonly db: MockDbConn,
    stores: string | string[],
    readonly mode: IDBTransactionMode,
    private readonly faults: HarnessFaults,
  ) {
    this.scope = new Set(Array.isArray(stores) ? stores : [stores]);
    if (mode === 'readwrite') {
      const prev = this.db.backing.rwLockChain;
      let release!: () => void;
      this.db.backing.rwLockChain = new Promise<void>((res) => {
        release = res;
      });
      this.releaseRwLock = release;
      void prev.then(() => {
        this.started = true;
        this.flushQueuedOps();
      });
    } else {
      this.started = true;
    }
  }

  private flushQueuedOps(): void {
    while (this.started && this.queuedOps.length > 0) {
      const op = this.queuedOps.shift()!;
      queueMicrotask(op);
    }
  }

  enqueueOp(op: () => void): void {
    this.pending += 1;
    if (this.started) {
      queueMicrotask(op);
    } else {
      this.queuedOps.push(op);
    }
  }

  ensureActive(): void {
    if (this.finished || this.aborted) {
      throw new DOMException('Inactive transaction', 'TransactionInactiveError');
    }
  }

  stageWrite(fn: () => void): void {
    this.stagedMutations.push(fn);
  }

  objectStore(name: string): MockStore {
    this.ensureActive();
    if (!this.scope.has(name)) {
      throw new DOMException(`Out of scope: ${name}`, 'NotFoundError');
    }
    const b = this.db.backing.stores.get(name);
    if (!b) throw new DOMException(`Missing store: ${name}`, 'NotFoundError');
    return new MockStore(b, this, this.faults);
  }

  completeOne(): void {
    this.pending -= 1;
    if (this.pending <= 0 && !this.finished && !this.aborted) {
      queueMicrotask(() => {
        if (this.finished || this.aborted) return;
        for (const fn of this.stagedMutations) {
          fn();
        }
        this.finished = true;
        this.releaseRwLock?.();
        this.releaseRwLock = null;
        this.oncomplete?.(new Event('complete'));
      });
    }
  }

  abortWithError(err: DOMException | Error): void {
    if (this.finished || this.aborted) return;
    this.aborted = true;
    this.finished = true;
    this.stagedMutations.length = 0;
    this.queuedOps.length = 0;
    this.error = err;
    this.releaseRwLock?.();
    this.releaseRwLock = null;
    queueMicrotask(() => {
      this.onerror?.(new Event('error'));
      this.onabort?.(new Event('abort'));
    });
  }
}

class MockDbConn {
  closed = false;
  onversionchange: ((ev: Event) => void) | null = null;
  readonly objectStoreNames: DOMStringList;

  constructor(
    readonly backing: DbBacking,
    private readonly faults: HarnessFaults,
  ) {
    this.objectStoreNames = {
      get length() {
        return backing.stores.size;
      },
      contains: (n: string) => backing.stores.has(n),
      item: (i: number) => Array.from(backing.stores.keys())[i] ?? null,
      [Symbol.iterator]: function* () {
        yield* backing.stores.keys();
      },
    } as unknown as DOMStringList;
  }

  get name(): string {
    return this.backing.name;
  }

  get version(): number {
    return this.backing.version;
  }

  createObjectStore(name: string, opts?: { keyPath?: string }): Record<string, never> {
    this.backing.stores.set(name, {
      keyPath: opts?.keyPath ?? 'id',
      records: new Map(),
    });
    return {};
  }

  transaction(stores: string | string[], mode: IDBTransactionMode = 'readonly'): MockTx {
    if (this.closed) throw new DOMException('Closed', 'InvalidStateError');
    return new MockTx(this, stores, mode, this.faults);
  }

  close(): void {
    if (this.closed) return;
    this.closed = true;
    this.backing.openConnections.delete(this);
  }
}

function createIdbTestEnv() {
  const databases = new Map<string, DbBacking>();
  const faults: HarnessFaults = {};
  const openCalls: string[] = [];
  const deleteCalls: string[] = [];
  let writeTxQueue: Promise<void> = Promise.resolve();

  const factory = {
    open(name: string, version = 1) {
      openCalls.push(name);
      const req = new MockOpenReq();
      queueMicrotask(() => {
        const existing = databases.get(name);
        const oldVersion = existing?.version ?? 0;
        if (existing && version < existing.version) {
          req.error = new DOMException('VersionError', 'VersionError');
          req.onerror?.(new Event('error'));
          return;
        }
        if (faults.blockUpgradeOnOpen && (!existing || version > existing.version)) {
          req.onblocked?.(new Event('blocked'));
          return;
        }
        let abortedUpgrade = false;
        const targetBacking: DbBacking = existing ?? {
          name,
          version,
          stores: new Map(),
          openConnections: new Set(),
          rwLockChain: Promise.resolve(),
        };
        if (existing && version > existing.version) {
          existing.version = version;
        }
        const conn = new MockDbConn(targetBacking, faults);
        req.result = conn;

        if (!existing || version > oldVersion) {
          req.transaction = {
            abort: () => {
              abortedUpgrade = true;
            },
          };
          const upEv = new Event('upgradeneeded') as Event & {
            oldVersion: number;
            newVersion: number;
          };
          Object.defineProperty(upEv, 'oldVersion', { value: oldVersion });
          Object.defineProperty(upEv, 'newVersion', { value: version });
          req.onupgradeneeded?.(upEv);
          req.transaction = null;
          if (abortedUpgrade) {
            conn.close();
            req.error = new DOMException('Aborted', 'AbortError');
            req.onerror?.(new Event('error'));
            return;
          }
          if (!existing) {
            databases.set(name, targetBacking);
          }
        }
        targetBacking.openConnections.add(conn);
        req.onsuccess?.(new Event('success'));
      });
      return req as unknown as IDBOpenDBRequest;
    },
    deleteDatabase(name: string) {
      deleteCalls.push(name);
      const req = new MockOpenReq();
      queueMicrotask(() => {
        const backing = databases.get(name);
        if (backing && backing.openConnections.size > 0) {
          for (const c of Array.from(backing.openConnections)) {
            c.onversionchange?.(new Event('versionchange'));
          }
        }
        if ((backing && backing.openConnections.size > 0) || faults.keepStubbornConnectionOnDelete) {
          req.onblocked?.(new Event('blocked'));
          return;
        }
        databases.delete(name);
        req.onsuccess?.(new Event('success'));
      });
      return req as unknown as IDBOpenDBRequest;
    },
    cmp: (a: unknown, b: unknown) => String(a).localeCompare(String(b)),
  } as unknown as IDBFactory;

  void writeTxQueue;
  return { databases, faults, openCalls, deleteCalls, factory };
}

function makeSourceFile(month: number, year = 2026, emp = '测试甲'): PersistedSourceMonthRecord {
  const bytes = new Uint8Array([0x50, 0x4b, 0x03, 0x04, month, year & 0xff]);
  return {
    month,
    filename: `${year}-${month}.xlsx`,
    buffer: bytes,
    fileHash: computeBufferContentHash(bytes),
    confirmedMonth: month,
    monthSource: 'sheet_period',
    sourceEmployeeName: emp,
    sourceYear: year,
    targetMonth: month,
  };
}

function computeManifestForFiles(files: Partial<Record<number, PersistedSourceMonthRecord>>): string {
  return computeSourceManifestHash(files);
}

describe('useAnnualSession — Batch 1 End-to-End Hook Verification (S01–S08)', () => {
  const origIdb = Object.getOwnPropertyDescriptor(globalThis, 'indexedDB');
  const origBc = Object.getOwnPropertyDescriptor(globalThis, 'BroadcastChannel');
  let idbEnv: ReturnType<typeof createIdbTestEnv>;
  let broadcastLog: AccountSyncEvent[];

  beforeEach(() => {
    idbEnv = createIdbTestEnv();
    broadcastLog = [];
    Object.defineProperty(globalThis, 'indexedDB', {
      configurable: true,
      writable: true,
      value: idbEnv.factory,
    });

    const peers = new Set<{ onmessage: ((ev: MessageEvent) => void) | null }>();
    class HubBC {
      onmessage: ((ev: MessageEvent) => void) | null = null;
      constructor(_name: string) {
        peers.add(this);
      }
      postMessage(data: unknown) {
        broadcastLog.push(structuredClone(data) as AccountSyncEvent);
        for (const p of Array.from(peers)) {
          if (p === this) continue;
          p.onmessage?.(new MessageEvent('message', { data: structuredClone(data) }));
        }
      }
      close() {
        peers.delete(this);
      }
    }
    Object.defineProperty(globalThis, 'BroadcastChannel', {
      configurable: true,
      writable: true,
      value: HubBC,
    });
  });

  afterEach(() => {
    vi.restoreAllMocks();
    window.sessionStorage.clear();
    window.history.replaceState({}, '', '/');
    if (origIdb) Object.defineProperty(globalThis, 'indexedDB', origIdb);
    if (origBc) Object.defineProperty(globalThis, 'BroadcastChannel', origBc);
  });

  it('[S01] resets ONLY current year 2026 (bumping sessionEpoch and broadcasting PARTITION_RESET without deleteDatabase), preserves finalized 2025, and rejects late stale saves', async () => {
    const subject = 'researcher@itei.cn';
    const scope = normalizeAccountScope(subject);
    vi.spyOn(globalThis, 'fetch').mockImplementation(async (input) => {
      const url = String(input);
      if (url.includes('/api/annual/health')) {
        return new Response(
          JSON.stringify({
            ok: true,
            viewer: { authenticated: true, subject, name: '研究员甲' },
          }),
          { status: 200, headers: { 'Content-Type': 'application/json' } },
        );
      }
      return new Response('Not Found', { status: 404 });
    });

    const tabA = renderHook(() => useAnnualSession({ tabSenderId: 'tab_A' }));
    await waitFor(() => {
      expect(tabA.result.current.isHydrated).toBe(true);
      expect(tabA.result.current.accountScope).toBe(scope);
    });

    // 1. Prepare finalized 2025 session
    await act(async () => {
      await tabA.result.current.selectYear(2025);
    });
    const f2025 = { 10: makeSourceFile(10, 2025) };
    await act(async () => {
      const saveSrc = await tabA.result.current.commitSourcesInUploading({
        sourceEmployeeName: '研究员甲',
        filesByMonth: f2025,
      });
      expect(saveSrc.ok).toBe(true);
    });
    await act(async () => {
      const lock2025 = await tabA.result.current.lockCurrentYearTrack('advanced');
      expect(lock2025.ok).toBe(true);
    });
    await act(async () => {
      const toStep3 = await tabA.result.current.commitYearCommand(
        { type: 'ADVANCED_GO_TO_STEP', targetStep: 3 },
        { docFieldOverrides: { selfEvaluation: '2025定稿保留文字' } },
        { bumpDocumentRevision: true },
      );
      expect(toStep3.ok).toBe(true);
    });
    await act(async () => {
      const docRev = tabA.result.current.activePartition.state.documentRevision;
      const fin2025 = await tabA.result.current.commitYearCommand({
        type: 'FINALIZE_ADVANCED_WORD',
        documentRevision: docRev,
      });
      expect(fin2025.ok).toBe(true);
    });

    // 2. Switch to 2026 and enter Quick Mode
    await act(async () => {
      await tabA.result.current.selectYear(2026);
    });
    const f2026 = { 3: makeSourceFile(3, 2026) };
    await act(async () => {
      await tabA.result.current.commitSourcesInUploading({
        sourceEmployeeName: '研究员甲',
        filesByMonth: f2026,
      });
      const lock2026 = await tabA.result.current.lockCurrentYearTrack('quick');
      expect(lock2026.ok).toBe(true);
    });

    // Mount Tab B seeing epoch=0 locked Quick session on 2026
    const tabB = renderHook(() => useAnnualSession({ tabSenderId: 'tab_B' }));
    await waitFor(() => {
      expect(tabB.result.current.isHydrated).toBe(true);
      expect(tabB.result.current.activePartition.state.state).toEqual({
        status: 'quickLocked',
        step: 2,
      });
    });
    const staleEpochSnapshot = tabB.result.current.activePartition.state.sessionEpoch;
    const staleRevSnapshot = tabB.result.current.activePartition.state.revision;
    expect(staleEpochSnapshot).toBe(0);

    // 3. Reset 2026 on Tab A
    idbEnv.deleteCalls.length = 0;
    await act(async () => {
      const resetRes = await tabA.result.current.resetCurrentYear();
      expect(resetRes.ok).toBe(true);
    });

    expect(idbEnv.deleteCalls).toEqual([]);
    expect(tabA.result.current.selectedYear).toBe(2026);
    expect(tabA.result.current.activePartition.state.state).toEqual({ status: 'uploading' });
    expect(tabA.result.current.activePartition.state.sessionEpoch).toBe(1);
    expect(tabA.result.current.activePartition.sources).toBeNull();
    expect(broadcastLog.some((e) => e.type === 'ACCOUNT_CLEARED')).toBe(false);
    expect(
      broadcastLog.some(
        (e) => e.type === 'PARTITION_RESET' && e.yearKey === 'year:2026' && e.sessionEpoch === 1,
      ),
    ).toBe(true);

    // 4. Simulate late save from stale epoch=0 -> MUST be rejected!
    let staleAttemptOk = true;
    await act(async () => {
      const lateRes = await commitYearPartitionCas({
        accountScope: scope,
        yearKey: 'year:2026',
        expectedDbInstanceId: tabB.result.current.dbInstanceId ?? undefined,
        requireExistingDbInstance: true,
        expectedSessionEpoch: staleEpochSnapshot,
        expectedRevision: staleRevSnapshot,
        statePatch: {
          docFieldOverrides: { selfEvaluation: '已重置会话的迟到写回' },
        },
      });
      staleAttemptOk = lateRes.ok;
    });
    expect(staleAttemptOk).toBe(false);

    // 5. Verify 2025 is completely untouched in IndexedDB!
    const verifyStore = await loadAccountStoreV2(scope, { createIfMissing: false });
    expect(verifyStore.status).toBe('ok');
    if (verifyStore.status === 'ok') {
      expect(verifyStore.partitions['year:2025']?.state.docFieldOverrides.selfEvaluation).toBe(
        '2025定稿保留文字',
      );
      expect(verifyStore.partitions['year:2025']?.state.state).toEqual({
        status: 'advancedLocked',
        step: 4,
        finalizedRevision: 2,
      });
      expect(verifyStore.partitions['year:2026']?.state.sessionEpoch).toBe(1);
      expect(verifyStore.partitions['year:2026']?.sources).toBeNull();
      expect(idbEnv.databases.has(getAccountDbName(scope))).toBe(true);
    }

    tabA.unmount();
    tabB.unmount();
  });

  it('[S02] enforces single-winner lock across two tabs locking Quick vs Advanced simultaneously (in both orders) and blocks post-lock source mutations', async () => {
    for (const firstWinner of ['quick', 'advanced'] as const) {
      idbEnv = createIdbTestEnv();
      Object.defineProperty(globalThis, 'indexedDB', {
        configurable: true,
        writable: true,
        value: idbEnv.factory,
      });

      const tab1 = renderHook(() => useAnnualSession({ tabSenderId: `t1_${firstWinner}` }));
      const tab2 = renderHook(() => useAnnualSession({ tabSenderId: `t2_${firstWinner}` }));

      await waitFor(() => {
        expect(tab1.result.current.isHydrated).toBe(true);
        expect(tab2.result.current.isHydrated).toBe(true);
      });

      const files = { 5: makeSourceFile(5, 2026) };
      const expectedHash = computeManifestForFiles(files);
      await act(async () => {
        const up = await tab1.result.current.commitSourcesInUploading({
          sourceEmployeeName: '测试员',
          filesByMonth: files,
        });
        expect(up.ok).toBe(true);
      });

      // Wait for tab2 to sync the uploaded sources at revision=1
      await waitFor(() => {
        expect(tab2.result.current.activePartition.state.revision).toBe(1);
      });

      const secondLoser = firstWinner === 'quick' ? 'advanced' : 'quick';
      let r1!: { ok: boolean };
      let r2!: { ok: boolean };
      await act(async () => {
        [r1, r2] = await Promise.all([
          firstWinner === 'quick'
            ? tab1.result.current.lockCurrentYearTrack('quick')
            : tab1.result.current.lockCurrentYearTrack('advanced'),
          secondLoser === 'quick'
            ? tab2.result.current.lockCurrentYearTrack('quick')
            : tab2.result.current.lockCurrentYearTrack('advanced'),
        ]);
      });

      // Exactly one succeeds, the other loses CAS and converges onto the winning mode!
      expect([r1.ok, r2.ok].filter(Boolean)).toHaveLength(1);
      const expectedWinningStatus =
        firstWinner === 'quick' ? 'quickLocked' : 'advancedLocked';

      await waitFor(() => {
        expect(tab1.result.current.activePartition.state.state.status).toBe(expectedWinningStatus);
        expect(tab2.result.current.activePartition.state.state.status).toBe(expectedWinningStatus);
      });
      expect(tab1.result.current.activePartition.state.sourceManifestHash).toBe(expectedHash);
      expect(tab2.result.current.activePartition.state.sourceManifestHash).toBe(expectedHash);

      // Post-lock source mutation must be rejected!
      let postLockSourceMutateOk = true;
      await act(async () => {
        const mut = await tab1.result.current.commitSourcesInUploading({
          sourceEmployeeName: '篡改员',
          filesByMonth: { 6: makeSourceFile(6, 2026) },
        });
        postLockSourceMutateOk = mut.ok;
      });
      expect(postLockSourceMutateOk).toBe(false);
      expect(tab1.result.current.activePartition.state.sourceManifestHash).toBe(expectedHash);

      tab1.unmount();
      tab2.unmount();
    }
  });

  it('[S03] preserves concurrent multi-year writes (2025 vs 2026), defers busy updates via dirtyYears, preserves unsaved local draft on same-year conflict, and converges on visibilitychange without BroadcastChannel', async () => {
    const tabA = renderHook(() =>
      useAnnualSession({ tabSenderId: 'tab_s03_A', autoSaveDebounceMs: 40 }),
    );
    const tabB = renderHook(() =>
      useAnnualSession({ tabSenderId: 'tab_s03_B', autoSaveDebounceMs: 40 }),
    );

    await waitFor(() => {
      expect(tabA.result.current.isHydrated).toBe(true);
      expect(tabB.result.current.isHydrated).toBe(true);
    });

    // 1. Tab A selects 2025 and enters busy/editing state; Tab B then selects 2026 (must not yank busy Tab A off 2025!), and both write concurrently
    await act(async () => {
      await tabA.result.current.selectYear(2025);
    });
    act(() => {
      tabA.result.current.setBusy(true);
    });
    await act(async () => {
      await tabB.result.current.selectYear(2026);
    });
    expect(tabA.result.current.selectedYear).toBe(2025);
    expect(tabB.result.current.selectedYear).toBe(2026);

    await act(async () => {
      const [w25, w26] = await Promise.all([
        tabA.result.current.commitSourcesInUploading(
          { sourceEmployeeName: '甲', filesByMonth: { 1: makeSourceFile(1, 2025) } },
          { docFieldOverrides: { selfEvaluation: '2025独立内容' } },
        ),
        tabB.result.current.commitSourcesInUploading(
          { sourceEmployeeName: '甲', filesByMonth: { 2: makeSourceFile(2, 2026) } },
          { docFieldOverrides: { selfEvaluation: '2026独立内容' } },
        ),
      ]);
      expect(w25.ok).toBe(true);
      expect(w26.ok).toBe(true);
    });
    await act(async () => {
      tabA.result.current.setBusy(false);
    });

    const dbCheck = await loadAccountStoreV2('local-offline', { createIfMissing: false });
    expect(dbCheck.status).toBe('ok');
    if (dbCheck.status === 'ok') {
      expect(dbCheck.partitions['year:2025']?.state.docFieldOverrides.selfEvaluation).toBe(
        '2025独立内容',
      );
      expect(dbCheck.partitions['year:2026']?.state.docFieldOverrides.selfEvaluation).toBe(
        '2026独立内容',
      );
    }

    // 2. Both tabs on 2026: Tab A is busy when Tab B updates -> deferred until Tab A becomes idle
    await act(async () => {
      await tabA.result.current.selectYear(2026);
    });
    await waitFor(() => {
      expect(tabA.result.current.activePartition.state.docFieldOverrides.selfEvaluation).toBe(
        '2026独立内容',
      );
    });

    act(() => {
      tabA.result.current.setBusy(true);
    });
    await act(async () => {
      await tabB.result.current.lockCurrentYearTrack('advanced');
    });
    // Still busy -> has not overwritten Tab A yet
    expect(tabA.result.current.activePartition.state.state.status).toBe('uploading');

    // Idle -> drains dirtyYears and converges!
    await act(async () => {
      tabA.result.current.setBusy(false);
    });
    await waitFor(() => {
      expect(tabA.result.current.activePartition.state.state).toEqual({
        status: 'advancedLocked',
        step: 2,
      });
    });

    // 3. Same-year unsaved draft conflict: Tab A edits inside debounce window while Tab B commits first
    act(() => {
      tabA.result.current.scheduleDebouncedStateSave({
        docFieldOverrides: { selfEvaluation: 'TabA未落盘手改文字' },
      });
    });
    await act(async () => {
      const bCommit = await tabB.result.current.commitYearCommand(
        { type: 'ADVANCED_GO_TO_STEP', targetStep: 3 },
        { docFieldOverrides: { selfEvaluation: 'TabB已先落盘文字' } },
      );
      expect(bCommit.ok).toBe(true);
    });

    // Tab A's local draft is NOT immediately clobbered before debounce fires; after debounce CAS conflict,
    // remote committed version is loaded AND Tab A's unsaved text is preserved in conflictDraft!
    await waitFor(() => {
      expect(tabA.result.current.conflictDraft).not.toBeNull();
      expect(tabA.result.current.activePartition.state.docFieldOverrides.selfEvaluation).toBe(
        'TabB已先落盘文字',
      );
    });
    expect(
      tabA.result.current.conflictDraft?.localPatch.docFieldOverrides?.selfEvaluation,
    ).toBe('TabA未落盘手改文字');

    // User confirms reusing their preserved local draft
    await act(async () => {
      const applyRes = await tabA.result.current.applyConflictDraft();
      expect(applyRes.ok).toBe(true);
    });
    expect(tabA.result.current.conflictDraft).toBeNull();
    expect(tabA.result.current.activePartition.state.docFieldOverrides.selfEvaluation).toBe(
      'TabA未落盘手改文字',
    );

    // 4. Disable BroadcastChannel, update from Tab A, and recover Tab B via visibilitychange
    Object.defineProperty(globalThis, 'BroadcastChannel', {
      configurable: true,
      writable: true,
      value: undefined,
    });
    await act(async () => {
      tabA.result.current.scheduleDebouncedStateSave({
        docFieldOverrides: { selfEvaluation: '无广播可见性恢复文案' },
      });
      await tabA.result.current.flushPendingSave();
    });
    expect(tabB.result.current.activePartition.state.docFieldOverrides.selfEvaluation).not.toBe(
      '无广播可见性恢复文案',
    );

    Object.defineProperty(document, 'visibilityState', {
      configurable: true,
      get: () => 'visible',
    });
    act(() => {
      document.dispatchEvent(new Event('visibilitychange'));
    });
    await waitFor(() => {
      expect(tabB.result.current.activePartition.state.docFieldOverrides.selfEvaluation).toBe(
        '无广播可见性恢复文案',
      );
    });

    tabA.unmount();
    tabB.unmount();
  });

  it('[S04] waits past 20ms for tx.oncomplete on delayed QuotaExceededError abort (zero premature broadcast or fake lock/reset) and deduplicates retry to a single commit', async () => {
    const hook = renderHook(() => useAnnualSession({ tabSenderId: 'tab_s04' }));
    await waitFor(() => {
      expect(hook.result.current.isHydrated).toBe(true);
    });

    await act(async () => {
      const up = await hook.result.current.commitSourcesInUploading({
        sourceEmployeeName: '测试员',
        filesByMonth: { 4: makeSourceFile(4, 2026) },
      });
      expect(up.ok).toBe(true);
    });

    const broadcastsBefore = broadcastLog.length;
    // Inject 35ms delayed commit abort (> 20ms!)
    idbEnv.faults.delayAbortAfterPutSuccessMs = 35;

    let lockOutcome!: { ok: boolean; error?: string };
    await act(async () => {
      lockOutcome = await hook.result.current.lockCurrentYearTrack('quick');
    });

    expect(lockOutcome.ok).toBe(false);
    expect(lockOutcome.error).toContain('错误：锁定未保存');
    expect(hook.result.current.saveStatus).toBe('failed');
    // Must NOT have faked quickLocked or emitted any broadcast!
    expect(hook.result.current.activePartition.state.state).toEqual({ status: 'uploading' });
    expect(broadcastLog.length).toBe(broadcastsBefore);

    // Clear fault and double-click retryFailedSave simultaneously -> MUST commit ONLY ONCE!
    delete idbEnv.faults.delayAbortAfterPutSuccessMs;
    await act(async () => {
      const [rA, rB] = await Promise.all([
        hook.result.current.retryFailedSave(),
        hook.result.current.retryFailedSave(),
      ]);
      expect(rA?.ok).toBe(true);
      expect(rB?.ok).toBe(true);
    });

    expect(hook.result.current.saveStatus).toBe('saved');
    expect(hook.result.current.activePartition.state.state).toEqual({
      status: 'quickLocked',
      step: 2,
    });
    // Revision jumped by strictly +1 (from 1 -> 2), and exactly 1 PARTITION_UPDATED broadcast emitted!
    expect(hook.result.current.activePartition.state.revision).toBe(2);
    expect(broadcastLog.length - broadcastsBefore).toBe(1);

    hook.unmount();
  });

  it('[S06, S07, S08] enforces cold-start Fail-Closed auth gate (even in prod without local-offline), invalidates stale exports across year-roundtrip/optionsRevision/logout, and suppresses ACCOUNT_CLEARED when DB delete is blocked', async () => {
    let healthMode: 'net_err' | '200_no_viewer' | 'auth_ok' | '503' = 'net_err';
    const subject = 'user@itei.cn';
    const scope = normalizeAccountScope(subject);

    vi.spyOn(globalThis, 'fetch').mockImplementation(async (input) => {
      const url = String(input);
      if (url.includes('/api/annual/health')) {
        if (healthMode === 'net_err') throw new Error('network down');
        if (healthMode === '200_no_viewer') {
          return new Response(JSON.stringify({ ok: true }), { status: 200 });
        }
        if (healthMode === '503') {
          return new Response(JSON.stringify({ ok: false }), { status: 503 });
        }
        return new Response(
          JSON.stringify({
            ok: true,
            viewer: { authenticated: true, subject, name: '正式用户' },
          }),
          { status: 200, headers: { 'Content-Type': 'application/json' } },
        );
      }
      if (url.includes('/api/annual/logout')) {
        throw new Error('logout post failed');
      }
      return new Response('Not Found', { status: 404 });
    });

    const navSpy = vi.fn();
    idbEnv.openCalls.length = 0;

    // 1. Cold start network failure in production mode -> service_unavailable gate, ZERO IDB opens!
    const appA = renderHook(() =>
      useAnnualSession({ tabSenderId: 'tab_auth_A', isProdBuild: true, onNavigateToUrl: navSpy }),
    );
    await waitFor(() => {
      expect(appA.result.current.authGateState?.reason).toBe('service_unavailable');
    });
    expect(appA.result.current.accountScope).toBeNull();
    expect(idbEnv.openCalls).toHaveLength(0);

    // 2. Retry returning 200 missing viewer -> STILL service_unavailable gate, ZERO IDB opens!
    healthMode = '200_no_viewer';
    await act(async () => {
      appA.result.current.retryHealthProbe();
      await new Promise((r) => setTimeout(r, 30));
    });
    expect(appA.result.current.authGateState?.reason).toBe('service_unavailable');
    expect(idbEnv.openCalls).toHaveLength(0);

    // 3. Health recovers -> authenticates and hydrates
    healthMode = 'auth_ok';
    act(() => {
      appA.result.current.retryHealthProbe();
    });
    await waitFor(() => {
      expect(appA.result.current.authStatus).toBe('authenticated');
      expect(appA.result.current.isHydrated).toBe(true);
      expect(appA.result.current.accountScope).toBe(scope);
    });

    // Lock Quick mode -> step 5 -> finalize quickResult
    await act(async () => {
      await appA.result.current.commitSourcesInUploading({
        sourceEmployeeName: '正式用户',
        filesByMonth: { 1: makeSourceFile(1, 2026, '正式用户') },
      });
      await appA.result.current.lockCurrentYearTrack('quick');
      await appA.result.current.commitYearCommand({ type: 'QUICK_GO_TO_STEP', targetStep: 5 });
      const docRev = appA.result.current.activePartition.state.documentRevision;
      await appA.result.current.commitYearCommand({
        type: 'FINALIZE_QUICK_RESULT',
        documentRevision: docRev,
      });
    });

    // Capture PPTX export fence, then bump optionsRevision -> old PPTX fence invalidated while DOCX fence survives!
    const docxFence1 = appA.result.current.captureFence({ requireDocumentRevision: true });
    const pptxFence1 = appA.result.current.captureFence({
      requireDocumentRevision: true,
      requireOptionsRevision: true,
    });
    expect((await appA.result.current.verifyExportBeforeDownload(pptxFence1, 'pptx')).ok).toBe(
      true,
    );

    await act(async () => {
      appA.result.current.scheduleDebouncedStateSave(
        {
          pptOptions: {
            pptDensity: 'briefing',
            nextYearMotto: '锚定主业　攻坚克难　夯实底座　提质增效',
          },
        },
        { bumpOptionsRevision: true },
      );
      await appA.result.current.flushPendingSave();
    });

    expect((await appA.result.current.verifyExportBeforeDownload(pptxFence1, 'pptx')).ok).toBe(
      false,
    );
    expect((await appA.result.current.verifyExportBeforeDownload(docxFence1, 'docx')).ok).toBe(
      true,
    );

    // Switch year 2026 -> 2025 -> 2026 (round-trip with identical sessionEpoch!) -> docxFence1 MUST now be invalid!
    await act(async () => {
      await appA.result.current.selectYear(2025);
      await appA.result.current.selectYear(2026);
    });
    expect((await appA.result.current.verifyExportBeforeDownload(docxFence1, 'docx')).ok).toBe(
      false,
    );

    // Transient 503 mid-session preserves authenticated session
    healthMode = '503';
    Object.defineProperty(document, 'visibilityState', {
      configurable: true,
      get: () => 'visible',
    });
    await act(async () => {
      document.dispatchEvent(new Event('visibilitychange'));
      await new Promise((r) => setTimeout(r, 30));
    });
    expect(appA.result.current.authStatus).toBe('authenticated');
    expect(appA.result.current.accountScope).toBe(scope);

    // S08: Open sibling Tab B, block DB deletion, and run handleLogout on Tab A
    healthMode = 'auth_ok';
    const appB = renderHook(() =>
      useAnnualSession({ tabSenderId: 'tab_auth_B', isProdBuild: true }),
    );
    await waitFor(() => {
      expect(appB.result.current.isHydrated).toBe(true);
    });

    const lateExportFence = appA.result.current.captureFence({ requireDocumentRevision: true });
    idbEnv.faults.keepStubbornConnectionOnDelete = true;
    broadcastLog.length = 0;

    await act(async () => {
      await appA.result.current.handleLogout();
    });

    // Both tabs locked out, late export fence rejected, ACCOUNT_LOGGED_OUT broadcast, ACCOUNT_CLEARED suppressed!
    expect(appA.result.current.authStatus).toBe('logged_out');
    expect(appA.result.current.purgeIncomplete).toBe(true);
    expect(appB.result.current.authStatus).toBe('logged_out');
    expect((await appA.result.current.verifyExportBeforeDownload(lateExportFence, 'docx')).ok).toBe(
      false,
    );
    expect(broadcastLog.some((e) => e.type === 'ACCOUNT_LOGGED_OUT')).toBe(true);
    expect(broadcastLog.some((e) => e.type === 'ACCOUNT_CLEARED')).toBe(false);
    expect(navSpy).toHaveBeenCalledWith('/logout');

    // Visibilitychange MUST NOT auto-unlock Tab B after logout!
    await act(async () => {
      document.dispatchEvent(new Event('visibilitychange'));
      await new Promise((r) => setTimeout(r, 30));
    });
    expect(appB.result.current.authStatus).toBe('logged_out');

    appA.unmount();
    appB.unmount();
  });

  it('[Batch 1 Review Fixes] blocks pre-hydration & DB-error isSourceEditable, rejects duplicate same-tab lock/finalize calls, purges stale-epoch conflictDraft on remote reset, and enforces committed DB state in verifyExportBeforeDownload', async () => {
    // 1. Pre-hydration & blocked-DB: isSourceEditable MUST be false until hydration succeeds!
    idbEnv.faults.blockUpgradeOnOpen = true;
    const blockedHook = renderHook(() => useAnnualSession({ tabSenderId: 'tab_blocked' }));
    // Before hydration resolves:
    expect(blockedHook.result.current.isHydrated).toBe(false);
    expect(blockedHook.result.current.isSourceEditable).toBe(false);

    await waitFor(() => {
      expect(blockedHook.result.current.isHydrated).toBe(true);
    });
    // Hydration failed with upgrade_blocked -> canWriteDb is false, so isSourceEditable MUST stay false!
    expect(blockedHook.result.current.saveStatus).toBe('failed');
    expect(blockedHook.result.current.isSourceEditable).toBe(false);
    blockedHook.unmount();

    idbEnv.faults.blockUpgradeOnOpen = false;
    idbEnv.databases.clear();

    // 2. Duplicate same-tab lockCurrentYearTrack (also with empty fileHash to test hash normalization)
    const tabA = renderHook(() =>
      useAnnualSession({ tabSenderId: 'tab_rev_A', autoSaveDebounceMs: 400 }),
    );
    const tabB = renderHook(() =>
      useAnnualSession({ tabSenderId: 'tab_rev_B', autoSaveDebounceMs: 400 }),
    );
    await waitFor(() => {
      expect(tabA.result.current.isHydrated).toBe(true);
      expect(tabB.result.current.isHydrated).toBe(true);
    });
    expect(tabA.result.current.isSourceEditable).toBe(true);

    const fileWithoutPrecomputedHash: PersistedSourceMonthRecord = {
      ...makeSourceFile(3, 2026, '测试人员甲'),
      fileHash: '',
    };

    let lockRes1!: Awaited<ReturnType<typeof tabA.result.current.lockCurrentYearTrack>>;
    let lockRes2!: Awaited<ReturnType<typeof tabA.result.current.lockCurrentYearTrack>>;
    await act(async () => {
      const p1 = tabA.result.current.lockCurrentYearTrack('advanced', {
        sourcesPatch: {
          sourceEmployeeName: '测试人员甲',
          filesByMonth: { 3: fileWithoutPrecomputedHash },
        },
      });
      const p2 = tabA.result.current.lockCurrentYearTrack('advanced', {
        sourcesPatch: {
          sourceEmployeeName: '测试人员甲',
          filesByMonth: { 3: fileWithoutPrecomputedHash },
        },
      });
      [lockRes1, lockRes2] = await Promise.all([p1, p2]);
    });

    expect(lockRes1.ok).toBe(true);
    expect(lockRes2.ok).toBe(false);
    expect(lockRes2.reason).toBe('invalid_command');
    expect(tabA.result.current.activePartition.state.revision).toBe(1);
    expect(tabA.result.current.activePartition.state.documentRevision).toBe(1);

    // Advance Tab A to Step 3, then Step 4 (concurrent double FINALIZE_ADVANCED_WORD must only finalize once!)
    await act(async () => {
      const s3 = await tabA.result.current.commitYearCommand({
        type: 'ADVANCED_GO_TO_STEP',
        targetStep: 3,
      });
      expect(s3.ok).toBe(true);
    });

    // Wait for Tab B to sync to step 3 via BroadcastChannel
    await waitFor(() => {
      expect(tabB.result.current.activePartition.state.state).toEqual({
        status: 'advancedLocked',
        step: 3,
      });
    });

    let fin1!: Awaited<ReturnType<typeof tabA.result.current.commitYearCommand>>;
    let fin2!: Awaited<ReturnType<typeof tabA.result.current.commitYearCommand>>;
    await act(async () => {
      const p1 = tabA.result.current.commitYearCommand(
        { type: 'FINALIZE_ADVANCED_WORD', documentRevision: 0 },
        undefined,
        { bumpDocumentRevision: true },
      );
      const p2 = tabA.result.current.commitYearCommand(
        { type: 'FINALIZE_ADVANCED_WORD', documentRevision: 0 },
        undefined,
        { bumpDocumentRevision: true },
      );
      [fin1, fin2] = await Promise.all([p1, p2]);
    });
    expect(fin1.ok).toBe(true);
    expect(fin2.ok).toBe(false);
    expect(fin2.reason).toBe('invalid_command');
    expect(tabA.result.current.activePartition.state.documentRevision).toBe(2);
    // Notice Tab A is now at step 4 with documentRevision: 2; verifyExportBeforeDownload tests:
    expect(tabA.result.current.activePartition.state.state).toEqual({
      status: 'advancedLocked',
      step: 4,
      finalizedRevision: tabA.result.current.activePartition.state.documentRevision,
    });

    // 3. verifyExportBeforeDownload strict enforcement:
    // (a) Fence captured WITHOUT requireDocumentRevision MUST be rejected for docx/pptx/zip!
    const unboundFence = tabA.result.current.captureFence();
    expect((await tabA.result.current.verifyExportBeforeDownload(unboundFence, 'docx')).ok).toBe(
      false,
    );
    // (b) Fence captured with requireDocumentRevision ONLY (missing requireOptionsRevision) MUST be rejected for pptx & zip!
    const docOnlyFence = tabA.result.current.captureFence({ requireDocumentRevision: true });
    expect((await tabA.result.current.verifyExportBeforeDownload(docOnlyFence, 'docx')).ok).toBe(
      true,
    );
    expect((await tabA.result.current.verifyExportBeforeDownload(docOnlyFence, 'pptx')).ok).toBe(
      false,
    );
    expect((await tabA.result.current.verifyExportBeforeDownload(docOnlyFence, 'zip')).ok).toBe(
      false,
    );

    const fullPptxFence = tabA.result.current.captureFence({
      requireDocumentRevision: true,
      requireOptionsRevision: true,
    });
    expect((await tabA.result.current.verifyExportBeforeDownload(fullPptxFence, 'pptx')).ok).toBe(
      true,
    );

    // (c) Tab A marks itself busy exporting; meanwhile Tab B steps back 4 -> 3
    // (stripping finalizedRevision WITHOUT changing sessionEpoch, documentRevision, or optionsRevision!)
    await waitFor(() => {
      expect(tabB.result.current.activePartition.state.state).toEqual({
        status: 'advancedLocked',
        step: 4,
        finalizedRevision: 2,
      });
    });
    act(() => {
      tabA.result.current.setBusy(true);
    });
    const scope = tabA.result.current.accountScope!;
    const dbInst = tabA.result.current.dbInstanceId!;
    await act(async () => {
      const rollbackOnB = await tabB.result.current.commitYearCommand({
        type: 'ADVANCED_GO_TO_STEP',
        targetStep: 3,
      });
      expect(rollbackOnB.ok).toBe(true);
    });

    // Even though Tab A is still locally on Step 4 (deferred while busy), verifyExportBeforeDownload MUST check committed DB state and reject PPTX/ZIP!
    expect((await tabA.result.current.verifyExportBeforeDownload(fullPptxFence, 'pptx')).ok).toBe(
      false,
    );
    await act(async () => {
      tabA.result.current.setBusy(false);
    });
    await waitFor(() => {
      expect(tabA.result.current.activePartition.state.state).toEqual({
        status: 'advancedLocked',
        step: 3,
      });
    });

    // 4. Stale conflictDraft MUST be cleared when peer resets and starts a new epoch (even if PARTITION_RESET was missed and only PARTITION_UPDATED arrives)
    await act(async () => {
      tabA.result.current.scheduleDebouncedStateSave(
        { docFieldOverrides: { selfEvaluation: '旧代次草稿' } },
        { bumpDocumentRevision: true },
      );
    });
    // Tab B commits a same-epoch update first -> Tab A gets a conflictDraft on flush
    await commitYearPartitionCas({
      accountScope: scope,
      yearKey: 'year:2026',
      expectedDbInstanceId: dbInst,
      expectedSessionEpoch: 0,
      expectedRevision: tabA.result.current.activePartition.state.revision,
      statePatch: { docFieldOverrides: { selfEvaluation: '远端同代次更新' } },
      bumpDocumentRevision: true,
    });
    await act(async () => {
      const flushRes = await tabA.result.current.flushPendingSave();
      expect(flushRes?.reason).toBe('cas_conflict');
    });
    expect(tabA.result.current.conflictDraft).not.toBeNull();

    // Now simulate peer resetting year:2026 (epoch 0 -> 1) AND committing rev 1 in epoch 1 WITHOUT delivering PARTITION_RESET, only delivering PARTITION_UPDATED(epoch=1, rev=1)!
    const directReset = await resetYearPartitionCas({
      accountScope: scope,
      yearKey: 'year:2026',
      expectedDbInstanceId: dbInst,
    });
    expect(directReset.ok).toBe(true);
    const epoch1Write = await commitYearPartitionCas({
      accountScope: scope,
      yearKey: 'year:2026',
      expectedDbInstanceId: dbInst,
      expectedSessionEpoch: 1,
      expectedRevision: 0,
      statePatch: { employeeName: '新代次人员' },
    });
    expect(epoch1Write.ok).toBe(true);

    // Deliver only PARTITION_UPDATED with sessionEpoch=1, revision=1 via BroadcastChannel
    await act(async () => {
      const peerBc = new BroadcastChannel('itei_annual_account_sync_v1');
      peerBc.postMessage({
        type: 'PARTITION_UPDATED',
        accountScope: scope,
        dbInstanceId: dbInst,
        yearKey: 'year:2026',
        sessionEpoch: 1,
        revision: 1,
        documentRevision: 0,
        optionsRevision: 0,
        senderId: 'external_peer_sender',
      } satisfies AccountSyncEvent);
      peerBc.close();
    });

    await waitFor(() => {
      expect(tabA.result.current.activePartition.state.sessionEpoch).toBe(1);
    });
    // Stale epoch-0 conflictDraft MUST have been purged!
    expect(tabA.result.current.conflictDraft).toBeNull();

    tabA.unmount();
    tabB.unmount();
  });

  it('[P1-1] binds retryFailedSave to target (accountScope, dbInstanceId, yearKey, sessionEpoch) and clears stale failures on year switch', async () => {
    const hook = renderHook(() => useAnnualSession({ tabSenderId: 'tab_p1_1' }));
    await waitFor(() => {
      expect(hook.result.current.isHydrated).toBe(true);
    });

    // Seed 2026 with data (epoch 0, rev 1)
    await act(async () => {
      const w26 = await hook.result.current.commitSourcesInUploading(
        { sourceEmployeeName: '研究员26', filesByMonth: { 2: makeSourceFile(2, 2026) } },
        { docFieldOverrides: { selfEvaluation: '2026完好数据' } },
      );
      expect(w26.ok).toBe(true);
    });

    // Switch to 2025 and seed data (epoch 0, rev 1)
    await act(async () => {
      await hook.result.current.selectYear(2025);
    });
    await act(async () => {
      const w25 = await hook.result.current.commitSourcesInUploading(
        { sourceEmployeeName: '研究员25', filesByMonth: { 1: makeSourceFile(1, 2025) } },
        { docFieldOverrides: { selfEvaluation: '2025待重置数据' } },
      );
      expect(w25.ok).toBe(true);
    });

    // 1. Fail resetCurrentYear on 2025 -> switch to 2026 via selectYear -> retry MUST NOT reset 2026!
    idbEnv.faults.delayAbortAfterPutSuccessMs = 30;
    await act(async () => {
      const resetFail = await hook.result.current.resetCurrentYear();
      expect(resetFail.ok).toBe(false);
    });
    expect(hook.result.current.saveStatus).toBe('failed');
    delete idbEnv.faults.delayAbortAfterPutSuccessMs;

    await act(async () => {
      await hook.result.current.selectYear(2026);
    });
    expect(hook.result.current.selectedYear).toBe(2026);
    expect(hook.result.current.saveStatus).toBe('saved');
    expect(hook.result.current.storeError).toBeNull();

    await act(async () => {
      const retryRes = await hook.result.current.retryFailedSave();
      expect(retryRes).toBeNull();
    });

    const verifyAfterSelect = await loadAccountStoreV2('local-offline', { createIfMissing: false });
    expect(verifyAfterSelect.status).toBe('ok');
    if (verifyAfterSelect.status === 'ok') {
      expect(verifyAfterSelect.partitions['year:2026']?.state.sessionEpoch).toBe(0);
      expect(verifyAfterSelect.partitions['year:2026']?.state.docFieldOverrides.selfEvaluation).toBe(
        '2026完好数据',
      );
      expect(verifyAfterSelect.partitions['year:2026']?.sources).not.toBeNull();
    }

    // 2. Fail resetCurrentYear on 2025 -> switch to 2026 via remote YEAR_SELECTED -> retry MUST reject with fence_invalid and NOT touch 2026!
    await act(async () => {
      await hook.result.current.selectYear(2025);
    });
    idbEnv.faults.delayAbortAfterPutSuccessMs = 30;
    await act(async () => {
      const resetFail = await hook.result.current.resetCurrentYear();
      expect(resetFail.ok).toBe(false);
    });
    delete idbEnv.faults.delayAbortAfterPutSuccessMs;

    const dbInst = hook.result.current.dbInstanceId!;
    await act(async () => {
      const peerBc = new BroadcastChannel('itei_annual_account_sync_v1');
      peerBc.postMessage({
        type: 'YEAR_SELECTED',
        accountScope: 'local-offline',
        dbInstanceId: dbInst,
        selectedYear: 2026,
        senderId: 'other_tab_p1_1',
      } satisfies AccountSyncEvent);
      peerBc.close();
    });
    await waitFor(() => {
      expect(hook.result.current.selectedYear).toBe(2026);
    });

    await act(async () => {
      const retryCrossYear = await hook.result.current.retryFailedSave();
      expect(retryCrossYear?.ok).toBe(false);
      expect(retryCrossYear?.reason).toBe('fence_invalid');
    });
    expect(hook.result.current.saveStatus).toBe('saved');
    const verifyAfterBc = await loadAccountStoreV2('local-offline', { createIfMissing: false });
    expect(verifyAfterBc.status).toBe('ok');
    if (verifyAfterBc.status === 'ok') {
      expect(verifyAfterBc.partitions['year:2026']?.state.sessionEpoch).toBe(0);
      expect(verifyAfterBc.partitions['year:2026']?.sources).not.toBeNull();
    }

    // 3. Fail cas_write (commitSourcesInUploading) on 2025 (epoch 0) -> external reset bumps epoch to 1 -> retry MUST reject with fence_invalid!
    await act(async () => {
      await hook.result.current.selectYear(2025);
    });
    idbEnv.faults.delayAbortAfterPutSuccessMs = 30;
    await act(async () => {
      const writeFail = await hook.result.current.commitSourcesInUploading(
        { sourceEmployeeName: '旧代次写入', filesByMonth: { 3: makeSourceFile(3, 2025) } },
        { docFieldOverrides: { selfEvaluation: '旧代次重试覆盖' } },
      );
      expect(writeFail.ok).toBe(false);
    });
    delete idbEnv.faults.delayAbortAfterPutSuccessMs;

    const extReset = await resetYearPartitionCas({
      accountScope: 'local-offline',
      yearKey: 'year:2025',
      expectedDbInstanceId: dbInst,
      expectedSessionEpoch: 0,
    });
    expect(extReset.ok).toBe(true);
    await act(async () => {
      const peerBc = new BroadcastChannel('itei_annual_account_sync_v1');
      peerBc.postMessage({
        type: 'PARTITION_RESET',
        accountScope: 'local-offline',
        dbInstanceId: dbInst,
        yearKey: 'year:2025',
        sessionEpoch: 1,
        revision: 0,
        senderId: 'other_tab_p1_1',
      } satisfies AccountSyncEvent);
      peerBc.close();
    });
    await waitFor(() => {
      expect(hook.result.current.activePartition.state.sessionEpoch).toBe(1);
    });

    await act(async () => {
      const retryStaleEpoch = await hook.result.current.retryFailedSave();
      expect(retryStaleEpoch?.ok).toBe(false);
      expect(retryStaleEpoch?.reason).toBe('fence_invalid');
    });

    const verifyEpoch1 = await loadAccountStoreV2('local-offline', { createIfMissing: false });
    expect(verifyEpoch1.status).toBe('ok');
    if (verifyEpoch1.status === 'ok') {
      expect(verifyEpoch1.partitions['year:2025']?.state.sessionEpoch).toBe(1);
      expect(verifyEpoch1.partitions['year:2025']?.sources).toBeNull();
    }

    hook.unmount();
  });

  it('[P1-2] enforces explicit targetYearKey and fence/epoch guards in commitSourcesInUploading without touching DB', async () => {
    const hook = renderHook(() => useAnnualSession({ tabSenderId: 'tab_p1_2' }));
    await waitFor(() => {
      expect(hook.result.current.isHydrated).toBe(true);
    });

    const scope = hook.result.current.accountScope!;
    const dbInst = hook.result.current.dbInstanceId!;
    const initialFence = hook.result.current.captureFence();

    // 1. Stale targetYearKey ('year:2025' while on 2026) -> rejected without touching DB
    await act(async () => {
      const res = await hook.result.current.commitSourcesInUploading(
        { sourceEmployeeName: '跨年度误写', filesByMonth: { 1: makeSourceFile(1, 2025) } },
        { docFieldOverrides: { selfEvaluation: '跨年度误写' } },
        { targetYearKey: 'year:2025' },
      );
      expect(res.ok).toBe(false);
      expect(res.reason).toBe('fence_invalid');
    });

    // 2. Mismatched accountScope / dbInstanceId / workspaceEpoch -> fence_invalid
    await act(async () => {
      const badScope = await hook.result.current.commitSourcesInUploading(
        { sourceEmployeeName: '错账号', filesByMonth: { 1: makeSourceFile(1, 2026) } },
        undefined,
        { expectedAccountScope: 'other-account' },
      );
      expect(badScope.ok).toBe(false);
      expect(badScope.reason).toBe('fence_invalid');

      const badDb = await hook.result.current.commitSourcesInUploading(
        { sourceEmployeeName: '错实例', filesByMonth: { 1: makeSourceFile(1, 2026) } },
        undefined,
        { expectedDbInstanceId: 'stale-db-instance' },
      );
      expect(badDb.ok).toBe(false);
      expect(badDb.reason).toBe('fence_invalid');

      const badWsEpoch = await hook.result.current.commitSourcesInUploading(
        { sourceEmployeeName: '错工作区代次', filesByMonth: { 1: makeSourceFile(1, 2026) } },
        undefined,
        { expectedWorkspaceEpoch: initialFence.snapshot.workspaceEpoch + 99 },
      );
      expect(badWsEpoch.ok).toBe(false);
      expect(badWsEpoch.reason).toBe('fence_invalid');
    });

    // 3. Stale expectedSessionEpoch -> epoch_mismatch
    await act(async () => {
      const badEpoch = await hook.result.current.commitSourcesInUploading(
        { sourceEmployeeName: '错代次', filesByMonth: { 1: makeSourceFile(1, 2026) } },
        undefined,
        { expectedSessionEpoch: 5 },
      );
      expect(badEpoch.ok).toBe(false);
      expect(badEpoch.reason).toBe('epoch_mismatch');
    });

    // 4. Invalidated fence after year round-trip (2026 -> 2025 -> 2026) -> fence_invalid
    await act(async () => {
      await hook.result.current.selectYear(2025);
      await hook.result.current.selectYear(2026);
    });
    await act(async () => {
      const staleFenceRes = await hook.result.current.commitSourcesInUploading(
        { sourceEmployeeName: '失效围栏', filesByMonth: { 1: makeSourceFile(1, 2026) } },
        undefined,
        { fence: initialFence },
      );
      expect(staleFenceRes.ok).toBe(false);
      expect(staleFenceRes.reason).toBe('fence_invalid');
    });

    const dbAfterRejects = await loadAccountStoreV2(scope, { createIfMissing: false });
    expect(dbAfterRejects.status).toBe('ok');
    if (dbAfterRejects.status === 'ok') {
      expect(dbAfterRejects.partitions['year:2025']?.sources ?? null).toBeNull();
      expect(dbAfterRejects.partitions['year:2026']?.sources ?? null).toBeNull();
      expect(dbAfterRejects.partitions['year:2026']?.state.revision ?? 0).toBe(0);
    }

    // 5. Valid matching options succeed!
    const freshFence = hook.result.current.captureFence();
    await act(async () => {
      const okRes = await hook.result.current.commitSourcesInUploading(
        { sourceEmployeeName: '合法写入', filesByMonth: { 2: makeSourceFile(2, 2026) } },
        undefined,
        {
          targetYearKey: 'year:2026',
          expectedAccountScope: scope,
          expectedDbInstanceId: dbInst,
          expectedSessionEpoch: 0,
          expectedWorkspaceEpoch: freshFence.snapshot.workspaceEpoch,
          fence: freshFence,
        },
      );
      expect(okRes.ok).toBe(true);
    });

    hook.unmount();
  });

  it('[P1-4] aborts commitYearCommand, undo, and redo when flushPendingSave fails, preserving conflictDraft and stacks', async () => {
    const hook = renderHook(() =>
      useAnnualSession({ tabSenderId: 'tab_p1_4', autoSaveDebounceMs: 500 }),
    );
    await waitFor(() => {
      expect(hook.result.current.isHydrated).toBe(true);
    });

    const scope = hook.result.current.accountScope!;
    const dbInst = hook.result.current.dbInstanceId!;

    await act(async () => {
      await hook.result.current.commitSourcesInUploading({
        sourceEmployeeName: '测试员',
        filesByMonth: { 1: makeSourceFile(1, 2026) },
      });
      await hook.result.current.lockCurrentYearTrack('advanced');
      await hook.result.current.commitYearCommand(
        { type: 'ADVANCED_GO_TO_STEP', targetStep: 3 },
        { docFieldOverrides: { selfEvaluation: '初始文本' } },
      );
    });

    // 1. commitYearCommand aborts on flushPendingSave cas_conflict (stays on step 3, preserves conflictDraft)
    act(() => {
      hook.result.current.scheduleDebouncedStateSave({
        docFieldOverrides: { selfEvaluation: '命令前未落盘草稿' },
      });
    });
    const peerCmdConflict = await commitYearPartitionCas({
      accountScope: scope,
      yearKey: 'year:2026',
      expectedDbInstanceId: dbInst,
      expectedSessionEpoch: 0,
      expectedRevision: hook.result.current.activePartition.state.revision,
      statePatch: { docFieldOverrides: { selfEvaluation: '远端已提交文本' } },
    });
    expect(peerCmdConflict.ok).toBe(true);

    await act(async () => {
      const cmdRes = await hook.result.current.commitYearCommand(
        { type: 'FINALIZE_ADVANCED_WORD', documentRevision: 0 },
        undefined,
        { bumpDocumentRevision: true },
      );
      expect(cmdRes.ok).toBe(false);
      expect(cmdRes.reason).toBe('cas_conflict');
    });
    expect(hook.result.current.activePartition.state.state).toEqual({
      status: 'advancedLocked',
      step: 3,
    });
    expect(hook.result.current.activePartition.state.docFieldOverrides.selfEvaluation).toBe(
      '远端已提交文本',
    );
    expect(
      hook.result.current.conflictDraft?.localPatch.docFieldOverrides?.selfEvaluation,
    ).toBe('命令前未落盘草稿');

    // Clear conflict draft for next checks
    act(() => {
      hook.result.current.dismissConflictDraft();
    });

    // 2a. undo aborts on flushPendingSave tx_aborted without popping undo or pushing redo
    act(() => {
      hook.result.current.pushHistorySnapshot({
        docFieldOverrides: { selfEvaluation: '快照1' },
      });
      hook.result.current.scheduleDebouncedStateSave({
        docFieldOverrides: { selfEvaluation: '待刷新失败文本' },
      });
    });
    expect(hook.result.current.canUndo).toBe(true);
    expect(hook.result.current.canRedo).toBe(false);

    idbEnv.faults.delayAbortAfterPutSuccessMs = 30;
    await act(async () => {
      const undoTxFail = await hook.result.current.undo();
      expect(undoTxFail.ok).toBe(false);
    });
    delete idbEnv.faults.delayAbortAfterPutSuccessMs;
    expect(hook.result.current.canUndo).toBe(true);
    expect(hook.result.current.canRedo).toBe(false);

    // 2b. undo aborts on flushPendingSave cas_conflict (preserves conflictDraft, keeps remote text, no redo pushed)
    act(() => {
      hook.result.current.scheduleDebouncedStateSave({
        docFieldOverrides: { selfEvaluation: 'undo冲突草稿' },
      });
    });
    const peerUndoConflict = await commitYearPartitionCas({
      accountScope: scope,
      yearKey: 'year:2026',
      expectedDbInstanceId: dbInst,
      expectedSessionEpoch: 0,
      expectedRevision: hook.result.current.activePartition.state.revision,
      statePatch: { docFieldOverrides: { selfEvaluation: '远端undo基准' } },
    });
    expect(peerUndoConflict.ok).toBe(true);
    await act(async () => {
      const undoConflict = await hook.result.current.undo();
      expect(undoConflict.ok).toBe(false);
      expect(undoConflict.reason).toBe('cas_conflict');
    });
    expect(hook.result.current.activePartition.state.docFieldOverrides.selfEvaluation).toBe(
      '远端undo基准',
    );
    expect(
      hook.result.current.conflictDraft?.localPatch.docFieldOverrides?.selfEvaluation,
    ).toBe('undo冲突草稿');
    expect(hook.result.current.canRedo).toBe(false);

    act(() => {
      hook.result.current.dismissConflictDraft();
    });

    // 3a. Prepare canRedo === true, canUndo === false, then redo aborts on tx_aborted leaving stacks intact
    act(() => {
      hook.result.current.pushHistorySnapshot({
        docFieldOverrides: { selfEvaluation: 'redo前快照' },
      });
    });
    await act(async () => {
      const uOk = await hook.result.current.undo();
      expect(uOk.ok).toBe(true);
    });
    expect(hook.result.current.canUndo).toBe(false);
    expect(hook.result.current.canRedo).toBe(true);

    act(() => {
      hook.result.current.scheduleDebouncedStateSave({
        docFieldOverrides: { selfEvaluation: 'redo刷新失败草稿' },
      });
    });
    idbEnv.faults.delayAbortAfterPutSuccessMs = 30;
    await act(async () => {
      const redoTxFail = await hook.result.current.redo();
      expect(redoTxFail.ok).toBe(false);
    });
    delete idbEnv.faults.delayAbortAfterPutSuccessMs;
    expect(hook.result.current.canUndo).toBe(false);
    expect(hook.result.current.canRedo).toBe(true);

    // 3b. redo aborts on flushPendingSave cas_conflict (preserves conflictDraft, keeps remote text, no undo pushed)
    act(() => {
      hook.result.current.scheduleDebouncedStateSave({
        docFieldOverrides: { selfEvaluation: 'redo冲突草稿' },
      });
    });
    const peerRedoConflict = await commitYearPartitionCas({
      accountScope: scope,
      yearKey: 'year:2026',
      expectedDbInstanceId: dbInst,
      expectedSessionEpoch: 0,
      expectedRevision: hook.result.current.activePartition.state.revision,
      statePatch: { docFieldOverrides: { selfEvaluation: '远端redo基准' } },
    });
    expect(peerRedoConflict.ok).toBe(true);
    await act(async () => {
      const redoConflict = await hook.result.current.redo();
      expect(redoConflict.ok).toBe(false);
      expect(redoConflict.reason).toBe('cas_conflict');
    });
    expect(hook.result.current.activePartition.state.docFieldOverrides.selfEvaluation).toBe(
      '远端redo基准',
    );
    expect(
      hook.result.current.conflictDraft?.localPatch.docFieldOverrides?.selfEvaluation,
    ).toBe('redo冲突草稿');
    expect(hook.result.current.canUndo).toBe(false);

    hook.unmount();
  });

  it('[P2-7 & P1-8] recovers from hydration upgrade_blocked via deduplicated retryFailedSave and catches unexpected hydration throws cleanly', async () => {
    // 1. Initial upgrade_blocked -> saveStatus failed, isSourceEditable false
    idbEnv.faults.blockUpgradeOnOpen = true;
    const hook = renderHook(() => useAnnualSession({ tabSenderId: 'tab_p2_7' }));
    await waitFor(() => {
      expect(hook.result.current.isHydrated).toBe(true);
    });
    expect(hook.result.current.saveStatus).toBe('failed');
    expect(hook.result.current.isSourceEditable).toBe(false);
    expect(hook.result.current.storeError).toBeTruthy();

    // Retrying while still blocked returns storage_unavailable cleanly
    await act(async () => {
      const stillBlocked = await hook.result.current.retryFailedSave();
      expect(stillBlocked?.ok).toBe(false);
      expect(stillBlocked?.reason).toBe('storage_unavailable');
    });
    expect(hook.result.current.saveStatus).toBe('failed');
    expect(hook.result.current.isSourceEditable).toBe(false);

    // Clear block fault and invoke retryFailedSave concurrently -> deduplicated single hydration recovery!
    idbEnv.faults.blockUpgradeOnOpen = false;
    const dedupSpy = vi.spyOn(accountStore, 'loadAccountStoreV2');
    await act(async () => {
      const [r1, r2] = await Promise.all([
        hook.result.current.retryFailedSave(),
        hook.result.current.retryFailedSave(),
      ]);
      expect(r1?.ok).toBe(true);
      expect(r2?.ok).toBe(true);
    });
    expect(dedupSpy).toHaveBeenCalledTimes(1);
    dedupSpy.mockRestore();
    expect(hook.result.current.isSourceEditable).toBe(true);
    expect(hook.result.current.storeError).toBeNull();
    expect(hook.result.current.saveStatus).toBe('idle');
    hook.unmount();

    // 2. Unexpected throw during hydrateAccountStore -> never hangs unhydrated, surfaces error, recovers on retryFailedSave
    const spy = vi
      .spyOn(accountStore, 'loadAccountStoreV2')
      .mockRejectedValueOnce(new Error('unexpected IDB crash'));
    const throwHook = renderHook(() => useAnnualSession({ tabSenderId: 'tab_p1_8_throw' }));
    await waitFor(() => {
      expect(throwHook.result.current.isHydrated).toBe(true);
    });
    expect(throwHook.result.current.saveStatus).toBe('failed');
    expect(throwHook.result.current.isSourceEditable).toBe(false);
    expect(throwHook.result.current.storeError).toContain('unexpected IDB crash');

    await act(async () => {
      const recovered = await throwHook.result.current.retryFailedSave();
      expect(recovered?.ok).toBe(true);
    });
    expect(throwHook.result.current.isSourceEditable).toBe(true);
    expect(throwHook.result.current.storeError).toBeNull();
    expect(spy).toHaveBeenCalledTimes(2);
    spy.mockRestore();
    throwHook.unmount();
  });
});

