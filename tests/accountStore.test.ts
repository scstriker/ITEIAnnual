import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import type { ArbitrationItem, SourceMonthManifestEntry } from '../src/core/contract';
import type { PersistedAccountState, PersistedPartitionRecord, AccountSyncEvent } from '../src/core/accountStore';
import {
  AVAILABLE_SUMMARY_YEARS,
  broadcastAccountSync,
  commitYearPartitionCas,
  computeArbitrationEvidenceFingerprint,
  computeBufferContentHash,
  computeSourceManifestHash,
  createDefaultPptDisplayOptions,
  createDefaultQuickPresetSelections,
  getAccountDbName,
  getTabSenderId,
  isValidAccountSyncEvent,
  isValidSummaryYear,
  isValidYearKey,
  loadAccountStoreV2,
  loadAccountWorkspaceState,
  loadYearPartitionV2,
  normalizeAccountScope,
  purgeAccountWorkspaceState,
  resetYearPartitionCas,
  resolveAnnualApiUrl,
  saveAccountWorkspaceState,
  subscribeAccountSync,
  updateSelectedYearMeta,
  yearKey,
} from '../src/core/accountStore';

// ============================================================================
// Self-Contained In-Memory IndexedDB & BroadcastChannel Test Harness
// ============================================================================

interface InMemoryStoreData {
  keyPath: string;
  records: Map<string, unknown>;
}

interface InMemoryDatabaseRecord {
  name: string;
  version: number;
  stores: Map<string, InMemoryStoreData>;
  openConnections: Set<MockIDBDatabase>;
  activeTransactions?: Set<MockIDBTransaction>;
  waitingTransactions?: MockIDBTransaction[];
}

interface FaultInjectionConfig {
  throwOnOpen?: Error;
  failOpenAsync?: boolean;
  blockUpgradeOnOpen?: boolean;
  throwOnPut?: Error;
  failPutAsync?: boolean;
  abortTxOnPut?: boolean;
  delayAbortAfterPutSuccessMs?: number;
  failDeleteAsync?: boolean;
  keepStubbornConnectionOnDelete?: boolean;
}

class MockDOMStringList {
  private readonly getNames: () => string[];

  constructor(getNames: () => string[]) {
    this.getNames = getNames;
  }

  get length(): number {
    return this.getNames().length;
  }

  contains(name: string): boolean {
    return this.getNames().includes(name);
  }

  item(index: number): string | null {
    return this.getNames()[index] ?? null;
  }
}

class MockIDBRequest<T = unknown> {
  result!: T;
  error: DOMException | Error | null = null;
  onsuccess: ((ev: Event) => void) | null = null;
  onerror: ((ev: Event) => void) | null = null;
}

class MockIDBOpenDBRequest extends MockIDBRequest<MockIDBDatabase> {
  transaction: MockIDBTransaction | null = null;
  onupgradeneeded: ((ev: IDBVersionChangeEvent) => void) | null = null;
  onblocked: ((ev: Event) => void) | null = null;
}

class MockIDBObjectStore {
  private readonly storeData: InMemoryStoreData;
  private readonly tx: MockIDBTransaction;
  private readonly faults: FaultInjectionConfig;

  constructor(storeData: InMemoryStoreData, tx: MockIDBTransaction, faults: FaultInjectionConfig) {
    this.storeData = storeData;
    this.tx = tx;
    this.faults = faults;
  }

  get(key: string): MockIDBRequest<unknown> {
    this.tx.ensureActive();
    const req = new MockIDBRequest<unknown>();
    this.tx.trackRequest();
    this.tx.scheduleRequest(() => {
      if (this.tx.aborted) return;
      const stored = this.storeData.records.get(String(key));
      req.result = stored !== undefined ? structuredClone(stored) : undefined;
      req.onsuccess?.(new Event('success'));
      this.tx.completeRequest();
    });
    return req;
  }

  put(value: unknown): MockIDBRequest<unknown> {
    this.tx.ensureActive();
    if (this.tx.mode === 'readonly') {
      throw new DOMException('Transaction is read-only', 'ReadOnlyError');
    }
    if (this.faults.throwOnPut) {
      throw this.faults.throwOnPut;
    }

    const req = new MockIDBRequest<unknown>();
    this.tx.trackRequest();
    this.tx.scheduleRequest(() => {
      if (this.tx.aborted) return;
      if (this.faults.failPutAsync) {
        req.error = new DOMException('Quota exceeded during write', 'QuotaExceededError');
        req.onerror?.(new Event('error'));
        this.tx.abortWithError(req.error);
        return;
      }

      const cloned = structuredClone(value) as Record<string, unknown>;
      const recordKey = String(cloned[this.storeData.keyPath]);
      req.result = recordKey;

      if (this.faults.abortTxOnPut) {
        req.onsuccess?.(new Event('success'));
        this.tx.abortWithError(new DOMException('Commit quota exceeded', 'QuotaExceededError'));
        return;
      }

      if (
        typeof this.faults.delayAbortAfterPutSuccessMs === 'number' &&
        this.faults.delayAbortAfterPutSuccessMs > 0
      ) {
        const delayMs = this.faults.delayAbortAfterPutSuccessMs;
        this.storeData.records.set(recordKey, cloned);
        req.onsuccess?.(new Event('success'));
        setTimeout(() => {
          this.tx.abortWithError(
            new DOMException('Delayed commit quota exceeded', 'QuotaExceededError'),
          );
        }, delayMs);
        return;
      }

      this.storeData.records.set(recordKey, cloned);
      req.onsuccess?.(new Event('success'));
      this.tx.completeRequest();
    });
    return req;
  }

  delete(key: string): MockIDBRequest<undefined> {
    this.tx.ensureActive();
    if (this.tx.mode === 'readonly') {
      throw new DOMException('Transaction is read-only', 'ReadOnlyError');
    }
    const req = new MockIDBRequest<undefined>();
    this.tx.trackRequest();
    this.tx.scheduleRequest(() => {
      if (this.tx.aborted) return;
      this.storeData.records.delete(String(key));
      req.result = undefined;
      req.onsuccess?.(new Event('success'));
      this.tx.completeRequest();
    });
    return req;
  }

  clear(): MockIDBRequest<undefined> {
    this.tx.ensureActive();
    if (this.tx.mode === 'readonly') {
      throw new DOMException('Transaction is read-only', 'ReadOnlyError');
    }
    const req = new MockIDBRequest<undefined>();
    this.tx.trackRequest();
    this.tx.scheduleRequest(() => {
      if (this.tx.aborted) return;
      this.storeData.records.clear();
      req.result = undefined;
      req.onsuccess?.(new Event('success'));
      this.tx.completeRequest();
    });
    return req;
  }
}

class MockIDBTransaction {
  readonly db: MockIDBDatabase;
  readonly mode: IDBTransactionMode;
  readonly scopeStoreNames: string[];
  private readonly storeNames: Set<string>;
  private readonly faults: FaultInjectionConfig;
  private readonly rollbackSnapshots = new Map<string, Map<string, unknown>>();
  private readonly queuedTasks: Array<() => void> = [];
  private started = false;
  private pendingRequests = 0;
  private finished = false;
  aborted = false;
  error: DOMException | Error | null = null;

  oncomplete: ((ev: Event) => void) | null = null;
  onerror: ((ev: Event) => void) | null = null;
  onabort: ((ev: Event) => void) | null = null;

  constructor(
    db: MockIDBDatabase,
    storeNames: string | string[],
    mode: IDBTransactionMode,
    faults: FaultInjectionConfig,
  ) {
    this.db = db;
    this.mode = mode;
    this.scopeStoreNames = Array.isArray(storeNames) ? [...storeNames] : [storeNames];
    this.storeNames = new Set(this.scopeStoreNames);
    this.faults = faults;
    if (mode === 'versionchange') {
      this.activateNow();
    } else {
      if (!db.backing.activeTransactions) db.backing.activeTransactions = new Set();
      if (!db.backing.waitingTransactions) db.backing.waitingTransactions = [];
      if (this.canRunConcurrentlyWith(db.backing.activeTransactions)) {
        db.backing.activeTransactions.add(this);
        this.activateNow();
      } else {
        db.backing.waitingTransactions.push(this);
      }
    }
  }

  private conflictsWith(other: MockIDBTransaction): boolean {
    if (this.mode === 'readonly' && other.mode === 'readonly') {
      return false;
    }
    for (const s of this.storeNames) {
      if (other.storeNames.has(s)) {
        return true;
      }
    }
    return false;
  }

  private canRunConcurrentlyWith(activeSet: Set<MockIDBTransaction>): boolean {
    for (const active of activeSet) {
      if (this.conflictsWith(active)) {
        return false;
      }
    }
    return true;
  }

  private activateNow(): void {
    if (this.started) return;
    this.started = true;
    if (this.mode !== 'readonly') {
      for (const name of this.storeNames) {
        const store = this.db.backing.stores.get(name);
        if (store) {
          this.rollbackSnapshots.set(name, structuredClone(store.records));
        }
      }
    }
    const tasks = this.queuedTasks.splice(0, this.queuedTasks.length);
    for (const task of tasks) {
      queueMicrotask(task);
    }
  }

  private releaseAndDrainQueue(): void {
    const backing = this.db.backing;
    backing.activeTransactions?.delete(this);
    if (!backing.waitingTransactions || !backing.activeTransactions) return;
    let idx = 0;
    while (idx < backing.waitingTransactions.length) {
      const candidate = backing.waitingTransactions[idx];
      if (candidate.finished || candidate.aborted) {
        backing.waitingTransactions.splice(idx, 1);
        continue;
      }
      if (candidate.canRunConcurrentlyWith(backing.activeTransactions)) {
        backing.waitingTransactions.splice(idx, 1);
        backing.activeTransactions.add(candidate);
        candidate.activateNow();
        continue;
      }
      idx += 1;
    }
  }

  scheduleRequest(fn: () => void): void {
    if (this.started) {
      queueMicrotask(fn);
    } else {
      this.queuedTasks.push(fn);
    }
  }

  ensureActive(): void {
    if (this.finished || this.aborted) {
      throw new DOMException('Transaction is no longer active', 'TransactionInactiveError');
    }
  }

  objectStore(name: string): MockIDBObjectStore {
    this.ensureActive();
    if (!this.storeNames.has(name) && this.mode !== 'versionchange') {
      throw new DOMException(`Store ${name} not in transaction scope`, 'NotFoundError');
    }
    const storeData = this.db.backing.stores.get(name);
    if (!storeData) {
      throw new DOMException(`Store ${name} does not exist`, 'NotFoundError');
    }
    return new MockIDBObjectStore(storeData, this, this.faults);
  }

  trackRequest(): void {
    this.pendingRequests += 1;
  }

  completeRequest(): void {
    this.pendingRequests -= 1;
    if (this.pendingRequests <= 0 && !this.finished && !this.aborted) {
      queueMicrotask(() => {
        if (this.finished || this.aborted) return;
        this.finished = true;
        this.releaseAndDrainQueue();
        this.oncomplete?.(new Event('complete'));
      });
    }
  }

  private restoreRollbackSnapshots(): void {
    if (!this.started) return;
    for (const [name, snapshot] of this.rollbackSnapshots.entries()) {
      const store = this.db.backing.stores.get(name);
      if (store) {
        store.records = structuredClone(snapshot);
      }
    }
  }

  abort(): void {
    this.abortWithError(new DOMException('Transaction aborted', 'AbortError'));
  }

  abortWithError(err: DOMException | Error): void {
    if (this.finished || this.aborted) return;
    this.aborted = true;
    this.finished = true;
    this.error = err;
    this.queuedTasks.length = 0;
    this.restoreRollbackSnapshots();
    this.releaseAndDrainQueue();
    queueMicrotask(() => {
      this.onerror?.(new Event('error'));
      this.onabort?.(new Event('abort'));
    });
  }
}

class MockIDBDatabase {
  readonly backing: InMemoryDatabaseRecord;
  private readonly faults: FaultInjectionConfig;
  readonly objectStoreNames: MockDOMStringList;
  closed = false;
  onversionchange: ((ev: Event) => void) | null = null;

  constructor(backing: InMemoryDatabaseRecord, faults: FaultInjectionConfig) {
    this.backing = backing;
    this.faults = faults;
    this.objectStoreNames = new MockDOMStringList(() => Array.from(this.backing.stores.keys()));
  }

  get name(): string {
    return this.backing.name;
  }

  get version(): number {
    return this.backing.version;
  }

  createObjectStore(name: string, options?: { keyPath?: string }): Record<string, never> {
    if (this.backing.stores.has(name)) {
      throw new DOMException(`Object store ${name} already exists`, 'ConstraintError');
    }
    this.backing.stores.set(name, {
      keyPath: options?.keyPath ?? 'id',
      records: new Map(),
    });
    return {};
  }

  transaction(storeNames: string | string[], mode: IDBTransactionMode = 'readonly'): MockIDBTransaction {
    if (this.closed) {
      throw new DOMException('Database connection is closed', 'InvalidStateError');
    }
    return new MockIDBTransaction(this, storeNames, mode, this.faults);
  }

  close(): void {
    if (this.closed) return;
    this.closed = true;
    this.backing.openConnections.delete(this);
  }
}

class InMemoryIDBHarness {
  readonly databases = new Map<string, InMemoryDatabaseRecord>();
  faults: FaultInjectionConfig = {};
  deleteCalls: string[] = [];
  blockedDeleteCalls: string[] = [];

  transactionLayouts: Array<{ dbName: string; storeNames: string[]; mode: IDBTransactionMode }> = [];

  createFactory(): IDBFactory {
    const harness = this;
    return {
      open(name: string, version?: number): IDBOpenDBRequest {
        if (harness.faults.throwOnOpen) {
          throw harness.faults.throwOnOpen;
        }
        const req = new MockIDBOpenDBRequest();
        queueMicrotask(() => {
          if (harness.faults.failOpenAsync) {
            req.error = new DOMException('Failed to open IndexedDB', 'SecurityError');
            req.onerror?.(new Event('error'));
            return;
          }

          let backing = harness.databases.get(name);
          const oldVersion = backing ? backing.version : 0;
          const targetVersion = version ?? (backing ? backing.version : 1);

          if (backing && targetVersion < backing.version) {
            req.error = new DOMException(
              `Requested version (${targetVersion}) is lower than existing version (${backing.version})`,
              'VersionError',
            );
            req.onerror?.(new Event('error'));
            return;
          }

          const needsUpgrade = !backing || targetVersion > backing.version;
          if (needsUpgrade && backing && backing.openConnections.size > 0) {
            for (const existingConn of Array.from(backing.openConnections)) {
              existingConn.onversionchange?.(new Event('versionchange'));
            }
          }

          if (
            needsUpgrade &&
            (harness.faults.blockUpgradeOnOpen || (backing && backing.openConnections.size > 0))
          ) {
            req.onblocked?.(new Event('blocked'));
            return;
          }

          const preUpgradeStoresSnapshot = backing ? structuredClone(backing.stores) : null;
          if (!backing) {
            backing = {
              name,
              version: targetVersion,
              stores: new Map(),
              openConnections: new Set(),
            };
            harness.databases.set(name, backing);
          } else if (needsUpgrade) {
            backing.version = targetVersion;
          }

          const baseConn = new MockIDBDatabase(backing, harness.faults);
          const origTransaction = baseConn.transaction.bind(baseConn);
          baseConn.transaction = (
            storeNames: string | string[],
            mode: IDBTransactionMode = 'readonly',
          ) => {
            const tx = origTransaction(storeNames, mode);
            harness.transactionLayouts.push({
              dbName: name,
              storeNames: [...tx.scopeStoreNames],
              mode,
            });
            return tx;
          };

          backing.openConnections.add(baseConn);
          req.result = baseConn;

          if (needsUpgrade) {
            const upgradeTx = new MockIDBTransaction(
              baseConn,
              Array.from(backing.stores.keys()),
              'versionchange',
              harness.faults,
            );
            req.transaction = upgradeTx;
            const versionEvent = Object.assign(new Event('upgradeneeded'), {
              oldVersion,
              newVersion: targetVersion,
            }) as IDBVersionChangeEvent;
            req.onupgradeneeded?.(versionEvent);

            if (upgradeTx.aborted) {
              baseConn.close();
              if (oldVersion === 0) {
                harness.databases.delete(name);
              } else if (preUpgradeStoresSnapshot) {
                backing.version = oldVersion;
                backing.stores = preUpgradeStoresSnapshot;
              }
              req.transaction = null;
              req.error = upgradeTx.error ?? new DOMException('Upgrade aborted', 'AbortError');
              req.onerror?.(new Event('error'));
              return;
            }
            req.transaction = null;
          }
          req.onsuccess?.(new Event('success'));
        });
        return req as unknown as IDBOpenDBRequest;
      },

      deleteDatabase(name: string): IDBOpenDBRequest {
        harness.deleteCalls.push(name);
        const req = new MockIDBOpenDBRequest();
        queueMicrotask(() => {
          if (harness.faults.failDeleteAsync) {
            req.error = new DOMException('Delete failed', 'UnknownError');
            req.onerror?.(new Event('error'));
            return;
          }

          const backing = harness.databases.get(name);
          if (backing && backing.openConnections.size > 0) {
            for (const conn of Array.from(backing.openConnections)) {
              conn.onversionchange?.(new Event('versionchange'));
            }
          }

          if (
            (backing && backing.openConnections.size > 0) ||
            harness.faults.keepStubbornConnectionOnDelete
          ) {
            harness.blockedDeleteCalls.push(name);
            req.onblocked?.(new Event('blocked'));
            return;
          }

          harness.databases.delete(name);
          req.onsuccess?.(new Event('success'));
        });
        return req as unknown as IDBOpenDBRequest;
      },

      cmp(first: unknown, second: unknown): number {
        return String(first).localeCompare(String(second));
      },

      async databases(): Promise<IDBDatabaseInfo[]> {
        return Array.from(harness.databases.values()).map((d) => ({
          name: d.name,
          version: d.version,
        }));
      },
    } as IDBFactory;
  }

  getOpenConnectionCount(dbName: string): number {
    return this.databases.get(dbName)?.openConnections.size ?? 0;
  }

  getRawStoredRoot(dbName: string): Record<string, unknown> | undefined {
    return this.databases.get(dbName)?.stores.get('workspace')?.records.get('workspace_root') as
      | Record<string, unknown>
      | undefined;
  }

  setRawStoredRoot(dbName: string, value: unknown): void {
    const store = this.databases.get(dbName)?.stores.get('workspace');
    if (!store) {
      throw new Error(`Missing workspace store in ${dbName}`);
    }
    store.records.set('workspace_root', value);
  }

  seedLegacyV1Database(dbName: string, rootRecord?: unknown): void {
    const stores = new Map<string, InMemoryStoreData>();
    const workspaceRecords = new Map<string, unknown>();
    if (rootRecord !== undefined) {
      workspaceRecords.set('workspace_root', structuredClone(rootRecord));
    }
    stores.set('workspace', { keyPath: 'id', records: workspaceRecords });
    this.databases.set(dbName, {
      name: dbName,
      version: 1,
      stores,
      openConnections: new Set(),
    });
  }

  seedFutureDatabase(dbName: string, futureVersion: number): void {
    const stores = new Map<string, InMemoryStoreData>();
    const metaRecords = new Map<string, unknown>();
    metaRecords.set('account_meta', { id: 'account_meta', schemaVersion: futureVersion, sentinel: 'keep' });
    stores.set('account_meta', { keyPath: 'id', records: metaRecords });
    this.databases.set(dbName, {
      name: dbName,
      version: futureVersion,
      stores,
      openConnections: new Set(),
    });
  }

  getStoreRecord(dbName: string, storeName: string, key: string): unknown {
    return this.databases.get(dbName)?.stores.get(storeName)?.records.get(key);
  }

  setStoreRecord(dbName: string, storeName: string, key: string, value: unknown): void {
    const store = this.databases.get(dbName)?.stores.get(storeName);
    if (!store) {
      throw new Error(`Missing store ${storeName} in ${dbName}`);
    }
    store.records.set(key, structuredClone(value));
  }
}

class MockBroadcastChannelPeer implements BroadcastChannel {
  private readonly hub: MockBroadcastChannelHub;
  readonly name: string;
  onmessage: ((this: BroadcastChannel, ev: MessageEvent) => unknown) | null = null;
  onmessageerror: ((this: BroadcastChannel, ev: MessageEvent) => unknown) | null = null;
  closed = false;
  readonly listeners = new Set<(ev: MessageEvent) => void>();

  constructor(hub: MockBroadcastChannelHub, name: string) {
    this.hub = hub;
    this.name = name;
    let bucket = this.hub.channelsByName.get(name);
    if (!bucket) {
      bucket = new Set();
      this.hub.channelsByName.set(name, bucket);
    }
    bucket.add(this);
  }

  postMessage(message: unknown): void {
    if (this.closed) {
      throw new DOMException('BroadcastChannel is closed', 'InvalidStateError');
    }
    const bucket = this.hub.channelsByName.get(this.name);
    if (!bucket) return;
    const clonedPayload = structuredClone(message);
    for (const peer of Array.from(bucket)) {
      if (peer === this || peer.closed) continue;
      const event = new MessageEvent('message', { data: structuredClone(clonedPayload) });
      peer.onmessage?.call(peer, event);
      for (const listener of peer.listeners) {
        listener(event);
      }
    }
  }

  close(): void {
    this.closed = true;
    this.hub.channelsByName.get(this.name)?.delete(this);
  }

  addEventListener(type: string, listener: EventListenerOrEventListenerObject): void {
    if (type !== 'message') return;
    if (typeof listener === 'function') {
      this.listeners.add(listener as (ev: MessageEvent) => void);
    }
  }

  removeEventListener(type: string, listener: EventListenerOrEventListenerObject): void {
    if (type !== 'message') return;
    if (typeof listener === 'function') {
      this.listeners.delete(listener as (ev: MessageEvent) => void);
    }
  }

  dispatchEvent(): boolean {
    return true;
  }
}

class MockBroadcastChannelHub {
  readonly channelsByName = new Map<string, Set<MockBroadcastChannelPeer>>();

  createConstructor(): typeof BroadcastChannel {
    const hub = this;
    return class BoundMockBroadcastChannel extends MockBroadcastChannelPeer {
      constructor(name: string) {
        super(hub, name);
      }
    } as unknown as typeof BroadcastChannel;
  }
}

// ============================================================================
// Fixture Builders
// ============================================================================

function buildSamplePartition(overrides?: Partial<PersistedPartitionRecord>): PersistedPartitionRecord {
  const month3Bytes = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0x0a, 0x0b, 0x0c]);
  const priorBytes = new Uint8Array([0x50, 0x4b, 0x07, 0x08, 0x99, 0xaa]);
  const pngBytes = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);

  return {
    key: 'year:2026',
    label: '测试人员甲 · 2026 年度',
    employeeName: '测试人员甲',
    year: 2026,
    yearLocked: true,
    seedReports: [],
    monthlyFiles: [{ filename: '2026-03.xlsx', buffer: month3Bytes }],
    filesByMonth: {
      3: { filename: '2026-03.xlsx', buffer: new Uint8Array(month3Bytes) },
    },
    priorFileName: '2025_prior.docx',
    priorBuffer: priorBytes,
    priorBaseline: {
      year: 2025,
      employeeName: '测试人员甲',
      department: '智能传感研究室',
      jobTitle: '高级工程师',
      annualGoalsOverview: '完成新型工业传感器可靠性测试平台研制',
      categoryGoals: { 1: '推进重点纵向课题研发验收' },
      knownProjectAliases: [],
      embeddedMediaCount: 1,
    },
    meta: {
      year: 2026,
      employeeName: '测试人员甲',
      department: '智能传感研究室',
      jobTitle: '高级工程师',
      attachments: [
        {
          filename: 'arch.png',
          mimeType: 'image/png',
          data: pngBytes,
          caption: '系统架构示意图',
        },
      ],
    },
    bundle: null,
    baseDisambiguation: null,
    disambiguation: null,
    selectedOptions: { 'arb-1': 'opt-a' },
    userDisambigPatches: [],
    llmDisambigPatch: null,
    llmSynthPatch: { reportOverviewIntro: '全年围绕工业传感器平台开展攻关。' },
    docFieldOverrides: { suggestions: '建议加强跨部门测试工装共享。' },
    segmentOverrides: {
      seg_1: {
        mode: 'custom',
        customText: '完成传感器样机多工况标定与联调。',
        anchorSpanIds: ['M03#actual.cat1.i0'],
        canonicalName: '工业传感器测试平台',
      },
    },
    draftsByMonth: {
      11: {
        catId: 1,
        days: '6.5',
        content: '完成低温环境可靠性复测 - 6.5',
        stagedEntries: { 1: { content: '完成低温环境可靠性复测', days: 6.5 } },
      },
    },
    ledger: null,
    updatedAt: 1700000100000,
    ...overrides,
  };
}

function buildSampleAccountState(
  accountScope: string,
  partitionOverrides?: Partial<PersistedPartitionRecord>,
): PersistedAccountState {
  const part = buildSamplePartition(partitionOverrides);
  return {
    schemaVersion: 1,
    accountScope,
    activePartitionKey: part.key,
    partitionsByKey: {
      [part.key]: part,
    },
    landingDraftsByMonth: {
      12: {
        catId: 7,
        days: '4',
        content: '编制行业标准征求意见稿 - 4',
        stagedEntries: {},
      },
    },
    updatedAt: 1700000200000,
  };
}

// ============================================================================
// Unit Test Suites
// ============================================================================

describe('accountStore — API URL resolution, per-account IndexedDB isolation & BroadcastChannel sync', () => {
  const originalIndexedDB = Object.getOwnPropertyDescriptor(globalThis, 'indexedDB');
  const originalBroadcastChannel = Object.getOwnPropertyDescriptor(globalThis, 'BroadcastChannel');

  let idbHarness: InMemoryIDBHarness;
  let bcHub: MockBroadcastChannelHub;

  beforeEach(() => {
    idbHarness = new InMemoryIDBHarness();
    bcHub = new MockBroadcastChannelHub();

    Object.defineProperty(globalThis, 'indexedDB', {
      value: idbHarness.createFactory(),
      configurable: true,
      writable: true,
    });
    Object.defineProperty(globalThis, 'BroadcastChannel', {
      value: bcHub.createConstructor(),
      configurable: true,
      writable: true,
    });
  });

  afterEach(() => {
    if (originalIndexedDB) {
      Object.defineProperty(globalThis, 'indexedDB', originalIndexedDB);
    } else {
      delete (globalThis as { indexedDB?: unknown }).indexedDB;
    }

    if (originalBroadcastChannel) {
      Object.defineProperty(globalThis, 'BroadcastChannel', originalBroadcastChannel);
    } else {
      delete (globalThis as { BroadcastChannel?: unknown }).BroadcastChannel;
    }
  });

  describe('[P1-E] resolveAnnualApiUrl', () => {
    it('normalizes bare, relative, and prefixed endpoint paths to root-anchored /api/annual/*', () => {
      expect(resolveAnnualApiUrl('/health')).toBe('/api/annual/health');
      expect(resolveAnnualApiUrl('health')).toBe('/api/annual/health');
      expect(resolveAnnualApiUrl('./health')).toBe('/api/annual/health');
      expect(resolveAnnualApiUrl('./api/annual/health')).toBe('/api/annual/health');
      expect(resolveAnnualApiUrl('/api/annual/health')).toBe('/api/annual/health');
      expect(resolveAnnualApiUrl('disambiguate')).toBe('/api/annual/disambiguate');
      expect(resolveAnnualApiUrl('./api/annual/disambiguate')).toBe('/api/annual/disambiguate');
      expect(resolveAnnualApiUrl('synthesize')).toBe('/api/annual/synthesize');
      expect(resolveAnnualApiUrl('/api/annual/synthesize')).toBe('/api/annual/synthesize');
      expect(resolveAnnualApiUrl('/annual/api/annual/health')).toBe('/api/annual/health');
    });

    it('resolves identically against origin root when hosted under /annual/ subpath inside ITEINav', () => {
      const resolvedHealth = resolveAnnualApiUrl('./api/annual/health');
      const resolvedSynth = resolveAnnualApiUrl('synthesize');

      const subpathBase = 'https://nav.sensor-cloud.org/annual/';
      const standaloneBase = 'https://annual.sensor-cloud.org/';

      expect(new URL(resolvedHealth, subpathBase).toString()).toBe(
        'https://nav.sensor-cloud.org/api/annual/health',
      );
      expect(new URL(resolvedSynth, subpathBase).toString()).toBe(
        'https://nav.sensor-cloud.org/api/annual/synthesize',
      );
      expect(new URL(resolvedHealth, standaloneBase).toString()).toBe(
        'https://annual.sensor-cloud.org/api/annual/health',
      );
    });
  });

  describe('normalizeAccountScope & getAccountDbName', () => {
    it('normalizes authenticated viewer subjects and falls back to local-offline', () => {
      expect(normalizeAccountScope('Alice@ITEI.CN')).toBe('acct:alice@itei.cn');
      expect(normalizeAccountScope('  Bob@itei.cn  ')).toBe('acct:bob@itei.cn');
      expect(normalizeAccountScope('')).toBe('local-offline');
      expect(normalizeAccountScope('   ')).toBe('local-offline');
      expect(normalizeAccountScope(null)).toBe('local-offline');
      expect(normalizeAccountScope(undefined)).toBe('local-offline');
    });

    it('produces deterministic 16-hex-char hashed DB names without leaking raw subject emails', () => {
      const scopeA = normalizeAccountScope('alice@itei.cn');
      const scopeB = normalizeAccountScope('bob@itei.cn');
      const scopeOffline = normalizeAccountScope(null);

      const dbA1 = getAccountDbName(scopeA);
      const dbA2 = getAccountDbName(scopeA);
      const dbB = getAccountDbName(scopeB);
      const dbOffline = getAccountDbName(scopeOffline);

      expect(dbA1).toBe(dbA2);
      expect(dbA1).toMatch(/^itei_annual_v1_[0-9a-f]{16}$/);
      expect(dbB).toMatch(/^itei_annual_v1_[0-9a-f]{16}$/);
      expect(dbOffline).toMatch(/^itei_annual_v1_[0-9a-f]{16}$/);

      expect(dbA1).not.toBe(dbB);
      expect(dbA1).not.toBe(dbOffline);
      expect(dbB).not.toBe(dbOffline);

      expect(dbA1.toLowerCase()).not.toContain('alice');
      expect(dbA1.toLowerCase()).not.toContain('itei.cn');
      expect(dbA1).not.toContain('@');
    });
  });

  describe('Physical database isolation & fail-closed tamper validation', () => {
    it('isolates User A and User B into separate IndexedDB databases with zero cross-account visibility', async () => {
      const scopeAlice = normalizeAccountScope('alice@itei.cn');
      const scopeBob = normalizeAccountScope('bob@itei.cn');
      const scopeCarol = normalizeAccountScope('carol@itei.cn');

      const stateAlice = buildSampleAccountState(scopeAlice, {
        key: 'year:2026',
        employeeName: '人员A',
      });
      const stateBob = buildSampleAccountState(scopeBob, {
        key: 'year:2026',
        employeeName: '人员B',
      });

      expect(await saveAccountWorkspaceState(stateAlice)).toBe(true);
      expect(await saveAccountWorkspaceState(stateBob)).toBe(true);

      const dbAlice = getAccountDbName(scopeAlice);
      const dbBob = getAccountDbName(scopeBob);
      expect(idbHarness.databases.has(dbAlice)).toBe(true);
      expect(idbHarness.databases.has(dbBob)).toBe(true);
      expect(dbAlice).not.toBe(dbBob);

      // Every save must close its IDB connection immediately on tx completion
      expect(idbHarness.getOpenConnectionCount(dbAlice)).toBe(0);
      expect(idbHarness.getOpenConnectionCount(dbBob)).toBe(0);

      const loadedBob = await loadAccountWorkspaceState(scopeBob);
      expect(loadedBob).not.toBeNull();
      expect(loadedBob?.accountScope).toBe('acct:bob@itei.cn');
      expect(Object.keys(loadedBob?.partitionsByKey ?? {})).toEqual(['year:2026']);
      expect(loadedBob?.partitionsByKey['year:2026'].employeeName).toBe('人员B');

      const loadedAlice = await loadAccountWorkspaceState(scopeAlice);
      expect(loadedAlice?.accountScope).toBe('acct:alice@itei.cn');
      expect(Object.keys(loadedAlice?.partitionsByKey ?? {})).toEqual(['year:2026']);

      // Untouched account returns null
      expect(await loadAccountWorkspaceState(scopeCarol)).toBeNull();
      expect(idbHarness.getOpenConnectionCount(dbAlice)).toBe(0);
      expect(idbHarness.getOpenConnectionCount(dbBob)).toBe(0);
    });

    it('fails closed (returns null) if stored payload.accountScope or schemaVersion is tampered', async () => {
      const scopeAlice = normalizeAccountScope('alice@itei.cn');
      const stateAlice = buildSampleAccountState(scopeAlice);
      expect(await saveAccountWorkspaceState(stateAlice)).toBe(true);

      const dbAlice = getAccountDbName(scopeAlice);
      const rawRoot = idbHarness.getRawStoredRoot(dbAlice) as {
        id: string;
        payload: Record<string, unknown>;
      };
      expect(rawRoot).toBeDefined();

      // Tamper accountScope inside Alice's database to Bob's scope
      idbHarness.setRawStoredRoot(dbAlice, {
        id: 'workspace_root',
        payload: {
          ...rawRoot.payload,
          accountScope: 'acct:bob@itei.cn',
        },
      });
      expect(await loadAccountWorkspaceState(scopeAlice)).toBeNull();

      // Tamper schemaVersion to unsupported version
      idbHarness.setRawStoredRoot(dbAlice, {
        id: 'workspace_root',
        payload: {
          ...rawRoot.payload,
          accountScope: scopeAlice,
          schemaVersion: 99,
        },
      });
      expect(await loadAccountWorkspaceState(scopeAlice)).toBeNull();
    });
  });

  describe('Binary Uint8Array roundtrip & structured-clone rehydration fidelity', () => {
    it('preserves exact xlsx bytes across subarray/ArrayBuffer/DataView in v2 partition_sources while stripping deleted priorBuffer & attachments', async () => {
      const scope = normalizeAccountScope('alice@itei.cn');

      // Test sliced subarray view (non-zero byteOffset) + raw ArrayBuffer + DataView
      const backingPool = new Uint8Array([0xff, 0xee, 10, 20, 30, 40, 50, 0xdd]);
      const subarraySlice = backingPool.subarray(2, 7); // [10, 20, 30, 40, 50]
      const rawArrayBuffer = new Uint8Array([1, 3, 5, 7, 9, 11]).buffer;
      const dataViewSourceBytes = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 77, 88, 99]);
      const priorDocxBytes = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0xde, 0xad, 0xbe, 0xef]);
      const attachmentBytes = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 1, 2, 3, 4, 5]);

      const state = buildSampleAccountState(scope, {
        key: 'year:2026',
        isFrozen: true,
        monthlyFiles: [
          { filename: '2026-01.xlsx', buffer: subarraySlice },
          { filename: '2026-02.xlsx', buffer: rawArrayBuffer },
          { filename: '2026-03.xlsx', buffer: dataViewSourceBytes },
        ],
        filesByMonth: {
          1: { filename: '2026-01.xlsx', buffer: subarraySlice },
          2: { filename: '2026-02.xlsx', buffer: rawArrayBuffer },
          3: { filename: '2026-03.xlsx', buffer: dataViewSourceBytes },
        },
        priorBuffer: priorDocxBytes,
        meta: {
          year: 2026,
          employeeName: '测试人员甲',
          department: '智能传感研究室',
          jobTitle: '高级工程师',
          attachments: [
            {
              filename: 'chart.png',
              mimeType: 'image/png',
              data: attachmentBytes,
            },
          ],
        },
      });

      expect(await saveAccountWorkspaceState(state)).toBe(true);

      // Simulate structured-clone returning DataView on month 3 xlsx buffer
      const dbName = getAccountDbName(scope);
      const rawRoot = idbHarness.getRawStoredRoot(dbName) as {
        id: string;
        payload: PersistedAccountState;
      };
      const rawPart = rawRoot.payload.partitionsByKey['year:2026'];
      (rawPart.filesByMonth[3] as unknown as { buffer: unknown }).buffer = new DataView(
        dataViewSourceBytes.buffer.slice(0),
      );
      idbHarness.setRawStoredRoot(dbName, rawRoot);

      const loaded = await loadAccountWorkspaceState(scope);
      expect(loaded).not.toBeNull();
      const hydratedPart = loaded!.partitionsByKey['year:2026'];

      expect(hydratedPart.filesByMonth[1].buffer).toBeInstanceOf(Uint8Array);
      expect(Array.from(hydratedPart.filesByMonth[1].buffer as Uint8Array)).toEqual([10, 20, 30, 40, 50]);

      expect(hydratedPart.filesByMonth[2].buffer).toBeInstanceOf(Uint8Array);
      expect(Array.from(hydratedPart.filesByMonth[2].buffer as Uint8Array)).toEqual([1, 3, 5, 7, 9, 11]);

      expect(hydratedPart.filesByMonth[3].buffer).toBeInstanceOf(Uint8Array);
      expect(Array.from(hydratedPart.filesByMonth[3].buffer as Uint8Array)).toEqual(
        Array.from(dataViewSourceBytes),
      );

      // Deleted features (priorBuffer, priorBaseline, attachments, draftsByMonth, landingDraftsByMonth) are stripped in v2
      expect(hydratedPart.priorBuffer).toBeNull();
      expect(hydratedPart.priorBaseline).toBeNull();
      expect(hydratedPart.meta.attachments).toBeUndefined();
      expect(hydratedPart.draftsByMonth).toEqual({});
      expect(loaded!.landingDraftsByMonth).toBeUndefined();

      // workspace_root is cleaned up once migrated into v2 stores
      expect(idbHarness.getRawStoredRoot(dbName)).toBeUndefined();
    });
  });

  describe('purgeAccountWorkspaceState & zero open-handle blocking', () => {
    it('deletes only the target account database without open-connection blocking and leaves other accounts intact', async () => {
      const scopeAlice = normalizeAccountScope('alice@itei.cn');
      const scopeBob = normalizeAccountScope('bob@itei.cn');

      await saveAccountWorkspaceState(buildSampleAccountState(scopeAlice, { key: 'year:2026' }));
      await saveAccountWorkspaceState(buildSampleAccountState(scopeBob, { key: 'year:2026' }));
      await loadAccountWorkspaceState(scopeAlice);

      const dbAlice = getAccountDbName(scopeAlice);
      const dbBob = getAccountDbName(scopeBob);

      expect(idbHarness.getOpenConnectionCount(dbAlice)).toBe(0);
      expect(idbHarness.getOpenConnectionCount(dbBob)).toBe(0);

      const purged = await purgeAccountWorkspaceState(scopeAlice);
      expect(purged).toBe(true);
      expect(idbHarness.deleteCalls).toEqual([dbAlice]);
      expect(idbHarness.blockedDeleteCalls).toEqual([]);
      expect(idbHarness.databases.has(dbAlice)).toBe(false);
      expect(idbHarness.databases.has(dbBob)).toBe(true);

      // Alice is wiped; Bob remains completely untouched
      expect(await loadAccountWorkspaceState(scopeAlice)).toBeNull();
      const loadedBob = await loadAccountWorkspaceState(scopeBob);
      expect(loadedBob?.accountScope).toBe(scopeBob);
      expect(loadedBob?.partitionsByKey['year:2026']).toBeDefined();
    });

    it('never hangs if an external rogue connection permanently blocks deleteDatabase', async () => {
      const scopeAlice = normalizeAccountScope('alice@itei.cn');
      await saveAccountWorkspaceState(buildSampleAccountState(scopeAlice));

      idbHarness.faults.keepStubbornConnectionOnDelete = true;
      const purged = await purgeAccountWorkspaceState(scopeAlice);
      expect(purged).toBe(false);
      expect(idbHarness.blockedDeleteCalls).toEqual([getAccountDbName(scopeAlice)]);
    });
  });

  describe('Graceful fallback when IndexedDB is unavailable or throws errors', () => {
    it('returns null / false without throwing when indexedDB is undefined', async () => {
      Object.defineProperty(globalThis, 'indexedDB', {
        value: undefined,
        configurable: true,
        writable: true,
      });

      const scope = normalizeAccountScope('alice@itei.cn');
      expect(await loadAccountWorkspaceState(scope)).toBeNull();
      expect(await saveAccountWorkspaceState(buildSampleAccountState(scope))).toBe(false);
      expect(await purgeAccountWorkspaceState(scope)).toBe(false);
    });

    it('returns null / false without throwing when indexedDB getter or open throws SecurityError', async () => {
      Object.defineProperty(globalThis, 'indexedDB', {
        get() {
          throw new DOMException('The operation is insecure.', 'SecurityError');
        },
        configurable: true,
      });

      const scope = normalizeAccountScope('alice@itei.cn');
      expect(await loadAccountWorkspaceState(scope)).toBeNull();
      expect(await saveAccountWorkspaceState(buildSampleAccountState(scope))).toBe(false);
      expect(await purgeAccountWorkspaceState(scope)).toBe(false);

      // Restore harness and test open() throwing synchronously & failing asynchronously
      Object.defineProperty(globalThis, 'indexedDB', {
        value: idbHarness.createFactory(),
        configurable: true,
        writable: true,
      });
      idbHarness.faults.throwOnOpen = new DOMException('Blocked in private mode', 'SecurityError');
      expect(await loadAccountWorkspaceState(scope)).toBeNull();
      expect(await saveAccountWorkspaceState(buildSampleAccountState(scope))).toBe(false);

      idbHarness.faults = { failOpenAsync: true };
      expect(await loadAccountWorkspaceState(scope)).toBeNull();
      expect(await saveAccountWorkspaceState(buildSampleAccountState(scope))).toBe(false);
    });

    it('returns false and closes DB handle when save encounters synchronous or asynchronous QuotaExceededError', async () => {
      const scope = normalizeAccountScope('alice@itei.cn');
      const dbName = getAccountDbName(scope);

      // 1) Synchronous QuotaExceededError on store.put
      idbHarness.faults = {
        throwOnPut: new DOMException('Quota exceeded', 'QuotaExceededError'),
      };
      expect(await saveAccountWorkspaceState(buildSampleAccountState(scope))).toBe(false);
      expect(idbHarness.getOpenConnectionCount(dbName)).toBe(0);

      // 2) Asynchronous req.onerror QuotaExceededError
      idbHarness.faults = { failPutAsync: true };
      expect(await saveAccountWorkspaceState(buildSampleAccountState(scope))).toBe(false);
      expect(idbHarness.getOpenConnectionCount(dbName)).toBe(0);

      // 3) Commit-time tx.onabort QuotaExceededError after req.onsuccess
      idbHarness.faults = { abortTxOnPut: true };
      expect(await saveAccountWorkspaceState(buildSampleAccountState(scope))).toBe(false);
      expect(idbHarness.getOpenConnectionCount(dbName)).toBe(0);
    });
  });

  describe('BroadcastChannel cross-tab sync & self-sender filtering', () => {
    it('delivers events from remote tabs while filtering out self-originated senderId events', () => {
      const localTabId = getTabSenderId();
      expect(localTabId).toMatch(/^tab_.+/);
      expect(getTabSenderId()).toBe(localTabId);

      const receivedBySubscriber: AccountSyncEvent[] = [];
      const unsubscribe = subscribeAccountSync((ev) => {
        receivedBySubscriber.push(ev);
      });

      // Open an independent channel simulating a remote tab observing and sending messages
      const remoteTabChannel = new BroadcastChannel('itei_annual_account_sync_v1');
      const receivedByRemotePeer: AccountSyncEvent[] = [];
      remoteTabChannel.onmessage = (msgEv) => {
        receivedByRemotePeer.push(msgEv.data as AccountSyncEvent);
      };

      // 1) Broadcast from THIS tab: remote tab receives it, local subscriber ignores self senderId
      broadcastAccountSync({
        type: 'ACCOUNT_UPDATED',
        accountScope: 'acct:alice@itei.cn',
        updatedAt: 1700000300000,
        senderId: localTabId,
      });
      expect(receivedByRemotePeer).toHaveLength(1);
      expect(receivedByRemotePeer[0].senderId).toBe(localTabId);
      expect(receivedBySubscriber).toHaveLength(0);

      // 2) Remote tab broadcasts ACCOUNT_UPDATED and ACCOUNT_CLEARED + malformed noise
      remoteTabChannel.postMessage({
        type: 'ACCOUNT_UPDATED',
        accountScope: 'acct:alice@itei.cn',
        updatedAt: 1700000400000,
        senderId: 'tab_remote_peer_2',
      });
      remoteTabChannel.postMessage({
        type: 'ACCOUNT_CLEARED',
        accountScope: 'acct:alice@itei.cn',
        senderId: 'tab_remote_peer_2',
      });
      remoteTabChannel.postMessage({ type: 'UNKNOWN_EVENT', foo: 'bar' });

      expect(receivedBySubscriber).toEqual([
        {
          type: 'ACCOUNT_UPDATED',
          accountScope: 'acct:alice@itei.cn',
          updatedAt: 1700000400000,
          senderId: 'tab_remote_peer_2',
        },
        {
          type: 'ACCOUNT_CLEARED',
          accountScope: 'acct:alice@itei.cn',
          senderId: 'tab_remote_peer_2',
        },
      ]);

      // 3) Unsubscribing stops receiving subsequent remote events
      unsubscribe();
      remoteTabChannel.postMessage({
        type: 'ACCOUNT_CLEARED',
        accountScope: 'acct:alice@itei.cn',
        senderId: 'tab_remote_peer_3',
      });
      expect(receivedBySubscriber).toHaveLength(2);

      remoteTabChannel.close();
    });

    it('gracefully degrades to no-op when BroadcastChannel is unavailable', () => {
      Object.defineProperty(globalThis, 'BroadcastChannel', {
        value: undefined,
        configurable: true,
        writable: true,
      });

      const unsub = subscribeAccountSync(() => {});
      expect(() =>
        broadcastAccountSync({
          type: 'ACCOUNT_CLEARED',
          accountScope: 'local-offline',
          senderId: getTabSenderId(),
        }),
      ).not.toThrow();
      expect(() => unsub()).not.toThrow();
    });

    it('[Audit2 P1-6] validates and delivers ACCOUNT_LOGGED_OUT across tabs while filtering self-sender and malformed payloads', () => {
      const localTabId = getTabSenderId();
      const receivedBySubscriber: AccountSyncEvent[] = [];
      const unsubscribe = subscribeAccountSync((ev) => {
        receivedBySubscriber.push(ev);
      });

      const remoteTabChannel = new BroadcastChannel('itei_annual_account_sync_v1');
      const receivedByRemotePeer: AccountSyncEvent[] = [];
      remoteTabChannel.onmessage = (msgEv) => {
        receivedByRemotePeer.push(msgEv.data as AccountSyncEvent);
      };

      // Local tab broadcasts ACCOUNT_LOGGED_OUT -> remote peer receives it, local subscriber filters self senderId
      broadcastAccountSync({
        type: 'ACCOUNT_LOGGED_OUT',
        accountScope: 'acct:alice@itei.cn',
        senderId: localTabId,
      } as AccountSyncEvent);

      expect(receivedByRemotePeer).toEqual([
        {
          type: 'ACCOUNT_LOGGED_OUT',
          accountScope: 'acct:alice@itei.cn',
          senderId: localTabId,
        },
      ]);
      expect(receivedBySubscriber).toHaveLength(0);

      // Remote tab sends valid ACCOUNT_LOGGED_OUT and malformed payloads missing required fields
      remoteTabChannel.postMessage({
        type: 'ACCOUNT_LOGGED_OUT',
        accountScope: 'acct:alice@itei.cn',
        senderId: 'tab_remote_logout_peer',
      });
      remoteTabChannel.postMessage({
        type: 'ACCOUNT_LOGGED_OUT',
        accountScope: '',
        senderId: 'tab_remote_logout_peer',
      });
      remoteTabChannel.postMessage({
        type: 'ACCOUNT_LOGGED_OUT',
        accountScope: 'acct:alice@itei.cn',
        senderId: '',
      });

      expect(receivedBySubscriber).toEqual([
        {
          type: 'ACCOUNT_LOGGED_OUT',
          accountScope: 'acct:alice@itei.cn',
          senderId: 'tab_remote_logout_peer',
        },
      ]);

      unsubscribe();
      remoteTabChannel.close();
    });
  });

  describe('[P2 #1] computeArbitrationEvidenceFingerprint & confirmedArbitrations persistence', () => {
    function makeHoursArbitration(overrides?: Partial<ArbitrationItem>): ArbitrationItem {
      return {
        id: 'arb-hours-m04-cat6',
        kind: 'HOURS_CONFLICT',
        title: '4月「实验室和平台运维」账实工时不一致（分项 10 天 vs C列 6 天）',
        summary: '4月 B8 各子项工时合计 10 天，与 C 列填报小计 6 天不符。',
        confidence: 0.92,
        month: 4,
        categoryId: 6,
        evidenceSpans: ['M04#actual.cat6.i1', 'M04#actual.cat6.i0'],
        evidenceQuotes: ['[4月 B8] 平台运维巡检 - 6', '[4月 B8] 数据清洗 - 4'],
        options: [
          {
            optionId: 'itemized',
            label: '按 B 列分项工时之和核定（10 天）',
            description: '采用分项加总值 10 天',
            payload: { mode: 'itemized', days: 10, month: 4, categoryId: 6 },
          },
          {
            optionId: 'cell',
            label: '按 C 列分类账面小计核定（6 天）',
            description: '采用账面小计 6 天',
            payload: { mode: 'cell', days: 6, month: 4, categoryId: 6 },
          },
        ],
        recommendedOptionId: 'itemized',
        selectedOptionId: 'itemized',
        ...overrides,
      };
    }

    it('produces deterministic fingerprints invariant to selectedOptionId/span order and changes whenever underlying evidence changes', () => {
      const base = makeHoursArbitration();
      const fpBase = computeArbitrationEvidenceFingerprint(base);
      expect(typeof fpBase).toBe('string');
      expect(fpBase.length).toBeGreaterThan(8);

      // Identical evidence with different selectedOptionId or reordered evidenceSpans keeps identical fingerprint
      const differentSelection = makeHoursArbitration({
        selectedOptionId: 'cell',
        evidenceSpans: ['M04#actual.cat6.i0', 'M04#actual.cat6.i1'],
      });
      expect(computeArbitrationEvidenceFingerprint(differentSelection)).toBe(fpBase);

      // Changing option payload days MUST change fingerprint
      const changedDays = makeHoursArbitration({
        options: [
          {
            optionId: 'itemized',
            label: '按 B 列分项工时之和核定（12 天）',
            description: '采用分项加总值 12 天',
            payload: { mode: 'itemized', days: 12, month: 4, categoryId: 6 },
          },
          base.options[1],
        ],
      });
      expect(computeArbitrationEvidenceFingerprint(changedDays)).not.toBe(fpBase);

      // Changing only payload numeric value (keeping labels identical) MUST change fingerprint
      const changedPayloadOnly = makeHoursArbitration({
        options: [
          {
            ...base.options[0],
            payload: { mode: 'itemized', days: 11, month: 4, categoryId: 6 },
          },
          base.options[1],
        ],
      });
      expect(computeArbitrationEvidenceFingerprint(changedPayloadOnly)).not.toBe(fpBase);

      // Changing evidenceQuotes MUST change fingerprint
      const changedQuotes = makeHoursArbitration({
        evidenceQuotes: ['[4月 B8] 平台运维巡检 - 7', '[4月 B8] 数据清洗 - 3'],
      });
      expect(computeArbitrationEvidenceFingerprint(changedQuotes)).not.toBe(fpBase);

      // Changing evidenceSpans MUST change fingerprint
      const changedSpans = makeHoursArbitration({
        evidenceSpans: ['M04#actual.cat6.i0', 'M04#actual.cat6.i2'],
      });
      expect(computeArbitrationEvidenceFingerprint(changedSpans)).not.toBe(fpBase);

      // Changing recommendedOptionId or summary or title MUST change fingerprint
      expect(
        computeArbitrationEvidenceFingerprint(
          makeHoursArbitration({ recommendedOptionId: 'cell' }),
        ),
      ).not.toBe(fpBase);
      expect(
        computeArbitrationEvidenceFingerprint(
          makeHoursArbitration({ summary: '更新后的冲突摘要说明' }),
        ),
      ).not.toBe(fpBase);
      expect(
        computeArbitrationEvidenceFingerprint(
          makeHoursArbitration({ month: 5 }),
        ),
      ).not.toBe(fpBase);
    });

    it('round-trips PersistedPartitionRecord.confirmedArbitrations through IndexedDB and strips unsafe keys', async () => {
      const scope = normalizeAccountScope('alice@itei.cn');
      const arb = makeHoursArbitration();
      const fp = computeArbitrationEvidenceFingerprint(arb);

      const state = buildSampleAccountState(scope, {
        key: 'year:2026',
        confirmedArbitrations: {
          [arb.id]: fp,
          'arb-merge-proj1': 'fp_valid_second',
        },
      });
      expect(await saveAccountWorkspaceState(state)).toBe(true);

      // Inject unsafe prototype-pollution keys and malformed non-string values into stored raw record
      const dbName = getAccountDbName(scope);
      const rawRoot = idbHarness.getRawStoredRoot(dbName) as {
        id: string;
        payload: PersistedAccountState;
      };
      const taintedConfirmed: Record<string, unknown> = Object.create(null);
      taintedConfirmed[arb.id] = fp;
      taintedConfirmed['arb-merge-proj1'] = 'fp_valid_second';
      taintedConfirmed['__proto__'] = 'fp_evil_proto';
      taintedConfirmed['constructor'] = 'fp_evil_ctor';
      taintedConfirmed['prototype'] = 'fp_evil_prototype';
      taintedConfirmed['arb-bad-num'] = 12345;
      taintedConfirmed['arb-empty'] = '';
      (
        rawRoot.payload.partitionsByKey['year:2026'] as unknown as {
          confirmedArbitrations: Record<string, unknown>;
        }
      ).confirmedArbitrations = taintedConfirmed;
      idbHarness.setRawStoredRoot(dbName, rawRoot);

      const loaded = await loadAccountWorkspaceState(scope);
      expect(loaded).not.toBeNull();
      const restoredConfirmed = loaded!.partitionsByKey['year:2026'].confirmedArbitrations;
      expect(restoredConfirmed).toEqual({
        [arb.id]: fp,
        'arb-merge-proj1': 'fp_valid_second',
      });
      expect(Object.prototype.hasOwnProperty.call(restoredConfirmed, '__proto__')).toBe(false);
      expect(Object.prototype.hasOwnProperty.call(restoredConfirmed, 'constructor')).toBe(false);
      expect(Object.prototype.hasOwnProperty.call(restoredConfirmed, 'prototype')).toBe(false);
    });
  });

  describe('[Batch 4 -> V2] Legacy isFrozen & hasEnteredWorkbench migration into YearSessionState', () => {
    it('migrates explicit isFrozen (including truthy/falsy coercion) and activePartitionKey + hasEnteredWorkbench into advancedLocked step 3 vs uploading', async () => {
      const scope = normalizeAccountScope('alice@itei.cn');
      const state = buildSampleAccountState(scope, {
        key: 'year:2026',
        year: 2026,
        isFrozen: true,
      });
      state.partitionsByKey['year:2025'] = buildSamplePartition({
        key: 'year:2025',
        year: 2025,
        employeeName: '测试人员甲',
        isFrozen: false,
      });
      const legacyInactivePart = buildSamplePartition({
        key: 'year:2024',
        year: 2024,
        employeeName: '测试人员甲',
      });
      delete legacyInactivePart.isFrozen;
      state.partitionsByKey['year:2024'] = legacyInactivePart;

      const legacyEnteredActivePart = buildSamplePartition({
        key: 'year:2027',
        year: 2027,
        employeeName: '测试人员甲',
      });
      delete legacyEnteredActivePart.isFrozen;
      state.partitionsByKey['year:2027'] = legacyEnteredActivePart;
      state.activePartitionKey = 'year:2027';
      state.hasEnteredWorkbench = true;

      expect(await saveAccountWorkspaceState(state)).toBe(true);

      // Verify coercion when raw stored record has truthy/falsy non-boolean isFrozen values
      const dbName = getAccountDbName(scope);
      const rawRoot = idbHarness.getRawStoredRoot(dbName) as {
        id: string;
        payload: PersistedAccountState;
      };
      (rawRoot.payload.partitionsByKey['year:2026'] as unknown as { isFrozen: unknown }).isFrozen = 1;
      (rawRoot.payload.partitionsByKey['year:2025'] as unknown as { isFrozen: unknown }).isFrozen = 0;
      idbHarness.setRawStoredRoot(dbName, rawRoot);

      const v2Res = await loadAccountStoreV2(scope);
      expect(v2Res.status).toBe('ok');
      if (v2Res.status !== 'ok') return;
      expect(v2Res.partitions['year:2026']?.state.state).toEqual({ status: 'advancedLocked', step: 3 });
      expect(v2Res.partitions['year:2025']?.state.state).toEqual({ status: 'uploading' });
      expect(v2Res.partitions['year:2024']?.state.state).toEqual({ status: 'uploading' });
      expect(v2Res.partitions['year:2027']?.state.state).toEqual({ status: 'advancedLocked', step: 3 });

      const loaded = await loadAccountWorkspaceState(scope);
      expect(loaded).not.toBeNull();
      expect(loaded!.partitionsByKey['year:2026'].isFrozen).toBe(true);
      expect(loaded!.partitionsByKey['year:2025'].isFrozen).toBe(false);
      expect(loaded!.partitionsByKey['year:2024'].isFrozen).toBe(false);
      expect(loaded!.partitionsByKey['year:2027'].isFrozen).toBe(true);
    });
  });

  describe('[Plan B] selectedYear round-trip & legacy ${emp}::${year} -> year:${year} migration', () => {
    it('exports canonical AVAILABLE_SUMMARY_YEARS & yearKey and round-trips valid selectedYear while sanitizing invalid values', async () => {
      expect(Array.from(AVAILABLE_SUMMARY_YEARS)).toEqual([2024, 2025, 2026, 2027]);
      expect(yearKey(2025)).toBe('year:2025');
      expect(yearKey(2026)).toBe('year:2026');

      const scope = normalizeAccountScope('chenshi@itei.cn');
      const state: PersistedAccountState = {
        ...buildSampleAccountState(scope, { key: yearKey(2025), year: 2025, employeeName: '陈实' }),
        selectedYear: 2025,
      };
      expect(await saveAccountWorkspaceState(state)).toBe(true);

      const loaded = await loadAccountWorkspaceState(scope);
      expect(loaded).not.toBeNull();
      expect(loaded!.selectedYear).toBe(2025);
      expect(loaded!.activePartitionKey).toBe('year:2025');

      // Re-seed legacy root with invalid non-integer selectedYear (and non-matching activePartitionKey) -> sanitized to valid SummaryYear (2026)
      const invalidScope = normalizeAccountScope('bad-year@itei.cn');
      const invalidDb = getAccountDbName(invalidScope);
      expect(
        await saveAccountWorkspaceState({
          ...buildSampleAccountState(invalidScope, { key: 'year:2026', year: 2026 }),
          activePartitionKey: null,
        }),
      ).toBe(true);
      const rawRoot = idbHarness.getRawStoredRoot(invalidDb) as {
        id: string;
        payload: Record<string, unknown>;
      };
      rawRoot.payload.selectedYear = 2025.5;
      idbHarness.setRawStoredRoot(invalidDb, rawRoot);

      const v2Invalid = await loadAccountStoreV2(invalidScope);
      expect(v2Invalid.status).toBe('ok');
      if (v2Invalid.status === 'ok') {
        expect(isValidSummaryYear(v2Invalid.meta.selectedYear)).toBe(true);
        expect(v2Invalid.meta.selectedYear).toBe(2026);
      }
    });

    it('migrates legacy ${emp}::${year} partition keys onto year:${year}, preferring frozen record or latest updatedAt on collision', async () => {
      const scope = normalizeAccountScope('lin@itei.cn');
      const frozenLegacy2026 = buildSamplePartition({
        key: '林远航::2026',
        employeeName: '林远航',
        year: 2026,
        isFrozen: true,
        updatedAt: 1700000100000,
      });
      const newerUnfrozenLegacy2026 = buildSamplePartition({
        key: '周明轩::2026',
        employeeName: '周明轩',
        year: 2026,
        isFrozen: false,
        updatedAt: 1700000999999,
      });
      const olderUnfrozen2025 = buildSamplePartition({
        key: '周明轩::2025',
        employeeName: '周明轩',
        year: 2025,
        isFrozen: false,
        updatedAt: 1700000200000,
      });
      const newerUnfrozen2025 = buildSamplePartition({
        key: '林远航::2025',
        employeeName: '林远航',
        year: 2025,
        isFrozen: false,
        updatedAt: 1700000500000,
      });

      const legacyState: PersistedAccountState = {
        schemaVersion: 1,
        accountScope: scope,
        activePartitionKey: '林远航::2025',
        partitionsByKey: {
          '林远航::2026': frozenLegacy2026,
          '周明轩::2026': newerUnfrozenLegacy2026,
          '周明轩::2025': olderUnfrozen2025,
          '林远航::2025': newerUnfrozen2025,
        },
        updatedAt: 1700000999999,
      };
      expect(await saveAccountWorkspaceState(legacyState)).toBe(true);

      const migrated = await loadAccountWorkspaceState(scope);
      expect(migrated).not.toBeNull();
      expect(Object.keys(migrated!.partitionsByKey).sort()).toEqual(['year:2025', 'year:2026']);
      expect(migrated!.activePartitionKey).toBe('year:2025');

      // For 2026: frozen legacy entry wins over unfrozen entry even with older updatedAt
      expect(migrated!.partitionsByKey['year:2026'].key).toBe('year:2026');
      expect(migrated!.partitionsByKey['year:2026'].employeeName).toBe('林远航');
      expect(migrated!.partitionsByKey['year:2026'].isFrozen).toBe(true);

      // For 2025: both unfrozen -> latest updatedAt wins
      expect(migrated!.partitionsByKey['year:2025'].key).toBe('year:2025');
      expect(migrated!.partitionsByKey['year:2025'].employeeName).toBe('林远航');
      expect(migrated!.partitionsByKey['year:2025'].updatedAt).toBe(1700000500000);
    });
  });

  describe('[PR3-R2 #2 & #3] Legacy filesByMonth targetMonth backfill & activePartitionKey migration priority', () => {
    it('[PR3-R2 #2] backfills targetMonth from month key when rehydrating legacy filesByMonth entries without targetMonth', async () => {
      const scope = normalizeAccountScope('legacy-month@itei.cn');
      const month7Bytes = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0x07, 0x07]);
      const month9Bytes = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0x09, 0x09]);

      const state = buildSampleAccountState(scope, {
        key: 'year:2026',
        year: 2026,
        monthlyFiles: [
          { filename: '任意草稿.xlsx', buffer: month7Bytes },
          { filename: '显式月份.xlsx', buffer: month9Bytes, targetMonth: 9 },
        ],
        filesByMonth: {
          7: { filename: '任意草稿.xlsx', buffer: month7Bytes },
          9: { filename: '显式月份.xlsx', buffer: month9Bytes, targetMonth: 9 },
        },
      });
      expect(await saveAccountWorkspaceState(state)).toBe(true);

      // Verify raw stored entry for Month 7 has no targetMonth before load
      const dbName = getAccountDbName(scope);
      const rawRoot = idbHarness.getRawStoredRoot(dbName) as {
        id: string;
        payload: PersistedAccountState;
      };
      delete rawRoot.payload.partitionsByKey['year:2026'].filesByMonth[7].targetMonth;
      idbHarness.setRawStoredRoot(dbName, rawRoot);

      const loaded = await loadAccountWorkspaceState(scope);
      expect(loaded).not.toBeNull();
      expect(loaded!.partitionsByKey['year:2026'].filesByMonth[7].targetMonth).toBe(7);
      expect(loaded!.partitionsByKey['year:2026'].filesByMonth[9].targetMonth).toBe(9);
    });

    it('[PR3-R2 #3] prioritizes legacy state.activePartitionKey over insertion order and unfrozen updatedAt during same-year migration while keeping isFrozen highest priority', async () => {
      const scope = normalizeAccountScope('active-priority@itei.cn');
      const firstNonActive2026 = buildSamplePartition({
        key: '甲::2026',
        employeeName: '甲',
        year: 2026,
        updatedAt: 1700000500000,
      });
      delete firstNonActive2026.isFrozen;

      const secondActive2026 = buildSamplePartition({
        key: '乙::2026',
        employeeName: '乙',
        year: 2026,
        updatedAt: 1700000500000,
      });
      delete secondActive2026.isFrozen;

      const legacyState: PersistedAccountState = {
        schemaVersion: 1,
        accountScope: scope,
        activePartitionKey: '乙::2026',
        partitionsByKey: {
          '甲::2026': firstNonActive2026,
          '乙::2026': secondActive2026,
        },
        updatedAt: 1700000500000,
      };
      expect(await saveAccountWorkspaceState(legacyState)).toBe(true);

      const migrated = await loadAccountWorkspaceState(scope);
      expect(migrated).not.toBeNull();
      expect(Object.keys(migrated!.partitionsByKey)).toEqual(['year:2026']);
      expect(migrated!.activePartitionKey).toBe('year:2026');
      expect(migrated!.partitionsByKey['year:2026'].employeeName).toBe('乙');

      // Also verify priority order: active unfrozen beats newer non-active unfrozen,
      // while frozen non-active still beats active unfrozen.
      const scope2 = normalizeAccountScope('active-vs-frozen@itei.cn');
      const newerNonActive2025 = buildSamplePartition({
        key: '甲::2025',
        employeeName: '甲',
        year: 2025,
        isFrozen: false,
        updatedAt: 1700000900000,
      });
      const olderActive2025 = buildSamplePartition({
        key: '乙::2025',
        employeeName: '乙',
        year: 2025,
        isFrozen: false,
        updatedAt: 1700000100000,
      });
      const frozenNonActive2024 = buildSamplePartition({
        key: '甲::2024',
        employeeName: '甲',
        year: 2024,
        isFrozen: true,
        updatedAt: 1700000100000,
      });
      const activeUnfrozen2024 = buildSamplePartition({
        key: '乙::2024',
        employeeName: '乙',
        year: 2024,
        isFrozen: false,
        updatedAt: 1700000900000,
      });

      const legacyState2: PersistedAccountState = {
        schemaVersion: 1,
        accountScope: scope2,
        activePartitionKey: '乙::2025',
        partitionsByKey: {
          '甲::2025': newerNonActive2025,
          '乙::2025': olderActive2025,
        },
        updatedAt: 1700000900000,
      };
      expect(await saveAccountWorkspaceState(legacyState2)).toBe(true);
      const migrated2 = await loadAccountWorkspaceState(scope2);
      expect(migrated2!.partitionsByKey['year:2025'].employeeName).toBe('乙');

      const scope3 = normalizeAccountScope('frozen-beats-active@itei.cn');
      const legacyState3: PersistedAccountState = {
        schemaVersion: 1,
        accountScope: scope3,
        activePartitionKey: '乙::2024',
        partitionsByKey: {
          '甲::2024': frozenNonActive2024,
          '乙::2024': activeUnfrozen2024,
        },
        updatedAt: 1700000900000,
      };
      expect(await saveAccountWorkspaceState(legacyState3)).toBe(true);
      const migrated3 = await loadAccountWorkspaceState(scope3);
      expect(migrated3!.partitionsByKey['year:2024'].employeeName).toBe('甲');
      expect(migrated3!.partitionsByKey['year:2024'].isFrozen).toBe(true);
    });
  });

  describe('[Batch 1 Slice 1] V2 year helpers, computeSourceManifestHash, default presets & V2 BroadcastChannel events', () => {
    it('validates SummaryYear (2024..2027) and canonical YearKey strictly', () => {
      for (const yr of [2024, 2025, 2026, 2027]) {
        expect(isValidSummaryYear(yr)).toBe(true);
        expect(isValidYearKey(`year:${yr}`)).toBe(true);
      }
      for (const badYr of [2023, 2028, 2025.5, NaN, Infinity, '2026', null, undefined]) {
        expect(isValidSummaryYear(badYr)).toBe(false);
      }
      for (const badKey of ['year:2023', 'year:2028', '林远航::2026', 'year:2026 ', '', null, 2026]) {
        expect(isValidYearKey(badKey)).toBe(false);
      }
    });

    it('computes deterministic dual-FNV1a sourceManifestHash over month-sorted tuples independent of insertion order or filename', () => {
      const m1: SourceMonthManifestEntry = {
        month: 1,
        filename: 'a.xlsx',
        fileHash: 'sha_jan_01',
        sheetName: '月度工作表',
        confirmedMonth: 1,
        monthSource: 'sheet_period',
        sourceEmployeeName: '林远航',
        sourceYear: 2026,
      };
      const m7: SourceMonthManifestEntry = {
        month: 7,
        filename: 'july_draft.xlsx',
        fileHash: 'sha_jul_07',
        sheetName: '月度工作表',
        confirmedMonth: 7,
        monthSource: 'slot',
        sourceEmployeeName: '林远航',
        sourceYear: 2026,
      };

      expect(computeSourceManifestHash({})).toBe('');

      const hashForward = computeSourceManifestHash({ 1: m1, 7: m7 });
      const hashReverse = computeSourceManifestHash({ 7: { ...m7, filename: 'renamed_july.xlsx' }, 1: m1 });
      expect(hashForward).toBeTruthy();
      expect(hashForward).toBe(hashReverse);

      // Any mutation to fileHash, confirmedMonth, monthSource, sourceEmployeeName, or sourceYear MUST alter hash
      expect(
        computeSourceManifestHash({ 1: { ...m1, fileHash: 'sha_jan_changed' }, 7: m7 }),
      ).not.toBe(hashForward);
      expect(
        computeSourceManifestHash({ 1: m1, 7: { ...m7, confirmedMonth: 8 } }),
      ).not.toBe(hashForward);
      expect(
        computeSourceManifestHash({ 1: m1, 7: { ...m7, monthSource: 'filename' } }),
      ).not.toBe(hashForward);
      expect(
        computeSourceManifestHash({ 1: m1, 7: { ...m7, sourceEmployeeName: '周明轩' } }),
      ).not.toBe(hashForward);
      expect(
        computeSourceManifestHash({ 1: m1, 7: { ...m7, sourceYear: 2025 } }),
      ).not.toBe(hashForward);
    });

    it('builds default QuickPresetSelections and PptDisplayOptions matching specification defaults', () => {
      const quick = createDefaultQuickPresetSelections();
      expect(quick).toEqual({
        roleFocus: 'balanced',
        proseVerbosity: 'full_preserve',
        pptDensity: 'comprehensive',
        flagshipProjectIds: [],
        selfEvalTags: [],
        nextYearMotto: '稳中求进　创新发展　互补协同　守牢底线',
      });

      const ppt = createDefaultPptDisplayOptions();
      expect(ppt).toEqual({
        pptDensity: 'comprehensive',
        nextYearMotto: '稳中求进　创新发展　互补协同　守牢底线',
      });
    });

    it('validates and delivers PARTITION_UPDATED, PARTITION_RESET, and YEAR_SELECTED while rejecting malformed and self-originated events', () => {
      const localTabId = getTabSenderId();
      const received: AccountSyncEvent[] = [];
      const unsubscribe = subscribeAccountSync((ev) => {
        received.push(ev);
      });

      const remoteTab = new BroadcastChannel('itei_annual_account_sync_v1');

      const validPartitionUpdated: AccountSyncEvent = {
        type: 'PARTITION_UPDATED',
        accountScope: 'acct:alice@itei.cn',
        dbInstanceId: 'dbi_12345',
        yearKey: 'year:2026',
        sessionEpoch: 0,
        revision: 3,
        documentRevision: 2,
        optionsRevision: 1,
        senderId: 'tab_remote_v2',
      };
      const validPartitionReset: AccountSyncEvent = {
        type: 'PARTITION_RESET',
        accountScope: 'acct:alice@itei.cn',
        dbInstanceId: 'dbi_12345',
        yearKey: 'year:2026',
        sessionEpoch: 1,
        revision: 0,
        senderId: 'tab_remote_v2',
      };
      const validYearSelected: AccountSyncEvent = {
        type: 'YEAR_SELECTED',
        accountScope: 'acct:alice@itei.cn',
        dbInstanceId: 'dbi_12345',
        selectedYear: 2025,
        senderId: 'tab_remote_v2',
      };

      expect(isValidAccountSyncEvent(validPartitionUpdated)).toBe(true);
      expect(isValidAccountSyncEvent(validPartitionReset)).toBe(true);
      expect(isValidAccountSyncEvent(validYearSelected)).toBe(true);

      // Self-originated V2 event must be ignored by local subscriber
      broadcastAccountSync({ ...validPartitionUpdated, senderId: localTabId });
      expect(received).toHaveLength(0);

      // Malformed V2 events: empty dbInstanceId, invalid yearKey, negative/NaN epoch/revision, non-zero reset revision, out-of-range selectedYear
      const malformedPayloads: unknown[] = [
        { ...validPartitionUpdated, dbInstanceId: '   ' },
        { ...validPartitionUpdated, yearKey: 'year:2022' },
        { ...validPartitionUpdated, yearKey: '林远航::2026' },
        { ...validPartitionUpdated, sessionEpoch: -1 },
        { ...validPartitionUpdated, revision: NaN },
        { ...validPartitionUpdated, documentRevision: -2 },
        { ...validPartitionUpdated, optionsRevision: 1.5 },
        { ...validPartitionReset, revision: 1 },
        { ...validPartitionReset, sessionEpoch: -1 },
        { ...validYearSelected, selectedYear: 2028 },
        { ...validYearSelected, dbInstanceId: '' },
      ];
      for (const bad of malformedPayloads) {
        expect(isValidAccountSyncEvent(bad)).toBe(false);
        remoteTab.postMessage(bad);
      }
      expect(received).toHaveLength(0);

      // Valid remote V2 events are delivered cleanly
      remoteTab.postMessage(validPartitionUpdated);
      remoteTab.postMessage(validPartitionReset);
      remoteTab.postMessage(validYearSelected);

      expect(received).toEqual([validPartitionUpdated, validPartitionReset, validYearSelected]);

      unsubscribe();
      remoteTab.close();
    });
  });

  describe('[Batch 1 Slice 2] In-place DB v2 upgrade, strict tx.oncomplete settlement (S04), dbInstanceId lifecycle & fault isolation', () => {
    it('upgrades existing itei_annual_v1_<hash> in-place to DB_VERSION=2 with v2 stores and never creates a separate physical DB', async () => {
      const scope = normalizeAccountScope('alice@itei.cn');
      const dbName = getAccountDbName(scope);
      idbHarness.seedLegacyV1Database(dbName);

      const res = await loadAccountStoreV2(scope);
      expect(res.status).toBe('ok');
      expect(Array.from(idbHarness.databases.keys())).toEqual([dbName]);

      const dbBacking = idbHarness.databases.get(dbName)!;
      expect(dbBacking.version).toBe(2);
      expect(dbBacking.stores.has('partition_sources')).toBe(true);
      expect(dbBacking.stores.has('partition_state')).toBe(true);
      expect(dbBacking.stores.has('account_meta')).toBe(true);
      expect(dbBacking.stores.has('workspace')).toBe(true);
      expect(idbHarness.getOpenConnectionCount(dbName)).toBe(0);
    });

    it('respects createIfMissing: false without creating a DB and rotates dbInstanceId across purgeAccountWorkspaceState', async () => {
      const scope = normalizeAccountScope('ephemeral@itei.cn');
      const dbName = getAccountDbName(scope);

      const peek = await loadAccountStoreV2(scope, { createIfMissing: false });
      expect(peek.status).toBe('ok');
      if (peek.status === 'ok') {
        expect(peek.isEmpty).toBe(true);
        expect(peek.partitions).toEqual({});
      }
      expect(idbHarness.databases.has(dbName)).toBe(false);

      const firstInit = await loadAccountStoreV2(scope);
      expect(firstInit.status).toBe('ok');
      if (firstInit.status !== 'ok') return;
      expect(firstInit.isEmpty).toBe(true);
      expect(firstInit.meta.dbInstanceId).toMatch(/^dbi_[a-z0-9_-]+/i);
      const firstInstanceId = firstInit.meta.dbInstanceId;

      const reloadSame = await loadAccountStoreV2(scope);
      expect(reloadSame.status).toBe('ok');
      if (reloadSame.status === 'ok') {
        expect(reloadSame.meta.dbInstanceId).toBe(firstInstanceId);
      }

      expect(await purgeAccountWorkspaceState(scope)).toBe(true);
      expect(idbHarness.databases.has(dbName)).toBe(false);

      const secondInit = await loadAccountStoreV2(scope);
      expect(secondInit.status).toBe('ok');
      if (secondInit.status === 'ok') {
        expect(secondInit.meta.dbInstanceId).toMatch(/^dbi_[a-z0-9_-]+/i);
        expect(secondInit.meta.dbInstanceId).not.toBe(firstInstanceId);
      }
    });

    it('[S04] does NOT settle early at 20ms after put.onsuccess when transaction aborts at 35ms with QuotaExceededError', async () => {
      const scope = normalizeAccountScope('quota-delay@itei.cn');
      const dbName = getAccountDbName(scope);

      idbHarness.faults.delayAbortAfterPutSuccessMs = 35;
      let settledAt20Ms = false;
      const savePromise = saveAccountWorkspaceState(buildSampleAccountState(scope)).then((ok) => {
        settledAt20Ms = true;
        return ok;
      });

      await new Promise((r) => setTimeout(r, 24));
      expect(settledAt20Ms).toBe(false);

      const finalOk = await savePromise;
      expect(finalOk).toBe(false);
      expect(idbHarness.getRawStoredRoot(dbName)).toBeUndefined();
      expect(idbHarness.getOpenConnectionCount(dbName)).toBe(0);
    });

    it('isolates upgrade_blocked, unsupported_version (DB v3 & schemaVersion 99), tampered_account, and storage_unavailable without overwriting data', async () => {
      const scope = normalizeAccountScope('faults@itei.cn');
      const dbName = getAccountDbName(scope);

      // 1) Invalid accountScope
      const badScope = await loadAccountStoreV2('   ');
      expect(badScope.status).toBe('read_failed');
      expect(idbHarness.databases.size).toBe(0);

      // 2) Upgrade blocked by stubborn v1 tab
      idbHarness.seedLegacyV1Database(dbName, {
        id: 'workspace_root',
        payload: buildSampleAccountState(scope),
      });
      idbHarness.faults = { blockUpgradeOnOpen: true };
      const blocked = await loadAccountStoreV2(scope);
      expect(blocked.status).toBe('upgrade_blocked');
      expect(idbHarness.databases.get(dbName)?.version).toBe(1);
      idbHarness.faults = {};

      // 3) Future physical DB version (v3 > DB_VERSION=2) -> unsupported_version without overwriting
      const futureScope = normalizeAccountScope('future-db@itei.cn');
      const futureDbName = getAccountDbName(futureScope);
      idbHarness.seedFutureDatabase(futureDbName, 3);
      const unsupportedDb = await loadAccountStoreV2(futureScope);
      expect(unsupportedDb.status).toBe('unsupported_version');
      expect(idbHarness.databases.get(futureDbName)?.version).toBe(3);
      expect(idbHarness.getStoreRecord(futureDbName, 'account_meta', 'account_meta')).toEqual({
        id: 'account_meta',
        schemaVersion: 3,
        sentinel: 'keep',
      });

      // 4) Stored account_meta with future schemaVersion=99 -> unsupported_version without overwriting
      const metaFutureScope = normalizeAccountScope('future-meta@itei.cn');
      const metaFutureDb = getAccountDbName(metaFutureScope);
      await loadAccountStoreV2(metaFutureScope);
      idbHarness.setStoreRecord(metaFutureDb, 'account_meta', 'account_meta', {
        id: 'account_meta',
        schemaVersion: 99,
        accountScope: metaFutureScope,
        dbInstanceId: 'dbi_future_99',
        selectedYear: 2026,
        migrationByYear: {},
        quarantinedLegacyKeys: [],
        engineVersion: '99.0.0',
        updatedAt: 1700000000000,
      });
      const unsupportedMeta = await loadAccountStoreV2(metaFutureScope);
      expect(unsupportedMeta.status).toBe('unsupported_version');
      expect(
        (idbHarness.getStoreRecord(metaFutureDb, 'account_meta', 'account_meta') as { schemaVersion: number })
          .schemaVersion,
      ).toBe(99);

      // 5) Tampered account_meta.accountScope -> tampered_account
      idbHarness.setStoreRecord(metaFutureDb, 'account_meta', 'account_meta', {
        id: 'account_meta',
        schemaVersion: 2,
        accountScope: 'acct:mallory@itei.cn',
        dbInstanceId: 'dbi_tampered',
        selectedYear: 2026,
        migrationByYear: {},
        quarantinedLegacyKeys: [],
        engineVersion: '2.0.0',
        updatedAt: 1700000000000,
      });
      const tamperedMeta = await loadAccountStoreV2(metaFutureScope);
      expect(tamperedMeta.status).toBe('tampered_account');

      // 6) Storage unavailable
      idbHarness.faults = { failOpenAsync: true };
      const unavailable = await loadAccountStoreV2(normalizeAccountScope('no-idb@itei.cn'));
      expect(unavailable.status).toBe('storage_unavailable');
    });
  });

  describe('[Batch 1 Slice 3 / S05] Idempotent per-year v1 -> v2 migration, quarantine, missing-bytes fallback, per-year corruption & manifest integrity', () => {
    it('[S05] quarantines out-of-range/unknown years without defaulting to 2026, preserves Month 7 binding, handles missing raw bytes vs corrupted year independently, and deletes workspace_root', async () => {
      const scope = normalizeAccountScope('migration-s05@itei.cn');
      const dbName = getAccountDbName(scope);
      const month7Bytes = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 7, 7, 7, 7]);

      // 2024: Valid frozen with Month 7 raw bytes (missing targetMonth)
      const validFrozen2024 = buildSamplePartition({
        key: '林远航::2024',
        employeeName: '林远航',
        year: 2024,
        isFrozen: true,
        filesByMonth: {
          7: { filename: '未命名七月稿.xlsx', buffer: month7Bytes },
        },
      });
      delete validFrozen2024.filesByMonth[7].targetMonth;

      // 2025: Valid frozen WITHOUT raw xlsx bytes, but WITH seedReports -> hasRawSources: false (no fabricated bytes!)
      const missingBytesFrozen2025 = buildSamplePartition({
        key: '林远航::2025',
        employeeName: '林远航',
        year: 2025,
        isFrozen: true,
        monthlyFiles: [],
        filesByMonth: {},
        seedReports: [
          {
            month: 5,
            yearHint: 2025,
            filename: '2025-05.xlsx',
            employeeName: '林远航',
            periodText: '2025年5月',
            categoryActualDays: { 1: 10, 2: 0, 3: 0, 4: 0, 5: 0, 6: 0, 7: 0, 8: 0 },
            categoryItemizedSumDays: { 1: 10, 2: null, 3: null, 4: null, 5: null, 6: null, 7: null, 8: null },
            reportedTotalDays: 10,
            computedCategorySumDays: 10,
            hasFormulaOnTotal: true,
            actualItems: [],
            planItems: [],
            projectRows: [],
            ipRows: [],
            anomalies: [],
          },
        ],
      });

      // 2027: Corrupted frozen (frozen=true, 0 raw files, null ledger, 0 seedReports) -> recoveryRequired alone!
      const corruptedFrozen2027 = buildSamplePartition({
        key: 'year:2027',
        employeeName: '林远航',
        year: 2027,
        isFrozen: true,
        monthlyFiles: [],
        filesByMonth: {},
        seedReports: [],
        ledger: null,
      });

      // Out-of-range & unknown-year records -> MUST be quarantined, NEVER dumped into 2026!
      const outOfRange2022 = buildSamplePartition({
        key: '林远航::2022',
        employeeName: '林远航',
        year: 2022,
        isFrozen: true,
      });
      const mysteryNoYear = {
        ...buildSamplePartition({ key: 'mystery_draft', employeeName: '未知' }),
        year: undefined,
      };

      idbHarness.seedLegacyV1Database(dbName, {
        id: 'workspace_root',
        payload: {
          schemaVersion: 1,
          accountScope: scope,
          selectedYear: 2024,
          activePartitionKey: '林远航::2024',
          partitionsByKey: {
            '林远航::2024': validFrozen2024,
            '林远航::2025': missingBytesFrozen2025,
            'year:2027': corruptedFrozen2027,
            '林远航::2022': outOfRange2022,
            mystery_draft: mysteryNoYear,
          },
          updatedAt: 1700000800000,
        },
      });

      const res = await loadAccountStoreV2(scope);
      expect(res.status).toBe('ok');
      if (res.status !== 'ok') return;

      // Quarantined keys recorded, 2026 remains completely empty (never polluted by mystery/2022!)
      expect(res.meta.quarantinedLegacyKeys.sort()).toEqual(['mystery_draft', '林远航::2022']);
      expect(res.partitions['year:2026']).toBeUndefined();

      // 2024: advancedLocked step 3, Month 7 stays Month 7, raw sources & manifest hash intact, deleted payloads stripped
      const p2024 = res.partitions['year:2024']!;
      expect(p2024.state.state).toEqual({ status: 'advancedLocked', step: 3 });
      expect(p2024.state.hasRawSources).toBe(true);
      expect(p2024.state.sourceManifestHash).toBeTruthy();
      expect(p2024.sources?.sourceManifestHash).toBe(p2024.state.sourceManifestHash);
      expect(p2024.sources?.filesByMonth[7]?.confirmedMonth).toBe(7);
      expect(p2024.sources?.filesByMonth[7]?.targetMonth).toBe(7);
      expect(Array.from(p2024.sources?.filesByMonth[7]?.buffer ?? [])).toEqual(Array.from(month7Bytes));
      expect(p2024.state.meta.attachments).toBeUndefined();
      expect(res.meta.migrationByYear['year:2024']).toBe('migrated');

      // 2025: advancedLocked step 3, hasRawSources: false, fallback manifest hash, zero fabricated xlsx bytes
      const p2025 = res.partitions['year:2025']!;
      expect(p2025.state.state).toEqual({ status: 'advancedLocked', step: 3 });
      expect(p2025.state.hasRawSources).toBe(false);
      expect(p2025.state.sourceManifestHash).toBeTruthy();
      expect(p2025.sources).toBeNull();
      expect(p2025.state.seedReports).toHaveLength(1);
      expect(res.meta.migrationByYear['year:2025']).toBe('migrated');

      // 2027: isolated in recoveryRequired without breaking 2024 or 2025
      const p2027 = res.partitions['year:2027']!;
      expect(p2027.state.state.status).toBe('recoveryRequired');
      if (p2027.state.state.status === 'recoveryRequired') {
        expect(p2027.state.state.previousMode).toBe('advanced');
      }
      expect(res.meta.migrationByYear['year:2027']).toBe('corrupted');

      // Legacy workspace_root deleted after migration completes
      expect(idbHarness.getRawStoredRoot(dbName)).toBeUndefined();
    });

    it('[S05] resumes interrupted migration idempotently without overwriting already-migrated or reset (sessionEpoch > 0) years', async () => {
      const scope = normalizeAccountScope('resume-s05@itei.cn');
      const dbName = getAccountDbName(scope);

      // Initialize v2 DB first, then simulate an interrupted mid-migration state:
      // 2025 was already migrated AND reset by the user (sessionEpoch = 2, revision = 0, uploading),
      // while legacy workspace_root still contains stale 2025 frozen data AND unmigrated 2026 frozen data!
      const init = await loadAccountStoreV2(scope);
      expect(init.status).toBe('ok');
      if (init.status !== 'ok') return;

      idbHarness.setStoreRecord(dbName, 'account_meta', 'account_meta', {
        ...init.meta,
        migrationByYear: { 'year:2025': 'migrated' },
      });
      idbHarness.setStoreRecord(dbName, 'partition_state', 'year:2025', {
        schemaVersion: 2,
        accountScope: scope,
        dbInstanceId: init.meta.dbInstanceId,
        yearKey: 'year:2025',
        year: 2025,
        state: { status: 'uploading' },
        sessionEpoch: 2,
        revision: 0,
        documentRevision: 0,
        optionsRevision: 0,
        sourceManifestHash: null,
        hasRawSources: true,
        engineVersion: '2.0.0',
        templateVersion: '2026.1',
        generatedDate: '2026-12-20',
        updatedAt: 1700000900000,
        label: '2025 年度',
        employeeName: '',
        meta: { year: 2025, employeeName: '', department: '', jobTitle: '' },
        selectedOptions: {},
        confirmedArbitrations: {},
        userDisambigPatches: [],
        cannotLinkPairs: [],
        quickSelections: createDefaultQuickPresetSelections(),
        docFieldOverrides: {},
        segmentOverrides: {},
        orphanedDrafts: [],
        pptOptions: createDefaultPptDisplayOptions(),
        seedReports: [],
        bundle: null,
        baseDisambiguation: null,
        disambiguation: null,
        llmDisambigPatch: null,
        llmSynthPatch: null,
        ledger: null,
      });

      idbHarness.setRawStoredRoot(dbName, {
        id: 'workspace_root',
        payload: {
          schemaVersion: 1,
          accountScope: scope,
          activePartitionKey: 'year:2026',
          partitionsByKey: {
            'year:2025': buildSamplePartition({
              key: 'year:2025',
              year: 2025,
              employeeName: '旧残留人员',
              isFrozen: true,
            }),
            'year:2026': buildSamplePartition({
              key: 'year:2026',
              year: 2026,
              employeeName: '新迁移人员',
              isFrozen: true,
            }),
          },
          updatedAt: 1700000500000,
        },
      });

      const resumed = await loadAccountStoreV2(scope);
      expect(resumed.status).toBe('ok');
      if (resumed.status !== 'ok') return;

      // 2025 reset tombstone MUST NOT be resurrected by stale workspace_root!
      expect(resumed.partitions['year:2025']?.state.sessionEpoch).toBe(2);
      expect(resumed.partitions['year:2025']?.state.state).toEqual({ status: 'uploading' });
      expect(resumed.partitions['year:2025']?.state.employeeName).toBe('');
      expect(resumed.partitions['year:2025']?.sources).toBeNull();

      // 2026 finishes migrating cleanly into advancedLocked step 3
      expect(resumed.partitions['year:2026']?.state.state).toEqual({ status: 'advancedLocked', step: 3 });
      expect(resumed.partitions['year:2026']?.state.employeeName).toBe('新迁移人员');

      // workspace_root is now completely removed
      expect(idbHarness.getRawStoredRoot(dbName)).toBeUndefined();
    });

    it('surfaces recoveryRequired via loadAccountStoreV2 & loadYearPartitionV2 when a locked v2 partition has missing or mismatched sourceManifestHash', async () => {
      const scope = normalizeAccountScope('manifest-check@itei.cn');
      const dbName = getAccountDbName(scope);

      // Seed via legacy migration of two valid frozen years: 2025 and 2026
      const legacy = buildSampleAccountState(scope, {
        key: 'year:2026',
        year: 2026,
        employeeName: '林远航',
        isFrozen: true,
      });
      legacy.partitionsByKey['year:2025'] = buildSamplePartition({
        key: 'year:2025',
        year: 2025,
        employeeName: '林远航',
        isFrozen: true,
      });
      expect(await saveAccountWorkspaceState(legacy)).toBe(true);
      const initialLoad = await loadAccountStoreV2(scope);
      expect(initialLoad.status).toBe('ok');
      if (initialLoad.status !== 'ok') return;
      expect(initialLoad.partitions['year:2025']?.state.state).toEqual({ status: 'advancedLocked', step: 3 });
      expect(initialLoad.partitions['year:2026']?.state.state).toEqual({ status: 'advancedLocked', step: 3 });

      // Corrupt 2026's partition_sources hash while leaving 2025 intact
      const stored2026Sources = idbHarness.getStoreRecord(dbName, 'partition_sources', 'year:2026') as Record<
        string,
        unknown
      >;
      idbHarness.setStoreRecord(dbName, 'partition_sources', 'year:2026', {
        ...stored2026Sources,
        sourceManifestHash: 'smh_tampered_mismatch',
      });

      const single2026 = await loadYearPartitionV2(scope, 'year:2026');
      expect(single2026.status).toBe('ok');
      if (single2026.status === 'ok') {
        expect(single2026.partition?.state.state).toEqual({
          status: 'recoveryRequired',
          previousMode: 'advanced',
          reason: '源文件清单摘要缺失或不匹配',
        });
      }

      const single2025 = await loadYearPartitionV2(scope, 'year:2025');
      expect(single2025.status).toBe('ok');
      if (single2025.status === 'ok') {
        expect(single2025.partition?.state.state).toEqual({ status: 'advancedLocked', step: 3 });
      }
    });
  });

  describe('[Batch 1 Slice 4 / S02, S03, S04] Per-year single-transaction CAS, dual-mode mutual exclusion & multi-year isolation', () => {
    function makeMonthSourceRecord(month: number, year: 2024 | 2025 | 2026 | 2027, emp = '林远航') {
      const buffer = new Uint8Array([0x50, 0x4b, 0x03, 0x04, month, year & 0xff]);
      return {
        month,
        filename: `${year}-${String(month).padStart(2, '0')}.xlsx`,
        buffer,
        fileHash: computeBufferContentHash(buffer),
        sheetName: '月度总结',
        confirmedMonth: month,
        monthSource: 'sheet_period' as const,
        sourceEmployeeName: emp,
        sourceYear: year,
        targetMonth: month,
      };
    }

    it('[S02] enforces single-winner CAS when two tabs concurrently lock Quick vs Advanced (in both orders) and forbids post-lock mode switch, revert, or source edits', async () => {
      for (const firstMode of ['quick', 'advanced'] as const) {
        const scope = normalizeAccountScope(`race-${firstMode}@itei.cn`);
        const init = await loadAccountStoreV2(scope);
        expect(init.status).toBe('ok');
        if (init.status !== 'ok') return;
        const dbInstanceId = init.meta.dbInstanceId;

        const m3 = makeMonthSourceRecord(3, 2026);
        const manifestHash = computeSourceManifestHash({ 3: m3 });

        // Upload Month 3 while in 'uploading' (revision 0 -> 1)
        const uploaded = await commitYearPartitionCas({
          accountScope: scope,
          yearKey: 'year:2026',
          expectedDbInstanceId: dbInstanceId,
          requireExistingDbInstance: true,
          expectedSessionEpoch: 0,
          expectedRevision: 0,
          sourcesPatch: {
            sourceEmployeeName: '林远航',
            filesByMonth: { 3: m3 },
          },
          statePatch: {
            employeeName: '林远航',
            label: '林远航 · 2026 年度',
          },
        });
        expect(uploaded.ok).toBe(true);
        if (!uploaded.ok) return;
        expect(uploaded.stateRecord.revision).toBe(1);
        expect(uploaded.sourcesRecord?.sourceManifestHash).toBe(manifestHash);

        // Reject locking with mismatched manifestHash
        const badHashLock = await commitYearPartitionCas({
          accountScope: scope,
          yearKey: 'year:2026',
          expectedDbInstanceId: dbInstanceId,
          requireExistingDbInstance: true,
          expectedSessionEpoch: 0,
          expectedRevision: 1,
          statePatch: {
            state: { status: 'quickLocked', step: 2 },
            sourceManifestHash: 'smh_wrong_hash',
          },
        });
        expect(badHashLock.ok).toBe(false);
        if (!badHashLock.ok) {
          expect(badHashLock.reason).toBe('manifest_mismatch');
        }

        // Concurrent lock race at revision 1: Quick vs Advanced
        const quickCall = () =>
          commitYearPartitionCas({
            accountScope: scope,
            yearKey: 'year:2026',
            expectedDbInstanceId: dbInstanceId,
            requireExistingDbInstance: true,
            expectedSessionEpoch: 0,
            expectedRevision: 1,
            statePatch: {
              state: { status: 'quickLocked', step: 2 },
              sourceManifestHash: manifestHash,
            },
          });
        const advancedCall = () =>
          commitYearPartitionCas({
            accountScope: scope,
            yearKey: 'year:2026',
            expectedDbInstanceId: dbInstanceId,
            requireExistingDbInstance: true,
            expectedSessionEpoch: 0,
            expectedRevision: 1,
            statePatch: {
              state: { status: 'advancedLocked', step: 2 },
              sourceManifestHash: manifestHash,
            },
          });

        const [firstRes, secondRes] =
          firstMode === 'quick'
            ? await Promise.all([quickCall(), advancedCall()])
            : await Promise.all([advancedCall(), quickCall()]);

        expect(firstRes.ok).toBe(true);
        expect(secondRes.ok).toBe(false);
        if (!firstRes.ok || secondRes.ok) return;
        expect(secondRes.reason).toBe('cas_conflict');
        expect(secondRes.currentState?.revision).toBe(2);
        expect(secondRes.currentState?.state.status).toBe(
          firstMode === 'quick' ? 'quickLocked' : 'advancedLocked',
        );

        // Even with updated revision=2, switching modes, reverting to uploading, or mutating sources MUST fail!
        const crossModeAttempt = await commitYearPartitionCas({
          accountScope: scope,
          yearKey: 'year:2026',
          expectedDbInstanceId: dbInstanceId,
          requireExistingDbInstance: true,
          expectedSessionEpoch: 0,
          expectedRevision: 2,
          statePatch: {
            state:
              firstMode === 'quick'
                ? { status: 'advancedLocked', step: 2 }
                : { status: 'quickLocked', step: 2 },
          },
        });
        expect(crossModeAttempt).toMatchObject({ ok: false, reason: 'mode_mismatch' });

        const revertAttempt = await commitYearPartitionCas({
          accountScope: scope,
          yearKey: 'year:2026',
          expectedDbInstanceId: dbInstanceId,
          requireExistingDbInstance: true,
          expectedSessionEpoch: 0,
          expectedRevision: 2,
          statePatch: {
            state: { status: 'uploading' },
          },
        });
        expect(revertAttempt).toMatchObject({ ok: false, reason: 'invalid_transition' });

        const postLockSourceEdit = await commitYearPartitionCas({
          accountScope: scope,
          yearKey: 'year:2026',
          expectedDbInstanceId: dbInstanceId,
          requireExistingDbInstance: true,
          expectedSessionEpoch: 0,
          expectedRevision: 2,
          sourcesPatch: {
            sourceEmployeeName: '林远航',
            filesByMonth: { 3: m3, 4: makeMonthSourceRecord(4, 2026) },
          },
        });
        expect(postLockSourceEdit).toMatchObject({ ok: false, reason: 'sources_locked' });
      }
    });

    it('scopes prose/options CAS transactions strictly to [partition_state, account_meta] without touching partition_sources binary bytes', async () => {
      const scope = normalizeAccountScope('prose-scope@itei.cn');
      const init = await loadAccountStoreV2(scope);
      if (init.status !== 'ok') return;
      const dbInstanceId = init.meta.dbInstanceId;

      const m6 = makeMonthSourceRecord(6, 2026);
      const manifestHash = computeSourceManifestHash({ 6: m6 });

      const locked = await commitYearPartitionCas({
        accountScope: scope,
        yearKey: 'year:2026',
        expectedDbInstanceId: dbInstanceId,
        requireExistingDbInstance: true,
        expectedSessionEpoch: 0,
        expectedRevision: 0,
        sourcesPatch: {
          sourceEmployeeName: '林远航',
          filesByMonth: { 6: m6 },
        },
        statePatch: {
          state: { status: 'advancedLocked', step: 3 },
          sourceManifestHash: manifestHash,
        },
        bumpDocumentRevision: true,
      });
      expect(locked.ok).toBe(true);
      if (!locked.ok) return;

      idbHarness.transactionLayouts = [];

      // Prose edit with sourcesPatch === undefined and no state transition
      const proseEdit = await commitYearPartitionCas({
        accountScope: scope,
        yearKey: 'year:2026',
        expectedDbInstanceId: dbInstanceId,
        requireExistingDbInstance: true,
        expectedSessionEpoch: 0,
        expectedRevision: 1,
        statePatch: {
          segmentOverrides: {
            seg_sensor: {
              mode: 'custom',
              customText: '完成工业压力传感器高低温循环测试定稿。',
            },
          },
        },
        bumpDocumentRevision: true,
      });
      expect(proseEdit.ok).toBe(true);
      if (!proseEdit.ok) return;
      expect(proseEdit.stateRecord.revision).toBe(2);
      expect(proseEdit.stateRecord.documentRevision).toBe(2);
      expect(proseEdit.stateRecord.optionsRevision).toBe(0);

      // Verify the readwrite transaction did NOT include 'partition_sources'
      expect(idbHarness.transactionLayouts).toHaveLength(1);
      expect(idbHarness.transactionLayouts[0].mode).toBe('readwrite');
      expect(idbHarness.transactionLayouts[0].storeNames.sort()).toEqual([
        'account_meta',
        'partition_state',
      ]);

      // PPT display option toggle bumps optionsRevision without bumping documentRevision
      const pptEdit = await commitYearPartitionCas({
        accountScope: scope,
        yearKey: 'year:2026',
        expectedDbInstanceId: dbInstanceId,
        requireExistingDbInstance: true,
        expectedSessionEpoch: 0,
        expectedRevision: 2,
        statePatch: {
          pptOptions: {
            pptDensity: 'comprehensive',
            nextYearMotto: '锚定主业　攻坚克难　夯实底座　提质增效',
          },
        },
        bumpOptionsRevision: true,
      });
      expect(pptEdit.ok).toBe(true);
      if (pptEdit.ok) {
        expect(pptEdit.stateRecord.revision).toBe(3);
        expect(pptEdit.stateRecord.documentRevision).toBe(2);
        expect(pptEdit.stateRecord.optionsRevision).toBe(1);
      }
    });

    it('[S03] commits concurrent writes to 2025 and 2026 with identical timestamps without cross-year overwrite, plus enforces dbInstanceId fencing & updateSelectedYearMeta', async () => {
      const scope = normalizeAccountScope('multi-year-s03@itei.cn');
      const dbName = getAccountDbName(scope);
      const init = await loadAccountStoreV2(scope);
      if (init.status !== 'ok') return;
      const dbInstanceId = init.meta.dbInstanceId;

      const fixedTimestamp = 1700009999000;
      const m1_2025 = makeMonthSourceRecord(1, 2025, '林远航');
      const m2_2026 = makeMonthSourceRecord(2, 2026, '林远航');

      const [res2025, res2026] = await Promise.all([
        commitYearPartitionCas({
          accountScope: scope,
          yearKey: 'year:2025',
          expectedDbInstanceId: dbInstanceId,
          requireExistingDbInstance: true,
          expectedSessionEpoch: 0,
          expectedRevision: 0,
          sourcesPatch: { sourceEmployeeName: '林远航', filesByMonth: { 1: m1_2025 } },
          statePatch: { employeeName: '林远航', label: '2025年稿', updatedAt: fixedTimestamp },
        }),
        commitYearPartitionCas({
          accountScope: scope,
          yearKey: 'year:2026',
          expectedDbInstanceId: dbInstanceId,
          requireExistingDbInstance: true,
          expectedSessionEpoch: 0,
          expectedRevision: 0,
          sourcesPatch: { sourceEmployeeName: '林远航', filesByMonth: { 2: m2_2026 } },
          statePatch: { employeeName: '林远航', label: '2026年稿', updatedAt: fixedTimestamp },
        }),
      ]);

      expect(res2025.ok).toBe(true);
      expect(res2026.ok).toBe(true);

      const yearSelOk = await updateSelectedYearMeta(scope, 2025, dbInstanceId);
      expect(yearSelOk.ok).toBe(true);

      const loaded = await loadAccountStoreV2(scope);
      expect(loaded.status).toBe('ok');
      if (loaded.status !== 'ok') return;
      expect(loaded.meta.selectedYear).toBe(2025);
      expect(loaded.partitions['year:2025']?.state.label).toBe('2025年稿');
      expect(loaded.partitions['year:2025']?.sources?.filesByMonth[1]?.confirmedMonth).toBe(1);
      expect(loaded.partitions['year:2026']?.state.label).toBe('2026年稿');
      expect(loaded.partitions['year:2026']?.sources?.filesByMonth[2]?.confirmedMonth).toBe(2);

      // Mismatched expectedDbInstanceId is rejected
      const badInstance = await commitYearPartitionCas({
        accountScope: scope,
        yearKey: 'year:2025',
        expectedDbInstanceId: 'dbi_stale_other_instance',
        requireExistingDbInstance: true,
        expectedSessionEpoch: 0,
        expectedRevision: 1,
        statePatch: { label: '过期实例写入' },
      });
      expect(badInstance).toMatchObject({
        ok: false,
        reason: 'instance_mismatch',
        dbInstanceId,
      });

      // After logout purgeAccountWorkspaceState, stale task with requireExistingDbInstance: true MUST NOT recreate DB!
      expect(await purgeAccountWorkspaceState(scope)).toBe(true);
      expect(idbHarness.databases.has(dbName)).toBe(false);

      const postLogoutStaleWrite = await commitYearPartitionCas({
        accountScope: scope,
        yearKey: 'year:2025',
        expectedDbInstanceId: dbInstanceId,
        requireExistingDbInstance: true,
        expectedSessionEpoch: 0,
        expectedRevision: 1,
        statePatch: { label: '登出后迟到保存' },
      });
      expect(postLogoutStaleWrite).toEqual({ ok: false, reason: 'db_not_initialized' });
      expect(idbHarness.databases.has(dbName)).toBe(false);
    });

    it('[S04] commitYearPartitionCas waits strictly for tx.oncomplete, rolls back delayed 35ms QuotaExceededError abort without false lock, and succeeds cleanly once on retry', async () => {
      const scope = normalizeAccountScope('cas-s04@itei.cn');
      const init = await loadAccountStoreV2(scope);
      if (init.status !== 'ok') return;
      const dbInstanceId = init.meta.dbInstanceId;

      const m5 = makeMonthSourceRecord(5, 2026);
      const manifestHash = computeSourceManifestHash({ 5: m5 });

      const uploaded = await commitYearPartitionCas({
        accountScope: scope,
        yearKey: 'year:2026',
        expectedDbInstanceId: dbInstanceId,
        requireExistingDbInstance: true,
        expectedSessionEpoch: 0,
        expectedRevision: 0,
        sourcesPatch: { sourceEmployeeName: '林远航', filesByMonth: { 5: m5 } },
      });
      expect(uploaded.ok).toBe(true);

      // Inject 35ms delayed commit abort after put.onsuccess during lock attempt
      idbHarness.faults = { delayAbortAfterPutSuccessMs: 35 };
      let settledEarly = false;
      const lockPromise = commitYearPartitionCas({
        accountScope: scope,
        yearKey: 'year:2026',
        expectedDbInstanceId: dbInstanceId,
        requireExistingDbInstance: true,
        expectedSessionEpoch: 0,
        expectedRevision: 1,
        statePatch: {
          state: { status: 'advancedLocked', step: 2 },
          sourceManifestHash: manifestHash,
        },
      }).then((res) => {
        settledEarly = true;
        return res;
      });

      await new Promise((r) => setTimeout(r, 24));
      expect(settledEarly).toBe(false);

      const abortedRes = await lockPromise;
      expect(abortedRes).toMatchObject({ ok: false, reason: 'quota_exceeded' });

      // Stored state must still be 'uploading' at revision 1 (no false lock!)
      idbHarness.faults = {};
      const verifyAfterAbort = await loadYearPartitionV2(scope, 'year:2026');
      expect(verifyAfterAbort.status).toBe('ok');
      if (verifyAfterAbort.status === 'ok') {
        expect(verifyAfterAbort.partition?.state.state).toEqual({ status: 'uploading' });
        expect(verifyAfterAbort.partition?.state.revision).toBe(1);
      }

      // Retry succeeds cleanly once -> revision 2, advancedLocked step 2
      const retryRes = await commitYearPartitionCas({
        accountScope: scope,
        yearKey: 'year:2026',
        expectedDbInstanceId: dbInstanceId,
        requireExistingDbInstance: true,
        expectedSessionEpoch: 0,
        expectedRevision: 1,
        statePatch: {
          state: { status: 'advancedLocked', step: 2 },
          sourceManifestHash: manifestHash,
        },
      });
      expect(retryRes.ok).toBe(true);
      if (retryRes.ok) {
        expect(retryRes.stateRecord.revision).toBe(2);
        expect(retryRes.stateRecord.state).toEqual({ status: 'advancedLocked', step: 2 });
      }
    });

    it('[S01] resetYearPartitionCas clears ONLY the target year (sources, overrides, decisions, orphanedDrafts, legacy residue), bumps sessionEpoch, rejects stale peer writes, never calls deleteDatabase, and preserves sibling finalized years', async () => {
      const scope = normalizeAccountScope('reset-s01@itei.cn');
      const dbName = getAccountDbName(scope);
      const init = await loadAccountStoreV2(scope);
      if (init.status !== 'ok') return;
      const dbInstanceId = init.meta.dbInstanceId;

      // 1) Prepare 2025 finalized session (advancedLocked step 4, finalizedRevision = 3)
      const m10_2025 = makeMonthSourceRecord(10, 2025, '林远航');
      const hash2025 = computeSourceManifestHash({ 10: m10_2025 });
      const lock2025 = await commitYearPartitionCas({
        accountScope: scope,
        yearKey: 'year:2025',
        expectedDbInstanceId: dbInstanceId,
        requireExistingDbInstance: true,
        expectedSessionEpoch: 0,
        expectedRevision: 0,
        sourcesPatch: { sourceEmployeeName: '林远航', filesByMonth: { 10: m10_2025 } },
        statePatch: {
          state: { status: 'advancedLocked', step: 3 },
          sourceManifestHash: hash2025,
          employeeName: '林远航',
          label: '林远航 · 2025 定稿',
          segmentOverrides: { seg_2025: { mode: 'custom', customText: '2025年重点纵向课题验收定稿。' } },
        },
        bumpDocumentRevision: true,
      });
      expect(lock2025.ok).toBe(true);

      const finalize2025 = await commitYearPartitionCas({
        accountScope: scope,
        yearKey: 'year:2025',
        expectedDbInstanceId: dbInstanceId,
        requireExistingDbInstance: true,
        expectedSessionEpoch: 0,
        expectedRevision: 1,
        statePatch: {
          state: { status: 'advancedLocked', step: 4, finalizedRevision: 1 },
        },
      });
      expect(finalize2025.ok).toBe(true);

      // 2) Prepare 2026 active Quick session with sources, decisions, overrides, orphanedDrafts & selectedYear=2026
      const m4_2026 = makeMonthSourceRecord(4, 2026, '林远航');
      const hash2026 = computeSourceManifestHash({ 4: m4_2026 });
      const lock2026 = await commitYearPartitionCas({
        accountScope: scope,
        yearKey: 'year:2026',
        expectedDbInstanceId: dbInstanceId,
        requireExistingDbInstance: true,
        expectedSessionEpoch: 0,
        expectedRevision: 0,
        selectedYear: 2026,
        sourcesPatch: { sourceEmployeeName: '林远航', filesByMonth: { 4: m4_2026 } },
        statePatch: {
          state: { status: 'quickLocked', step: 4 },
          sourceManifestHash: hash2026,
          employeeName: '林远航',
          selectedOptions: { arb_hours: 'itemized' },
          confirmedArbitrations: { arb_hours: 'fp_123' },
          cannotLinkPairs: ['p1::p2'],
          quickSelections: {
            ...createDefaultQuickPresetSelections(),
            jobTitleOverride: '正高级工程师',
            flagshipProjectIds: ['proj_a', 'proj_b'],
          },
          docFieldOverrides: { selfEvaluation: '2026自评草稿' },
          segmentOverrides: { seg_2026: { mode: 'custom', customText: '2026旧稿' } },
          orphanedDrafts: [
            {
              id: 'orph_1',
              spanSignature: 'sig_1',
              anchorSpanIds: ['M04#actual.cat1.i0'],
              originalProjectName: '旧项目',
              months: [4],
              customText: '旧参考稿',
              createdAtRevision: 1,
            },
          ],
        },
        bumpDocumentRevision: true,
        bumpOptionsRevision: true,
      });
      expect(lock2026.ok).toBe(true);

      // Also plant a residual 2026 key in legacy workspace_root to verify reset strips it too
      idbHarness.setRawStoredRoot(dbName, {
        id: 'workspace_root',
        payload: {
          schemaVersion: 1,
          accountScope: scope,
          activePartitionKey: '林远航::2026',
          partitionsByKey: {
            '林远航::2026': buildSamplePartition({ key: '林远航::2026', year: 2026, isFrozen: true }),
          },
          updatedAt: 1700000100000,
        },
      });

      // 3) Simulate aborted reset first (S04 + S01): failed reset MUST preserve old 2026 session intact!
      idbHarness.faults = { abortTxOnPut: true };
      const failedReset = await resetYearPartitionCas({
        accountScope: scope,
        yearKey: 'year:2026',
        expectedDbInstanceId: dbInstanceId,
      });
      expect(failedReset).toMatchObject({ ok: false, reason: 'quota_exceeded' });
      idbHarness.faults = {};

      const checkStillLocked = await loadYearPartitionV2(scope, 'year:2026');
      if (checkStillLocked.status === 'ok') {
        expect(checkStillLocked.partition?.state.state).toEqual({ status: 'quickLocked', step: 4 });
        expect(checkStillLocked.partition?.state.sessionEpoch).toBe(0);
      }

      // 4) Execute real reset on 2026
      idbHarness.deleteCalls = [];
      const resetRes = await resetYearPartitionCas({
        accountScope: scope,
        yearKey: 'year:2026',
        expectedDbInstanceId: dbInstanceId,
      });
      expect(resetRes.ok).toBe(true);
      if (!resetRes.ok) return;

      // Never calls deleteDatabase!
      expect(idbHarness.deleteCalls).toEqual([]);
      expect(resetRes.stateRecord.sessionEpoch).toBe(1);
      expect(resetRes.stateRecord.revision).toBe(0);
      expect(resetRes.stateRecord.documentRevision).toBe(0);
      expect(resetRes.stateRecord.optionsRevision).toBe(0);
      expect(resetRes.stateRecord.state).toEqual({ status: 'uploading' });
      expect(resetRes.stateRecord.sourceManifestHash).toBeNull();
      expect(resetRes.stateRecord.hasRawSources).toBe(true);
      expect(resetRes.stateRecord.employeeName).toBe('');
      expect(resetRes.stateRecord.selectedOptions).toEqual({});
      expect(resetRes.stateRecord.confirmedArbitrations).toEqual({});
      expect(resetRes.stateRecord.cannotLinkPairs).toEqual([]);
      expect(resetRes.stateRecord.quickSelections).toEqual(createDefaultQuickPresetSelections());
      expect(resetRes.stateRecord.docFieldOverrides).toEqual({});
      expect(resetRes.stateRecord.segmentOverrides).toEqual({});
      expect(resetRes.stateRecord.orphanedDrafts).toEqual([]);
      expect(idbHarness.getRawStoredRoot(dbName)).toBeUndefined();

      // 5) Late save from another tab with stale sessionEpoch=0 MUST be rejected with epoch_mismatch!
      const stalePeerSave = await commitYearPartitionCas({
        accountScope: scope,
        yearKey: 'year:2026',
        expectedDbInstanceId: dbInstanceId,
        requireExistingDbInstance: true,
        expectedSessionEpoch: 0,
        expectedRevision: 1,
        statePatch: {
          state: { status: 'quickLocked', step: 5 },
          docFieldOverrides: { selfEvaluation: '另一标签迟到旧保存' },
        },
      });
      expect(stalePeerSave.ok).toBe(false);
      if (!stalePeerSave.ok) {
        expect(stalePeerSave.reason).toBe('epoch_mismatch');
        expect(stalePeerSave.currentState?.sessionEpoch).toBe(1);
      }

      // 6) Reload entire store: selectedYear is STILL 2026, 2026 sources are null, and 2025 finalized session is 100% untouched!
      const afterLoad = await loadAccountStoreV2(scope);
      expect(afterLoad.status).toBe('ok');
      if (afterLoad.status !== 'ok') return;
      expect(afterLoad.meta.selectedYear).toBe(2026);
      expect(afterLoad.meta.dbInstanceId).toBe(dbInstanceId);
      expect(afterLoad.partitions['year:2026']?.sources).toBeNull();
      expect(afterLoad.partitions['year:2026']?.state.sessionEpoch).toBe(1);
      expect(afterLoad.partitions['year:2026']?.state.state).toEqual({ status: 'uploading' });

      const p2025 = afterLoad.partitions['year:2025']!;
      expect(p2025.state.sessionEpoch).toBe(0);
      expect(p2025.state.revision).toBe(2);
      expect(p2025.state.documentRevision).toBe(1);
      expect(p2025.state.state).toEqual({ status: 'advancedLocked', step: 4, finalizedRevision: 1 });
      expect(p2025.state.segmentOverrides.seg_2025?.customText).toBe('2025年重点纵向课题验收定稿。');
      expect(p2025.sources?.sourceManifestHash).toBe(hash2025);
      expect(p2025.sources?.filesByMonth[10]?.confirmedMonth).toBe(10);

      // 7) Verify advancedLocked step transition rules align with sessionStateMachine:
      // rolling back 4 -> 2 is permitted (strips finalizedRevision), while jumping 2 -> 4 directly is rejected!
      const rollback4To2 = await commitYearPartitionCas({
        accountScope: scope,
        yearKey: 'year:2025',
        expectedDbInstanceId: dbInstanceId,
        expectedSessionEpoch: 0,
        expectedRevision: 2,
        statePatch: {
          state: { status: 'advancedLocked', step: 2 },
        },
      });
      expect(rollback4To2.ok).toBe(true);
      if (!rollback4To2.ok) return;
      expect(rollback4To2.stateRecord.state).toEqual({ status: 'advancedLocked', step: 2 });

      const jump2To4 = await commitYearPartitionCas({
        accountScope: scope,
        yearKey: 'year:2025',
        expectedDbInstanceId: dbInstanceId,
        expectedSessionEpoch: 0,
        expectedRevision: 3,
        statePatch: {
          state: { status: 'advancedLocked', step: 4, finalizedRevision: 1 },
        },
      });
      expect(jump2To4.ok).toBe(false);
      if (!jump2To4.ok) {
        expect(jump2To4.reason).toBe('invalid_transition');
      }
    });

    it('[S05] isolates single-year corrupted v2 partition_state or partition_sources records into recoveryRequired without failing sibling years, while keeping tampered_account and unsupported_version fail-closed', async () => {
      const scope = normalizeAccountScope('alice@itei.cn');
      const dbName = getAccountDbName(scope);

      const initRes = await loadAccountStoreV2(scope);
      expect(initRes.status).toBe('ok');
      if (initRes.status !== 'ok') return;
      const dbInstanceId = initRes.meta.dbInstanceId;

      const bytes2026 = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0x01, 0x02]);
      const files2026 = {
        1: {
          month: 1,
          confirmedMonth: 1,
          monthSource: 'sheet_period' as const,
          filename: '样本A-1月.xlsx',
          fileHash: computeBufferContentHash(bytes2026),
          sourceEmployeeName: '样本人员甲',
          sourceYear: 2026,
          buffer: bytes2026,
        },
      };
      const hash2026 = computeSourceManifestHash(files2026);

      // Healthy year:2026 locked in quick mode step 3
      const ok2026 = await commitYearPartitionCas({
        accountScope: scope,
        yearKey: 'year:2026',
        expectedDbInstanceId: dbInstanceId,
        expectedSessionEpoch: 0,
        expectedRevision: 0,
        sourcesPatch: { sourceEmployeeName: '样本人员甲', filesByMonth: files2026 },
        statePatch: {
          state: { status: 'quickLocked', step: 3 },
          sourceManifestHash: hash2026,
          employeeName: '样本人员甲',
        },
      });
      expect(ok2026.ok).toBe(true);

      // Healthy year:2025 in uploading
      const ok2025 = await commitYearPartitionCas({
        accountScope: scope,
        yearKey: 'year:2025',
        expectedDbInstanceId: dbInstanceId,
        expectedSessionEpoch: 0,
        expectedRevision: 0,
        statePatch: {
          state: { status: 'uploading' },
          employeeName: '样本人员甲',
        },
      });
      expect(ok2025.ok).toBe(true);

      // Corrupt year:2027 state (null state union + negative revision) and year:2024 sources (non-object string)
      const backing = idbHarness.databases.get(dbName)!;
      const stateStore = backing.stores.get('partition_state')!;
      const sourcesStore = backing.stores.get('partition_sources')!;

      stateStore.records.set('year:2027', {
        yearKey: 'year:2027',
        schemaVersion: 2,
        accountScope: scope,
        dbInstanceId,
        year: 2027,
        state: null,
        sessionEpoch: -1,
        revision: 'corrupted_rev',
        documentRevision: -2,
        optionsRevision: 0,
        employeeName: '损坏测试记录',
      });
      sourcesStore.records.set('year:2024', 'corrupted_non_object_sources');

      // loadAccountStoreV2 MUST isolate year:2027 and year:2024 to recoveryRequired while keeping 2026 & 2025 healthy!
      const loaded = await loadAccountStoreV2(scope);
      expect(loaded.status).toBe('ok');
      if (loaded.status !== 'ok') return;

      expect(loaded.partitions['year:2026']?.state.state).toEqual({
        status: 'quickLocked',
        step: 3,
      });
      expect(loaded.partitions['year:2025']?.state.state).toEqual({ status: 'uploading' });
      expect(loaded.partitions['year:2027']?.state.state.status).toBe('recoveryRequired');
      expect(loaded.partitions['year:2027']?.state.sessionEpoch).toBe(0);
      expect(loaded.partitions['year:2027']?.state.revision).toBe(0);
      expect(loaded.partitions['year:2024']?.state.state.status).toBe('recoveryRequired');
      expect(loaded.partitions['year:2024']?.sources).toBeNull();

      // Single-year loadYearPartitionV2 on corrupted year:2027 & year:2024 also returns isolated recoveryRequired
      const single2027 = await loadYearPartitionV2(scope, 'year:2027');
      expect(single2027.status).toBe('ok');
      if (single2027.status === 'ok') {
        expect(single2027.partition?.state.state.status).toBe('recoveryRequired');
      }
      const single2024 = await loadYearPartitionV2(scope, 'year:2024');
      expect(single2024.status).toBe('ok');
      if (single2024.status === 'ok') {
        expect(single2024.partition?.state.state.status).toBe('recoveryRequired');
      }

      // Store-level security checks (tampered_account and unsupported_version) MUST still fail-closed!
      stateStore.records.set('year:2027', {
        yearKey: 'year:2027',
        schemaVersion: 2,
        accountScope: 'acct:mallory@itei.cn',
        dbInstanceId,
        year: 2027,
        state: { status: 'uploading' },
      });
      const tamperedRes = await loadAccountStoreV2(scope);
      expect(tamperedRes.status).toBe('tampered_account');

      stateStore.records.set('year:2027', {
        yearKey: 'year:2027',
        schemaVersion: 99,
        accountScope: scope,
        dbInstanceId,
        year: 2027,
        state: { status: 'uploading' },
      });
      const futureVerRes = await loadAccountStoreV2(scope);
      expect(futureVerRes.status).toBe('unsupported_version');
    });
  });
});
