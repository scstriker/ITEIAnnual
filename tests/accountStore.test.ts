import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import type { ArbitrationItem } from '../src/core/contract';
import type { PersistedAccountState, PersistedPartitionRecord, AccountSyncEvent } from '../src/core/accountStore';
import {
  AVAILABLE_SUMMARY_YEARS,
  broadcastAccountSync,
  computeArbitrationEvidenceFingerprint,
  getAccountDbName,
  getTabSenderId,
  loadAccountWorkspaceState,
  normalizeAccountScope,
  purgeAccountWorkspaceState,
  resolveAnnualApiUrl,
  saveAccountWorkspaceState,
  subscribeAccountSync,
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
}

interface FaultInjectionConfig {
  throwOnOpen?: Error;
  failOpenAsync?: boolean;
  throwOnPut?: Error;
  failPutAsync?: boolean;
  abortTxOnPut?: boolean;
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
  onupgradeneeded: ((ev: Event) => void) | null = null;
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
    queueMicrotask(() => {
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
    if (this.tx.mode !== 'readwrite') {
      throw new DOMException('Transaction is read-only', 'ReadOnlyError');
    }
    if (this.faults.throwOnPut) {
      throw this.faults.throwOnPut;
    }

    const req = new MockIDBRequest<unknown>();
    this.tx.trackRequest();
    queueMicrotask(() => {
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

      this.storeData.records.set(recordKey, cloned);
      req.onsuccess?.(new Event('success'));
      this.tx.completeRequest();
    });
    return req;
  }
}

class MockIDBTransaction {
  readonly db: MockIDBDatabase;
  readonly mode: IDBTransactionMode;
  private readonly storeNames: Set<string>;
  private readonly faults: FaultInjectionConfig;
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
    this.storeNames = new Set(Array.isArray(storeNames) ? storeNames : [storeNames]);
    this.faults = faults;
  }

  ensureActive(): void {
    if (this.finished || this.aborted) {
      throw new DOMException('Transaction is no longer active', 'TransactionInactiveError');
    }
  }

  objectStore(name: string): MockIDBObjectStore {
    this.ensureActive();
    if (!this.storeNames.has(name)) {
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
        this.oncomplete?.(new Event('complete'));
      });
    }
  }

  abortWithError(err: DOMException | Error): void {
    if (this.finished || this.aborted) return;
    this.aborted = true;
    this.finished = true;
    this.error = err;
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

  createFactory(): IDBFactory {
    const harness = this;
    return {
      open(name: string, version = 1): IDBOpenDBRequest {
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
          const needsUpgrade = !backing || version > backing.version;
          if (!backing) {
            backing = {
              name,
              version,
              stores: new Map(),
              openConnections: new Set(),
            };
            harness.databases.set(name, backing);
          } else if (needsUpgrade) {
            backing.version = version;
          }

          const conn = new MockIDBDatabase(backing, harness.faults);
          backing.openConnections.add(conn);
          req.result = conn;

          if (needsUpgrade) {
            req.onupgradeneeded?.(new Event('upgradeneeded'));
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
    it('preserves exact bytes and rehydrates ArrayBuffer/subarray views back to genuine Uint8Array instances', async () => {
      const scope = normalizeAccountScope('alice@itei.cn');

      // Test sliced subarray view (non-zero byteOffset) + raw ArrayBuffer + Uint8Array
      const backingPool = new Uint8Array([0xff, 0xee, 10, 20, 30, 40, 50, 0xdd]);
      const subarraySlice = backingPool.subarray(2, 7); // [10, 20, 30, 40, 50]
      const rawArrayBuffer = new Uint8Array([1, 3, 5, 7, 9, 11]).buffer;
      const priorDocxBytes = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0xde, 0xad, 0xbe, 0xef]);
      const attachmentBytes = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 1, 2, 3, 4, 5]);

      const state = buildSampleAccountState(scope, {
        key: 'year:2026',
        monthlyFiles: [
          { filename: '2026-01.xlsx', buffer: subarraySlice },
          { filename: '2026-02.xlsx', buffer: rawArrayBuffer },
        ],
        filesByMonth: {
          1: { filename: '2026-01.xlsx', buffer: subarraySlice },
          2: { filename: '2026-02.xlsx', buffer: rawArrayBuffer },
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

      // Also simulate structured-clone returning raw ArrayBuffer / DataView on priorBuffer & attachment
      const dbName = getAccountDbName(scope);
      const rawRoot = idbHarness.getRawStoredRoot(dbName) as {
        id: string;
        payload: PersistedAccountState;
      };
      const rawPart = rawRoot.payload.partitionsByKey['year:2026'];
      (rawPart as unknown as { priorBuffer: unknown }).priorBuffer = priorDocxBytes.buffer.slice(0);
      (rawPart.meta.attachments![0] as unknown as { data: unknown }).data = new DataView(
        attachmentBytes.buffer.slice(0),
      );
      idbHarness.setRawStoredRoot(dbName, rawRoot);

      const loaded = await loadAccountWorkspaceState(scope);
      expect(loaded).not.toBeNull();
      const hydratedPart = loaded!.partitionsByKey['year:2026'];

      expect(hydratedPart.monthlyFiles[0].buffer).toBeInstanceOf(Uint8Array);
      expect(Array.from(hydratedPart.monthlyFiles[0].buffer as Uint8Array)).toEqual([10, 20, 30, 40, 50]);

      expect(hydratedPart.monthlyFiles[1].buffer).toBeInstanceOf(Uint8Array);
      expect(Array.from(hydratedPart.monthlyFiles[1].buffer as Uint8Array)).toEqual([1, 3, 5, 7, 9, 11]);

      expect(hydratedPart.filesByMonth[1].buffer).toBeInstanceOf(Uint8Array);
      expect(Array.from(hydratedPart.filesByMonth[1].buffer as Uint8Array)).toEqual([10, 20, 30, 40, 50]);

      expect(hydratedPart.filesByMonth[2].buffer).toBeInstanceOf(Uint8Array);
      expect(Array.from(hydratedPart.filesByMonth[2].buffer as Uint8Array)).toEqual([1, 3, 5, 7, 9, 11]);

      expect(hydratedPart.priorBuffer).toBeInstanceOf(Uint8Array);
      expect(Array.from(hydratedPart.priorBuffer!)).toEqual(Array.from(priorDocxBytes));

      const hydratedAtt = hydratedPart.meta.attachments![0];
      expect(hydratedAtt.data).toBeInstanceOf(Uint8Array);
      expect(Array.from(hydratedAtt.data)).toEqual(Array.from(attachmentBytes));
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

  describe('[Batch 4] PersistedPartitionRecord.isFrozen persistence & rehydration', () => {
    it('round-trips explicit isFrozen true/false values and preserves undefined on legacy records', async () => {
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
      const legacyPart = buildSamplePartition({
        key: 'year:2024',
        year: 2024,
        employeeName: '测试人员甲',
      });
      delete legacyPart.isFrozen;
      state.partitionsByKey['year:2024'] = legacyPart;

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

      const loaded = await loadAccountWorkspaceState(scope);
      expect(loaded).not.toBeNull();
      expect(loaded!.partitionsByKey['year:2026'].isFrozen).toBe(true);
      expect(loaded!.partitionsByKey['year:2025'].isFrozen).toBe(false);
      expect(loaded!.partitionsByKey['year:2024'].isFrozen).toBeUndefined();
    });
  });

  describe('[Plan B] selectedYear round-trip & legacy ${emp}::${year} -> year:${year} migration', () => {
    it('exports canonical AVAILABLE_SUMMARY_YEARS & yearKey and round-trips valid selectedYear while discarding invalid values', async () => {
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

      // Inject invalid non-integer selectedYear -> must be omitted cleanly on load
      const dbName = getAccountDbName(scope);
      const rawRoot = idbHarness.getRawStoredRoot(dbName) as {
        id: string;
        payload: Record<string, unknown>;
      };
      rawRoot.payload.selectedYear = 2025.5;
      idbHarness.setRawStoredRoot(dbName, rawRoot);

      const loadedInvalid = await loadAccountWorkspaceState(scope);
      expect(loadedInvalid).not.toBeNull();
      expect(loadedInvalid!.selectedYear).toBeUndefined();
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
});
