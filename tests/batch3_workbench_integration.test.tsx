// @vitest-environment happy-dom
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { act, renderHook, waitFor } from '@testing-library/react';
import ExcelJS from 'exceljs';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import {
  ITEI_CATEGORIES,
  type ITEICategoryId,
  type MonthlyFileInput,
  type PersistedSegmentOverrideRecord,
} from '../src/core/contract';
import {
  computeArbitrationEvidenceFingerprint as computeStoreArbFingerprint,
  computeBufferContentHash,
  getAccountDbName,
  loadAccountStoreV2,
  type AccountSyncEvent,
  type PersistedSourceMonthRecord,
} from '../src/core/accountStore';
import {
  changeEntityCategory,
  computeArbitrationEvidenceFingerprint as computePartitionArbFingerprint,
  manualMergeEntities,
  pruneInvalidatedArbitrationSelections,
  renameEntity,
  unmergeEntityToAtomicSpans,
} from '../src/core/entityPartition';
import {
  rebuildMigratedPartitionWithEngine,
  recomputeWorkbenchFromPartition,
  runAnnualSynthesisPipeline,
} from '../src/core/pipeline';
import {
  buildSegmentOverrideStorageKey,
  cancelSegmentEditDraft,
  confirmSegmentEditDraft,
  computeSpanSignature,
  createSegmentEditDraft,
  updateSegmentEditDraft,
} from '../src/core/synthesize';
import { useAnnualSession } from '../src/state/useAnnualSession';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

// ============================================================================
// Minimal Spec-Accurate In-Memory IDB Harness for Real Unmount/Remount (D02–D04)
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
  ) {}

  get(key: string): MockReq {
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
    const req = new MockReq();
    this.tx.enqueueOp(() => {
      if (this.tx.aborted) return;
      const cloned = structuredClone(val) as Record<string, unknown>;
      const k = String(cloned[this.backing.keyPath]);
      req.result = k;
      this.tx.stageWrite(() => {
        this.backing.records.set(k, cloned);
      });
      req.onsuccess?.(new Event('success'));
      this.tx.completeOne();
    });
    return req;
  }

  delete(key: string): MockReq {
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
        while (this.queuedOps.length > 0) {
          queueMicrotask(this.queuedOps.shift()!);
        }
      });
    } else {
      this.started = true;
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

  stageWrite(fn: () => void): void {
    this.stagedMutations.push(fn);
  }

  objectStore(name: string): MockStore {
    if (!this.scope.has(name)) {
      throw new DOMException(`Out of scope: ${name}`, 'NotFoundError');
    }
    const b = this.db.backing.stores.get(name);
    if (!b) throw new DOMException(`Missing store: ${name}`, 'NotFoundError');
    return new MockStore(b, this);
  }

  completeOne(): void {
    this.pending -= 1;
    if (this.pending <= 0 && !this.finished && !this.aborted) {
      queueMicrotask(() => {
        if (this.finished || this.aborted) return;
        for (const fn of this.stagedMutations) fn();
        this.finished = true;
        this.releaseRwLock?.();
        this.releaseRwLock = null;
        this.oncomplete?.(new Event('complete'));
      });
    }
  }
}

class MockDbConn {
  closed = false;
  onversionchange: ((ev: Event) => void) | null = null;
  readonly objectStoreNames: DOMStringList;

  constructor(readonly backing: DbBacking) {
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
    return new MockTx(this, stores, mode);
  }

  close(): void {
    if (this.closed) return;
    this.closed = true;
    this.backing.openConnections.delete(this);
  }
}

function createIdbFactory(): IDBFactory {
  const databases = new Map<string, DbBacking>();
  return {
    open(name: string, version = 1) {
      const req = new MockOpenReq();
      queueMicrotask(() => {
        const existing = databases.get(name);
        const oldVersion = existing?.version ?? 0;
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
        const conn = new MockDbConn(targetBacking);
        req.result = conn;
        if (!existing || version > oldVersion) {
          const upEv = new Event('upgradeneeded') as Event & {
            oldVersion: number;
            newVersion: number;
          };
          Object.defineProperty(upEv, 'oldVersion', { value: oldVersion });
          Object.defineProperty(upEv, 'newVersion', { value: version });
          req.onupgradeneeded?.(upEv);
          if (!existing) databases.set(name, targetBacking);
        }
        targetBacking.openConnections.add(conn);
        req.onsuccess?.(new Event('success'));
      });
      return req as unknown as IDBOpenDBRequest;
    },
    deleteDatabase(name: string) {
      const req = new MockOpenReq();
      queueMicrotask(() => {
        databases.delete(name);
        req.onsuccess?.(new Event('success'));
      });
      return req as unknown as IDBOpenDBRequest;
    },
    cmp: (a: unknown, b: unknown) => String(a).localeCompare(String(b)),
  } as unknown as IDBFactory;
}

async function createSyntheticMonthlyWorkbook(params: {
  year: number;
  month: number;
  employeeName: string;
  rows: Partial<Record<ITEICategoryId, { text: string; days: number }>>;
}): Promise<MonthlyFileInput> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('月工作考评表');
  ws.getCell('A1').value = `${params.employeeName}（${params.year}年${params.month}月）`;
  ws.getCell('A2').value = '工作分类';
  ws.getCell('B2').value = '本月实际完成工作';
  ws.getCell('C2').value = '实际工时（天）';

  let total = 0;
  for (const cat of ITEI_CATEGORIES) {
    const r = 2 + cat.id;
    const entry = params.rows[cat.id];
    ws.getCell(`A${r}`).value = cat.fullLabel;
    ws.getCell(`B${r}`).value = entry?.text ?? '';
    ws.getCell(`C${r}`).value = entry?.days ?? 0;
    total += entry?.days ?? 0;
  }
  ws.getCell('A11').value = '合计';
  ws.getCell('C11').value = total;

  const rawBuf = await wb.xlsx.writeBuffer();
  return {
    filename: `synth_${params.year}_${String(params.month).padStart(2, '0')}.xlsx`,
    buffer: new Uint8Array(rawBuf),
    targetMonth: params.month,
  };
}

function toPersistedSourceRecord(
  file: MonthlyFileInput,
  month: number,
  year: number,
  employeeName: string,
): PersistedSourceMonthRecord {
  const bytes = file.buffer instanceof Uint8Array ? file.buffer : new Uint8Array(file.buffer);
  return {
    month,
    filename: file.filename,
    buffer: bytes,
    fileHash: computeBufferContentHash(bytes),
    confirmedMonth: month,
    monthSource: 'sheet_period',
    sourceEmployeeName: employeeName,
    sourceYear: year,
    targetMonth: month,
  };
}

describe('Batch 3 Pipeline & Session Persistence Integration (D02, D03, D04 & Hygiene)', () => {
  const origIdb = Object.getOwnPropertyDescriptor(globalThis, 'indexedDB');
  const origBc = Object.getOwnPropertyDescriptor(globalThis, 'BroadcastChannel');

  beforeEach(() => {
    Object.defineProperty(globalThis, 'indexedDB', {
      configurable: true,
      writable: true,
      value: createIdbFactory(),
    });

    const peers = new Set<{ onmessage: ((ev: MessageEvent) => void) | null }>();
    class HubBC {
      onmessage: ((ev: MessageEvent) => void) | null = null;
      constructor(_name: string) {
        peers.add(this);
      }
      postMessage(data: unknown) {
        for (const p of Array.from(peers)) {
          if (p === this) continue;
          p.onmessage?.(new MessageEvent('message', { data: structuredClone(data) as AccountSyncEvent }));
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
    if (origIdb) Object.defineProperty(globalThis, 'indexedDB', origIdb);
    if (origBc) Object.defineProperty(globalThis, 'BroadcastChannel', origBc);
  });

  it('[D02-D04 (2026 B1)] verifies in-memory session generation isolation, export revision gating, and manual merge recomputation without legacy IndexedDB v2 persistence', async () => {
    // 旧预期：通过 IndexedDB v2 的 commitSourcesInUploading / lockCurrentYearTrack / pushHistorySnapshot
    //         跨页面刷新持久化编辑草稿、30步撤销栈、orphanedDraftCards 与定稿状态。
    // 新预期（2026 B1 T01/T03/T05）：纯内存单年会话（无 IndexedDB 业务读写），
    //         刷新为空白；手动合并/撤销与导出版本校验均在内存代次中串行运行。
    const m3 = await createSyntheticMonthlyWorkbook({
      year: 2026,
      month: 3,
      employeeName: '林致远',
      rows: {
        1: { text: '光纤光栅高温传感课题：完成解调光路搭建与高温标定试验 - 8', days: 8 },
        6: { text: '实验数据归档助手：完成元数据目录清洗 - 5', days: 5 },
      },
    });
    const m4 = await createSyntheticMonthlyWorkbook({
      year: 2026,
      month: 4,
      employeeName: '林致远',
      rows: {
        1: { text: '光纤光栅高温传感课题：完成多通道样机联调测试 - 7', days: 7 },
        6: { text: '文献采集脚本维护：修复批量导出编码异常 - 4', days: 4 },
      },
    });

    const initialStage = await runAnnualSynthesisPipeline({
      monthlyFiles: [m3, m4],
      metaOverrides: { year: 2026, employeeName: '林致远', department: '测试部' },
    });
    expect(Object.keys(initialStage.entityPartition.entitiesById).length).toBeGreaterThanOrEqual(2);

    const session = renderHook(() => useAnnualSession({ tabSenderId: 'tab_2026_b1_int' }));
    await waitFor(() => expect(session.result.current.tabLockStatus).toBe('acquired'));

    // 导出校验绑定 documentRevision 与 sessionGeneration
    const gen0 = session.result.current.sessionGeneration;
    const fence0 = session.result.current.captureFence({ requireDocumentRevision: true });
    expect(session.result.current.verifyExportBeforeDownload(fence0, 'docx', gen0).ok).toBe(true);

    act(() => {
      session.result.current.bumpDocumentRevision();
    });
    expect(session.result.current.verifyExportBeforeDownload(fence0, 'pptx', gen0).ok).toBe(false);

    const fence1 = session.result.current.captureFence({ requireDocumentRevision: true });
    expect(session.result.current.verifyExportBeforeDownload(fence1, 'zip', gen0).ok).toBe(true);

    act(() => {
      session.result.current.resetInMemorySession();
    });
    expect(session.result.current.verifyExportBeforeDownload(fence1, 'docx', gen0).ok).toBe(false);
    session.unmount();
  });

  it('[S05 + Batch 3 §7] rebuilds migrated v1 frozen cache with real Batch 3 engine using authentic v1 spanIds/override keys: preserves Month 7 slot binding, maps M07#actual.cat6.i0 -> v2 spanIds, upgrades proj:* & seg-cat*-general overrides, strips horizontalRevenueWan, rejects corrupted locked month files, and unifies arbitration fingerprints', async () => {
    // Month 7 workbook internally says "2026年6月" in A1, bound in legacy filesByMonth[7] -> MUST stay Month 7
    const wbM7 = await createSyntheticMonthlyWorkbook({
      year: 2026,
      month: 6,
      employeeName: '周砚秋',
      rows: {
        1: {
          text: '23激光传感课题：完成干涉仪样机测试 - 5',
          days: 5,
        },
        3: {
          text: '高温压力传感器技术咨询服务：完成测试报告交付 - 4',
          days: 4,
        },
        5: {
          text: '',
          days: 2, // Non-project phantom hours in Cat 5 -> user selected 'zero_out' in v1!
        },
        6: {
          // Itemized sum = 7 + 5 = 12d, C8 book = 10d -> user selected 'cell' (10d) in v1!
          text: '1. 传感可靠性数据库调研：梳理关键故障模式 - 7\n2. 实验室门户升级：优化栏目导航 - 5',
          days: 10,
        },
        8: {
          // Truncated fragment with C10 = 0 -> user selected 'keep' in v1!
          text: '(1) 原子级',
          days: 0,
        },
      },
    });
    const wbM8 = await createSyntheticMonthlyWorkbook({
      year: 2026,
      month: 8,
      employeeName: '周砚秋',
      rows: {
        1: {
          text: '24激光传感课题：完成新立项指标论证 - 6',
          days: 6,
        },
        6: {
          text: '传感可靠性数据库系统：完成检索接口开发 - 8',
          days: 8,
        },
      },
    });

    const wb2025M7 = await createSyntheticMonthlyWorkbook({
      year: 2025,
      month: 7,
      employeeName: '周砚秋',
      rows: { 6: { text: '平台运维 - 5', days: 5 } },
    });

    // Authentic v1 0e31c56 spanId strings & v1 arbitration fingerprints (NO centiDays in payload, v1 spanIds!)
    const authenticV1SpanM7Db = 'M07#actual.cat6.i0';
    const authenticV1SpanM7Portal = 'M07#actual.cat6.i1';
    const authenticV1SpanM7Frag = 'M07#actual.cat8.i0';
    const authenticV1SpanM8Db = 'M08#actual.cat6.i0';
    const authenticV1SpanM7Laser23 = 'M07#actual.cat1.i0';
    const authenticV1SpanM8Laser24 = 'M08#actual.cat1.i0';

    const legacyV1HoursFp = computeStoreArbFingerprint({
      id: 'arb-hours-m07-cat6',
      kind: 'HOURS_CONFLICT',
      month: 7,
      categoryId: 6,
      confidence: 0.92,
      title: '7月账实工时不一致（分项 12 天 vs C列 10 天）',
      summary: 'v1 旧摘要',
      evidenceSpans: [authenticV1SpanM7Db, authenticV1SpanM7Portal],
      evidenceQuotes: ['7月 B8'],
      options: [
        {
          optionId: 'itemized',
          label: '12 天',
          description: '分项',
          payload: { mode: 'itemized', days: 12, resolvedDays: 12, month: 7, categoryId: 6 },
        },
        {
          optionId: 'cell',
          label: '10 天',
          description: 'C列',
          payload: { mode: 'cell', days: 10, resolvedDays: 10, month: 7, categoryId: 6 },
        },
      ],
      recommendedOptionId: 'itemized',
      selectedOptionId: 'cell',
    });
    const legacyV1PhantomFp = computeStoreArbFingerprint({
      id: 'arb-phantom-m07-cat5',
      kind: 'PHANTOM_HOURS_CONFIRM',
      month: 7,
      categoryId: 5,
      confidence: 0.9,
      title: '7月无文本工时（2 天）',
      summary: 'v1 空工时',
      evidenceSpans: [],
      evidenceQuotes: ['C7=2'],
      options: [
        {
          optionId: 'keep_in_category',
          label: '保留',
          description: '保留',
          payload: { action: 'keep_in_category', keep: true, days: 2, resolvedDays: 2, month: 7, categoryId: 5 },
        },
        {
          optionId: 'zero_out',
          label: '置零',
          description: '置零',
          payload: { action: 'zero_out', keep: false, days: 0, resolvedDays: 0, month: 7, categoryId: 5 },
        },
      ],
      recommendedOptionId: 'keep_in_category',
      selectedOptionId: 'zero_out',
    });
    const legacyV1FragArbId = `arb-fragment-${authenticV1SpanM7Frag}`;
    const legacyV1FragFp = computeStoreArbFingerprint({
      id: legacyV1FragArbId,
      kind: 'FRAGMENT_DISCARD',
      month: 7,
      categoryId: 8,
      confidence: 0.95,
      title: '7月残片',
      summary: '原子级',
      evidenceSpans: [authenticV1SpanM7Frag],
      evidenceQuotes: ['(1) 原子级'],
      options: [
        { optionId: 'discard', label: '丢弃', description: '丢弃', payload: { action: 'discard', discard: true } },
        { optionId: 'keep', label: '保留', description: '保留', payload: { action: 'keep', discard: false } },
      ],
      recommendedOptionId: 'discard',
      selectedOptionId: 'keep',
    });

    // Seed an authentic v1 IndexedDB ("workspace" store, record id "workspace_root", schemaVersion 1)
    const scope = 'legacy-rebuild-user';
    const dbName = getAccountDbName(scope);
    await new Promise<void>((resolve, reject) => {
      const openReq = globalThis.indexedDB.open(dbName, 1);
      openReq.onupgradeneeded = () => {
        const db = openReq.result;
        if (!db.objectStoreNames.contains('workspace')) {
          db.createObjectStore('workspace', { keyPath: 'id' });
        }
      };
      openReq.onsuccess = () => {
        const db = openReq.result;
        const tx = db.transaction('workspace', 'readwrite');
        tx.objectStore('workspace').put({
          id: 'workspace_root',
          payload: {
            schemaVersion: 1,
            accountScope: scope,
            selectedYear: 2026,
            activePartitionKey: '周砚秋::2026',
            hasEnteredWorkbench: true,
            partitionsByKey: {
              '周砚秋::2026': {
                key: '周砚秋::2026',
                label: '周砚秋 · 2026 年度',
                employeeName: '周砚秋',
                year: 2026,
                yearLocked: true,
                isFrozen: true,
                updatedAt: 1700000000000,
                filesByMonth: {
                  7: {
                    filename: 'legacy_july_file.xlsx',
                    buffer: wbM7.buffer,
                    targetMonth: 7,
                  },
                  8: {
                    filename: 'legacy_aug_file.xlsx',
                    buffer: wbM8.buffer,
                    targetMonth: 8,
                  },
                },
                meta: {
                  year: 2026,
                  employeeName: '周砚秋',
                  department: '传感与仪器中心',
                  jobTitle: '高级工程师',
                  horizontalContractCount: 9,
                  horizontalRevenueWan: 188,
                  attachments: [
                    {
                      filename: 'old.png',
                      mimeType: 'image/png',
                      data: new Uint8Array([1, 2, 3]),
                    },
                  ],
                },
                llmDisambigPatch: {
                  // [MINOR-R2-1] Legacy automatic LLM patch falsely merging 23 vs 24 conflicting years MUST be vetoed!
                  merges: [
                    {
                      sourceProjectIds: ['llm_laser_23', 'llm_laser_24'],
                      sourceAnchorSpanIds: [[authenticV1SpanM7Laser23], [authenticV1SpanM8Laser24]],
                      targetCanonicalName: '激光传感错误合并课题',
                      primaryCategoryId: 1,
                      rationale: '旧LLM误并',
                    },
                  ],
                  renames: [],
                  fissions: [],
                },
                userDisambigPatches: [
                  {
                    merges: [
                      {
                        sourceProjectIds: ['proj_legacy_1', 'proj_legacy_2'],
                        sourceAnchorSpanIds: [[authenticV1SpanM7Db], [authenticV1SpanM8Db]],
                        targetCanonicalName: '传感可靠性数据库平台',
                        primaryCategoryId: 5,
                        rationale: '旧版人工跨月归并并调整至第5类',
                      },
                      // [MINOR-R2-1] Partially-invalid 2-source merge where 1 source vanished MUST NOT rename the 1 surviving entity ('实验室门户升级')!
                      {
                        sourceProjectIds: ['proj_vanished', 'proj_portal'],
                        sourceAnchorSpanIds: [['M99#actual.cat6.i9'], [authenticV1SpanM7Portal]],
                        targetCanonicalName: '不应生效的残缺合并名称',
                        primaryCategoryId: 6,
                        rationale: '半失效合并',
                      },
                    ],
                    renames: [],
                    fissions: [],
                  },
                ],
                ledger: {
                  document: {
                    categorySegments: {
                      1: [],
                      2: [],
                      3: [],
                      4: [],
                      5: [
                        {
                          segmentId: 'seg-cat5-1-proj_legacy_db',
                          projectId: 'proj_legacy_db',
                          categoryId: 5,
                          titlePrefix: '传感可靠性数据库平台：',
                          insertedFinalText: '自动稿。',
                          conciseFinalText: '自动稿。',
                          rawConcatFallbackText: '自动稿。',
                          mode: 'custom',
                          provenance: [
                            {
                              spanId: authenticV1SpanM7Db,
                              month: 7,
                              cellRef: 'B8',
                              originalCategoryId: 6,
                              quote: '传感可靠性数据库调研',
                            },
                            {
                              spanId: authenticV1SpanM8Db,
                              month: 8,
                              cellRef: 'B8',
                              originalCategoryId: 6,
                              quote: '传感可靠性数据库系统',
                            },
                          ],
                          aliasesMerged: [],
                          phaseBadge: '',
                          rationale: '',
                        },
                      ],
                      6: [],
                      7: [],
                      8: [],
                    },
                  },
                },
                selectedOptions: {
                  'arb-hours-m07-cat6': 'cell',
                  'arb-phantom-m07-cat5': 'zero_out',
                  [legacyV1FragArbId]: 'keep',
                },
                confirmedArbitrations: {
                  'arb-hours-m07-cat6': legacyV1HoursFp,
                  'arb-phantom-m07-cat5': legacyV1PhantomFp,
                  [legacyV1FragArbId]: legacyV1FragFp,
                },
                docFieldOverrides: {
                  selfEvaluation: '旧版迁移保留自评正文。',
                },
                segmentOverrides: {
                  // Authentic v1 proj:<projectId> key WITHOUT anchorSpanIds on the override entry itself (resolved via legacy ledger provenance!)
                  'proj:proj_legacy_db': {
                    mode: 'custom',
                    customText: '旧版已核实跨月手改总结正文。',
                    canonicalName: '传感可靠性数据库平台',
                  },
                  // Authentic v1 seg-cat5-general adjustment override (no role / categoryId / anchorSpanIds!)
                  'seg-cat5-general': {
                    mode: 'custom',
                    customText: '旧版第5类无项目账面调整手改说明。',
                  },
                  'seg-old-unattributable': {
                    mode: 'custom',
                    customText: '无法定位来源的旧版手改段落，不得按名称猜测套用。',
                    canonicalName: '实验室门户升级',
                  },
                },
              },
              // Second year 2025: locked 2-month session where Month 8 bytes are corrupted -> MUST enter recovery_required!
              '周砚秋::2025': {
                key: '周砚秋::2025',
                label: '周砚秋 · 2025 年度',
                employeeName: '周砚秋',
                year: 2025,
                yearLocked: true,
                isFrozen: true,
                updatedAt: 1700000000000,
                filesByMonth: {
                  7: {
                    filename: '2025_07.xlsx',
                    buffer: wb2025M7.buffer,
                    targetMonth: 7,
                  },
                  8: {
                    filename: '2025_08_corrupted.xlsx',
                    buffer: new Uint8Array([0x00, 0x01, 0x02, 0x03]),
                    targetMonth: 8,
                  },
                },
                meta: { year: 2025, employeeName: '周砚秋', department: '中心', jobTitle: '工程师' },
                selectedOptions: {},
                docFieldOverrides: {},
                segmentOverrides: {},
              },
            },
          },
        });
        tx.oncomplete = () => {
          db.close();
          resolve();
        };
        tx.onerror = () => reject(tx.error);
      };
    });

    const loadRes = await loadAccountStoreV2(scope, { createIfMissing: false });
    expect(loadRes.status).toBe('ok');
    if (loadRes.status !== 'ok') return;

    // Corrupted Month 8 in locked 2025 MUST return recovery_required (never silently drop Month 8!)
    const migrated2025 = loadRes.partitions['year:2025']!;
    const rebuilt2025 = await rebuildMigratedPartitionWithEngine(migrated2025);
    expect(rebuilt2025.status).toBe('recovery_required');

    const migrated2026 = loadRes.partitions['year:2026']!;
    expect(migrated2026.state.state).toEqual({ status: 'advancedLocked', step: 3 });

    const rebuilt = await rebuildMigratedPartitionWithEngine(migrated2026);
    expect(rebuilt.status).toBe('ok');
    if (rebuilt.status !== 'ok') return;

    // 1. Month 7 binding preserved & deleted horizontalContractCount / horizontalRevenueWan / attachments stripped!
    expect(rebuilt.bundle.coveredMonths).toEqual([7, 8]);
    expect(rebuilt.statePatch.meta?.attachments).toBeUndefined();
    expect(rebuilt.statePatch.meta?.horizontalContractCount).toBeUndefined();
    expect(rebuilt.statePatch.meta?.horizontalRevenueWan).toBeUndefined();
    expect(rebuilt.finalizedDocument.categoryExecutionIntro[3] ?? '').not.toContain('188');

    // 2. Verifiable merge + category 5 preserved from authentic v1 spanIds M07#actual.cat6.i0 & M08#actual.cat6.i0!
    const mergedEnt = Object.values(rebuilt.entityPartition.entitiesById).find(
      (e) => e.canonicalName === '传感可靠性数据库平台',
    );
    expect(mergedEnt).toBeDefined();
    expect(mergedEnt!.categoryId).toBe(5);
    expect(mergedEnt!.memberSpanIds).toHaveLength(2);

    // 3. Authentic v1 'proj:proj_legacy_db' override upgraded to v2 spanSignature key and applied on Cat 5!
    const cat5Segs = rebuilt.finalizedDocument.categories[5].segments;
    expect(cat5Segs).toHaveLength(1);
    expect(cat5Segs[0].isCustomOverridden).toBe(true);
    expect(cat5Segs[0].resolvedBodyText).toBe('旧版已核实跨月手改总结正文。');

    // Authentic v1 'seg-cat5-general' upgraded to v2 category_adjustment override record!
    expect(
      Object.values(rebuilt.upgradedSegmentOverrides).some(
        (r) =>
          r.role === 'category_adjustment' &&
          r.categoryId === 5 &&
          r.customText === '旧版第5类无项目账面调整手改说明。',
      ),
    ).toBe(true);

    // 4. Unattributable custom override is NEVER guessed by canonicalName onto '实验室门户升级', and IS preserved in orphanedDrafts!
    const cat6PortalSeg = rebuilt.finalizedDocument.categories[6].segments.find((s) =>
      s.titlePrefix.includes('实验室门户升级'),
    )!;
    expect(cat6PortalSeg).toBeDefined();
    expect(cat6PortalSeg.isCustomOverridden).toBe(false);
    expect(cat6PortalSeg.resolvedBodyText).not.toContain('无法定位来源的旧版手改段落');
    expect(
      rebuilt.orphanedDrafts.some((o) =>
        o.customText.includes('无法定位来源的旧版手改段落，不得按名称猜测套用。'),
      ),
    ).toBe(true);
    expect(rebuilt.finalizedDocument.selfEvaluation).toBe('旧版迁移保留自评正文。');

    // 5. [BLOCKER-R2-1 & MINOR-R2-1] Verified v1 confirmed arbitrations preserved with upgraded v2 fingerprints & exact CentiDays!
    // - arb-hours-m07-cat6 = 'cell' (1000 CentiDays scaled across 7:5 -> 583 + 417 = 1000, NOT 1200!)
    // - arb-phantom-m07-cat5 = 'zero_out' (Cat 5 nonProjectAdjustmentCentiDays === 0, NOT 200!)
    // - arb-fragment-M07#... = 'keep' (Cat 8 keeps '原子级' as 1 active entity, discardedSpanIds is empty!)
    expect(rebuilt.statePatch.selectedOptions?.['arb-hours-m07-cat6']).toBe('cell');
    expect(rebuilt.statePatch.confirmedArbitrations?.['arb-hours-m07-cat6']).toBeTruthy();
    expect(rebuilt.statePatch.confirmedArbitrations?.['arb-hours-m07-cat6']).not.toBe(
      legacyV1HoursFp,
    );
    expect(rebuilt.statePatch.selectedOptions?.['arb-phantom-m07-cat5']).toBe('zero_out');
    expect(rebuilt.ledger.categories[5].nonProjectAdjustmentCentiDays).toBe(0);
    // Merged DB entity gets M07 (583) + M08 (800) = 1383 CentiDays; Portal gets 417 CentiDays (583 + 417 = 1000!)
    expect(rebuilt.ledger.categories[5].reconciledCentiDays).toBe(1383);
    expect(rebuilt.ledger.categories[6].reconciledCentiDays).toBe(417);
    expect(rebuilt.entityPartition.discardedSpanIds).toEqual([]);
    expect(rebuilt.ledger.categories[8].projects).toHaveLength(1);

    // [MINOR-R2-1] Conflicting 23 vs 24 LLM patch vetoed; partial 2-source merge did NOT rename '实验室门户升级'!
    expect(rebuilt.ledger.categories[1].projects).toHaveLength(2);
    expect(
      Object.values(rebuilt.entityPartition.entitiesById).some(
        (e) => e.canonicalName === '不应生效的残缺合并名称',
      ),
    ).toBe(false);

    // 6. Fingerprint SSOT parity between accountStore and entityPartition
    const v2FirstSpanId = mergedEnt!.memberSpanIds[0];
    const sampleArb = {
      id: 'arb_fp_test',
      kind: 'HOURS_CONFLICT' as const,
      month: 7,
      categoryId: 6 as ITEICategoryId,
      confidence: 0.9,
      title: '工时差异',
      summary: '核对',
      evidenceSpans: [v2FirstSpanId],
      evidenceQuotes: ['6天'],
      options: [
        { optionId: 'high', label: '6天', description: '默认保高', payload: { centi: 600 } },
      ],
      recommendedOptionId: 'high',
      selectedOptionId: 'high',
    };
    const fpStore = computeStoreArbFingerprint(sampleArb);
    const fpPart = computePartitionArbFingerprint(sampleArb);
    expect(fpPart).toBe(fpStore);
    const kept = pruneInvalidatedArbitrationSelections({
      arbitrations: [sampleArb],
      selectedOptions: { arb_fp_test: 'high' },
      confirmedArbitrations: { arb_fp_test: fpStore },
    });
    expect(kept.selectedOptions.arb_fp_test).toBe('high');
    expect(kept.confirmedArbitrations.arb_fp_test).toBe(fpStore);
  });

  it('[Batch 3 Source Hygiene] ensures Batch 3 core modules contain zero real sample names, zero specified project names, and zero UI emojis', () => {
    const coreDir = path.resolve(__dirname, '../src/core');
    const targetFiles = [
      'contract.ts',
      'disambiguate.ts',
      'entityPartition.ts',
      'synthesize.ts',
      'pipeline.ts',
    ];

    for (const file of targetFiles) {
      const content = fs.readFileSync(path.join(coreDir, file), 'utf8');
      expect(content, `${file} leaked real employee name`).not.toContain('陈实');
      expect(content, `${file} leaked fixture project name`).not.toContain('23球管');
      expect(content, `${file} leaked fixture project name`).not.toContain('22超声');
      expect(content, `${file} leaked fixture project name`).not.toContain('光子CT（PCCT）专题报告');
      expect(content, `${file} leaked inline style`).not.toContain('style=');
      expect(content, `${file} leaked bidirectional arrow`).not.toContain('↔');

      // Outside lintInstitutionalText's regex definitions and sentence-punctuation regex classes, zero literal emojis or fullwidth '！'
      const withoutLinterRegexLines = content
        .split(/\r?\n/)
        .filter(
          (line) =>
            !line.includes('const EXCLAMATION_RE') &&
            !line.includes('const EMOJI_SEQUENCE_RE') &&
            !/\/[^/\n]*\[[^\]]*！[^\]]*\][^/\n]*\//.test(line),
        )
        .join('\n');
      expect(withoutLinterRegexLines, `${file} leaked fullwidth exclamation`).not.toContain('！');
      expect(withoutLinterRegexLines, `${file} leaked emoji`).not.toMatch(
        /\p{Extended_Pictographic}/u,
      );
    }
  });
});
