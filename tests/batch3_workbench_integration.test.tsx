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

  it('[D02] preserves Project A custom text across unrelated B/C merge-split, A rename & category move, and real React unmount/remount with empty post-reload undo stack', async () => {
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
      metaOverrides: { year: 2026, employeeName: '林致远', department: '传感与仪器中心' },
    });

    const session1 = renderHook(() => useAnnualSession({ tabSenderId: 'tab_d02_1' }));
    await waitFor(() => expect(session1.result.current.isHydrated).toBe(true));

    const filesByMonth = {
      3: toPersistedSourceRecord(m3, 3, 2026, '林致远'),
      4: toPersistedSourceRecord(m4, 4, 2026, '林致远'),
    };
    await act(async () => {
      const up = await session1.result.current.commitSourcesInUploading({
        sourceEmployeeName: '林致远',
        filesByMonth,
      });
      expect(up.ok).toBe(true);
      const lockRes = await session1.result.current.lockCurrentYearTrack('advanced', {
        statePatch: {
          meta: initialStage.resolvedMeta,
          entityPartition: initialStage.entityPartition,
        },
      });
      expect(lockRes.ok).toBe(true);
    });

    const scope = session1.result.current.accountScope!;
    const yk = session1.result.current.activeYearKey;
    const epoch = session1.result.current.activePartition.state.sessionEpoch;

    const entityList = Object.values(initialStage.entityPartition.entitiesById);
    const entA = entityList.find((e) => e.canonicalName.includes('光纤光栅高温传感课题'))!;
    const entB = entityList.find((e) => e.canonicalName.includes('实验数据归档助手'))!;
    const entC = entityList.find((e) => e.canonicalName.includes('文献采集脚本维护'))!;
    expect(entA.memberSpanIds).toHaveLength(2);

    // Advance to Step 3 and confirm custom override on Project A
    const sigA = computeSpanSignature(entA.memberSpanIds);
    const keyA = buildSegmentOverrideStorageKey({
      accountScope: scope,
      yearKey: yk,
      sessionEpoch: epoch,
      role: 'project',
      spanSignature: sigA,
    });
    const customProseA = '人工审定光纤高温传感样机联调与高温标定交付总结。';
    const overrideRecA: PersistedSegmentOverrideRecord = {
      storageKey: keyA,
      accountScope: scope,
      yearKey: yk,
      sessionEpoch: epoch,
      role: 'project',
      categoryId: 1,
      spanSignature: sigA,
      anchorSpanIds: [...entA.memberSpanIds],
      originalProjectName: entA.canonicalName,
      months: [3, 4],
      customText: customProseA,
      updatedAtRevision: 2,
    };

    await act(async () => {
      session1.result.current.pushHistorySnapshot({
        entityPartition: initialStage.entityPartition,
        segmentOverrides: {},
      });
      const step3Res = await session1.result.current.commitYearCommand(
        { type: 'ADVANCED_GO_TO_STEP', targetStep: 3 },
        {
          segmentOverrides: { [keyA]: overrideRecA },
        },
        { bumpDocumentRevision: true },
      );
      expect(step3Res.ok).toBe(true);
    });
    expect(session1.result.current.canUndo).toBe(true);

    // Return to Step 2: merge B+C, unmerge B+C, merge B+C again, rename A, and move A from Cat 1 -> Cat 6
    await act(async () => {
      const back2 = await session1.result.current.commitYearCommand({
        type: 'ADVANCED_GO_TO_STEP',
        targetStep: 2,
      });
      expect(back2.ok).toBe(true);
    });

    let nextPartition = session1.result.current.activePartition.state.entityPartition!;
    const mergedBC = manualMergeEntities(nextPartition, [entB.entityId, entC.entityId], initialStage.bundle, {
      targetCanonicalName: '实验室数据与文献工具集',
      targetCategoryId: 6,
    });
    expect(mergedBC.ok).toBe(true);
    const unmergedBC = unmergeEntityToAtomicSpans(
      mergedBC.partition,
      mergedBC.resultingEntityId!,
      initialStage.bundle,
    );
    expect(unmergedBC.ok).toBe(true);
    const remergedBC = manualMergeEntities(
      unmergedBC.partition,
      unmergedBC.restoredEntityIds,
      initialStage.bundle,
      {
        targetCanonicalName: '科研数据与文献自动化工具包',
        targetCategoryId: 6,
      },
    );
    expect(remergedBC.ok).toBe(true);
    nextPartition = renameEntity(remergedBC.partition, entA.entityId, {
      canonicalName: '光纤高温传感工程化专项',
      shortCode: '光纤专项',
    });
    nextPartition = changeEntityCategory(nextPartition, entA.entityId, 6);

    await act(async () => {
      session1.result.current.pushHistorySnapshot({
        entityPartition: initialStage.entityPartition,
        segmentOverrides: { [keyA]: overrideRecA },
      });
      const toStep3Again = await session1.result.current.commitYearCommand(
        { type: 'ADVANCED_GO_TO_STEP', targetStep: 3 },
        {
          entityPartition: nextPartition,
        },
        { bumpDocumentRevision: true },
      );
      expect(toStep3Again.ok).toBe(true);
    });

    // ACTUALLY UNMOUNT hook instance 1 and freshly mount hook instance 2 from IndexedDB
    session1.unmount();

    const session2 = renderHook(() => useAnnualSession({ tabSenderId: 'tab_d02_remounted' }));
    await waitFor(() => expect(session2.result.current.isHydrated).toBe(true));

    // Post-reload undo/redo stacks MUST be empty
    expect(session2.result.current.canUndo).toBe(false);
    expect(session2.result.current.canRedo).toBe(false);

    const persistedState = session2.result.current.activePartition.state;
    expect(persistedState.state).toEqual({ status: 'advancedLocked', step: 3 });
    expect(persistedState.entityPartition).toBeTruthy();

    const recomputed = recomputeWorkbenchFromPartition({
      bundle: initialStage.bundle,
      disambiguation: initialStage.disambiguation,
      entityPartition: persistedState.entityPartition!,
      meta: persistedState.meta,
      selectedOptions: persistedState.selectedOptions,
      synthesisOptions: {
        accountScope: scope,
        yearKey: yk,
        sessionEpoch: persistedState.sessionEpoch,
        documentRevision: persistedState.documentRevision,
        sourceManifestHash: persistedState.sourceManifestHash,
        segmentOverrides: persistedState.segmentOverrides as Record<
          string,
          PersistedSegmentOverrideRecord
        >,
        docFieldOverrides: persistedState.docFieldOverrides,
      },
    });

    // Project A moved out of Category 1 into Category 6; custom prose appears ONCE across entire document
    const allSnapshots = recomputed.finalizedDocument.orderedCategoryBlocks.flatMap(
      (b) => b.segments,
    );
    const matchingA = allSnapshots.filter((s) => s.resolvedBodyText === customProseA);
    expect(matchingA).toHaveLength(1);
    expect(matchingA[0].categoryId).toBe(6);
    expect(matchingA[0].entityId).toBe(entA.entityId);
    expect(matchingA[0].titlePrefix).toBe('光纤高温传感工程化专项：');
    expect(matchingA[0].renderedFullText).toBe(`光纤高温传感工程化专项：${customProseA}`);
    expect(matchingA[0].reconciledCentiDays).toBe(1500);

    // Original source provenance still points to original Month 3 & 4 Category 1 cell B3
    const rawSegA = recomputed.ledger.document.categorySegments[6].find(
      (s) => s.projectId === entA.entityId,
    )!;
    expect(rawSegA.provenance.map((p) => p.originalCategoryId)).toEqual([1, 1]);
    expect(rawSegA.provenance.map((p) => p.cellRef)).toEqual(['B3', 'B3']);

    session2.unmount();
  });

  it('[D03] surfaces two persisted orphaned draft cards without heuristic splicing on A+B merge, restores both on exact unmerge, marks added manual sentences without fabricated provenance, and supports adjustment-only category edits', async () => {
    const m5 = await createSyntheticMonthlyWorkbook({
      year: 2026,
      month: 5,
      employeeName: '沈知行',
      rows: {
        5: { text: '', days: 2 }, // Phantom non-project hours in Cat 5 (2 days, 0 items)
        6: { text: '工业互联网态势感知模块：完成采集探针联调 - 6', days: 6 },
      },
    });
    const m6 = await createSyntheticMonthlyWorkbook({
      year: 2026,
      month: 6,
      employeeName: '沈知行',
      rows: {
        6: { text: '工业设备异常诊断模块：完成特征提取算法验证 - 5', days: 5 },
      },
    });

    const initialStage = await runAnnualSynthesisPipeline({
      monthlyFiles: [m5, m6],
      metaOverrides: { year: 2026, employeeName: '沈知行', department: '传感与仪器中心' },
    });

    const session1 = renderHook(() => useAnnualSession({ tabSenderId: 'tab_d03_1' }));
    await waitFor(() => expect(session1.result.current.isHydrated).toBe(true));

    await act(async () => {
      await session1.result.current.commitSourcesInUploading({
        sourceEmployeeName: '沈知行',
        filesByMonth: {
          5: toPersistedSourceRecord(m5, 5, 2026, '沈知行'),
          6: toPersistedSourceRecord(m6, 6, 2026, '沈知行'),
        },
      });
      await session1.result.current.lockCurrentYearTrack('advanced', {
        statePatch: {
          meta: initialStage.resolvedMeta,
          entityPartition: initialStage.entityPartition,
        },
      });
    });

    const scope = session1.result.current.accountScope!;
    const yk = session1.result.current.activeYearKey;
    const epoch = session1.result.current.activePartition.state.sessionEpoch;

    const entities = Object.values(initialStage.entityPartition.entitiesById);
    const entA = entities.find((e) => e.canonicalName.includes('态势感知模块'))!;
    const entB = entities.find((e) => e.canonicalName.includes('异常诊断模块'))!;

    const sigA = computeSpanSignature(entA.memberSpanIds);
    const sigB = computeSpanSignature(entB.memberSpanIds);
    const keyA = buildSegmentOverrideStorageKey({
      accountScope: scope,
      yearKey: yk,
      sessionEpoch: epoch,
      role: 'project',
      spanSignature: sigA,
    });
    const keyB = buildSegmentOverrideStorageKey({
      accountScope: scope,
      yearKey: yk,
      sessionEpoch: epoch,
      role: 'project',
      spanSignature: sigB,
    });
    const keyCat5Adj = buildSegmentOverrideStorageKey({
      accountScope: scope,
      yearKey: yk,
      sessionEpoch: epoch,
      role: 'category_adjustment',
      spanSignature: 'cat_adj:5',
      categoryId: 5,
    });

    const draftA = '完成采集探针联调。新增人工补充现场安全风险评估结论。';
    const draftB = '手改异常诊断模块核心算法验证闭环说明。';
    const draftCat5Adj = '本类别账面记录综合支撑调整工时2天，原月报未单列具体项目。';

    const segmentOverrides: Record<string, PersistedSegmentOverrideRecord> = {
      [keyA]: {
        storageKey: keyA,
        accountScope: scope,
        yearKey: yk,
        sessionEpoch: epoch,
        role: 'project',
        categoryId: 6,
        spanSignature: sigA,
        anchorSpanIds: [...entA.memberSpanIds],
        originalProjectName: entA.canonicalName,
        months: [5],
        customText: draftA,
        updatedAtRevision: 2,
      },
      [keyB]: {
        storageKey: keyB,
        accountScope: scope,
        yearKey: yk,
        sessionEpoch: epoch,
        role: 'project',
        categoryId: 6,
        spanSignature: sigB,
        anchorSpanIds: [...entB.memberSpanIds],
        originalProjectName: entB.canonicalName,
        months: [6],
        customText: draftB,
        updatedAtRevision: 3,
      },
      [keyCat5Adj]: {
        storageKey: keyCat5Adj,
        accountScope: scope,
        yearKey: yk,
        sessionEpoch: epoch,
        role: 'category_adjustment',
        categoryId: 5,
        spanSignature: 'cat_adj:5',
        anchorSpanIds: [],
        originalProjectName: '未单列事项调整',
        months: [5],
        customText: draftCat5Adj,
        updatedAtRevision: 3,
      },
    };

    // 1. Before merge: check added manual sentence provenance & adjustment-only category
    const preMerge = recomputeWorkbenchFromPartition({
      bundle: initialStage.bundle,
      disambiguation: initialStage.disambiguation,
      entityPartition: initialStage.entityPartition,
      meta: initialStage.resolvedMeta,
      synthesisOptions: {
        accountScope: scope,
        yearKey: yk,
        sessionEpoch: epoch,
        segmentOverrides,
      },
    });

    const preSegA = preMerge.finalizedDocument.categories[6].segments.find(
      (s) => s.entityId === entA.entityId,
    )!;
    const addedClause = preSegA.clauses.find((c) =>
      c.clauseText.includes('新增人工补充现场安全风险评估结论'),
    )!;
    expect(addedClause).toBeDefined();
    expect(addedClause.originKind).toBe('manual');
    expect(addedClause.sourceSpanIds).toEqual([]);
    expect(addedClause.anchors).toEqual([]);

    // Category 5 has 0 projects, 200 CentiDays adjustment, and preserves custom adjustment text
    const cat5Block = preMerge.finalizedDocument.categories[5];
    expect(cat5Block.validItemCount).toBe(0);
    expect(cat5Block.reconciledCentiDays).toBe(200);
    expect(cat5Block.nonProjectAdjustmentCentiDays).toBe(200);
    expect(cat5Block.segments).toHaveLength(1);
    expect(cat5Block.segments[0].role).toBe('category_adjustment');
    expect(cat5Block.segments[0].resolvedBodyText).toBe(draftCat5Adj);

    // 2. Merge A + B -> shows fresh auto prose (NO heuristic splicing), surfaces 2 orphaned draft cards, persists across unmount/remount
    const mergedAB = manualMergeEntities(
      initialStage.entityPartition,
      [entA.entityId, entB.entityId],
      initialStage.bundle,
      {
        targetCanonicalName: '工业互联网态势感知与异常诊断平台',
        targetCategoryId: 6,
      },
    );
    expect(mergedAB.ok).toBe(true);

    const afterMerge = recomputeWorkbenchFromPartition({
      bundle: initialStage.bundle,
      disambiguation: initialStage.disambiguation,
      entityPartition: mergedAB.partition,
      meta: initialStage.resolvedMeta,
      synthesisOptions: {
        accountScope: scope,
        yearKey: yk,
        sessionEpoch: epoch,
        segmentOverrides,
      },
    });

    expect(afterMerge.finalizedDocument.categories[6].segments).toHaveLength(1);
    const mergedSnap = afterMerge.finalizedDocument.categories[6].segments[0];
    expect(mergedSnap.isCustomOverridden).toBe(false);
    expect(mergedSnap.resolvedBodyText).not.toContain('手改异常诊断模块核心算法验证闭环说明');
    expect(mergedSnap.resolvedBodyText).not.toContain('新增人工补充现场安全风险评估结论');
    expect(afterMerge.orphanedDrafts).toHaveLength(2);
    expect(afterMerge.orphanedBySegmentId[mergedSnap.segmentId]).toHaveLength(2);

    await act(async () => {
      const saveMerged = await session1.result.current.commitYearCommand(
        { type: 'ADVANCED_GO_TO_STEP', targetStep: 3 },
        {
          entityPartition: mergedAB.partition,
          segmentOverrides,
          orphanedDrafts: afterMerge.orphanedDrafts,
        },
        { bumpDocumentRevision: true },
      );
      expect(saveMerged.ok).toBe(true);
    });

    session1.unmount();
    const session2 = renderHook(() => useAnnualSession({ tabSenderId: 'tab_d03_remount' }));
    await waitFor(() => expect(session2.result.current.isHydrated).toBe(true));
    expect(session2.result.current.activePartition.state.orphanedDrafts).toHaveLength(2);

    // 3. Unmerge back to exact original span sets -> both A and B restore their original custom drafts!
    const unmergedAB = unmergeEntityToAtomicSpans(
      session2.result.current.activePartition.state.entityPartition!,
      mergedAB.resultingEntityId!,
      initialStage.bundle,
    );
    expect(unmergedAB.ok).toBe(true);

    const afterSplitBack = recomputeWorkbenchFromPartition({
      bundle: initialStage.bundle,
      disambiguation: initialStage.disambiguation,
      entityPartition: unmergedAB.partition,
      meta: initialStage.resolvedMeta,
      synthesisOptions: {
        accountScope: scope,
        yearKey: yk,
        sessionEpoch: epoch,
        segmentOverrides: session2.result.current.activePartition.state.segmentOverrides as Record<
          string,
          PersistedSegmentOverrideRecord
        >,
      },
    });

    expect(afterSplitBack.orphanedDrafts).toEqual([]);
    const restoredTexts = afterSplitBack.finalizedDocument.categories[6].segments.map(
      (s) => s.resolvedBodyText,
    );
    expect(restoredTexts).toEqual([draftA, draftB]);
    expect(
      afterSplitBack.finalizedDocument.categories[6].segments.every((s) => s.isCustomOverridden),
    ).toBe(true);

    session2.unmount();
  });

  it('[D04] caps Undo at 30 steps for 31 confirmed edits without rolling back DB revision, clears Redo on new edit, ignores Esc unconfirmed draft, permanently removes override on revert-to-auto, and invalidates stale PPT/ZIP exports after step-back until re-finalized', async () => {
    const m1 = await createSyntheticMonthlyWorkbook({
      year: 2026,
      month: 1,
      employeeName: '顾明哲',
      rows: {
        6: { text: '统一身份认证网关：完成单点登录票据校验模块开发 - 10', days: 10 },
      },
    });

    const stage = await runAnnualSynthesisPipeline({
      monthlyFiles: [m1],
      metaOverrides: { year: 2026, employeeName: '顾明哲', department: '传感与仪器中心' },
    });

    const session = renderHook(() => useAnnualSession({ tabSenderId: 'tab_d04' }));
    await waitFor(() => expect(session.result.current.isHydrated).toBe(true));

    await act(async () => {
      await session.result.current.commitSourcesInUploading({
        sourceEmployeeName: '顾明哲',
        filesByMonth: { 1: toPersistedSourceRecord(m1, 1, 2026, '顾明哲') },
      });
      await session.result.current.lockCurrentYearTrack('advanced', {
        statePatch: {
          meta: stage.resolvedMeta,
          entityPartition: stage.entityPartition,
        },
      });
      await session.result.current.commitYearCommand({
        type: 'ADVANCED_GO_TO_STEP',
        targetStep: 3,
      });
    });

    const scope = session.result.current.accountScope!;
    const yk = session.result.current.activeYearKey;
    const epoch = session.result.current.activePartition.state.sessionEpoch;
    const ent = Object.values(stage.entityPartition.entitiesById)[0];
    const sig = computeSpanSignature(ent.memberSpanIds);
    const key = buildSegmentOverrideStorageKey({
      accountScope: scope,
      yearKey: yk,
      sessionEpoch: epoch,
      role: 'project',
      spanSignature: sig,
    });

    // 1. 31 confirmed edits -> at most 30 undo steps
    for (let i = 1; i <= 31; i += 1) {
      const prevOverrides = structuredClone(
        session.result.current.activePartition.state.segmentOverrides,
      );
      await act(async () => {
        session.result.current.pushHistorySnapshot({
          entityPartition: stage.entityPartition,
          segmentOverrides: prevOverrides,
        });
        session.result.current.scheduleDebouncedStateSave(
          {
            segmentOverrides: {
              [key]: {
                storageKey: key,
                accountScope: scope,
                yearKey: yk,
                sessionEpoch: epoch,
                role: 'project',
                categoryId: 6,
                spanSignature: sig,
                anchorSpanIds: [...ent.memberSpanIds],
                originalProjectName: ent.canonicalName,
                months: [1],
                customText: `第${i}版已确认修订正文。`,
                updatedAtRevision: i,
              },
            },
          },
          { bumpDocumentRevision: true },
        );
        const flushed = await session.result.current.flushPendingSave();
        expect(flushed?.ok).toBe(true);
      });
    }

    expect(session.result.current.activePartition.state.segmentOverrides[key].customText).toBe(
      '第31版已确认修订正文。',
    );

    const revBeforeUndoLoop = session.result.current.activePartition.state.revision;
    let undoCount = 0;
    while (session.result.current.canUndo) {
      await act(async () => {
        const uRes = await session.result.current.undo();
        expect(uRes.ok).toBe(true);
      });
      undoCount += 1;
    }
    expect(undoCount).toBe(30);
    // Oldest snapshot (before edit #1) was evicted, so after 30 undos we land at edit #1 (not empty!)
    expect(session.result.current.activePartition.state.segmentOverrides[key].customText).toBe(
      '第1版已确认修订正文。',
    );
    // Undo commits as NEW revisions in IndexedDB (never rolls back DB revision!)
    expect(session.result.current.activePartition.state.revision).toBe(revBeforeUndoLoop + 30);

    // 31st undo attempt must fail cleanly
    await act(async () => {
      const extraUndo = await session.result.current.undo();
      expect(extraUndo.ok).toBe(false);
    });

    // 2. Redo twice -> Undo once -> New confirmed command clears Redo branch
    await act(async () => {
      expect((await session.result.current.redo()).ok).toBe(true);
      expect((await session.result.current.redo()).ok).toBe(true);
      expect((await session.result.current.undo()).ok).toBe(true);
    });
    expect(session.result.current.canRedo).toBe(true);

    await act(async () => {
      session.result.current.pushHistorySnapshot({
        entityPartition: stage.entityPartition,
        segmentOverrides: structuredClone(
          session.result.current.activePartition.state.segmentOverrides,
        ),
      });
      session.result.current.scheduleDebouncedStateSave(
        {
          segmentOverrides: {
            [key]: {
              storageKey: key,
              accountScope: scope,
              yearKey: yk,
              sessionEpoch: epoch,
              role: 'project',
              categoryId: 6,
              spanSignature: sig,
              anchorSpanIds: [...ent.memberSpanIds],
              originalProjectName: ent.canonicalName,
              months: [1],
              customText: '分支分叉后新确认定稿。',
              updatedAtRevision: 99,
            },
          },
        },
        { bumpDocumentRevision: true },
      );
      await session.result.current.flushPendingSave();
    });
    expect(session.result.current.canRedo).toBe(false);

    // 3. Unconfirmed local typing cancelled via Esc never touches DB revision or Undo history (using real SegmentEditDraft state helper)
    const revBeforeEsc = session.result.current.activePartition.state.revision;
    const docRevBeforeEsc = session.result.current.activePartition.state.documentRevision;
    const initialDraft = createSegmentEditDraft({
      segmentKey: key,
      committedText: session.result.current.activePartition.state.segmentOverrides[key].customText ?? '',
    });
    const dirtyDraft = updateSegmentEditDraft(initialDraft, '尚未按Ctrl+Enter确认的临时输入');
    expect(dirtyDraft.isDirty).toBe(true);
    const cancelledDraft = cancelSegmentEditDraft(dirtyDraft);
    expect(cancelledDraft.isDirty).toBe(false);
    expect(cancelledDraft.draftText).toBe('分支分叉后新确认定稿。');
    const confirmAttemptOnClean = confirmSegmentEditDraft(cancelledDraft);
    expect(confirmAttemptOnClean.shouldCommit).toBe(false);
    expect(session.result.current.activePartition.state.revision).toBe(revBeforeEsc);
    expect(session.result.current.activePartition.state.documentRevision).toBe(docRevBeforeEsc);
    expect(session.result.current.activePartition.state.segmentOverrides[key].customText).toBe(
      '分支分叉后新确认定稿。',
    );

    // 4. "恢复自动生成稿" deletes the override from segmentOverrides and never rebounds on recompute
    await act(async () => {
      session.result.current.pushHistorySnapshot({
        entityPartition: stage.entityPartition,
        segmentOverrides: structuredClone(
          session.result.current.activePartition.state.segmentOverrides,
        ),
      });
      session.result.current.scheduleDebouncedStateSave(
        {
          segmentOverrides: {},
        },
        { bumpDocumentRevision: true },
      );
      await session.result.current.flushPendingSave();
    });

    const afterRevertAuto = recomputeWorkbenchFromPartition({
      bundle: stage.bundle,
      disambiguation: stage.disambiguation,
      entityPartition: stage.entityPartition,
      meta: stage.resolvedMeta,
      synthesisOptions: {
        accountScope: scope,
        yearKey: yk,
        sessionEpoch: epoch,
        documentRevision: session.result.current.activePartition.state.documentRevision,
        segmentOverrides: session.result.current.activePartition.state.segmentOverrides as Record<
          string,
          PersistedSegmentOverrideRecord
        >,
      },
    });
    expect(afterRevertAuto.finalizedDocument.categories[6].segments[0].isCustomOverridden).toBe(
      false,
    );
    expect(afterRevertAuto.finalizedDocument.categories[6].segments[0].resolvedBodyText).toContain(
      '完成单点登录票据校验模块开发',
    );

    // 5. Finalize Word -> Step 4 (PPT/ZIP valid) -> Step back to Step 3 & edit -> Old PPT/ZIP invalidated -> Re-finalize updates
    await act(async () => {
      const fin1 = await session.result.current.commitYearCommand(
        {
          type: 'FINALIZE_ADVANCED_WORD',
          documentRevision: session.result.current.activePartition.state.documentRevision,
        },
        {
          finalizedDocument: afterRevertAuto.finalizedDocument,
        },
      );
      expect(fin1.ok).toBe(true);
    });
    expect(session.result.current.canExportPptxOrZip).toBe(true);

    const oldPptFence = session.result.current.captureFence({
      requireDocumentRevision: true,
      requireOptionsRevision: true,
    });
    expect((await session.result.current.verifyExportBeforeDownload(oldPptFence, 'pptx')).ok).toBe(
      true,
    );

    // Step back to Step 3 and commit a new Word change
    await act(async () => {
      const back3 = await session.result.current.commitYearCommand(
        { type: 'ADVANCED_GO_TO_STEP', targetStep: 3 },
        {
          docFieldOverrides: { selfEvaluation: '回退修改自评后再定稿。' },
        },
        { bumpDocumentRevision: true },
      );
      expect(back3.ok).toBe(true);
    });
    expect(session.result.current.canExportPptxOrZip).toBe(false);
    expect((await session.result.current.verifyExportBeforeDownload(oldPptFence, 'pptx')).ok).toBe(
      false,
    );
    expect((await session.result.current.verifyExportBeforeDownload(oldPptFence, 'zip')).ok).toBe(
      false,
    );

    // Re-finalize to Step 4
    const updatedRecompute = recomputeWorkbenchFromPartition({
      bundle: stage.bundle,
      disambiguation: stage.disambiguation,
      entityPartition: stage.entityPartition,
      meta: stage.resolvedMeta,
      synthesisOptions: {
        accountScope: scope,
        yearKey: yk,
        sessionEpoch: epoch,
        documentRevision: session.result.current.activePartition.state.documentRevision,
        docFieldOverrides: session.result.current.activePartition.state.docFieldOverrides,
      },
    });
    await act(async () => {
      const fin2 = await session.result.current.commitYearCommand(
        {
          type: 'FINALIZE_ADVANCED_WORD',
          documentRevision: session.result.current.activePartition.state.documentRevision,
        },
        {
          finalizedDocument: updatedRecompute.finalizedDocument,
        },
      );
      expect(fin2.ok).toBe(true);
    });
    expect(session.result.current.canExportPptxOrZip).toBe(true);
    // Stale oldPptFence MUST remain invalid even after re-entering Step 4!
    expect((await session.result.current.verifyExportBeforeDownload(oldPptFence, 'pptx')).ok).toBe(
      false,
    );

    const newPptFence = session.result.current.captureFence({
      requireDocumentRevision: true,
      requireOptionsRevision: true,
    });
    expect((await session.result.current.verifyExportBeforeDownload(newPptFence, 'pptx')).ok).toBe(
      true,
    );
    expect(
      session.result.current.activePartition.state.finalizedDocument?.selfEvaluation,
    ).toBe('回退修改自评后再定稿。');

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
