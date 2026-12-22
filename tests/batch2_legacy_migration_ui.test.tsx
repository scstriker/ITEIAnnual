// @vitest-environment happy-dom
import React from 'react';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { cleanup, fireEvent, render, screen, waitFor } from '@testing-library/react';
import {
  ACCOUNT_SCHEMA_VERSION,
  getAccountDbName,
  loadAccountStoreV2,
} from '../src/core/accountStore';
import * as docxExporterMod from '../src/exporters/docxExporter';
import { App } from '../src/App';

const ORIG_IDB = Object.getOwnPropertyDescriptor(globalThis, 'indexedDB');
const ORIG_CREATE_OBJ_URL = URL.createObjectURL;
const ORIG_REVOKE_OBJ_URL = URL.revokeObjectURL;

function installStatefulIdbHarness() {
  const dbs = new Map<
    string,
    {
      version: number;
      stores: Map<string, { keyPath: string; data: Map<string, unknown> }>;
    }
  >();

  const makeReq = <T,>(fn: () => T) => {
    const req: {
      result?: T;
      error: Error | null;
      onsuccess: ((ev: Event) => void) | null;
      onerror: ((ev: Event) => void) | null;
    } = { error: null, onsuccess: null, onerror: null };
    queueMicrotask(() => {
      try {
        req.result = fn();
        req.onsuccess?.(new Event('success'));
      } catch (err) {
        req.error = err as Error;
        req.onerror?.(new Event('error'));
      }
    });
    return req;
  };

  const factory = {
    open(name: string, version?: number) {
      const req: {
        result?: unknown;
        error: Error | null;
        transaction: { abort: () => void } | null;
        onupgradeneeded: ((ev: Event) => void) | null;
        onsuccess: ((ev: Event) => void) | null;
        onerror: ((ev: Event) => void) | null;
        onblocked: ((ev: Event) => void) | null;
      } = {
        error: null,
        transaction: null,
        onupgradeneeded: null,
        onsuccess: null,
        onerror: null,
        onblocked: null,
      };
      queueMicrotask(() => {
        let backing = dbs.get(name);
        const oldVersion = backing?.version ?? 0;
        const targetVersion = version ?? (oldVersion > 0 ? oldVersion : 1);
        const needsUpgrade = !backing || targetVersion > backing.version;
        if (!backing) {
          backing = { version: targetVersion, stores: new Map() };
          dbs.set(name, backing);
        } else if (needsUpgrade) {
          backing.version = targetVersion;
        }
        const db = {
          name,
          version: backing.version,
          onversionchange: null as null | ((ev: Event) => void),
          objectStoreNames: {
            get length() {
              return backing!.stores.size;
            },
            contains: (n: string) => backing!.stores.has(n),
            item: (i: number) => Array.from(backing!.stores.keys())[i] ?? null,
            [Symbol.iterator]: function* () {
              yield* backing!.stores.keys();
            },
          },
          createObjectStore(storeName: string, opts?: { keyPath?: string }) {
            const st = { keyPath: opts?.keyPath ?? 'id', data: new Map<string, unknown>() };
            backing!.stores.set(storeName, st);
            return { name: storeName };
          },
          deleteObjectStore(storeName: string) {
            backing!.stores.delete(storeName);
          },
          close() {},
          transaction(_names: string | string[]) {
            let pending = 0;
            let completed = false;
            const tryComplete = () => {
              if (completed) return;
              if (pending === 0) {
                completed = true;
                queueMicrotask(() => tx.oncomplete?.(new Event('complete')));
              }
            };
            const tx: {
              error: Error | null;
              oncomplete: ((ev: Event) => void) | null;
              onerror: ((ev: Event) => void) | null;
              onabort: ((ev: Event) => void) | null;
              abort: () => void;
              objectStore: (n: string) => unknown;
            } = {
              error: null,
              oncomplete: null,
              onerror: null,
              onabort: null,
              abort() {
                completed = true;
                queueMicrotask(() => tx.onabort?.(new Event('abort')));
              },
              objectStore(storeName: string) {
                const st = backing!.stores.get(storeName);
                if (!st) throw new Error(`Missing store: ${storeName}`);
                const wrap = <T,>(fn: () => T) => {
                  pending += 1;
                  const r = makeReq(fn);
                  queueMicrotask(() => {
                    queueMicrotask(() => {
                      pending -= 1;
                      tryComplete();
                    });
                  });
                  return r;
                };
                return {
                  get: (k: string) => wrap(() => st.data.get(k)),
                  getAll: () => wrap(() => Array.from(st.data.values())),
                  getAllKeys: () => wrap(() => Array.from(st.data.keys())),
                  put: (val: Record<string, unknown>, k?: string) =>
                    wrap(() => {
                      const key = k ?? String(val[st.keyPath]);
                      st.data.set(key, structuredClone(val));
                      return key;
                    }),
                  delete: (k: string) =>
                    wrap(() => {
                      st.data.delete(k);
                    }),
                  clear: () =>
                    wrap(() => {
                      st.data.clear();
                    }),
                };
              },
            };
            return tx;
          },
        };
        req.result = db;
        if (needsUpgrade) {
          req.transaction = { abort: () => {} };
          const ev = new Event('upgradeneeded') as Event & { oldVersion: number; newVersion: number };
          Object.defineProperty(ev, 'oldVersion', { value: oldVersion });
          Object.defineProperty(ev, 'newVersion', { value: targetVersion });
          req.onupgradeneeded?.(ev);
          req.transaction = null;
        }
        req.onsuccess?.(new Event('success'));
      });
      return req;
    },
    deleteDatabase(name: string) {
      return makeReq(() => {
        dbs.delete(name);
      });
    },
  };

  Object.defineProperty(globalThis, 'indexedDB', {
    configurable: true,
    writable: true,
    value: factory,
  });

  const seedLegacyV1 = (scope: string, payload: Record<string, unknown>) => {
    const dbName = getAccountDbName(scope);
    const wsData = new Map<string, unknown>();
    wsData.set('workspace_root', { id: 'workspace_root', payload: structuredClone(payload) });
    dbs.set(dbName, {
      version: 1,
      stores: new Map([['workspace', { keyPath: 'id', data: wsData }]]),
    });
  };

  return { dbs, seedLegacyV1 };
}

async function makeMonthWorkbookBuffer(params: {
  periodHeader: string;
  employeeName: string;
  cat6Text: string;
  cat6Days: number;
}): Promise<Uint8Array> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('月度总结');
  ws.getCell('A1').value = params.periodHeader;
  ws.getCell('A2').value = `姓名：${params.employeeName}`;
  for (let cat = 1; cat <= 8; cat += 1) {
    const row = 2 + cat;
    ws.getCell(`A${row}`).value = `${cat}. 分类${cat}`;
    if (cat === 6) {
      ws.getCell(`B${row}`).value = params.cat6Text;
      ws.getCell(`C${row}`).value = params.cat6Days;
    } else {
      ws.getCell(`B${row}`).value = '';
      ws.getCell(`C${row}`).value = 0;
    }
  }
  ws.getCell('A11').value = '合计';
  ws.getCell('C11').value = params.cat6Days;
  const buf = await wb.xlsx.writeBuffer();
  return new Uint8Array(buf as ArrayBuffer);
}

afterEach(() => {
  cleanup();
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  URL.createObjectURL = ORIG_CREATE_OBJ_URL;
  URL.revokeObjectURL = ORIG_REVOKE_OBJ_URL;
  if (ORIG_IDB) {
    Object.defineProperty(globalThis, 'indexedDB', ORIG_IDB);
  }
  window.sessionStorage.clear();
  window.history.replaceState({}, '', '/');
});

describe('Batch 2 Legacy Migration Engine Rebuild & Manual Override Upgrade (P1-5, P1-6)', () => {
  it('[P1-5a] rebuilds a seedReports-only frozen legacy partition into Advanced Step 3 without white-screening and persists idempotently', async () => {
    const idb = installStatefulIdbHarness();
    const scope = 'local-offline';
    idb.seedLegacyV1(scope, {
      schemaVersion: 1,
      accountScope: scope,
      selectedYear: 2025,
      activePartitionKey: '林远航::2025',
      partitionsByKey: {
        '林远航::2025': {
          key: '林远航::2025',
          label: '林远航 · 2025 年度',
          employeeName: '林远航',
          year: 2025,
          isFrozen: true,
          updatedAt: 1700000000000,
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
              actualItems: [
                {
                  spanId: 'M05#actual.cat1.i0',
                  month: 5,
                  sheetName: '月度总结',
                  cellRef: 'B3',
                  section: 'actual',
                  categoryId: 1,
                  itemIndex: 0,
                  rawText: '【遗留平台】完成中期验证 - 10',
                  cleanedText: '【遗留平台】完成中期验证',
                  extractedTitleHint: '遗留平台',
                  itemizedDays: 10,
                  categoryCellDays: 10,
                  isTruncatedFragment: false,
                },
              ],
              planItems: [],
              projectRows: [],
              ipRows: [],
              anomalies: [],
            },
          ],
          meta: { year: 2025, employeeName: '林远航', department: '中心', jobTitle: '工程师' },
          selectedOptions: {},
          docFieldOverrides: {},
          segmentOverrides: {},
        },
      },
    });

    const { container, unmount } = render(<App />);
    await waitFor(() => expect(container.querySelector('table[data-grid-dxa="8666"]')).not.toBeNull());
    expect(screen.getAllByText(/遗留平台/).length).toBeGreaterThanOrEqual(1);
    expect(screen.getByText(/已传 1 个月，共 10 天/)).toBeTruthy();
    unmount();

    const loaded = await loadAccountStoreV2(scope, { createIfMissing: false });
    expect(loaded.status).toBe('ok');
    if (loaded.status === 'ok') {
      const p25 = loaded.partitions['year:2025']!;
      expect(p25.state.schemaVersion).toBe(ACCOUNT_SCHEMA_VERSION);
      expect(p25.state.needsEngineRebuild).toBe(false);
      expect(p25.state.entityPartition).toBeTruthy();
      expect(p25.state.bundle?.coveredMonths).toEqual([5]);
      const revAfterFirstLoad = p25.state.revision;
      const remount = render(<App />);
      await waitFor(() => expect(remount.container.querySelector('table[data-grid-dxa="8666"]')).not.toBeNull());
      remount.unmount();
      const loadedAgain = await loadAccountStoreV2(scope, { createIfMissing: false });
      expect(loadedAgain.status).toBe('ok');
      if (loadedAgain.status === 'ok') {
        expect(loadedAgain.partitions['year:2025']?.state.revision).toBe(revAfterFirstLoad);
      }
    }
  });

  it('[P1-5b] transitions an un-rebuildable ledger-only frozen legacy partition into recoveryRequired with working reset button while preserving other years', async () => {
    const idb = installStatefulIdbHarness();
    const scope = 'local-offline';
    idb.seedLegacyV1(scope, {
      schemaVersion: 1,
      accountScope: scope,
      selectedYear: 2026,
      activePartitionKey: '林远航::2026',
      partitionsByKey: {
        '林远航::2026': {
          key: '林远航::2026',
          label: '林远航 · 2026 年度',
          employeeName: '林远航',
          year: 2026,
          isFrozen: true,
          updatedAt: 1700000000000,
          filesByMonth: {},
          seedReports: [],
          bundle: null,
          // Non-null residual ledger without raw bytes/seedReports -> cannot reconstruct immutable SourceSpan!
          ledger: {
            year: 2026,
            employeeName: '林远航',
            totalAnnualDays: 10,
            categories: {},
            projects: [],
            arbitrations: [],
          },
          meta: { year: 2026, employeeName: '林远航', department: '中心', jobTitle: '工程师' },
          selectedOptions: {},
          docFieldOverrides: {},
          segmentOverrides: {},
        },
        '林远航::2025': {
          key: '林远航::2025',
          label: '林远航 · 2025 年度',
          employeeName: '林远航',
          year: 2025,
          isFrozen: false,
          updatedAt: 1700000000000,
          filesByMonth: {},
          seedReports: [],
          docFieldOverrides: { selfEvaluation: '2025保留' },
        },
      },
    });

    render(<App />);
    await waitFor(() => expect(screen.getByText(/错误：当前年度需要恢复/)).toBeTruthy());
    const resetBtn = screen.getByRole('button', { name: '清空当前年度并重新开始' });
    expect(resetBtn).toBeTruthy();

    // Verify recovery state persisted in IndexedDB
    const beforeReset = await loadAccountStoreV2(scope, { createIfMissing: false });
    expect(beforeReset.status).toBe('ok');
    if (beforeReset.status === 'ok') {
      expect(beforeReset.partitions['year:2026']?.state.state.status).toBe('recoveryRequired');
    }

    // Resetting clears 2026 back to uploading while preserving 2025
    fireEvent.click(resetBtn);
    await waitFor(() => expect(screen.getByRole('button', { name: /快速模式/ })).toBeTruthy());
    const afterReset = await loadAccountStoreV2(scope, { createIfMissing: false });
    expect(afterReset.status).toBe('ok');
    if (afterReset.status === 'ok') {
      expect(afterReset.partitions['year:2026']?.state.state.status).toBe('uploading');
      expect(afterReset.partitions['year:2025']?.state.docFieldOverrides.selfEvaluation).toBe('2025保留');
    }
  });

  it('[P1-6] upgrades legacy proj:* and seg-cat*-general manual segmentOverrides into v2 preview & DOCX export, isolates unattributable drafts into orphanedDrafts, and preserves v2 edits across reload', async () => {
    const idb = installStatefulIdbHarness();
    const scope = 'local-offline';
    const m7Bytes = await makeMonthWorkbookBuffer({
      periodHeader: '2026年7月工作考评表',
      employeeName: '周砚秋',
      cat6Text: '（1）【传感可靠性数据库平台】完成schema设计 - 5',
      cat6Days: 5,
    });
    const m8Bytes = await makeMonthWorkbookBuffer({
      periodHeader: '2026年8月工作考评表',
      employeeName: '周砚秋',
      cat6Text: '（1）【传感可靠性数据库平台】完成接口联调 - 6',
      cat6Days: 6,
    });

    idb.seedLegacyV1(scope, {
      schemaVersion: 1,
      accountScope: scope,
      selectedYear: 2026,
      activePartitionKey: '周砚秋::2026',
      partitionsByKey: {
        '周砚秋::2026': {
          key: '周砚秋::2026',
          label: '周砚秋 · 2026 年度',
          employeeName: '周砚秋',
          year: 2026,
          isFrozen: true,
          updatedAt: 1700000000000,
          filesByMonth: {
            7: { filename: '2026_07.xlsx', buffer: m7Bytes, targetMonth: 7 },
            8: { filename: '2026_08.xlsx', buffer: m8Bytes, targetMonth: 8 },
          },
          disambiguation: {
            clusters: [
              {
                projectId: 'proj_legacy_db',
                canonicalName: '传感可靠性数据库平台',
                primaryCategoryId: 5,
                actualSpans: [
                  { spanId: 'M07#actual.cat6.i0' },
                  { spanId: 'M08#actual.cat6.i0' },
                ],
              },
            ],
            arbitrations: [],
            mergeCandidates: [],
          },
          meta: { year: 2026, employeeName: '周砚秋', department: '中心', jobTitle: '工程师' },
          selectedOptions: {},
          docFieldOverrides: { selfEvaluation: '旧版保留自评文字。' },
          segmentOverrides: {
            'proj:proj_legacy_db': {
              mode: 'custom',
              customText: '旧版手改跨月正文必须保留并进入Word导出。',
              canonicalName: '传感可靠性数据库平台',
            },
            'seg-cat5-general': {
              mode: 'custom',
              customText: '旧版第5类调整项说明。',
            },
            'seg-old-unattributable': {
              mode: 'custom',
              customText: '无法定位来源的旧版手改参考卡内容。',
              canonicalName: '其他项目',
            },
          },
        },
      },
    });

    let exportedBytes: Uint8Array | null = null;
    const realExportDocx = docxExporterMod.exportFinalizedDocx;
    vi.spyOn(docxExporterMod, 'exportFinalizedDocx').mockImplementation(async (doc) => {
      const bytes = await realExportDocx(doc);
      exportedBytes = bytes;
      return bytes;
    });
    URL.createObjectURL = vi.fn(() => 'blob:mock-docx');
    URL.revokeObjectURL = vi.fn();

    const { container, unmount } = render(<App />);
    await waitFor(() => expect(container.querySelector('table[data-grid-dxa="8666"]')).not.toBeNull());
    expect(screen.getByText(/旧版手改跨月正文必须保留并进入Word导出。/)).toBeTruthy();
    expect(screen.getByText(/旧版保留自评文字。/)).toBeTruthy();

    // Export clean DOCX and verify upgraded manual override is inside word/document.xml
    fireEvent.click(screen.getByRole('button', { name: '导出正式清稿' }));
    await waitFor(() => expect(exportedBytes).not.toBeNull());
    const zip = await JSZip.loadAsync(exportedBytes!);
    const docXml = await zip.file('word/document.xml')!.async('string');
    expect(docXml).toContain('旧版手改跨月正文必须保留并进入Word导出。');

    // Verify DB holds upgraded v2 override keys (and removed legacy raw keys) + unattributable draft in orphanedDrafts
    const loadedAfter = await loadAccountStoreV2(scope, { createIfMissing: false });
    expect(loadedAfter.status).toBe('ok');
    if (loadedAfter.status === 'ok') {
      const p26 = loadedAfter.partitions['year:2026']!;
      expect(p26.state.needsEngineRebuild).toBe(false);
      expect(p26.state.segmentOverrides['proj:proj_legacy_db']).toBeUndefined();
      expect(p26.state.segmentOverrides['seg-cat5-general']).toBeUndefined();
      expect(p26.state.segmentOverrides['seg-old-unattributable']).toBeUndefined();
      expect(
        Object.values(p26.state.segmentOverrides).some(
          (r) => r.role === 'category_adjustment' && r.categoryId === 5 && r.customText === '旧版第5类调整项说明。',
        ),
      ).toBe(true);
      expect(
        p26.state.orphanedDrafts.some((o) => o.customText.includes('无法定位来源的旧版手改参考卡内容。')),
      ).toBe(true);
    }

    // Remount -> idempotent! Upgraded manual text still visible and revision unchanged
    const revBeforeRemount = loadedAfter.status === 'ok' ? loadedAfter.partitions['year:2026']!.state.revision : -1;
    unmount();
    const remount = render(<App />);
    await waitFor(() => expect(remount.container.querySelector('table[data-grid-dxa="8666"]')).not.toBeNull());
    expect(screen.getByText(/旧版手改跨月正文必须保留并进入Word导出。/)).toBeTruthy();
    const loadedAfterRemount = await loadAccountStoreV2(scope, { createIfMissing: false });
    if (loadedAfterRemount.status === 'ok') {
      expect(loadedAfterRemount.partitions['year:2026']?.state.revision).toBe(revBeforeRemount);
    }
  });

  it('[Batch 2 Review Fix] keeps an unlocked uploading legacy partition with leftover segmentOverrides in uploading state instead of trapping it in recoveryRequired', async () => {
    const idb = installStatefulIdbHarness();
    const scope = 'local-offline';
    idb.seedLegacyV1(scope, {
      schemaVersion: 1,
      accountScope: scope,
      selectedYear: 2026,
      activePartitionKey: '林远航::2026',
      partitionsByKey: {
        '林远航::2026': {
          key: '林远航::2026',
          label: '林远航 · 2026 年度',
          employeeName: '林远航',
          year: 2026,
          isFrozen: false,
          updatedAt: 1700000000000,
          filesByMonth: {},
          seedReports: [],
          meta: { year: 2026, employeeName: '林远航', department: '中心', jobTitle: '工程师' },
          selectedOptions: {},
          docFieldOverrides: {},
          segmentOverrides: {
            'proj:legacy_draft': {
              mode: 'custom',
              customText: '未锁定草稿中的旧覆盖',
              canonicalName: '草稿项目',
            },
          },
        },
      },
    });

    render(<App />);
    await waitFor(() => expect(screen.getByRole('button', { name: /快速模式/ })).toBeTruthy());
    expect(screen.queryByText(/错误：当前年度需要恢复/)).toBeNull();

    const loaded = await loadAccountStoreV2(scope, { createIfMissing: false });
    expect(loaded.status).toBe('ok');
    if (loaded.status === 'ok') {
      expect(loaded.partitions['year:2026']?.state.state).toEqual({ status: 'uploading' });
      expect(loaded.meta.migrationByYear['year:2026']).toBe('migrated');
    }
  });
});
