// @vitest-environment happy-dom
import React from 'react';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { act, cleanup, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { LandingCalendarUpload } from '../src/ui/LandingCalendarUpload';
import { getHighConfidenceQuickCandidateIds } from '../src/state/workbenchHelpers';
import * as docxExporterMod from '../src/exporters/docxExporter';
import { App } from '../src/App';

const ORIG_IDB = Object.getOwnPropertyDescriptor(globalThis, 'indexedDB');
const ORIG_CREATE_OBJ_URL = URL.createObjectURL;
const ORIG_REVOKE_OBJ_URL = URL.revokeObjectURL;

function installIdb() {
  const dbs = new Map<
    string,
    { version: number; stores: Map<string, { keyPath: string; data: Map<string, unknown> }> }
  >();
  const makeReq = <T,>(fn: () => T) => {
    const req: { result?: T; error: Error | null; onsuccess: ((e: Event) => void) | null; onerror: ((e: Event) => void) | null } = {
      error: null,
      onsuccess: null,
      onerror: null,
    };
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
  Object.defineProperty(globalThis, 'indexedDB', {
    configurable: true,
    writable: true,
    value: {
      open(name: string, version?: number) {
        const req: {
          result?: unknown;
          error: Error | null;
          transaction: { abort: () => void } | null;
          onupgradeneeded: ((e: Event) => void) | null;
          onsuccess: ((e: Event) => void) | null;
          onerror: ((e: Event) => void) | null;
          onblocked: ((e: Event) => void) | null;
        } = { error: null, transaction: null, onupgradeneeded: null, onsuccess: null, onerror: null, onblocked: null };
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
            onversionchange: null,
            objectStoreNames: {
              get length() { return backing!.stores.size; },
              contains: (n: string) => backing!.stores.has(n),
              item: (i: number) => Array.from(backing!.stores.keys())[i] ?? null,
              [Symbol.iterator]: function* () { yield* backing!.stores.keys(); },
            },
            createObjectStore(n: string, opts?: { keyPath?: string }) {
              backing!.stores.set(n, { keyPath: opts?.keyPath ?? 'id', data: new Map() });
              return { name: n };
            },
            deleteObjectStore(n: string) { backing!.stores.delete(n); },
            close() {},
            transaction() {
              let pending = 0;
              let done = false;
              const tryComplete = () => {
                if (!done && pending === 0) {
                  done = true;
                  queueMicrotask(() => tx.oncomplete?.(new Event('complete')));
                }
              };
              const tx: { error: Error | null; oncomplete: ((e: Event) => void) | null; onerror: ((e: Event) => void) | null; onabort: ((e: Event) => void) | null; abort: () => void; objectStore: (n: string) => unknown } = {
                error: null, oncomplete: null, onerror: null, onabort: null,
                abort() { done = true; queueMicrotask(() => tx.onabort?.(new Event('abort'))); },
                objectStore(n: string) {
                  const st = backing!.stores.get(n);
                  if (!st) throw new Error(`Missing ${n}`);
                  const wrap = <T,>(fn: () => T) => {
                    pending += 1;
                    const r = makeReq(fn);
                    queueMicrotask(() => queueMicrotask(() => { pending -= 1; tryComplete(); }));
                    return r;
                  };
                  return {
                    get: (k: string) => wrap(() => st.data.get(k)),
                    getAll: () => wrap(() => Array.from(st.data.values())),
                    getAllKeys: () => wrap(() => Array.from(st.data.keys())),
                    put: (val: Record<string, unknown>, k?: string) => wrap(() => { const key = k ?? String(val[st.keyPath]); st.data.set(key, structuredClone(val)); return key; }),
                    delete: (k: string) => wrap(() => { st.data.delete(k); }),
                    clear: () => wrap(() => { st.data.clear(); }),
                  };
                },
              };
              return tx;
            },
          };
          req.result = db;
          if (needsUpgrade) {
            req.transaction = { abort: () => {} };
            req.onupgradeneeded?.(new Event('upgradeneeded'));
            req.transaction = null;
          }
          req.onsuccess?.(new Event('success'));
        });
        return req;
      },
      deleteDatabase(name: string) { return makeReq(() => { dbs.delete(name); }); },
    },
  });
}

async function makeWorkbookFile(params: {
  filename: string;
  periodHeader: string;
  employeeName: string;
  cat1Text: string;
  days: number;
}): Promise<File> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('月度总结');
  ws.getCell('A1').value = params.periodHeader;
  ws.getCell('A2').value = `姓名：${params.employeeName}`;
  for (let c = 1; c <= 8; c += 1) {
    const r = 2 + c;
    ws.getCell(`A${r}`).value = `${c}. 分类${c}`;
    ws.getCell(`B${r}`).value = c === 1 ? params.cat1Text : '';
    ws.getCell(`C${r}`).value = c === 1 ? params.days : 0;
  }
  ws.getCell('A11').value = '合计';
  ws.getCell('C11').value = params.days;
  const buf = await wb.xlsx.writeBuffer();
  return new File([new Uint8Array(buf as ArrayBuffer)], params.filename, {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

afterEach(() => {
  cleanup();
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  URL.createObjectURL = ORIG_CREATE_OBJ_URL;
  URL.revokeObjectURL = ORIG_REVOKE_OBJ_URL;
  if (ORIG_IDB) Object.defineProperty(globalThis, 'indexedDB', ORIG_IDB);
  window.sessionStorage.clear();
  window.history.replaceState({}, '', '/');
});

describe('Batch 3 PR #4 Workbench Interaction & Boundary Fixes (P2-1, P2-2, P2-4, P2-5, P2-8)', () => {
  it('[P2-8] restricts file inputs to .xlsx and gives clear legacy .xls conversion guidance instead of claiming support', async () => {
    const onUploadFiles = vi.fn();
    // 旧预期：双模式 LandingCalendarUpload 传 selectedYear + onConfirmLock。
    // 新预期（2026 B1）：仅 2026 单流，传手填署名与 onGoToOrganize / onGoToPreview。
    const { container } = render(
      <LandingCalendarUpload
        employeeName="测试员"
        department=""
        onChangeEmployeeName={vi.fn()}
        onChangeDepartment={vi.fn()}
        onUploadFiles={onUploadFiles}
        onGoToOrganize={vi.fn()}
        onGoToPreview={vi.fn()}
      />,
    );
    const inputs = Array.from(container.querySelectorAll('input[type="file"]')) as HTMLInputElement[];
    expect(inputs.length).toBe(2);
    for (const inp of inputs) {
      expect(inp.accept).toBe('.xlsx');
    }
    expect(screen.queryByText(/\.xls\b(?!x)/)).toBeNull();

    const legacyXls = new File([new Uint8Array([0xd0, 0xcf, 0x11, 0xe0])], '旧月报.xls', {
      type: 'application/vnd.ms-excel',
    });
    fireEvent.change(inputs[0], { target: { files: [legacyXls] } });
    await waitFor(() => expect(screen.getByText(/错误：.*旧版 \.xls 格式.*另存为 \.xlsx/)).toBeTruthy());
    expect(onUploadFiles).not.toHaveBeenCalled();
  });

  it('[P2-1/P2-2/P2-4/P2-5 (2026 B1)] uses unified single-flow 2026 upload -> optional organize -> preview & download Word with manual signature', async () => {
    // 旧预期：快速模式 5 步向导候选预选、高级模式采纳/拒绝推荐及 Step 3 网页编辑脏草稿拦截。
    // 新预期（2026 B1 T01/T04）：已移除快速/高级双模式锁定，统一首屏手填姓名 -> 可跳过整理直接预览并下载 Word，
    //         且导出 DOCX 封面仅写入首屏手填姓名（部门留空时不回填默认部门/职称）。
    const f1 = await makeWorkbookFile({
      filename: '2026年1月_表内姓名.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '表内姓名',
      cat1Text: '（1）【传感平台】原始一月正文 - 10',
      days: 10,
    });
    let exportedBytes: Uint8Array | null = null;
    const realExportDocx = docxExporterMod.exportFinalizedDocx;
    vi.spyOn(docxExporterMod, 'exportFinalizedDocx').mockImplementation(async (doc) => {
      const bytes = await realExportDocx(doc);
      exportedBytes = bytes;
      return bytes;
    });
    URL.createObjectURL = vi.fn(() => 'blob:mock-2026-b1-docx');
    URL.revokeObjectURL = vi.fn();

    const { container } = render(<App />);
    await waitFor(() => expect(screen.getByLabelText('姓名')).toBeTruthy());
    expect(screen.queryByRole('button', { name: /快速模式/ })).toBeNull();
    expect(screen.queryByRole('button', { name: /高级模式/ })).toBeNull();

    fireEvent.change(container.querySelector('input[type="file"][multiple]')!, { target: { files: [f1] } });
    await waitFor(() => expect(screen.getByText(/1 \/ 12 月/)).toBeTruthy());
    fireEvent.change(screen.getByLabelText('姓名'), { target: { value: '赵导出' } });

    await act(async () => {
      fireEvent.click(screen.getByRole('button', { name: /直接生成年度总结/ }));
    });
    await act(async () => {
      fireEvent.click(screen.getByRole('button', { name: '确定直接生成' }));
    });
    await waitFor(() => expect(container.querySelector('table[data-grid-dxa="8666"]')).not.toBeNull());
    fireEvent.click(screen.getByRole('button', { name: /导出总结/ }));
    fireEvent.click(screen.getByRole('button', { name: '开始下载' }));

    await waitFor(() => expect(exportedBytes).not.toBeNull());
    const zip = await JSZip.loadAsync(exportedBytes!);
    const xml = await zip.file('word/document.xml')!.async('string');
    expect(xml).toContain('赵导出');
    expect(xml).not.toContain('表内姓名');
    expect(xml).not.toContain('传感与仪器中心');
    expect(xml).not.toContain('工程师');
  });

  it('[P2-1 Review Fix] excludes rejectedCandidateIds from Quick Mode high-confidence prechecks so unchecked items never re-check on revisit', () => {
    const disambig = {
      clusters: [],
      arbitrations: [],
      discardedSpanIds: [],
      mergeCandidates: [
        {
          candidateId: 'cand-hc-1',
          entityIds: ['e1', 'e2'],
          memberSpanIds: ['s1', 's2'],
          planBridgeSpanIds: [],
          leftLabel: '传感平台',
          rightLabel: '26传感平台',
          recommendedCanonicalName: '26传感平台',
          recommendedCategoryId: 1 as const,
          observedCategories: [1 as const],
          confidence: 0.95,
          matchKinds: ['year_anchor_completion' as const],
          highConfidencePrecheck: true,
          isAmbiguousCompetingAnchor: false,
          competingCandidateIds: [],
          conflictReasons: [],
          rationale: '唯一年份锚点',
          evidenceQuotes: [],
        },
      ],
    };
    expect(getHighConfidenceQuickCandidateIds(disambig)).toEqual(['cand-hc-1']);
    expect(getHighConfidenceQuickCandidateIds(disambig, ['cand-hc-1'])).toEqual([]);
  });
});
