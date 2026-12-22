// @vitest-environment happy-dom
import React from 'react';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { cleanup, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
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
    const { container } = render(
      <LandingCalendarUpload selectedYear={2026} onUploadFiles={onUploadFiles} onConfirmLock={() => true} />,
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

  it('[P2-1] Quick Mode Step 3 reverts an already-applied merge candidate when unchecked and proceeding forward (even if all unchecked)', async () => {
    installIdb();
    const f1 = await makeWorkbookFile({
      filename: '2026年1月_林远航.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '林远航',
      cat1Text: '（1）【传感可靠性平台】完成需求定义 - 5',
      days: 5,
    });
    const f2 = await makeWorkbookFile({
      filename: '2026年2月_林远航.xlsx',
      periodHeader: '2026年2月工作考评表',
      employeeName: '林远航',
      cat1Text: '（1）【传感可靠性平】完成架构评审 - 6',
      days: 6,
    });

    const { container } = render(<App />);
    await waitFor(() => expect(screen.getByRole('button', { name: /快速模式/ })).toBeTruthy());
    fireEvent.change(container.querySelector('input[type="file"][multiple]')!, { target: { files: [f1, f2] } });
    await waitFor(() => expect(screen.getByText(/已传 2 个月，共 11 天/)).toBeTruthy());

    fireEvent.click(screen.getByRole('button', { name: /快速模式/ }));
    fireEvent.click(screen.getByRole('button', { name: /确认锁定并进入快速模式/ }));
    await waitFor(() => expect(screen.getByRole('button', { name: /下一步/ })).toBeTruthy());

    // Step 2 -> Step 3
    fireEvent.click(screen.getByRole('button', { name: /下一步/ }));
    await waitFor(() => expect(screen.getAllByRole('checkbox').length).toBeGreaterThanOrEqual(1));

    // Check candidate, go Step 3 -> Step 4 (applies merge)
    const box = screen.getAllByRole('checkbox')[0];
    if (box.getAttribute('aria-checked') !== 'true') {
      fireEvent.click(box);
    }
    fireEvent.click(screen.getByRole('button', { name: /下一步/ }));
    await waitFor(() => expect(screen.getByText(/点选标志性成果/)).toBeTruthy());
    // Merged -> only 1 flagship candidate!
    const mergedCountText = screen.getByText(/需选 1–1 项|已选 .*（需选 1/);
    expect(mergedCountText).toBeTruthy();

    // Go back Step 4 -> Step 3, uncheck ALL, advance Step 3 -> Step 4 (MUST revert back to 2 separate projects!)
    fireEvent.click(screen.getByRole('button', { name: /上一步/ }));
    await waitFor(() => expect(screen.getAllByRole('checkbox').length).toBeGreaterThanOrEqual(1));
    const boxAgain = screen.getAllByRole('checkbox')[0];
    expect(boxAgain.getAttribute('aria-checked')).toBe('true');
    fireEvent.click(boxAgain);
    expect(boxAgain.getAttribute('aria-checked')).toBe('false');

    fireEvent.click(screen.getByRole('button', { name: /下一步/ }));
    await waitFor(() => expect(screen.getByText(/点选标志性成果/)).toBeTruthy());
    // Reverted -> 2 separate flagship candidates!
    expect(screen.getByText(/需选 2–2 项/)).toBeTruthy();

    // Returning Step 4 -> Step 3 -> Step 4 MUST keep the unchecked candidate unchecked and NOT silently re-adopt it!
    fireEvent.click(screen.getByRole('button', { name: /上一步/ }));
    await waitFor(() => expect(screen.getAllByRole('checkbox').length).toBeGreaterThanOrEqual(1));
    expect(screen.getAllByRole('checkbox')[0].getAttribute('aria-checked')).toBe('false');
    fireEvent.click(screen.getByRole('button', { name: /下一步/ }));
    await waitFor(() => expect(screen.getByText(/点选标志性成果/)).toBeTruthy());
    expect(screen.getByText(/需选 2–2 项/)).toBeTruthy();
  });

  it('[P2-2] Advanced Mode Step 2 allows explicitly re-adopting a rejected merge candidate', async () => {
    installIdb();
    const f1 = await makeWorkbookFile({
      filename: '2026年1月_林远航.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '林远航',
      cat1Text: '（1）【传感可靠性平台】完成需求定义 - 5',
      days: 5,
    });
    const f2 = await makeWorkbookFile({
      filename: '2026年2月_林远航.xlsx',
      periodHeader: '2026年2月工作考评表',
      employeeName: '林远航',
      cat1Text: '（1）【传感可靠性平】完成架构评审 - 6',
      days: 6,
    });

    const { container } = render(<App />);
    await waitFor(() => expect(screen.getByRole('button', { name: /高级模式/ })).toBeTruthy());
    fireEvent.change(container.querySelector('input[type="file"][multiple]')!, { target: { files: [f1, f2] } });
    await waitFor(() => expect(screen.getByText(/已传 2 个月，共 11 天/)).toBeTruthy());

    fireEvent.click(screen.getByRole('button', { name: /高级模式/ }));
    fireEvent.click(screen.getByRole('button', { name: /确认锁定并进入高级模式/ }));
    await waitFor(() => expect(screen.getByRole('button', { name: '拒绝' })).toBeTruthy());

    fireEvent.click(screen.getByRole('button', { name: '拒绝' }));
    await waitFor(() => expect(screen.getByRole('button', { name: '采纳' })).toBeTruthy());

    fireEvent.click(screen.getByRole('button', { name: '采纳' }));
    await waitFor(() => expect(screen.getByRole('button', { name: '撤回合并' })).toBeTruthy());
  });

  it('[P2-4 & P2-5] guards top-bar step switch and top-bar export when draft is dirty, and exports the freshly confirmed text on the very first click', async () => {
    installIdb();
    const f1 = await makeWorkbookFile({
      filename: '2026年1月_林远航.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '林远航',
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
    URL.createObjectURL = vi.fn(() => 'blob:mock-p25-docx');
    URL.revokeObjectURL = vi.fn();

    const { container } = render(<App />);
    await waitFor(() => expect(screen.getByRole('button', { name: /高级模式/ })).toBeTruthy());
    fireEvent.change(container.querySelector('input[type="file"][multiple]')!, { target: { files: [f1] } });
    await waitFor(() => expect(screen.getByText(/已传 1 个月，共 10 天/)).toBeTruthy());

    fireEvent.click(screen.getByRole('button', { name: /高级模式/ }));
    fireEvent.click(screen.getByRole('button', { name: /确认锁定并进入高级模式/ }));
    await waitFor(() => expect(screen.getByRole('button', { name: /生成 Word 初稿/ })).toBeTruthy());
    fireEvent.click(screen.getByRole('button', { name: /生成 Word 初稿/ }));
    await waitFor(() => expect(container.querySelector('table[data-grid-dxa="8666"]')).not.toBeNull());

    // Edit active segment textarea without confirming -> dirty!
    const editor = container.querySelector('textarea') as HTMLTextAreaElement;
    expect(editor).not.toBeNull();
    fireEvent.change(editor, { target: { value: '首导必须包含的最新手改正文。' } });

    // P2-4: Clicking top-bar Step 2 MUST NOT jump immediately; shows inline guard!
    fireEvent.click(screen.getByRole('button', { name: /合拆核对/ }));
    await waitFor(() => expect(screen.getByRole('button', { name: /继续编辑/ })).toBeTruthy());
    expect(container.querySelector('table[data-grid-dxa="8666"]')).not.toBeNull();
    fireEvent.click(screen.getByRole('button', { name: /继续编辑/ }));

    // P2-4 & P2-5: Clicking top-bar '导出正式清稿' intercepts dirty draft -> click confirm -> FIRST export succeeds with new text!
    fireEvent.click(screen.getByRole('button', { name: '导出正式清稿' }));
    await waitFor(() => expect(screen.getByRole('button', { name: /继续编辑/ })).toBeTruthy());
    const guardBar = screen.getByRole('button', { name: /继续编辑/ }).closest('[role="alert"]') ?? document.body;
    fireEvent.click(within(guardBar as HTMLElement).getByRole('button', { name: '确认修改' }));

    await waitFor(() => expect(exportedBytes).not.toBeNull());
    const zip = await JSZip.loadAsync(exportedBytes!);
    const xml = await zip.file('word/document.xml')!.async('string');
    expect(xml).toContain('首导必须包含的最新手改正文。');
    expect(screen.queryByText(/错误：存在尚未提交/)).toBeNull();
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
