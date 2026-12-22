// @vitest-environment happy-dom
import React from 'react';
import ExcelJS from 'exceljs';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { cleanup, fireEvent, render, screen, waitFor, act } from '@testing-library/react';
import type { ITEICategoryId } from '../src/core/contract';
import {
  commitYearPartitionCas,
  computeBufferContentHash,
  loadYearPartitionV2,
  type AccountSyncEvent,
} from '../src/core/accountStore';
import * as ingestMod from '../src/core/ingest';
import { inspectMonthlyUploadBatch, assembleIngestionBundleFromReports } from '../src/core/ingest';
import { LandingCalendarUpload } from '../src/ui/LandingCalendarUpload';
import { App, sanitizeSameOriginAuthPath } from '../src/App';

const ORIGINAL_INDEXED_DB = globalThis.indexedDB;

function installInMemoryIdbV2() {
  const dbs = new Map<string, { version: number; stores: Map<string, { keyPath: string; data: Map<string, unknown> }> }>();
  const deleteCalls: string[] = [];
  const openCalls: string[] = [];

  const makeReq = <T,>(fn: () => T) => {
    const req: { result?: T; error: Error | null; onsuccess: ((ev: Event) => void) | null; onerror: ((ev: Event) => void) | null } = {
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

  const factory = {
    open(name: string, version?: number) {
      openCalls.push(name);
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
            get length() { return backing!.stores.size; },
            contains: (n: string) => backing!.stores.has(n),
            item: (i: number) => Array.from(backing!.stores.keys())[i] ?? null,
            [Symbol.iterator]: function* () { yield* backing!.stores.keys(); },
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
            let txCompleted = false;
            const tryComplete = () => {
              if (txCompleted) return;
              if (pending === 0) {
                txCompleted = true;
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
                txCompleted = true;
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
            // 确保只读空事务或无 op 也能正常完成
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
    deleteDatabase(name: string) {
      deleteCalls.push(name);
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

  return { dbs, openCalls, deleteCalls };
}

function installHubBroadcastChannel() {
  const origDesc = Object.getOwnPropertyDescriptor(globalThis, 'BroadcastChannel');
  const peers = new Set<{ onmessage: ((ev: MessageEvent) => void) | null }>();
  class HubBC {
    onmessage: ((ev: MessageEvent) => void) | null = null;
    constructor(_name: string) {
      peers.add(this);
    }
    postMessage(data: unknown) {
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
  return () => {
    if (origDesc) {
      Object.defineProperty(globalThis, 'BroadcastChannel', origDesc);
    } else {
      delete (globalThis as Record<string, unknown>).BroadcastChannel;
    }
  };
}

afterEach(() => {
  cleanup();
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  Object.defineProperty(globalThis, 'indexedDB', {
    configurable: true,
    writable: true,
    value: ORIGINAL_INDEXED_DB,
  });
  try {
    window.sessionStorage.clear();
    window.history.replaceState({}, '', '/');
  } catch {
    // ignore storage cleanup errors
  }
});

async function makeCustomWorkbookFile(params: {
  filename: string;
  periodHeader: string;
  employeeName: string;
  entries: Partial<Record<ITEICategoryId, { content: string; days: number }>>;
}): Promise<File> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('月度总结');
  ws.getCell('A1').value = params.periodHeader;
  ws.getCell('A2').value = `姓名：${params.employeeName}`;
  let sum = 0;
  for (let cat = 1; cat <= 8; cat += 1) {
    const row = 2 + cat;
    ws.getCell(`A${row}`).value = `${cat}. 分类${cat}`;
    const entry = params.entries[cat as ITEICategoryId];
    if (entry) {
      ws.getCell(`B${row}`).value = entry.content;
      ws.getCell(`C${row}`).value = entry.days;
      sum += entry.days;
    } else {
      ws.getCell(`B${row}`).value = '';
      ws.getCell(`C${row}`).value = 0;
    }
  }
  ws.getCell('A11').value = '合计';
  ws.getCell('C11').value = sum;
  const buf = await wb.xlsx.writeBuffer();
  return new File([new Uint8Array(buf as ArrayBuffer)], params.filename, {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

describe('Interactive Dual-Mode Workbench Flows (§7.2 Migrated Regressions)', () => {
  it('[Audit2 P2-9] allows trusted https://nav.sensor-cloud.org origin in sanitizeSameOriginAuthPath while rejecting untrusted external origins', () => {
    expect(sanitizeSameOriginAuthPath('https://nav.sensor-cloud.org/sign-in', '/sign-in')).toBe(
      'https://nav.sensor-cloud.org/sign-in',
    );
    expect(sanitizeSameOriginAuthPath('https://nav.sensor-cloud.org/logout', '/logout')).toBe(
      'https://nav.sensor-cloud.org/logout',
    );
    expect(sanitizeSameOriginAuthPath('/auth/sign-in?next=%2Fannual', '/sign-in')).toBe(
      '/auth/sign-in?next=%2Fannual',
    );
    expect(sanitizeSameOriginAuthPath('https://evil.example/phish', '/sign-in')).toBe('/sign-in');
    expect(sanitizeSameOriginAuthPath('http://nav.sensor-cloud.org/sign-in', '/sign-in')).toBe('/sign-in');
    expect(sanitizeSameOriginAuthPath('//evil.example/out', '/logout')).toBe('/logout');
    expect(sanitizeSameOriginAuthPath('javascript:alert(1)', '/sign-in')).toBe('/sign-in');
    expect(sanitizeSameOriginAuthPath('https://nav.sensor-cloud.org/sign-in\\evil', '/sign-in')).toBe('/sign-in');
  });

  it('[S06 / §7.2] enforces Fail-Closed auth gate on /annual/ subpath for 401, 403, 503 (+ retry unlock), network rejection & HTTP 200 missing viewer without opening IndexedDB', async () => {
    window.history.replaceState({}, '', '/annual/');
    const idb = installInMemoryIdbV2();
    const navSpy = vi.fn();

    // 401 -> login gate, zero DB open, sanitizes unsafe loginUrl
    vi.stubGlobal(
      'fetch',
      vi.fn(async () => new Response(JSON.stringify({ loginUrl: 'https://evil.example/phish' }), { status: 401 })),
    );
    const v1 = render(<App onNavigateToUrl={navSpy} />);
    await waitFor(() => expect(screen.getByText(/需要完成统一认证登录/)).toBeTruthy());
    expect(idb.openCalls).toEqual([]);
    expect(screen.queryByLabelText('切换汇总年度')).toBeNull();
    fireEvent.click(screen.getByRole('button', { name: '前往统一登录' }));
    expect(navSpy).toHaveBeenCalledWith('/sign-in');
    v1.unmount();

    // 403 -> stays gated, zero DB open
    vi.stubGlobal('fetch', vi.fn(async () => new Response('{}', { status: 403 })));
    const v2 = render(<App onNavigateToUrl={navSpy} />);
    await waitFor(() => expect(screen.getByText(/错误：/)).toBeTruthy());
    expect(idb.openCalls).toEqual([]);
    v2.unmount();

    // network rejection -> stays gated
    vi.stubGlobal('fetch', vi.fn(async () => { throw new TypeError('network down'); }));
    const v3 = render(<App onNavigateToUrl={navSpy} />);
    await waitFor(() => expect(screen.getByText(/认证服务暂时不可用/)).toBeTruthy());
    expect(idb.openCalls).toEqual([]);
    v3.unmount();

    // 503 -> retry unlocks after recovery
    let count = 0;
    vi.stubGlobal(
      'fetch',
      vi.fn(async () => {
        count += 1;
        if (count === 1) return new Response('unavailable', { status: 503 });
        return new Response(
          JSON.stringify({ viewer: { authenticated: true, subject: 'u-1', name: '林远航', role: 'user' } }),
          { status: 200, headers: { 'content-type': 'application/json' } },
        );
      }),
    );
    const v4 = render(<App onNavigateToUrl={navSpy} />);
    await waitFor(() => expect(screen.getByText(/认证服务暂时不可用/)).toBeTruthy());
    expect(idb.openCalls).toEqual([]);
    fireEvent.click(screen.getByRole('button', { name: '重新验证' }));
    await waitFor(() => expect(screen.getByLabelText('当前已登录账号').textContent).toBe('林远航'));
    v4.unmount();

    // HTTP 200 missing viewer -> stays locked
    vi.stubGlobal('fetch', vi.fn(async () => new Response(JSON.stringify({ ok: true }), { status: 200 })));
    const v5 = render(<App onNavigateToUrl={navSpy} />);
    await waitFor(() => expect(screen.getByText(/错误：/)).toBeTruthy());
    v5.unmount();
  });

  it('[S08 / §7.2] executes logout lock: clears identity, calls deleteDatabase, POSTs /api/annual/logout, navigates to /logout, and ignores visibilitychange auto-probe', async () => {
    window.history.replaceState({}, '', '/annual/');
    const idb = installInMemoryIdbV2();
    const navSpy = vi.fn();
    let healthCalls = 0;
    const fetchMock = vi.fn(async (input: RequestInfo | URL) => {
      const url = String(input);
      if (url.includes('/api/annual/health')) {
        healthCalls += 1;
        return new Response(
          JSON.stringify({ viewer: { authenticated: true, subject: 'lin@itei.cn', name: '林远航', role: 'user' } }),
          { status: 200, headers: { 'content-type': 'application/json' } },
        );
      }
      if (url.includes('/api/annual/logout')) {
        return new Response(JSON.stringify({ logoutUrl: '/logout' }), { status: 200 });
      }
      return new Response('{}', { status: 404 });
    });
    vi.stubGlobal('fetch', fetchMock);

    render(<App onNavigateToUrl={navSpy} />);
    await waitFor(() => expect(screen.getByLabelText('当前已登录账号').textContent).toBe('林远航'));
    const beforeVisibility = healthCalls;

    fireEvent.click(screen.getByRole('button', { name: '退出登录' }));
    await waitFor(() => expect(navSpy).toHaveBeenCalledWith('/logout'));
    expect(fetchMock.mock.calls.some((c) => String(c[0]).includes('/api/annual/logout'))).toBe(true);
    expect(idb.deleteCalls.length).toBeGreaterThanOrEqual(1);
    expect(screen.queryByRole('button', { name: /快速模式/ })).toBeNull();

    // 登出后 visibilitychange 不得自动重新探测解锁
    document.dispatchEvent(new Event('visibilitychange'));
    await new Promise((r) => setTimeout(r, 30));
    expect(healthCalls).toBe(beforeVisibility);
  });

  it('[U01–U03 / S01 / §7.2] persists uploads across year switch, handles dup/conflict/cross-year isolation, locks advanced inline (zero modal), and resets ONLY current year', async () => {
    installInMemoryIdbV2();
    const fileJan = await makeCustomWorkbookFile({
      filename: '2026年1月_林远航.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '林远航',
      entries: { 1: { content: '【传感测试项目】完成方案设计 - 10', days: 10 } },
    });
    const fileJanDup = new File([await fileJan.arrayBuffer()], '复制版_1月.xlsx', { type: fileJan.type });
    const fileJanConflict = await makeCustomWorkbookFile({
      filename: '2026年1月_林远航_修订.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '林远航',
      entries: { 1: { content: '【传感测试项目】完成修订方案 - 15', days: 15 } },
    });
    const fileWrongYear = await makeCustomWorkbookFile({
      filename: '2025年1月_林远航.xlsx',
      periodHeader: '2025年1月工作考评表',
      employeeName: '林远航',
      entries: { 1: { content: '【历史项目】去年任务 - 5', days: 5 } },
    });

    const { container } = render(<App />);
    await waitFor(() => expect(screen.getByRole('button', { name: /高级模式/ })).toBeTruthy());
    const batchInput = container.querySelector('input[type="file"][multiple]') as HTMLInputElement;

    fireEvent.change(batchInput, { target: { files: [fileJan] } });
    await waitFor(() => expect(screen.getByText(/已传 1 个月，共 10 天/)).toBeTruthy());

    // 重复字节去重 + 跨年隔离均内联可见
    fireEvent.change(batchInput, { target: { files: [fileJanDup, fileWrongYear] } });
    await waitFor(() => expect(screen.getByText(/已自动去重/)).toBeTruthy());
    expect(screen.getByText(/跨年已隔离/)).toBeTruthy();

    // 同月异哈希内联冲突确认 -> 替换为新文件 (15 天)
    fireEvent.change(batchInput, { target: { files: [fileJanConflict] } });
    await waitFor(() => expect(screen.getByRole('button', { name: /替换为新文件/ })).toBeTruthy());
    fireEvent.click(screen.getByRole('button', { name: /替换为新文件/ }));
    await waitFor(() => expect(screen.getByText(/已传 1 个月，共 15 天/)).toBeTruthy());

    // 切到 2025 再切回 2026：上传态 15 天必须持久化保留！
    fireEvent.change(screen.getByLabelText('切换汇总年度'), { target: { value: '2025' } });
    await waitFor(() => expect(screen.queryByText(/已传 1 个月，共 15 天/)).toBeNull());
    fireEvent.change(screen.getByLabelText('切换汇总年度'), { target: { value: '2026' } });
    await waitFor(() => expect(screen.getByText(/已传 1 个月，共 15 天/)).toBeTruthy());

    // 选择高级模式 -> 锁定确认必须为内联区域（非 role="dialog" 模态框！）
    fireEvent.click(screen.getByRole('button', { name: /高级模式/ }));
    expect(screen.queryByRole('dialog')).toBeNull();
    fireEvent.click(screen.getByRole('button', { name: /确认锁定并进入高级模式/ }));
    await waitFor(() => expect(screen.getByRole('button', { name: /生成 Word 初稿/ })).toBeTruthy());
    expect(screen.queryByRole('button', { name: /快速模式/ })).toBeNull();
    expect(container.querySelector('input[type="file"]')).toBeNull();

    // 高级模式顶部只有 1 个重新开始按钮（无重复按钮）
    expect(screen.getAllByRole('button', { name: '重新开始' }).length).toBe(1);

    // 推进至 ③ Word 定稿 -> ④ PPT 生成
    fireEvent.click(screen.getByRole('button', { name: /生成 Word 初稿/ }));
    await waitFor(() => expect(container.querySelector('table[data-grid-dxa="8666"]')).not.toBeNull());
    fireEvent.click(screen.getByRole('button', { name: /确认定稿并生成 PPT/ }));
    await waitFor(() => expect(screen.getByRole('button', { name: /打包双件套/ })).toBeTruthy());

    // 重新开始仅清空当前年度回到 uploading
    fireEvent.click(screen.getByRole('button', { name: '重新开始' }));
    fireEvent.click(screen.getByRole('button', { name: '确认清空当前年度' }));
    await waitFor(() => expect(screen.getByRole('button', { name: /快速模式/ })).toBeTruthy());
  });

  it('[P1-2] disables year switch while reading upload bytes and discards stale reads if fence invalidated before read resolves', async () => {
    installInMemoryIdbV2();
    const baseFile = await makeCustomWorkbookFile({
      filename: '2026年1月_林远航.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '林远航',
      entries: { 1: { content: '【传感测试】异步读取用例 - 6', days: 6 } },
    });
    const rawBytes = await baseFile.arrayBuffer();
    let resolveRead!: (buf: ArrayBuffer) => void;
    const deferredFile = new File([rawBytes], baseFile.name, { type: baseFile.type });
    Object.defineProperty(deferredFile, 'arrayBuffer', {
      value: () =>
        new Promise<ArrayBuffer>((res) => {
          resolveRead = res;
        }),
    });

    // 1. In <App />, year selector MUST be disabled while file bytes are being read asynchronously
    const { container, unmount } = render(<App />);
    await waitFor(() => expect(screen.getByRole('button', { name: /高级模式/ })).toBeTruthy());
    const yearSelect = screen.getByLabelText('切换汇总年度') as HTMLSelectElement;
    expect(yearSelect.disabled).toBe(false);
    const batchInput = container.querySelector('input[type="file"][multiple]') as HTMLInputElement;
    fireEvent.change(batchInput, { target: { files: [deferredFile] } });
    await waitFor(() => expect((screen.getByLabelText('切换汇总年度') as HTMLSelectElement).disabled).toBe(true));
    resolveRead(rawBytes);
    await waitFor(() => expect(screen.getByText(/已传 1 个月，共 6 天/)).toBeTruthy());
    expect((screen.getByLabelText('切换汇总年度') as HTMLSelectElement).disabled).toBe(false);
    unmount();

    // 2. Directly on LandingCalendarUpload: fence captured synchronously before readFileBytes prevents stale callback after invalidation
    let fenceValid = true;
    const onUploadFiles = vi.fn();
    let resolveDirectRead!: (buf: ArrayBuffer) => void;
    const directFile = new File([rawBytes], baseFile.name, { type: baseFile.type });
    Object.defineProperty(directFile, 'arrayBuffer', {
      value: () =>
        new Promise<ArrayBuffer>((res) => {
          resolveDirectRead = res;
        }),
    });
    const onCaptureUploadFence = vi.fn(() => ({
      snapshot: {
        sessionToken: 1,
        accountScope: 'local-offline',
        dbInstanceId: 'db-1',
        yearKey: 'year:2026' as const,
        sessionEpoch: 0,
        workspaceEpoch: 1,
      },
      signal: new AbortController().signal,
      isValid: () => fenceValid,
    }));

    const view = render(
      <LandingCalendarUpload
        selectedYear={2026}
        onUploadFiles={onUploadFiles}
        onConfirmLock={() => true}
        onCaptureUploadFence={onCaptureUploadFence}
      />,
    );
    const directInput = view.container.querySelector('input[type="file"][multiple]') as HTMLInputElement;
    fireEvent.change(directInput, { target: { files: [directFile] } });
    expect(onCaptureUploadFence).toHaveBeenCalledTimes(1);
    fenceValid = false; // Simulate year switch completing before readFileBytes resolves
    await act(async () => {
      resolveDirectRead(rawBytes);
      await new Promise((r) => setTimeout(r, 30));
    });
    expect(onUploadFiles).not.toHaveBeenCalled();
    view.unmount();
  });

  it('[P1-3] syncs remote tab uploaded months in uploading state and merges instead of overwriting when uploading or locking', async () => {
    installInMemoryIdbV2();
    const restoreBc = installHubBroadcastChannel();
    try {
      const f1 = await makeCustomWorkbookFile({
        filename: '2026年1月_林远航.xlsx',
        periodHeader: '2026年1月工作考评表',
        employeeName: '林远航',
        entries: { 1: { content: '【项目甲】一月工作 - 10', days: 10 } },
      });
      const f2 = await makeCustomWorkbookFile({
        filename: '2026年2月_林远航.xlsx',
        periodHeader: '2026年2月工作考评表',
        employeeName: '林远航',
        entries: { 1: { content: '【项目甲】二月工作 - 12', days: 12 } },
      });
      const f3 = await makeCustomWorkbookFile({
        filename: '2026年3月_林远航.xlsx',
        periodHeader: '2026年3月工作考评表',
        employeeName: '林远航',
        entries: { 1: { content: '【项目甲】三月工作 - 8', days: 8 } },
      });

      const { container } = render(<App />);
      await waitFor(() => expect(screen.getByRole('button', { name: /高级模式/ })).toBeTruthy());
      const batchInput = container.querySelector('input[type="file"][multiple]') as HTMLInputElement;

      // Tab A uploads Month 1 (10d)
      fireEvent.change(batchInput, { target: { files: [f1] } });
      await waitFor(() => expect(screen.getByText(/已传 1 个月，共 10 天/)).toBeTruthy());

      // Simulate Tab B committing Month 2 (12d) on top of Month 1 and broadcasting PARTITION_UPDATED
      const f1Buf = new Uint8Array(await f1.arrayBuffer());
      const f2Buf = new Uint8Array(await f2.arrayBuffer());
      const insp12 = await inspectMonthlyUploadBatch(
        [
          { filename: f1.name, buffer: f1Buf },
          { filename: f2.name, buffer: f2Buf },
        ],
        { selectedYear: 2026 },
      );
      const bundle12 = assembleIngestionBundleFromReports(insp12.acceptedReports, { targetYear: 2026 });
      const scope = 'local-offline';
      const casRes = await commitYearPartitionCas({
        accountScope: scope,
        yearKey: 'year:2026',
        expectedSessionEpoch: 0,
        expectedRevision: 1,
        sourcesPatch: {
          sourceEmployeeName: '林远航',
          filesByMonth: {
            1: {
              month: 1,
              filename: f1.name,
              buffer: f1Buf,
              fileHash: computeBufferContentHash(f1Buf),
              confirmedMonth: 1,
              monthSource: 'sheet_period',
              sourceEmployeeName: '林远航',
              sourceYear: 2026,
            },
            2: {
              month: 2,
              filename: f2.name,
              buffer: f2Buf,
              fileHash: computeBufferContentHash(f2Buf),
              confirmedMonth: 2,
              monthSource: 'sheet_period',
              sourceEmployeeName: '林远航',
              sourceYear: 2026,
            },
          },
        },
        statePatch: {
          employeeName: '林远航',
          bundle: bundle12,
        },
      });
      expect(casRes.ok).toBe(true);
      if (!casRes.ok) throw new Error('expected remote CAS commit to succeed');

      const peerBc = new BroadcastChannel('itei_annual_account_sync_v1');
      peerBc.postMessage({
        type: 'PARTITION_UPDATED',
        accountScope: scope,
        dbInstanceId: casRes.dbInstanceId,
        yearKey: 'year:2026',
        sessionEpoch: casRes.stateRecord.sessionEpoch,
        revision: casRes.stateRecord.revision,
        documentRevision: casRes.stateRecord.documentRevision,
        optionsRevision: casRes.stateRecord.optionsRevision,
        senderId: 'peer_tab_b',
      } satisfies AccountSyncEvent);
      peerBc.close();

      // Tab A MUST show both Month 1 and Month 2 (22 days)
      await waitFor(() => expect(screen.getByText(/已传 2 个月，共 22 天/)).toBeTruthy());

      // Now Tab A uploads Month 3 (8d) -> MUST keep Month 1, 2, AND 3 (30 days)!
      fireEvent.change(batchInput, { target: { files: [f3] } });
      await waitFor(() => expect(screen.getByText(/已传 3 个月，共 30 天/)).toBeTruthy());
      expect(screen.getByText(/3 \/ 12 月/)).toBeTruthy();
    } finally {
      restoreBc();
    }
  });

  it('[P1-7] enforces employee/year isolation across unassignedQueue and pendingReports without crashing or white-screening', async () => {
    installInMemoryIdbV2();
    const unassignedPartyA = await makeCustomWorkbookFile({
      filename: '工作汇总_待确认.xlsx',
      periodHeader: '年度阶段总结',
      employeeName: '甲工程师',
      entries: { 1: { content: '【甲项目】阶段调研 - 4', days: 4 } },
    });
    const month1PartyB = await makeCustomWorkbookFile({
      filename: '2026年1月_乙工程师.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '乙工程师',
      entries: { 1: { content: '【乙项目】方案设计 - 5', days: 5 } },
    });

    const { container } = render(<App />);
    await waitFor(() => expect(screen.getByRole('button', { name: /高级模式/ })).toBeTruthy());
    const batchInput = container.querySelector('input[type="file"][multiple]') as HTMLInputElement;

    // 1. Upload Party A with no recognizable month -> enters unassignedQueue
    fireEvent.change(batchInput, { target: { files: [unassignedPartyA] } });
    await waitFor(() => expect(screen.getByRole('region', { name: '待指派月份文件' })).toBeTruthy());

    // 2. Upload Party B Month 1 -> MUST be isolated against unassignedQueue baseline, NOT mixed in!
    fireEvent.change(batchInput, { target: { files: [month1PartyB] } });
    await waitFor(() => expect(screen.getByText(/跨人已隔离/)).toBeTruthy());
    expect(screen.getByText(/0 \/ 12 月/)).toBeTruthy();

    // 3. Removing Party A from unassignedQueue clears the baseline so Party B can be uploaded cleanly without crash
    fireEvent.click(screen.getByRole('button', { name: '移除' }));
    await waitFor(() => expect(screen.queryByRole('region', { name: '待指派月份文件' })).toBeNull());
    fireEvent.change(batchInput, { target: { files: [month1PartyB] } });
    await waitFor(() => expect(screen.getByText(/已传 1 个月，共 5 天/)).toBeTruthy());
  });

  it('[P1-3 Review Fixes] reconciles deferred remote month when in-flight parse finishes without committing, avoids spurious CAS write on mid-parse dup, and re-verifies existingHash on conflict replace', async () => {
    installInMemoryIdbV2();
    const restoreBc = installHubBroadcastChannel();
    try {
      const f1 = await makeCustomWorkbookFile({
        filename: '2026年1月_林远航.xlsx',
        periodHeader: '2026年1月工作考评表',
        employeeName: '林远航',
        entries: { 1: { content: '【项目甲】一月工作 - 10', days: 10 } },
      });
      const f2 = await makeCustomWorkbookFile({
        filename: '2026年2月_林远航.xlsx',
        periodHeader: '2026年2月工作考评表',
        employeeName: '林远航',
        entries: { 1: { content: '【项目甲】二月工作 - 12', days: 12 } },
      });
      const f1Alt = await makeCustomWorkbookFile({
        filename: '2026年1月_林远航_B版.xlsx',
        periodHeader: '2026年1月工作考评表',
        employeeName: '林远航',
        entries: { 1: { content: '【项目甲】一月B版 - 15', days: 15 } },
      });
      const f1Alt2 = await makeCustomWorkbookFile({
        filename: '2026年1月_林远航_C版.xlsx',
        periodHeader: '2026年1月工作考评表',
        employeeName: '林远航',
        entries: { 1: { content: '【项目甲】一月C版 - 18', days: 18 } },
      });
      const f2Buf = new Uint8Array(await f2.arrayBuffer());
      const f2Dup = new File([f2Buf], '2026年2月_林远航_副本.xlsx', { type: f2.type });
      const f1Alt2Buf = new Uint8Array(await f1Alt2.arrayBuffer());

      const { container } = render(<App />);
      await waitFor(() => expect(screen.getByRole('button', { name: /高级模式/ })).toBeTruthy());
      const batchInput = container.querySelector('input[type="file"][multiple]') as HTMLInputElement;

      // 1. Upload M1 (rev 1), then queue conflict with B版
      fireEvent.change(batchInput, { target: { files: [f1] } });
      await waitFor(() => expect(screen.getByText(/已传 1 个月，共 10 天/)).toBeTruthy());
      fireEvent.change(batchInput, { target: { files: [f1Alt] } });
      await waitFor(() => expect(screen.getByRole('region', { name: '同月文件冲突' })).toBeTruthy());

      // 2. Intercept inspectMonthlyUploadBatch so f2Dup hangs mid-parse while Tab B commits M1=C版 + M2 (rev 2)!
      const realInspect = ingestMod.inspectMonthlyUploadBatch;
      let releaseMidParse!: () => void;
      const midParseStarted = new Promise<void>((resolve) => {
        vi.spyOn(ingestMod, 'inspectMonthlyUploadBatch').mockImplementationOnce(async (inputs, opts) => {
          const out = await realInspect(inputs, opts);
          resolve();
          await new Promise<void>((r) => { releaseMidParse = r; });
          return out;
        });
      });

      fireEvent.change(batchInput, { target: { files: [f2Dup] } });
      await midParseStarted;

      const inspC12 = await realInspect(
        [
          { filename: f1Alt2.name, buffer: f1Alt2Buf },
          { filename: f2.name, buffer: f2Buf },
        ],
        { selectedYear: 2026 },
      );
      const bundleC12 = assembleIngestionBundleFromReports(inspC12.acceptedReports, { targetYear: 2026 });
      const rev2 = await commitYearPartitionCas({
        accountScope: 'local-offline',
        yearKey: 'year:2026',
        expectedSessionEpoch: 0,
        expectedRevision: 1,
        sourcesPatch: {
          sourceEmployeeName: '林远航',
          filesByMonth: {
            1: {
              month: 1, filename: f1Alt2.name, buffer: f1Alt2Buf,
              fileHash: computeBufferContentHash(f1Alt2Buf), confirmedMonth: 1,
              monthSource: 'sheet_period', sourceEmployeeName: '林远航', sourceYear: 2026,
            },
            2: {
              month: 2, filename: f2.name, buffer: f2Buf,
              fileHash: computeBufferContentHash(f2Buf), confirmedMonth: 2,
              monthSource: 'sheet_period', sourceEmployeeName: '林远航', sourceYear: 2026,
            },
          },
        },
        statePatch: { employeeName: '林远航', bundle: bundleC12 },
      });
      expect(rev2.ok).toBe(true);
      if (!rev2.ok) throw new Error('expected rev 2');

      // Deliver PARTITION_UPDATED(rev 2) WHILE f2Dup is still mid-parse!
      const peerBc = new BroadcastChannel('itei_annual_account_sync_v1');
      peerBc.postMessage({
        type: 'PARTITION_UPDATED',
        accountScope: 'local-offline',
        dbInstanceId: rev2.dbInstanceId,
        yearKey: 'year:2026',
        sessionEpoch: 0,
        revision: rev2.stateRecord.revision,
        documentRevision: rev2.stateRecord.documentRevision,
        optionsRevision: rev2.stateRecord.optionsRevision,
        senderId: 'peer_tab_b2',
      } satisfies AccountSyncEvent);
      peerBc.close();
      await new Promise((r) => setTimeout(r, 30));

      // Release mid-parse f2Dup: it matches remote M2 by hash (0 new accepted reports!)
      releaseMidParse();

      // Blocking #1: Tab A MUST reconcile deferred rev 2 once parsing ends (showing 2 months, 30 days & C版)!
      await waitFor(() => expect(screen.getByText(/已传 2 个月，共 30 天/)).toBeTruthy());
      expect(screen.getByText(/2026年1月_林远航_C版.xlsx/)).toBeTruthy();
      expect(screen.getByText(/已自动去重/)).toBeTruthy();

      // Blocking #3: DB revision MUST remain 2 (NO spurious CAS write when mid-parse merge added 0 new reports)!
      const afterDup = await loadYearPartitionV2('local-offline', 'year:2026');
      expect(afterDup.status).toBe('ok');
      if (afterDup.status === 'ok') {
        expect(afterDup.partition?.state.revision).toBe(2);
      }

      // Blocking #2: Tab B commits M1=D版 (rev 3) WITHOUT delivering broadcast yet;
      // clicking '替换为新文件' while conflict entry still references C版 hash MUST abort and NOT overwrite D版!
      const f1Alt3 = await makeCustomWorkbookFile({
        filename: '2026年1月_林远航_D版.xlsx',
        periodHeader: '2026年1月工作考评表',
        employeeName: '林远航',
        entries: { 1: { content: '【项目甲】一月D版 - 20', days: 20 } },
      });
      const f1Alt3Buf = new Uint8Array(await f1Alt3.arrayBuffer());
      const inspD12 = await realInspect(
        [
          { filename: f1Alt3.name, buffer: f1Alt3Buf },
          { filename: f2.name, buffer: f2Buf },
        ],
        { selectedYear: 2026 },
      );
      const bundleD12 = assembleIngestionBundleFromReports(inspD12.acceptedReports, { targetYear: 2026 });
      const rev3 = await commitYearPartitionCas({
        accountScope: 'local-offline',
        yearKey: 'year:2026',
        expectedSessionEpoch: 0,
        expectedRevision: 2,
        sourcesPatch: {
          sourceEmployeeName: '林远航',
          filesByMonth: {
            1: {
              month: 1, filename: f1Alt3.name, buffer: f1Alt3Buf,
              fileHash: computeBufferContentHash(f1Alt3Buf), confirmedMonth: 1,
              monthSource: 'sheet_period', sourceEmployeeName: '林远航', sourceYear: 2026,
            },
            2: {
              month: 2, filename: f2.name, buffer: f2Buf,
              fileHash: computeBufferContentHash(f2Buf), confirmedMonth: 2,
              monthSource: 'sheet_period', sourceEmployeeName: '林远航', sourceYear: 2026,
            },
          },
        },
        statePatch: { employeeName: '林远航', bundle: bundleD12 },
      });
      expect(rev3.ok).toBe(true);

      fireEvent.click(screen.getByRole('button', { name: '替换为新文件' }));
      await waitFor(() => expect(screen.getByText(/错误：/)).toBeTruthy());
      const afterStaleReplace = await loadYearPartitionV2('local-offline', 'year:2026');
      expect(afterStaleReplace.status).toBe('ok');
      if (afterStaleReplace.status === 'ok') {
        expect(afterStaleReplace.partition?.sources?.filesByMonth[1]?.filename).toBe(f1Alt3.name);
        expect(afterStaleReplace.partition?.sources?.filesByMonth[2]?.filename).toBe(f2.name);
      }
    } finally {
      restoreBc();
    }
  });

  it('[P1-3 Batch 4 Fix] does not resurrect a month deleted by another tab while local upload is mid-parse', async () => {
    installInMemoryIdbV2();
    const restoreBc = installHubBroadcastChannel();
    try {
      const f1 = await makeCustomWorkbookFile({
        filename: '2026年1月_林远航.xlsx',
        periodHeader: '2026年1月工作考评表',
        employeeName: '林远航',
        entries: { 1: { content: '【项目甲】一月工作 - 10', days: 10 } },
      });
      const f2 = await makeCustomWorkbookFile({
        filename: '2026年2月_林远航.xlsx',
        periodHeader: '2026年2月工作考评表',
        employeeName: '林远航',
        entries: { 1: { content: '【项目甲】二月工作 - 12', days: 12 } },
      });
      const f3 = await makeCustomWorkbookFile({
        filename: '2026年3月_林远航.xlsx',
        periodHeader: '2026年3月工作考评表',
        employeeName: '林远航',
        entries: { 1: { content: '【项目甲】三月工作 - 8', days: 8 } },
      });
      const f1Buf = new Uint8Array(await f1.arrayBuffer());

      const { container } = render(<App />);
      await waitFor(() => expect(screen.getByRole('button', { name: /高级模式/ })).toBeTruthy());
      const batchInput = container.querySelector('input[type="file"][multiple]') as HTMLInputElement;

      // 1. Tab A uploads M1 and M2 (rev 1 -> 2)
      fireEvent.change(batchInput, { target: { files: [f1] } });
      await waitFor(() => expect(screen.getByText(/已传 1 个月，共 10 天/)).toBeTruthy());
      fireEvent.change(batchInput, { target: { files: [f2] } });
      await waitFor(() => expect(screen.getByText(/已传 2 个月，共 22 天/)).toBeTruthy());

      // 2. Intercept inspectMonthlyUploadBatch so M3 hangs mid-parse
      const realInspect = ingestMod.inspectMonthlyUploadBatch;
      let releaseMidParse!: () => void;
      const midParseStarted = new Promise<void>((resolve) => {
        vi.spyOn(ingestMod, 'inspectMonthlyUploadBatch').mockImplementationOnce(async (inputs, opts) => {
          const out = await realInspect(inputs, opts);
          resolve();
          await new Promise<void>((r) => { releaseMidParse = r; });
          return out;
        });
      });

      fireEvent.change(batchInput, { target: { files: [f3] } });
      await midParseStarted;

      // 3. While M3 is mid-parse, Tab B deletes M2 (commits rev 3 with [M1] only) and broadcasts PARTITION_UPDATED(rev 3)
      const inspOnly1 = await realInspect([{ filename: f1.name, buffer: f1Buf }], { selectedYear: 2026 });
      const bundleOnly1 = assembleIngestionBundleFromReports(inspOnly1.acceptedReports, { targetYear: 2026 });
      const rev3 = await commitYearPartitionCas({
        accountScope: 'local-offline',
        yearKey: 'year:2026',
        expectedSessionEpoch: 0,
        expectedRevision: 2,
        sourcesPatch: {
          sourceEmployeeName: '林远航',
          filesByMonth: {
            1: {
              month: 1, filename: f1.name, buffer: f1Buf,
              fileHash: computeBufferContentHash(f1Buf), confirmedMonth: 1,
              monthSource: 'sheet_period', sourceEmployeeName: '林远航', sourceYear: 2026,
            },
          },
        },
        statePatch: { employeeName: '林远航', bundle: bundleOnly1 },
      });
      expect(rev3.ok).toBe(true);
      if (!rev3.ok) throw new Error('expected rev 3');

      const peerBc = new BroadcastChannel('itei_annual_account_sync_v1');
      peerBc.postMessage({
        type: 'PARTITION_UPDATED',
        accountScope: 'local-offline',
        dbInstanceId: rev3.dbInstanceId,
        yearKey: 'year:2026',
        sessionEpoch: 0,
        revision: rev3.stateRecord.revision,
        documentRevision: rev3.stateRecord.documentRevision,
        optionsRevision: rev3.stateRecord.optionsRevision,
        senderId: 'peer_tab_b_del',
      } satisfies AccountSyncEvent);
      peerBc.close();
      await new Promise((r) => setTimeout(r, 30));

      // 4. Release M3 parse -> MUST commit [M1, M3] (18 days), MUST NOT resurrect deleted M2!
      releaseMidParse();

      await waitFor(() => expect(screen.getByText(/已传 2 个月，共 18 天/)).toBeTruthy());
      const afterMerge = await loadYearPartitionV2('local-offline', 'year:2026');
      expect(afterMerge.status).toBe('ok');
      if (afterMerge.status === 'ok') {
        expect(Object.keys(afterMerge.partition?.sources?.filesByMonth ?? {}).sort()).toEqual(['1', '3']);
        expect(afterMerge.partition?.state.bundle?.reports.map((r) => r.month).sort((a, b) => a - b)).toEqual([1, 3]);
      }
    } finally {
      restoreBc();
    }
  });

  it('[S01/U02 / §7.2] runs full <App /> quick mode 5-step lock with real IDB v2, Esc collapse -> resume -> finalize read-only QuickResultView', async () => {
    installInMemoryIdbV2();
    const fileMar = await makeCustomWorkbookFile({
      filename: '2026年3月_林远航.xlsx',
      periodHeader: '2026年3月工作考评表',
      employeeName: '林远航',
      entries: { 1: { content: '【快速测试项目】完成原型研发 - 8', days: 8 } },
    });

    const { container } = render(<App />);
    await waitFor(() => expect(screen.getByRole('button', { name: /快速模式/ })).toBeTruthy());
    const batchInput = container.querySelector('input[type="file"][multiple]') as HTMLInputElement;
    fireEvent.change(batchInput, { target: { files: [fileMar] } });
    await waitFor(() => expect(screen.getByText(/已传 1 个月，共 8 天/)).toBeTruthy());

    fireEvent.click(screen.getByRole('button', { name: /快速模式/ }));
    fireEvent.click(screen.getByRole('button', { name: /确认锁定并进入快速模式/ }));
    await waitFor(() => expect(screen.getByText(/快速模式向导（2026 年）/)).toBeTruthy());

    // 允许回看第 1 步点选职称（且源文件清单只读）
    fireEvent.click(screen.getByRole('button', { name: /清点与职称/ }));
    await waitFor(() => expect(screen.getByRole('radio', { name: '高级工程师' })).toBeTruthy());
    fireEvent.click(screen.getByRole('radio', { name: '高级工程师' }));

    // Esc 收起 -> 只露出“继续快速向导”，无高级入口与上传框
    fireEvent.keyDown(window, { key: 'Escape' });
    await waitFor(() => expect(screen.getByRole('button', { name: /继续快速向导/ })).toBeTruthy());
    expect(screen.queryByRole('button', { name: /高级模式/ })).toBeNull();
    expect(container.querySelector('input[type="file"]')).toBeNull();

    fireEvent.click(screen.getByRole('button', { name: /继续快速向导/ }));
    await waitFor(() => expect(screen.getByRole('button', { name: /下一步/ })).toBeTruthy());
    // 1 -> 2 -> 3 -> 4
    fireEvent.click(screen.getByRole('button', { name: /下一步/ }));
    await waitFor(() => expect(screen.getByText(/八类工时账实汇总/)).toBeTruthy());
    fireEvent.click(screen.getByRole('button', { name: /下一步/ }));
    await waitFor(() => expect(screen.getByText(/专名异写/)).toBeTruthy());
    fireEvent.click(screen.getByRole('button', { name: /下一步/ }));
    await waitFor(() => expect(screen.getByText(/标志性成果/)).toBeTruthy());
    // Step 4: N=1 时必须至少勾选 min(2, 1) = 1 项代表作才能进入 Step 5
    const flagshipBtn = await waitFor(() => screen.getByRole('checkbox', { name: /快速测试项目/ }));
    fireEvent.click(flagshipBtn);
    await waitFor(() => expect((screen.getByRole('button', { name: /下一步/ }) as HTMLButtonElement).disabled).toBe(false));
    fireEvent.click(screen.getByRole('button', { name: /下一步/ }));
    await waitFor(() => expect(screen.getByRole('button', { name: /正式生成/ })).toBeTruthy());
    fireEvent.click(screen.getByRole('button', { name: /正式生成/ }));
    await waitFor(() => expect(screen.getByRole('button', { name: /打包下载/ })).toBeTruthy());
    expect(screen.queryByText(/高级模式/)).toBeNull();
    expect(container.querySelectorAll('textarea').length).toBe(0);
  });
});
