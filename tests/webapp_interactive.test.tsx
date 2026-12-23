// @vitest-environment happy-dom
import React from 'react';
import ExcelJS from 'exceljs';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { cleanup, fireEvent, render, screen, waitFor, act, within } from '@testing-library/react';
import type { ITEICategoryId } from '../src/core/contract';
import { __resetInProcessTabLocksForTest } from '../src/state/tabExclusivity';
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

  it('[S08 / §7.2 (2026 B1)] executes logout lock: clears identity, does NOT touch IndexedDB, POSTs /api/annual/logout, navigates to /logout, and ignores visibilitychange auto-probe', async () => {
    // 旧预期：登出时调用 indexedDB.deleteDatabase 清空旧业务库。
    // 新预期（2026 B1 T01）：纯内存会话不读取或清空旧业务库，登出仅清空内存状态并完成服务端登出跳转。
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
    fireEvent.click(screen.getByRole('button', { name: '确定退出' }));
    await waitFor(() => expect(navSpy).toHaveBeenCalledWith('/logout'));
    expect(fetchMock.mock.calls.some((c) => String(c[0]).includes('/api/annual/logout'))).toBe(true);
    expect(idb.deleteCalls.length).toBe(0);
    expect(screen.queryByRole('button', { name: /快速模式/ })).toBeNull();

    // 登出后 visibilitychange 不得自动重新探测解锁
    document.dispatchEvent(new Event('visibilitychange'));
    await new Promise((r) => setTimeout(r, 30));
    expect(healthCalls).toBe(beforeVisibility);
  });

  it('[U01–U03 (2026 B1)] handles 2026 single-flow upload, dup/conflict/cross-year isolation, unified organize/preview entries, and inline reset', async () => {
    // 旧预期：切年下拉持久化 + 快速/高级双模式锁定确认。
    // 新预期（2026 B1 T01/T02/T04）：固定 2026 单流，无切年/双模式，手填姓名后可跳过整理直接预览并下载，重置清空姓名与月报。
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
    await waitFor(() => expect(screen.getByLabelText('姓名')).toBeTruthy());
    expect(screen.queryByRole('button', { name: /快速模式/ })).toBeNull();
    expect(screen.queryByRole('button', { name: /高级模式/ })).toBeNull();
    expect(screen.queryByLabelText('切换汇总年度')).toBeNull();

    const batchInput = container.querySelector('input[type="file"][multiple]') as HTMLInputElement;
    fireEvent.change(batchInput, { target: { files: [fileJan] } });
    await waitFor(() => expect(screen.getByText(/1 \/ 12 月/)).toBeTruthy());

    // 重复字节去重 + 跨年隔离均内联可见
    fireEvent.change(batchInput, { target: { files: [fileJanDup, fileWrongYear] } });
    await waitFor(() => expect(screen.getByText(/已自动去重/)).toBeTruthy());
    expect(screen.getByText(/非 2026 年已隔离/)).toBeTruthy();

    // 同月异哈希内联冲突确认 -> 防呆弹窗确认 -> 替换为新文件 (15 天)
    fireEvent.change(batchInput, { target: { files: [fileJanConflict] } });
    await waitFor(() => expect(screen.getByRole('button', { name: /替换为新文件/ })).toBeTruthy());
    fireEvent.click(screen.getByRole('button', { name: /替换为新文件/ }));
    fireEvent.click(screen.getByRole('button', { name: '确定替换为新文件' }));
    await waitFor(() => expect(screen.getAllByText(/15 天/).length).toBeGreaterThan(0));

    // 手填姓名后进入预览 -> 防呆弹窗确认 -> 导出可见 -> 重新开始清空
    fireEvent.change(screen.getByLabelText('姓名'), { target: { value: '张手填' } });
    await act(async () => {
      fireEvent.click(screen.getByRole('button', { name: /直接生成年度总结/ }));
    });
    await act(async () => {
      fireEvent.click(screen.getByRole('button', { name: '确定直接生成' }));
    });
    await waitFor(() => expect(container.querySelector('table[data-grid-dxa="8666"]')).not.toBeNull());
    expect(screen.getByRole('button', { name: /导出总结/ })).toBeTruthy();
    expect(screen.queryByRole('button', { name: /返回上传|预览 PPT|下载 Word/ })).toBeNull();

    fireEvent.click(screen.getByRole('button', { name: '重新开始' }));
    fireEvent.click(screen.getByRole('button', { name: '确认清空' }));
    await waitFor(() => {
      expect((screen.getByLabelText('姓名') as HTMLInputElement).value).toBe('');
      expect(screen.getByText(/0 \/ 12 月/)).toBeTruthy();
    });
  });

  it('[P1-2 (2026 B1)] disables inputs while reading upload bytes and discards stale reads if fence invalidated before read resolves', async () => {
    // 旧预期：读取异步文件字节期间禁用切年下拉框。
    // 新预期（2026 B1 T01/T03）：已移除切年下拉框，读取期间禁用上传与入口按钮，fence 失效后丢弃过期读取结果。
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

    // 1. In <App />, upload inputs stay disabled while file bytes are being read asynchronously
    const { container, unmount } = render(<App />);
    await waitFor(() => expect(screen.getByLabelText('姓名')).toBeTruthy());
    expect(screen.queryByLabelText('切换汇总年度')).toBeNull();
    const batchInput = container.querySelector('input[type="file"][multiple]') as HTMLInputElement;
    fireEvent.change(batchInput, { target: { files: [deferredFile] } });
    await waitFor(() => expect((screen.getByLabelText('批量选择月度工作考评表') as HTMLInputElement).disabled).toBe(true));
    resolveRead(rawBytes);
    await waitFor(() => expect(screen.getByText(/1 \/ 12 月/)).toBeTruthy());
    expect((screen.getByLabelText('批量选择月度工作考评表') as HTMLInputElement).disabled).toBe(false);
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
        employeeName="林远航"
        department=""
        onChangeEmployeeName={vi.fn()}
        onChangeDepartment={vi.fn()}
        onUploadFiles={onUploadFiles}
        onGoToOrganize={vi.fn()}
        onGoToPreview={vi.fn()}
        onCaptureUploadFence={onCaptureUploadFence}
      />,
    );
    const directInput = view.container.querySelector('input[type="file"][multiple]') as HTMLInputElement;
    fireEvent.change(directInput, { target: { files: [directFile] } });
    expect(onCaptureUploadFence).toHaveBeenCalledTimes(1);
    fenceValid = false; // Simulate reset/logout completing before readFileBytes resolves
    await act(async () => {
      resolveDirectRead(rawBytes);
      await new Promise((r) => setTimeout(r, 30));
    });
    expect(onUploadFiles).not.toHaveBeenCalled();
    view.unmount();
  });

  it('[P1-3 (2026 B1)] replaces multi-tab IDB sync with strict single-tab exclusivity per account', async () => {
    // 旧预期：双标签页同时编辑同一账户并通过 IndexedDB CAS + BroadcastChannel 自动合并上传月份。
    // 新预期（2026 B1 T01）：同一浏览器/站点/账户仅允许一个工作页操作，原页卸载后新页点击重新进入即可接管。
    __resetInProcessTabLocksForTest();
    const tabA = render(<App />);
    await waitFor(() => expect(screen.getByLabelText('姓名')).toBeTruthy());
    const tabB = render(<App />);
    const qb = within(tabB.container);
    await waitFor(() => expect(qb.getByText(/当前账户已在其他页面打开/)).toBeTruthy());
    expect(qb.queryByLabelText('姓名')).toBeNull();
    tabA.unmount();
    fireEvent.click(qb.getByRole('button', { name: /重新进入/ }));
    await waitFor(() => expect(qb.getByLabelText('姓名')).toBeTruthy());
    tabB.unmount();
    __resetInProcessTabLocksForTest();
  });

  it('[P1-7 (2026 B1)] accepts mixed in-sheet employee names without crashing while isolating explicit cross-year files', async () => {
    // 旧预期：跨员工文件被 cross_employee 隔离且待指派队列校验员工名。
    // 新预期（2026 B1 T02/T04）：不再从表内识别或筛选员工姓名，但明确非 2026 年文件仍被拦截隔离。
    const fA = await makeCustomWorkbookFile({
      filename: '2026年1月_甲.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '甲某',
      entries: { 1: { content: '一月工作 - 5', days: 5 } },
    });
    const fB = await makeCustomWorkbookFile({
      filename: '2026年2月_乙.xlsx',
      periodHeader: '2026年2月工作考评表',
      employeeName: '乙某',
      entries: { 1: { content: '二月工作 - 6', days: 6 } },
    });
    const f2025 = await makeCustomWorkbookFile({
      filename: '2025年3月_甲.xlsx',
      periodHeader: '2025年3月工作考评表',
      employeeName: '甲某',
      entries: { 1: { content: '去年工作 - 4', days: 4 } },
    });
    const insp = await inspectMonthlyUploadBatch(
      [
        { filename: fA.name, buffer: new Uint8Array(await fA.arrayBuffer()) },
        { filename: fB.name, buffer: new Uint8Array(await fB.arrayBuffer()) },
        { filename: f2025.name, buffer: new Uint8Array(await f2025.arrayBuffer()) },
      ],
      { selectedYear: 2026 },
    );
    expect(insp.acceptedReports.map((r) => r.month).sort((a, b) => a - b)).toEqual([1, 2]);
    expect(insp.isolatedFiles.map((f) => [f.filename, f.reason])).toEqual([['2025年3月_甲.xlsx', 'cross_year']]);
    const bundle = assembleIngestionBundleFromReports(insp.acceptedReports, { targetYear: 2026 });
    expect(bundle.coveredMonths).toEqual([1, 2]);
  });
});