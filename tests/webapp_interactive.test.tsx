// @vitest-environment happy-dom
import React from 'react';
import ExcelJS from 'exceljs';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { cleanup, fireEvent, render, screen, waitFor } from '@testing-library/react';
import type { ITEICategoryId } from '../src/core/contract';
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

afterEach(() => {
  cleanup();
  vi.restoreAllMocks();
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
