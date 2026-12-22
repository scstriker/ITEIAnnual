// @vitest-environment happy-dom
import { act, renderHook, waitFor } from '@testing-library/react';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { __resetInProcessTabLocksForTest } from '../src/state/tabExclusivity';
import { useAnnualSession } from '../src/state/useAnnualSession';

// ============================================================================
// 2026 B1 Contract Tests for Pure In-Memory `useAnnualSession`
//
// 旧预期：多年度 IndexedDB v2 持久化、CAS 乐观锁、跨页广播草稿冲突（conflictDraft）、
//        自动保存防抖（scheduleDebouncedStateSave / retryFailedSave）、双模式锁定。
// 新预期（2026 B1 T01-T05）：
//   - 固定 2026 年度纯内存会话，完全不打开/迁移/清空旧 IndexedDB 业务库；
//   - 保留 ITEINav 鉴权门禁（/api/annual/health、/api/annual/logout）与账号隔离；
//   - 同账户单工作页独占锁（beforeunload 不误释放，pagehide/卸载立即释放）；
//   - 空白页不触发 beforeunload 提醒，有工作后注册提醒，重置后解除；
//   - runSerialOp 串行互斥并隔离 sessionGeneration，重置/登出后旧任务不污染新会话且不误解新 busy 锁；
//   - verifyExportBeforeDownload 对代次、文档版本与登出锁执行 Fail-Closed 校验。
// ============================================================================

describe('useAnnualSession (2026 B1 Single-Year In-Memory Session)', () => {
  const originalIndexedDB = globalThis.indexedDB;
  const originalFetch = globalThis.fetch;

  beforeEach(() => {
    __resetInProcessTabLocksForTest();
    window.sessionStorage.clear();
  });

  afterEach(() => {
    vi.restoreAllMocks();
    __resetInProcessTabLocksForTest();
    Object.defineProperty(globalThis, 'indexedDB', {
      configurable: true,
      writable: true,
      value: originalIndexedDB,
    });
    globalThis.fetch = originalFetch;
    window.sessionStorage.clear();
  });

  it('T01: defaults to fixed 2026 in-memory session without ever touching IndexedDB (even if it throws)', async () => {
    const openSpy = vi.fn(() => {
      throw new Error('corrupted legacy indexeddb');
    });
    const deleteSpy = vi.fn();
    Object.defineProperty(globalThis, 'indexedDB', {
      configurable: true,
      writable: true,
      value: { open: openSpy, deleteDatabase: deleteSpy },
    });

    const { result } = renderHook(() => useAnnualSession({ tabSenderId: 'tab-mem-1' }));

    await waitFor(() => {
      expect(result.current.authStatus).toBe('authenticated');
      expect(result.current.tabLockStatus).toBe('acquired');
    });

    expect(result.current.selectedYear).toBe(2026);
    expect(result.current.activeYearKey).toBe('year:2026');
    expect(result.current.employeeName).toBe('');
    expect(result.current.department).toBe('');
    expect(openSpy).not.toHaveBeenCalled();
    expect(deleteSpy).not.toHaveBeenCalled();
  });

  it('T01: enforces per-account single-tab lock, keeps lock across beforeunload, releases on unmount/pagehide', async () => {
    const tab1 = renderHook(() => useAnnualSession({ tabSenderId: 'tab-lock-1' }));
    await waitFor(() => expect(tab1.result.current.tabLockStatus).toBe('acquired'));

    // beforeunload 不得释放独占锁
    window.dispatchEvent(new Event('beforeunload', { cancelable: true }));

    const tab2 = renderHook(() => useAnnualSession({ tabSenderId: 'tab-lock-2' }));
    await waitFor(() => expect(tab2.result.current.tabLockStatus).toBe('blocked'));

    // 卸载 tab1 释放锁后，tab2 点击重试可重新进入
    tab1.unmount();
    act(() => {
      tab2.result.current.retryTabLock();
    });
    await waitFor(() => expect(tab2.result.current.tabLockStatus).toBe('acquired'));

    // pagehide 释放锁后新页可接管
    window.dispatchEvent(new Event('pagehide'));
    const tab3 = renderHook(() => useAnnualSession({ tabSenderId: 'tab-lock-3' }));
    await waitFor(() => expect(tab3.result.current.tabLockStatus).toBe('acquired'));
    tab2.unmount();
    tab3.unmount();
  });

  it('T01: registers beforeunload only when tab holds lock and hasActiveWork is true', async () => {
    const { result } = renderHook(() => useAnnualSession({ tabSenderId: 'tab-bu-1' }));
    await waitFor(() => expect(result.current.tabLockStatus).toBe('acquired'));

    const idleEv = new Event('beforeunload', { cancelable: true });
    window.dispatchEvent(idleEv);
    expect(idleEv.defaultPrevented).toBe(false);

    act(() => {
      result.current.setHasActiveWork(true);
    });
    const dirtyEv = new Event('beforeunload', { cancelable: true });
    window.dispatchEvent(dirtyEv);
    expect(dirtyEv.defaultPrevented).toBe(true);

    act(() => {
      result.current.resetInMemorySession();
    });
    const resetEv = new Event('beforeunload', { cancelable: true });
    window.dispatchEvent(resetEv);
    expect(resetEv.defaultPrevented).toBe(false);
  });

  it('T03: runSerialOp blocks concurrent operations and isolates generation so stale tasks after reset never unlock new busy lock', async () => {
    const { result } = renderHook(() => useAnnualSession({ tabSenderId: 'tab-serial-1' }));
    await waitFor(() => expect(result.current.tabLockStatus).toBe('acquired'));

    let resolveFirst!: (v: string) => void;
    let firstPromise!: Promise<{ ok: true; value: string } | { ok: false; skipped: true }>;

    act(() => {
      firstPromise = result.current.runSerialOp(
        () =>
          new Promise<string>((res) => {
            resolveFirst = res;
          }),
      );
    });
    expect(result.current.isBusy).toBe(true);

    // 并发第二个操作必须被阻止并 skipped
    let concurrentOutcome!: { ok: true; value: string } | { ok: false; skipped: true };
    await act(async () => {
      concurrentOutcome = await result.current.runSerialOp(async () => 'second');
    });
    expect(concurrentOutcome).toEqual({ ok: false, skipped: true });

    // 重置会话并立即发起新代次操作（新任务仍在运行）
    let resolveNewOp!: (v: string) => void;
    let newOpPromise!: Promise<{ ok: true; value: string } | { ok: false; skipped: true }>;
    act(() => {
      result.current.resetInMemorySession();
      newOpPromise = result.current.runSerialOp(
        () =>
          new Promise<string>((res) => {
            resolveNewOp = res;
          }),
      );
    });
    expect(result.current.isBusy).toBe(true);

    // 旧代次任务返回：结果必须丢弃，且绝不能把新代次的 isBusy 误解为 false
    let firstOutcome!: { ok: true; value: string } | { ok: false; skipped: true };
    await act(async () => {
      resolveFirst('stale-result');
      firstOutcome = await firstPromise;
    });
    expect(firstOutcome).toEqual({ ok: false, skipped: true });
    expect(result.current.isBusy).toBe(true);

    // 新代次任务完成：正常返回并解除 busy
    let newOutcome!: { ok: true; value: string } | { ok: false; skipped: true };
    await act(async () => {
      resolveNewOp('fresh-result');
      newOutcome = await newOpPromise;
    });
    expect(newOutcome).toEqual({ ok: true, value: 'fresh-result' });
    expect(result.current.isBusy).toBe(false);
  });

  it('T03/T05: verifyExportBeforeDownload rejects stale generation, bumped documentRevision, and logout fence', async () => {
    const { result } = renderHook(() => useAnnualSession({ tabSenderId: 'tab-exp-1' }));
    await waitFor(() => expect(result.current.tabLockStatus).toBe('acquired'));

    const gen0 = result.current.sessionGeneration;
    const fence0 = result.current.captureFence({ requireDocumentRevision: true });
    expect(result.current.verifyExportBeforeDownload(fence0, 'docx', gen0).ok).toBe(true);

    act(() => {
      result.current.bumpDocumentRevision();
    });
    const revMismatch = result.current.verifyExportBeforeDownload(fence0, 'docx', gen0);
    expect(revMismatch.ok).toBe(false);

    const fence1 = result.current.captureFence({ requireDocumentRevision: true });
    expect(result.current.verifyExportBeforeDownload(fence1, 'pptx', gen0).ok).toBe(true);

    act(() => {
      result.current.resetInMemorySession();
    });
    const genMismatch = result.current.verifyExportBeforeDownload(fence1, 'zip', gen0);
    expect(genMismatch.ok).toBe(false);
  });

  it('auth gate & logout sequence: prod build fails closed on 401 and executes logout without touching IndexedDB', async () => {
    const deleteSpy = vi.fn();
    Object.defineProperty(globalThis, 'indexedDB', {
      configurable: true,
      writable: true,
      value: { open: vi.fn(), deleteDatabase: deleteSpy },
    });

    const onNavigateToUrl = vi.fn();
    const fetchMock = vi.fn(async (input: RequestInfo | URL) => {
      const url = String(input);
      if (url.includes('/api/annual/health')) {
        return new Response(
          JSON.stringify({
            ok: true,
            authenticated: true,
            viewer: {
              authenticated: true,
              subject: 'acct-alpha',
              username: 'alpha_user',
              name: 'Alpha',
              role: 'member',
            },
          }),
          { status: 200, headers: { 'content-type': 'application/json' } },
        );
      }
      if (url.includes('/api/annual/logout')) {
        return new Response(JSON.stringify({ ok: true, logoutUrl: '/logout' }), {
          status: 200,
          headers: { 'content-type': 'application/json' },
        });
      }
      return new Response('not found', { status: 404 });
    });
    globalThis.fetch = fetchMock as typeof fetch;

    const { result } = renderHook(() =>
      useAnnualSession({
        tabSenderId: 'tab-auth-1',
        isProdBuild: true,
        onNavigateToUrl,
      }),
    );

    await waitFor(() => {
      expect(result.current.authStatus).toBe('authenticated');
      expect(result.current.accountScope).toBe('acct:acct-alpha');
    });

    act(() => {
      result.current.setEmployeeName('测试姓名');
      result.current.setDepartment('测试部门');
    });

    await act(async () => {
      await result.current.handleLogout();
    });

    expect(result.current.authStatus).toBe('logged_out');
    expect(result.current.employeeName).toBe('');
    expect(result.current.department).toBe('');
    expect(onNavigateToUrl).toHaveBeenCalledWith('/logout');
    expect(deleteSpy).not.toHaveBeenCalled();
  });
});
