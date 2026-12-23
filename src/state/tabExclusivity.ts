/**
 * 同浏览器、同站点、同账户单工作页独占锁（T01）
 *
 * 策略：
 * 1. 优先使用 Web Locks API（navigator.locks.request(..., { ifAvailable: true })），
 *    标签页关闭或崩溃时由浏览器内核自动释放，无残留死锁。
 * 2. 同时维护轻量 BroadcastChannel / 同进程注册表回退，保证无 navigator.locks 环境
 *    （如 happy-dom 单测、部分受限 WebView）及同页多实例下均能互斥并在关闭/卸载时立即释放。
 */

export type TabLockStatus = 'acquiring' | 'acquired' | 'blocked';

export interface TabLockHandle {
  readonly status: 'acquired' | 'blocked';
  readonly tabId: string;
  readonly lockName: string;
  release: () => void;
}

const LOCK_PREFIX = 'itei-annual-active-tab:';
const CHANNEL_PREFIX = 'itei-annual-tab-lock:';
const LEASE_STORAGE_PREFIX = 'itei-annual-tab-lease:';
const LEASE_TTL_MS = 10_000;
const HEARTBEAT_MS = 3_000;

interface LeaseRecord {
  tabId: string;
  expiresAt: number;
}

interface LockBroadcastMsg {
  type: 'who_has_lock' | 'lock_held' | 'lock_released';
  tabId: string;
}

// 同进程（同 JS Realm）活跃锁表，确保 happy-dom 多挂载/同窗口模拟场景下精确互斥
const inProcessOwners = new Map<string, string>();

let tabSeq = 0;

function generateTabId(): string {
  tabSeq += 1;
  if (typeof globalThis.crypto?.randomUUID === 'function') {
    return `${globalThis.crypto.randomUUID()}-${tabSeq}`;
  }
  return `tab-${Date.now()}-${Math.random().toString(36).slice(2, 10)}-${tabSeq}`;
}

function getLockName(accountScope: string): string {
  return `${LOCK_PREFIX}${accountScope || 'local-offline'}`;
}

function getLeaseStorageKey(accountScope: string): string {
  return `${LEASE_STORAGE_PREFIX}${accountScope || 'local-offline'}`;
}

function getChannelName(accountScope: string): string {
  return `${CHANNEL_PREFIX}${accountScope || 'local-offline'}`;
}

function readLease(storageKey: string): LeaseRecord | null {
  try {
    if (typeof window === 'undefined' || !window.localStorage) return null;
    const raw = window.localStorage.getItem(storageKey);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as Partial<LeaseRecord>;
    if (typeof parsed.tabId === 'string' && typeof parsed.expiresAt === 'number') {
      return { tabId: parsed.tabId, expiresAt: parsed.expiresAt };
    }
    return null;
  } catch {
    return null;
  }
}

function writeLease(storageKey: string, rec: LeaseRecord): void {
  try {
    if (typeof window === 'undefined' || !window.localStorage) return;
    window.localStorage.setItem(storageKey, JSON.stringify(rec));
  } catch {
    // 隐私模式或存储禁用时静默回退到内存/Web Locks
  }
}

function removeLeaseIfOwned(storageKey: string, tabId: string): void {
  try {
    if (typeof window === 'undefined' || !window.localStorage) return;
    const cur = readLease(storageKey);
    if (cur && cur.tabId === tabId) {
      window.localStorage.removeItem(storageKey);
    }
  } catch {
    // ignore
  }
}

function hasWebLocksApi(): boolean {
  return (
    typeof navigator !== 'undefined' &&
    Boolean(navigator.locks) &&
    typeof navigator.locks.request === 'function'
  );
}

/**
 * 尝试为指定 accountScope 获取唯一活动工作页锁。
 * 调用方在组件卸载、登出、切换账户或重新进入时必须调用 `release()`。
 */
export async function acquireExclusiveTabLock(
  accountScope: string,
  options?: {
    tabId?: string;
  },
): Promise<TabLockHandle> {
  const scope = (accountScope || 'local-offline').trim() || 'local-offline';
  const tabId = options?.tabId ?? generateTabId();
  const lockName = getLockName(scope);
  const storageKey = getLeaseStorageKey(scope);
  const channelName = getChannelName(scope);

  // 先检查同进程内是否已有其他实例持锁
  const existingInProc = inProcessOwners.get(lockName);
  if (existingInProc && existingInProc !== tabId) {
    return {
      status: 'blocked',
      tabId,
      lockName,
      release: () => {
        // 未持有锁，不执行释放
      },
    };
  }

  let webLockRelease: (() => void) | null = null;
  if (hasWebLocksApi()) {
    const acquiredViaWebLocks = await new Promise<boolean>((resolve) => {
      let settled = false;
      const done = (ok: boolean): void => {
        if (!settled) {
          settled = true;
          resolve(ok);
        }
      };

      try {
        void navigator.locks
          .request(lockName, { ifAvailable: true }, async (lock) => {
            if (!lock) {
              done(false);
              return;
            }
            await new Promise<void>((holdResolve) => {
              webLockRelease = holdResolve;
              done(true);
            });
          })
          .catch(() => {
            done(false);
          });
      } catch {
        done(false);
      }
    });

    if (!acquiredViaWebLocks) {
      return {
        status: 'blocked',
        tabId,
        lockName,
        release: () => {},
      };
    }
  } else {
    // 无 Web Locks 时：检查本地租约（仅用于跨标签页，过期即视为原页已异常退出）
    const now = Date.now();
    const existingLease = readLease(storageKey);
    if (existingLease && existingLease.tabId !== tabId && existingLease.expiresAt > now) {
      return {
        status: 'blocked',
        tabId,
        lockName,
        release: () => {},
      };
    }

    // 二次确认 BroadcastChannel 是否有在线标签页应答（快速探测 40ms）
    if (typeof BroadcastChannel !== 'undefined') {
      const heldByOther = await new Promise<boolean>((resolve) => {
        let probeChannel: BroadcastChannel | null = null;
        let answered = false;
        const finish = (val: boolean): void => {
          try {
            probeChannel?.close();
          } catch {
            // ignore
          }
          probeChannel = null;
          resolve(val);
        };
        try {
          probeChannel = new BroadcastChannel(channelName);
          probeChannel.onmessage = (ev: MessageEvent<LockBroadcastMsg>) => {
            if (ev.data?.type === 'lock_held' && ev.data.tabId !== tabId) {
              if (!answered) {
                answered = true;
                finish(true);
              }
            }
          };
          probeChannel.postMessage({ type: 'who_has_lock', tabId } satisfies LockBroadcastMsg);
        } catch {
          finish(false);
          return;
        }
        window.setTimeout(() => {
          if (!answered) {
            answered = true;
            finish(false);
          }
        }, 40);
      });
      if (heldByOther) {
        return {
          status: 'blocked',
          tabId,
          lockName,
          release: () => {},
        };
      }
      // 探测窗口结束后复核本地租约，避免两个标签页同时开启产生竞态
      const recheckedLease = readLease(storageKey);
      if (recheckedLease && recheckedLease.tabId !== tabId && recheckedLease.expiresAt > Date.now()) {
        return {
          status: 'blocked',
          tabId,
          lockName,
          release: () => {},
        };
      }
    }
  }

  // 若等待期间已被同进程其他实例抢占，立即回滚 Web Lock
  const raceOwner = inProcessOwners.get(lockName);
  if (raceOwner && raceOwner !== tabId) {
    const releasePendingWebLock = webLockRelease as (() => void) | null;
    if (releasePendingWebLock) {
      webLockRelease = null;
      releasePendingWebLock();
    }
    return {
      status: 'blocked',
      tabId,
      lockName,
      release: () => {},
    };
  }

  const usingWebLocks = hasWebLocksApi();
  inProcessOwners.set(lockName, tabId);
  if (!usingWebLocks) {
    writeLease(storageKey, { tabId, expiresAt: Date.now() + LEASE_TTL_MS });
  }

  let channel: BroadcastChannel | null = null;
  try {
    if (typeof BroadcastChannel !== 'undefined') {
      channel = new BroadcastChannel(channelName);
      channel.onmessage = (ev: MessageEvent<LockBroadcastMsg>) => {
        if (ev.data?.type === 'who_has_lock' && ev.data.tabId !== tabId) {
          try {
            channel?.postMessage({ type: 'lock_held', tabId } satisfies LockBroadcastMsg);
          } catch {
            // ignore
          }
        }
      };
    }
  } catch {
    channel = null;
  }

  const heartbeatTimer =
    typeof window !== 'undefined' && !usingWebLocks
      ? window.setInterval(() => {
          if (inProcessOwners.get(lockName) === tabId) {
            writeLease(storageKey, { tabId, expiresAt: Date.now() + LEASE_TTL_MS });
          }
        }, HEARTBEAT_MS)
      : null;

  let released = false;
  const release = (): void => {
    if (released) return;
    released = true;
    if (heartbeatTimer !== null && typeof window !== 'undefined') {
      window.clearInterval(heartbeatTimer);
    }
    if (inProcessOwners.get(lockName) === tabId) {
      inProcessOwners.delete(lockName);
    }
    removeLeaseIfOwned(storageKey, tabId);
    try {
      channel?.postMessage({ type: 'lock_released', tabId } satisfies LockBroadcastMsg);
    } catch {
      // ignore
    }
    try {
      channel?.close();
    } catch {
      // ignore
    }
    channel = null;
    if (webLockRelease) {
      const fn = webLockRelease;
      webLockRelease = null;
      fn();
    }
    if (typeof window !== 'undefined') {
      window.removeEventListener('pagehide', onUnload);
      window.removeEventListener('beforeunload', onUnload);
    }
  };

  const onUnload = (): void => {
    release();
  };

  if (typeof window !== 'undefined') {
    window.addEventListener('pagehide', onUnload);
    // 仅在真正离开销毁时触发释放；beforeunload 仅作提醒时不释放，pagehide 负责释放
  }

  return {
    status: 'acquired',
    tabId,
    lockName,
    release,
  };
}

/**
 * 订阅指定 accountScope 下其他工作页释放锁的事件（用于被阻断页自动或提示重新进入）。
 */
export function subscribeTabLockRelease(
  accountScope: string,
  onReleased: () => void,
): () => void {
  const scope = (accountScope || 'local-offline').trim() || 'local-offline';
  if (typeof BroadcastChannel === 'undefined') {
    return () => {};
  }
  let ch: BroadcastChannel | null = null;
  try {
    ch = new BroadcastChannel(getChannelName(scope));
    ch.onmessage = (ev: MessageEvent<LockBroadcastMsg>) => {
      if (ev.data?.type === 'lock_released') {
        onReleased();
      }
    };
  } catch {
    return () => {};
  }
  return () => {
    try {
      ch?.close();
    } catch {
      // ignore
    }
  };
}

/** 仅用于单元测试清理进程内锁表 */
export function __resetInProcessTabLocksForTest(): void {
  inProcessOwners.clear();
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      const keysToRemove: string[] = [];
      for (let i = 0; i < window.localStorage.length; i += 1) {
        const k = window.localStorage.key(i);
        if (k && k.startsWith(LEASE_STORAGE_PREFIX)) {
          keysToRemove.push(k);
        }
      }
      for (const k of keysToRemove) {
        window.localStorage.removeItem(k);
      }
    }
  } catch {
    // ignore
  }
}
