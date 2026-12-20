// @vitest-environment happy-dom
import React from 'react';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it, vi, afterEach } from 'vitest';
import { cleanup, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { ITEI_CATEGORIES, type ITEICategoryId } from '../src/core/contract';
import { buildMonthlyWorkbookFromOnlineDraft } from '../src/core/manualEntry';
import { ingestMonthlyFiles } from '../src/core/ingest';
import { loadBuiltinDemoMonthlyFiles } from '../src/core/demoDataset';
import { runAnnualSynthesisPipeline } from '../src/core/pipeline';
import {
  getAccountDbName,
  loadAccountWorkspaceState,
  normalizeAccountScope,
  saveAccountWorkspaceState,
  type PersistedAccountState,
} from '../src/core/accountStore';
import { App, sanitizeSameOriginAuthPath } from '../src/App';
import { EmptyImportLanding } from '../src/ui/EmptyImportLanding';

const ORIGINAL_INDEXED_DB = globalThis.indexedDB;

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

async function makeSyntheticPriorDocxFile(params: {
  filename: string;
  year: number;
  employeeName: string;
  department?: string;
  jobTitle?: string;
  goalsOverview: string;
  cat1Goal?: string;
  suggestionsSample?: string;
}): Promise<File> {
  const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:body>
        <w:p><w:r><w:t>仪综所${params.year}年度考核表</w:t></w:r></w:p>
        <w:p><w:r><w:t>姓    名：${params.employeeName}</w:t></w:r></w:p>
        <w:p><w:r><w:t>部    门：${params.department ?? '传感与仪器中心'}</w:t></w:r></w:p>
        <w:p><w:r><w:t>技术职务：${params.jobTitle ?? '工程师'}</w:t></w:r></w:p>
        <w:tbl>
          <w:tr><w:tc><w:p><w:r><w:t>（一）${params.year}年初确立的工作目标</w:t></w:r></w:p></w:tc></w:tr>
          <w:tr><w:tc>
            <w:p><w:r><w:t>1.全所和部门重点工作目标</w:t></w:r></w:p>
            <w:p><w:r><w:t>${params.goalsOverview}</w:t></w:r></w:p>
            <w:p><w:r><w:t>2.部门各项工作目标</w:t></w:r></w:p>
            <w:p><w:r><w:t>（1）纵向项目执行</w:t></w:r></w:p>
            <w:p><w:r><w:t>${params.cat1Goal ?? '完成纵向课题阶段考核指标。'}</w:t></w:r></w:p>
          </w:tc></w:tr>
          <w:tr><w:tc><w:p><w:r><w:t>（二）述职报告</w:t></w:r></w:p></w:tc></w:tr>
          <w:tr><w:tc>
            <w:p><w:r><w:t>3.工作执行情况</w:t></w:r></w:p>
            <w:p><w:r><w:t>（1）纵向项目执行（30天）</w:t></w:r></w:p>
            <w:p><w:r><w:t>（1）【24工业MEMS】完成前期可靠性方案设计。</w:t></w:r></w:p>
          </w:tc></w:tr>
          <w:tr><w:tc>
            <w:p><w:r><w:t>（四）对本部门及全所工作的意见建议</w:t></w:r></w:p>
            <w:p><w:r><w:t>${params.suggestionsSample ?? '建议推进共性试验工具底座建设。'}</w:t></w:r></w:p>
            <w:p><w:r><w:t>本人签字：</w:t></w:r></w:p>
          </w:tc></w:tr>
        </w:tbl>
      </w:body>
    </w:document>`;
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>',
  );
  zip.file('word/document.xml', xml);
  const bytes = await zip.generateAsync({ type: 'uint8array' });
  return new File([new Uint8Array(bytes)], params.filename, {
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
}

function installInMemoryIndexedDb(): {
  databases: Map<string, Map<string, unknown>>;
  openCalls: string[];
  deleteCalls: string[];
  blockNextDelete?: boolean;
} {
  interface InternalDb {
    version: number;
    stores: Map<string, { keyPath: string; records: Map<string, unknown> }>;
    rwLockChain: Promise<void>;
  }
  const internalDbs = new Map<string, InternalDb>();
  const databases = new Map<string, Map<string, unknown>>();
  const openCalls: string[] = [];
  const deleteCalls: string[] = [];
  const state = {
    databases,
    openCalls,
    deleteCalls,
    blockNextDelete: false,
  };

  const factory = {
    open(dbName: string, requestedVersion = 1) {
      openCalls.push(dbName);
      const req: {
        result?: unknown;
        error: DOMException | Error | null;
        transaction?: { abort: () => void } | null;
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
        const existing = internalDbs.get(dbName);
        const oldVersion = existing?.version ?? 0;
        if (existing && requestedVersion < existing.version) {
          req.error = new DOMException('VersionError', 'VersionError');
          req.onerror?.(new Event('error'));
          return;
        }

        const backing: InternalDb = existing ?? {
          version: requestedVersion,
          stores: new Map(),
          rwLockChain: Promise.resolve(),
        };
        if (existing && requestedVersion > existing.version) {
          existing.version = requestedVersion;
        }

        let abortedUpgrade = false;
        const db = {
          name: dbName,
          version: backing.version,
          objectStoreNames: {
            get length() {
              return backing.stores.size;
            },
            contains: (n: string) => backing.stores.has(n),
            item: (i: number) => Array.from(backing.stores.keys())[i] ?? null,
          },
          createObjectStore: (sName: string, opts?: { keyPath?: string }) => {
            const recs = new Map<string, unknown>();
            backing.stores.set(sName, { keyPath: opts?.keyPath ?? 'id', records: recs });
            if (sName === 'workspace') {
              databases.set(dbName, recs);
            }
            return {};
          },
          close: () => {},
          onversionchange: null,
          transaction: (storeNames: string | string[], mode: IDBTransactionMode = 'readonly') => {
            const scope = new Set(Array.isArray(storeNames) ? storeNames : [storeNames]);
            let pending = 0;
            let finished = false;
            let aborted = false;
            let started = mode !== 'readwrite';
            let releaseRw: (() => void) | null = null;
            const queuedOps: Array<() => void> = [];
            const stagedWrites: Array<() => void> = [];

            if (mode === 'readwrite') {
              const prev = backing.rwLockChain;
              backing.rwLockChain = new Promise<void>((res) => {
                releaseRw = res;
              });
              void prev.then(() => {
                started = true;
                while (queuedOps.length > 0) {
                  queueMicrotask(queuedOps.shift()!);
                }
              });
            }

            const enqueue = (op: () => void) => {
              pending += 1;
              if (started) {
                queueMicrotask(op);
              } else {
                queuedOps.push(op);
              }
            };

            const tx: {
              oncomplete: ((ev: Event) => void) | null;
              onerror: ((ev: Event) => void) | null;
              onabort: ((ev: Event) => void) | null;
              objectStore: (sName: string) => {
                get: (key: string) => unknown;
                put: (val: Record<string, unknown>) => unknown;
                delete: (key: string) => unknown;
                clear: () => unknown;
              };
            } = {
              oncomplete: null,
              onerror: null,
              onabort: null,
              objectStore: (sName: string) => {
                if (!scope.has(sName) || !backing.stores.has(sName)) {
                  throw new DOMException(`Missing store ${sName}`, 'NotFoundError');
                }
                const storeObj = backing.stores.get(sName)!;
                const finishOne = () => {
                  pending -= 1;
                  if (pending <= 0 && !finished && !aborted) {
                    queueMicrotask(() => {
                      if (finished || aborted) return;
                      for (const fn of stagedWrites) fn();
                      finished = true;
                      releaseRw?.();
                      releaseRw = null;
                      tx.oncomplete?.(new Event('complete'));
                    });
                  }
                };
                return {
                  get(key: string) {
                    const r: {
                      result?: unknown;
                      onsuccess: ((ev: Event) => void) | null;
                      onerror: ((ev: Event) => void) | null;
                    } = { onsuccess: null, onerror: null };
                    enqueue(() => {
                      if (aborted) return;
                      const stored = storeObj.records.get(String(key));
                      r.result = stored !== undefined ? structuredClone(stored) : undefined;
                      r.onsuccess?.(new Event('success'));
                      finishOne();
                    });
                    return r;
                  },
                  put(val: Record<string, unknown>) {
                    if (mode !== 'readwrite') {
                      throw new Error('ReadOnly');
                    }
                    const r: {
                      result?: unknown;
                      onsuccess: ((ev: Event) => void) | null;
                      onerror: ((ev: Event) => void) | null;
                    } = { onsuccess: null, onerror: null };
                    enqueue(() => {
                      if (aborted) return;
                      const cloned = structuredClone(val);
                      const id = String(cloned[storeObj.keyPath] ?? cloned.id ?? 'workspace_root');
                      stagedWrites.push(() => {
                        storeObj.records.set(id, cloned);
                      });
                      r.result = id;
                      r.onsuccess?.(new Event('success'));
                      finishOne();
                    });
                    return r;
                  },
                  delete(key: string) {
                    if (mode !== 'readwrite') {
                      throw new Error('ReadOnly');
                    }
                    const r: {
                      onsuccess: ((ev: Event) => void) | null;
                      onerror: ((ev: Event) => void) | null;
                    } = { onsuccess: null, onerror: null };
                    enqueue(() => {
                      if (aborted) return;
                      stagedWrites.push(() => {
                        storeObj.records.delete(String(key));
                      });
                      r.onsuccess?.(new Event('success'));
                      finishOne();
                    });
                    return r;
                  },
                  clear() {
                    if (mode !== 'readwrite') {
                      throw new Error('ReadOnly');
                    }
                    const r: {
                      onsuccess: ((ev: Event) => void) | null;
                      onerror: ((ev: Event) => void) | null;
                    } = { onsuccess: null, onerror: null };
                    enqueue(() => {
                      if (aborted) return;
                      stagedWrites.push(() => {
                        storeObj.records.clear();
                      });
                      r.onsuccess?.(new Event('success'));
                      finishOne();
                    });
                    return r;
                  },
                };
              },
            };
            void aborted;
            return tx;
          },
        };
        req.result = db;
        if (!existing || requestedVersion > oldVersion) {
          req.transaction = {
            abort: () => {
              abortedUpgrade = true;
            },
          };
          const upEv = new Event('upgradeneeded') as Event & { oldVersion: number };
          Object.defineProperty(upEv, 'oldVersion', { value: oldVersion });
          req.onupgradeneeded?.(upEv);
          req.transaction = null;
          if (abortedUpgrade) {
            req.error = new DOMException('Aborted', 'AbortError');
            req.onerror?.(new Event('error'));
            return;
          }
          if (!existing) {
            internalDbs.set(dbName, backing);
            if (!databases.has(dbName)) {
              databases.set(dbName, backing.stores.get('workspace')?.records ?? new Map());
            }
          }
        }
        req.onsuccess?.(new Event('success'));
      });

      return req as unknown as IDBOpenDBRequest;
    },
    deleteDatabase(dbName: string) {
      deleteCalls.push(dbName);
      const req: {
        result?: unknown;
        onsuccess: ((ev: Event) => void) | null;
        onerror: ((ev: Event) => void) | null;
        onblocked: ((ev: Event) => void) | null;
      } = { onsuccess: null, onerror: null, onblocked: null };
      queueMicrotask(() => {
        if (state.blockNextDelete) {
          req.onblocked?.(new Event('blocked'));
          return;
        }
        internalDbs.delete(dbName);
        databases.delete(dbName);
        req.onsuccess?.(new Event('success'));
      });
      return req as unknown as IDBOpenDBRequest;
    },
  } as unknown as IDBFactory;

  Object.defineProperty(globalThis, 'indexedDB', {
    configurable: true,
    writable: true,
    value: factory,
  });

  return state;
}

async function makeCustomWorkbookFile(params: {
  filename: string;
  periodHeader: string;
  employeeName: string;
  sheetName?: string;
  omitA2Name?: boolean;
  entries: Partial<Record<ITEICategoryId, { content: string; days: number }>>;
}): Promise<File> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet(params.sheetName ?? (params.employeeName || 'Sheet1'));
  ws.getCell('A1').value = params.periodHeader;
  ws.getCell('A2').value = params.omitA2Name ? '' : `姓名：${params.employeeName}`;
  ws.getCell('B2').value = '工作内容';
  ws.getCell('C2').value = '工作量';

  let sum = 0;
  for (const cat of ITEI_CATEGORIES) {
    const rowIdx = 2 + cat.id;
    const item = params.entries[cat.id];
    const days = item?.days ?? 0;
    sum += days;
    ws.getCell(`A${rowIdx}`).value = cat.id;
    ws.getCell(`B${rowIdx}`).value = item?.content
      ? `${cat.id}. ${cat.name}\n${item.content}`
      : `${cat.id}. ${cat.name}`;
    ws.getCell(`C${rowIdx}`).value = days;
  }
  ws.getCell('A11').value = '合计';
  ws.getCell('C11').value = { formula: 'SUM(C3:C10)', result: sum };

  const buf = await wb.xlsx.writeBuffer();
  return new File([new Uint8Array(buf as ArrayBuffer)], params.filename, {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

async function loadBuiltinDemoAsFiles(): Promise<File[]> {
  const inputs = await loadBuiltinDemoMonthlyFiles();
  return inputs.map(
    (item, idx) =>
      new File([new Uint8Array(item.buffer)], `林远航-${idx + 1}月.xlsx`, {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
  );
}

function uploadViaSlot(month: number, file: File): void {
  const emptyBtn = screen.queryByRole('button', { name: new RegExp(`^${month} 月未上传`) });
  if (emptyBtn) {
    fireEvent.click(emptyBtn);
  } else {
    const filledCell = screen.getByLabelText(new RegExp(`^${month} 月已上传`));
    fireEvent.mouseEnter(filledCell.parentElement!);
    const tooltip = screen.getByRole('tooltip', { name: `${month} 月文件信息` });
    fireEvent.click(within(tooltip).getByRole('button', { name: /替换/ }));
  }
  fireEvent.change(screen.getByLabelText('选择单月考评表 .xlsx 文件'), {
    target: { files: [file] },
  });
}

async function completeThreeStageFreeze(): Promise<void> {
  const generateBtn = await screen.findByRole('button', { name: '汇总生成年度考核表' });
  await waitFor(() => expect((generateBtn as HTMLButtonElement).disabled).toBe(false));
  fireEvent.click(generateBtn);
  fireEvent.click(await screen.findByRole('button', { name: '清单无误，下一步' }));
  fireEvent.click(await screen.findByRole('button', { name: '我已知晓，下一步' }));
  fireEvent.click(await screen.findByRole('button', { name: '确认冻结并生成' }));
}

function switchSummaryYear(year: number): void {
  const yearSelect = screen.getByLabelText('切换汇总年度') as HTMLSelectElement;
  fireEvent.change(yearSelect, { target: { value: String(year) } });
}

async function uploadOnLandingAndEnter(files: File[]): Promise<void> {
  fireEvent.change(screen.getByLabelText('批量选择月度考评表 .xlsx 文件'), {
    target: { files },
  });
  await completeThreeStageFreeze();
}

describe('Interactive Single-Page Workbench Flows', () => {
  it('always displays 12 slots from 0 files, binds single-slot arbitrary filename to targetMonth with normalized 姓名-X月, enforces batch naming gate, runs 3-stage freeze, and locks frozen workbench across reload', async () => {
    installInMemoryIndexedDb();

    const fileSlot4 = await makeCustomWorkbookFile({
      filename: '任意草稿.xlsx',
      periodHeader: '传感与仪器中心员工月工作考评表',
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】完成高温老化阶段试验 - 11', days: 11 },
      },
    });
    const fileBatch1 = await makeCustomWorkbookFile({
      filename: '林远航-1月.xlsx',
      periodHeader: '传感与仪器中心员工月工作考评表',
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】完成一月基线标定 - 10', days: 10 },
      },
    });
    const fileBatch2 = await makeCustomWorkbookFile({
      filename: '林远航-2月.xlsx',
      periodHeader: '传感与仪器中心员工月工作考评表',
      employeeName: '林远航',
      entries: {
        6: { content: '传感器可靠性数据平台 v1.3 联调上线 - 9', days: 9 },
      },
    });

    const firstRender = render(<App />);

    // 1. All 12 slots visible immediately at 0 uploaded files
    expect(screen.getByText('年度工作总结')).toBeTruthy();
    expect(document.body.textContent).not.toContain('本地浏览器安全处理');
    const landingMain = screen.getByRole('main', { name: '上传月度工作总结' });
    for (let m = 1; m <= 12; m += 1) {
      expect(within(landingMain).getByText(`${m} 月`)).toBeTruthy();
    }
    expect((screen.getByRole('button', { name: '汇总生成年度考核表' }) as HTMLButtonElement).disabled).toBe(true);

    // 2. Click empty slot 4 月 and upload arbitrary filename 任意草稿.xlsx -> binds to 4 月, shows 林远航-4月 without .xlsx
    uploadViaSlot(4, fileSlot4);
    await waitFor(() => {
      expect(screen.getByText('已上传 1 / 12 个月（尚缺 11 个月）')).toBeTruthy();
      expect(screen.getByText('林远航-4月')).toBeTruthy();
    });
    expect(landingMain.textContent).not.toContain('.xlsx');

    // Hovering 4 月 shows normalized name without .xlsx and 替换/移除 buttons
    const slot4Cell = screen.getByLabelText(/4 月已上传.*11 天/);
    fireEvent.mouseEnter(slot4Cell.parentElement!);
    const pop4 = screen.getByRole('tooltip', { name: '4 月文件信息' });
    expect(pop4.textContent).toContain('林远航-4月');
    expect(pop4.textContent).not.toContain('.xlsx');
    expect(pop4.textContent).toContain('工作量 11 天');
    expect(within(pop4).getByRole('button', { name: /替换/ })).toBeTruthy();
    expect(within(pop4).getByRole('button', { name: /移除/ })).toBeTruthy();

    // 3. Batch upload prompt & invalid filename rejection -> then valid 林远航-1月 & 林远航-2月
    fireEvent.click(screen.getByRole('button', { name: /一次性批量上传/ }));
    const guideModal = screen.getByRole('dialog');
    expect(guideModal.textContent).toContain('姓名-月份');
    fireEvent.click(within(guideModal).getByRole('button', { name: '已按规范命名，选择文件' }));

    const badBatch1 = new File([new Uint8Array([1, 2, 3])], '月度考评表.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const badBatch2 = new File([new Uint8Array([1, 2, 3])], '2026年工作总结.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const batchInput = screen.getByLabelText('批量选择月度考评表 .xlsx 文件');
    fireEvent.change(batchInput, { target: { files: [badBatch1, badBatch2] } });

    const rejectModal = await screen.findByRole('dialog');
    expect(rejectModal.textContent).toContain('批量上传文件名不符合规范');
    expect(rejectModal.textContent).toContain('月度考评表.xlsx');
    expect(rejectModal.textContent).toContain('2026年工作总结.xlsx');
    fireEvent.click(within(rejectModal).getByRole('button', { name: '我知道了' }));
    expect(screen.getByText('已上传 1 / 12 个月（尚缺 11 个月）')).toBeTruthy();

    // Upload valid batch files -> populates slots 1 & 2 (now 3/12 months, mid-year hire flow works!)
    fireEvent.change(batchInput, { target: { files: [fileBatch1, fileBatch2] } });
    await waitFor(() => {
      expect(screen.getByText('已上传 3 / 12 个月（尚缺 9 个月）')).toBeTruthy();
      expect(screen.getByText('林远航-1月')).toBeTruthy();
      expect(screen.getByText('林远航-2月')).toBeTruthy();
    });

    // 4. Walk through all 3 confirmation stages -> enters absolute frozen workbench
    fireEvent.click(screen.getByRole('button', { name: '汇总生成年度考核表' }));
    const s1 = screen.getByRole('dialog');
    expect(s1.textContent).toContain('第 1 / 3 步：核对各月文件清单');
    expect(s1.textContent).toContain('林远航-1月');
    expect(s1.textContent).toContain('林远航-4月');
    expect(s1.textContent).not.toContain('.xlsx');
    fireEvent.click(within(s1).getByRole('button', { name: '清单无误，下一步' }));

    const s2 = screen.getByRole('dialog');
    expect(s2.textContent).toContain('第 2 / 3 步：完整度与风险告知');
    expect(s2.textContent).toContain('目前共上传 3 / 12 个月');
    fireEvent.click(within(s2).getByRole('button', { name: '我已知晓，下一步' }));

    const s3 = screen.getByRole('dialog');
    expect(s3.textContent).toContain('第 3 / 3 步：最终冻结确认');
    expect(s3.textContent).toContain('立即冻结且不可再修改、补传或移除');
    fireEvent.click(within(s3).getByRole('button', { name: '确认冻结并生成' }));

    await waitFor(() => {
      expect(screen.getByLabelText('仪综所年度考核表正文')).toBeTruthy();
      expect(screen.getByText('已传月报（3 份）')).toBeTruthy();
      expect(screen.getByText('已冻结')).toBeTruthy();
      expect(screen.getByText(/已传 3 个月，共 30 天/)).toBeTruthy();
    });

    // Absolute frozen workbench invariants: NO 返回月历, NO 补传月报, NO 移除, NO reset, NO .xlsx
    expect(screen.queryByRole('button', { name: /返回月历/ })).toBeNull();
    expect(screen.queryByRole('button', { name: /补传月报/ })).toBeNull();
    expect(screen.queryByLabelText('追加导入月度考评表 .xlsx 文件')).toBeNull();
    expect(screen.queryByRole('button', { name: /移除/ })).toBeNull();
    expect(screen.queryByRole('button', { name: /清空/ })).toBeNull();
    const sidebar = screen.getByLabelText('考核表定位与已传月报栏');
    expect(sidebar.textContent).toContain('林远航-1月');
    expect(sidebar.textContent).toContain('林远航-4月');
    expect(sidebar.textContent).not.toContain('.xlsx');

    // Wait for auto-save debounce then reload -> MUST rehydrate directly into frozen workbench
    await waitFor(() => {
      expect(screen.getByText('已自动保存')).toBeTruthy();
    });
    firstRender.unmount();

    render(<App />);
    await waitFor(() => {
      expect(screen.getByLabelText('仪综所年度考核表正文')).toBeTruthy();
      expect(screen.getByText('已冻结')).toBeTruthy();
      expect(screen.getByText(/已传 3 个月，共 30 天/)).toBeTruthy();
    });
    expect(screen.queryByRole('button', { name: /返回月历/ })).toBeNull();
    expect(screen.queryByRole('button', { name: /补传月报/ })).toBeNull();
  });

  it('intercepts duplicate raw-byte file Hash with alert modal (even across different slots or filenames) so workdays never double', async () => {
    const fileM4 = await makeCustomWorkbookFile({
      filename: '林远航-4月.xlsx',
      periodHeader: '2026年4月工作考评表',
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】完成四月试验 - 14', days: 14 },
      },
    });
    const identicalBytes = new Uint8Array(await fileM4.arrayBuffer());
    const renamedCopy = new File([identicalBytes], '另一文件名副本.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });

    render(<App />);

    uploadViaSlot(4, fileM4);
    await waitFor(() => {
      expect(screen.getByText('林远航-4月')).toBeTruthy();
      expect(screen.getByText('已上传 1 / 12 个月（尚缺 11 个月）')).toBeTruthy();
    });

    // Attempt uploading identical bytes into slot 5 under a different filename
    uploadViaSlot(5, renamedCopy);
    const dupModal = await screen.findByRole('dialog');
    expect(dupModal.textContent).toContain('检测到重复文件，已自动拦截');
    expect(dupModal.textContent).toContain('林远航-4月');
    expect(dupModal.textContent).toContain('Hash');
    fireEvent.click(within(dupModal).getByRole('button', { name: '我知道了' }));
    expect(screen.queryByRole('dialog')).toBeNull();

    // Still strictly 1 month uploaded; workdays did NOT double to 28!
    expect(screen.getByText('已上传 1 / 12 个月（尚缺 11 个月）')).toBeTruthy();

    // Also verify in-batch duplicate Hash interception: two files in one batch with identical bytes
    const fileM6 = await makeCustomWorkbookFile({
      filename: '林远航-6月.xlsx',
      periodHeader: '2026年6月工作考评表',
      employeeName: '林远航',
      entries: {
        6: { content: '六月平台巡检 - 7', days: 7 },
      },
    });
    const m6IdenticalBytes = new Uint8Array(await fileM6.arrayBuffer());
    const fileM7SameBytes = new File([m6IdenticalBytes], '林远航-7月.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    fireEvent.change(screen.getByLabelText('批量选择月度考评表 .xlsx 文件'), {
      target: { files: [fileM6, fileM7SameBytes] },
    });
    const inBatchDupModal = await screen.findByRole('dialog');
    expect(inBatchDupModal.textContent).toContain('检测到重复文件，已自动拦截');
    expect(inBatchDupModal.textContent).toContain('林远航-6月');
    fireEvent.click(within(inBatchDupModal).getByRole('button', { name: '我知道了' }));
    expect(screen.getByText('已上传 2 / 12 个月（尚缺 10 个月）')).toBeTruthy();

    await completeThreeStageFreeze();
    await waitFor(() => {
      expect(screen.getByText(/已传 2 个月，共 21 天/)).toBeTruthy();
    });
  });

  it('prompts pre-freeze same-month replace confirmation modal for different-hash file (cancel keeps original, confirm replaces)', async () => {
    const m4Original = await makeCustomWorkbookFile({
      filename: '初版4月.xlsx',
      periodHeader: '2026年4月工作考评表',
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】四月初版试验 - 10', days: 10 },
      },
    });
    const m4Updated = await makeCustomWorkbookFile({
      filename: '修订4月.xlsx',
      periodHeader: '2026年4月工作考评表',
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】四月修订后试验 - 18', days: 18 },
      },
    });

    render(<App />);
    uploadViaSlot(4, m4Original);
    await waitFor(() => {
      expect(screen.getByLabelText(/4 月已上传.*10 天/)).toBeTruthy();
    });

    // Upload different-hash file into occupied slot 4 -> replace confirmation modal appears
    uploadViaSlot(4, m4Updated);
    const cancelDialog = await screen.findByRole('dialog');
    expect(cancelDialog.textContent).toContain('确认替换已有月份文件');
    expect(cancelDialog.textContent).toContain('4 月已存在「林远航-4月」');
    expect(cancelDialog.textContent).not.toContain('.xlsx');

    // Click 取消保留原文件 -> original 10 days preserved
    fireEvent.click(within(cancelDialog).getByRole('button', { name: '取消保留原文件' }));
    expect(screen.queryByRole('dialog')).toBeNull();
    expect(screen.getByLabelText(/4 月已上传.*10 天/)).toBeTruthy();

    // Upload again and click 确认替换 -> updated to 18 days
    uploadViaSlot(4, m4Updated);
    const confirmDialog = await screen.findByRole('dialog');
    fireEvent.click(within(confirmDialog).getByRole('button', { name: '确认替换' }));
    await waitFor(() => {
      expect(screen.getByLabelText(/4 月已上传.*18 天/)).toBeTruthy();
    });
  });
  it('compiles online pasted monthly records into a standard XLSX buffer that parses cleanly through ingestMonthlyFiles', async () => {
    const fileInput = await buildMonthlyWorkbookFromOnlineDraft({
      year: 2026,
      month: 11,
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】完成第三方摸底试验与数据分析 - 8', days: 8 },
        6: { content: '(1) 传感器可靠性数据平台（SRDP）v1.3 联调上线 - 12', days: 12 },
      },
    });

    const bundle = await ingestMonthlyFiles([fileInput], 2026);
    expect(bundle.employeeName).toBe('林远航');
    expect(bundle.coveredMonths).toEqual([11]);
    expect(bundle.reports[0].computedCategorySumDays).toBe(20);
    expect(bundle.reports[0].actualItems.length).toBe(2);
  });

  it('batch-uploads 1-10 monthly reports, freezes into Plan 1 workbench without 返回月历, edits inline, switches 2-sheet Excel & PowerPoint-style PPT, and preserves edits across tabs', async () => {
    const demoFileList = await loadBuiltinDemoAsFiles();
    render(<App />);

    expect(screen.getByText('一、上传月度工作总结')).toBeDefined();
    await uploadOnLandingAndEnter(demoFileList);

    await waitFor(() => {
      expect(screen.getByLabelText('仪综所年度考核表正文')).toBeDefined();
    });

    // Engineering clutter & mutable calendar return controls are completely absent
    expect(screen.queryByRole('button', { name: /保存快照/ })).toBeNull();
    expect(screen.queryByRole('button', { name: /深色/ })).toBeNull();
    expect(screen.queryByRole('button', { name: /返回月历/ })).toBeNull();
    expect(screen.queryByRole('button', { name: /补传月报/ })).toBeNull();
    expect(screen.queryByText(/规范校对已处理/)).toBeNull();
    expect(screen.queryByText(/考核表附图/)).toBeNull();
    expect(screen.getByText('已冻结')).toBeTruthy();
    expect(document.documentElement.getAttribute('data-theme')).toBe('light');

    // Edit selfEvaluation inline and verify it persists across tab switches
    fireEvent.click(screen.getByTitle('点击编辑「自我评价」'));
    fireEvent.change(screen.getByLabelText(/编辑：自我评价/), {
      target: { value: '冻结工作台后完整保留的自评定稿。' },
    });
    fireEvent.click(screen.getByRole('button', { name: '完成修改' }));
    expect(screen.getByText('冻结工作台后完整保留的自评定稿。')).toBeTruthy();

    // Excel view: strictly 2 plain-Chinese merged sheets (no Sheet 4)
    fireEvent.click(screen.getByRole('tab', { name: /Excel 台账/ }));
    expect(screen.getByRole('button', { name: '导出 Excel' })).toBeTruthy();
    expect(screen.getByRole('tab', { name: /表 1 · 年度工作汇总/ })).toBeTruthy();
    expect(screen.getByRole('tab', { name: /表 2 · 各月进度明细/ })).toBeTruthy();
    expect(screen.queryByRole('tab', { name: /表 3/ })).toBeNull();
    expect(screen.queryByRole('tab', { name: /表 4/ })).toBeNull();
    expect(screen.getByText('本年度标志性成果')).toBeTruthy();

    fireEvent.click(screen.getByRole('tab', { name: /表 2 · 各月进度明细/ }));
    expect(screen.getByText('项目名称')).toBeTruthy();

    // PPT view: PowerPoint-style left vertical slide list + pure centered 16:9 preview
    fireEvent.click(screen.getByRole('tab', { name: /述职 PPT/ }));
    expect(screen.getByRole('button', { name: '导出 PPT' })).toBeTruthy();
    expect(screen.getByLabelText('幻灯片页码目录')).toBeTruthy();
    fireEvent.click(screen.getByRole('button', { name: /下一页/ }));
    expect(screen.getAllByText(/一、年度总体概述与工作量分布/).length).toBeGreaterThanOrEqual(1);

    // Switch back to Word view -> custom edit preserved
    fireEvent.click(screen.getByRole('tab', { name: /考核表/ }));
    expect(screen.getByText('冻结工作台后完整保留的自评定稿。')).toBeTruthy();
  });

  it('binds two similarly named files uploaded via distinct slots 7 and 8 without filename-collision loss (PR-P1-2)', async () => {
    const file7 = await makeCustomWorkbookFile({
      filename: '7月考评表.xlsx',
      periodHeader: '2026年6月26日-2026年7月25日工作考评表',
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】7月高温老化测试 - 10', days: 10 },
      },
    });
    const file8Misnamed = await makeCustomWorkbookFile({
      filename: '7月考评表_副本.xlsx',
      periodHeader: '2026年7月26日-2026年8月25日工作考评表',
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】8月寿命模型拟合 - 12', days: 12 },
      },
    });

    render(<App />);

    uploadViaSlot(7, file7);
    await waitFor(() => {
      expect(screen.getByText('林远航-7月')).toBeTruthy();
    });
    uploadViaSlot(8, file8Misnamed);
    await waitFor(() => {
      expect(screen.getByText('林远航-8月')).toBeTruthy();
    });

    await completeThreeStageFreeze();

    await waitFor(() => {
      expect(screen.getByText('已传月报（2 份）')).toBeTruthy();
      expect(screen.getByText(/已传 2 个月，共 22 天/)).toBeTruthy();
    });
  });

  it('rejects cross-person monthly reports via modal without creating multi-person partitions or contaminating owner workspace (Plan B / Link-P0-02)', async () => {
    const fileAlice = await makeCustomWorkbookFile({
      filename: '林远航-1月.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】传感器寿命测试 - 14', days: 14 },
      },
    });
    const fileBobBatch = await makeCustomWorkbookFile({
      filename: '周明轩-2月.xlsx',
      periodHeader: '2026年2月工作考评表',
      employeeName: '周明轩',
      entries: {
        7: { content: '《工业总线协议一致性规范》起草 - 19', days: 19 },
      },
    });
    const fileBobSingle = await makeCustomWorkbookFile({
      filename: '周明轩-3月.xlsx',
      periodHeader: '2026年3月工作考评表',
      employeeName: '周明轩',
      entries: {
        7: { content: '《工业总线协议一致性规范》终审 - 12', days: 12 },
      },
    });

    render(<App />);
    // Mixed batch: 林远航 locks owner, 周明轩 is rejected cleanly
    fireEvent.change(screen.getByLabelText('批量选择月度考评表 .xlsx 文件'), {
      target: { files: [fileAlice, fileBobBatch] },
    });

    const rejectModal = await screen.findByRole('dialog');
    expect(rejectModal.textContent).toContain('以下月报因人员或年度不符已被拦截');
    expect(rejectModal.textContent).toContain('周明轩-2月');
    expect(rejectModal.textContent).toContain('周明轩');
    expect(rejectModal.textContent).toContain('林远航');
    fireEvent.click(within(rejectModal).getByRole('button', { name: '我知道了' }));
    expect(screen.queryByRole('dialog')).toBeNull();

    // Zero multi-person switcher; strictly 林远航 with 1/12 months
    expect(screen.queryByLabelText('切换人员与年度工作区')).toBeNull();
    expect(screen.getByText('林远航 · 2026 年度')).toBeTruthy();
    expect(screen.getByText('已上传 1 / 12 个月（尚缺 11 个月）')).toBeTruthy();

    // Subsequent single-slot upload of 周明轩 is also rejected
    uploadViaSlot(3, fileBobSingle);
    const secondRejectModal = await screen.findByRole('dialog');
    expect(secondRejectModal.textContent).toContain('以下月报因人员或年度不符已被拦截');
    expect(secondRejectModal.textContent).toContain('周明轩');
    fireEvent.click(within(secondRejectModal).getByRole('button', { name: '我知道了' }));

    expect(screen.getByText('已上传 1 / 12 个月（尚缺 11 个月）')).toBeTruthy();

    await completeThreeStageFreeze();
    await waitFor(() => {
      expect(screen.getByText(/林远航 · 2026 年度（已传 1 个月，共 14 天）/)).toBeTruthy();
    });
    const paper = screen.getByLabelText('仪综所年度考核表正文');
    expect(paper.textContent).not.toContain('工业总线协议一致性规范');
    expect(paper.textContent).not.toContain('周明轩');
  });

  it('blocks false toast on corrupt upload, removes pre-freeze month via hover popover, and isolates cleanly when last monthly report is removed (Link-P0-03 & P1-A)', async () => {
    render(<App />);

    // Corrupt .xlsx upload via slot 3 shows error alert and NO success status toast
    const badFile = new File([new Uint8Array([1, 2, 3, 4, 5])], '损坏月报.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    uploadViaSlot(3, badFile);

    await waitFor(() => {
      expect(screen.getByRole('alert')).toBeTruthy();
    });
    expect(screen.queryByText(/已载入 1 份月报/)).toBeNull();

    // Load Employee A workbook on slot 3 (pre-freeze)
    const fileA = await makeCustomWorkbookFile({
      filename: '林远航-3月.xlsx',
      periodHeader: '2026年3月工作考评表',
      employeeName: '林远航',
      entries: {
        6: { content: '传感器可靠性数据平台运维 - 16', days: 16 },
      },
    });
    uploadViaSlot(3, fileA);
    await waitFor(() => {
      expect(screen.getByText('林远航-3月')).toBeTruthy();
    });

    // Remove the ONLY monthly report via hover popover 移除 -> resets cleanly to 0/12
    const m3Cell = screen.getByLabelText(/3 月已上传.*16 天/);
    fireEvent.mouseEnter(m3Cell.parentElement!);
    const pop3 = screen.getByRole('tooltip', { name: '3 月文件信息' });
    fireEvent.click(within(pop3).getByRole('button', { name: /移除/ }));

    await waitFor(() => {
      expect(screen.getByText('已上传 0 / 12 个月')).toBeTruthy();
    });

    // Upload a nameless workbook via slot 3 -> previous Employee A's name must NOT leak
    const namelessFile = await makeCustomWorkbookFile({
      filename: '3月月报.xlsx',
      periodHeader: '2026年3月工作考评表',
      employeeName: '',
      entries: {
        6: { content: '实验室标准源例行巡检 - 10', days: 10 },
      },
    });
    uploadViaSlot(3, namelessFile);
    await waitFor(() => {
      expect(screen.getByText('已上传 1 / 12 个月（尚缺 11 个月）')).toBeTruthy();
    });
    await completeThreeStageFreeze();

    await waitFor(() => {
      expect(screen.getByLabelText('仪综所年度考核表正文')).toBeTruthy();
    });
    const coverB = screen.getByLabelText('仪综所年度考核表封面').textContent ?? '';
    expect(coverB).toContain('工程师');
    expect(coverB).not.toContain('林远航');
  });

  it('preserves manual text edits in AssessmentWordView across cover jobTitle edit and right-panel DataCheck confirmation (Link-P1-03)', async () => {
    const demoFileList = await loadBuiltinDemoAsFiles();
    render(<App />);
    await uploadOnLandingAndEnter(demoFileList);

    await waitFor(() => {
      expect(screen.getByLabelText('仪综所年度考核表正文')).toBeTruthy();
    });

    // 1. Edit selfEvaluation inline on Word paper
    const customSelfEval = '本人手动审定后的年度自我评价定稿文本。';
    fireEvent.click(screen.getByTitle('点击编辑「自我评价」'));
    const fieldEditor = screen.getByLabelText(/编辑：自我评价/) as HTMLTextAreaElement;
    fireEvent.change(fieldEditor, { target: { value: customSelfEval } });
    fireEvent.click(screen.getByRole('button', { name: '完成修改' }));
    expect(screen.getByText(customSelfEval)).toBeTruthy();

    // 2. Click a project segment to open inline card and customize text
    const customSegSentence = '手动微调后的项目年度收官定稿表述。';
    const firstSeg = document.querySelector('[data-segment-id]') as HTMLElement;
    expect(firstSeg).toBeTruthy();
    fireEvent.click(firstSeg);
    const segTextarea = screen.getByLabelText('直接修改文字') as HTMLTextAreaElement;
    fireEvent.change(segTextarea, { target: { value: customSegSentence } });
    fireEvent.click(screen.getByRole('button', { name: '完成修改' }));
    expect(screen.getByLabelText('仪综所年度考核表正文').textContent).toContain(customSegSentence);

    // 3. Edit cover jobTitle in place
    fireEvent.click(screen.getByTitle('点击修改技术职务'));
    const jobInput = screen.getByLabelText('修改封面技术职务') as HTMLInputElement;
    fireEvent.change(jobInput, { target: { value: '高级工程师' } });
    fireEvent.blur(jobInput);
    expect(screen.getByLabelText('仪综所年度考核表封面').textContent).toContain('高级工程师');

    // 4. Right-hand DataCheckPanel is auto-opened when arbitrations exist; switching option and clicking 全部采用推荐 auto-closes it
    const checkPanel = screen.getByLabelText('数据核对栏');
    const radios = within(checkPanel).getAllByRole('radio') as HTMLInputElement[];
    const uncheckedRadio = radios.find((r) => !r.checked);
    if (uncheckedRadio) {
      fireEvent.click(uncheckedRadio);
    }
    fireEvent.click(within(checkPanel).getByRole('button', { name: /全部采用推荐/ }));

    await waitFor(() => {
      expect(screen.queryByLabelText('数据核对栏')).toBeNull();
    });

    // Both manual document field edit and manual segment override survive recomputation
    const paperText = screen.getByLabelText('仪综所年度考核表正文').textContent ?? '';
    expect(paperText).toContain(customSelfEval);
    expect(paperText).toContain(customSegSentence);
  });

  it('runs LLM disambiguate -> intermediate ledger recompute -> synthesize in order and isolates ITEINav session subject switches (Link-P1-01 & P1-08)', async () => {
    window.sessionStorage.setItem('itei-annual-active-subject', 'user-a@itei.cn');
    let currentViewerSubject = 'user-a@itei.cn';
    let capturedSynthesizeBody: Record<string, unknown> | null = null;
    let shouldFailSynthesize = true;

    vi.spyOn(globalThis, 'fetch').mockImplementation(async (input, init) => {
      const url = typeof input === 'string' ? input : input.toString();
      if (url.includes('/api/annual/health')) {
        return new Response(
          JSON.stringify({
            ok: true,
            llmConfigured: true,
            activeProvider: 'gemini',
            viewer: {
              authenticated: true,
              subject: currentViewerSubject,
              name: currentViewerSubject === 'user-a@itei.cn' ? '林远航' : '周明轩',
              email: currentViewerSubject,
            },
          }),
          { status: 200, headers: { 'Content-Type': 'application/json' } },
        );
      }
      if (url.includes('/api/annual/disambiguate')) {
        const reqJson = JSON.parse(String(init?.body ?? '{}')) as {
          clusters: Array<{ projectId: string; primaryCategoryId: ITEICategoryId }>;
        };
        const firstTwo = reqJson.clusters.slice(0, 2);
        return new Response(
          JSON.stringify({
            merges:
              firstTwo.length === 2
                ? [
                    {
                      sourceProjectIds: [firstTwo[0].projectId, firstTwo[1].projectId],
                      targetCanonicalName: '大模型归并后智能传感平台',
                      primaryCategoryId: firstTwo[0].primaryCategoryId,
                      rationale: '跨月同源研发任务归并',
                    },
                  ]
                : [],
          }),
          { status: 200, headers: { 'Content-Type': 'application/json' } },
        );
      }
      if (url.includes('/api/annual/synthesize')) {
        capturedSynthesizeBody = JSON.parse(String(init?.body ?? '{}')) as Record<string, unknown>;
        if (shouldFailSynthesize) {
          return new Response(
            JSON.stringify({ error: { message: '今日配额已用尽' } }),
            { status: 429, headers: { 'Content-Type': 'application/json' } },
          );
        }
        return new Response(
          JSON.stringify({
            selfEvaluation: '经大模型润色后的年度自我评价。',
          }),
          { status: 200, headers: { 'Content-Type': 'application/json' } },
        );
      }
      return new Response('Not Found', { status: 404 });
    });

    render(<App />);

    await waitFor(() => {
      expect(screen.getByLabelText('当前已登录账号').textContent).toBe('林远航');
    });

    const f1 = await makeCustomWorkbookFile({
      filename: '林远航-1月.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '林远航',
      entries: { 6: { content: '传感数据台账原型设计 - 8', days: 8 } },
    });
    const f2 = await makeCustomWorkbookFile({
      filename: '林远航-5月.xlsx',
      periodHeader: '2026年5月工作考评表',
      employeeName: '林远航',
      entries: { 6: { content: '智能监控门户权限联调 - 10', days: 10 } },
    });
    await uploadOnLandingAndEnter([f1, f2]);

    await waitFor(() => {
      expect(screen.getByRole('button', { name: /智能润色/ })).toBeTruthy();
    });

    // First attempt: /synthesize returns 429 -> must surface server error and NOT show completion toast
    fireEvent.click(screen.getByRole('button', { name: /智能润色/ }));
    await waitFor(() => {
      expect(screen.getByRole('alert').textContent).toContain('今日配额已用尽');
    });
    expect(screen.queryByText('智能润色已完成并同步更新成稿。')).toBeNull();

    const synJsonStr = JSON.stringify(capturedSynthesizeBody ?? {});
    expect(synJsonStr).toContain('大模型归并后智能传感平台');

    // Second attempt succeeds
    shouldFailSynthesize = false;
    fireEvent.click(screen.getByRole('button', { name: /智能润色/ }));
    await waitFor(() => {
      expect(screen.getByText('智能润色已完成并同步更新成稿。')).toBeTruthy();
    });
    expect(screen.getByLabelText('仪综所年度考核表正文').textContent).toContain(
      '经大模型润色后的年度自我评价。',
    );

    // Simulate ITEINav account switch in another tab followed by visibilitychange -> clears User A workspace
    currentViewerSubject = 'user-b@itei.cn';
    Object.defineProperty(document, 'visibilityState', {
      configurable: true,
      get: () => 'visible',
    });
    fireEvent(document, new Event('visibilitychange'));

    await waitFor(() => {
      expect(screen.getByLabelText('当前已登录账号').textContent).toBe('周明轩');
      expect(screen.getByText('一、上传月度工作总结')).toBeTruthy();
    });
  });

  it('[P1-C] discards slow in-flight File.arrayBuffer() upload started under Account A when viewer switches to Account B before arrayBuffer resolves', async () => {
    let currentSubject = 'user-a@itei.cn';
    vi.spyOn(globalThis, 'fetch').mockImplementation(async (input) => {
      const url = typeof input === 'string' ? input : input.toString();
      if (url.includes('/api/annual/health')) {
        return new Response(
          JSON.stringify({
            ok: true,
            llmConfigured: false,
            activeProvider: 'offline-deterministic',
            viewer: {
              authenticated: true,
              subject: currentSubject,
              name: currentSubject === 'user-a@itei.cn' ? '林远航' : '周明轩',
              email: currentSubject,
            },
          }),
          { status: 200, headers: { 'Content-Type': 'application/json' } },
        );
      }
      return new Response('Not Found', { status: 404 });
    });

    render(<App />);
    await waitFor(() => {
      expect(screen.getByLabelText('当前已登录账号').textContent).toBe('林远航');
    });

    const realFileA = await makeCustomWorkbookFile({
      filename: '2026年2月_林远航.xlsx',
      periodHeader: '2026年2月工作考评表',
      employeeName: '林远航',
      entries: { 1: { content: '【24工业MEMS】AccountA绝密课题内容 - 13', days: 13 } },
    });
    const realArrayBuffer = await realFileA.arrayBuffer();

    let resolveSlowRead!: (buf: ArrayBuffer) => void;
    const slowFileA = new File([realArrayBuffer], '2026年2月_林远航.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    Object.defineProperty(slowFileA, 'arrayBuffer', {
      value: () =>
        new Promise<ArrayBuffer>((res) => {
          resolveSlowRead = res;
        }),
    });

    uploadViaSlot(2, slowFileA);

    currentSubject = 'user-b@itei.cn';
    Object.defineProperty(document, 'visibilityState', {
      configurable: true,
      get: () => 'visible',
    });
    fireEvent(document, new Event('visibilitychange'));

    await waitFor(() => {
      expect(screen.getByLabelText('当前已登录账号').textContent).toBe('周明轩');
    });

    resolveSlowRead(realArrayBuffer);
    await new Promise((r) => setTimeout(r, 80));

    expect(screen.getByText('一、上传月度工作总结')).toBeTruthy();
    expect(screen.queryByLabelText('仪综所年度考核表正文')).toBeNull();
    expect(document.body.textContent).not.toContain('AccountA绝密课题内容');
  });

  it('[P1-D] preserves custom paragraph edit on Month 3 across LLM disambiguate merge (cluster ID shift) and IndexedDB reload in frozen workbench', async () => {
    installInMemoryIndexedDb();
    vi.spyOn(globalThis, 'fetch').mockImplementation(async (input, init) => {
      const url = typeof input === 'string' ? input : input.toString();
      if (url.includes('/api/annual/health')) {
        return new Response(
          JSON.stringify({
            ok: true,
            llmConfigured: true,
            activeProvider: 'gemini',
            viewer: {
              authenticated: true,
              subject: 'alice@itei.cn',
              name: '林远航',
              email: 'alice@itei.cn',
            },
          }),
          { status: 200, headers: { 'Content-Type': 'application/json' } },
        );
      }
      if (url.includes('/api/annual/disambiguate')) {
        const reqJson = JSON.parse(String(init?.body ?? '{}')) as {
          clusters: Array<{ projectId: string; primaryCategoryId: ITEICategoryId }>;
        };
        const firstTwo = reqJson.clusters.slice(0, 2);
        return new Response(
          JSON.stringify({
            merges:
              firstTwo.length === 2
                ? [
                    {
                      sourceProjectIds: [firstTwo[0].projectId, firstTwo[1].projectId],
                      targetCanonicalName: '高温振动与太赫兹联合专项',
                      primaryCategoryId: firstTwo[0].primaryCategoryId,
                      rationale: '测试项目 ID 变更后保留手工段落修改',
                    },
                  ]
                : [],
          }),
          { status: 200, headers: { 'Content-Type': 'application/json' } },
        );
      }
      if (url.includes('/api/annual/synthesize')) {
        return new Response(JSON.stringify({}), {
          status: 200,
          headers: { 'Content-Type': 'application/json' },
        });
      }
      return new Response('Not Found', { status: 404 });
    });

    const fileMonth3 = await makeCustomWorkbookFile({
      filename: '林远航-3月.xlsx',
      periodHeader: '2026年3月工作考评表',
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】完成高温振动耦合可靠性试验 - 12', days: 12 },
      },
    });
    const fileMonth1NewProject = await makeCustomWorkbookFile({
      filename: '林远航-1月.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '林远航',
      entries: {
        1: { content: '【25太赫兹】太赫兹精密无损检测探头立项论证 - 18', days: 18 },
      },
    });

    render(<App />);
    await waitFor(() => {
      expect(screen.getByLabelText('当前已登录账号').textContent).toBe('林远航');
    });
    await uploadOnLandingAndEnter([fileMonth1NewProject, fileMonth3]);

    await waitFor(() => {
      expect(screen.getByLabelText('仪综所年度考核表正文')).toBeTruthy();
      expect(screen.getByRole('button', { name: /智能润色/ })).toBeTruthy();
    });

    // 1. Click project paragraph to edit inline
    const customMemsProse = '经人工审定后的高温振动可靠性年度收官表述。';
    const memsSeg = document.querySelector('[data-segment-id]') as HTMLElement;
    fireEvent.click(memsSeg);
    fireEvent.change(screen.getByLabelText('直接修改文字'), {
      target: { value: customMemsProse },
    });
    fireEvent.click(screen.getByRole('button', { name: '完成修改' }));
    expect(screen.getByLabelText('仪综所年度考核表正文').textContent).toContain(customMemsProse);

    // 2. Run LLM enhance which merges both clusters into a new merged projectId -> custom edit MUST survive via anchorSpanIds
    fireEvent.click(screen.getByRole('button', { name: /智能润色/ }));
    await waitFor(() => {
      expect(screen.getByText('智能润色已完成并同步更新成稿。')).toBeTruthy();
    });

    const updatedPaperText = screen.getByLabelText('仪综所年度考核表正文').textContent ?? '';
    expect(updatedPaperText).toContain(customMemsProse);
  });

  it('[P1-E] resolves root-anchored /api/annual/health under /annual/ subpath, enforces auth-first IndexedDB hydration, and isolates accounts', async () => {
    const idbHarness = installInMemoryIndexedDb();
    window.history.replaceState({}, '', '/annual/');

    const fetchedUrls: string[] = [];
    let currentSubject = 'alice@itei.cn';
    let resolveInitialHealth!: (res: Response) => void;
    let useDeferredInitialHealth = true;

    const makeHealthResponse = (subject: string) =>
      new Response(
        JSON.stringify({
          ok: true,
          llmConfigured: false,
          activeProvider: 'offline-deterministic',
          viewer: {
            authenticated: true,
            subject,
            name: subject === 'alice@itei.cn' ? '林远航' : '周明轩',
            email: subject,
          },
        }),
        { status: 200, headers: { 'Content-Type': 'application/json' } },
      );

    vi.spyOn(globalThis, 'fetch').mockImplementation((input) => {
      const url = typeof input === 'string' ? input : input.toString();
      fetchedUrls.push(url);
      if (url === '/api/annual/health') {
        if (useDeferredInitialHealth) {
          useDeferredInitialHealth = false;
          return new Promise<Response>((res) => {
            resolveInitialHealth = res;
          });
        }
        return Promise.resolve(makeHealthResponse(currentSubject));
      }
      return Promise.resolve(new Response('Not Found', { status: 404 }));
    });

    const firstMount = render(<App />);

    expect(fetchedUrls).toContain('/api/annual/health');
    expect(fetchedUrls).not.toContain('/annual/api/annual/health');
    expect(fetchedUrls).not.toContain('./api/annual/health');
    expect(idbHarness.openCalls.length).toBe(0);

    resolveInitialHealth(makeHealthResponse('alice@itei.cn'));
    await waitFor(() => {
      expect(screen.getByLabelText('当前已登录账号').textContent).toBe('林远航');
      expect(idbHarness.openCalls.length).toBeGreaterThanOrEqual(1);
    });

    const fileAlice = await makeCustomWorkbookFile({
      filename: '林远航-3月.xlsx',
      periodHeader: '2026年3月工作考评表',
      employeeName: '林远航',
      entries: { 6: { content: '传感器可靠性数据底座自动持久化验证 - 17', days: 17 } },
    });
    await uploadOnLandingAndEnter([fileAlice]);
    await waitFor(() => {
      expect(screen.getByLabelText('仪综所年度考核表正文')).toBeTruthy();
    });

    fireEvent.click(screen.getByTitle('点击编辑「自我评价」'));
    fireEvent.change(screen.getByLabelText(/编辑：自我评价/), {
      target: { value: 'Alice账号IndexedDB持久化专属自评。' },
    });
    fireEvent.click(screen.getByRole('button', { name: '完成修改' }));

    firstMount.unmount();
    await new Promise((r) => setTimeout(r, 30));
    expect(idbHarness.databases.size).toBe(1);

    currentSubject = 'bob@itei.cn';
    const bobMount = render(<App />);
    await waitFor(() => {
      expect(screen.getByLabelText('当前已登录账号').textContent).toBe('周明轩');
    });
    await new Promise((r) => setTimeout(r, 30));
    expect(screen.getByText('一、上传月度工作总结')).toBeTruthy();
    expect(document.body.textContent).not.toContain('Alice账号IndexedDB持久化专属自评。');
    bobMount.unmount();

    currentSubject = 'alice@itei.cn';
    render(<App />);
    await waitFor(() => {
      expect(screen.getByLabelText('当前已登录账号').textContent).toBe('林远航');
      expect(screen.getByLabelText('仪综所年度考核表正文').textContent).toContain(
        'Alice账号IndexedDB持久化专属自评。',
      );
    });
    expect(screen.getByText(/已传 1 个月，共 17 天/)).toBeTruthy();
  });

  it('supports explicit single-user multi-year switching (2025 <-> 2026), keeps frozen 2026 isolated from editable 2025, and preserves yearless reports in selected year ([R3-P1-2])', async () => {
    render(<App />);

    // Default year is 2026; upload 2026 M2 and freeze 2026 first
    const m2_2026 = await makeCustomWorkbookFile({
      filename: '2026-林远航-2月.xlsx',
      periodHeader: '2026年2月工作考评表',
      employeeName: '林远航',
      entries: { 6: { content: '2026年2月新平台升级迭代 - 9', days: 9 } },
    });
    fireEvent.change(screen.getByLabelText('批量选择月度考评表 .xlsx 文件'), {
      target: { files: [m2_2026] },
    });
    await waitFor(() => {
      expect(screen.getByText('林远航 · 2026 年度')).toBeTruthy();
    });
    await completeThreeStageFreeze();
    await waitFor(() => {
      expect(screen.getByText(/2026 年度（已传 1 个月，共 9 天）/)).toBeTruthy();
      expect(screen.getByText('已冻结')).toBeTruthy();
    });

    // Switch top-bar year dropdown to 2025 -> clean editable 12 slots displaying 2025 年度 at 0 files!
    switchSummaryYear(2025);
    await waitFor(() => {
      const landing = screen.getByRole('main', { name: '上传月度工作总结' });
      expect(within(landing).getByText('2025 年度')).toBeTruthy();
      expect(within(landing).getByText('已上传 0 / 12 个月')).toBeTruthy();
    });

    const m1_2025 = await makeCustomWorkbookFile({
      filename: '2025-林远航-1月.xlsx',
      periodHeader: '2025年1月工作考评表',
      employeeName: '林远航',
      entries: { 1: { content: '【24工业MEMS】2025年1月基线测试 - 10', days: 10 } },
    });
    const m2_yearless = await makeCustomWorkbookFile({
      filename: '林远航-2月.xlsx',
      periodHeader: '2月工作考评表',
      employeeName: '林远航',
      entries: { 3: { content: '[2025年2月老横向传感器标定]：完成样机联调 - 11', days: 11 } },
    });

    fireEvent.change(screen.getByLabelText('批量选择月度考评表 .xlsx 文件'), {
      target: { files: [m1_2025, m2_yearless] },
    });

    await waitFor(() => {
      const landing = screen.getByRole('main', { name: '上传月度工作总结' });
      expect(within(landing).getByText('林远航 · 2025 年度')).toBeTruthy();
      expect(within(landing).getByText('已上传 2 / 12 个月（尚缺 10 个月）')).toBeTruthy();
    });

    // Switch back to 2026 -> 2026 is STILL frozen with 9 days
    switchSummaryYear(2026);
    await waitFor(() => {
      expect(screen.getByText(/2026 年度（已传 1 个月，共 9 天）/)).toBeTruthy();
      expect(screen.getByText('已冻结')).toBeTruthy();
    });

    // Switch back to 2025 -> still editable 2/12 months, then freeze 2025 -> both 2025 months preserved!
    switchSummaryYear(2025);
    await waitFor(() => {
      const landing = screen.getByRole('main', { name: '上传月度工作总结' });
      expect(within(landing).getByText('林远航 · 2025 年度')).toBeTruthy();
    });
    await completeThreeStageFreeze();

    await waitFor(() => {
      expect(screen.getByText(/2025 年度（已传 2 个月，共 21 天）/)).toBeTruthy();
    });
    expect(screen.getByLabelText('仪综所年度考核表正文').textContent).toContain(
      '2025年2月老横向传感器标定',
    );
  });

  it('serializes concurrent append uploads onto the same workspace pre-freeze without losing either batch ([R3-P2-1])', async () => {
    render(<App />);

    const m1 = await makeCustomWorkbookFile({
      filename: '林远航-1月.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '林远航',
      entries: { 1: { content: '【24工业MEMS】1月大纲设计 - 10', days: 10 } },
    });
    const batchInput = screen.getByLabelText('批量选择月度考评表 .xlsx 文件');
    fireEvent.change(batchInput, { target: { files: [m1] } });

    await waitFor(() => {
      expect(screen.getByText('已上传 1 / 12 个月（尚缺 11 个月）')).toBeTruthy();
    });

    const m3 = await makeCustomWorkbookFile({
      filename: '林远航-3月.xlsx',
      periodHeader: '2026年3月工作考评表',
      employeeName: '林远航',
      entries: { 1: { content: '【24工业MEMS】3月样片老化 - 8', days: 8 } },
    });
    const m4 = await makeCustomWorkbookFile({
      filename: '林远航-4月.xlsx',
      periodHeader: '2026年4月工作考评表',
      employeeName: '林远航',
      entries: { 6: { content: '4月传感器可靠性数据平台迭代 - 7', days: 7 } },
    });

    fireEvent.change(batchInput, { target: { files: [m3] } });
    fireEvent.change(batchInput, { target: { files: [m4] } });

    await waitFor(() => {
      expect(screen.getByText('已上传 3 / 12 个月（尚缺 9 个月）')).toBeTruthy();
    });

    await completeThreeStageFreeze();
    await waitFor(() => {
      expect(screen.getByText(/已传 3 个月，共 25 天/)).toBeTruthy();
    });
  });

  it('packages strictly 3 clean deliverables (Word + 2-sheet Excel + PPT) when clicking 打包全部', async () => {
    const origCreateObjectUrl = URL.createObjectURL;
    const origRevokeObjectUrl = URL.revokeObjectURL;
    let exportedZipBlob: Blob | null = null;
    vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
    URL.createObjectURL = vi.fn((obj: Blob | MediaSource) => {
      if (obj instanceof Blob) exportedZipBlob = obj;
      return 'blob:itei-zip-test';
    });
    URL.revokeObjectURL = vi.fn();

    try {
      render(<App />);
      const m1 = await makeCustomWorkbookFile({
        filename: '林远航-1月.xlsx',
        periodHeader: '2026年1月工作考评表',
        employeeName: '林远航',
        entries: { 6: { content: '平台架构研发与测试 - 12', days: 12 } },
      });
      await uploadOnLandingAndEnter([m1]);
      await waitFor(() => {
        expect(screen.getByRole('button', { name: '打包全部' })).toBeTruthy();
      });

      fireEvent.click(screen.getByRole('button', { name: '打包全部' }));
      await waitFor(() => {
        expect(exportedZipBlob).not.toBeNull();
      });

      const zip = await JSZip.loadAsync(await exportedZipBlob!.arrayBuffer());
      const names = Object.keys(zip.files).sort();
      expect(names).toHaveLength(3);
      expect(names.some((n) => n.endsWith('年终考核表.docx'))).toBe(true);
      expect(names.some((n) => n.endsWith('年度工作台账.xlsx'))).toBe(true);
      expect(names.some((n) => n.endsWith('述职报告.pptx'))).toBe(true);
      expect(names.some((n) => n.includes('修订溯源版'))).toBe(false);
    } finally {
      URL.createObjectURL = origCreateObjectUrl;
      URL.revokeObjectURL = origRevokeObjectUrl;
    }
  });

  it('preserves synced landing drafts on cross-tab ACCOUNT_UPDATED when account has no built partitions yet ([R3-P2-3])', async () => {
    installInMemoryIndexedDb();
    const origBC = globalThis.BroadcastChannel;
    const listeners = new Set<(ev: MessageEvent) => void>();
    class MockBC {
      onmessage: ((ev: MessageEvent) => void) | null = null;
      private handler = (ev: MessageEvent) => this.onmessage?.(ev);
      constructor(_name: string) {
        listeners.add(this.handler);
      }
      postMessage(data: unknown) {
        for (const fn of listeners) {
          fn(new MessageEvent('message', { data }));
        }
      }
      close() {
        listeners.delete(this.handler);
      }
    }
    Object.defineProperty(globalThis, 'BroadcastChannel', {
      configurable: true,
      writable: true,
      value: MockBC,
    });

    try {
      const m7Input = await buildMonthlyWorkbookFromOnlineDraft({
        year: 2026,
        month: 7,
        employeeName: '林远航',
        entries: { 1: { content: '【24工业MEMS】跨标签页同步的首屏月报 - 12', days: 12 } },
      });
      const pipelineState = await runAnnualSynthesisPipeline({ monthlyFiles: [m7Input] });

      render(<App />);
      // Wait for initial local-offline hydration to settle
      await new Promise((r) => setTimeout(r, 30));

      const syncedState: PersistedAccountState = {
        schemaVersion: 1,
        accountScope: 'local-offline',
        activePartitionKey: '林远航::2026',
        hasEnteredWorkbench: false,
        partitionsByKey: {
          '林远航::2026': {
            key: '林远航::2026',
            label: '林远航 · 2026 年度',
            employeeName: '林远航',
            year: 2026,
            yearLocked: false,
            seedReports: [],
            monthlyFiles: [m7Input],
            filesByMonth: { 7: m7Input },
            priorFileName: null,
            priorBuffer: null,
            priorBaseline: null,
            meta: pipelineState.resolvedMeta,
            bundle: pipelineState.bundle,
            baseDisambiguation: pipelineState.disambiguation,
            disambiguation: pipelineState.disambiguation,
            selectedOptions: {},
            userDisambigPatches: [],
            llmDisambigPatch: null,
            llmSynthPatch: null,
            docFieldOverrides: {},
            segmentOverrides: {},
            draftsByMonth: {},
            ledger: pipelineState.ledger,
            updatedAt: Date.now() + 5000,
          },
        },
        updatedAt: Date.now() + 5000,
      };
      await saveAccountWorkspaceState(syncedState);

      // Simulate another tab broadcasting ACCOUNT_UPDATED
      const remoteChannel = new MockBC('itei_annual_account_sync_v1');
      remoteChannel.postMessage({
        type: 'ACCOUNT_UPDATED',
        accountScope: 'local-offline',
        updatedAt: syncedState.updatedAt,
        senderId: 'other-tab-sender-id',
      });

      // Stays on landing page and displays synced 3x4 calendar progress & 一次性批量上传 button
      await waitFor(() => {
        expect(screen.getByText(/已上传 1 \/ 12 个月/)).toBeTruthy();
        expect(screen.getByRole('button', { name: /一次性批量上传/ })).toBeTruthy();
      });
      expect(screen.queryByLabelText('仪综所年度考核表正文')).toBeNull();
    } finally {
      Object.defineProperty(globalThis, 'BroadcastChannel', {
        configurable: true,
        writable: true,
        value: origBC,
      });
    }
  });

  it('does not overwrite unsaved local edit during debounce window on cross-tab ACCOUNT_UPDATED ([R4-P1-3])', async () => {
    installInMemoryIndexedDb();
    const origBC = globalThis.BroadcastChannel;
    const listeners = new Set<(ev: MessageEvent) => void>();
    class MockBC {
      onmessage: ((ev: MessageEvent) => void) | null = null;
      private handler = (ev: MessageEvent) => this.onmessage?.(ev);
      constructor(_name: string) {
        listeners.add(this.handler);
      }
      postMessage(data: unknown) {
        for (const fn of listeners) {
          fn(new MessageEvent('message', { data }));
        }
      }
      close() {
        listeners.delete(this.handler);
      }
    }
    Object.defineProperty(globalThis, 'BroadcastChannel', {
      configurable: true,
      writable: true,
      value: MockBC,
    });

    try {
      const m1File = await makeCustomWorkbookFile({
        filename: '林远航-1月.xlsx',
        periodHeader: '2026年1月工作考评表',
        employeeName: '林远航',
        entries: { 1: { content: '【24工业MEMS】1月大纲测试 - 10', days: 10 } },
      });

      render(<App />);
      await new Promise((r) => setTimeout(r, 30));
      await uploadOnLandingAndEnter([m1File]);
      await new Promise((r) => setTimeout(r, 220));

      // Write stale empty state into IDB as if another tab saved it
      const remoteEmptyState: PersistedAccountState = {
        schemaVersion: 1,
        accountScope: 'local-offline',
        activePartitionKey: null,
        partitionsByKey: {},
        landingDraftsByMonth: {},
        updatedAt: Date.now() + 9000,
      };
      await saveAccountWorkspaceState(remoteEmptyState);

      // User commits a fresh local selfEvaluation edit (now inside 180ms debounce window)
      fireEvent.click(screen.getByTitle('点击编辑「自我评价」'));
      fireEvent.change(screen.getByLabelText(/编辑：自我评价/), {
        target: { value: '正在本地编辑尚未落盘的自评内容。' },
      });
      fireEvent.click(screen.getByRole('button', { name: '完成修改' }));

      // Immediately receive ACCOUNT_UPDATED from remote tab before 180ms debounce fires
      const remoteChannel = new MockBC('itei_annual_account_sync_v1');
      remoteChannel.postMessage({
        type: 'ACCOUNT_UPDATED',
        accountScope: 'local-offline',
        updatedAt: remoteEmptyState.updatedAt,
        senderId: 'other-tab-id',
      });

      await new Promise((r) => setTimeout(r, 40));
      expect(screen.getByLabelText('仪综所年度考核表正文').textContent).toContain(
        '正在本地编辑尚未落盘的自评内容。',
      );
    } finally {
      Object.defineProperty(globalThis, 'BroadcastChannel', {
        configurable: true,
        writable: true,
        value: origBC,
      });
    }
  });

  it('preserves boundaries and itemized workdays of unnumbered items when supplementing a (1)-numbered item ([R4-P2-2])', async () => {
    const baseFile = await makeCustomWorkbookFile({
      filename: '2026年8月_林远航.xlsx',
      periodHeader: '2026年8月工作考评表',
      employeeName: '林远航',
      entries: {
        6: {
          content: '传感器测试台账整理 - 4\n可靠性数据归档校验 - 5',
          days: 9,
        },
      },
    });
    const baseBundle = await ingestMonthlyFiles(
      [{ filename: baseFile.name, buffer: new Uint8Array(await baseFile.arrayBuffer()) }],
      2026,
    );
    expect(baseBundle.reports[0].actualItems).toHaveLength(2);

    const mergedFile = await buildMonthlyWorkbookFromOnlineDraft({
      year: 2026,
      month: 8,
      employeeName: '林远航',
      baseReport: baseBundle.reports[0],
      mergeMode: 'merge',
      entries: {
        6: {
          content: '(1) 实验室年度计量巡检 - 3',
          days: 3,
        },
      },
    });

    const mergedBundle = await ingestMonthlyFiles([mergedFile], 2026);
    const cat6Items = mergedBundle.reports[0].actualItems.filter((i) => i.categoryId === 6);
    expect(cat6Items).toHaveLength(3);
    expect(cat6Items.map((i) => i.itemizedDays)).toEqual([4, 5, 3]);
    expect(mergedBundle.reports[0].categoryActualDays[6]).toBe(12);
    expect(mergedBundle.reports[0].anomalies.some((a) => a.type === 'HOURS_MISMATCH')).toBe(false);
  });

  it('[P2 #1-A] invalidates stale arbitration confirmation fingerprint on hydration and when replacing a month pre-freeze with modified conflict evidence', async () => {
    installInMemoryIndexedDb();

    // Part 1: Hydrating a persisted frozen partition whose stored confirmedArbitrations fingerprint
    // mismatches updated conflict evidence -> automatically reverts conflict to pending & opens DataCheckPanel!
    const m4ModifiedInput = await buildMonthlyWorkbookFromOnlineDraft({
      year: 2026,
      month: 4,
      employeeName: '林远航',
      entries: {
        6: {
          content: '(1) 传感器平台运维巡检 - 9\n(2) 监控数据清洗校验 - 5',
          days: 5, // itemized 14 vs C8 5 -> arb-hours-m04-cat6
        },
      },
    });
    const pipelineState = await runAnnualSynthesisPipeline({ monthlyFiles: [m4ModifiedInput] });
    expect(pipelineState.ledger.arbitrations.some((a) => a.id === 'arb-hours-m04-cat6')).toBe(true);

    const persistedWithStaleFingerprint: PersistedAccountState = {
      schemaVersion: 1,
      accountScope: 'local-offline',
      activePartitionKey: '林远航::2026',
      hasEnteredWorkbench: true,
      partitionsByKey: {
        '林远航::2026': {
          key: '林远航::2026',
          label: '林远航 · 2026 年度',
          employeeName: '林远航',
          year: 2026,
          yearLocked: false,
          isFrozen: true,
          seedReports: [],
          monthlyFiles: [m4ModifiedInput],
          filesByMonth: { 4: m4ModifiedInput },
          priorFileName: null,
          priorBuffer: null,
          priorBaseline: null,
          meta: pipelineState.resolvedMeta,
          bundle: pipelineState.bundle,
          baseDisambiguation: pipelineState.disambiguation,
          disambiguation: pipelineState.disambiguation,
          selectedOptions: {},
          confirmedArbitrations: {
            'arb-hours-m04-cat6': 'fp_stale_previous_evidence_fingerprint',
          },
          userDisambigPatches: [],
          llmDisambigPatch: null,
          llmSynthPatch: null,
          docFieldOverrides: {},
          segmentOverrides: {},
          draftsByMonth: {},
          ledger: pipelineState.ledger,
          updatedAt: Date.now(),
        },
      },
      updatedAt: Date.now(),
    };
    await saveAccountWorkspaceState(persistedWithStaleFingerprint);

    const firstRender = render(<App />);

    // Stale fingerprint MUST NOT count as confirmed -> DataCheckPanel opens with unconfirmed conflict!
    const reopenedPanel = await screen.findByLabelText('数据核对栏');
    const reopenedCard = within(reopenedPanel).getByTestId('arb-item-arb-hours-m04-cat6');
    expect(within(reopenedCard).getByRole('button', { name: /确认采用/ })).toBeTruthy();
    const toolbar = screen.getByRole('toolbar', { name: '工作台操作栏' });
    const checkBtn = within(toolbar).getByRole('button', { name: /收起数据核对/ });
    expect(checkBtn.textContent).toContain('1');
    expect(checkBtn.textContent).not.toContain('已对齐');

    // Confirming with current evidence fingerprint persists cleanly and closes panel
    fireEvent.click(within(reopenedCard).getByRole('button', { name: /确认采用/ }));
    await waitFor(() => {
      expect(screen.queryByLabelText('数据核对栏')).toBeNull();
      expect(screen.getByRole('button', { name: /数据核对/ }).textContent).toContain('已对齐');
    });
    firstRender.unmount();

    // Part 2: Pre-freeze replacement with modified conflict numbers builds fresh conflict into frozen workbench
    installInMemoryIndexedDb();
    const m4Initial = await makeCustomWorkbookFile({
      filename: '林远航-4月.xlsx',
      periodHeader: '2026年4月工作考评表',
      employeeName: '林远航',
      entries: {
        6: {
          content: '(1) 传感器平台运维巡检 - 6\n(2) 监控数据清洗校验 - 4',
          days: 6, // itemized 10 vs C8 6
        },
      },
    });
    const m4Replaced = await makeCustomWorkbookFile({
      filename: '林远航-4月.xlsx',
      periodHeader: '2026年4月工作考评表',
      employeeName: '林远航',
      entries: {
        6: {
          content: '(1) 传感器平台运维巡检 - 9\n(2) 监控数据清洗校验 - 5',
          days: 5, // itemized 14 vs C8 5
        },
      },
    });

    render(<App />);
    uploadViaSlot(4, m4Initial);
    await waitFor(() => {
      expect(screen.getByLabelText(/4 月已上传.*6 天/)).toBeTruthy();
    });
    uploadViaSlot(4, m4Replaced);
    fireEvent.click(within(await screen.findByRole('dialog')).getByRole('button', { name: '确认替换' }));
    await waitFor(() => {
      expect(screen.getByLabelText(/4 月已上传.*5 天/)).toBeTruthy();
    });

    await completeThreeStageFreeze();
    const checkPanel2 = await screen.findByLabelText('数据核对栏');
    const card2 = within(checkPanel2).getByTestId('arb-item-arb-hours-m04-cat6');
    expect(card2.textContent).toContain('14');
    expect(within(card2).getByRole('button', { name: /确认采用/ })).toBeTruthy();
  });

  it('[P2 #1-B] scopes arbitration confirmations per year with zero cross-year leakage and preserves confirmation across 2026 -> 2025 -> 2026 switches', async () => {
    const file2026 = await makeCustomWorkbookFile({
      filename: '2026-林远航-4月.xlsx',
      periodHeader: '2026年4月工作考评表',
      employeeName: '林远航',
      entries: {
        6: {
          content: '(1) 平台日常巡检维护 - 6\n(2) 接口数据核验 - 4',
          days: 6, // arb-hours-m04-cat6
        },
      },
    });
    const file2025 = await makeCustomWorkbookFile({
      filename: '2025-林远航-4月.xlsx',
      periodHeader: '2025年4月工作考评表',
      employeeName: '林远航',
      entries: {
        6: {
          content: '(1) 平台日常巡检维护 - 6\n(2) 接口数据核验 - 4',
          days: 6, // same arb-hours-m04-cat6 in 2025!
        },
      },
    });

    render(<App />);

    // Upload & freeze 2026 年度, then confirm 2026's conflict
    await uploadOnLandingAndEnter([file2026]);
    const checkPanel2026 = await screen.findByLabelText('数据核对栏');
    const card2026 = within(checkPanel2026).getByTestId('arb-item-arb-hours-m04-cat6');
    fireEvent.click(within(card2026).getByRole('button', { name: /确认采用/ }));

    await waitFor(() => {
      expect(screen.queryByLabelText('数据核对栏')).toBeNull();
      expect(screen.getByRole('button', { name: /数据核对/ }).textContent).toContain('已对齐');
    });

    // Switch to 2025 年度 -> upload & freeze 2025 -> 2025's conflict MUST be unconfirmed!
    switchSummaryYear(2025);
    await waitFor(() => {
      const landing = screen.getByRole('main', { name: '上传月度工作总结' });
      expect(within(landing).getByText('2025 年度')).toBeTruthy();
    });
    await uploadOnLandingAndEnter([file2025]);

    const yearSwitcher = screen.getByLabelText('切换汇总年度') as HTMLSelectElement;
    await waitFor(() => {
      expect(yearSwitcher.value).toBe('2025');
      const checkPanel2025 = screen.getByLabelText('数据核对栏');
      const card2025 = within(checkPanel2025).getByTestId('arb-item-arb-hours-m04-cat6');
      expect(within(card2025).getByRole('button', { name: /确认采用/ })).toBeTruthy();
      const toolbar = screen.getByRole('toolbar', { name: '工作台操作栏' });
      expect(within(toolbar).getByRole('button', { name: /收起数据核对/ }).textContent).toContain(
        '1',
      );
    });

    // Switch back to 2026 -> 2026's confirmation MUST still be preserved (NOT wiped!)
    switchSummaryYear(2026);
    await waitFor(() => {
      expect(yearSwitcher.value).toBe('2026');
      expect(screen.queryByLabelText('数据核对栏')).toBeNull();
      const toolbar = screen.getByRole('toolbar', { name: '工作台操作栏' });
      expect(within(toolbar).getByRole('button', { name: /数据核对/ }).textContent).toContain(
        '已对齐',
      );
    });

    // Switch back to 2025 -> 2025 is still unconfirmed
    switchSummaryYear(2025);
    await waitFor(() => {
      expect(yearSwitcher.value).toBe('2025');
      expect(screen.getByLabelText('数据核对栏')).toBeTruthy();
      const toolbar = screen.getByRole('toolbar', { name: '工作台操作栏' });
      expect(within(toolbar).getByRole('button', { name: /收起数据核对/ }).textContent).toContain(
        '1',
      );
    });
  });

  it('[P2 #3] displays 本地保存失败 when IndexedDB is unavailable or fails put, and transitions to 已自动保存 when save succeeds or retry succeeds', async () => {
    const fileA = await makeCustomWorkbookFile({
      filename: '林远航-5月.xlsx',
      periodHeader: '2026年5月工作考评表',
      employeeName: '林远航',
      entries: { 6: { content: '传感器数据底座联调测试 - 12', days: 12 } },
    });

    // Case 1: globalThis.indexedDB is undefined -> MUST show 本地保存失败 (NEVER 已自动保存)
    Object.defineProperty(globalThis, 'indexedDB', {
      configurable: true,
      writable: true,
      value: undefined,
    });

    const firstRender = render(<App />);
    await uploadOnLandingAndEnter([fileA]);

    await waitFor(
      () => {
        const failedPill = screen.getByText('本地保存失败');
        expect(failedPill).toBeTruthy();
        expect(failedPill.className).toContain('is-failed');
      },
      { timeout: 1500 },
    );
    expect(screen.queryByText('已自动保存')).toBeNull();

    // Now install working IndexedDB and click retry -> MUST transition to 已自动保存
    installInMemoryIndexedDb();
    fireEvent.click(screen.getByText('本地保存失败'));
    await waitFor(
      () => {
        const savedPill = screen.getByText('已自动保存');
        expect(savedPill).toBeTruthy();
        expect(savedPill.className).toContain('is-saved');
      },
      { timeout: 1500 },
    );
    firstRender.unmount();

    // Case 2: IndexedDB put fails asynchronously -> MUST display 本地保存失败, NOT 已自动保存
    const failingIdb = {
      open() {
        const req: {
          result?: unknown;
          onupgradeneeded: ((ev: Event) => void) | null;
          onsuccess: ((ev: Event) => void) | null;
          onerror: ((ev: Event) => void) | null;
          onblocked: ((ev: Event) => void) | null;
        } = { onupgradeneeded: null, onsuccess: null, onerror: null, onblocked: null };
        queueMicrotask(() => {
          req.result = {
            objectStoreNames: { contains: () => true },
            createObjectStore: () => ({}),
            close: () => {},
            onversionchange: null,
            transaction: (_store: string | string[], mode: IDBTransactionMode = 'readonly') => {
              let pending = 0;
              let aborted = false;
              let completed = false;
              const maybeComplete = () => {
                pending -= 1;
                if (pending <= 0 && !aborted && !completed) {
                  completed = true;
                  queueMicrotask(() => tx.oncomplete?.(new Event('complete')));
                }
              };
              const failTx = () => {
                if (aborted || completed) return;
                aborted = true;
                queueMicrotask(() => tx.onabort?.(new Event('abort')));
              };
              const tx: {
                oncomplete: ((ev: Event) => void) | null;
                onerror: ((ev: Event) => void) | null;
                onabort: ((ev: Event) => void) | null;
                objectStore: () => {
                  get: () => unknown;
                  put: () => unknown;
                  delete: () => unknown;
                  clear: () => unknown;
                };
              } = {
                oncomplete: null,
                onerror: null,
                onabort: null,
                objectStore: () => ({
                  get() {
                    pending += 1;
                    const r: {
                      result?: unknown;
                      onsuccess: ((ev: Event) => void) | null;
                      onerror: ((ev: Event) => void) | null;
                    } = { onsuccess: null, onerror: null };
                    queueMicrotask(() => {
                      if (aborted) return;
                      r.result = undefined;
                      r.onsuccess?.(new Event('success'));
                      maybeComplete();
                    });
                    return r;
                  },
                  put() {
                    if (mode !== 'readwrite') throw new Error('ReadOnly');
                    pending += 1;
                    const r: {
                      onsuccess: ((ev: Event) => void) | null;
                      onerror: ((ev: Event) => void) | null;
                    } = { onsuccess: null, onerror: null };
                    queueMicrotask(() => {
                      r.onerror?.(new Event('error'));
                      failTx();
                    });
                    return r;
                  },
                  delete() {
                    if (mode !== 'readwrite') throw new Error('ReadOnly');
                    pending += 1;
                    const r: {
                      onsuccess: ((ev: Event) => void) | null;
                      onerror: ((ev: Event) => void) | null;
                    } = { onsuccess: null, onerror: null };
                    queueMicrotask(() => {
                      r.onerror?.(new Event('error'));
                      failTx();
                    });
                    return r;
                  },
                  clear() {
                    if (mode !== 'readwrite') throw new Error('ReadOnly');
                    pending += 1;
                    const r: {
                      onsuccess: ((ev: Event) => void) | null;
                      onerror: ((ev: Event) => void) | null;
                    } = { onsuccess: null, onerror: null };
                    queueMicrotask(() => {
                      r.onerror?.(new Event('error'));
                      failTx();
                    });
                    return r;
                  },
                }),
              };
              return tx;
            },
          };
          req.onsuccess?.(new Event('success'));
        });
        return req as unknown as IDBOpenDBRequest;
      },
    } as unknown as IDBFactory;

    Object.defineProperty(globalThis, 'indexedDB', {
      configurable: true,
      writable: true,
      value: failingIdb,
    });
    const secondRender = render(<App />);
    await uploadOnLandingAndEnter([fileA]);
    await waitFor(
      () => {
        expect(screen.getByText('本地保存失败')).toBeTruthy();
      },
      { timeout: 1500 },
    );
    expect(screen.queryByText('已自动保存')).toBeNull();
    secondRender.unmount();

    // Case 3: IndexedDB works from the start -> auto-save transitions cleanly to 已自动保存
    installInMemoryIndexedDb();
    render(<App />);
    await uploadOnLandingAndEnter([fileA]);
    await waitFor(
      () => {
        const savedPill = screen.getByText('已自动保存');
        expect(savedPill).toBeTruthy();
        expect(savedPill.className).toContain('is-saved');
      },
      { timeout: 1500 },
    );
  });

  it('[P1 #3 E2E] remounts AssessmentWordView and clears uncommitted inline draft when switching summary year dropdown from 2026 to 2025', async () => {
    const file2026 = await makeCustomWorkbookFile({
      filename: '2026-林远航-1月.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】高温寿命试验 - 14', days: 14 },
      },
    });
    const file2025 = await makeCustomWorkbookFile({
      filename: '2025-林远航-1月.xlsx',
      periodHeader: '2025年1月工作考评表',
      employeeName: '林远航',
      entries: {
        7: { content: '《工业总线一致性规范》草案起草 - 16', days: 16 },
      },
    });

    render(<App />);
    await uploadOnLandingAndEnter([file2026]);
    await waitFor(() => {
      expect(screen.getByText(/林远航 · 2026 年度（已传 1 个月，共 14 天）/)).toBeTruthy();
    });

    // Switch to 2025, upload & freeze 2025 too
    switchSummaryYear(2025);
    await waitFor(() => {
      const landing = screen.getByRole('main', { name: '上传月度工作总结' });
      expect(within(landing).getByText('2025 年度')).toBeTruthy();
    });
    await uploadOnLandingAndEnter([file2025]);
    await waitFor(() => {
      expect(screen.getByText(/林远航 · 2025 年度（已传 1 个月，共 16 天）/)).toBeTruthy();
    });

    // Switch back to 2026
    switchSummaryYear(2026);
    await waitFor(() => {
      expect(screen.getByText(/林远航 · 2026 年度（已传 1 个月，共 14 天）/)).toBeTruthy();
    });

    const paperBeforeSwitch = screen.getByLabelText('仪综所年度考核表正文');

    // Start editing selfEvaluation on 2026 WITHOUT clicking 完成修改
    const uncommittedDraft = '2026年度未提交的自我评价草稿，绝对不可写入2025年度。';
    fireEvent.click(screen.getByTitle('点击编辑「自我评价」'));
    const editor = screen.getByLabelText(/编辑：自我评价/) as HTMLTextAreaElement;
    fireEvent.change(editor, { target: { value: uncommittedDraft } });
    expect(editor.value).toBe(uncommittedDraft);

    // Switch top-bar year dropdown to 2025 without saving the draft
    switchSummaryYear(2025);

    const yearSwitcher = screen.getByLabelText('切换汇总年度') as HTMLSelectElement;
    await waitFor(() => {
      expect(yearSwitcher.value).toBe('2025');
      expect(screen.getByText(/林远航 · 2025 年度（已传 1 个月，共 16 天）/)).toBeTruthy();
    });

    // Uncommitted draft editor MUST be closed, NOT leaked into 2025, and AssessmentWordView MUST have remounted via key
    expect(screen.queryByLabelText(/编辑：自我评价/)).toBeNull();
    const paperAfterSwitch = screen.getByLabelText('仪综所年度考核表正文');
    expect(paperAfterSwitch).not.toBe(paperBeforeSwitch);
    expect(paperAfterSwitch.textContent).not.toContain(uncommittedDraft);
    expect(document.body.textContent).not.toContain(uncommittedDraft);
  });

  it('[PR #3 #2 E2E] extracts employeeName from 2026年陈实-7月.xlsx (blank A2, Sheet1) to lock owner and rejects 2026年王明-8月.xlsx via modal without merging into 王明', async () => {
    const fileChenBlankA2 = await makeCustomWorkbookFile({
      filename: '2026年陈实-7月.xlsx',
      periodHeader: '2026年7月工作考评表',
      employeeName: '',
      sheetName: 'Sheet1',
      omitA2Name: true,
      entries: {
        1: { content: '【24工业MEMS】七月可靠性联调测试 - 11', days: 11 },
      },
    });
    const fileWang = await makeCustomWorkbookFile({
      filename: '2026年王明-8月.xlsx',
      periodHeader: '2026年8月工作考评表',
      employeeName: '王明',
      entries: {
        6: { content: '【他人平台】王明八月平台运维 - 15', days: 15 },
      },
    });

    render(<App />);
    fireEvent.change(screen.getByLabelText('批量选择月度考评表 .xlsx 文件'), {
      target: { files: [fileChenBlankA2, fileWang] },
    });

    const rejectModal = await screen.findByRole('dialog');
    expect(rejectModal.textContent).toContain('以下月报因人员或年度不符已被拦截');
    expect(rejectModal.textContent).toContain('2026年王明-8月');
    expect(rejectModal.textContent).toContain('王明');
    expect(rejectModal.textContent).toContain('陈实');
    fireEvent.click(within(rejectModal).getByRole('button', { name: '我知道了' }));

    // Only 陈实-7月 is ingested; 王明 is NEVER merged in!
    expect(screen.getByText('陈实 · 2026 年度')).toBeTruthy();
    expect(screen.getByText('陈实-7月')).toBeTruthy();
    expect(screen.getByText('已上传 1 / 12 个月（尚缺 11 个月）')).toBeTruthy();
    expect(screen.queryByText(/王明/)).toBeNull();
    expect(screen.queryByLabelText('切换人员与年度工作区')).toBeNull();
  });

  it('[PR #3 #1 E2E] rejects cross-year and cross-person files in mixed 2026 batch without silent overwrite, and prompts clean replacement in selected 2025 batch', async () => {
    const m1Yearless = await makeCustomWorkbookFile({
      filename: '陈实-1月.xlsx',
      periodHeader: '传感与仪器中心员工月工作考评表',
      employeeName: '陈实',
      entries: {
        1: { content: '【无年份一月】批次初始版本 - 9', days: 9 },
      },
    });
    const m1Explicit2025 = await makeCustomWorkbookFile({
      filename: '2025-陈实-1月.xlsx',
      periodHeader: '2025年1月工作考评表',
      employeeName: '陈实',
      entries: {
        1: { content: '【2025一月】显式2025替换版本 - 14', days: 14 },
      },
    });
    const m2Wang2026 = await makeCustomWorkbookFile({
      filename: '2026-王明-2月.xlsx',
      periodHeader: '2026年2月工作考评表',
      employeeName: '王明',
      entries: {
        6: { content: '【王明二月】非本人记录 - 12', days: 12 },
      },
    });

    render(<App />);

    // Part A: In default selected 2026 年度, upload [陈实-1月(no year), 2025-陈实-1月, 2026-王明-2月]
    fireEvent.change(screen.getByLabelText('批量选择月度考评表 .xlsx 文件'), {
      target: { files: [m1Yearless, m1Explicit2025, m2Wang2026] },
    });

    const rejectModal = await screen.findByRole('dialog');
    expect(rejectModal.textContent).toContain('以下月报因人员或年度不符已被拦截');
    // 2025-陈实-1月 rejected for year mismatch (2025 != 2026)
    expect(rejectModal.textContent).toContain('2025-陈实-1月');
    expect(rejectModal.textContent).toContain('2025 年度月报');
    expect(rejectModal.textContent).toContain('2026 年度不符');
    // 2026-王明-2月 rejected for person mismatch (王明 != 陈实)
    expect(rejectModal.textContent).toContain('2026-王明-2月');
    expect(rejectModal.textContent).toContain('王明');
    expect(rejectModal.textContent).toContain('陈实');
    fireEvent.click(within(rejectModal).getByRole('button', { name: '我知道了' }));

    // 陈实-1月 loaded cleanly into 2026 年度 with 9 days (NOT silently overwritten by 2025-陈实-1月!)
    expect(screen.getByText('陈实 · 2026 年度')).toBeTruthy();
    expect(screen.getByLabelText(/1 月已上传.*9 天/)).toBeTruthy();
    expect(screen.getByText('已上传 1 / 12 个月（尚缺 11 个月）')).toBeTruthy();
    expect(screen.queryByLabelText('切换人员与年度工作区')).toBeNull();

    // Part B: Switch explicitly to 2025 年度 and batch-upload [陈实-1月(no year), 2025-陈实-1月] -> clean replacement confirmation!
    switchSummaryYear(2025);
    await waitFor(() => {
      const landing = screen.getByRole('main', { name: '上传月度工作总结' });
      expect(within(landing).getByText('2025 年度')).toBeTruthy();
    });

    fireEvent.change(screen.getByLabelText('批量选择月度考评表 .xlsx 文件'), {
      target: { files: [m1Yearless, m1Explicit2025] },
    });

    const replaceDialog = await screen.findByRole('dialog');
    expect(replaceDialog.textContent).toContain('确认替换已有月份文件');
    expect(screen.getByText('陈实 · 2025 年度')).toBeTruthy();
    expect(screen.getByLabelText(/1 月已上传.*9 天/)).toBeTruthy();

    fireEvent.click(within(replaceDialog).getByRole('button', { name: '确认替换' }));

    await waitFor(() => {
      expect(screen.queryByRole('dialog')).toBeNull();
      expect(screen.getByText('陈实 · 2025 年度')).toBeTruthy();
      expect(screen.getByLabelText(/1 月已上传.*14 天/)).toBeTruthy();
    });
    expect(screen.queryByRole('alert')).toBeNull();
  });

  it('[PR #3 #3 E2E] cancels stale Month 1 replacement safely on cross-tab ACCOUNT_UPDATED when Month 1 changed or workspace vanished and NEVER overwrites remote file or another year', async () => {
    installInMemoryIndexedDb();
    const origBC = globalThis.BroadcastChannel;
    const listeners = new Set<(ev: MessageEvent) => void>();
    class MockBC {
      onmessage: ((ev: MessageEvent) => void) | null = null;
      private handler = (ev: MessageEvent) => this.onmessage?.(ev);
      constructor(_name: string) {
        listeners.add(this.handler);
      }
      postMessage(data: unknown) {
        for (const fn of listeners) {
          fn(new MessageEvent('message', { data }));
        }
      }
      close() {
        listeners.delete(this.handler);
      }
    }
    Object.defineProperty(globalThis, 'BroadcastChannel', {
      configurable: true,
      writable: true,
      value: MockBC,
    });

    try {
      const m1Initial = await makeCustomWorkbookFile({
        filename: '陈实-1月.xlsx',
        periodHeader: '2026年1月工作考评表',
        employeeName: '陈实',
        entries: { 1: { content: '【初版一月】本地原版 - 10', days: 10 } },
      });
      const m1LocalCandidate = await makeCustomWorkbookFile({
        filename: '陈实-1月.xlsx',
        periodHeader: '2026年1月工作考评表',
        employeeName: '陈实',
        entries: { 1: { content: '【本地待替换】新候选项 - 14', days: 14 } },
      });
      const m1RemoteTabInput = await buildMonthlyWorkbookFromOnlineDraft({
        year: 2026,
        month: 1,
        employeeName: '陈实',
        entries: { 1: { content: '【远端标签页已修改】不可被覆盖 - 20', days: 20 } },
      });
      const remote2026Pipeline = await runAnnualSynthesisPipeline({
        monthlyFiles: [m1RemoteTabInput],
      });

      const m1Year2025Input = await buildMonthlyWorkbookFromOnlineDraft({
        year: 2025,
        month: 1,
        employeeName: '陈实',
        entries: { 1: { content: '【2025年度独立月报】绝对不可被2026替换弹窗串写 - 17', days: 17 } },
      });
      const remote2025Pipeline = await runAnnualSynthesisPipeline({
        monthlyFiles: [m1Year2025Input],
      });

      render(<App />);
      await new Promise((r) => setTimeout(r, 30));

      // Upload M1 (10 days) and wait for auto-save to settle
      uploadViaSlot(1, m1Initial);
      await waitFor(() => {
        expect(screen.getByLabelText(/1 月已上传.*10 天/)).toBeTruthy();
      });
      await new Promise((r) => setTimeout(r, 240));

      // Trigger replacement modal for Month 1 (expectedExistingHash = hash of 10-day file)
      uploadViaSlot(1, m1LocalCandidate);
      const modal1 = await screen.findByRole('dialog');
      expect(modal1.textContent).toContain('确认替换已有月份文件');

      // Subcase 1: Another tab modifies Month 1 to 20-day version and broadcasts ACCOUNT_UPDATED
      const remoteChangedTs = Date.now() + 5000;
      const remoteModifiedState: PersistedAccountState = {
        schemaVersion: 1,
        accountScope: 'local-offline',
        selectedYear: 2026,
        activePartitionKey: 'year:2026',
        partitionsByKey: {
          'year:2026': {
            key: 'year:2026',
            label: '陈实 · 2026 年度',
            employeeName: '陈实',
            year: 2026,
            yearLocked: true,
            isFrozen: false,
            seedReports: [],
            monthlyFiles: [m1RemoteTabInput],
            filesByMonth: { 1: m1RemoteTabInput },
            priorFileName: null,
            priorBuffer: null,
            priorBaseline: null,
            meta: remote2026Pipeline.resolvedMeta,
            bundle: remote2026Pipeline.bundle,
            baseDisambiguation: remote2026Pipeline.disambiguation,
            disambiguation: remote2026Pipeline.disambiguation,
            selectedOptions: {},
            confirmedArbitrations: {},
            userDisambigPatches: [],
            llmDisambigPatch: null,
            llmSynthPatch: null,
            docFieldOverrides: {},
            segmentOverrides: {},
            draftsByMonth: {},
            ledger: remote2026Pipeline.ledger,
            updatedAt: remoteChangedTs,
          },
        },
        updatedAt: remoteChangedTs,
      };
      await saveAccountWorkspaceState(remoteModifiedState);

      const remoteChannel = new MockBC('itei_annual_account_sync_v1');
      remoteChannel.postMessage({
        type: 'ACCOUNT_UPDATED',
        accountScope: 'local-offline',
        updatedAt: remoteChangedTs,
        senderId: 'other-tab-pr3-3',
      });

      // Stale replacement modal MUST be invalidated automatically and remote 20-day file MUST stay intact!
      await waitFor(() => {
        expect(screen.queryByRole('dialog')).toBeNull();
        expect(screen.getByLabelText(/1 月已上传.*20 天/)).toBeTruthy();
        expect(screen.getByText(/本次替换已取消/)).toBeTruthy();
      });

      // Subcase 2: Open replacement modal again on 2026 M1, then another tab deletes 2026 leaving ONLY 2025!
      uploadViaSlot(1, m1LocalCandidate);
      const modal2 = await screen.findByRole('dialog');
      expect(modal2.textContent).toContain('确认替换已有月份文件');

      const remoteDeleted2026Ts = remoteChangedTs + 5000;
      const remoteOnly2025State: PersistedAccountState = {
        schemaVersion: 1,
        accountScope: 'local-offline',
        selectedYear: 2025,
        activePartitionKey: 'year:2025',
        partitionsByKey: {
          'year:2025': {
            key: 'year:2025',
            label: '陈实 · 2025 年度',
            employeeName: '陈实',
            year: 2025,
            yearLocked: true,
            isFrozen: false,
            seedReports: [],
            monthlyFiles: [m1Year2025Input],
            filesByMonth: { 1: m1Year2025Input },
            priorFileName: null,
            priorBuffer: null,
            priorBaseline: null,
            meta: remote2025Pipeline.resolvedMeta,
            bundle: remote2025Pipeline.bundle,
            baseDisambiguation: remote2025Pipeline.disambiguation,
            disambiguation: remote2025Pipeline.disambiguation,
            selectedOptions: {},
            confirmedArbitrations: {},
            userDisambigPatches: [],
            llmDisambigPatch: null,
            llmSynthPatch: null,
            docFieldOverrides: {},
            segmentOverrides: {},
            draftsByMonth: {},
            ledger: remote2025Pipeline.ledger,
            updatedAt: remoteDeleted2026Ts,
          },
        },
        updatedAt: remoteDeleted2026Ts,
      };
      await saveAccountWorkspaceState(remoteOnly2025State);

      remoteChannel.postMessage({
        type: 'ACCOUNT_UPDATED',
        accountScope: 'local-offline',
        updatedAt: remoteDeleted2026Ts,
        senderId: 'other-tab-pr3-3',
      });

      // Modal MUST cancel safely and NEVER fall back to overwriting 2025's 17-day Month 1!
      await waitFor(() => {
        expect(screen.queryByRole('dialog')).toBeNull();
        expect(screen.getByText('陈实 · 2025 年度')).toBeTruthy();
        expect(screen.getByLabelText(/1 月已上传.*17 天/)).toBeTruthy();
      });
    } finally {
      Object.defineProperty(globalThis, 'BroadcastChannel', {
        configurable: true,
        writable: true,
        value: origBC,
      });
    }
  });

  it('[PR #3 #4 E2E] keeps 2025 workspace locked to 2025 after deleting sole explicit-2025 file and later uploading yearless M3, without touching frozen 2026', async () => {
    const m1_2025 = await makeCustomWorkbookFile({
      filename: '2025-林远航-1月.xlsx',
      periodHeader: '2025年1月工作考评表',
      employeeName: '林远航',
      entries: { 1: { content: '【2025课题】一月显式年份记录 - 10', days: 10 } },
    });
    const m2_yearless = await makeCustomWorkbookFile({
      filename: '林远航-2月.xlsx',
      periodHeader: '2月工作考评表',
      employeeName: '林远航',
      entries: { 3: { content: '【2025二月无年份记录】横向标定联调 - 11', days: 11 } },
    });
    const m3_yearless = await makeCustomWorkbookFile({
      filename: '林远航-3月.xlsx',
      periodHeader: '3月工作考评表',
      employeeName: '林远航',
      entries: { 3: { content: '【2025三月无年份补传】样机稳定性复测 - 9', days: 9 } },
    });
    const m1_2026 = await makeCustomWorkbookFile({
      filename: '2026-林远航-1月.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '林远航',
      entries: { 6: { content: '【2026冻结基准】传感平台年度重构 - 16', days: 16 } },
    });

    render(<App />);

    // 1. Freeze 2026 年度 first
    const batchInput = screen.getByLabelText('批量选择月度考评表 .xlsx 文件');
    fireEvent.change(batchInput, { target: { files: [m1_2026] } });
    await waitFor(() => {
      expect(screen.getByText('林远航 · 2026 年度')).toBeTruthy();
    });
    await completeThreeStageFreeze();
    await waitFor(() => {
      expect(screen.getByText(/林远航 · 2026 年度（已传 1 个月，共 16 天）/)).toBeTruthy();
      expect(screen.getByText('已冻结')).toBeTruthy();
    });

    // 2. Switch to 2025 年度 and upload explicit 2025 M1 + yearless M2
    switchSummaryYear(2025);
    await waitFor(() => {
      const landing = screen.getByRole('main', { name: '上传月度工作总结' });
      expect(within(landing).getByText('2025 年度')).toBeTruthy();
    });

    fireEvent.change(screen.getByLabelText('批量选择月度考评表 .xlsx 文件'), {
      target: { files: [m1_2025, m2_yearless] },
    });
    await waitFor(() => {
      const landing = screen.getByRole('main', { name: '上传月度工作总结' });
      expect(within(landing).getByText('林远航 · 2025 年度')).toBeTruthy();
      expect(within(landing).getByText('已上传 2 / 12 个月（尚缺 10 个月）')).toBeTruthy();
    });

    // 3. Delete sole explicit-2025 file (M1) via hover popover
    const m1Cell = screen.getByLabelText(/1 月已上传.*10 天/);
    fireEvent.mouseEnter(m1Cell.parentElement!);
    const tooltip = screen.getByRole('tooltip', { name: '1 月文件信息' });
    fireEvent.click(within(tooltip).getByRole('button', { name: /移除/ }));

    await waitFor(() => {
      const landing = screen.getByRole('main', { name: '上传月度工作总结' });
      expect(within(landing).getByText('林远航 · 2025 年度')).toBeTruthy();
      expect(within(landing).getByText('已上传 1 / 12 个月（尚缺 11 个月）')).toBeTruthy();
      expect(screen.getByLabelText(/^2 月已上传.*11 天/)).toBeTruthy();
      expect(screen.getByRole('button', { name: /^1 月未上传/ })).toBeTruthy();
    });

    // 4. Later upload yearless M3 -> MUST stay permanently 2025 年度 (M2 + M3 = 20 days), NEVER drift to 2026!
    uploadViaSlot(3, m3_yearless);
    await waitFor(() => {
      const landing = screen.getByRole('main', { name: '上传月度工作总结' });
      expect(within(landing).getByText('林远航 · 2025 年度')).toBeTruthy();
      expect(within(landing).getByText('已上传 2 / 12 个月（尚缺 10 个月）')).toBeTruthy();
      expect(screen.getByLabelText(/^2 月已上传.*11 天/)).toBeTruthy();
      expect(screen.getByLabelText(/^3 月已上传.*9 天/)).toBeTruthy();
    });

    // 5. Frozen 2026 年度 MUST remain untouched!
    switchSummaryYear(2026);
    await waitFor(() => {
      expect(screen.getByText(/林远航 · 2026 年度（已传 1 个月，共 16 天）/)).toBeTruthy();
      expect(screen.getByText('已冻结')).toBeTruthy();
      expect(screen.getByLabelText('仪综所年度考核表正文').textContent).toContain('2026冻结基准');
    });
  });

  it('[Audit P2-4] serializes mixed invalid-filename + cross-year/person rejection + duplicate-hash + same-month-conflict batch modals to one dialog at a time and dismisses strictly one per Escape', async () => {
    const m1Initial = await makeCustomWorkbookFile({
      filename: '林远航-1月.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '林远航',
      entries: { 1: { content: '【基线一月】初始版本 - 10', days: 10 } },
    });
    const m2Valid = await makeCustomWorkbookFile({
      filename: '林远航-2月.xlsx',
      periodHeader: '2026年2月工作考评表',
      employeeName: '林远航',
      entries: { 6: { content: '【二月新增】平台联调 - 8', days: 8 } },
    });
    const m1Conflict = await makeCustomWorkbookFile({
      filename: '林远航-1月.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '林远航',
      entries: { 1: { content: '【新版一月】不同内容冲突版本 - 14', days: 14 } },
    });
    const m3WrongPerson = await makeCustomWorkbookFile({
      filename: '周明轩-3月.xlsx',
      periodHeader: '2026年3月工作考评表',
      employeeName: '周明轩',
      entries: { 6: { content: '【非本人三月】应被拦截 - 12', days: 12 } },
    });
    const badFile = new File([new Uint8Array([80, 75, 3, 4])], '草稿.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });

    render(<App />);

    const batchInput = screen.getByLabelText('批量选择月度考评表 .xlsx 文件');
    fireEvent.change(batchInput, { target: { files: [m1Initial] } });
    await waitFor(() => {
      expect(screen.getByLabelText(/1 月已上传.*10 天/)).toBeTruthy();
    });

    // Mixed batch: invalid filename + cross-person rejection + valid M2 + duplicate-hash M1 + different-hash conflicting M1
    fireEvent.change(batchInput, {
      target: { files: [badFile, m3WrongPerson, m2Valid, m1Initial, m1Conflict] },
    });

    // Wait until the valid M2 has finished ingesting & flushBatchModals() has populated all queues
    await waitFor(() => {
      expect(screen.getByText('林远航-2月')).toBeTruthy();
    });

    // 1. Strictly ONE dialog mounted at a time: invalid-filename modal first
    expect(screen.getAllByRole('dialog')).toHaveLength(1);
    expect(document.querySelectorAll('.itei-modal-backdrop')).toHaveLength(1);
    expect(screen.getByRole('dialog').textContent).toContain('批量上传文件名不符合规范');
    expect(screen.getByRole('dialog').textContent).toContain('草稿.xlsx');

    // First Escape dismisses ONLY invalid-filename modal, revealing uploadRejections modal
    fireEvent.keyDown(window, { key: 'Escape' });
    await waitFor(() => {
      expect(screen.getAllByRole('dialog')).toHaveLength(1);
      expect(document.querySelectorAll('.itei-modal-backdrop')).toHaveLength(1);
      expect(screen.getByRole('dialog').textContent).toContain('以下月报因人员或年度不符已被拦截');
      expect(screen.getByRole('dialog').textContent).toContain('周明轩');
    });

    // Second Escape dismisses ONLY uploadRejections modal, revealing duplicate-hash modal
    fireEvent.keyDown(window, { key: 'Escape' });
    await waitFor(() => {
      expect(screen.getAllByRole('dialog')).toHaveLength(1);
      expect(document.querySelectorAll('.itei-modal-backdrop')).toHaveLength(1);
      expect(screen.getByRole('dialog').textContent).toContain('检测到重复文件，已自动拦截');
    });

    // Third Escape dismisses ONLY duplicate-hash modal, revealing month-replacement modal
    fireEvent.keyDown(window, { key: 'Escape' });
    await waitFor(() => {
      expect(screen.getAllByRole('dialog')).toHaveLength(1);
      expect(document.querySelectorAll('.itei-modal-backdrop')).toHaveLength(1);
      expect(screen.getByRole('dialog').textContent).toContain('确认替换已有月份文件');
    });

    // Fourth Escape dismisses the replacement modal cleanly
    fireEvent.keyDown(window, { key: 'Escape' });
    await waitFor(() => {
      expect(screen.queryAllByRole('dialog')).toHaveLength(0);
      expect(document.querySelectorAll('.itei-modal-backdrop')).toHaveLength(0);
    });
  });

  it('[Plan B] displays viewer.name in top bar while locking workspace owner strictly to the first uploaded report (never force-locking to viewer.name)', async () => {
    const viewerPayload: Record<string, unknown> = {
      authenticated: true,
      subject: 'user-admin',
      username: 'admin',
      name: '管理员',
      role: 'admin',
    };
    vi.spyOn(globalThis, 'fetch').mockImplementation(async (input) => {
      const url = typeof input === 'string' ? input : input.toString();
      if (url.includes('/api/annual/health')) {
        return new Response(
          JSON.stringify({
            ok: true,
            llmConfigured: false,
            activeProvider: 'offline-deterministic',
            viewer: viewerPayload,
          }),
          { status: 200, headers: { 'Content-Type': 'application/json' } },
        );
      }
      return new Response('Not Found', { status: 404 });
    });

    const zhangM1 = await makeCustomWorkbookFile({
      filename: '张明-1月.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '张明',
      entries: { 1: { content: '【重点课题】张明一月研发进展 - 10', days: 10 } },
    });
    const liM2 = await makeCustomWorkbookFile({
      filename: '李华-2月.xlsx',
      periodHeader: '2026年2月工作考评表',
      employeeName: '李华',
      entries: { 1: { content: '【跨人干扰】李华二月记录 - 12', days: 12 } },
    });

    // 1. Top bar displays viewer.name ('管理员'), AND uploading 张明 into empty workspace succeeds and locks workspace to 张明
    render(<App />);
    await waitFor(() => {
      expect(screen.getByLabelText('当前已登录账号').textContent).toBe('管理员');
    });

    uploadViaSlot(1, zhangM1);
    await waitFor(() => {
      expect(screen.getByText('张明 · 2026 年度')).toBeTruthy();
      expect(screen.getByText('张明-1月')).toBeTruthy();
    });
    expect(screen.queryByRole('dialog')).toBeNull();
    expect(screen.getByLabelText('当前已登录账号').textContent).toBe('管理员');
    expect(screen.getByText('已上传 1 / 12 个月（尚缺 11 个月）')).toBeTruthy();

    // 2. Subsequently uploading a second person's report (李华) into the same year workspace IS STILL REJECTED against owner 张明
    uploadViaSlot(2, liM2);
    const rejectDialog = await screen.findByRole('dialog');
    expect(rejectDialog.textContent).toContain('以下月报因人员或年度不符已被拦截');
    expect(rejectDialog.textContent).toContain('李华');
    expect(rejectDialog.textContent).toContain('张明');
    fireEvent.click(within(rejectDialog).getByRole('button', { name: '我知道了' }));
    expect(screen.queryByRole('dialog')).toBeNull();
    expect(screen.getByText('已上传 1 / 12 个月（尚缺 11 个月）')).toBeTruthy();
    expect(screen.getByLabelText('当前已登录账号').textContent).toBe('管理员');
  });

  it('[Batch C2] enforces full-page ITEINav login gate on 401/403/unauthenticated health, sanitizes unsafe loginUrl, hides calendar & year switcher, and recovers on re-probe', async () => {
    const onNavigateToUrl = vi.fn();
    let healthResponder: () => Response = () => new Response('Unauthorized', { status: 401 });

    vi.spyOn(globalThis, 'fetch').mockImplementation(async (input) => {
      const url = typeof input === 'string' ? input : input.toString();
      if (url.includes('/api/annual/health')) {
        return healthResponder();
      }
      return new Response('Not Found', { status: 404 });
    });

    // Case 1: HTTP 401 -> full-page login gate, hides 12-slot upload calendar & year switcher
    const mount401 = render(<App onNavigateToUrl={onNavigateToUrl} />);
    const gate401 = await screen.findByRole('main', { name: 'ITEINav 身份认证门禁' });
    expect(within(gate401).getByText('请通过 ITEINav 登录后使用')).toBeTruthy();
    expect(screen.queryByRole('main', { name: '上传月度工作总结' })).toBeNull();
    expect(screen.queryByText('一、上传月度工作总结')).toBeNull();
    expect(screen.queryByLabelText('批量选择月度考评表 .xlsx 文件')).toBeNull();
    expect(screen.queryByLabelText('切换汇总年度')).toBeNull();
    expect(screen.queryByRole('button', { name: /退出登录/ })).toBeNull();

    fireEvent.click(within(gate401).getByRole('button', { name: '前往 ITEINav 登录' }));
    expect(onNavigateToUrl).toHaveBeenCalledWith('/sign-in');
    mount401.unmount();

    // Case 2: 200 authenticated: false with unsafe phishing loginUrl -> sanitized back to '/sign-in'
    onNavigateToUrl.mockClear();
    healthResponder = () =>
      new Response(
        JSON.stringify({
          ok: true,
          viewer: { authenticated: false, code: 'unauthorized' },
          auth: { loginUrl: 'https://evil.example/phish', logoutUrl: '//evil.example/out' },
        }),
        { status: 200, headers: { 'Content-Type': 'application/json' } },
      );

    const mountAnon = render(<App onNavigateToUrl={onNavigateToUrl} />);
    const gateAnon = await screen.findByRole('main', { name: 'ITEINav 身份认证门禁' });
    expect(within(gateAnon).getByText('请通过 ITEINav 登录后使用')).toBeTruthy();
    expect(screen.queryByRole('main', { name: '上传月度工作总结' })).toBeNull();
    expect(screen.queryByLabelText('切换汇总年度')).toBeNull();

    fireEvent.click(within(gateAnon).getByRole('button', { name: '前往 ITEINav 登录' }));
    expect(onNavigateToUrl).toHaveBeenCalledWith('/sign-in');

    // Re-probe returning forbidden_role with safe same-origin relative loginUrl
    onNavigateToUrl.mockClear();
    healthResponder = () =>
      new Response(
        JSON.stringify({
          ok: true,
          viewer: { authenticated: false, code: 'forbidden_role' },
          auth: { loginUrl: '/auth/sign-in?next=%2Fannual' },
        }),
        { status: 200, headers: { 'Content-Type': 'application/json' } },
      );
    fireEvent.click(within(gateAnon).getByRole('button', { name: '重新检测登录状态' }));
    await waitFor(() => {
      expect(screen.getByText('当前账号暂无访问权限')).toBeTruthy();
    });
    fireEvent.click(screen.getByRole('button', { name: '前往 ITEINav 登录' }));
    expect(onNavigateToUrl).toHaveBeenCalledWith('/auth/sign-in?next=%2Fannual');

    // Re-probe after user logs in -> gate clears and landing + year switcher appear
    healthResponder = () =>
      new Response(
        JSON.stringify({
          ok: true,
          viewer: {
            authenticated: true,
            subject: 'chenshi@itei.cn',
            username: 'chenshi',
            name: '陈实',
            email: 'chenshi@itei.cn',
            role: 'user',
          },
          auth: { loginUrl: '/sign-in', logoutUrl: '/logout' },
        }),
        { status: 200, headers: { 'Content-Type': 'application/json' } },
      );
    fireEvent.click(screen.getByRole('button', { name: '重新检测登录状态' }));
    await waitFor(() => {
      expect(screen.queryByRole('main', { name: 'ITEINav 身份认证门禁' })).toBeNull();
      expect(screen.getByRole('main', { name: '上传月度工作总结' })).toBeTruthy();
      expect(screen.getByLabelText('切换汇总年度')).toBeTruthy();
      expect(screen.getByLabelText('当前已登录账号').textContent).toBe('陈实');
    });
    mountAnon.unmount();

    // Case 3: HTTP 403 / code: 'account_disabled' with protocol-relative '//evil.example' loginUrl
    onNavigateToUrl.mockClear();
    healthResponder = () =>
      new Response(
        JSON.stringify({
          ok: false,
          error: { code: 'account_disabled' },
          auth: { loginUrl: '//evil.example/bypass' },
        }),
        { status: 403, headers: { 'Content-Type': 'application/json' } },
      );

    const mountDisabled403 = render(<App onNavigateToUrl={onNavigateToUrl} />);
    const gateDisabled = await screen.findByRole('main', { name: 'ITEINav 身份认证门禁' });
    expect(within(gateDisabled).getByText('当前账号已停用或未激活')).toBeTruthy();
    expect(screen.queryByRole('main', { name: '上传月度工作总结' })).toBeNull();
    expect(screen.queryByLabelText('切换汇总年度')).toBeNull();
    fireEvent.click(within(gateDisabled).getByRole('button', { name: '前往 ITEINav 登录' }));
    expect(onNavigateToUrl).toHaveBeenCalledWith('/sign-in');
    mountDisabled403.unmount();

    // Case 4: HTTP 200 viewer.code: 'account_disabled' with backslash '/\\evil.example'
    onNavigateToUrl.mockClear();
    healthResponder = () =>
      new Response(
        JSON.stringify({
          ok: true,
          viewer: { authenticated: false, code: 'account_disabled' },
          auth: { loginUrl: '/\\evil.example/phish' },
        }),
        { status: 200, headers: { 'Content-Type': 'application/json' } },
      );

    render(<App onNavigateToUrl={onNavigateToUrl} />);
    const gateDisabled200 = await screen.findByRole('main', { name: 'ITEINav 身份认证门禁' });
    expect(within(gateDisabled200).getByText('当前账号已停用或未激活')).toBeTruthy();
    fireEvent.click(within(gateDisabled200).getByRole('button', { name: '前往 ITEINav 登录' }));
    expect(onNavigateToUrl).toHaveBeenCalledWith('/sign-in');
  });

  it('[Batch C2] executes OWASP secure logout: purges IndexedDB, broadcasts ACCOUNT_CLEARED, clears sessionStorage, POSTs /api/annual/logout, and navigates to /logout', async () => {
    const idbHarness = installInMemoryIndexedDb();
    const origBC = globalThis.BroadcastChannel;
    const postedMessages: unknown[] = [];
    class SpyBroadcastChannel {
      onmessage: ((ev: MessageEvent) => void) | null = null;
      constructor(_name: string) {}
      postMessage(data: unknown) {
        postedMessages.push(data);
      }
      close() {}
    }
    Object.defineProperty(globalThis, 'BroadcastChannel', {
      configurable: true,
      writable: true,
      value: SpyBroadcastChannel,
    });

    try {
      const subject = 'chenshi@itei.cn';
      const expectedScope = normalizeAccountScope(subject);
      const expectedDbName = getAccountDbName(expectedScope);

      // Seed persisted IndexedDB workspace for 陈实
      const m3Input = await buildMonthlyWorkbookFromOnlineDraft({
        year: 2026,
        month: 3,
        employeeName: '陈实',
        entries: { 1: { content: '【涉密传感课题】陈实账号本地持久化内容 - 15', days: 15 } },
      });
      const seededPipeline = await runAnnualSynthesisPipeline({ monthlyFiles: [m3Input] });
      const seededState: PersistedAccountState = {
        schemaVersion: 1,
        accountScope: expectedScope,
        selectedYear: 2026,
        activePartitionKey: 'year:2026',
        hasEnteredWorkbench: true,
        partitionsByKey: {
          'year:2026': {
            key: 'year:2026',
            label: '陈实 · 2026 年度',
            employeeName: '陈实',
            year: 2026,
            yearLocked: true,
            isFrozen: true,
            seedReports: [],
            monthlyFiles: [m3Input],
            filesByMonth: { 3: m3Input },
            priorFileName: null,
            priorBuffer: null,
            priorBaseline: null,
            meta: seededPipeline.resolvedMeta,
            bundle: seededPipeline.bundle,
            baseDisambiguation: seededPipeline.disambiguation,
            disambiguation: seededPipeline.disambiguation,
            selectedOptions: {},
            confirmedArbitrations: {},
            userDisambigPatches: [],
            llmDisambigPatch: null,
            llmSynthPatch: null,
            docFieldOverrides: {},
            segmentOverrides: {},
            draftsByMonth: {},
            ledger: seededPipeline.ledger,
            updatedAt: Date.now(),
          },
        },
        updatedAt: Date.now(),
      };
      await saveAccountWorkspaceState(seededState);
      expect(await loadAccountWorkspaceState(expectedScope)).not.toBeNull();

      const logoutCalls: Array<{ url: string; method?: string }> = [];
      let logoutResponseFactory: () => Promise<Response> = async () =>
        new Response(JSON.stringify({ ok: true, logoutUrl: '/logout' }), {
          status: 200,
          headers: { 'Content-Type': 'application/json' },
        });

      vi.spyOn(globalThis, 'fetch').mockImplementation(async (input, init) => {
        const url = typeof input === 'string' ? input : input.toString();
        if (url.includes('/api/annual/health')) {
          return new Response(
            JSON.stringify({
              ok: true,
              llmConfigured: false,
              activeProvider: 'offline-deterministic',
              auth: { loginUrl: '/sign-in', logoutUrl: '/logout' },
              viewer: {
                authenticated: true,
                subject,
                username: 'chenshi',
                name: '陈实',
                email: subject,
                role: 'user',
              },
            }),
            { status: 200, headers: { 'Content-Type': 'application/json' } },
          );
        }
        if (url.includes('/api/annual/logout')) {
          logoutCalls.push({ url, method: init?.method });
          return logoutResponseFactory();
        }
        return new Response('Not Found', { status: 404 });
      });

      const onNavigateToUrl = vi.fn();
      const firstMount = render(<App onNavigateToUrl={onNavigateToUrl} />);

      await waitFor(() => {
        expect(screen.getByLabelText('当前已登录账号').textContent).toBe('陈实');
        expect(screen.getByLabelText('仪综所年度考核表正文').textContent).toContain('涉密传感课题');
      });
      expect(window.sessionStorage.getItem('itei-annual-active-subject')).toBe(subject);

      const logoutBtn = screen.getByRole('button', { name: '退出登录' });
      fireEvent.click(logoutBtn);

      await waitFor(() => {
        expect(onNavigateToUrl).toHaveBeenCalledWith('/logout');
      });

      // 1. Account IndexedDB purged
      expect(idbHarness.deleteCalls).toContain(expectedDbName);
      expect(await loadAccountWorkspaceState(expectedScope)).toBeNull();

      // 2. BroadcastChannel notified other tabs with ACCOUNT_CLEARED
      expect(postedMessages).toContainEqual(
        expect.objectContaining({
          type: 'ACCOUNT_CLEARED',
          accountScope: expectedScope,
          senderId: expect.any(String),
        }),
      );

      // 3. sessionStorage active subject removed
      expect(window.sessionStorage.getItem('itei-annual-active-subject')).toBeNull();

      // 4. POST /api/annual/logout called
      expect(logoutCalls).toEqual([{ url: '/api/annual/logout', method: 'POST' }]);

      // 5. Auth gate active and previous user data wiped from DOM
      expect(screen.getByRole('main', { name: 'ITEINav 身份认证门禁' })).toBeTruthy();
      expect(screen.queryByLabelText('仪综所年度考核表正文')).toBeNull();
      expect(document.body.textContent).not.toContain('涉密传感课题');
      firstMount.unmount();

      // Verify unsafe logoutUrl & network failure still fall back safely to '/logout'
      await saveAccountWorkspaceState(seededState);
      onNavigateToUrl.mockClear();
      logoutCalls.length = 0;
      logoutResponseFactory = async () =>
        new Response(JSON.stringify({ ok: true, logoutUrl: 'https://evil.example/logout' }), {
          status: 200,
          headers: { 'Content-Type': 'application/json' },
        });

      const secondMount = render(<App onNavigateToUrl={onNavigateToUrl} />);
      await waitFor(() => {
        expect(screen.getByLabelText('当前已登录账号').textContent).toBe('陈实');
      });
      fireEvent.click(screen.getByRole('button', { name: '退出登录' }));
      await waitFor(() => {
        expect(onNavigateToUrl).toHaveBeenCalledWith('/logout');
      });
      expect(await loadAccountWorkspaceState(expectedScope)).toBeNull();
      secondMount.unmount();

      // Network failure on POST /api/annual/logout must never block client purge or /logout redirect
      await saveAccountWorkspaceState(seededState);
      onNavigateToUrl.mockClear();
      logoutCalls.length = 0;
      logoutResponseFactory = async () => {
        throw new Error('network down');
      };

      const thirdMount = render(<App onNavigateToUrl={onNavigateToUrl} />);
      await waitFor(() => {
        expect(screen.getByLabelText('当前已登录账号').textContent).toBe('陈实');
      });
      fireEvent.click(screen.getByRole('button', { name: '退出登录' }));
      await waitFor(() => {
        expect(onNavigateToUrl).toHaveBeenCalledWith('/logout');
      });
      expect(await loadAccountWorkspaceState(expectedScope)).toBeNull();
      expect(window.sessionStorage.getItem('itei-annual-active-subject')).toBeNull();
      thirdMount.unmount();
    } finally {
      Object.defineProperty(globalThis, 'BroadcastChannel', {
        configurable: true,
        writable: true,
        value: origBC,
      });
    }
  });

  it('[Audit2 P1-1] chains 3 different-hash Month 1 files cleanly, disables replacement modal buttons and ignores double-click/Escape while processing', async () => {
    const m1V1 = await makeCustomWorkbookFile({
      filename: '陈实-1月.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '陈实',
      entries: { 1: { content: '【24工业MEMS】第一版一月任务 - 10', days: 10 } },
    });
    const m1V2 = await makeCustomWorkbookFile({
      filename: '陈实-01.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '陈实',
      entries: { 1: { content: '【24工业MEMS】第二版一月修订 - 14', days: 14 } },
    });
    const m1V3 = await makeCustomWorkbookFile({
      filename: '2026-陈实-1月.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '陈实',
      entries: { 1: { content: '【24工业MEMS】第三版一月终稿 - 19', days: 19 } },
    });

    render(<App />);

    fireEvent.change(screen.getByLabelText('批量选择月度考评表 .xlsx 文件'), {
      target: { files: [m1V1, m1V2, m1V3] },
    });

    // V1 lands immediately (10 days); V2 & V3 are queued in replacement modal
    const firstDialog = await screen.findByRole('dialog');
    expect(firstDialog.textContent).toContain('确认替换已有月份文件');
    expect(firstDialog.textContent).toContain('还有 1 份同月份文件待逐一确认');
    expect(screen.getByLabelText(/1 月已上传.*10 天/)).toBeTruthy();

    const confirmBtn1 = within(firstDialog).getByRole('button', { name: '确认替换' }) as HTMLButtonElement;
    const cancelBtn1 = within(firstDialog).getByRole('button', { name: '取消保留原文件' }) as HTMLButtonElement;

    // Double-click 确认替换 + Escape + cancel while V2 replacement is in-flight -> MUST NOT drop or cancel V3!
    fireEvent.click(confirmBtn1);
    expect(confirmBtn1.disabled).toBe(true);
    expect(cancelBtn1.disabled).toBe(true);
    fireEvent.click(confirmBtn1);
    fireEvent.click(cancelBtn1);
    fireEvent.keyDown(window, { key: 'Escape' });

    // V2 completes cleanly -> 14 days applied, V3 now promoted to index 0 with re-enabled buttons & no remaining subnote
    await waitFor(() => {
      expect(screen.getByLabelText(/1 月已上传.*14 天/)).toBeTruthy();
      const secondDialog = screen.getByRole('dialog');
      expect(secondDialog.textContent).not.toContain('还有 1 份同月份文件待逐一确认');
      const btn = within(secondDialog).getByRole('button', { name: '确认替换' }) as HTMLButtonElement;
      expect(btn.disabled).toBe(false);
    });
    expect(screen.queryByRole('alert')).toBeNull();

    // Confirm V3 -> cleanly applies 19 days without hash-mismatch cancellation!
    const secondDialog = screen.getByRole('dialog');
    fireEvent.click(within(secondDialog).getByRole('button', { name: '确认替换' }));

    await waitFor(() => {
      expect(screen.queryByRole('dialog')).toBeNull();
      expect(screen.getByLabelText(/1 月已上传.*19 天/)).toBeTruthy();
    });
    expect(screen.queryByRole('alert')).toBeNull();
  });

  it('[Audit2 P1-4 & P2-7] preserves authenticated session and unsaved edit on transient 503/identity_unavailable/access_unavailable, and keeps unauthenticated auth gate locked on network error/5xx/missing viewer', async () => {
    const idbHarness = installInMemoryIndexedDb();
    const subject = 'chenshi@itei.cn';
    const scope = normalizeAccountScope(subject);

    let healthResponder: () => Promise<Response> = async () =>
      new Response(
        JSON.stringify({
          ok: true,
          llmConfigured: false,
          activeProvider: 'offline-deterministic',
          auth: { loginUrl: '/sign-in', logoutUrl: '/logout' },
          viewer: {
            authenticated: true,
            subject,
            username: 'chenshi',
            name: '陈实',
            email: subject,
            role: 'user',
          },
        }),
        { status: 200, headers: { 'Content-Type': 'application/json' } },
      );

    vi.spyOn(globalThis, 'fetch').mockImplementation((input) => {
      const url = typeof input === 'string' ? input : input.toString();
      if (url.includes('/api/annual/health')) {
        return healthResponder();
      }
      return Promise.resolve(new Response('Not Found', { status: 404 }));
    });

    // Part A: Authenticated user receiving transient identity_unavailable / access_unavailable / 503
    const authMount = render(<App />);
    await waitFor(() => {
      expect(screen.getByLabelText('当前已登录账号').textContent).toBe('陈实');
    });

    const m1 = await makeCustomWorkbookFile({
      filename: '陈实-1月.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '陈实',
      entries: { 1: { content: '【24工业MEMS】一月测试数据 - 12', days: 12 } },
    });
    await uploadOnLandingAndEnter([m1]);
    await waitFor(() => {
      expect(screen.getByLabelText('仪综所年度考核表正文')).toBeTruthy();
    });

    // Make an inline edit so a debounced auto-save is pending
    const unsavedText = '瞬时后端波动期间绝对不能丢失的自评定稿。';
    fireEvent.click(screen.getByTitle('点击编辑「自我评价」'));
    fireEvent.change(screen.getByLabelText(/编辑：自我评价/), {
      target: { value: unsavedText },
    });
    fireEvent.click(screen.getByRole('button', { name: '完成修改' }));

    Object.defineProperty(document, 'visibilityState', {
      configurable: true,
      get: () => 'visible',
    });

    // Transient 200 with code: 'identity_unavailable'
    healthResponder = async () =>
      new Response(
        JSON.stringify({
          ok: true,
          viewer: { authenticated: false, code: 'identity_unavailable' },
        }),
        { status: 200, headers: { 'Content-Type': 'application/json' } },
      );
    fireEvent(document, new Event('visibilitychange'));
    await new Promise((r) => setTimeout(r, 30));

    expect(screen.queryByRole('main', { name: 'ITEINav 身份认证门禁' })).toBeNull();
    expect(screen.getByLabelText('当前已登录账号').textContent).toBe('陈实');
    expect(screen.getByLabelText('仪综所年度考核表正文').textContent).toContain(unsavedText);

    // Transient 200 with code: 'access_unavailable'
    healthResponder = async () =>
      new Response(
        JSON.stringify({
          ok: true,
          viewer: { authenticated: false, code: 'access_unavailable' },
        }),
        { status: 200, headers: { 'Content-Type': 'application/json' } },
      );
    fireEvent(document, new Event('visibilitychange'));
    await new Promise((r) => setTimeout(r, 30));

    expect(screen.queryByRole('main', { name: 'ITEINav 身份认证门禁' })).toBeNull();
    expect(screen.getByLabelText('当前已登录账号').textContent).toBe('陈实');

    // Transient HTTP 503
    healthResponder = async () =>
      new Response(JSON.stringify({ ok: false }), {
        status: 503,
        headers: { 'Content-Type': 'application/json' },
      });
    fireEvent(document, new Event('visibilitychange'));

    // Pending auto-save MUST still complete and persist the edit under authenticated scope!
    await waitFor(() => {
      expect(screen.getByText('已自动保存')).toBeTruthy();
    });
    expect(screen.queryByRole('main', { name: 'ITEINav 身份认证门禁' })).toBeNull();
    const persistedAfterOutage = await loadAccountWorkspaceState(scope);
    expect(persistedAfterOutage?.partitionsByKey['year:2026']?.docFieldOverrides.selfEvaluation).toBe(
      unsavedText,
    );
    authMount.unmount();

    // Part B: Unauthenticated user behind authGateState clicking 重新检测登录状态 during network error / 503 / 200 missing viewer
    window.sessionStorage.clear();
    idbHarness.openCalls.length = 0;
    healthResponder = async () => new Response('Unauthorized', { status: 401 });

    const gateMount = render(<App />);
    const gate = await screen.findByRole('main', { name: 'ITEINav 身份认证门禁' });
    expect(within(gate).getByText('请通过 ITEINav 登录后使用')).toBeTruthy();
    expect(idbHarness.openCalls).toHaveLength(0);

    // 1. Network failure on re-probe -> stays locked, does NOT flip to local-offline (zero IDB opens)
    healthResponder = async () => {
      throw new Error('offline network');
    };
    fireEvent.click(within(gate).getByRole('button', { name: '重新检测登录状态' }));
    await new Promise((r) => setTimeout(r, 50));
    expect(screen.getByRole('main', { name: 'ITEINav 身份认证门禁' })).toBeTruthy();
    expect(idbHarness.openCalls).toHaveLength(0);

    // 2. HTTP 503 on re-probe -> stays locked, zero IDB opens
    healthResponder = async () => new Response('Service Unavailable', { status: 503 });
    fireEvent.click(screen.getByRole('button', { name: '重新检测登录状态' }));
    await new Promise((r) => setTimeout(r, 50));
    expect(screen.getByRole('main', { name: 'ITEINav 身份认证门禁' })).toBeTruthy();
    expect(idbHarness.openCalls).toHaveLength(0);

    // 3. HTTP 200 missing viewer -> stays locked, MUST NOT clear authGateState or flip to local-offline
    healthResponder = async () =>
      new Response(JSON.stringify({ ok: true }), {
        status: 200,
        headers: { 'Content-Type': 'application/json' },
      });
    fireEvent.click(screen.getByRole('button', { name: '重新检测登录状态' }));
    await new Promise((r) => setTimeout(r, 50));
    expect(screen.getByRole('main', { name: 'ITEINav 身份认证门禁' })).toBeTruthy();
    expect(screen.queryByRole('main', { name: '上传月度工作总结' })).toBeNull();
    expect(idbHarness.openCalls).toHaveLength(0);
    gateMount.unmount();
  });

  it('[Audit2 P1-5] cross-tab ACCOUNT_UPDATED switching selectedYear 2026 -> 2025 invalidates open 2026 replacement modal and aborts in-flight 2026 file read', async () => {
    installInMemoryIndexedDb();
    const origBC = globalThis.BroadcastChannel;
    const listeners = new Set<(ev: MessageEvent) => void>();
    class MockBC {
      onmessage: ((ev: MessageEvent) => void) | null = null;
      private handler = (ev: MessageEvent) => this.onmessage?.(ev);
      constructor(_name: string) {
        listeners.add(this.handler);
      }
      postMessage(data: unknown) {
        for (const fn of listeners) {
          fn(new MessageEvent('message', { data }));
        }
      }
      close() {
        listeners.delete(this.handler);
      }
    }
    Object.defineProperty(globalThis, 'BroadcastChannel', {
      configurable: true,
      writable: true,
      value: MockBC,
    });

    try {
      const m1_2026 = await makeCustomWorkbookFile({
        filename: '陈实-1月.xlsx',
        periodHeader: '2026年1月工作考评表',
        employeeName: '陈实',
        entries: { 1: { content: '【2026一月】原版内容 - 10', days: 10 } },
      });
      const m1_2026Candidate = await makeCustomWorkbookFile({
        filename: '陈实-1月.xlsx',
        periodHeader: '2026年1月工作考评表',
        employeeName: '陈实',
        entries: { 1: { content: '【2026一月】候选项内容 - 15', days: 15 } },
      });
      const m2_2026Yearless = await makeCustomWorkbookFile({
        filename: '陈实-2月.xlsx',
        periodHeader: '2月工作考评表',
        employeeName: '陈实',
        entries: { 6: { content: '【2026在途读取】绝对不可落入2025 - 13', days: 13 } },
      });

      const m1_2025Input = await buildMonthlyWorkbookFromOnlineDraft({
        year: 2025,
        month: 1,
        employeeName: '陈实',
        entries: { 1: { content: '【2025一月】独立年度记录 - 17', days: 17 } },
      });
      const pipe2025 = await runAnnualSynthesisPipeline({ monthlyFiles: [m1_2025Input] });

      render(<App />);
      await new Promise((r) => setTimeout(r, 30));

      // Seed 2026 Month 1 and let auto-save persist to IndexedDB
      uploadViaSlot(1, m1_2026);
      await waitFor(() => {
        expect(screen.getByLabelText(/1 月已上传.*10 天/)).toBeTruthy();
      });
      await new Promise((r) => setTimeout(r, 240));

      const persisted2026 = await loadAccountWorkspaceState('local-offline');
      expect(persisted2026?.partitionsByKey['year:2026']).toBeDefined();

      // Part 1: Open 2026 Month 1 replacement modal, then remote tab switches selectedYear to 2025
      // WHILE KEEPING year:2026 intact with the SAME Month 1 hash!
      uploadViaSlot(1, m1_2026Candidate);
      const replaceModal = await screen.findByRole('dialog');
      expect(replaceModal.textContent).toContain('确认替换已有月份文件');

      const switchTs1 = Date.now() + 5000;
      const synced2025Selected: PersistedAccountState = {
        schemaVersion: 1,
        accountScope: 'local-offline',
        selectedYear: 2025,
        activePartitionKey: 'year:2025',
        partitionsByKey: {
          'year:2026': persisted2026!.partitionsByKey['year:2026'],
          'year:2025': {
            key: 'year:2025',
            label: '陈实 · 2025 年度',
            employeeName: '陈实',
            year: 2025,
            yearLocked: true,
            isFrozen: false,
            seedReports: [],
            monthlyFiles: [m1_2025Input],
            filesByMonth: { 1: m1_2025Input },
            priorFileName: null,
            priorBuffer: null,
            priorBaseline: null,
            meta: pipe2025.resolvedMeta,
            bundle: pipe2025.bundle,
            baseDisambiguation: pipe2025.disambiguation,
            disambiguation: pipe2025.disambiguation,
            selectedOptions: {},
            confirmedArbitrations: {},
            userDisambigPatches: [],
            llmDisambigPatch: null,
            llmSynthPatch: null,
            docFieldOverrides: {},
            segmentOverrides: {},
            draftsByMonth: {},
            ledger: pipe2025.ledger,
            updatedAt: switchTs1,
          },
        },
        updatedAt: switchTs1,
      };
      await saveAccountWorkspaceState(synced2025Selected);

      const remoteChannel = new MockBC('itei_annual_account_sync_v1');
      remoteChannel.postMessage({
        type: 'ACCOUNT_UPDATED',
        accountScope: 'local-offline',
        updatedAt: switchTs1,
        senderId: 'other-tab-p1-5',
      });

      await waitFor(() => {
        expect(screen.getByText('陈实 · 2025 年度')).toBeTruthy();
        expect(screen.getByLabelText(/1 月已上传.*17 天/)).toBeTruthy();
        expect(screen.queryByRole('dialog')).toBeNull();
      });

      // Part 2: Switch back to 2026, wait for auto-save, start a slow in-flight File.arrayBuffer() read on 2026 slot 2,
      // then remote tab broadcasts ACCOUNT_UPDATED switching selectedYear back to 2025 before arrayBuffer resolves!
      switchSummaryYear(2026);
      await waitFor(() => {
        expect(screen.getByText('陈实 · 2026 年度')).toBeTruthy();
      });
      await new Promise((r) => setTimeout(r, 240));

      const realBuf = await m2_2026Yearless.arrayBuffer();
      let resolveSlowRead!: (buf: ArrayBuffer) => void;
      const slowFile = new File([realBuf], '陈实-2月.xlsx', {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      Object.defineProperty(slowFile, 'arrayBuffer', {
        value: () =>
          new Promise<ArrayBuffer>((res) => {
            resolveSlowRead = res;
          }),
      });

      uploadViaSlot(2, slowFile);

      const switchTs2 = switchTs1 + 5000;
      await saveAccountWorkspaceState({
        ...synced2025Selected,
        updatedAt: switchTs2,
      });
      remoteChannel.postMessage({
        type: 'ACCOUNT_UPDATED',
        accountScope: 'local-offline',
        updatedAt: switchTs2,
        senderId: 'other-tab-p1-5',
      });

      await waitFor(() => {
        expect(screen.getByText('陈实 · 2025 年度')).toBeTruthy();
        expect(screen.getByText('已上传 1 / 12 个月（尚缺 11 个月）')).toBeTruthy();
      });

      // Now resolve the slow 2026 read -> MUST abort cleanly and NEVER land in 2025!
      resolveSlowRead(realBuf);
      await new Promise((r) => setTimeout(r, 80));

      expect(screen.getByText('陈实 · 2025 年度')).toBeTruthy();
      expect(screen.getByText('已上传 1 / 12 个月（尚缺 11 个月）')).toBeTruthy();
      expect(screen.queryByLabelText(/^2 月已上传/)).toBeNull();
    } finally {
      Object.defineProperty(globalThis, 'BroadcastChannel', {
        configurable: true,
        writable: true,
        value: origBC,
      });
    }
  });

  it('[Audit2 P1-6] locks sibling tab immediately on ACCOUNT_LOGGED_OUT (canceling auto-save and clearing sessionStorage) and broadcasts ACCOUNT_LOGGED_OUT before deleteDatabase on handleLogout', async () => {
    const idbHarness = installInMemoryIndexedDb();
    const origBC = globalThis.BroadcastChannel;
    const listeners = new Set<(ev: MessageEvent) => void>();
    const eventOrder: string[] = [];

    // Wrap indexedDB.deleteDatabase to trace exact ordering relative to BroadcastChannel
    const wrappedFactory = globalThis.indexedDB;
    const origDeleteDatabase = wrappedFactory.deleteDatabase.bind(wrappedFactory);
    wrappedFactory.deleteDatabase = ((name: string) => {
      eventOrder.push(`idb:deleteDatabase:${name}`);
      return origDeleteDatabase(name);
    }) as typeof wrappedFactory.deleteDatabase;

    class TraceMockBC {
      onmessage: ((ev: MessageEvent) => void) | null = null;
      private handler = (ev: MessageEvent) => this.onmessage?.(ev);
      constructor(_name: string) {
        listeners.add(this.handler);
      }
      postMessage(data: unknown) {
        const rec = data as { type?: string };
        if (rec?.type) {
          eventOrder.push(`bc:${rec.type}`);
        }
        for (const fn of listeners) {
          fn(new MessageEvent('message', { data }));
        }
      }
      close() {
        listeners.delete(this.handler);
      }
    }
    Object.defineProperty(globalThis, 'BroadcastChannel', {
      configurable: true,
      writable: true,
      value: TraceMockBC,
    });

    try {
      const subject = 'chenshi@itei.cn';
      const scope = normalizeAccountScope(subject);
      const dbName = getAccountDbName(scope);

      vi.spyOn(globalThis, 'fetch').mockImplementation(async (input) => {
        const url = typeof input === 'string' ? input : input.toString();
        if (url.includes('/api/annual/health')) {
          return new Response(
            JSON.stringify({
              ok: true,
              llmConfigured: false,
              activeProvider: 'offline-deterministic',
              auth: { loginUrl: '/sign-in', logoutUrl: '/logout' },
              viewer: {
                authenticated: true,
                subject,
                username: 'chenshi',
                name: '陈实',
                email: subject,
                role: 'user',
              },
            }),
            { status: 200, headers: { 'Content-Type': 'application/json' } },
          );
        }
        if (url.includes('/api/annual/logout')) {
          return new Response(JSON.stringify({ ok: true, logoutUrl: '/logout' }), {
            status: 200,
            headers: { 'Content-Type': 'application/json' },
          });
        }
        return new Response('Not Found', { status: 404 });
      });

      // Part A: Sibling tab receives ACCOUNT_LOGGED_OUT during pending auto-save debounce
      const siblingMount = render(<App />);
      await waitFor(() => {
        expect(screen.getByLabelText('当前已登录账号').textContent).toBe('陈实');
      });

      const m1 = await makeCustomWorkbookFile({
        filename: '陈实-1月.xlsx',
        periodHeader: '2026年1月工作考评表',
        employeeName: '陈实',
        entries: { 1: { content: '【涉密任务】兄弟标签页工作数据 - 11', days: 11 } },
      });
      await uploadOnLandingAndEnter([m1]);
      await waitFor(() => {
        expect(screen.getByText('已自动保存')).toBeTruthy();
      });

      // Trigger an unsaved local edit (pending debounced auto-save)
      const unsavedBeforeLogout = '登出瞬间必须被取消的待保存自评文本。';
      fireEvent.click(screen.getByTitle('点击编辑「自我评价」'));
      fireEvent.change(screen.getByLabelText(/编辑：自我评价/), {
        target: { value: unsavedBeforeLogout },
      });
      fireEvent.click(screen.getByRole('button', { name: '完成修改' }));
      expect(window.sessionStorage.getItem('itei-annual-active-subject')).toBe(subject);

      // Simulate sibling tab receiving ACCOUNT_LOGGED_OUT from another tab
      const remoteChannel = new TraceMockBC('itei_annual_account_sync_v1');
      remoteChannel.postMessage({
        type: 'ACCOUNT_LOGGED_OUT',
        accountScope: scope,
        senderId: 'remote-logout-tab',
      });

      await waitFor(() => {
        const gate = screen.getByRole('main', { name: 'ITEINav 身份认证门禁' });
        expect(within(gate).getByText('请通过 ITEINav 登录后使用')).toBeTruthy();
      });
      expect(screen.queryByLabelText('当前已登录账号')).toBeNull();
      expect(window.sessionStorage.getItem('itei-annual-active-subject')).toBeNull();
      expect(document.body.textContent).not.toContain('涉密任务');

      // Wait past auto-save debounce -> cancelled auto-save MUST NOT write unsaved text to IDB!
      await new Promise((r) => setTimeout(r, 240));
      const storedAfterLogoutSignal = await loadAccountWorkspaceState(scope);
      expect(
        storedAfterLogoutSignal?.partitionsByKey['year:2026']?.docFieldOverrides.selfEvaluation,
      ).not.toBe(unsavedBeforeLogout);
      siblingMount.unmount();

      // Part B: handleLogout broadcasts ACCOUNT_LOGGED_OUT BEFORE calling deleteDatabase, then ACCOUNT_CLEARED after
      eventOrder.length = 0;
      const onNavigateToUrl = vi.fn();
      const logoutMount = render(<App onNavigateToUrl={onNavigateToUrl} />);
      await waitFor(() => {
        expect(screen.getByLabelText('当前已登录账号').textContent).toBe('陈实');
      });

      fireEvent.click(screen.getByRole('button', { name: '退出登录' }));
      await waitFor(() => {
        expect(onNavigateToUrl).toHaveBeenCalledWith('/logout');
      });

      const loggedOutIdx = eventOrder.indexOf('bc:ACCOUNT_LOGGED_OUT');
      const deleteIdx = eventOrder.indexOf(`idb:deleteDatabase:${dbName}`);
      const clearedIdx = eventOrder.indexOf('bc:ACCOUNT_CLEARED');

      expect(loggedOutIdx).toBeGreaterThanOrEqual(0);
      expect(deleteIdx).toBeGreaterThan(loggedOutIdx);
      expect(clearedIdx).toBeGreaterThan(deleteIdx);
      expect(idbHarness.deleteCalls).toContain(dbName);
      logoutMount.unmount();
    } finally {
      Object.defineProperty(globalThis, 'BroadcastChannel', {
        configurable: true,
        writable: true,
        value: origBC,
      });
    }
  });

  it('[Audit2 P2-9] allows trusted https://nav.sensor-cloud.org origin in sanitizeSameOriginAuthPath while rejecting untrusted external origins', () => {
    expect(
      sanitizeSameOriginAuthPath('https://nav.sensor-cloud.org/sign-in', '/sign-in'),
    ).toBe('https://nav.sensor-cloud.org/sign-in');
    expect(
      sanitizeSameOriginAuthPath(
        'https://nav.sensor-cloud.org/sign-in?next=%2Fannual',
        '/sign-in',
      ),
    ).toBe('https://nav.sensor-cloud.org/sign-in?next=%2Fannual');
    expect(
      sanitizeSameOriginAuthPath('https://nav.sensor-cloud.org/logout', '/logout'),
    ).toBe('https://nav.sensor-cloud.org/logout');
    expect(sanitizeSameOriginAuthPath('/auth/sign-in?next=%2Fannual', '/sign-in')).toBe(
      '/auth/sign-in?next=%2Fannual',
    );

    // Reject untrusted origins, downgraded http, lookalike hostnames, userinfo, protocol-relative, javascript, and backslashes
    expect(sanitizeSameOriginAuthPath('https://evil.example/phish', '/sign-in')).toBe('/sign-in');
    expect(sanitizeSameOriginAuthPath('http://nav.sensor-cloud.org/sign-in', '/sign-in')).toBe(
      '/sign-in',
    );
    expect(
      sanitizeSameOriginAuthPath('https://nav.sensor-cloud.org.evil.example/sign-in', '/sign-in'),
    ).toBe('/sign-in');
    expect(
      sanitizeSameOriginAuthPath('https://nav.sensor-cloud.org@evil.example/sign-in', '/sign-in'),
    ).toBe('/sign-in');
    expect(sanitizeSameOriginAuthPath('//nav.sensor-cloud.org/sign-in', '/sign-in')).toBe(
      '/sign-in',
    );
    expect(sanitizeSameOriginAuthPath('//evil.example/out', '/logout')).toBe('/logout');
    expect(sanitizeSameOriginAuthPath('javascript:alert(1)', '/sign-in')).toBe('/sign-in');
    expect(
      sanitizeSameOriginAuthPath('https://nav.sensor-cloud.org//evil.example', '/sign-in'),
    ).toBe('/sign-in');
    expect(
      sanitizeSameOriginAuthPath('https://nav.sensor-cloud.org/sign-in\\evil', '/sign-in'),
    ).toBe('/sign-in');
  });

  it('[Audit2 P2-10] suppresses misleading in-batch duplicate modal when identical copies were rejected for wrong year or wrong person', async () => {
    const f2025Copy1 = await makeCustomWorkbookFile({
      filename: '2025年陈实-1月.xlsx',
      periodHeader: '2025年1月工作考评表',
      employeeName: '陈实',
      entries: { 1: { content: '【2025跨年文件】一月记录 - 10', days: 10 } },
    });
    const identicalBytes = new Uint8Array(await f2025Copy1.arrayBuffer());
    const f2025Copy2 = new File([identicalBytes], '2025-陈实-1月.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });

    render(<App />);

    // Default year is 2026 年度 -> upload 2 identical copies of 2025 report
    fireEvent.change(screen.getByLabelText('批量选择月度考评表 .xlsx 文件'), {
      target: { files: [f2025Copy1, f2025Copy2] },
    });

    const rejectModal = await screen.findByRole('dialog');
    expect(rejectModal.textContent).toContain('以下月报因人员或年度不符已被拦截');
    expect(rejectModal.textContent).toContain('2025 年度月报');
    fireEvent.click(within(rejectModal).getByRole('button', { name: '我知道了' }));

    // MUST NOT display a misleading "已上传 陈实-1月" duplicate-hash modal!
    expect(screen.queryByRole('dialog')).toBeNull();
    expect(screen.getByText('已上传 0 / 12 个月')).toBeTruthy();
  });

  it('[Audit2 P2-11] guards EmptyImportLanding onDrop while isProcessing and serializes rapid remove + upload without losing either operation', async () => {
    // Part 1: EmptyImportLanding ignores panel and slot drops while isProcessing is true
    const onUploadMonthly = vi.fn();
    const dropFile = await makeCustomWorkbookFile({
      filename: '陈实-2月.xlsx',
      periodHeader: '2026年2月工作考评表',
      employeeName: '陈实',
      entries: { 1: { content: '【处理中拖拽】应被忽略 - 8', days: 8 } },
    });

    const landingMount = render(
      <EmptyImportLanding
        isProcessing={true}
        selectedYear={2026}
        onUploadMonthly={onUploadMonthly}
      />,
    );

    const panel = screen.getByLabelText('月度工作总结上传进度');
    fireEvent.drop(panel, { dataTransfer: { files: [dropFile] } });
    const emptySlot2 = screen.getByRole('button', { name: /^2 月未上传/ }).parentElement!;
    fireEvent.drop(emptySlot2, { dataTransfer: { files: [dropFile] } });

    await new Promise((r) => setTimeout(r, 40));
    expect(onUploadMonthly).not.toHaveBeenCalled();
    landingMount.unmount();

    // Part 2: Rapid remove Month 1 + immediate upload Month 3 on App serializes via uploadQueueRef
    const m1 = await makeCustomWorkbookFile({
      filename: '陈实-1月.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '陈实',
      entries: { 1: { content: '【一月待移除】初始记录 - 10', days: 10 } },
    });
    const m2 = await makeCustomWorkbookFile({
      filename: '陈实-2月.xlsx',
      periodHeader: '2026年2月工作考评表',
      employeeName: '陈实',
      entries: { 6: { content: '【二月保留】核心记录 - 9', days: 9 } },
    });
    const m3 = await makeCustomWorkbookFile({
      filename: '陈实-3月.xlsx',
      periodHeader: '2026年3月工作考评表',
      employeeName: '陈实',
      entries: { 6: { content: '【三月并发上传】新增记录 - 12', days: 12 } },
    });

    render(<App />);
    fireEvent.change(screen.getByLabelText('批量选择月度考评表 .xlsx 文件'), {
      target: { files: [m1, m2] },
    });
    await waitFor(() => {
      expect(screen.getByText('已上传 2 / 12 个月（尚缺 10 个月）')).toBeTruthy();
    });

    // Hover Month 1 -> click 移除 AND immediately upload Month 3 in the same tick!
    const m1Cell = screen.getByLabelText(/1 月已上传.*10 天/);
    fireEvent.mouseEnter(m1Cell.parentElement!);
    const pop1 = screen.getByRole('tooltip', { name: '1 月文件信息' });
    fireEvent.click(within(pop1).getByRole('button', { name: /移除/ }));
    fireEvent.change(screen.getByLabelText('批量选择月度考评表 .xlsx 文件'), {
      target: { files: [m3] },
    });

    // Final result MUST have Month 1 removed, Month 2 preserved, AND Month 3 added (2 months: 9 + 12 = 21 days)!
    await waitFor(() => {
      expect(screen.getByRole('button', { name: /^1 月未上传/ })).toBeTruthy();
      expect(screen.getByLabelText(/^2 月已上传.*9 天/)).toBeTruthy();
      expect(screen.getByLabelText(/^3 月已上传.*12 天/)).toBeTruthy();
      expect(screen.getByText('已上传 2 / 12 个月（尚缺 10 个月）')).toBeTruthy();
    });
  });

  it('[PR3-R2 #1] preserves account IndexedDB history when switching summary year before slow IndexedDB hydration resolves', async () => {
    const idbHarness = installInMemoryIndexedDb();
    const m1_2026 = await buildMonthlyWorkbookFromOnlineDraft({
      year: 2026,
      month: 1,
      employeeName: '陈实',
      entries: { 1: { content: '【2026冻结档案】关键历史成果 - 16', days: 16 } },
    });
    const pipe2026 = await runAnnualSynthesisPipeline({ monthlyFiles: [m1_2026] });
    const seedState: PersistedAccountState = {
      schemaVersion: 1,
      accountScope: 'local-offline',
      selectedYear: 2026,
      activePartitionKey: 'year:2026',
      hasEnteredWorkbench: true,
      partitionsByKey: {
        'year:2026': {
          key: 'year:2026',
          label: '陈实 · 2026 年度',
          employeeName: '陈实',
          year: 2026,
          yearLocked: true,
          isFrozen: true,
          seedReports: [],
          monthlyFiles: [m1_2026],
          filesByMonth: { 1: m1_2026 },
          priorFileName: null,
          priorBuffer: null,
          priorBaseline: null,
          meta: pipe2026.resolvedMeta,
          bundle: pipe2026.bundle,
          baseDisambiguation: pipe2026.disambiguation,
          disambiguation: pipe2026.disambiguation,
          selectedOptions: {},
          confirmedArbitrations: {},
          userDisambigPatches: [],
          llmDisambigPatch: null,
          llmSynthPatch: null,
          docFieldOverrides: {},
          segmentOverrides: {},
          draftsByMonth: {},
          ledger: pipe2026.ledger,
          updatedAt: 1700000100000,
        },
      },
      updatedAt: 1700000100000,
    };
    await saveAccountWorkspaceState(seedState);

    // Wrap indexedDB.open so the first read transaction delays get('workspace_root') onsuccess until manually released
    const baseFactory = globalThis.indexedDB;
    let releaseInitialHydration!: () => void;
    let delayedOnce = false;
    const delayedFactory = {
      open(dbName: string, version?: number) {
        const openReq = baseFactory.open(dbName, version);
        if (!delayedOnce) {
          delayedOnce = true;
          const proxyReq: {
            result?: unknown;
            error: unknown;
            onupgradeneeded: ((ev: Event) => void) | null;
            onsuccess: ((ev: Event) => void) | null;
            onerror: ((ev: Event) => void) | null;
            onblocked: ((ev: Event) => void) | null;
          } = {
            error: null,
            onupgradeneeded: null,
            onsuccess: null,
            onerror: null,
            onblocked: null,
          };
          openReq.onupgradeneeded = (ev) => proxyReq.onupgradeneeded?.(ev);
          openReq.onerror = (ev) => proxyReq.onerror?.(ev);
          openReq.onblocked = (ev) => proxyReq.onblocked?.(ev);
          openReq.onsuccess = (ev) => {
            const realDb = openReq.result;
            const origTx = realDb.transaction.bind(realDb);
            const wrappedDb = Object.create(realDb, {
              transaction: {
                value: (storeName: string, mode?: IDBTransactionMode) => {
                  const realTx = origTx(storeName, mode);
                  if (mode === 'readonly') {
                    const origObjStore = realTx.objectStore.bind(realTx);
                    let heldComplete: (() => void) | null = null;
                    let released = false;
                    const heldGets: Array<() => void> = [];
                    releaseInitialHydration = () => {
                      released = true;
                      while (heldGets.length > 0) {
                        heldGets.shift()!();
                      }
                      heldComplete?.();
                    };
                    const txProxy = {
                      get oncomplete() {
                        return realTx.oncomplete;
                      },
                      set oncomplete(fn: ((ev: Event) => void) | null) {
                        realTx.oncomplete = (completeEv) => {
                          if (released) {
                            fn?.(completeEv);
                          } else {
                            heldComplete = () => fn?.(completeEv);
                          }
                        };
                      },
                      get onerror() {
                        return realTx.onerror;
                      },
                      set onerror(fn: ((ev: Event) => void) | null) {
                        realTx.onerror = fn;
                      },
                      get onabort() {
                        return realTx.onabort;
                      },
                      set onabort(fn: ((ev: Event) => void) | null) {
                        realTx.onabort = fn;
                      },
                      objectStore: (sName: string) => {
                        const realStore = origObjStore(sName);
                        return {
                          get(key: string) {
                            const realGetReq = realStore.get(key);
                            const getProxy: {
                              result?: unknown;
                              onsuccess: ((ev: Event) => void) | null;
                              onerror: ((ev: Event) => void) | null;
                            } = { onsuccess: null, onerror: null };
                            realGetReq.onsuccess = (gEv) => {
                              getProxy.result = realGetReq.result;
                              if (released) {
                                getProxy.onsuccess?.(gEv);
                              } else {
                                heldGets.push(() => getProxy.onsuccess?.(gEv));
                              }
                            };
                            realGetReq.onerror = (eEv) => getProxy.onerror?.(eEv);
                            return getProxy;
                          },
                        };
                      },
                    };
                    return txProxy;
                  }
                  return realTx;
                },
              },
            });
            proxyReq.result = wrappedDb;
            proxyReq.onsuccess?.(ev);
          };
          return proxyReq as unknown as IDBOpenDBRequest;
        }
        return openReq;
      },
      deleteDatabase: baseFactory.deleteDatabase.bind(baseFactory),
    } as unknown as IDBFactory;

    Object.defineProperty(globalThis, 'indexedDB', {
      configurable: true,
      writable: true,
      value: delayedFactory,
    });

    render(<App />);
    // Allow open() microtask to reach the held get() request
    await new Promise((r) => setTimeout(r, 20));
    expect(typeof releaseInitialHydration).toBe('function');

    // Immediately switch 切换汇总年度 to 2025 BEFORE IndexedDB hydration resolves
    switchSummaryYear(2025);
    expect((screen.getByLabelText('切换汇总年度') as HTMLSelectElement).value).toBe('2025');

    // Now release IndexedDB hydration and wait past auto-save debounce (180ms)
    releaseInitialHydration();
    await new Promise((r) => setTimeout(r, 320));

    // User's requested year 2025 remains selected, AND year:2026 MUST still be intact in IndexedDB!
    expect((screen.getByLabelText('切换汇总年度') as HTMLSelectElement).value).toBe('2025');
    Object.defineProperty(globalThis, 'indexedDB', {
      configurable: true,
      writable: true,
      value: baseFactory,
    });
    const persistedAfterDebounce = await loadAccountWorkspaceState('local-offline');
    expect(persistedAfterDebounce?.partitionsByKey['year:2026']).toBeDefined();
    expect(persistedAfterDebounce?.partitionsByKey['year:2026'].isFrozen).toBe(true);
    expect(persistedAfterDebounce?.partitionsByKey['year:2026'].employeeName).toBe('陈实');

    // Switching back to 2026 MUST display the preserved frozen 2026 workbench!
    switchSummaryYear(2026);
    await waitFor(() => {
      expect(screen.getByLabelText('仪综所年度考核表正文')).toBeTruthy();
      expect(screen.getByText('已冻结')).toBeTruthy();
      expect(screen.getByText(/已传 1 个月，共 16 天/)).toBeTruthy();
    });
    expect(idbHarness.databases.size).toBeGreaterThan(0);
  });

  it('[PR3-R2 #2] preserves legacy monthless filesByMonth[7] bound to Month 7 instead of falling back to Month 1 when uploading Month 8', async () => {
    const idbHarness = installInMemoryIndexedDb();

    // Build a workbook with blank/generic A1 (no month/year) and monthless filename
    const legacyM7FileObj = await makeCustomWorkbookFile({
      filename: '工作记录草稿.xlsx',
      periodHeader: '传感与仪器中心员工月工作考评表',
      employeeName: '陈实',
      entries: { 1: { content: '【七月遗留月报】无表头月份记录 - 11', days: 11 } },
    });
    const legacyM7Bytes = new Uint8Array(await legacyM7FileObj.arrayBuffer());
    const legacyM7WithSlot = {
      filename: '工作记录草稿.xlsx',
      buffer: legacyM7Bytes,
      targetMonth: 7,
    };
    const pipeM7 = await runAnnualSynthesisPipeline({ monthlyFiles: [legacyM7WithSlot] });
    expect(pipeM7.bundle.reports.map((r) => r.month)).toEqual([7]);

    // Persist legacy workspace WITHOUT targetMonth on filesByMonth[7] (simulating pre-fix persisted data)
    const legacyM7Stored = {
      filename: '工作记录草稿.xlsx',
      buffer: legacyM7Bytes,
    };
    const legacyState: PersistedAccountState = {
      schemaVersion: 1,
      accountScope: 'local-offline',
      selectedYear: 2026,
      activePartitionKey: 'year:2026',
      partitionsByKey: {
        'year:2026': {
          key: 'year:2026',
          label: '陈实 · 2026 年度',
          employeeName: '陈实',
          year: 2026,
          yearLocked: true,
          isFrozen: false,
          seedReports: [],
          monthlyFiles: [legacyM7Stored],
          filesByMonth: { 7: legacyM7Stored },
          priorFileName: null,
          priorBuffer: null,
          priorBaseline: null,
          meta: pipeM7.resolvedMeta,
          bundle: pipeM7.bundle,
          baseDisambiguation: pipeM7.disambiguation,
          disambiguation: pipeM7.disambiguation,
          selectedOptions: {},
          confirmedArbitrations: {},
          userDisambigPatches: [],
          llmDisambigPatch: null,
          llmSynthPatch: null,
          docFieldOverrides: {},
          segmentOverrides: {},
          draftsByMonth: {},
          ledger: pipeM7.ledger,
          updatedAt: 1700000100000,
        },
      },
      updatedAt: 1700000100000,
    };
    await saveAccountWorkspaceState(legacyState);

    // Double-check raw stored record has no targetMonth
    const dbName = getAccountDbName('local-offline');
    const rawRoot = idbHarness.databases.get(dbName)?.get('workspace_root') as {
      payload: PersistedAccountState;
    };
    expect(rawRoot.payload.partitionsByKey['year:2026'].filesByMonth[7].targetMonth).toBeUndefined();

    render(<App />);
    await waitFor(() => {
      expect(screen.getByText('已上传 1 / 12 个月（尚缺 11 个月）')).toBeTruthy();
      expect(screen.getByLabelText(/^7 月已上传.*11 天/)).toBeTruthy();
    });

    // Now upload Month 8 via slot 8 -> Month 7 MUST stay in Month 7 (NOT shift to Month 1!)
    const m8File = await makeCustomWorkbookFile({
      filename: '八月草稿.xlsx',
      periodHeader: '传感与仪器中心员工月工作考评表',
      employeeName: '陈实',
      entries: { 6: { content: '【八月新传月报】平台巡检记录 - 9', days: 9 } },
    });
    uploadViaSlot(8, m8File);

    await waitFor(() => {
      expect(screen.getByText('已上传 2 / 12 个月（尚缺 10 个月）')).toBeTruthy();
      expect(screen.getByLabelText(/^7 月已上传.*11 天/)).toBeTruthy();
      expect(screen.getByLabelText(/^8 月已上传.*9 天/)).toBeTruthy();
    });
    expect(screen.getByRole('button', { name: /^1 月未上传/ })).toBeTruthy();
  });

  it('[PR3-R2 #4] enters service_unavailable retry gate on initial HTTP 503 under /annual/ without hydrating local-offline data, and unlocks when health recovers', async () => {
    const idbHarness = installInMemoryIndexedDb();
    // Pre-populate local-offline DB with sensitive sentinel data to prove it is NEVER opened or rendered on 503
    const offlineFile = await buildMonthlyWorkbookFromOnlineDraft({
      year: 2026,
      month: 1,
      employeeName: '离线残留人员',
      entries: { 1: { content: '【离线残留数据】绝不可在503时加载 - 10', days: 10 } },
    });
    const offlinePipe = await runAnnualSynthesisPipeline({ monthlyFiles: [offlineFile] });
    await saveAccountWorkspaceState({
      schemaVersion: 1,
      accountScope: 'local-offline',
      selectedYear: 2026,
      activePartitionKey: 'year:2026',
      hasEnteredWorkbench: true,
      partitionsByKey: {
        'year:2026': {
          key: 'year:2026',
          label: '离线残留人员 · 2026 年度',
          employeeName: '离线残留人员',
          year: 2026,
          yearLocked: true,
          isFrozen: true,
          seedReports: [],
          monthlyFiles: [offlineFile],
          filesByMonth: { 1: offlineFile },
          priorFileName: null,
          priorBuffer: null,
          priorBaseline: null,
          meta: offlinePipe.resolvedMeta,
          bundle: offlinePipe.bundle,
          baseDisambiguation: offlinePipe.disambiguation,
          disambiguation: offlinePipe.disambiguation,
          selectedOptions: {},
          confirmedArbitrations: {},
          userDisambigPatches: [],
          llmDisambigPatch: null,
          llmSynthPatch: null,
          docFieldOverrides: {},
          segmentOverrides: {},
          draftsByMonth: {},
          ledger: offlinePipe.ledger,
          updatedAt: 1700000100000,
        },
      },
      updatedAt: 1700000100000,
    });
    idbHarness.openCalls.length = 0;

    // Simulate production /annual/ subpath
    window.history.replaceState({}, '', '/annual/');

    let healthResponder: () => Promise<Response> = async () =>
      new Response(
        JSON.stringify({
          ok: false,
          viewer: { authenticated: false, code: 'identity_unavailable' },
        }),
        { status: 503, headers: { 'Content-Type': 'application/json' } },
      );

    vi.spyOn(globalThis, 'fetch').mockImplementation((input) => {
      const url = typeof input === 'string' ? input : input.toString();
      if (url.includes('/api/annual/health')) {
        return healthResponder();
      }
      return Promise.resolve(new Response('Not Found', { status: 404 }));
    });

    render(<App />);

    const gate = await screen.findByRole('main', { name: 'ITEINav 身份认证门禁' });
    expect(within(gate).getByText('身份认证服务暂时不可用')).toBeTruthy();
    expect(
      within(gate).getByText(
        '当前无法连接 ITEINav 身份认证服务，系统已暂停加载工作区以保障账号数据隔离。请稍后点击下方按钮重新检测连接。',
      ),
    ).toBeTruthy();
    const retryBtn = within(gate).getByRole('button', { name: '重新检测登录状态' });
    const loginBtn = within(gate).getByRole('button', { name: '前往 ITEINav 登录' });
    expect(retryBtn.className).toContain('itei-btn-primary');
    expect(loginBtn.className).toContain('itei-btn-secondary');

    // MUST NOT open local-offline IndexedDB or display offline sentinel data
    await new Promise((r) => setTimeout(r, 40));
    expect(idbHarness.openCalls).toHaveLength(0);
    expect(document.body.textContent).not.toContain('离线残留数据');

    // Health recovers with 200 authenticated -> clicking 重新检测登录状态 unlocks authenticated workspace
    const subject = 'chenshi@itei.cn';
    healthResponder = async () =>
      new Response(
        JSON.stringify({
          ok: true,
          llmConfigured: false,
          activeProvider: 'offline-deterministic',
          auth: { loginUrl: '/sign-in', logoutUrl: '/logout' },
          viewer: {
            authenticated: true,
            subject,
            username: 'chenshi',
            name: '陈实',
            email: subject,
            role: 'user',
          },
        }),
        { status: 200, headers: { 'Content-Type': 'application/json' } },
      );

    fireEvent.click(retryBtn);
    await waitFor(() => {
      expect(screen.queryByRole('main', { name: 'ITEINav 身份认证门禁' })).toBeNull();
      expect(screen.getByLabelText('当前已登录账号').textContent).toBe('陈实');
      expect(screen.getByRole('main', { name: '上传月度工作总结' })).toBeTruthy();
    });
    expect(document.body.textContent).not.toContain('离线残留数据');
  });

  it('[PR3-R2 #5] suppresses visibilitychange auto-health probe after cross-tab ACCOUNT_LOGGED_OUT until user explicitly clicks retry', async () => {
    installInMemoryIndexedDb();
    const origBC = globalThis.BroadcastChannel;
    const listeners = new Set<(ev: MessageEvent) => void>();
    class MockBC {
      onmessage: ((ev: MessageEvent) => void) | null = null;
      private handler = (ev: MessageEvent) => this.onmessage?.(ev);
      constructor(_name: string) {
        listeners.add(this.handler);
      }
      postMessage(data: unknown) {
        for (const fn of listeners) {
          fn(new MessageEvent('message', { data }));
        }
      }
      close() {
        listeners.delete(this.handler);
      }
    }
    Object.defineProperty(globalThis, 'BroadcastChannel', {
      configurable: true,
      writable: true,
      value: MockBC,
    });

    try {
      const subject = 'chenshi@itei.cn';
      const scope = normalizeAccountScope(subject);
      let healthCalls = 0;

      vi.spyOn(globalThis, 'fetch').mockImplementation(async (input) => {
        const url = typeof input === 'string' ? input : input.toString();
        if (url.includes('/api/annual/health')) {
          healthCalls += 1;
          return new Response(
            JSON.stringify({
              ok: true,
              llmConfigured: false,
              activeProvider: 'offline-deterministic',
              auth: { loginUrl: '/sign-in', logoutUrl: '/logout' },
              viewer: {
                authenticated: true,
                subject,
                username: 'chenshi',
                name: '陈实',
                email: subject,
                role: 'user',
              },
            }),
            { status: 200, headers: { 'Content-Type': 'application/json' } },
          );
        }
        return new Response('Not Found', { status: 404 });
      });

      render(<App />);
      await waitFor(() => {
        expect(screen.getByLabelText('当前已登录账号').textContent).toBe('陈实');
      });
      const callsBeforeLogout = healthCalls;

      // Receive cross-tab ACCOUNT_LOGGED_OUT -> immediately locked behind login gate
      const remoteChannel = new MockBC('itei_annual_account_sync_v1');
      remoteChannel.postMessage({
        type: 'ACCOUNT_LOGGED_OUT',
        accountScope: scope,
        senderId: 'tab-initiator-logout',
      });

      const gate = await screen.findByRole('main', { name: 'ITEINav 身份认证门禁' });
      expect(within(gate).getByText('请通过 ITEINav 登录后使用')).toBeTruthy();

      // Tab becomes visible while server /health would STILL return 200 authenticated ->
      // MUST NOT auto-probe or reopen the old workspace!
      Object.defineProperty(document, 'visibilityState', {
        configurable: true,
        get: () => 'visible',
      });
      fireEvent(document, new Event('visibilitychange'));
      await new Promise((r) => setTimeout(r, 60));

      expect(healthCalls).toBe(callsBeforeLogout);
      expect(screen.getByRole('main', { name: 'ITEINav 身份认证门禁' })).toBeTruthy();
      expect(screen.queryByLabelText('当前已登录账号')).toBeNull();

      // Explicit click on 重新检测登录状态 re-probes /health and unlocks once authenticated
      fireEvent.click(within(gate).getByRole('button', { name: '重新检测登录状态' }));
      await waitFor(() => {
        expect(healthCalls).toBe(callsBeforeLogout + 1);
        expect(screen.queryByRole('main', { name: 'ITEINav 身份认证门禁' })).toBeNull();
        expect(screen.getByLabelText('当前已登录账号').textContent).toBe('陈实');
      });
    } finally {
      Object.defineProperty(globalThis, 'BroadcastChannel', {
        configurable: true,
        writable: true,
        value: origBC,
      });
    }
  });

  it('[PR3-R2 #6] resets in-flight llmStatus from running back to ready on cross-tab ACCOUNT_UPDATED year switch', async () => {
    installInMemoryIndexedDb();
    const origBC = globalThis.BroadcastChannel;
    const listeners = new Set<(ev: MessageEvent) => void>();
    class MockBC {
      onmessage: ((ev: MessageEvent) => void) | null = null;
      private handler = (ev: MessageEvent) => this.onmessage?.(ev);
      constructor(_name: string) {
        listeners.add(this.handler);
      }
      postMessage(data: unknown) {
        for (const fn of listeners) {
          fn(new MessageEvent('message', { data }));
        }
      }
      close() {
        listeners.delete(this.handler);
      }
    }
    Object.defineProperty(globalThis, 'BroadcastChannel', {
      configurable: true,
      writable: true,
      value: MockBC,
    });

    try {
      const subject = 'chenshi@itei.cn';
      const scope = normalizeAccountScope(subject);

      const m1_2026 = await buildMonthlyWorkbookFromOnlineDraft({
        year: 2026,
        month: 1,
        employeeName: '陈实',
        entries: { 1: { content: '【2026润色测试】一月研发任务 - 12', days: 12 } },
      });
      const pipe2026 = await runAnnualSynthesisPipeline({ monthlyFiles: [m1_2026] });

      const m1_2025 = await buildMonthlyWorkbookFromOnlineDraft({
        year: 2025,
        month: 1,
        employeeName: '陈实',
        entries: { 1: { content: '【2025润色目标】年度归档工作 - 15', days: 15 } },
      });
      const pipe2025 = await runAnnualSynthesisPipeline({ monthlyFiles: [m1_2025] });

      const initialTs = 1700000100000;
      const basePartitions: PersistedAccountState['partitionsByKey'] = {
        'year:2026': {
          key: 'year:2026',
          label: '陈实 · 2026 年度',
          employeeName: '陈实',
          year: 2026,
          yearLocked: true,
          isFrozen: true,
          seedReports: [],
          monthlyFiles: [m1_2026],
          filesByMonth: { 1: m1_2026 },
          priorFileName: null,
          priorBuffer: null,
          priorBaseline: null,
          meta: pipe2026.resolvedMeta,
          bundle: pipe2026.bundle,
          baseDisambiguation: pipe2026.disambiguation,
          disambiguation: pipe2026.disambiguation,
          selectedOptions: {},
          confirmedArbitrations: {},
          userDisambigPatches: [],
          llmDisambigPatch: null,
          llmSynthPatch: null,
          docFieldOverrides: {},
          segmentOverrides: {},
          draftsByMonth: {},
          ledger: pipe2026.ledger,
          updatedAt: initialTs,
        },
        'year:2025': {
          key: 'year:2025',
          label: '陈实 · 2025 年度',
          employeeName: '陈实',
          year: 2025,
          yearLocked: true,
          isFrozen: true,
          seedReports: [],
          monthlyFiles: [m1_2025],
          filesByMonth: { 1: m1_2025 },
          priorFileName: null,
          priorBuffer: null,
          priorBaseline: null,
          meta: pipe2025.resolvedMeta,
          bundle: pipe2025.bundle,
          baseDisambiguation: pipe2025.disambiguation,
          disambiguation: pipe2025.disambiguation,
          selectedOptions: {},
          confirmedArbitrations: {},
          userDisambigPatches: [],
          llmDisambigPatch: null,
          llmSynthPatch: null,
          docFieldOverrides: {},
          segmentOverrides: {},
          draftsByMonth: {},
          ledger: pipe2025.ledger,
          updatedAt: initialTs,
        },
      };

      await saveAccountWorkspaceState({
        schemaVersion: 1,
        accountScope: scope,
        selectedYear: 2026,
        activePartitionKey: 'year:2026',
        hasEnteredWorkbench: true,
        partitionsByKey: basePartitions,
        updatedAt: initialTs,
      });

      let resolveDisambiguate!: (res: Response) => void;
      let disambiguateCalls = 0;

      vi.spyOn(globalThis, 'fetch').mockImplementation((input) => {
        const url = typeof input === 'string' ? input : input.toString();
        if (url.includes('/api/annual/health')) {
          return Promise.resolve(
            new Response(
              JSON.stringify({
                ok: true,
                llmConfigured: true,
                activeProvider: 'openai-compatible',
                auth: { loginUrl: '/sign-in', logoutUrl: '/logout' },
                viewer: {
                  authenticated: true,
                  subject,
                  username: 'chenshi',
                  name: '陈实',
                  email: subject,
                  role: 'user',
                },
              }),
              { status: 200, headers: { 'Content-Type': 'application/json' } },
            ),
          );
        }
        if (url.includes('/api/annual/disambiguate')) {
          disambiguateCalls += 1;
          return new Promise<Response>((res) => {
            resolveDisambiguate = res;
          });
        }
        return Promise.resolve(new Response('Not Found', { status: 404 }));
      });

      render(<App />);
      await waitFor(() => {
        expect(screen.getByLabelText('仪综所年度考核表正文')).toBeTruthy();
        expect(screen.getByText(/陈实 · 2026 年度/)).toBeTruthy();
        expect(screen.getByRole('button', { name: '智能润色' })).toBeTruthy();
      });

      // Trigger LLM enhance so llmStatus === 'running' is in-flight
      fireEvent.click(screen.getByRole('button', { name: '智能润色' }));
      await waitFor(() => {
        expect(disambiguateCalls).toBe(1);
        const runningBtn = screen.getByRole('button', { name: '正在智能润色' }) as HTMLButtonElement;
        expect(runningBtn.disabled).toBe(true);
      });

      // Remote tab switches selectedYear to 2025 and broadcasts ACCOUNT_UPDATED
      const switchTs = initialTs + 5000;
      await saveAccountWorkspaceState({
        schemaVersion: 1,
        accountScope: scope,
        selectedYear: 2025,
        activePartitionKey: 'year:2025',
        hasEnteredWorkbench: true,
        partitionsByKey: basePartitions,
        updatedAt: switchTs,
      });

      const remoteChannel = new MockBC('itei_annual_account_sync_v1');
      remoteChannel.postMessage({
        type: 'ACCOUNT_UPDATED',
        accountScope: scope,
        updatedAt: switchTs,
        senderId: 'remote-tab-llm-reset',
      });

      // Must switch to 2025 frozen workbench AND reset llmStatus back to 'ready' (button enabled!)
      await waitFor(() => {
        expect(screen.getByText(/陈实 · 2025 年度/)).toBeTruthy();
        const readyBtn = screen.getByRole('button', { name: '智能润色' }) as HTMLButtonElement;
        expect(readyBtn.disabled).toBe(false);
      });
      expect(screen.queryByRole('button', { name: '正在智能润色' })).toBeNull();

      // Late resolution of stale 2026 /disambiguate MUST be ignored safely
      resolveDisambiguate(
        new Response(JSON.stringify({}), {
          status: 200,
          headers: { 'Content-Type': 'application/json' },
        }),
      );
      await new Promise((r) => setTimeout(r, 40));
      expect(screen.getByText(/陈实 · 2025 年度/)).toBeTruthy();
      expect((screen.getByRole('button', { name: '智能润色' }) as HTMLButtonElement).disabled).toBe(
        false,
      );
    } finally {
      Object.defineProperty(globalThis, 'BroadcastChannel', {
        configurable: true,
        writable: true,
        value: origBC,
      });
    }
  });

  it('[Batch 1 / S06, S07, S08] enters service_unavailable gate on cold-start network rejection or HTTP 200 missing viewer (zero local-offline fallback), suppresses ACCOUNT_CLEARED when deleteDatabase is blocked, and blocks in-flight export download after logout', async () => {
    const idbHarness = installInMemoryIndexedDb();
    window.history.replaceState({}, '', '/annual/');

    let probeState: 'pending' | 'net_error' | '200_missing_viewer' | 'ok' = 'pending';
    let releasePendingProbe!: () => void;
    const subject = 'user@itei.cn';
    vi.spyOn(globalThis, 'fetch').mockImplementation(async (input) => {
      const url = typeof input === 'string' ? input : input.toString();
      if (url.includes('/api/annual/health')) {
        if (probeState === 'pending') {
          await new Promise<void>((res) => {
            releasePendingProbe = res;
          });
          throw new Error('cold-start network offline');
        }
        if (probeState === 'net_error') {
          throw new Error('cold-start network offline');
        }
        if (probeState === '200_missing_viewer') {
          return new Response(JSON.stringify({ ok: true }), {
            status: 200,
            headers: { 'Content-Type': 'application/json' },
          });
        }
        return new Response(
          JSON.stringify({
            ok: true,
            viewer: { authenticated: true, subject, name: '测试员工' },
          }),
          { status: 200, headers: { 'Content-Type': 'application/json' } },
        );
      }
      if (url.includes('/api/annual/logout')) {
        return new Response(JSON.stringify({ ok: true, logoutUrl: '/logout' }), { status: 200 });
      }
      return new Response('Not Found', { status: 404 });
    });

    // 1. While cold-start /api/annual/health is in flight (checking): MUST NOT mount uploader, MUST NOT expose year switcher, ZERO IDB opens!
    const navSpy = vi.fn();
    idbHarness.openCalls.length = 0;
    const mount1 = render(<App onNavigateToUrl={navSpy} />);
    expect(screen.getByRole('main', { name: 'ITEINav 身份认证检测中' })).toBeTruthy();
    expect(screen.queryByRole('main', { name: '上传月度工作总结' })).toBeNull();
    expect(screen.queryByLabelText('切换汇总年度')).toBeNull();
    expect(idbHarness.openCalls).toHaveLength(0);

    // Release pending probe as cold-start network error -> MUST enter service_unavailable gate without opening local-offline IDB!
    probeState = 'net_error';
    releasePendingProbe?.();
    const gate1 = await screen.findByRole('main', { name: 'ITEINav 身份认证门禁' });
    expect(within(gate1).getByText('身份认证服务暂时不可用')).toBeTruthy();
    expect(idbHarness.openCalls).toHaveLength(0);
    expect(screen.queryByRole('main', { name: '上传月度工作总结' })).toBeNull();
    mount1.unmount();

    // 2. Cold-start HTTP 200 missing viewer -> MUST enter service_unavailable gate without opening local-offline IDB!
    probeState = '200_missing_viewer';
    idbHarness.openCalls.length = 0;
    const mount2 = render(<App onNavigateToUrl={navSpy} />);
    const gate2 = await screen.findByRole('main', { name: 'ITEINav 身份认证门禁' });
    expect(within(gate2).getByText('身份认证服务暂时不可用')).toBeTruthy();
    expect(idbHarness.openCalls).toHaveLength(0);

    // 3. Recover to authenticated, upload a workbook, start export, and logout with blocked deleteDatabase
    probeState = 'ok';
    fireEvent.click(within(gate2).getByRole('button', { name: '重新检测登录状态' }));
    await waitFor(() => {
      expect(screen.getByLabelText('当前已登录账号').textContent).toBe('测试员工');
    });

    const m1 = await makeCustomWorkbookFile({
      filename: '测试员工-1月.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '测试员工',
      entries: { 1: { content: '【项目甲】完成样机验证 - 10', days: 10 } },
    });
    await uploadOnLandingAndEnter([m1]);
    await waitFor(() => {
      expect(screen.getByLabelText('仪综所年度考核表正文')).toBeTruthy();
    });

    const postedEvents: Array<{ type?: string }> = [];
    const origBC = globalThis.BroadcastChannel;
    class SpyBC {
      onmessage: ((ev: MessageEvent) => void) | null = null;
      constructor(_name: string) {}
      postMessage(data: unknown) {
        postedEvents.push(data as { type?: string });
      }
      close() {}
    }
    Object.defineProperty(globalThis, 'BroadcastChannel', {
      configurable: true,
      writable: true,
      value: SpyBC,
    });

    try {
      const anchorClickSpy = vi
        .spyOn(HTMLAnchorElement.prototype, 'click')
        .mockImplementation(() => {});

      // Start Export Word (async), and BEFORE microtasks finish, click Logout while deleteDatabase is blocked!
      idbHarness.blockNextDelete = true;
      fireEvent.click(screen.getByRole('button', { name: '导出 Word' }));
      fireEvent.click(screen.getByRole('button', { name: '退出登录' }));

      await waitFor(() => {
        expect(navSpy).toHaveBeenCalledWith('/logout');
      });
      await new Promise((r) => setTimeout(r, 80));

      // In-flight export MUST NOT trigger browser download after logout!
      expect(anchorClickSpy).not.toHaveBeenCalled();
      // ACCOUNT_LOGGED_OUT was broadcast, while ACCOUNT_CLEARED was suppressed because deleteDatabase was blocked!
      expect(postedEvents.some((e) => e.type === 'ACCOUNT_LOGGED_OUT')).toBe(true);
      expect(postedEvents.some((e) => e.type === 'ACCOUNT_CLEARED')).toBe(false);
    } finally {
      Object.defineProperty(globalThis, 'BroadcastChannel', {
        configurable: true,
        writable: true,
        value: origBC,
      });
      mount2.unmount();
    }
  });
});
