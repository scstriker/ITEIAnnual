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
  saveAccountWorkspaceState,
  type PersistedAccountState,
} from '../src/core/accountStore';
import { App } from '../src/App';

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
} {
  const databases = new Map<string, Map<string, unknown>>();
  const openCalls: string[] = [];
  const deleteCalls: string[] = [];

  const factory = {
    open(dbName: string) {
      openCalls.push(dbName);
      const req: {
        result?: unknown;
        error: Error | null;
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

      queueMicrotask(() => {
        const isNew = !databases.has(dbName);
        if (isNew) {
          databases.set(dbName, new Map());
        }
        const records = databases.get(dbName)!;
        const db = {
          name: dbName,
          objectStoreNames: {
            contains: (n: string) => n === 'workspace',
          },
          createObjectStore: () => ({}),
          close: () => {},
          onversionchange: null,
          transaction: (_storeName: string, mode: IDBTransactionMode = 'readonly') => {
            const tx: {
              oncomplete: ((ev: Event) => void) | null;
              onerror: ((ev: Event) => void) | null;
              onabort: ((ev: Event) => void) | null;
              objectStore: () => {
                get: (key: string) => unknown;
                put: (val: Record<string, unknown>) => unknown;
              };
            } = {
              oncomplete: null,
              onerror: null,
              onabort: null,
              objectStore: () => ({
                get(key: string) {
                  const r: {
                    result?: unknown;
                    onsuccess: ((ev: Event) => void) | null;
                    onerror: ((ev: Event) => void) | null;
                  } = { onsuccess: null, onerror: null };
                  queueMicrotask(() => {
                    const stored = records.get(String(key));
                    r.result = stored !== undefined ? structuredClone(stored) : undefined;
                    r.onsuccess?.(new Event('success'));
                    queueMicrotask(() => tx.oncomplete?.(new Event('complete')));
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
                  queueMicrotask(() => {
                    const cloned = structuredClone(val);
                    const id = String(cloned.id ?? 'workspace_root');
                    records.set(id, cloned);
                    r.result = id;
                    r.onsuccess?.(new Event('success'));
                    queueMicrotask(() => tx.oncomplete?.(new Event('complete')));
                  });
                  return r;
                },
              }),
            };
            return tx;
          },
        };
        req.result = db;
        if (isNew) {
          req.onupgradeneeded?.(new Event('upgradeneeded'));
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

  return { databases, openCalls, deleteCalls };
}

async function makeCustomWorkbookFile(params: {
  filename: string;
  periodHeader: string;
  employeeName: string;
  entries: Partial<Record<ITEICategoryId, { content: string; days: number }>>;
}): Promise<File> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet(params.employeeName || 'Sheet1');
  ws.getCell('A1').value = params.periodHeader;
  ws.getCell('A2').value = `姓名：${params.employeeName}`;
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
    (item) =>
      new File([new Uint8Array(item.buffer)], item.filename, {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
  );
}

async function uploadOnLandingAndEnter(files: File[]): Promise<void> {
  fireEvent.change(screen.getByLabelText('选择月度考评表 .xlsx 文件'), {
    target: { files },
  });
  const generateBtn = await screen.findByRole('button', { name: '汇总生成年度考核表' });
  fireEvent.click(generateBtn);
  const confirmBtn = await screen.findByRole('button', { name: '确认生成' });
  fireEvent.click(confirmBtn);
}

describe('Interactive Single-Page Workbench Flows', () => {
  it('supports minimal upload, in-place 3x4 calendar with hover file info preview, supplementing unnamed timestamp-lagged files, and confirmation modal before entering workbench', async () => {
    const augSavedForJuly = await makeCustomWorkbookFile({
      filename: '员工月工作考评表_无月份名A.xlsx',
      periodHeader: '传感与仪器中心员工月工作考评表',
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】完成高温老化阶段试验 - 11', days: 11 },
      },
    });
    const fileJuly = new File([await augSavedForJuly.arrayBuffer()], augSavedForJuly.name, {
      type: augSavedForJuly.type,
      lastModified: Date.parse('2026-08-14T10:20:00+08:00'),
    });

    const sepSavedForAug = await makeCustomWorkbookFile({
      filename: '员工月工作考评表_无月份名B.xlsx',
      periodHeader: '传感与仪器中心员工月工作考评表',
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】完成寿命退化曲线建模 - 13', days: 13 },
      },
    });
    const fileAug = new File([await sepSavedForAug.arrayBuffer()], sepSavedForAug.name, {
      type: sepSavedForAug.type,
      lastModified: Date.parse('2026-09-09T15:10:00+08:00'),
    });

    render(<App />);

    // 1. Header & Footer have clean institutional copy; landing has strictly ONE button
    expect(screen.getByText('年度工作总结')).toBeTruthy();
    expect(document.body.textContent).not.toContain('本地浏览器安全处理');
    const landingMain = screen.getByRole('main', { name: '上传月度工作总结' });
    expect(within(landingMain).getAllByRole('button').length).toBe(1);
    expect(within(landingMain).getByRole('button', { name: '从电脑选择文件' })).toBeTruthy();

    // 2. Upload 2 unnamed files -> dropzone transforms into pure 3x4 calendar (no table), inferring 7月 & 8月
    fireEvent.change(screen.getByLabelText('选择月度考评表 .xlsx 文件'), {
      target: { files: [fileJuly, fileAug] },
    });

    await waitFor(() => {
      expect(screen.getByText('已上传 2 / 12 个月（尚缺 10 个月）')).toBeTruthy();
    });
    expect(screen.queryByText('上传个人月工作考评表')).toBeNull();
    expect(screen.queryByRole('table')).toBeNull();
    expect(screen.queryByLabelText('仪综所年度考核表正文')).toBeNull();

    // Hovering 7月 cell pops up minimal file info preview
    const julyCell = screen.getByLabelText('7 月已上传，工作量 11 天');
    fireEvent.mouseEnter(julyCell.parentElement!);
    const pop = screen.getByRole('tooltip', { name: '7 月文件信息' });
    expect(pop.textContent).toContain('员工月工作考评表_无月份名A.xlsx');
    expect(pop.textContent).toContain('工作量 11 天');

    // 3. Supplement a 3rd unnamed file (saved Oct 12 -> 9月)
    const octSavedForSep = await makeCustomWorkbookFile({
      filename: '员工月工作考评表_无月份名C.xlsx',
      periodHeader: '传感与仪器中心员工月工作考评表',
      employeeName: '林远航',
      entries: {
        6: { content: '传感器可靠性数据平台 v1.3 联调上线 - 9', days: 9 },
      },
    });
    const fileSep = new File([await octSavedForSep.arrayBuffer()], octSavedForSep.name, {
      type: octSavedForSep.type,
      lastModified: Date.parse('2026-10-12T11:00:00+08:00'),
    });

    expect(screen.getByRole('button', { name: '继续添加文件' })).toBeTruthy();
    fireEvent.change(screen.getByLabelText('选择月度考评表 .xlsx 文件'), {
      target: { files: [fileSep] },
    });

    await waitFor(() => {
      expect(screen.getByText('已上传 3 / 12 个月（尚缺 9 个月）')).toBeTruthy();
    });

    // 4. Click 汇总生成年度考核表 -> opens confirmation modal first -> click 确认生成 to enter workbench
    fireEvent.click(screen.getByRole('button', { name: '汇总生成年度考核表' }));
    const confirmModal = screen.getByRole('dialog');
    expect(confirmModal.textContent).toContain('目前共上传 3 个月工作总结');
    fireEvent.click(within(confirmModal).getByRole('button', { name: '确认生成' }));

    await waitFor(() => {
      expect(screen.getByLabelText('仪综所年度考核表正文')).toBeTruthy();
      expect(screen.getByText('3/12')).toBeTruthy();
      expect(screen.getByText(/核定 33 天/)).toBeTruthy();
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

  it('batch-uploads 1-10 monthly reports on landing page, enters single-page workbench, switches canvas & sidebar tabs, and toggles dark theme', async () => {
    const demoFileList = await loadBuiltinDemoAsFiles();
    render(<App />);

    expect(screen.getByText('一、上传月度工作总结')).toBeDefined();
    await uploadOnLandingAndEnter(demoFileList);

    await waitFor(() => {
      expect(screen.getByLabelText('仪综所年度考核表正文')).toBeDefined();
    });

    fireEvent.click(screen.getByRole('tab', { name: /Excel 台账/ }));
    fireEvent.click(screen.getByRole('tab', { name: /表 4/ }));
    expect(screen.queryByText('HOURS_CONFLICT')).toBeNull();
    expect(screen.queryByText('MISSING_MONTHS')).toBeNull();

    fireEvent.click(screen.getByRole('tab', { name: /述职 PPT/ }));
    fireEvent.click(screen.getByRole('button', { name: /下一页/ }));
    expect(screen.getAllByText(/一、年度总体概述与工作量分布/).length).toBeGreaterThanOrEqual(1);

    fireEvent.click(screen.getByRole('button', { name: /切换深色主题/ }));
    expect(document.documentElement.getAttribute('data-theme')).toBe('dark');
  });

  it('preserves months 1-10 when restoring a v2 (or v1) snapshot and appending Month 11 (PR-P1-1)', async () => {
    const demoFiles = await loadBuiltinDemoMonthlyFiles();
    const pipelineState = await runAnnualSynthesisPipeline({
      monthlyFiles: demoFiles,
    });

    const v2SnapshotJson = JSON.stringify({
      version: 2,
      ledger: pipelineState.ledger,
      bundle: pipelineState.bundle,
      baseDisambiguation: pipelineState.disambiguation,
      disambiguation: pipelineState.disambiguation,
      selectedOptions: {},
      userDisambigPatches: [],
    });

    render(<App />);

    const seedXlsx = await makeCustomWorkbookFile({
      filename: '2026年1月_占位.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '林远航',
      entries: { 6: { content: '初始化工作区占位记录 - 2', days: 2 } },
    });
    await uploadOnLandingAndEnter([seedXlsx]);

    const snapshotInput = await screen.findByLabelText('恢复工作区快照 .json');
    const snapFile = new File([v2SnapshotJson], '林远航_2026_工作台快照.json', {
      type: 'application/json',
    });
    fireEvent.change(snapshotInput, { target: { files: [snapFile] } });

    await waitFor(() => {
      expect(screen.getByText('10/12')).toBeTruthy();
      expect(screen.getByText('已载入文件（10 份）')).toBeTruthy();
    });

    const m11Draft = await buildMonthlyWorkbookFromOnlineDraft({
      year: 2026,
      month: 11,
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】完成年度结题验收资料归档 - 15', days: 15 },
      },
    });
    const m11File = new File([new Uint8Array(m11Draft.buffer)], m11Draft.filename, {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });

    const appendInput = screen.getByLabelText('追加导入月度考评表 .xlsx 文件');
    fireEvent.change(appendInput, { target: { files: [m11File] } });

    await waitFor(() => {
      expect(screen.getByText('11/12')).toBeTruthy();
      expect(screen.getByText('已载入文件（11 份）')).toBeTruthy();
    });

    // Also verify legacy v1 snapshot (where bundle is null/missing) synthesizes fallback seedReports and keeps 11 months
    const v1SnapshotJson = JSON.stringify({
      version: 1,
      ledger: pipelineState.ledger,
    });
    const sidebarSnapInput = screen.getByLabelText('恢复工作区快照 .json');
    fireEvent.change(sidebarSnapInput, {
      target: {
        files: [new File([v1SnapshotJson], 'legacy_v1.json', { type: 'application/json' })],
      },
    });
    await waitFor(() => {
      expect(screen.getByText('10/12')).toBeTruthy();
    });

    fireEvent.change(screen.getByLabelText('追加导入月度考评表 .xlsx 文件'), {
      target: { files: [m11File] },
    });
    await waitFor(() => {
      expect(screen.getByText('11/12')).toBeTruthy();
      expect(screen.getByText('已载入文件（11 份）')).toBeTruthy();
    });
  });

  it('deduplicates AFTER parsing workbook header month so two "7月..." named files with headers 7月 and 8月 both survive (PR-P1-2)', async () => {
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

    await uploadOnLandingAndEnter([file7, file8Misnamed]);

    await waitFor(() => {
      expect(screen.getByText('2/12')).toBeTruthy();
      expect(screen.getByText('已载入文件（2 份）')).toBeTruthy();
    });
    expect(screen.getByText(/核定 22 天/)).toBeTruthy();
  });

  it('automatically separates different employees into isolated workspaces with header switcher (Link-P0-02)', async () => {
    const fileAlice = await makeCustomWorkbookFile({
      filename: '2026年1月_林远航.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】传感器寿命测试 - 14', days: 14 },
      },
    });
    const fileBob = await makeCustomWorkbookFile({
      filename: '2026年1月_周明轩.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '周明轩',
      entries: {
        7: { content: '《工业总线协议一致性规范》起草 - 19', days: 19 },
      },
    });

    render(<App />);
    const xlsxInput = screen.getByLabelText('选择月度考评表 .xlsx 文件');
    fireEvent.change(xlsxInput, { target: { files: [fileAlice, fileBob] } });

    await waitFor(() => {
      expect(
        screen.getByText('检测到不同人员或年度的月报，已按姓名与年度自动分仓隔离。'),
      ).toBeTruthy();
    });
    fireEvent.click(screen.getByRole('button', { name: '汇总生成年度考核表' }));
    fireEvent.click(within(screen.getByRole('dialog')).getByRole('button', { name: '确认生成' }));

    const switcher = screen.getByLabelText('切换人员与年度工作区') as HTMLSelectElement;
    expect(switcher.options.length).toBe(2);
    // Active partition corresponds to the last incoming report (周明轩 · 2026 年度)
    expect(switcher.value).toBe('周明轩::2026');
    expect(screen.getByText(/周明轩 · 2026 年度 · 1 个月 · 核定 19 天/)).toBeTruthy();

    // Switch to 林远航 workspace and verify strict content isolation
    fireEvent.change(switcher, { target: { value: '林远航::2026' } });
    await waitFor(() => {
      expect(screen.getByText(/林远航 · 2026 年度 · 1 个月 · 核定 14 天/)).toBeTruthy();
    });
    const paper = screen.getByLabelText('仪综所年度考核表正文');
    expect(paper.textContent).not.toContain('工业总线协议一致性规范');
  });

  it('fully resets meta (employeeName, attachments) on workspace reset and blocks false toast on corrupt upload (Link-P0-03 & Link-P1-07)', async () => {
    render(<App />);

    // Corrupt .xlsx upload shows error alert and NO success status toast
    const landingXlsxInput = screen.getByLabelText('选择月度考评表 .xlsx 文件');
    const badFile = new File([new Uint8Array([1, 2, 3, 4, 5])], '损坏月报.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    fireEvent.change(landingXlsxInput, { target: { files: [badFile] } });

    await waitFor(() => {
      expect(screen.getByRole('alert')).toBeTruthy();
    });
    expect(screen.queryByText(/已载入 1 份月报/)).toBeNull();

    // Load a valid workbook for Employee A, attach an image, and customize jobTitle
    const fileA = await makeCustomWorkbookFile({
      filename: '2026年3月_林远航.xlsx',
      periodHeader: '2026年3月工作考评表',
      employeeName: '林远航',
      entries: {
        6: { content: '传感器可靠性数据平台运维 - 16', days: 16 },
      },
    });
    fireEvent.change(landingXlsxInput, { target: { files: [fileA] } });
    fireEvent.click(await screen.findByRole('button', { name: '汇总生成年度考核表' }));
    fireEvent.click(within(await screen.findByRole('dialog')).getByRole('button', { name: '确认生成' }));

    await waitFor(() => {
      expect(screen.getByLabelText('仪综所年度考核表正文')).toBeTruthy();
    });

    fireEvent.change(screen.getByLabelText(/技术职务/), {
      target: { value: '正高级工程师' },
    });
    const attachInput = screen.getByLabelText('上传考核表附图 PNG 或 JPG');
    const pngFile = new File([new Uint8Array([137, 80, 78, 71])], '架构图.png', {
      type: 'image/png',
    });
    fireEvent.change(attachInput, { target: { files: [pngFile] } });
    await waitFor(() => {
      expect(screen.getByLabelText('移除附件 架构图.png')).toBeTruthy();
    });

    // Reset workspace completely
    fireEvent.click(screen.getByRole('button', { name: /清空重来/ }));
    await waitFor(() => {
      expect(screen.getByText('一、上传月度工作总结')).toBeTruthy();
    });

    // Upload a nameless workbook: previous Employee A's name, jobTitle, and attachment must NOT leak
    const namelessFile = await makeCustomWorkbookFile({
      filename: '3月月报.xlsx',
      periodHeader: '2026年3月工作考评表',
      employeeName: '',
      entries: {
        6: { content: '实验室标准源例行巡检 - 10', days: 10 },
      },
    });
    await uploadOnLandingAndEnter([namelessFile]);

    await waitFor(() => {
      expect(screen.getByLabelText('仪综所年度考核表正文')).toBeTruthy();
    });
    expect(screen.queryByLabelText('移除附件 架构图.png')).toBeNull();
    expect((screen.getByLabelText(/技术职务/) as HTMLInputElement).value).toBe('工程师');
    expect((screen.getByLabelText(/姓名/) as HTMLInputElement).value).not.toBe('林远航');
  });

  it('preserves manual text edits in AssessmentWordView across subsequent sidebar jobTitle and arbitration updates (Link-P1-03)', async () => {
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
    fireEvent.click(screen.getByRole('button', { name: '完成' }));
    expect(screen.getByText(customSelfEval)).toBeTruthy();

    // 2. Edit active project segment custom text in side inspector
    const customSegSentence = '手动微调后的项目年度收官定稿表述。';
    const segTextarea = screen.getByLabelText(/直接修改文字/) as HTMLTextAreaElement;
    fireEvent.change(segTextarea, { target: { value: customSegSentence } });
    expect(
      screen.getByLabelText('仪综所年度考核表正文').textContent,
    ).toContain(customSegSentence);

    // 3. Change jobTitle in sidebar and switch arbitration option in 待核对 tab
    fireEvent.change(screen.getByLabelText(/技术职务/), {
      target: { value: '高级工程师' },
    });
    expect(screen.getByLabelText('仪综所年度考核表封面').textContent).toContain('高级工程师');

    fireEvent.click(screen.getByRole('tab', { name: /待核对/ }));
    const radios = screen.getAllByRole('radio') as HTMLInputElement[];
    const uncheckedRadio = radios.find((r) => !r.checked);
    if (uncheckedRadio) {
      fireEvent.click(uncheckedRadio);
    }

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
      filename: '2026年1月.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '林远航',
      entries: { 6: { content: '传感数据台账原型设计 - 8', days: 8 } },
    });
    const f2 = await makeCustomWorkbookFile({
      filename: '2026年5月.xlsx',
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

    // Verify /synthesize already received the post-disambiguation merged project name in intermediate ledger!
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

  it('[P1-A] deleting the last monthly report or uploading a mismatched landing priorDocx leaves zero prior baseline/attachments/overrides leak into next employee', async () => {
    render(<App />);

    // 1. Upload Employee A (林远航) Month 3 workbook
    const fileA = await makeCustomWorkbookFile({
      filename: '2026年3月_林远航.xlsx',
      periodHeader: '2026年3月工作考评表',
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】传感器老化测试 - 14', days: 14 },
      },
    });
    await uploadOnLandingAndEnter([fileA]);
    await waitFor(() => {
      expect(screen.getByLabelText('仪综所年度考核表正文')).toBeTruthy();
    });

    // Attach Employee A's priorDocx, PNG attachment, custom doc field, and project rename
    const priorA = await makeSyntheticPriorDocxFile({
      filename: '林远航2025考核表.docx',
      year: 2025,
      employeeName: '林远航',
      goalsOverview: '围绕中心方向，聚焦“林远航2025专属高可靠传感主线”开展工作。',
      suggestionsSample: '林远航2025专属意见建议基线文本。',
    });
    fireEvent.change(screen.getByLabelText('选择上年考核表 .docx 基线文件'), {
      target: { files: [priorA] },
    });
    await waitFor(() => {
      const txt = screen.getByLabelText('仪综所年度考核表正文').textContent ?? '';
      expect(txt).toContain('林远航2025专属高可靠传感主线');
      expect(txt).toContain('林远航2025专属意见建议基线文本。');
    });

    const pngFile = new File([new Uint8Array([137, 80, 78, 71])], '林远航附图.png', {
      type: 'image/png',
    });
    fireEvent.change(screen.getByLabelText('上传考核表附图 PNG 或 JPG'), {
      target: { files: [pngFile] },
    });
    await waitFor(() => {
      expect(screen.getByLabelText('移除附件 林远航附图.png')).toBeTruthy();
    });

    fireEvent.click(screen.getByTitle('点击编辑「自我评价」'));
    fireEvent.change(screen.getByLabelText(/编辑：自我评价/), {
      target: { value: '林远航专属自评残留探针。' },
    });
    fireEvent.click(screen.getByRole('button', { name: '完成' }));

    // Delete the ONLY monthly report of Employee A -> returns to clean landing screen
    fireEvent.click(screen.getByRole('button', { name: '移除文件 2026年3月_林远航.xlsx' }));
    await waitFor(() => {
      expect(screen.getByText('一、上传月度工作总结')).toBeTruthy();
    });
    expect(screen.queryByText(/上年基线：林远航2025考核表/)).toBeNull();

    // Now upload Employee B (周明轩) Month 3 workbook -> zero Employee A state may bleed
    const fileB = await makeCustomWorkbookFile({
      filename: '2026年3月_周明轩.xlsx',
      periodHeader: '2026年3月工作考评表',
      employeeName: '周明轩',
      entries: {
        7: { content: '《工业总线一致性测试规范》草案编制 - 16', days: 16 },
      },
    });
    await uploadOnLandingAndEnter([fileB]);
    await waitFor(() => {
      expect(screen.getByText(/周明轩 · 2026 年度 · 1 个月 · 核定 16 天/)).toBeTruthy();
    });

    const paperTextB = screen.getByLabelText('仪综所年度考核表正文').textContent ?? '';
    expect(paperTextB).not.toContain('林远航2025专属高可靠传感主线');
    expect(paperTextB).not.toContain('林远航2025专属意见建议基线文本。');
    expect(paperTextB).not.toContain('林远航专属自评残留探针。');
    expect(screen.queryByLabelText('移除附件 林远航附图.png')).toBeNull();
    expect(screen.queryByText(/上年考核表基线/)).toBeNull();

    // Reset and test Half 2: uploading 李四's monthly xlsx and rejecting mismatched 张三 priorDocx in workbench
    fireEvent.click(screen.getByRole('button', { name: /清空重来/ }));
    await waitFor(() => {
      expect(screen.getByText('一、上传月度工作总结')).toBeTruthy();
    });

    const fileLi = await makeCustomWorkbookFile({
      filename: '2026年4月_李四.xlsx',
      periodHeader: '2026年4月工作考评表',
      employeeName: '李四',
      entries: {
        6: { content: '智能传感器计量校准台账升级 - 15', days: 15 },
      },
    });
    await uploadOnLandingAndEnter([fileLi]);

    const priorZhang = await makeSyntheticPriorDocxFile({
      filename: '张三2025考核表.docx',
      year: 2025,
      employeeName: '张三',
      goalsOverview: '围绕方向，聚焦“张三2025专属重点目标不可混入李四”开展工作。',
      suggestionsSample: '张三2025专属意见建议不可混入李四。',
    });
    fireEvent.change(screen.getByLabelText('选择上年考核表 .docx 基线文件'), {
      target: { files: [priorZhang] },
    });

    await waitFor(() => {
      expect(
        screen.getByRole('alert').textContent,
      ).toContain('与当前工作区人员「李四」不一致，已拒绝混入');
    });
    const liText = screen.getByLabelText('仪综所年度考核表正文').textContent ?? '';
    expect(liText).not.toContain('张三2025专属重点目标不可混入李四');
    expect(liText).not.toContain('张三2025专属意见建议不可混入李四。');
  });

  it('[P1-B] isolates staged inline monthly drafts per workspace partition when switching between employees', async () => {
    const fileAlice = await makeCustomWorkbookFile({
      filename: '2026年1月_林远航.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '林远航',
      entries: { 1: { content: '【24工业MEMS】1月可靠性摸底 - 12', days: 12 } },
    });
    const fileBob = await makeCustomWorkbookFile({
      filename: '2026年1月_周明轩.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '周明轩',
      entries: { 7: { content: '《工业传感器接口标准》立项调研 - 15', days: 15 } },
    });

    render(<App />);
    await uploadOnLandingAndEnter([fileAlice, fileBob]);

    const switcher = (await screen.findByLabelText('切换人员与年度工作区')) as HTMLSelectElement;
    fireEvent.change(switcher, { target: { value: '林远航::2026' } });
    await waitFor(() => {
      expect(screen.getByText(/林远航 · 2026 年度 · 1 个月/)).toBeTruthy();
    });

    // Stage a Month 11 Category 1 draft in 林远航's partition
    const monthGridA = screen.getByRole('list', { name: '全年月份覆盖状态' });
    fireEvent.click(within(monthGridA).getByText('11 月'));
    fireEvent.change(screen.getByLabelText('补录所属业务类别'), { target: { value: '1' } });
    fireEvent.change(screen.getByLabelText('补录投入天数'), { target: { value: '8' } });
    fireEvent.change(screen.getByLabelText('补录工作内容'), {
      target: { value: '【24工业MEMS】林远航11月暂存记录 - 8' },
    });
    fireEvent.click(screen.getByRole('button', { name: '暂存并续添他类' }));
    expect(screen.getByText('纵向项目执行 · 8 天')).toBeTruthy();

    // Switch to 周明轩's partition -> Month 11 draft must be completely clean
    fireEvent.change(switcher, { target: { value: '周明轩::2026' } });
    await waitFor(() => {
      expect(screen.getByText(/周明轩 · 2026 年度 · 1 个月/)).toBeTruthy();
    });
    expect(screen.queryByLabelText('补录工作内容')).toBeNull();

    const monthGridB = screen.getByRole('list', { name: '全年月份覆盖状态' });
    fireEvent.click(within(monthGridB).getByText('11 月'));
    expect(screen.queryByText('纵向项目执行 · 8 天')).toBeNull();
    expect((screen.getByLabelText('补录工作内容') as HTMLTextAreaElement).value).toBe('');

    // Switch back to 林远航's partition -> 林远航's Month 11 staged draft is restored
    fireEvent.change(switcher, { target: { value: '林远航::2026' } });
    await waitFor(() => {
      expect(screen.getByText(/林远航 · 2026 年度 · 1 个月/)).toBeTruthy();
    });
    const monthGridA2 = screen.getByRole('list', { name: '全年月份覆盖状态' });
    fireEvent.click(within(monthGridA2).getByText('11 月'));
    expect(screen.getByText('纵向项目执行 · 8 天')).toBeTruthy();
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

    fireEvent.change(screen.getByLabelText('选择月度考评表 .xlsx 文件'), {
      target: { files: [slowFileA] },
    });

    // Switch authenticated viewer to Account B BEFORE Account A's slow File.arrayBuffer() resolves
    currentSubject = 'user-b@itei.cn';
    Object.defineProperty(document, 'visibilityState', {
      configurable: true,
      get: () => 'visible',
    });
    fireEvent(document, new Event('visibilitychange'));

    await waitFor(() => {
      expect(screen.getByLabelText('当前已登录账号').textContent).toBe('周明轩');
    });

    // Now resolve Account A's arrayBuffer(): it MUST be discarded by the pre-await guard token
    resolveSlowRead(realArrayBuffer);
    await new Promise((r) => setTimeout(r, 80));

    expect(screen.getByText('一、上传月度工作总结')).toBeTruthy();
    expect(screen.queryByLabelText('仪综所年度考核表正文')).toBeNull();
    expect(document.body.textContent).not.toContain('AccountA绝密课题内容');
  });

  it('[P1-D] preserves manual project rename and custom paragraph edit on Month 3 after backfilling Month 1 with a brand-new project', async () => {
    const fileMonth3 = await makeCustomWorkbookFile({
      filename: '2026年3月_林远航.xlsx',
      periodHeader: '2026年3月工作考评表',
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】完成高温振动耦合可靠性试验 - 12', days: 12 },
      },
    });
    const fileMonth1NewProject = await makeCustomWorkbookFile({
      filename: '2026年1月_林远航.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '林远航',
      entries: {
        1: { content: '【25太赫兹】太赫兹精密无损检测探头立项论证 - 18', days: 18 },
      },
    });

    render(<App />);
    await uploadOnLandingAndEnter([fileMonth3]);

    await waitFor(() => {
      expect(screen.getByLabelText('仪综所年度考核表正文')).toBeTruthy();
    });

    // 1. Edit Month 3 project's paragraph custom text in Word inspector
    const customMemsProse = '【24工业MEMS】经人工审定后的高温振动可靠性年度收官表述。';
    const segEditor = screen.getByLabelText(/直接修改文字/) as HTMLTextAreaElement;
    fireEvent.change(segEditor, { target: { value: customMemsProse } });
    expect(screen.getByLabelText('仪综所年度考核表正文').textContent).toContain(customMemsProse);

    // 2. Rename Month 3 project in Projects tab
    fireEvent.click(screen.getByRole('tab', { name: /项目/ }));
    fireEvent.click(screen.getByRole('button', { name: /改名/ }));
    const renameInput = screen.getByLabelText('修改项目规范名称') as HTMLInputElement;
    fireEvent.change(renameInput, { target: { value: '工业MEMS传感器高可靠攻关课题' } });
    fireEvent.click(screen.getByRole('button', { name: '保存' }));
    await waitFor(() => {
      expect(screen.getAllByText(/工业MEMS传感器高可靠攻关课题/).length).toBeGreaterThanOrEqual(1);
    });

    // 3. Switch back to Data tab and backfill Month 1 with an earlier unrelated project
    fireEvent.click(screen.getByRole('tab', { name: /资料/ }));
    fireEvent.change(screen.getByLabelText('追加导入月度考评表 .xlsx 文件'), {
      target: { files: [fileMonth1NewProject] },
    });

    await waitFor(() => {
      expect(screen.getByText('2/12')).toBeTruthy();
      expect(screen.getByText(/核定 30 天/)).toBeTruthy();
    });

    // Both the custom paragraph text AND the manual project rename must survive Month 1 backfill
    const updatedPaperText = screen.getByLabelText('仪综所年度考核表正文').textContent ?? '';
    expect(updatedPaperText).toContain(customMemsProse);

    fireEvent.click(screen.getByRole('tab', { name: /项目/ }));
    const sidebar = screen.getByLabelText('资料、核对与项目控制栏');
    expect(within(sidebar).getByText(/工业MEMS传感器高可靠攻关课题/)).toBeTruthy();
    expect(within(sidebar).getByText(/25太赫兹/)).toBeTruthy();
  });

  it('[P1-E] resolves root-anchored /api/annual/health under /annual/ subpath, enforces auth-first IndexedDB hydration, isolates accounts, and purges cache on reset', async () => {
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

    // 1. Must call root-anchored /api/annual/health (NOT /annual/api/annual/health)
    expect(fetchedUrls).toContain('/api/annual/health');
    expect(fetchedUrls).not.toContain('/annual/api/annual/health');
    expect(fetchedUrls).not.toContain('./api/annual/health');

    // 2. Auth-first gate: zero IndexedDB open calls while /api/annual/health is still pending
    expect(idbHarness.openCalls.length).toBe(0);

    // Resolve health as Account A (alice@itei.cn)
    resolveInitialHealth(makeHealthResponse('alice@itei.cn'));
    await waitFor(() => {
      expect(screen.getByLabelText('当前已登录账号').textContent).toBe('林远航');
      expect(idbHarness.openCalls.length).toBeGreaterThanOrEqual(1);
    });

    // Upload Month 3 workbook and customize selfEvaluation for Account A
    const fileAlice = await makeCustomWorkbookFile({
      filename: '2026年3月_林远航.xlsx',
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
    fireEvent.click(screen.getByRole('button', { name: '完成' }));

    // Unmount flushes pending auto-save into Alice's account-scoped IndexedDB database
    firstMount.unmount();
    await new Promise((r) => setTimeout(r, 30));
    expect(idbHarness.databases.size).toBe(1);

    // 3. Remount under Account B (bob@itei.cn) -> must NOT hydrate Alice's workspace
    currentSubject = 'bob@itei.cn';
    const bobMount = render(<App />);
    await waitFor(() => {
      expect(screen.getByLabelText('当前已登录账号').textContent).toBe('周明轩');
    });
    await new Promise((r) => setTimeout(r, 30));
    expect(screen.getByText('一、上传月度工作总结')).toBeTruthy();
    expect(document.body.textContent).not.toContain('Alice账号IndexedDB持久化专属自评。');
    bobMount.unmount();

    // 4. Remount under Account A (alice@itei.cn) -> automatically hydrates Alice's saved workspace
    currentSubject = 'alice@itei.cn';
    const aliceReloadMount = render(<App />);
    await waitFor(() => {
      expect(screen.getByLabelText('当前已登录账号').textContent).toBe('林远航');
      expect(screen.getByLabelText('仪综所年度考核表正文').textContent).toContain(
        'Alice账号IndexedDB持久化专属自评。',
      );
    });
    expect(screen.getByText(/核定 17 天/)).toBeTruthy();

    // 5. Clicking 清空重来 purges Alice's IndexedDB database so next reload is empty
    fireEvent.click(screen.getByRole('button', { name: /清空重来/ }));
    await waitFor(() => {
      expect(screen.getByText('已清空当前账号工作台及本机缓存。')).toBeTruthy();
      expect(idbHarness.deleteCalls.length).toBe(1);
    });
    aliceReloadMount.unmount();

    render(<App />);
    await waitFor(() => {
      expect(screen.getByLabelText('当前已登录账号').textContent).toBe('林远航');
    });
    await new Promise((r) => setTimeout(r, 30));
    expect(screen.getByText('一、上传月度工作总结')).toBeTruthy();
  });

  it('[P2-F] exports and restores priorBaseline, llmDisambigPatch, llmSynthPatch, and draftsByMonth in v2 JSON snapshot and preserves them across Month 11 append', async () => {
    vi.spyOn(globalThis, 'fetch').mockImplementation(async (input) => {
      const url = typeof input === 'string' ? input : input.toString();
      if (url === '/api/annual/health') {
        return new Response(
          JSON.stringify({
            ok: true,
            llmConfigured: true,
            activeProvider: 'gemini',
            viewer: {
              authenticated: true,
              subject: 'lin@itei.cn',
              name: '林远航',
              email: 'lin@itei.cn',
            },
          }),
          { status: 200, headers: { 'Content-Type': 'application/json' } },
        );
      }
      if (url === '/api/annual/disambiguate') {
        return new Response(JSON.stringify({ merges: [], renames: [] }), {
          status: 200,
          headers: { 'Content-Type': 'application/json' },
        });
      }
      if (url === '/api/annual/synthesize') {
        return new Response(
          JSON.stringify({
            selfEvaluation: '快照跨月追加后仍保留的大模型润色自我评价。',
          }),
          { status: 200, headers: { 'Content-Type': 'application/json' } },
        );
      }
      return new Response('Not Found', { status: 404 });
    });

    let exportedBlob: Blob | null = null;
    vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
    const origCreateObjectUrl = URL.createObjectURL;
    const origRevokeObjectUrl = URL.revokeObjectURL;
    URL.createObjectURL = vi.fn((obj: Blob | MediaSource) => {
      if (obj instanceof Blob) {
        exportedBlob = obj;
      }
      return 'blob:itei-snapshot-test';
    });
    URL.revokeObjectURL = vi.fn();

    try {
      const firstApp = render(<App />);
      await waitFor(() => {
        expect(screen.getByLabelText('当前已登录账号').textContent).toBe('林远航');
      });

      const fileM3 = await makeCustomWorkbookFile({
        filename: '2026年3月_林远航.xlsx',
        periodHeader: '2026年3月工作考评表',
        employeeName: '林远航',
        entries: { 1: { content: '【24工业MEMS】3月可靠性试验执行 - 14', days: 14 } },
      });
      await uploadOnLandingAndEnter([fileM3]);
      await waitFor(() => {
        expect(screen.getByLabelText('仪综所年度考核表正文')).toBeTruthy();
      });

      // Attach priorDocx baseline
      const priorDocx = await makeSyntheticPriorDocxFile({
        filename: '林远航2025考核表.docx',
        year: 2025,
        employeeName: '林远航',
        goalsOverview: '围绕中心方向，聚焦“快照保存并跨月保留的上年重点主线”开展工作。',
        suggestionsSample: '快照保存并跨月保留的上年意见建议基线。',
      });
      fireEvent.change(screen.getByLabelText('选择上年考核表 .docx 基线文件'), {
        target: { files: [priorDocx] },
      });
      await waitFor(() => {
        const txt = screen.getByLabelText('仪综所年度考核表正文').textContent ?? '';
        expect(txt).toContain('快照保存并跨月保留的上年重点主线');
        expect(txt).toContain('快照保存并跨月保留的上年意见建议基线。');
      });

      // Trigger LLM enhance so llmSynthPatch is populated
      fireEvent.click(screen.getByRole('button', { name: /智能润色/ }));
      await waitFor(() => {
        expect(screen.getByLabelText('仪综所年度考核表正文').textContent).toContain(
          '快照跨月追加后仍保留的大模型润色自我评价。',
        );
      });

      // Stage a Month 12 inline draft
      const monthGrid = screen.getByRole('list', { name: '全年月份覆盖状态' });
      fireEvent.click(within(monthGrid).getByText('12 月'));
      fireEvent.change(screen.getByLabelText('补录所属业务类别'), { target: { value: '6' } });
      fireEvent.change(screen.getByLabelText('补录投入天数'), { target: { value: '5' } });
      fireEvent.change(screen.getByLabelText('补录工作内容'), {
        target: { value: '12月快照暂存平台巡检记录 - 5' },
      });
      fireEvent.click(screen.getByRole('button', { name: '暂存并续添他类' }));

      // Export v2 workspace JSON snapshot
      fireEvent.click(screen.getByRole('button', { name: /保存快照/ }));
      expect(exportedBlob).not.toBeNull();
      const snapshotBuf = await exportedBlob!.arrayBuffer();
      const snapshotJsonText = new TextDecoder().decode(snapshotBuf);
      const parsedSnap = JSON.parse(snapshotJsonText) as Record<string, unknown>;
      expect(parsedSnap.priorBaseline).toBeTruthy();
      expect(parsedSnap.llmSynthPatch).toBeTruthy();
      expect(parsedSnap.draftsByMonth).toBeTruthy();

      firstApp.unmount();

      // Mount a brand-new <App />, enter workbench, import the snapshot, and append Month 11
      render(<App />);
      await waitFor(() => {
        expect(screen.getByLabelText('当前已登录账号').textContent).toBe('林远航');
      });

      const seedXlsx = await makeCustomWorkbookFile({
        filename: '2026年1月_恢复占位.xlsx',
        periodHeader: '2026年1月工作考评表',
        employeeName: '林远航',
        entries: { 6: { content: '恢复快照前占位记录 - 2', days: 2 } },
      });
      await uploadOnLandingAndEnter([seedXlsx]);

      const snapFile = new File([snapshotJsonText], '林远航_2026_工作台快照.json', {
        type: 'application/json',
      });
      fireEvent.change(screen.getByLabelText('恢复工作区快照 .json'), {
        target: { files: [snapFile] },
      });

      await waitFor(() => {
        expect(screen.getByText('1/12')).toBeTruthy();
      });

      // Append Month 11 workbook (triggers runAnnualSynthesisPipeline with priorBuffer === null and restored priorBaseline)
      const fileM11 = await makeCustomWorkbookFile({
        filename: '2026年11月_林远航.xlsx',
        periodHeader: '2026年11月工作考评表',
        employeeName: '林远航',
        entries: { 1: { content: '【24工业MEMS】11月结题验收报告定稿 - 15', days: 15 } },
      });
      fireEvent.change(screen.getByLabelText('追加导入月度考评表 .xlsx 文件'), {
        target: { files: [fileM11] },
      });

      await waitFor(() => {
        expect(screen.getByText('2/12')).toBeTruthy();
        expect(screen.getByText(/核定 29 天/)).toBeTruthy();
      });

      const finalPaperText = screen.getByLabelText('仪综所年度考核表正文').textContent ?? '';
      expect(finalPaperText).toContain('快照保存并跨月保留的上年重点主线');
      expect(finalPaperText).toContain('快照保存并跨月保留的上年意见建议基线。');
      expect(finalPaperText).toContain('快照跨月追加后仍保留的大模型润色自我评价。');

      // Month 12 staged draft from snapshot is also preserved
      const restoredMonthGrid = screen.getByRole('list', { name: '全年月份覆盖状态' });
      fireEvent.click(within(restoredMonthGrid).getByText('12 月'));
      expect(screen.getByText('实验室和平台运维 · 5 天')).toBeTruthy();
    } finally {
      URL.createObjectURL = origCreateObjectUrl;
      URL.revokeObjectURL = origRevokeObjectUrl;
    }
  });

  it('merges inline category supplement into an existing covered month by default, while supporting explicit whole-month replacement ([R3-P1-1])', async () => {
    render(<App />);

    const fileM10 = await makeCustomWorkbookFile({
      filename: '2026年10月_林远航.xlsx',
      periodHeader: '2026年10月工作考评表',
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】10月寿命试验数据汇交 - 12', days: 12 },
        6: { content: '(1) 传感器可靠性数据平台（SRDP）10月运维巡检 - 6', days: 6 },
      },
    });
    await uploadOnLandingAndEnter([fileM10]);

    await waitFor(() => {
      expect(screen.getByText(/核定 18 天/)).toBeTruthy();
    });

    // Click already-covered Month 10 and supplement Category 7 (4 days) via default merge
    const monthGrid = screen.getByRole('list', { name: '全年月份覆盖状态' });
    fireEvent.click(within(monthGrid).getByText('10 月'));
    fireEvent.change(screen.getByLabelText('补录所属业务类别'), { target: { value: '7' } });
    fireEvent.change(screen.getByLabelText('补录投入天数'), { target: { value: '4' } });
    fireEvent.change(screen.getByLabelText('补录工作内容'), {
      target: { value: '完成《工业智能传感器数字接口通用技术要求》10月标准送审修改 - 4' },
    });
    fireEvent.click(screen.getByRole('button', { name: '合并保存 10 月' }));

    // Original 12 + 6 = 18 days PLUS new 4 days = 22 days, and original longitudinal project survives
    await waitFor(() => {
      expect(screen.getByText(/核定 22 天/)).toBeTruthy();
    });
    const mergedPaperText = screen.getByLabelText('仪综所年度考核表正文').textContent ?? '';
    expect(mergedPaperText).toContain('24工业MEMS');
    expect(mergedPaperText).toContain('传感器可靠性数据平台');
    expect(mergedPaperText).toContain('工业智能传感器数字接口通用技术要求');

    // Now test explicit whole-month replacement via dedicated button
    const monthGridAfter = screen.getByRole('list', { name: '全年月份覆盖状态' });
    fireEvent.click(within(monthGridAfter).getByText('10 月'));
    fireEvent.change(screen.getByLabelText('补录所属业务类别'), { target: { value: '8' } });
    fireEvent.change(screen.getByLabelText('补录投入天数'), { target: { value: '5' } });
    fireEvent.change(screen.getByLabelText('补录工作内容'), {
      target: { value: '10月专项安全生产整月脱产轮训 - 5' },
    });
    fireEvent.click(screen.getByRole('button', { name: '整月替换 10 月' }));

    await waitFor(() => {
      expect(screen.getByText(/核定 5 天/)).toBeTruthy();
    });
  });

  it('preserves assigned year of yearless reports in an established 2025 workspace when a 2026 same-month report is appended ([R3-P1-2])', async () => {
    render(<App />);

    const m1_2025 = await makeCustomWorkbookFile({
      filename: '2025年1月_林远航.xlsx',
      periodHeader: '2025年1月工作考评表',
      employeeName: '林远航',
      entries: { 1: { content: '【24工业MEMS】2025年1月基线测试 - 10', days: 10 } },
    });
    const m2_yearless = await makeCustomWorkbookFile({
      filename: '林远航_2月考评表.xlsx',
      periodHeader: '2月工作考评表',
      employeeName: '林远航',
      entries: { 3: { content: '[2025年2月老横向传感器标定]：完成样机联调 - 11', days: 11 } },
    });

    await uploadOnLandingAndEnter([m1_2025, m2_yearless]);

    await waitFor(() => {
      expect(screen.getByText(/2025 年度 · 2 个月 · 核定 21 天/)).toBeTruthy();
    });

    // Now append an explicitly-labeled 2026 February report
    const m2_2026 = await makeCustomWorkbookFile({
      filename: '2026年2月_林远航.xlsx',
      periodHeader: '2026年2月工作考评表',
      employeeName: '林远航',
      entries: { 6: { content: '2026年2月新平台升级迭代 - 9', days: 9 } },
    });

    fireEvent.change(screen.getByLabelText('追加导入月度考评表 .xlsx 文件'), {
      target: { files: [m2_2026] },
    });

    // Active workspace switches to new 2026 partition (1 month, 9 days)
    await waitFor(() => {
      expect(screen.getByText(/2026 年度 · 1 个月 · 核定 9 天/)).toBeTruthy();
    });

    // Switch back to 2025 partition: old yearless February MUST still be intact (2 months, 21 days)!
    const partitionSwitcher = screen.getByLabelText('切换人员与年度工作区') as HTMLSelectElement;
    fireEvent.change(partitionSwitcher, { target: { value: '林远航::2025' } });

    await waitFor(() => {
      expect(screen.getByText(/2025 年度 · 2 个月 · 核定 21 天/)).toBeTruthy();
    });
    expect(screen.getByLabelText('仪综所年度考核表正文').textContent).toContain(
      '2025年2月老横向传感器标定',
    );
  });

  it('serializes concurrent append uploads onto the same workspace without losing either batch ([R3-P2-1])', async () => {
    render(<App />);

    const m1 = await makeCustomWorkbookFile({
      filename: '2026年1月_林远航.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '林远航',
      entries: { 1: { content: '【24工业MEMS】1月大纲设计 - 10', days: 10 } },
    });
    await uploadOnLandingAndEnter([m1]);

    await waitFor(() => {
      expect(screen.getByText(/1 个月 · 核定 10 天/)).toBeTruthy();
    });

    const m3 = await makeCustomWorkbookFile({
      filename: '2026年3月_林远航.xlsx',
      periodHeader: '2026年3月工作考评表',
      employeeName: '林远航',
      entries: { 1: { content: '【24工业MEMS】3月样片老化 - 8', days: 8 } },
    });
    const m4 = await makeCustomWorkbookFile({
      filename: '2026年4月_林远航.xlsx',
      periodHeader: '2026年4月工作考评表',
      employeeName: '林远航',
      entries: { 6: { content: '4月传感器可靠性数据平台迭代 - 7', days: 7 } },
    });

    const appendInput = screen.getByLabelText('追加导入月度考评表 .xlsx 文件');
    // Fire two separate append events synchronously in the same tick without awaiting the first
    fireEvent.change(appendInput, { target: { files: [m3] } });
    fireEvent.change(appendInput, { target: { files: [m4] } });

    await waitFor(() => {
      expect(screen.getByText(/3 个月 · 核定 25 天/)).toBeTruthy();
    });
  });

  it('encodes 2 MB PNG attachment compactly in exported snapshot and restores genuine Uint8Array on import ([R3-P2-2])', async () => {
    const origCreateObjectUrl = URL.createObjectURL;
    const origRevokeObjectUrl = URL.revokeObjectURL;
    let exportedBlob: Blob | null = null;
    URL.createObjectURL = vi.fn((obj: Blob | MediaSource) => {
      if (obj instanceof Blob) {
        exportedBlob = obj;
      }
      return 'blob:itei-compact-snap';
    });
    URL.revokeObjectURL = vi.fn();

    try {
      const firstApp = render(<App />);
      const m1 = await makeCustomWorkbookFile({
        filename: '2026年1月_林远航.xlsx',
        periodHeader: '2026年1月工作考评表',
        employeeName: '林远航',
        entries: { 6: { content: '平台架构研发与测试 - 12', days: 12 } },
      });
      await uploadOnLandingAndEnter([m1]);
      await waitFor(() => {
        expect(screen.getByText(/核定 12 天/)).toBeTruthy();
      });

      // Upload a 2.1 MB synthetic PNG attachment (starts with PNG magic header)
      const twoMbBytes = new Uint8Array(2_100_000);
      twoMbBytes.set([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a], 0);
      for (let i = 8; i < 256; i++) {
        twoMbBytes[i] = i & 0xff;
      }
      const bigPng = new File([twoMbBytes], '平台架构大图.png', { type: 'image/png' });
      fireEvent.change(screen.getByLabelText('上传考核表附图 PNG 或 JPG'), {
        target: { files: [bigPng] },
      });
      await waitFor(() => {
        expect(screen.getByLabelText('附件图注 平台架构大图.png')).toBeTruthy();
      });

      fireEvent.click(screen.getByRole('button', { name: /保存快照/ }));
      expect(exportedBlob).not.toBeNull();
      // 2.1 MB binary in Base64 is ~2.8 MB (instead of 23+ MB expanded numeric keys)
      expect(exportedBlob!.size).toBeLessThan(4 * 1024 * 1024);

      const snapshotText = new TextDecoder().decode(await exportedBlob!.arrayBuffer());
      firstApp.unmount();

      render(<App />);
      const seedForRestore = await makeCustomWorkbookFile({
        filename: '2026年2月_占位.xlsx',
        periodHeader: '2026年2月工作考评表',
        employeeName: '林远航',
        entries: { 6: { content: '恢复前占位 - 1', days: 1 } },
      });
      await uploadOnLandingAndEnter([seedForRestore]);
      const snapFile = new File([snapshotText], '带大图快照.json', { type: 'application/json' });
      fireEvent.change(screen.getByLabelText('恢复工作区快照 .json'), {
        target: { files: [snapFile] },
      });

      await waitFor(() => {
        expect(screen.getByText(/核定 12 天/)).toBeTruthy();
      });
      expect(screen.queryByRole('alert')).toBeNull();
      expect(screen.getByLabelText('附件图注 平台架构大图.png')).toBeTruthy();

      // Verify clean DOCX export succeeds with restored genuine Uint8Array attachment
      const parsedRaw = JSON.parse(snapshotText) as {
        ledger: import('../src/core/contract').CanonicalAnnualLedger;
      };
      expect(parsedRaw.ledger).toBeTruthy();
      fireEvent.click(screen.getByRole('button', { name: /导出文件/ }));
      fireEvent.click(screen.getByRole('button', { name: /正式清稿/ }));
      await waitFor(() => {
        expect(screen.getByText(/导出完成/)).toBeTruthy();
      });
      expect(screen.queryByRole('alert')).toBeNull();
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

      // Stays on landing page and displays synced 3x4 calendar progress & 继续添加文件 button!
      await waitFor(() => {
        expect(screen.getByText(/已上传 1 \/ 12 个月/)).toBeTruthy();
        expect(screen.getByRole('button', { name: '继续添加文件' })).toBeTruthy();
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

  it('preserves active workspace intact when importing a malformed snapshot missing document.categorySegments ([R4-P1-2])', async () => {
    render(<App />);

    const fileM5 = await makeCustomWorkbookFile({
      filename: '2026年5月_林远航.xlsx',
      periodHeader: '2026年5月工作考评表',
      employeeName: '林远航',
      entries: { 1: { content: '【24工业MEMS】5月中期验证测试 - 13', days: 13 } },
    });
    await uploadOnLandingAndEnter([fileM5]);
    await waitFor(() => {
      expect(screen.getByText(/核定 13 天/)).toBeTruthy();
    });

    // Malformed JSON: has ledger.document and ledger.categories objects, but misses categorySegments
    const brokenSnap = JSON.stringify({
      version: 2,
      ledger: {
        document: { coverYear: 2026 },
        categories: {},
      },
    });
    const badFile = new File([brokenSnap], '损坏快照.json', { type: 'application/json' });
    fireEvent.change(screen.getByLabelText('恢复工作区快照 .json'), {
      target: { files: [badFile] },
    });

    await waitFor(() => {
      expect(screen.getByRole('alert').textContent).toContain('快照文件缺少年度汇总结构');
    });
    // Existing workspace MUST remain intact!
    expect(screen.getByText(/核定 13 天/)).toBeTruthy();
    expect(screen.getByLabelText('仪综所年度考核表正文').textContent).toContain('24工业MEMS');
  });

  it('does not overwrite unsaved local draft during debounce window on cross-tab ACCOUNT_UPDATED ([R4-P1-3])', async () => {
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
        filename: '2026年1月_林远航.xlsx',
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

      // User starts typing a fresh local inline Month 11 draft (now inside 180ms debounce window)
      const monthGrid = screen.getByRole('list', { name: '全年月份覆盖状态' });
      fireEvent.click(within(monthGrid).getByText('11 月'));
      const textarea = screen.getByLabelText('补录工作内容') as HTMLTextAreaElement;
      fireEvent.change(textarea, {
        target: { value: '正在本地输入尚未落盘的草稿内容 - 6' },
      });

      // Immediately receive ACCOUNT_UPDATED from remote tab before 180ms debounce fires
      const remoteChannel = new MockBC('itei_annual_account_sync_v1');
      remoteChannel.postMessage({
        type: 'ACCOUNT_UPDATED',
        accountScope: 'local-offline',
        updatedAt: remoteEmptyState.updatedAt,
        senderId: 'other-tab-id',
      });

      await new Promise((r) => setTimeout(r, 40));
      expect((screen.getByLabelText('补录工作内容') as HTMLTextAreaElement).value).toBe(
        '正在本地输入尚未落盘的草稿内容 - 6',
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
});
