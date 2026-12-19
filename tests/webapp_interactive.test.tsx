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
  it('supports minimal upload, in-place 3x4 calendar with hover file info preview, supplementing explicit month-named files, and confirmation modal before entering workbench', async () => {
    const fileJuly = await makeCustomWorkbookFile({
      filename: '林远航-7月.xlsx',
      periodHeader: '传感与仪器中心员工月工作考评表',
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】完成高温老化阶段试验 - 11', days: 11 },
      },
    });

    const fileAug = await makeCustomWorkbookFile({
      filename: '林远航-8月.xlsx',
      periodHeader: '传感与仪器中心员工月工作考评表',
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】完成寿命退化曲线建模 - 13', days: 13 },
      },
    });

    render(<App />);

    // 1. Header & Footer have clean institutional copy; landing has strictly ONE button
    expect(screen.getByText('年度工作总结')).toBeTruthy();
    expect(document.body.textContent).not.toContain('本地浏览器安全处理');
    const landingMain = screen.getByRole('main', { name: '上传月度工作总结' });
    expect(within(landingMain).getAllByRole('button').length).toBe(1);
    expect(within(landingMain).getByRole('button', { name: '从电脑选择文件' })).toBeTruthy();

    // 2. Upload 2 month-named files -> dropzone transforms into pure 3x4 calendar (no table), placing 7月 & 8月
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
    expect(pop.textContent).toContain('林远航-7月.xlsx');
    expect(pop.textContent).toContain('工作量 11 天');

    // 3. Supplement a 3rd month-named file (9月)
    const fileSep = await makeCustomWorkbookFile({
      filename: '林远航-9月.xlsx',
      periodHeader: '传感与仪器中心员工月工作考评表',
      employeeName: '林远航',
      entries: {
        6: { content: '传感器可靠性数据平台 v1.3 联调上线 - 9', days: 9 },
      },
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
      expect(screen.getByText('已传月报（3 份）')).toBeTruthy();
      expect(screen.getByText(/已传 3 个月，共 33 天/)).toBeTruthy();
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

  it('batch-uploads 1-10 monthly reports, enters Plan 1 workbench, switches 2-sheet Excel & PowerPoint-style PPT, returns to calendar preserving edits, and exports 3-piece ZIP', async () => {
    const demoFileList = await loadBuiltinDemoAsFiles();
    render(<App />);

    expect(screen.getByText('一、上传月度工作总结')).toBeDefined();
    await uploadOnLandingAndEnter(demoFileList);

    await waitFor(() => {
      expect(screen.getByLabelText('仪综所年度考核表正文')).toBeDefined();
    });

    // Engineering clutter removed
    expect(screen.queryByRole('button', { name: /保存快照/ })).toBeNull();
    expect(screen.queryByRole('button', { name: /深色/ })).toBeNull();
    expect(screen.queryByText(/规范校对已处理/)).toBeNull();
    expect(screen.queryByText(/考核表附图/)).toBeNull();
    expect(document.documentElement.getAttribute('data-theme')).toBe('light');

    // Edit selfEvaluation inline, return to calendar, and verify Return to Workbench preserves edits
    fireEvent.click(screen.getByTitle('点击编辑「自我评价」'));
    fireEvent.change(screen.getByLabelText(/编辑：自我评价/), {
      target: { value: '返回月历前后均完整保留的自评定稿。' },
    });
    fireEvent.click(screen.getByRole('button', { name: '完成修改' }));
    expect(screen.getByText('返回月历前后均完整保留的自评定稿。')).toBeTruthy();

    fireEvent.click(screen.getByRole('button', { name: '返回月历' }));
    expect(screen.getByRole('button', { name: '返回工作台' })).toBeTruthy();
    fireEvent.click(screen.getByRole('button', { name: '返回工作台' }));
    expect(screen.getByText('返回月历前后均完整保留的自评定稿。')).toBeTruthy();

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
      expect(screen.getByText('已传月报（2 份）')).toBeTruthy();
      expect(screen.getByText(/已传 2 个月，共 22 天/)).toBeTruthy();
    });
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
    expect(switcher.value).toBe('周明轩::2026');
    expect(screen.getByText(/周明轩 · 2026 年度（已传 1 个月，共 19 天）/)).toBeTruthy();

    fireEvent.change(switcher, { target: { value: '林远航::2026' } });
    await waitFor(() => {
      expect(screen.getByText(/林远航 · 2026 年度（已传 1 个月，共 14 天）/)).toBeTruthy();
    });
    const paper = screen.getByLabelText('仪综所年度考核表正文');
    expect(paper.textContent).not.toContain('工业总线协议一致性规范');
  });

  it('blocks false toast on corrupt upload, confirms file removal via modal, and isolates cleanly when last monthly report is deleted (Link-P0-03 & P1-A)', async () => {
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

    // Load Employee A workbook and customize cover jobTitle + selfEvaluation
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

    fireEvent.click(screen.getByTitle('点击修改技术职务'));
    const coverJobInput = screen.getByLabelText('修改封面技术职务') as HTMLInputElement;
    fireEvent.change(coverJobInput, { target: { value: '正高级工程师' } });
    fireEvent.blur(coverJobInput);
    expect(screen.getByLabelText('仪综所年度考核表封面').textContent).toContain('正高级工程师');

    fireEvent.click(screen.getByTitle('点击编辑「自我评价」'));
    fireEvent.change(screen.getByLabelText(/编辑：自我评价/), {
      target: { value: '林远航专属自评残留探针。' },
    });
    fireEvent.click(screen.getByRole('button', { name: '完成修改' }));

    // Delete the ONLY monthly report via modal confirmation -> returns to clean landing screen
    fireEvent.click(screen.getByRole('button', { name: '移除文件 2026年3月_林远航.xlsx' }));
    const confirmDialog = screen.getByRole('dialog');
    fireEvent.click(within(confirmDialog).getByRole('button', { name: '确认移除' }));

    await waitFor(() => {
      expect(screen.getByText('一、上传月度工作总结')).toBeTruthy();
    });

    // Upload a nameless workbook: previous Employee A's name, jobTitle, and selfEvaluation must NOT leak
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
    const coverB = screen.getByLabelText('仪综所年度考核表封面').textContent ?? '';
    expect(coverB).toContain('工程师');
    expect(coverB).not.toContain('正高级工程师');
    expect(coverB).not.toContain('林远航');
    expect(screen.getByLabelText('仪综所年度考核表正文').textContent).not.toContain(
      '林远航专属自评残留探针。',
    );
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

    fireEvent.change(screen.getByLabelText('选择月度考评表 .xlsx 文件'), {
      target: { files: [slowFileA] },
    });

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

  it('[P1-D] preserves custom paragraph edit on Month 3 after backfilling Month 1 with a brand-new project', async () => {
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

    // 1. Click Month 3 project paragraph to edit inline
    const customMemsProse = '经人工审定后的高温振动可靠性年度收官表述。';
    const memsSeg = document.querySelector('[data-segment-id]') as HTMLElement;
    fireEvent.click(memsSeg);
    fireEvent.change(screen.getByLabelText('直接修改文字'), {
      target: { value: customMemsProse },
    });
    fireEvent.click(screen.getByRole('button', { name: '完成修改' }));
    expect(screen.getByLabelText('仪综所年度考核表正文').textContent).toContain(customMemsProse);

    // 2. Backfill Month 1 with an earlier unrelated project
    fireEvent.change(screen.getByLabelText('追加导入月度考评表 .xlsx 文件'), {
      target: { files: [fileMonth1NewProject] },
    });

    await waitFor(() => {
      expect(screen.getByText('已传月报（2 份）')).toBeTruthy();
      expect(screen.getByText(/已传 2 个月，共 30 天/)).toBeTruthy();
    });

    const updatedPaperText = screen.getByLabelText('仪综所年度考核表正文').textContent ?? '';
    expect(updatedPaperText).toContain(customMemsProse);
    expect(updatedPaperText).toContain('25太赫兹');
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
      expect(screen.getByText(/2025 年度（已传 2 个月，共 21 天）/)).toBeTruthy();
    });

    const m2_2026 = await makeCustomWorkbookFile({
      filename: '2026年2月_林远航.xlsx',
      periodHeader: '2026年2月工作考评表',
      employeeName: '林远航',
      entries: { 6: { content: '2026年2月新平台升级迭代 - 9', days: 9 } },
    });

    fireEvent.change(screen.getByLabelText('追加导入月度考评表 .xlsx 文件'), {
      target: { files: [m2_2026] },
    });

    await waitFor(() => {
      expect(screen.getByText(/2026 年度（已传 1 个月，共 9 天）/)).toBeTruthy();
    });

    const partitionSwitcher = screen.getByLabelText('切换人员与年度工作区') as HTMLSelectElement;
    fireEvent.change(partitionSwitcher, { target: { value: '林远航::2025' } });

    await waitFor(() => {
      expect(screen.getByText(/2025 年度（已传 2 个月，共 21 天）/)).toBeTruthy();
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
      expect(screen.getByText(/已传 1 个月，共 10 天/)).toBeTruthy();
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
    fireEvent.change(appendInput, { target: { files: [m3] } });
    fireEvent.change(appendInput, { target: { files: [m4] } });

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
        filename: '2026年1月_林远航.xlsx',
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

  it('[P2 #1-A] invalidates arbitration confirmation when re-uploading a modified monthly report with different conflict evidence', async () => {
    const m4Initial = await makeCustomWorkbookFile({
      filename: '2026年4月_林远航.xlsx',
      periodHeader: '2026年4月工作考评表',
      employeeName: '林远航',
      entries: {
        6: {
          content: '(1) 传感器平台运维巡检 - 6\n(2) 监控数据清洗校验 - 4',
          days: 6, // itemized 10 vs C8 6 -> arb-hours-m04-cat6
        },
      },
    });

    render(<App />);
    await uploadOnLandingAndEnter([m4Initial]);

    // DataCheckPanel opens automatically with 1 unconfirmed hours conflict
    const checkPanel = await screen.findByLabelText('数据核对栏');
    const conflictCard = within(checkPanel).getByTestId('arb-item-arb-hours-m04-cat6');
    expect(within(conflictCard).getByRole('button', { name: /确认采用/ })).toBeTruthy();

    // Confirm the conflict -> pendingCheckCount becomes 0 (已对齐) and panel auto-closes
    fireEvent.click(within(conflictCard).getByRole('button', { name: /确认采用/ }));
    await waitFor(() => {
      expect(screen.queryByLabelText('数据核对栏')).toBeNull();
      expect(screen.getByRole('button', { name: /数据核对/ }).textContent).toContain('已对齐');
    });

    // Re-upload a modified Month 4 report for Person A with DIFFERENT conflict numbers (itemized 14 vs C8 5)
    const m4Modified = await makeCustomWorkbookFile({
      filename: '2026年4月_林远航_修订版.xlsx',
      periodHeader: '2026年4月工作考评表',
      employeeName: '林远航',
      entries: {
        6: {
          content: '(1) 传感器平台运维巡检 - 9\n(2) 监控数据清洗校验 - 5',
          days: 5, // itemized 14 vs C8 5 -> same ID arb-hours-m04-cat6, NEW evidence fingerprint!
        },
      },
    });

    fireEvent.change(screen.getByLabelText('追加导入月度考评表 .xlsx 文件'), {
      target: { files: [m4Modified] },
    });

    // Conflict MUST return to unconfirmed and reopen DataCheckPanel
    await waitFor(() => {
      const reopenedPanel = screen.getByLabelText('数据核对栏');
      const reopenedCard = within(reopenedPanel).getByTestId('arb-item-arb-hours-m04-cat6');
      expect(within(reopenedCard).getByRole('button', { name: /确认采用/ })).toBeTruthy();
      const toolbar = screen.getByRole('toolbar', { name: '工作台操作栏' });
      const checkBtn = within(toolbar).getByRole('button', { name: /收起数据核对/ });
      expect(checkBtn.textContent).toContain('1');
      expect(checkBtn.textContent).not.toContain('已对齐');
    });
  });

  it('[P2 #1-B] scopes arbitration confirmations per partition with zero cross-person leakage and preserves confirmation across A -> B -> A switches', async () => {
    const fileAlice = await makeCustomWorkbookFile({
      filename: '2026年4月_林远航.xlsx',
      periodHeader: '2026年4月工作考评表',
      employeeName: '林远航',
      entries: {
        6: {
          content: '(1) 平台日常巡检维护 - 6\n(2) 接口数据核验 - 4',
          days: 6, // arb-hours-m04-cat6
        },
      },
    });

    render(<App />);
    await uploadOnLandingAndEnter([fileAlice]);

    // Person A confirms the month-4 cat-6 conflict
    const checkPanelA = await screen.findByLabelText('数据核对栏');
    const cardA = within(checkPanelA).getByTestId('arb-item-arb-hours-m04-cat6');
    fireEvent.click(within(cardA).getByRole('button', { name: /确认采用/ }));

    await waitFor(() => {
      expect(screen.queryByLabelText('数据核对栏')).toBeNull();
      expect(screen.getByRole('button', { name: /数据核对/ }).textContent).toContain('已对齐');
    });

    // Upload Person B with the EXACT same month-4 cat-6 conflict (same ID & even identical numbers)
    const fileBob = await makeCustomWorkbookFile({
      filename: '2026年4月_周明轩.xlsx',
      periodHeader: '2026年4月工作考评表',
      employeeName: '周明轩',
      entries: {
        6: {
          content: '(1) 平台日常巡检维护 - 6\n(2) 接口数据核验 - 4',
          days: 6, // same arb-hours-m04-cat6!
        },
      },
    });

    fireEvent.change(screen.getByLabelText('追加导入月度考评表 .xlsx 文件'), {
      target: { files: [fileBob] },
    });

    // Active partition switches to Person B -> Person B's conflict MUST be unconfirmed!
    await waitFor(() => {
      const switcher = screen.getByLabelText('切换人员与年度工作区') as HTMLSelectElement;
      expect(switcher.value).toBe('周明轩::2026');
      const checkPanelB = screen.getByLabelText('数据核对栏');
      const cardB = within(checkPanelB).getByTestId('arb-item-arb-hours-m04-cat6');
      expect(within(cardB).getByRole('button', { name: /确认采用/ })).toBeTruthy();
      const toolbar = screen.getByRole('toolbar', { name: '工作台操作栏' });
      expect(within(toolbar).getByRole('button', { name: /收起数据核对/ }).textContent).toContain(
        '1',
      );
    });

    // Switch back to Person A -> Person A's confirmation MUST still be preserved (NOT wiped!)
    const switcher = screen.getByLabelText('切换人员与年度工作区') as HTMLSelectElement;
    fireEvent.change(switcher, { target: { value: '林远航::2026' } });

    await waitFor(() => {
      expect(switcher.value).toBe('林远航::2026');
      expect(screen.queryByLabelText('数据核对栏')).toBeNull();
      const toolbar = screen.getByRole('toolbar', { name: '工作台操作栏' });
      expect(within(toolbar).getByRole('button', { name: /数据核对/ }).textContent).toContain(
        '已对齐',
      );
    });

    // Switch back to Person B -> Person B is still unconfirmed
    fireEvent.change(switcher, { target: { value: '周明轩::2026' } });
    await waitFor(() => {
      expect(switcher.value).toBe('周明轩::2026');
      expect(screen.getByLabelText('数据核对栏')).toBeTruthy();
      const toolbar = screen.getByRole('toolbar', { name: '工作台操作栏' });
      expect(within(toolbar).getByRole('button', { name: /收起数据核对/ }).textContent).toContain(
        '1',
      );
    });
  });

  it('[P2 #3] displays 本地保存失败 when IndexedDB is unavailable or fails put, and transitions to 已自动保存 when save succeeds or retry succeeds', async () => {
    const fileA = await makeCustomWorkbookFile({
      filename: '2026年5月_林远航.xlsx',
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
            transaction: (_store: string, mode: IDBTransactionMode = 'readonly') => {
              const tx: {
                oncomplete: ((ev: Event) => void) | null;
                onerror: ((ev: Event) => void) | null;
                onabort: ((ev: Event) => void) | null;
                objectStore: () => {
                  get: () => unknown;
                  put: () => unknown;
                };
              } = {
                oncomplete: null,
                onerror: null,
                onabort: null,
                objectStore: () => ({
                  get() {
                    const r: {
                      result?: unknown;
                      onsuccess: ((ev: Event) => void) | null;
                      onerror: ((ev: Event) => void) | null;
                    } = { onsuccess: null, onerror: null };
                    queueMicrotask(() => {
                      r.result = undefined;
                      r.onsuccess?.(new Event('success'));
                      queueMicrotask(() => tx.oncomplete?.(new Event('complete')));
                    });
                    return r;
                  },
                  put() {
                    if (mode !== 'readwrite') throw new Error('ReadOnly');
                    const r: {
                      onsuccess: ((ev: Event) => void) | null;
                      onerror: ((ev: Event) => void) | null;
                    } = { onsuccess: null, onerror: null };
                    queueMicrotask(() => {
                      r.onerror?.(new Event('error'));
                      queueMicrotask(() => tx.onabort?.(new Event('abort')));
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

  it('[P1 #3 E2E] remounts AssessmentWordView and clears uncommitted inline draft when switching partition dropdown from Person A to Person B', async () => {
    const fileAlice = await makeCustomWorkbookFile({
      filename: '2026年1月_林远航.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】高温寿命试验 - 14', days: 14 },
      },
    });
    const fileBob = await makeCustomWorkbookFile({
      filename: '2026年1月_周明轩.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '周明轩',
      entries: {
        7: { content: '《工业总线一致性规范》草案起草 - 16', days: 16 },
      },
    });

    render(<App />);
    await uploadOnLandingAndEnter([fileAlice, fileBob]);

    const switcher = (await screen.findByLabelText('切换人员与年度工作区')) as HTMLSelectElement;
    // Switch explicitly to Person A first
    fireEvent.change(switcher, { target: { value: '林远航::2026' } });
    await waitFor(() => {
      expect(switcher.value).toBe('林远航::2026');
      expect(screen.getByText(/林远航 · 2026 年度（已传 1 个月，共 14 天）/)).toBeTruthy();
    });

    const paperBeforeSwitch = screen.getByLabelText('仪综所年度考核表正文');

    // Start editing selfEvaluation on Person A WITHOUT clicking 完成修改
    const uncommittedDraft = '林远航未提交的自我评价草稿，绝对不可写入周明轩。';
    fireEvent.click(screen.getByTitle('点击编辑「自我评价」'));
    const editor = screen.getByLabelText(/编辑：自我评价/) as HTMLTextAreaElement;
    fireEvent.change(editor, { target: { value: uncommittedDraft } });
    expect(editor.value).toBe(uncommittedDraft);

    // Switch top-bar partition dropdown to Person B without saving the draft
    fireEvent.change(switcher, { target: { value: '周明轩::2026' } });

    await waitFor(() => {
      expect(switcher.value).toBe('周明轩::2026');
      expect(screen.getByText(/周明轩 · 2026 年度（已传 1 个月，共 16 天）/)).toBeTruthy();
    });

    // Uncommitted draft editor MUST be closed, NOT leaked into Person B, and AssessmentWordView MUST have remounted via key
    expect(screen.queryByLabelText(/编辑：自我评价/)).toBeNull();
    const paperAfterSwitch = screen.getByLabelText('仪综所年度考核表正文');
    expect(paperAfterSwitch).not.toBe(paperBeforeSwitch);
    expect(paperAfterSwitch.textContent).not.toContain(uncommittedDraft);
    expect(document.body.textContent).not.toContain(uncommittedDraft);
  });
});
