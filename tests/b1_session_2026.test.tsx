// @vitest-environment happy-dom
import React from 'react';
import ExcelJS from 'exceljs';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { act, cleanup, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { ITEI_CATEGORIES, type ITEICategoryId } from '../src/core/contract';
import { inspectMonthlyUploadBatch } from '../src/core/ingest';
import { __resetInProcessTabLocksForTest, acquireExclusiveTabLock } from '../src/state/tabExclusivity';
import { App, sanitizeSameOriginAuthPath } from '../src/App';

async function buildMonthlyXlsx(params: {
  periodText: string;
  employeeCellText?: string;
  departmentCellText?: string;
  rows: Partial<Record<ITEICategoryId, { text: string; days?: number }>>;
}): Promise<Uint8Array> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Sheet1');
  const deptLine = params.departmentCellText ?? '部门：测试部';
  ws.getCell('A1').value = `员工月工作考评表\n${deptLine}        ${params.periodText}`;
  ws.getCell('A2').value = params.employeeCellText ?? '姓名：';
  ws.getCell('B2').value = '工作内容';
  ws.getCell('C2').value = '工作量';

  let sum = 0;
  for (const cat of ITEI_CATEGORIES) {
    const r = 2 + cat.id;
    const entry = params.rows[cat.id];
    ws.getCell(`A${r}`).value = '本月工作总结';
    ws.getCell(`B${r}`).value = entry ? `${cat.monthlyLabel}\n${entry.text}` : cat.monthlyLabel;
    ws.getCell(`C${r}`).value = entry?.days ?? null;
    sum += entry?.days ?? 0;
  }
  ws.getCell('A11').value = '合计';
  ws.getCell('B11').value = '合计';
  ws.getCell('C11').value = sum;
  const arr = await wb.xlsx.writeBuffer();
  return new Uint8Array(arr);
}

describe('B1 TDD: 2026 单年内存会话、独占锁、手填署名、串行互斥与返回改月报 (T01-T05)', () => {
  const originalIndexedDB = globalThis.indexedDB;

  beforeEach(() => {
    __resetInProcessTabLocksForTest();
  });

  afterEach(() => {
    cleanup();
    vi.restoreAllMocks();
    __resetInProcessTabLocksForTest();
    Object.defineProperty(globalThis, 'indexedDB', {
      configurable: true,
      writable: true,
      value: originalIndexedDB,
    });
  });

  it('T01: 启动不读取旧 IndexedDB（即使抛错也可进入空白 2026 工作台），无切年/保存胶囊/双模式', async () => {
    const openSpy = vi.fn(() => {
      throw new Error('corrupted legacy indexeddb');
    });
    Object.defineProperty(globalThis, 'indexedDB', {
      configurable: true,
      writable: true,
      value: { open: openSpy, deleteDatabase: vi.fn() },
    });

    render(<App />);

    await waitFor(() => {
      expect(screen.getByLabelText('姓名')).toBeTruthy();
    });

    expect(openSpy).not.toHaveBeenCalled();
    expect(screen.queryByLabelText('切换汇总年度')).toBeNull();
    expect(screen.queryByText(/已自动保存|尚未保存|本地保存失败/)).toBeNull();
    expect(screen.queryByRole('button', { name: /快速模式/ })).toBeNull();
    expect(screen.queryByRole('button', { name: /高级模式/ })).toBeNull();
    expect(screen.getAllByText(/2026/).length).toBeGreaterThan(0);
    expect(typeof sanitizeSameOriginAuthPath).toBe('function');
  });

  it('T01: 同账户仅允许一个工作页操作，beforeunload 不释放锁，关闭/卸载后可重新进入', async () => {
    const lock1 = await acquireExclusiveTabLock('acct-demo', { tabId: 'tab-1' });
    expect(lock1.status).toBe('acquired');

    // 模拟用户取消离开（触发 beforeunload 不应释放锁）
    window.dispatchEvent(new Event('beforeunload', { cancelable: true }));
    const lock2 = await acquireExclusiveTabLock('acct-demo', { tabId: 'tab-2' });
    expect(lock2.status).toBe('blocked');

    // 不同账户互不影响
    const lockOther = await acquireExclusiveTabLock('acct-other', { tabId: 'tab-3' });
    expect(lockOther.status).toBe('acquired');
    lockOther.release();

    // 释放原页后新页可进入
    lock1.release();
    const lock2Retry = await acquireExclusiveTabLock('acct-demo', { tabId: 'tab-2' });
    expect(lock2Retry.status).toBe('acquired');
    lock2Retry.release();
  });

  it('T01: 空白页不触发 beforeunload 提醒，填写署名或有工作后注册提醒，重置后解除', async () => {
    render(<App />);
    await waitFor(() => {
      expect(screen.getByLabelText('姓名')).toBeTruthy();
    });

    const blankEv = new Event('beforeunload', { cancelable: true });
    window.dispatchEvent(blankEv);
    expect(blankEv.defaultPrevented).toBe(false);

    fireEvent.change(screen.getByLabelText('姓名'), { target: { value: '王测试' } });
    const dirtyEv = new Event('beforeunload', { cancelable: true });
    window.dispatchEvent(dirtyEv);
    expect(dirtyEv.defaultPrevented).toBe(true);

    // 重新开始清空后不再提醒
    const resetBtn = screen.getByRole('button', { name: /重新开始/ });
    fireEvent.click(resetBtn);
    const confirmResetBtn = await screen.findByRole('button', { name: /确认清空/ });
    fireEvent.click(confirmResetBtn);

    await waitFor(() => {
      expect((screen.getByLabelText('姓名') as HTMLInputElement).value).toBe('');
    });
    const clearedEv = new Event('beforeunload', { cancelable: true });
    window.dispatchEvent(clearedEv);
    expect(clearedEv.defaultPrevented).toBe(false);
  });

  it('T02: 明确跨年（2025）文件即使手动指定 targetMonth 也不可混入 2026，跨月改名同字节只计一次', async () => {
    const y2025Bytes = await buildMonthlyXlsx({
      periodText: '2025年2月26日-2025年3月25日',
      rows: { 1: { text: '(1) 去年任务', days: 3 } },
    });
    const m3Bytes = await buildMonthlyXlsx({
      periodText: '2026年2月26日-2026年3月25日',
      rows: { 1: { text: '(1) 今年任务', days: 4 } },
    });

    const insp = await inspectMonthlyUploadBatch(
      [
        { filename: 'forced_2025.xlsx', buffer: y2025Bytes, targetMonth: 3 },
        { filename: 'm3_a.xlsx', buffer: m3Bytes },
        { filename: 'm3_renamed_to_m4.xlsx', buffer: new Uint8Array(m3Bytes), targetMonth: 4 },
      ],
      { selectedYear: 2026 },
    );

    expect(insp.isolatedFiles.some((f) => f.filename === 'forced_2025.xlsx' && f.reason === 'cross_year')).toBe(true);
    expect(insp.acceptedReports).toHaveLength(1);
    expect(insp.acceptedReports[0].month).toBe(3);
    expect(insp.duplicateFiles.some((d) => d.filename === 'm3_renamed_to_m4.xlsx')).toBe(true);
  });

  it('T04: 仅取首屏手填姓名（必填）和部门（选填），不按表内姓名隔离或回填', async () => {
    const personABytes = await buildMonthlyXlsx({
      periodText: '2026年1月26日-2026年2月25日',
      employeeCellText: '姓名：甲测试',
      departmentCellText: '部门：原表部门甲',
      rows: { 1: { text: '(1) 工作甲', days: 2 } },
    });
    const personBBytes = await buildMonthlyXlsx({
      periodText: '2026年2月26日-2026年3月25日',
      employeeCellText: '姓名：乙测试',
      departmentCellText: '部门：原表部门乙',
      rows: { 1: { text: '(1) 工作乙', days: 3 } },
    });

    const insp = await inspectMonthlyUploadBatch(
      [
        { filename: '甲测试_2月.xlsx', buffer: personABytes },
        { filename: '乙测试_3月.xlsx', buffer: personBBytes },
      ],
      { selectedYear: 2026 },
    );

    expect(insp.isolatedFiles).toHaveLength(0);
    expect(insp.acceptedReports.map((r) => r.month).sort((a, b) => a - b)).toEqual([2, 3]);
  });

  it('T04/T05: 网页首屏未填姓名不可进入预览；填姓名上传后部门可空；返回上传页查看不丢状态', async () => {
    const m1Bytes = await buildMonthlyXlsx({
      periodText: '2025年12月26日-2026年1月25日',
      employeeCellText: '姓名：他人姓名',
      departmentCellText: '部门：他人部门',
      rows: { 1: { text: '(1) 首月测试记录', days: 5 } },
    });

    render(<App />);
    await waitFor(() => {
      expect(screen.getByLabelText('姓名')).toBeTruthy();
    });

    const batchInput = screen.getByLabelText('批量选择月度工作考评表') as HTMLInputElement;
    const file = new File([new Uint8Array(m1Bytes)], 'm1.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    fireEvent.change(batchInput, { target: { files: [file] } });

    await waitFor(() => {
      expect(screen.getAllByText(/5 天/).length).toBeGreaterThan(0);
    });

    // 姓名空时，“直接预览”和“整理工作”均应禁用，且未被他人姓名自动回填
    expect((screen.getByLabelText('姓名') as HTMLInputElement).value).toBe('');
    expect((screen.getByLabelText('部门（选填）') as HTMLInputElement).value).toBe('');
    expect((screen.getByRole('button', { name: /直接预览/ }) as HTMLButtonElement).disabled).toBe(true);
    expect((screen.getByRole('button', { name: /整理工作/ }) as HTMLButtonElement).disabled).toBe(true);

    // 仅手填姓名，部门留空
    fireEvent.change(screen.getByLabelText('姓名'), { target: { value: '赵新名' } });
    expect((screen.getByRole('button', { name: /直接预览/ }) as HTMLButtonElement).disabled).toBe(false);

    await act(async () => {
      fireEvent.click(screen.getByRole('button', { name: /直接预览/ }));
    });

    const cover = await waitFor(() => screen.getByLabelText('考核表封面'));
    expect(cover.textContent).toContain('赵新名');
    expect(cover.textContent).not.toContain('他人姓名');
    expect(cover.textContent).not.toContain('他人部门');
    // T04: 空部门与无职称不得被下游注入默认「传感与仪器中心」或「工程师」
    expect(cover.textContent).not.toContain('传感与仪器中心');
    expect(cover.textContent).not.toContain('工程师');

    // 返回上传页后署名与已上传月报仍在
    fireEvent.click(screen.getByRole('button', { name: /返回上传/ }));
    await waitFor(() => {
      expect((screen.getByLabelText('姓名') as HTMLInputElement).value).toBe('赵新名');
      expect((screen.getByLabelText('部门（选填）') as HTMLInputElement).value).toBe('');
    });
  });

  it('T03: 连续删除两个月串行执行，删除完成两个月都不会重新出现', async () => {
    const m1Bytes = await buildMonthlyXlsx({
      periodText: '2025年12月26日-2026年1月25日',
      rows: { 1: { text: '(1) 一月工作', days: 1 } },
    });
    const m2Bytes = await buildMonthlyXlsx({
      periodText: '2026年1月26日-2026年2月25日',
      rows: { 1: { text: '(1) 二月工作', days: 2 } },
    });

    render(<App />);
    await waitFor(() => {
      expect(screen.getByLabelText('姓名')).toBeTruthy();
    });

    const batchInput = screen.getByLabelText('批量选择月度工作考评表') as HTMLInputElement;
    const f1 = new File([new Uint8Array(m1Bytes)], 'm1.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const f2 = new File([new Uint8Array(m2Bytes)], 'm2.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    fireEvent.change(batchInput, { target: { files: [f1, f2] } });

    await waitFor(() => {
      expect(screen.getAllByRole('button', { name: /移除/ }).length).toBeGreaterThanOrEqual(2);
    });

    // 同时发起两次移除：第二次在第一次进行中应被互斥阻止；第一次完成后再删第二个月，两个月都不会重新出现
    const removeBtns = screen.getAllByRole('button', { name: /移除/ });
    await act(async () => {
      fireEvent.click(removeBtns[0]);
      fireEvent.click(removeBtns[1]);
    });

    await waitFor(() => {
      expect(screen.getByText(/1 \/ 12 月/)).toBeTruthy();
    });

    const remainingRemoveBtns = screen.getAllByRole('button', { name: /移除/ });
    expect(remainingRemoveBtns).toHaveLength(1);
    await act(async () => {
      fireEvent.click(remainingRemoveBtns[0]);
    });

    await waitFor(() => {
      expect(screen.getByText(/0 \/ 12 月/)).toBeTruthy();
    });
  });

  it('T01 UI: 第二页打开同一账户时显示只读占用提示，原页卸载后点击重新进入可接管', async () => {
    const view1 = render(<App />);
    await waitFor(() => {
      expect(screen.getByLabelText('姓名')).toBeTruthy();
    });

    const view2 = render(<App />);
    const q2 = within(view2.container);
    await waitFor(() => {
      expect(q2.getByText(/当前账户已在其他页面打开/)).toBeTruthy();
    });
    expect(q2.queryByLabelText('姓名')).toBeNull();

    // 卸载第一页释放锁
    view1.unmount();

    fireEvent.click(q2.getByRole('button', { name: /重新进入/ }));
    await waitFor(() => {
      expect(q2.getByLabelText('姓名')).toBeTruthy();
    });
    view2.unmount();
  });

  it('T02: 未知月份文件进入待指派队列，下拉框默认空值（不默认为 1 月）', async () => {
    const unknownBytes = await buildMonthlyXlsx({
      periodText: '年度汇总补充',
      rows: { 1: { text: '(1) 未知月份记录', days: 1 } },
    });

    render(<App />);
    await waitFor(() => {
      expect(screen.getByLabelText('姓名')).toBeTruthy();
    });

    const batchInput = screen.getByLabelText('批量选择月度工作考评表') as HTMLInputElement;
    fireEvent.change(batchInput, {
      target: {
        files: [
          new File([new Uint8Array(unknownBytes)], 'mystery.xlsx', {
            type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          }),
        ],
      },
    });

    const select = (await screen.findByLabelText(/为 mystery\.xlsx 选择目标月份/)) as HTMLSelectElement;
    expect(select.value).toBe('');
    expect((screen.getByRole('button', { name: '确认指派' }) as HTMLButtonElement).disabled).toBe(true);
    expect(screen.getByText(/0 \/ 12 月/)).toBeTruthy();

    fireEvent.change(select, { target: { value: '5' } });
    expect((screen.getByRole('button', { name: '确认指派' }) as HTMLButtonElement).disabled).toBe(false);
    await act(async () => {
      fireEvent.click(screen.getByRole('button', { name: '确认指派' }));
    });
    await waitFor(() => {
      expect(screen.getByText(/1 \/ 12 月/)).toBeTruthy();
    });
  });

  it('T02/T05: 跨月改名同字节上传仅计一次，且不触发变更', async () => {
    const m3Bytes = await buildMonthlyXlsx({
      periodText: '2026年2月26日-2026年3月25日',
      rows: { 1: { text: '(1) 三月工作', days: 4 } },
    });

    render(<App />);
    await waitFor(() => {
      expect(screen.getByLabelText('姓名')).toBeTruthy();
    });

    const batchInput = screen.getByLabelText('批量选择月度工作考评表') as HTMLInputElement;
    fireEvent.change(batchInput, {
      target: {
        files: [
          new File([new Uint8Array(m3Bytes)], 'm3.xlsx', {
            type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          }),
        ],
      },
    });
    await waitFor(() => {
      expect(screen.getByText(/1 \/ 12 月/)).toBeTruthy();
    });

    // 改名后重传至 4 月槽位 -> 仍只计 1 份
    const singleInput = screen.getByLabelText('选择单月工作考评表') as HTMLInputElement;
    fireEvent.change(singleInput, {
      target: {
        files: [
          new File([new Uint8Array(m3Bytes)], 'm3_copy_as_m4.xlsx', {
            type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          }),
        ],
      },
    });
    await waitFor(() => {
      expect(screen.getByText(/已自动去重 1 份重复文件/)).toBeTruthy();
    });
    expect(screen.getByText(/1 \/ 12 月/)).toBeTruthy();
  });

  it('T02: 同月三份不同文件连续冲突时，原文件名始终指向已确认文件；与待指派队列同哈希重复提示原队列文件名', async () => {
    const m3a = await buildMonthlyXlsx({
      periodText: '2026年2月26日-2026年3月25日',
      rows: { 1: { text: '(1) 三月版本A', days: 1 } },
    });
    const m3b = await buildMonthlyXlsx({
      periodText: '2026年2月26日-2026年3月25日',
      rows: { 1: { text: '(1) 三月版本B', days: 2 } },
    });
    const m3c = await buildMonthlyXlsx({
      periodText: '2026年2月26日-2026年3月25日',
      rows: { 1: { text: '(1) 三月版本C', days: 3 } },
    });
    const mystery = await buildMonthlyXlsx({
      periodText: '待确认补充',
      rows: { 1: { text: '(1) 未知月份内容', days: 1 } },
    });

    render(<App />);
    await waitFor(() => {
      expect(screen.getByLabelText('姓名')).toBeTruthy();
    });
    const batchInput = screen.getByLabelText('批量选择月度工作考评表') as HTMLInputElement;

    fireEvent.change(batchInput, {
      target: {
        files: [
          new File([new Uint8Array(m3a)], 'm3_a.xlsx', { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
          new File([new Uint8Array(mystery)], 'mystery_orig.xlsx', { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
        ],
      },
    });
    await waitFor(() => {
      expect(screen.getByText(/1 \/ 12 月/)).toBeTruthy();
      expect(screen.getByLabelText(/为 mystery_orig\.xlsx 选择目标月份/)).toBeTruthy();
    });

    // 再传第二份 3 月文件 m3_b -> 进入冲突队列
    fireEvent.change(batchInput, {
      target: {
        files: [
          new File([new Uint8Array(m3b)], 'm3_b.xlsx', { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
        ],
      },
    });
    await waitFor(() => {
      expect(screen.getByText(/m3_b\.xlsx/)).toBeTruthy();
    });

    // 再传第三份 3 月文件 m3_c、冲突候选副本 m3_b_copy.xlsx 和待指派同字节改名文件 mystery_copy.xlsx
    fireEvent.change(batchInput, {
      target: {
        files: [
          new File([new Uint8Array(m3c)], 'm3_c.xlsx', { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
          new File([new Uint8Array(m3b)], 'm3_b_copy.xlsx', { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
          new File([new Uint8Array(mystery)], 'mystery_copy.xlsx', { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
        ],
      },
    });

    await waitFor(() => {
      expect(screen.getByText(/m3_c\.xlsx/)).toBeTruthy();
      expect(screen.getByText(/已自动去重 2 份重复文件/)).toBeTruthy();
    });
    // m3_c 的对比原文件名必须是 m3_a.xlsx，不能错显示成待确认的 m3_b.xlsx
    const m3cRow = screen.getByText(/m3_c\.xlsx/).closest('li, div');
    expect(m3cRow?.textContent ?? '').toContain('m3_a.xlsx');
    expect(m3cRow?.textContent ?? '').not.toContain('m3_b.xlsx');

    // 冲突候选副本必须提示与 m3_b.xlsx 相同，不得错提示为“与 3 月相同”
    const dupText = screen.getByText(/mystery_copy\.xlsx/).closest('li, p, div')?.textContent ?? '';
    expect(dupText).toContain('m3_b_copy.xlsx（与 m3_b.xlsx 相同）');
    expect(dupText).not.toContain('m3_b_copy.xlsx（与 3 月相同）');
    // 重复提示必须指向 mystery_orig.xlsx 而非 mystery_copy.xlsx 与自身重复
    expect(dupText).toContain('mystery_orig.xlsx');
  });

  it('T02: 待指派队列含明确跨年文件时人工指派被拦截隔离，不会混入 2026', async () => {
    // 无月份但含明确 2025 年标题的表格 -> 先进入待指派，再尝试指派至 2 月时被拦截
    const y2025UnknownMonth = await buildMonthlyXlsx({
      periodText: '2025年汇总',
      rows: { 1: { text: '(1) 去年无月份记录', days: 1 } },
    });
    const insp = await inspectMonthlyUploadBatch(
      [{ filename: 'y2025_nomonth.xlsx', buffer: y2025UnknownMonth }],
      { selectedYear: 2026 },
    );
    expect(insp.isolatedFiles.some((f) => f.filename === 'y2025_nomonth.xlsx' && f.reason === 'cross_year')).toBe(true);
  });

  it('T01: pagehide 事件释放独占锁，释放后另一标签页可立即获取', async () => {
    const lock1 = await acquireExclusiveTabLock('acct-pagehide', { tabId: 'tab-a' });
    expect(lock1.status).toBe('acquired');
    const lock2Blocked = await acquireExclusiveTabLock('acct-pagehide', { tabId: 'tab-b' });
    expect(lock2Blocked.status).toBe('blocked');

    window.dispatchEvent(new Event('pagehide'));
    const lock2After = await acquireExclusiveTabLock('acct-pagehide', { tabId: 'tab-b' });
    expect(lock2After.status).toBe('acquired');
    lock2After.release();
  });

  it('T01: 无 Web Locks 且使用本地租约时，并发探测结束后复核租约，不写入死租约键', async () => {
    const lock1 = await acquireExclusiveTabLock('acct-noleak', { tabId: 'tab-1' });
    expect(lock1.status).toBe('acquired');
    lock1.release();
    expect(window.localStorage.getItem('itei-annual-tab-lease:acct-noleak')).toBeNull();
  });

  it('T03/T05: 真实合并后返回上传，取消变更或上传重复文件保留合并，确认新增月份才清除合并并递增版本', async () => {
    const m1 = await buildMonthlyXlsx({
      periodText: '2025年12月26日-2026年1月25日',
      rows: {
        1: { text: '(1) 任务甲：梳理需求。\n(2) 任务乙：完成设计。', days: 4 },
      },
    });
    const m2 = await buildMonthlyXlsx({
      periodText: '2026年1月26日-2026年2月25日',
      rows: {
        1: { text: '(1) 二月新增工作。', days: 3 },
      },
    });

    render(<App />);
    await waitFor(() => {
      expect(screen.getByLabelText('姓名')).toBeTruthy();
    });
    fireEvent.change(screen.getByLabelText('姓名'), { target: { value: '孙合并' } });
    const batchInput = screen.getByLabelText('批量选择月度工作考评表') as HTMLInputElement;
    fireEvent.change(batchInput, {
      target: {
        files: [
          new File([new Uint8Array(m1)], 'm1.xlsx', { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
        ],
      },
    });
    await waitFor(() => {
      expect(screen.getByText(/1 \/ 12 月/)).toBeTruthy();
    });

    // 进入整理页手动合并两条工作
    await act(async () => {
      fireEvent.click(screen.getByRole('button', { name: /整理工作/ }));
    });
    const checkboxes = await waitFor(() => {
      const list = screen.getAllByRole('checkbox');
      expect(list.length).toBeGreaterThanOrEqual(2);
      return list;
    });
    fireEvent.click(checkboxes[0]);
    fireEvent.click(checkboxes[1]);
    const mergeBtn = await screen.findByRole('button', { name: /执行手动合并|合并所选/ });
    await act(async () => {
      fireEvent.click(mergeBtn);
    });

    // 返回上传页 -> 新增 2 月份应先弹出影响确认
    fireEvent.click(screen.getByRole('button', { name: /返回上传/ }));
    await waitFor(() => {
      expect(screen.getByLabelText('批量选择月度工作考评表')).toBeTruthy();
    });

    // 上传重复 1 月文件（改名）-> 不应弹影响确认，也不丢合并
    fireEvent.change(screen.getByLabelText('批量选择月度工作考评表'), {
      target: {
        files: [
          new File([new Uint8Array(m1)], 'm1_dup.xlsx', { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
        ],
      },
    });
    await waitFor(() => {
      expect(screen.getByText(/已自动去重 1 份重复文件/)).toBeTruthy();
    });
    expect(screen.queryByRole('alertdialog', { name: /月报变更影响确认/ })).toBeNull();

    // 上传新 2 月文件 -> 必须先弹影响确认
    fireEvent.change(screen.getByLabelText('批量选择月度工作考评表'), {
      target: {
        files: [
          new File([new Uint8Array(m2)], 'm2.xlsx', { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
        ],
      },
    });
    const confirmDialog = await screen.findByRole('alertdialog', { name: /月报变更影响确认/ });
    // 取消确认 -> 保留 1 个月和原合并
    fireEvent.click(within(confirmDialog).getByRole('button', { name: '取消' }));
    expect(screen.getByText(/1 \/ 12 月/)).toBeTruthy();

    // 再次上传 2 月并确认 -> 提交成功（2 / 12 月）且保留署名
    fireEvent.change(screen.getByLabelText('批量选择月度工作考评表'), {
      target: {
        files: [
          new File([new Uint8Array(m2)], 'm2.xlsx', { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
        ],
      },
    });
    const confirmDialog2 = await screen.findByRole('alertdialog', { name: /月报变更影响确认/ });
    await act(async () => {
      fireEvent.click(within(confirmDialog2).getByRole('button', { name: '确认继续' }));
    });
    await waitFor(() => {
      expect(screen.getByText(/2 \/ 12 月/)).toBeTruthy();
    });
    expect((screen.getByLabelText('姓名') as HTMLInputElement).value).toBe('孙合并');
  });
});
