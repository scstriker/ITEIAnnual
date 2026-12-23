// @vitest-environment happy-dom
import React from 'react';
import fs from 'node:fs';
import path from 'node:path';
import ExcelJS from 'exceljs';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { cleanup, fireEvent, render, screen } from '@testing-library/react';
import { ITEI_CATEGORIES, type ITEICategoryId } from '../src/core/contract';
import { ingestMonthlyFiles } from '../src/core/ingest';
import * as entityPartitionMod from '../src/core/entityPartition';
import { manualMergeEntities, reconcileLedgerCoreFromPartition } from '../src/core/entityPartition';
import { computePartitionWorkbenchBundle } from '../src/state/workbenchHelpers';
import { ProjectReconcileMatrixView } from '../src/ui/advanced/ProjectReconcileMatrixView';

const FIXTURES_DIR = path.resolve(__dirname, 'fixtures');

function loadRealFixture(month: number): { filename: string; buffer: Uint8Array } {
  const name = `monthly_${String(month).padStart(2, '0')}.xlsx`;
  return { filename: name, buffer: new Uint8Array(fs.readFileSync(path.join(FIXTURES_DIR, name))) };
}

async function buildMonthlyXlsx(params: {
  month: number;
  rows: Partial<Record<ITEICategoryId, { text: string; days?: number }>>;
}): Promise<{ filename: string; buffer: Uint8Array }> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Sheet1');
  ws.getCell('A1').value = `员工月工作考评表\n2026年${params.month}月工作考评表`;
  ws.getCell('A2').value = '姓名：';
  let sum = 0;
  for (const cat of ITEI_CATEGORIES) {
    const r = 2 + cat.id;
    const entry = params.rows[cat.id];
    ws.getCell(`A${r}`).value = `A${cat.id}`;
    ws.getCell(`B${r}`).value = entry ? `${cat.monthlyLabel}\n${entry.text}` : `${cat.monthlyLabel}\n`;
    ws.getCell(`C${r}`).value = entry?.days ?? null;
    sum += entry?.days ?? 0;
  }
  ws.getCell('C11').value = sum;
  return {
    filename: `m${params.month}.xlsx`,
    buffer: new Uint8Array((await wb.xlsx.writeBuffer()) as ArrayBuffer),
  };
}

afterEach(() => {
  cleanup();
});

describe('B3 TDD: 可跳过的手动合并与原文顺序 (T13–T14, 回查 T05/T08)', () => {
  it('T13: 默认按原始条目独立展示（同名同栏不自动归集），10 个月真实样本为 76 条独立记录', async () => {
    const files = Array.from({ length: 10 }, (_, i) => loadRealFixture(i + 1));
    const bundle = await ingestMonthlyFiles(files, 2026);
    const wb = computePartitionWorkbenchBundle({
      accountScope: 'local',
      yearKey: 'year:2026',
      year: 2026,
      sessionEpoch: 0,
      bundle,
      meta: { year: 2026, employeeName: '测试员', department: '', jobTitle: '' },
    });

    expect(wb.entityPartition.orderedEntityIds).toHaveLength(76);
    expect(wb.disambiguation.mergeCandidates).toHaveLength(0);
    expect(wb.ledger.arbitrations).toHaveLength(0);
    expect(wb.ledger.totalAnnualDays).toBe(225);
    expect(wb.ledger.categories[5].reconciledDays).toBe(7.5);
    expect(wb.ledger.categories[6].reconciledDays).toBe(109);
  });

  it('T13/T14: 倒序勾选⑤、④、②仍按②；④；⑤排序，禁止二次合并，精确剥离标题前缀且空标题不剥离', async () => {
    const f1 = await buildMonthlyXlsx({
      month: 1,
      rows: {
        1: {
          text: [
            '(1) 设备管理：梳理台账。',
            '(2) 设备管理：完成盘点。',
            '(3) 推进设备管理：协调审批。',
            '(4) 设备管理一期：整理附件。',
            '(5) 归档检查清单。',
          ].join('\n'),
          days: 5,
        },
      },
    });
    const bundle = await ingestMonthlyFiles([f1], 2026);
    const createAtomic = (entityPartitionMod as Record<string, unknown>).createAtomicEntityPartition as
      | ((b: typeof bundle) => ReturnType<typeof entityPartitionMod.createEntityPartitionFromDisambiguation>)
      | undefined;
    expect(typeof createAtomic).toBe('function');
    const initial = createAtomic!(bundle);
    expect(initial.orderedEntityIds).toHaveLength(5);

    const [e1, e2, e3, e4, e5] = initial.orderedEntityIds;
    // 倒序勾选 ⑤, ④, ② -> 成员必须按 ②, ④, ⑤ 排序
    const merged = manualMergeEntities(initial, [e5, e4, e2], bundle, {
      targetCanonicalName: '设备管理',
      targetCategoryId: 1,
    });
    expect(merged.ok).toBe(true);
    const mergedEnt = merged.partition.entitiesById[merged.resultingEntityId!];
    expect(mergedEnt.memberSpanIds.map((id) => Number(id.match(/\.i(\d+)$/)?.[1]))).toEqual([1, 3, 4]);
    // 位置应在 ②（index 1，即在 ① 之后、③ 之前）
    expect(merged.partition.orderedEntityIds).toEqual([e1, mergedEnt.entityId, e3]);

    // 禁止二次合并
    const secondMerge = manualMergeEntities(merged.partition, [mergedEnt.entityId, e1], bundle, {
      targetCategoryId: 1,
    });
    expect(secondMerge.ok).toBe(false);

    // 精确前缀剥离辅助函数校验
    const stripFn = (entityPartitionMod as Record<string, unknown>).stripExactMergeTitlePrefix as
      | ((text: string, title?: string) => string)
      | undefined;
    expect(typeof stripFn).toBe('function');
    expect(stripFn!('设备管理：整理清单。', '设备管理')).toBe('整理清单。');
    expect(stripFn!('设备管理:整理清单。', '设备管理')).toBe('整理清单。');
    expect(stripFn!('推进设备管理：协调审批。', '设备管理')).toBe('推进设备管理：协调审批。');
    expect(stripFn!('设备管理一期：整理附件。', '设备管理')).toBe('设备管理一期：整理附件。');
    expect(stripFn!('设备管理：整理清单。', '')).toBe('设备管理：整理清单。');
  });

  it('T14: 跨栏合并到 0 天目标栏不挪动原栏目工时（政府支撑 7.5、平台运维 109 不变），合并记录仍在目标栏显示', async () => {
    const files = Array.from({ length: 10 }, (_, i) => loadRealFixture(i + 1));
    const bundle = await ingestMonthlyFiles(files, 2026);
    const wb0 = computePartitionWorkbenchBundle({
      accountScope: 'local',
      yearKey: 'year:2026',
      year: 2026,
      sessionEpoch: 0,
      bundle,
      meta: { year: 2026, employeeName: '测试员', department: '', jobTitle: '' },
    });

    const cat5Ent = wb0.entityPartition.orderedEntityIds.find(
      (id) => wb0.entityPartition.entitiesById[id].categoryId === 5,
    )!;
    const cat6Ent = wb0.entityPartition.orderedEntityIds.find(
      (id) => wb0.entityPartition.entitiesById[id].categoryId === 6,
    )!;

    // 合并到 0 天栏目（cat 2 纵向项目申报 = 0 天）
    const crossZero = manualMergeEntities(wb0.entityPartition, [cat5Ent, cat6Ent], bundle, {
      targetCategoryId: 2,
    });
    expect(crossZero.ok).toBe(true);
    const ledger = reconcileLedgerCoreFromPartition({
      bundle,
      partition: crossZero.partition,
      arbitrations: [],
      meta: { year: 2026, employeeName: '测试员', department: '', jobTitle: '' },
    });
    expect(ledger.totalAnnualDays).toBe(225);
    expect(ledger.categories[5].reconciledDays).toBe(7.5);
    expect(ledger.categories[6].reconciledDays).toBe(109);
    expect(ledger.categories[2].reconciledDays).toBe(0);
    expect(ledger.categories[2].projects).toHaveLength(1);
  });

  it('T13/T14 UI: 整理页仅保留搜索原文、勾选、选填合并标题（不随勾选自动填充）、同栏「合并」/跨栏「合并到××」、普通撤销', async () => {
    const f1 = await buildMonthlyXlsx({
      month: 1,
      rows: {
        1: { text: '(1) 纵向任务A\n(2) 纵向任务B', days: 3 },
        6: { text: '(1) 平台任务C', days: 2 },
      },
    });
    const bundle = await ingestMonthlyFiles([f1], 2026);
    const wb = computePartitionWorkbenchBundle({
      accountScope: 'local',
      yearKey: 'year:2026',
      year: 2026,
      sessionEpoch: 0,
      bundle,
      meta: { year: 2026, employeeName: '测试员', department: '', jobTitle: '' },
    });
    const onMerge = vi.fn(() => true);

    render(
      <ProjectReconcileMatrixView
        ledger={wb.ledger}
        partitionState={wb.entityPartition}
        onMergeEntities={onMerge}
        onUnmergeEntity={vi.fn()}
        onRenameEntity={vi.fn()}
        onChangeEntityCategory={vi.fn()}
        onProceedToWord={vi.fn()}
      />,
    );

    // 移除旧面板与旧控件
    expect(screen.queryByText(/待核对建议与仲裁/)).toBeNull();
    expect(screen.queryByRole('button', { name: /全部采纳/ })).toBeNull();
    expect(screen.queryByRole('button', { name: /一键拆散/ })).toBeNull();

    // 勾选同栏两条 -> 仅显示「合并」，标题初始为空且不被自动填充
    const boxes = screen.getAllByRole('checkbox');
    expect(boxes).toHaveLength(3);
    fireEvent.click(boxes[0]);
    fireEvent.click(boxes[1]);
    const titleInput = screen.getByLabelText(/合并后标题/) as HTMLInputElement;
    expect(titleInput.value).toBe('');
    expect(screen.queryByRole('button', { name: '撤销' })).toBeNull();
    expect(screen.queryByLabelText(/搜索原文/)).toBeNull();
    expect(screen.getByRole('button', { name: '合并' })).toBeTruthy();
    expect(screen.queryByRole('button', { name: /合并到/ })).toBeNull();

    // 再勾选跨栏第 3 条 -> 仅显示所选涉及的「合并到××」按钮
    fireEvent.click(boxes[2]);
    expect(titleInput.value).toBe('');
    expect(screen.queryByRole('button', { name: '合并' })).toBeNull();
    expect(screen.getByRole('button', { name: '合并到纵向项目执行' })).toBeTruthy();
    expect(screen.getByRole('button', { name: '合并到实验室和平台运维' })).toBeTruthy();
    expect(screen.queryByRole('button', { name: '合并到政府支撑' })).toBeNull();

    fireEvent.click(screen.getByRole('button', { name: '合并到实验室和平台运维' }));
    expect(onMerge).not.toHaveBeenCalled();
    fireEvent.click(screen.getByRole('button', { name: '确定归入该栏' }));
    expect(onMerge).toHaveBeenCalledTimes(1);
  });

  it('T13/T14 布局防护: 合并预览区域限高内部滚动，工作列表保留最小可用高度且长文本下可继续勾选/单独取消', async () => {
    const cssPath = path.resolve(__dirname, '../src/styles/advancedMatrixPpt.css');
    const css = fs.readFileSync(cssPath, 'utf8');

    const previewBoxBlock = css.match(/\.itei-organize-preview-box\s*\{([^}]*)\}/)?.[1] ?? '';
    expect(previewBoxBlock).toMatch(/max-height\s*:\s*\d+px/);
    expect(previewBoxBlock).toMatch(/overflow-y\s*:\s*auto/);

    const tableWrapBlock = css.match(/\.itei-organize-table-wrap\s*\{([^}]*)\}/)?.[1] ?? '';
    const minHeightMatch = tableWrapBlock.match(/min-height\s*:\s*(\d+)px/);
    expect(minHeightMatch).not.toBeNull();
    expect(Number(minHeightMatch![1])).toBeGreaterThanOrEqual(180);

    const panelBlock = css.match(/\.itei-organize-panel\s*\{([^}]*)\}/)?.[1] ?? '';
    expect(panelBlock).toMatch(/overflow-y\s*:\s*auto/);

    const longChunk = '持续推进仪器仪表可靠性与功能安全联合验证试验、完成阶段性实验数据分析与技术报告汇编归档';
    const f1 = await buildMonthlyXlsx({
      month: 1,
      rows: {
        1: {
          text: Array.from({ length: 6 }, (_, idx) => `(${idx + 1}) 第${idx + 1}项：${longChunk}。`).join('\n'),
          days: 12,
        },
      },
    });
    const bundle = await ingestMonthlyFiles([f1], 2026);
    const wb = computePartitionWorkbenchBundle({
      accountScope: 'local',
      yearKey: 'year:2026',
      year: 2026,
      sessionEpoch: 0,
      bundle,
      meta: { year: 2026, employeeName: '测试员', department: '', jobTitle: '' },
    });

    render(
      <ProjectReconcileMatrixView
        ledger={wb.ledger}
        partitionState={wb.entityPartition}
        onMergeEntities={vi.fn(() => true)}
        onUnmergeEntity={vi.fn()}
        onProceedToWord={vi.fn()}
      />,
    );

    const boxes = screen.getAllByRole('checkbox') as HTMLInputElement[];
    expect(boxes).toHaveLength(6);
    for (let i = 0; i < 5; i += 1) {
      fireEvent.click(boxes[i]);
    }
    expect(screen.getByLabelText('合并结果预览')).toBeTruthy();

    // 预览极长时仍可继续勾选第 6 条，且可单独取消中间某一条
    fireEvent.click(boxes[5]);
    expect(boxes[5].checked).toBe(true);
    fireEvent.click(boxes[2]);
    expect(boxes[2].checked).toBe(false);
  });
});
