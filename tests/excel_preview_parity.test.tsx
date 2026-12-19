// @vitest-environment happy-dom
import React from 'react';
import ExcelJS from 'exceljs';
import { afterEach, describe, expect, it } from 'vitest';
import { cleanup, fireEvent, render, screen, within } from '@testing-library/react';
import {
  ITEI_CATEGORIES,
  type CanonicalAnnualLedger,
  type CanonicalProject,
  type CategoryLedger,
  type ITEICategoryId,
  type RevisionSegment,
} from '../src/core/contract';
import { exportAnnualXlsx } from '../src/exporters/xlsxExporter';
import { ExcelLedgerInlinePreview } from '../src/ui/SlideAndLedgerPreview';

const WorkbookCtor: typeof ExcelJS.Workbook =
  ExcelJS.Workbook ?? (ExcelJS as unknown as { default: typeof ExcelJS }).default.Workbook;

afterEach(() => {
  cleanup();
});

function createBaseLedger(): CanonicalAnnualLedger {
  const categories = {} as Record<ITEICategoryId, CategoryLedger>;
  const categoryGoals = {} as Record<ITEICategoryId, string>;
  const categorySegments = {} as Record<ITEICategoryId, RevisionSegment[]>;

  for (const def of ITEI_CATEGORIES) {
    categories[def.id] = {
      categoryId: def.id,
      categoryName: def.name,
      fullLabel: def.fullLabel,
      reportedDaysSum: 0,
      itemizedDaysSum: 0,
      reconciledDays: 0,
      projects: [],
      nonProjectDaysAdjustment: 0,
    };
    categoryGoals[def.id] = '';
    categorySegments[def.id] = [];
  }

  return {
    meta: {
      year: 2026,
      employeeName: '林远航',
      department: '传感与仪器中心',
      jobTitle: '工程师',
    },
    coveredMonths: [1, 2, 3],
    missingMonths: [4, 5, 6, 7, 8, 9, 10, 11, 12],
    totalAnnualDays: 0,
    categories,
    projects: [],
    arbitrations: [],
    anomalies: [],
    ipRecords: [],
    projectSheetRecords: [],
    document: {
      coverYear: 2026,
      employeeName: '林远航',
      department: '传感与仪器中心',
      jobTitle: '工程师',
      goalsOverview: '完成年度重点工作任务。',
      categoryGoals,
      reportOverviewIntro: '年度工作量汇总。',
      reportOverviewPillars: '',
      flagshipSupportAchievements: '',
      flagshipTechAchievements: '',
      categoryExecutionIntro: {},
      categorySegments,
      selfEvaluation: '工作认真负责。',
      effortDirections: '持续提升专业能力。',
      suggestions: '无。',
      lintFixesApplied: [],
    },
  };
}

async function loadSheet2FromExport(ledger: CanonicalAnnualLedger): Promise<ExcelJS.Worksheet> {
  const bytes = await exportAnnualXlsx(ledger);
  const wb = new WorkbookCtor();
  await wb.xlsx.load(bytes as unknown as ExcelJS.Buffer);
  const ws2 = wb.getWorksheet('各月进度明细');
  expect(ws2).toBeDefined();
  return ws2!;
}

describe('ExcelLedgerInlinePreview vs exportAnnualXlsx Sheet 2 parity (PR #2 P2 #4)', () => {
  it('Case A: zero projects + 5 non-project days renders 其他零散工作 in both preview and XLSX Sheet 2', async () => {
    const ledger = createBaseLedger();
    ledger.categories[8] = {
      ...ledger.categories[8],
      reportedDaysSum: 5,
      itemizedDaysSum: 0,
      reconciledDays: 5,
      projects: [],
      nonProjectDaysAdjustment: 5,
    };
    ledger.projects = [];
    ledger.totalAnnualDays = 5;

    const { container } = render(<ExcelLedgerInlinePreview ledger={ledger} />);
    fireEvent.click(screen.getByRole('tab', { name: /表 2 · 各月进度明细/ }));

    expect(screen.queryByText('暂无项目进度记录')).toBeNull();

    const table = container.querySelector('table');
    expect(table).not.toBeNull();
    const tbody = table!.querySelector('tbody')!;
    const tfoot = table!.querySelector('tfoot')!;

    const bodyRows = Array.from(tbody.querySelectorAll('tr'));
    expect(bodyRows).toHaveLength(1);

    const adjCells = Array.from(bodyRows[0].querySelectorAll('td')).map((td) =>
      td.textContent?.trim(),
    );
    expect(adjCells).toEqual([
      '其他零散工作',
      '零散事项',
      '—',
      '—',
      '—',
      '—',
      '—',
      '—',
      '—',
      '—',
      '—',
      '—',
      '—',
      '—',
      '—',
      '5 天',
    ]);

    expect(within(tfoot).getByText('全年合计')).toBeTruthy();
    expect(within(tfoot).getByText(/共 0 项工作/)).toBeTruthy();
    expect(within(tfoot).getByText('5 天')).toBeTruthy();

    // Parity check with exported XLSX Sheet 2
    const ws2 = await loadSheet2FromExport(ledger);
    expect(ws2.getCell('A3').value).toBe('其他零散工作');
    expect(ws2.getCell('B3').value).toBe('零散事项');
    expect(ws2.getCell('C3').value).toBe('—');
    for (let c = 4; c <= 15; c++) {
      expect(ws2.getRow(3).getCell(c).value).toBe('—');
    }
    expect(ws2.getCell('P3').value).toBe(5);

    const sumCell = ws2.getCell('P4').value as ExcelJS.CellFormulaValue;
    expect(sumCell).toEqual({ formula: 'SUM(P3:P3)', result: 5 });
  });

  it('Case B: mixed projects (10d) + non-project adjustment (3.5d) sum to 13.5d in both preview and XLSX Sheet 2', async () => {
    const ledger = createBaseLedger();
    const proj: CanonicalProject = {
      projectId: 'PROJ-MIX-01',
      canonicalName: '工业传感器可靠性试验台研制',
      shortCode: '可靠性试验台',
      aliases: ['可靠性试验台'],
      categoryId: 1,
      observedCategories: [1],
      childProjectIds: [],
      activeMonths: [3],
      startPhase: '调研设计',
      currentPhase: '系统迭代',
      phaseTrajectory: [
        { month: 3, phase: '调研设计' },
        { month: 3, phase: '系统迭代' },
      ],
      hasPhaseRegression: false,
      totalDays: 10,
      monthlyMatrix: {
        3: {
          month: 3,
          active: true,
          phase: '系统迭代',
          allocatedDays: 10,
          summaryText: '完成核心测控模块联调',
          sourceSpanIds: ['M03#actual.cat1.i0'],
          originalCategoryId: 1,
        },
      },
      latestStateMetrics: [],
      accumulatedDeliverables: [],
      supersededMilestones: [],
      finalMilestoneSummary: '完成工业传感器可靠性试验台核心测控模块联调。',
      allSourceSpanIds: ['M03#actual.cat1.i0'],
    };

    ledger.projects = [proj];
    ledger.categories[1] = {
      ...ledger.categories[1],
      reportedDaysSum: 10,
      itemizedDaysSum: 10,
      reconciledDays: 10,
      projects: [proj],
    };
    ledger.categories[8] = {
      ...ledger.categories[8],
      reportedDaysSum: 3.5,
      itemizedDaysSum: 0,
      reconciledDays: 3.5,
      projects: [],
      nonProjectDaysAdjustment: 3.5,
    };
    ledger.totalAnnualDays = 13.5;

    const { container } = render(<ExcelLedgerInlinePreview ledger={ledger} />);
    fireEvent.click(screen.getByRole('tab', { name: /表 2 · 各月进度明细/ }));

    expect(screen.queryByText('暂无项目进度记录')).toBeNull();

    const table = container.querySelector('table')!;
    const tbody = table.querySelector('tbody')!;
    const tfoot = table.querySelector('tfoot')!;

    const bodyRows = Array.from(tbody.querySelectorAll('tr'));
    expect(bodyRows).toHaveLength(2);

    const row1Cells = Array.from(bodyRows[0].querySelectorAll('td')).map((td) =>
      td.textContent?.trim(),
    );
    expect(row1Cells[0]).toBe('工业传感器可靠性试验台研制');
    expect(row1Cells[1]).toBe('纵向项目执行');
    expect(row1Cells[2]).toBe('调研设计 → 系统迭代');
    expect(row1Cells[5]).toBe('10天'); // Month 3 column (idx 3 + 2 = 5)
    expect(row1Cells[15]).toBe('10 天');

    const row2Cells = Array.from(bodyRows[1].querySelectorAll('td')).map((td) =>
      td.textContent?.trim(),
    );
    expect(row2Cells[0]).toBe('其他零散工作');
    expect(row2Cells[1]).toBe('零散事项');
    expect(row2Cells[2]).toBe('—');
    expect(row2Cells[15]).toBe('3.5 天');

    // Rendered row totals strictly sum to footer total (10 + 3.5 = 13.5)
    const renderedSum = bodyRows.reduce((sum, tr) => {
      const lastCell = tr.querySelectorAll('td')[15]?.textContent?.trim() ?? '';
      return sum + Number(lastCell.replace(/\s*天$/, ''));
    }, 0);
    expect(renderedSum).toBe(13.5);
    expect(within(tfoot).getByText('13.5 天')).toBeTruthy();

    // Parity check with exported XLSX Sheet 2
    const ws2 = await loadSheet2FromExport(ledger);
    expect(ws2.getCell('A3').value).toBe('工业传感器可靠性试验台研制');
    expect(ws2.getCell('P3').value).toBe(10);
    expect(ws2.getCell('A4').value).toBe('其他零散工作');
    expect(ws2.getCell('B4').value).toBe('零散事项');
    expect(ws2.getCell('P4').value).toBe(3.5);

    const sumCell = ws2.getCell('P5').value as ExcelJS.CellFormulaValue;
    expect(sumCell).toEqual({ formula: 'SUM(P3:P4)', result: 13.5 });
  });

  it('Case C: truly empty ledger (0 projects & 0 days) shows empty placeholder without 其他零散工作', async () => {
    const ledger = createBaseLedger();

    const { container } = render(<ExcelLedgerInlinePreview ledger={ledger} />);
    fireEvent.click(screen.getByRole('tab', { name: /表 2 · 各月进度明细/ }));

    expect(screen.getByText('暂无项目进度记录')).toBeTruthy();
    expect(screen.queryByText('其他零散工作')).toBeNull();

    const tfoot = container.querySelector('table')!.querySelector('tfoot')!;
    expect(within(tfoot).getByText('0 天')).toBeTruthy();
    expect(within(tfoot).getByText('共 0 项工作')).toBeTruthy();

    const ws2 = await loadSheet2FromExport(ledger);
    expect(ws2.getCell('A3').value).toBe('暂无项目记录');
    expect(ws2.getCell('P3').value).toBe(0);
    const sumCell = ws2.getCell('P4').value as ExcelJS.CellFormulaValue;
    expect(sumCell.formula).toBe('SUM(P3:P3)');
    expect(sumCell.result ?? 0).toBe(0);
  });
});
