// @vitest-environment happy-dom
import React from 'react';
import fs from 'node:fs';
import path from 'node:path';
import { describe, it, expect, vi, afterEach } from 'vitest';
import { render, screen, fireEvent, cleanup, within, waitFor } from '@testing-library/react';
import { AppHeader } from '../src/ui/AppHeader';
import { EmptyImportLanding } from '../src/ui/EmptyImportLanding';
import { DataCheckPanel, WorkbenchSidebar } from '../src/ui/WorkbenchSidebar';
import { ingestMonthlyFiles } from '../src/core/ingest';
import {
  ITEI_CATEGORIES,
  type ArbitrationItem,
  type CanonicalAnnualLedger,
  type CategoryLedger,
  type IngestionBundle,
  type ITEICategoryId,
  type MonthlyFileInput,
  type RevisionSegment,
  type UserMetaSupplement,
} from '../src/core/contract';

afterEach(() => {
  cleanup();
});

const SAMPLE_META: UserMetaSupplement = {
  year: 2026,
  employeeName: '陈实',
  department: '传感与仪器中心',
  jobTitle: '工程师',
  annualGoalsOverviewOverride: '推进医疗装备产业数据平台与纵向课题研发',
  horizontalContractCount: 2,
  horizontalRevenueWan: 48.5,
  attachments: [],
};

const SAMPLE_BUNDLE: IngestionBundle = {
  year: 2026,
  employeeName: '陈实',
  coveredMonths: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10],
  missingMonths: [11, 12],
  reports: [],
  allAnomalies: [
    {
      id: 'anom-1',
      type: 'HOURS_MISMATCH',
      severity: 'error',
      month: 7,
      categoryId: 6,
      cellRef: 'B8',
      message: '7 月 B8 分项工时之和 12 天与 C8 分类小计 5 天不一致',
      cellDays: 5,
      itemizedSumDays: 12,
      recommendedDays: 12,
    },
  ],
};

const SAMPLE_ARBITRATIONS: ArbitrationItem[] = [
  {
    id: 'arb-hours-1',
    kind: 'HOURS_CONFLICT',
    title: '7 月实验室和平台运维工时差异',
    summary: 'B8 分项累计 12 天，C8 账面填报 5 天，请确认核定口径。',
    confidence: 0.92,
    month: 7,
    categoryId: 6,
    evidenceSpans: ['M07#actual.cat6.i0'],
    evidenceQuotes: ['[7 月 B8] (1) 传感器专项管理系统迭代 - 7；(2) MDES 数据清洗 - 5'],
    options: [
      {
        optionId: 'opt-itemized',
        label: '按分项合计核定（12 天）',
        description: '按各子项标注工时求和核定当月工作量',
        payload: { days: 12 },
      },
      {
        optionId: 'opt-cell',
        label: '按分类小计核定（5 天）',
        description: '保留原表 C8 小计并按比例折算子项工时',
        payload: { days: 5 },
      },
    ],
    recommendedOptionId: 'opt-itemized',
    selectedOptionId: 'opt-cell',
  },
  {
    id: 'arb-merge-1',
    kind: 'ENTITY_MERGE',
    title: '医疗器械产业数据系统（MDES）跨月更名归并',
    summary: '5–10 月多处简称与全称指代同一平台建设任务。',
    confidence: 0.88,
    categoryId: 6,
    projectId: 'proj-mdes',
    evidenceSpans: ['M05#actual.cat5.i0'],
    evidenceQuotes: ['[5 月 B7] 医疗装备数据调研 - 6'],
    options: [
      {
        optionId: 'opt-merge',
        label: '归并为同一年度项目',
        description: '合并历史曾用名并以年末名称输出',
        payload: { merge: true },
      },
      {
        optionId: 'opt-split',
        label: '拆分为独立项目条目',
        description: '保留各月原始名称分别列示',
        payload: { merge: false },
      },
    ],
    recommendedOptionId: 'opt-merge',
    selectedOptionId: 'opt-merge',
  },
];

function makeTestLedger(totalOverride?: number): CanonicalAnnualLedger {
  const categories = {} as Record<ITEICategoryId, CategoryLedger>;
  const categoryGoals = {} as Record<ITEICategoryId, string>;
  const categorySegments = {} as Record<ITEICategoryId, RevisionSegment[]>;

  for (const def of ITEI_CATEGORIES) {
    const reported = def.id === 1 ? 60 : def.id === 6 ? 45 : 10;
    const reconciled = def.id === 1 ? 60 : def.id === 6 ? 52 : 10;
    categories[def.id] = {
      categoryId: def.id,
      categoryName: def.name,
      fullLabel: def.fullLabel,
      reportedDaysSum: reported,
      itemizedDaysSum: reconciled,
      reconciledDays: reconciled,
      projects: [],
      nonProjectDaysAdjustment: 0,
    };
    categoryGoals[def.id] = '';
    categorySegments[def.id] = [];
  }

  const totalAnnualDays =
    totalOverride ??
    ITEI_CATEGORIES.reduce((sum, c) => sum + categories[c.id].reconciledDays, 0);

  return {
    meta: SAMPLE_META,
    coveredMonths: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10],
    missingMonths: [11, 12],
    totalAnnualDays,
    categories,
    projects: [
      {
        projectId: 'p1',
        canonicalName: '医疗装备行业数据调研',
        aliases: ['医疗装备行业数据调研'],
        categoryId: 5,
        observedCategories: [5],
        childProjectIds: [],
        activeMonths: [5, 6],
        startPhase: '调研设计',
        currentPhase: '调研设计',
        phaseTrajectory: [{ month: 5, phase: '调研设计' }],
        hasPhaseRegression: false,
        totalDays: 9,
        monthlyMatrix: {},
        latestStateMetrics: [],
        accumulatedDeliverables: [],
        supersededMilestones: [],
        finalMilestoneSummary: '梳理指标体系',
        allSourceSpanIds: ['M05#1'],
      },
      {
        projectId: 'p2',
        canonicalName: '医疗器械产业数据系统',
        shortCode: 'MDES',
        aliases: ['医疗器械产业数据系统', '医疗装备数据调研'],
        categoryId: 6,
        observedCategories: [6],
        childProjectIds: [],
        activeMonths: [9, 10],
        startPhase: '系统迭代',
        currentPhase: '系统迭代',
        phaseTrajectory: [{ month: 10, phase: '系统迭代' }],
        hasPhaseRegression: false,
        totalDays: 14,
        monthlyMatrix: {},
        latestStateMetrics: [],
        accumulatedDeliverables: [],
        supersededMilestones: [],
        finalMilestoneSummary: '完成 8 类指标簇系统开发',
        allSourceSpanIds: ['M10#1'],
      },
    ],
    arbitrations: SAMPLE_ARBITRATIONS,
    anomalies: SAMPLE_BUNDLE.allAnomalies,
    ipRecords: [],
    projectSheetRecords: [],
    document: {
      coverYear: 2026,
      employeeName: '陈实',
      department: '传感与仪器中心',
      jobTitle: '工程师',
      goalsOverview: '推进高端仪器科研与数字化平台建设。',
      categoryGoals,
      reportOverviewIntro: '全年累计工作量 172 天。',
      reportOverviewPillars: '全年重点完成：1）纵向课题执行；2）MDES 平台研发。',
      flagshipSupportAchievements: '（1）支撑类：完成行业数据体系梳理。',
      flagshipTechAchievements: '（2）技术类：建成医疗器械产业数据系统。',
      categoryExecutionIntro: {},
      categorySegments,
      selfEvaluation: '工作扎实严谨。',
      effortDirections: '深化平台化推广。',
      suggestions: '加强工具底座协同。',
      lintFixesApplied: [],
    },
  };
}

describe('AppHeader (ITEI Double-Row Workbar, Per-View Direct Export & Clean Branding)', () => {
  it('renders official ITEI logo, double-row command bar, LLM trigger, data-check toggle, and per-view direct export without engineering clutter', async () => {
    const onTriggerLlm = vi.fn();
    const onBackToCalendar = vi.fn();
    const onChangeView = vi.fn();
    const onToggleCheck = vi.fn();
    const fnXlsx = vi.fn(async () => {});
    const fnClean = vi.fn(async () => {});
    const fnPptx = vi.fn(async () => {});
    const fnZip = vi.fn(async () => {});

    const { rerender } = render(
      <AppHeader
        ledger={makeTestLedger()}
        canvasView="word"
        onChangeCanvasView={onChangeView}
        onBackToCalendar={onBackToCalendar}
        dataCheckOpen={true}
        pendingCheckCount={2}
        onToggleDataCheck={onToggleCheck}
        llmStatus="ready"
        onTriggerLlmEnhance={onTriggerLlm}
        onExportXlsx={fnXlsx}
        onExportCleanDocx={fnClean}
        onExportPptx={fnPptx}
        onExportAllZip={fnZip}
        busyExport={null}
      />,
    );

    expect(screen.getByRole('banner')).toBeTruthy();
    expect(screen.getByAltText(/机械工业仪器仪表综合技术经济研究所/)).toBeTruthy();
    expect(screen.getByText('年度工作总结')).toBeTruthy();
    expect(screen.getByText(/陈实 · 2026 年度（已传 10 个月，共 172 天）/)).toBeTruthy();

    // Engineering clutter is completely removed
    expect(screen.queryByRole('button', { name: /保存快照/ })).toBeNull();
    expect(screen.queryByRole('button', { name: /深色/ })).toBeNull();
    expect(screen.queryByText(/含修订批注/)).toBeNull();

    fireEvent.click(screen.getByRole('button', { name: /返回月历/ }));
    expect(onBackToCalendar).toHaveBeenCalledTimes(1);

    fireEvent.click(screen.getByRole('button', { name: /智能润色/ }));
    expect(onTriggerLlm).toHaveBeenCalledTimes(1);

    fireEvent.click(screen.getByRole('button', { name: /收起数据核对/ }));
    expect(onToggleCheck).toHaveBeenCalledTimes(1);

    // Direct export in Word view -> 导出 Word + 打包全部
    fireEvent.click(screen.getByRole('button', { name: '导出 Word' }));
    fireEvent.click(screen.getByRole('button', { name: '打包全部' }));
    expect(fnClean).toHaveBeenCalledTimes(1);
    expect(fnZip).toHaveBeenCalledTimes(1);

    // Direct export in Excel view -> 导出 Excel
    rerender(
      <AppHeader
        ledger={makeTestLedger()}
        canvasView="excel"
        onChangeCanvasView={onChangeView}
        onBackToCalendar={onBackToCalendar}
        dataCheckOpen={false}
        pendingCheckCount={0}
        onToggleDataCheck={onToggleCheck}
        llmStatus="offline"
        onExportXlsx={fnXlsx}
        onExportCleanDocx={fnClean}
        onExportPptx={fnPptx}
        onExportAllZip={fnZip}
        busyExport={null}
      />,
    );
    fireEvent.click(screen.getByRole('button', { name: '导出 Excel' }));
    expect(fnXlsx).toHaveBeenCalledTimes(1);

    // Direct export in PPT view -> 导出 PPT & hides data check toggle
    rerender(
      <AppHeader
        ledger={makeTestLedger()}
        canvasView="pptx"
        onChangeCanvasView={onChangeView}
        onBackToCalendar={onBackToCalendar}
        dataCheckOpen={false}
        pendingCheckCount={0}
        onToggleDataCheck={onToggleCheck}
        llmStatus="offline"
        onExportXlsx={fnXlsx}
        onExportCleanDocx={fnClean}
        onExportPptx={fnPptx}
        onExportAllZip={fnZip}
        busyExport={null}
      />,
    );
    expect(screen.queryByRole('button', { name: /数据核对/ })).toBeNull();
    fireEvent.click(screen.getByRole('button', { name: '导出 PPT' }));
    expect(fnPptx).toHaveBeenCalledTimes(1);
  });

  it('renders authenticated ITEINav viewer badge and multi-tenant partition switcher when multiple workspaces exist', () => {
    const onSelectPartition = vi.fn();

    render(
      <AppHeader
        ledger={makeTestLedger()}
        canvasView="word"
        llmStatus="offline"
        onExportXlsx={vi.fn(async () => {})}
        onExportCleanDocx={vi.fn(async () => {})}
        onExportPptx={vi.fn(async () => {})}
        onExportAllZip={vi.fn(async () => {})}
        busyExport={null}
        viewer={{ authenticated: true, subject: 'lin@itei.cn', name: '林远航', email: 'lin@itei.cn' }}
        partitions={[
          { key: '林远航::2026', label: '林远航 · 2026 年度' },
          { key: '周明轩::2026', label: '周明轩 · 2026 年度' },
        ]}
        activePartitionKey="林远航::2026"
        onSelectPartition={onSelectPartition}
      />,
    );

    expect(screen.getByLabelText('当前已登录账号').textContent).toBe('林远航');
    const switcher = screen.getByLabelText('切换人员与年度工作区') as HTMLSelectElement;
    expect(switcher.value).toBe('林远航::2026');
    fireEvent.change(switcher, { target: { value: '周明轩::2026' } });
    expect(onSelectPartition).toHaveBeenCalledWith('周明轩::2026');
  });

  it('[P2 #3] renders accurate workspace save status pill for idle, saving, saved, and retryable failed states', () => {
    const onRetrySave = vi.fn();
    const noopAsync = vi.fn(async () => {});

    const { rerender } = render(
      <AppHeader
        ledger={makeTestLedger()}
        canvasView="word"
        llmStatus="offline"
        onExportXlsx={noopAsync}
        onExportCleanDocx={noopAsync}
        onExportPptx={noopAsync}
        onExportAllZip={noopAsync}
        busyExport={null}
      />,
    );

    // Default when saveStatus is omitted must be idle ('尚未保存'), NEVER falsely claiming '已自动保存'
    const defaultPill = screen.getByRole('status');
    expect(defaultPill.textContent).toBe('尚未保存');
    expect(defaultPill.className).toContain('is-idle');

    // Explicit saving state
    rerender(
      <AppHeader
        ledger={makeTestLedger()}
        canvasView="word"
        llmStatus="offline"
        saveStatus="saving"
        onRetrySave={onRetrySave}
        onExportXlsx={noopAsync}
        onExportCleanDocx={noopAsync}
        onExportPptx={noopAsync}
        onExportAllZip={noopAsync}
        busyExport={null}
      />,
    );
    const savingPill = screen.getByRole('status');
    expect(savingPill.textContent).toBe('正在保存...');
    expect(savingPill.className).toContain('is-saving');

    // Explicit saved state
    rerender(
      <AppHeader
        ledger={makeTestLedger()}
        canvasView="word"
        llmStatus="offline"
        saveStatus="saved"
        onRetrySave={onRetrySave}
        onExportXlsx={noopAsync}
        onExportCleanDocx={noopAsync}
        onExportPptx={noopAsync}
        onExportAllZip={noopAsync}
        busyExport={null}
      />,
    );
    const savedPill = screen.getByRole('status');
    expect(savedPill.textContent).toBe('已自动保存');
    expect(savedPill.className).toContain('is-saved');

    // Failed state with retry callback renders a clickable button
    rerender(
      <AppHeader
        ledger={makeTestLedger()}
        canvasView="word"
        llmStatus="offline"
        saveStatus="failed"
        onRetrySave={onRetrySave}
        onExportXlsx={noopAsync}
        onExportCleanDocx={noopAsync}
        onExportPptx={noopAsync}
        onExportAllZip={noopAsync}
        busyExport={null}
      />,
    );
    const failedBtn = screen.getByRole('status');
    expect(failedBtn.tagName).toBe('BUTTON');
    expect(failedBtn.textContent).toBe('本地保存失败');
    expect(failedBtn.className).toContain('is-failed');
    fireEvent.click(failedBtn);
    expect(onRetrySave).toHaveBeenCalledTimes(1);

    // Failed state without retry callback renders non-button span
    rerender(
      <AppHeader
        ledger={makeTestLedger()}
        canvasView="word"
        llmStatus="offline"
        saveStatus="failed"
        onExportXlsx={noopAsync}
        onExportCleanDocx={noopAsync}
        onExportPptx={noopAsync}
        onExportAllZip={noopAsync}
        busyExport={null}
      />,
    );
    const failedSpan = screen.getByRole('status');
    expect(failedSpan.tagName).toBe('SPAN');
    expect(failedSpan.textContent).toBe('本地保存失败');
    expect(failedSpan.className).toContain('is-failed');
  });
});

describe('EmptyImportLanding (Institutional Minimal Upload, Pure 3x4 Calendar, Hover Preview & Confirm Modal)', () => {
  it('renders strictly a single institutional upload button initially without lead prose, .xlsx jargon, or tables', async () => {
    const onUploadMonthly = vi.fn();

    const { container } = render(
      <EmptyImportLanding
        isProcessing={false}
        onUploadMonthly={onUploadMonthly}
      />,
    );

    expect(screen.getByText('一、上传月度工作总结')).toBeTruthy();
    expect(screen.getByText('上传个人月工作考评表')).toBeTruthy();
    const buttons = container.querySelectorAll('button');
    expect(buttons.length).toBe(1);
    expect(buttons[0].textContent).toBe('从电脑选择文件');
    expect(container.textContent).not.toContain('.xlsx');
    expect(screen.queryByRole('table')).toBeNull();

    const xlsxInput = screen.getByLabelText('选择月度考评表 .xlsx 文件');
    const augTimestamp = Date.parse('2026-08-18T10:00:00+08:00');
    const mockXlsx = new File([new Uint8Array([80, 75, 3, 4])], '未命名月报.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      lastModified: augTimestamp,
    });
    fireEvent.change(xlsxInput, { target: { files: [mockXlsx] } });
    await waitFor(() => expect(onUploadMonthly).toHaveBeenCalledTimes(1));
    const uploadedBatch = onUploadMonthly.mock.calls[0][0] as MonthlyFileInput[];
    expect(uploadedBatch[0].filename).toBe('未命名月报.xlsx');
    expect(uploadedBatch[0].lastModified).toBe(augTimestamp);
  });

  it('replaces dropzone with pure 3x4 calendar, keeps hover preview open across hover-intent bridge, and prompts confirmation dialog before generating', async () => {
    const onUploadMonthly = vi.fn();
    const onEnterWorkbench = vi.fn();
    const onUploadError = vi.fn();

    const bundleWithReport: IngestionBundle = {
      ...SAMPLE_BUNDLE,
      reports: [
        {
          month: 1,
          yearHint: 2026,
          filename: '月度工作总结模板-陈实-1月.xlsx',
          employeeName: '陈实',
          periodText: '传感与仪器中心员工月工作考评表\n2025年12月26日-2026年1月25日',
          categoryActualDays: { 1: 15, 2: 0, 3: 0, 4: 0, 5: 0, 6: 9.5, 7: 2, 8: 2 },
          categoryItemizedSumDays: { 1: 15, 2: null, 3: null, 4: null, 5: null, 6: 9.5, 7: 2, 8: 2 },
          reportedTotalDays: 28.5,
          computedCategorySumDays: 28.5,
          hasFormulaOnTotal: true,
          actualItems: [],
          planItems: [],
          projectRows: [],
          ipRows: [],
          anomalies: [],
        },
      ],
    };

    const { rerender } = render(
      <EmptyImportLanding
        isProcessing={false}
        bundle={bundleWithReport}
        ledger={makeTestLedger()}
        onUploadMonthly={onUploadMonthly}
        onEnterWorkbench={onEnterWorkbench}
        onUploadError={onUploadError}
      />,
    );

    // Oversized >20MB xlsx is rejected before reading bytes
    const xlsxInput = screen.getByLabelText('选择月度考评表 .xlsx 文件');
    const oversizedFile = new File([new Uint8Array([1, 2, 3])], 'oversized.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    Object.defineProperty(oversizedFile, 'size', { value: 21 * 1024 * 1024 });
    fireEvent.change(xlsxInput, { target: { files: [oversizedFile] } });
    expect(onUploadError).toHaveBeenCalledWith(expect.stringContaining('超过 20 MB 大小上限'));
    expect(onUploadMonthly).not.toHaveBeenCalled();

    // Original dropzone is replaced in-place by pure 3x4 calendar (zero tables!)
    expect(screen.queryByText('上传个人月工作考评表')).toBeNull();
    expect(screen.queryByRole('table')).toBeNull();
    expect(screen.getByText('陈实 · 2026 年度')).toBeTruthy();
    expect(screen.getByRole('status').textContent).toBe('已上传 10 / 12 个月（缺 11 月、12 月）');

    // Hovering Month 1 opens minimal file info tooltip; leaving cell briefly does NOT close it immediately (hover-intent grace)
    const m1Cell = screen.getByLabelText('1 月已上传，工作量 28.5 天');
    fireEvent.mouseEnter(m1Cell.parentElement!);
    const tooltip = screen.getByRole('tooltip', { name: '1 月文件信息' });
    expect(tooltip.textContent).toContain('月度工作总结模板-陈实-1月.xlsx');
    expect(tooltip.textContent).toContain('2025年12月26日-2026年1月25日');
    expect(tooltip.textContent).toContain('工作量 28.5 天');

    fireEvent.mouseLeave(m1Cell.parentElement!);
    // Moving mouse onto tooltip within 240ms cancels close timer so tooltip stays visible
    fireEvent.mouseEnter(tooltip);
    await new Promise((r) => setTimeout(r, 260));
    expect(screen.getByRole('tooltip', { name: '1 月文件信息' })).toBeTruthy();

    // Leaving tooltip closes it cleanly after grace delay
    fireEvent.mouseLeave(tooltip);
    await waitFor(() => {
      expect(screen.queryByRole('tooltip', { name: '1 月文件信息' })).toBeNull();
    });

    // Incomplete confirmation modal: 返回补传 vs 确认生成
    expect(screen.getByRole('button', { name: '继续添加文件' })).toBeTruthy();
    fireEvent.click(screen.getByRole('button', { name: '汇总生成年度考核表' }));
    const dialog = screen.getByRole('dialog');
    expect(dialog.textContent).toContain('目前共上传 10 个月工作总结，尚缺 11 月、12 月');
    fireEvent.click(within(dialog).getByRole('button', { name: '返回补传' }));
    expect(screen.queryByRole('dialog')).toBeNull();
    expect(onEnterWorkbench).not.toHaveBeenCalled();

    fireEvent.click(screen.getByRole('button', { name: '汇总生成年度考核表' }));
    fireEvent.click(within(screen.getByRole('dialog')).getByRole('button', { name: '确认生成' }));
    expect(onEnterWorkbench).toHaveBeenCalledTimes(1);

    // Rerender with full 12/12 months covered -> shows complete status, hides 继续添加文件, and shows full-year modal copy
    const completeBundle: IngestionBundle = {
      ...SAMPLE_BUNDLE,
      coveredMonths: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12],
      missingMonths: [],
    };
    rerender(
      <EmptyImportLanding
        isProcessing={false}
        bundle={completeBundle}
        ledger={makeTestLedger(240)}
        onUploadMonthly={onUploadMonthly}
        onEnterWorkbench={onEnterWorkbench}
      />,
    );
    expect(screen.getByRole('status').textContent).toBe('全年 12 个月已收齐');
    expect(screen.queryByRole('button', { name: '继续添加文件' })).toBeNull();

    fireEvent.click(screen.getByRole('button', { name: '汇总生成年度考核表' }));
    const fullDialog = screen.getByRole('dialog');
    expect(fullDialog.textContent).toContain('已收齐 2026 年全年 12 个月工作总结（陈实，累计工作量 240 天），确认生成？');
    fireEvent.click(within(fullDialog).getByRole('button', { name: '取消' }));
    expect(screen.queryByRole('dialog')).toBeNull();
  });

  it('captures guard token synchronously before async file read and aborts upload if guard invalidates ([P1-C])', async () => {
    const onUploadMonthly = vi.fn();
    let tokenValid = true;
    const onCaptureGuardToken = vi.fn(() => 'acct:alice::epoch-0');
    const onIsGuardTokenValid = vi.fn(() => tokenValid);

    render(
      <EmptyImportLanding
        isProcessing={false}
        onUploadMonthly={onUploadMonthly}
        onCaptureGuardToken={onCaptureGuardToken}
        onIsGuardTokenValid={onIsGuardTokenValid}
      />,
    );

    let resolveBuffer!: (buf: ArrayBuffer) => void;
    const slowFile = new File([new Uint8Array([80, 75, 3, 4])], '2026年3月.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    Object.defineProperty(slowFile, 'arrayBuffer', {
      value: () =>
        new Promise<ArrayBuffer>((res) => {
          resolveBuffer = res;
        }),
    });

    const xlsxInput = screen.getByLabelText('选择月度考评表 .xlsx 文件');
    fireEvent.change(xlsxInput, { target: { files: [slowFile] } });

    // Token must already be captured synchronously BEFORE arrayBuffer() resolves
    expect(onCaptureGuardToken).toHaveBeenCalledTimes(1);
    tokenValid = false;

    resolveBuffer(new Uint8Array([80, 75, 3, 4]).buffer);
    await waitFor(() => expect(onIsGuardTokenValid).toHaveBeenCalledWith('acct:alice::epoch-0'));
    expect(onUploadMonthly).not.toHaveBeenCalled();
  });
});

describe('WorkbenchSidebar & DataCheckPanel (Plan 1 Narrow Left Rail + Right On-Demand Data Check)', () => {
  it('renders section jump nav, compact monthly file list with safe confirmation before removal, and excludes deleted features (attachments, prior docx, snapshot, reset, inline form)', () => {
    const onRemoveMonthlyFile = vi.fn();
    const onJumpToSection = vi.fn();
    const files: MonthlyFileInput[] = [
      { filename: '2026年1月.xlsx', buffer: new Uint8Array([1, 2, 3]) },
    ];

    render(
      <WorkbenchSidebar
        canvasView="word"
        ledger={makeTestLedger()}
        bundle={SAMPLE_BUNDLE}
        monthlyFiles={files}
        onJumpToSection={onJumpToSection}
        onUploadMonthly={vi.fn()}
        onRemoveMonthlyFile={onRemoveMonthlyFile}
      />,
    );

    // Section quick navigation in Word view
    fireEvent.click(screen.getByRole('button', { name: '一、本人述职' }));
    expect(onJumpToSection).toHaveBeenCalledWith('itei-sec-duty');

    // Removed features must be absent
    expect(screen.queryByText(/考核表附图/)).toBeNull();
    expect(screen.queryByText(/恢复快照/)).toBeNull();
    expect(screen.queryByText(/清空重来/)).toBeNull();
    expect(screen.queryByText(/上年考核表/)).toBeNull();
    expect(screen.queryByText(/工时守恒/)).toBeNull();
    expect(screen.queryByText(/项目归并台账/)).toBeNull();

    // Removing a file requires explicit modal confirmation
    fireEvent.click(screen.getByRole('button', { name: '移除文件 2026年1月.xlsx' }));
    expect(onRemoveMonthlyFile).not.toHaveBeenCalled();
    const dialog = screen.getByRole('dialog');
    expect(dialog.textContent).toContain('确认移除月报文件');
    fireEvent.click(within(dialog).getByRole('button', { name: '确认移除' }));
    expect(onRemoveMonthlyFile).toHaveBeenCalledWith(0);
  });

  it('renders plain-Chinese DataCheckPanel with radio selection, single confirm, accept-all, and aligned empty state', () => {
    const onSelectArbitration = vi.fn();
    const onConfirmArbitration = vi.fn();
    const onAcceptAll = vi.fn();
    const onClose = vi.fn();

    const { rerender } = render(
      <DataCheckPanel
        ledger={makeTestLedger()}
        canMutateDisambiguation={true}
        confirmedIds={new Set()}
        onSelectArbitration={onSelectArbitration}
        onConfirmArbitration={onConfirmArbitration}
        onAcceptAllRecommended={onAcceptAll}
        onClose={onClose}
      />,
    );

    // Plain-Chinese labels replace engineering terms
    expect(screen.getByText('天数对不上')).toBeTruthy();
    expect(screen.getByText('疑似同一项工作')).toBeTruthy();

    fireEvent.click(screen.getByRole('button', { name: /全部采用推荐/ }));
    expect(onAcceptAll).toHaveBeenCalledTimes(1);

    const card = screen.getByTestId('arb-item-arb-hours-1');
    const radio = within(card).getByRole('radio', { name: /按分项合计核定/ });
    fireEvent.click(radio);
    expect(onSelectArbitration).toHaveBeenCalledWith('arb-hours-1', 'opt-itemized');

    fireEvent.click(within(card).getByRole('button', { name: /确认采用/ }));
    expect(onConfirmArbitration).toHaveBeenCalledWith('arb-hours-1');

    fireEvent.click(screen.getByRole('button', { name: '收起数据核对栏' }));
    expect(onClose).toHaveBeenCalledTimes(1);

    // Empty state shows calm aligned message
    const cleanLedger = { ...makeTestLedger(), arbitrations: [] };
    rerender(
      <DataCheckPanel
        ledger={cleanLedger}
        canMutateDisambiguation={true}
        confirmedIds={new Set()}
        onSelectArbitration={onSelectArbitration}
        onConfirmArbitration={onConfirmArbitration}
        onAcceptAllRecommended={onAcceptAll}
        onClose={onClose}
      />,
    );
    expect(screen.getByText('各项数据均已对齐')).toBeTruthy();
  });
});

describe('CSP & ITEI Design System Source Audit (NFR-002 & NFR-003)', () => {
  const uiFiles = [
    'src/App.tsx',
    'src/ui/AppHeader.tsx',
    'src/ui/EmptyImportLanding.tsx',
    'src/ui/WorkbenchSidebar.tsx',
    'src/ui/AssessmentWordView.tsx',
    'src/ui/SlideAndLedgerPreview.tsx',
    'src/ui/labels.ts',
  ];

  it('enforces ZERO inline style= attributes, ZERO emojis, and ZERO fullwidth exclamation marks', () => {
    const rootDir = path.resolve(__dirname, '..');
    const emojiRegex = /\p{Extended_Pictographic}/u;

    for (const relPath of uiFiles) {
      const fullPath = path.join(rootDir, relPath);
      expect(fs.existsSync(fullPath)).toBe(true);
      const source = fs.readFileSync(fullPath, 'utf8');

      expect(source).not.toContain('style={{');
      expect(source).not.toMatch(/\bstyle\s*=/);
      expect(emojiRegex.test(source)).toBe(false);
      expect(source).not.toContain('！');
    }
  });
});
