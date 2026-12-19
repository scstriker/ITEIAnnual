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
  it('renders official ITEI logo, double-row command bar without 返回月历 when frozen, LLM trigger, data-check toggle, and per-view direct export without engineering clutter', async () => {
    const onTriggerLlm = vi.fn();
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

    // Engineering clutter & mutable calendar return button are completely absent in frozen workbench
    expect(screen.queryByRole('button', { name: /保存快照/ })).toBeNull();
    expect(screen.queryByRole('button', { name: /深色/ })).toBeNull();
    expect(screen.queryByText(/含修订批注/)).toBeNull();
    expect(screen.queryByRole('button', { name: /返回月历/ })).toBeNull();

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

  it('renders authenticated ITEINav viewer badge (with username fallback), explicit 切换汇总年度 selector across landing & workbench, and removes multi-person switcher', () => {
    const onSelectYear = vi.fn();
    const noopAsync = vi.fn(async () => {});

    const { rerender } = render(
      <AppHeader
        ledger={null}
        canvasView="word"
        llmStatus="offline"
        onExportXlsx={noopAsync}
        onExportCleanDocx={noopAsync}
        onExportPptx={noopAsync}
        onExportAllZip={noopAsync}
        busyExport={null}
        viewer={{ authenticated: true, subject: 'user-42', username: 'chenshi_dev', role: 'member' }}
        selectedYear={2026}
        onSelectYear={onSelectYear}
      />,
    );

    // Username fallback when viewer.name is absent
    expect(screen.getByLabelText('当前已登录账号').textContent).toBe('chenshi_dev');

    // Multi-person partition switcher is completely removed
    expect(screen.queryByLabelText('切换人员与年度工作区')).toBeNull();

    // Explicit year switcher works on landing (ledger=null) with 2024~2027 年度
    const yearSelect = screen.getByLabelText('切换汇总年度') as HTMLSelectElement;
    expect(Array.from(yearSelect.options).map((o) => o.textContent)).toEqual([
      '2024 年度',
      '2025 年度',
      '2026 年度',
      '2027 年度',
    ]);
    expect(yearSelect.value).toBe('2026');
    fireEvent.change(yearSelect, { target: { value: '2025' } });
    expect(onSelectYear).toHaveBeenCalledWith(2025);

    // Rerender on workbench (ledger!=null) with real viewer.name -> prefers name over username & keeps year switcher
    rerender(
      <AppHeader
        ledger={makeTestLedger()}
        canvasView="word"
        llmStatus="offline"
        onExportXlsx={noopAsync}
        onExportCleanDocx={noopAsync}
        onExportPptx={noopAsync}
        onExportAllZip={noopAsync}
        busyExport={null}
        viewer={{
          authenticated: true,
          subject: 'lin@itei.cn',
          username: 'linyuanhang',
          name: '林远航',
          email: 'lin@itei.cn',
          role: 'member',
        }}
        selectedYear={2025}
        onSelectYear={onSelectYear}
      />,
    );
    expect(screen.getByLabelText('当前已登录账号').textContent).toBe('林远航');
    expect(screen.queryByLabelText('切换人员与年度工作区')).toBeNull();
    const workbenchYearSelect = screen.getByLabelText('切换汇总年度') as HTMLSelectElement;
    expect(workbenchYearSelect.value).toBe('2025');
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

  it('[Batch C2] renders 退出登录 button beside authenticated viewer badge, handles isLoggingOut state, and hides button when unauthenticated', () => {
    const onLogout = vi.fn();
    const noopAsync = vi.fn(async () => {});

    const { rerender } = render(
      <AppHeader
        ledger={null}
        canvasView="word"
        llmStatus="offline"
        onExportXlsx={noopAsync}
        onExportCleanDocx={noopAsync}
        onExportPptx={noopAsync}
        onExportAllZip={noopAsync}
        busyExport={null}
        viewer={{
          authenticated: true,
          subject: 'chenshi@itei.cn',
          username: 'chenshi',
          name: '陈实',
          email: 'chenshi@itei.cn',
          role: 'user',
        }}
        onLogout={onLogout}
      />,
    );

    expect(screen.getByLabelText('当前已登录账号').textContent).toBe('陈实');
    const logoutBtn = screen.getByRole('button', { name: '退出登录' }) as HTMLButtonElement;
    expect(logoutBtn.className).toContain('itei-header-logout-btn');
    expect(logoutBtn.disabled).toBe(false);

    fireEvent.click(logoutBtn);
    expect(onLogout).toHaveBeenCalledTimes(1);

    // Loading state disables button and updates label to 正在退出...
    rerender(
      <AppHeader
        ledger={null}
        canvasView="word"
        llmStatus="offline"
        onExportXlsx={noopAsync}
        onExportCleanDocx={noopAsync}
        onExportPptx={noopAsync}
        onExportAllZip={noopAsync}
        busyExport={null}
        viewer={{
          authenticated: true,
          subject: 'chenshi@itei.cn',
          username: 'chenshi',
          name: '陈实',
        }}
        onLogout={onLogout}
        isLoggingOut={true}
      />,
    );
    const busyLogoutBtn = screen.getByRole('button', { name: '正在退出...' }) as HTMLButtonElement;
    expect(busyLogoutBtn.disabled).toBe(true);
    fireEvent.click(busyLogoutBtn);
    expect(onLogout).toHaveBeenCalledTimes(1);

    // Unauthenticated viewer hides logout button completely
    rerender(
      <AppHeader
        ledger={null}
        canvasView="word"
        llmStatus="offline"
        onExportXlsx={noopAsync}
        onExportCleanDocx={noopAsync}
        onExportPptx={noopAsync}
        onExportAllZip={noopAsync}
        busyExport={null}
        viewer={{ authenticated: false }}
        onLogout={onLogout}
      />,
    );
    expect(screen.queryByRole('button', { name: /退出登录|正在退出/ })).toBeNull();

    // Missing onLogout callback hides logout button even when authenticated
    rerender(
      <AppHeader
        ledger={null}
        canvasView="word"
        llmStatus="offline"
        onExportXlsx={noopAsync}
        onExportCleanDocx={noopAsync}
        onExportPptx={noopAsync}
        onExportAllZip={noopAsync}
        busyExport={null}
        viewer={{ authenticated: true, subject: 'chenshi@itei.cn', name: '陈实' }}
      />,
    );
    expect(screen.queryByRole('button', { name: /退出登录|正在退出/ })).toBeNull();
  });
});

describe('EmptyImportLanding (Always-Visible 12-Slot Calendar, Strict Batch Gate, Normalized Names & 3-Stage Freeze Modal)', () => {
  it('renders all 12 month slots immediately at 0 uploaded files and binds single-slot uploads directly to targetMonth without .xlsx jargon', async () => {
    const onUploadMonthly = vi.fn();

    const { container, rerender } = render(
      <EmptyImportLanding
        isProcessing={false}
        selectedYear={2025}
        onUploadMonthly={onUploadMonthly}
      />,
    );

    expect(screen.getByText('一、上传月度工作总结')).toBeTruthy();
    expect(screen.getByText('2025 年度')).toBeTruthy();
    expect(screen.queryByText('上传个人月工作考评表')).toBeNull();
    expect(screen.queryByRole('table')).toBeNull();
    expect(container.textContent).not.toContain('.xlsx');

    rerender(
      <EmptyImportLanding
        isProcessing={false}
        selectedYear={2026}
        onUploadMonthly={onUploadMonthly}
      />,
    );
    expect(screen.getByText('2026 年度')).toBeTruthy();

    // All 12 month slots are visible immediately from initial load
    for (let m = 1; m <= 12; m += 1) {
      expect(screen.getByText(`${m} 月`)).toBeTruthy();
    }

    // Generate button is disabled until at least 1 month is uploaded
    const generateBtn = screen.getByRole('button', { name: '汇总生成年度考核表' }) as HTMLButtonElement;
    expect(generateBtn.disabled).toBe(true);

    // Click empty slot 4 月 -> pins targetMonth: 4 on single-file input
    const slot4Btn = screen.getByRole('button', { name: /4 月未上传/ });
    fireEvent.click(slot4Btn);

    const singleInput = screen.getByLabelText('选择单月考评表 .xlsx 文件') as HTMLInputElement;
    expect(singleInput.multiple).toBe(false);
    const augTimestamp = Date.parse('2026-08-18T10:00:00+08:00');
    const mockXlsx = new File([new Uint8Array([80, 75, 3, 4])], '任意草稿.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      lastModified: augTimestamp,
    });
    fireEvent.change(singleInput, { target: { files: [mockXlsx] } });

    await waitFor(() => expect(onUploadMonthly).toHaveBeenCalledTimes(1));
    const uploadedBatch = onUploadMonthly.mock.calls[0][0] as MonthlyFileInput[];
    expect(uploadedBatch).toHaveLength(1);
    expect(uploadedBatch[0].filename).toBe('任意草稿.xlsx');
    expect(uploadedBatch[0].targetMonth).toBe(4);
    expect(uploadedBatch[0].lastModified).toBe(augTimestamp);
  });

  it('enforces 一次性批量上传 naming prompt modal and strict 姓名-月份 filename validation', async () => {
    const onUploadMonthly = vi.fn();

    render(
      <EmptyImportLanding
        isProcessing={false}
        onUploadMonthly={onUploadMonthly}
      />,
    );

    // 1. Clicking 一次性批量上传 opens pre-upload naming prompt modal
    fireEvent.click(screen.getByRole('button', { name: /一次性批量上传/ }));
    const guideDialog = screen.getByRole('dialog');
    expect(guideDialog.textContent).toContain('批量上传命名要求');
    expect(guideDialog.textContent).toContain('姓名-月份');
    expect(guideDialog.textContent).toContain('张明-1月');
    expect(guideDialog.textContent).not.toContain('陈实');
    expect(within(guideDialog).getByRole('button', { name: '取消' })).toBeTruthy();

    fireEvent.click(within(guideDialog).getByRole('button', { name: '已按规范命名，选择文件' }));
    expect(screen.queryByRole('dialog')).toBeNull();

    // 2. Selecting invalid filenames opens rejection modal listing them without calling onUploadMonthly
    const batchInput = screen.getByLabelText('批量选择月度考评表 .xlsx 文件') as HTMLInputElement;
    expect(batchInput.multiple).toBe(true);
    const invalid1 = new File([new Uint8Array([80, 75, 3, 4])], '月度考评表.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const invalid2 = new File([new Uint8Array([80, 75, 3, 4])], '2026年工作总结.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    fireEvent.change(batchInput, { target: { files: [invalid1, invalid2] } });

    const rejectDialog = await screen.findByRole('dialog');
    expect(rejectDialog.textContent).toContain('批量上传文件名不符合规范');
    expect(rejectDialog.textContent).toContain('张明-1月');
    expect(rejectDialog.textContent).not.toContain('陈实');
    expect(rejectDialog.textContent).toContain('月度考评表.xlsx');
    expect(rejectDialog.textContent).toContain('2026年工作总结.xlsx');
    expect(onUploadMonthly).not.toHaveBeenCalled();

    fireEvent.click(within(rejectDialog).getByRole('button', { name: '我知道了' }));
    expect(screen.queryByRole('dialog')).toBeNull();

    // 3. Selecting valid 姓名-月份 files binds strict targetMonth
    const valid1 = new File([new Uint8Array([80, 75, 3, 4])], '林远航-1月.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const valid2 = new File([new Uint8Array([80, 75, 3, 4])], '林远航-04.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    fireEvent.change(batchInput, { target: { files: [valid1, valid2] } });

    await waitFor(() => expect(onUploadMonthly).toHaveBeenCalledTimes(1));
    const loaded = onUploadMonthly.mock.calls[0][0] as MonthlyFileInput[];
    expect(loaded.map((f) => ({ name: f.filename, targetMonth: f.targetMonth }))).toEqual([
      { name: '林远航-1月.xlsx', targetMonth: 1 },
      { name: '林远航-04.xlsx', targetMonth: 4 },
    ]);

    // 4. Dragging and dropping a single arbitrary file onto slot 5 月 pins targetMonth: 5
    onUploadMonthly.mockClear();
    const slot5Btn = screen.getByRole('button', { name: /5 月未上传/ });
    const droppedFile = new File([new Uint8Array([80, 75, 3, 4])], '随便命名.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    fireEvent.drop(slot5Btn.parentElement!, {
      dataTransfer: { files: [droppedFile] },
    });
    await waitFor(() => expect(onUploadMonthly).toHaveBeenCalledTimes(1));
    const droppedLoaded = onUploadMonthly.mock.calls[0][0] as MonthlyFileInput[];
    expect(droppedLoaded[0].filename).toBe('随便命名.xlsx');
    expect(droppedLoaded[0].targetMonth).toBe(5);
  });

  it('displays normalized 姓名-X月 without .xlsx on filled slots & hover popover (with 替换/移除 and 240ms bridge), and enforces 3-stage confirmation before freezing', async () => {
    const onUploadMonthly = vi.fn();
    const onRemoveMonth = vi.fn();
    const onEnterWorkbench = vi.fn();
    const onUploadError = vi.fn();

    const bundleWithReport: IngestionBundle = {
      ...SAMPLE_BUNDLE,
      reports: [
        {
          month: 1,
          yearHint: 2026,
          filename: '月度工作总结模板-陈实-1月.xlsx',
          displayName: '陈实-1月',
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

    const { container, rerender } = render(
      <EmptyImportLanding
        isProcessing={false}
        bundle={bundleWithReport}
        ledger={makeTestLedger()}
        onUploadMonthly={onUploadMonthly}
        onRemoveMonth={onRemoveMonth}
        onEnterWorkbench={onEnterWorkbench}
        onUploadError={onUploadError}
      />,
    );

    // Oversized >20MB xlsx is rejected before reading bytes
    const batchInput = screen.getByLabelText('批量选择月度考评表 .xlsx 文件');
    const oversizedFile = new File([new Uint8Array([1, 2, 3])], '陈实-2月.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    Object.defineProperty(oversizedFile, 'size', { value: 21 * 1024 * 1024 });
    fireEvent.change(batchInput, { target: { files: [oversizedFile] } });
    expect(onUploadError).toHaveBeenCalledWith(expect.stringContaining('超过 20 MB 大小上限'));
    expect(onUploadMonthly).not.toHaveBeenCalled();

    // Normalized display name shown on slot, ZERO .xlsx anywhere
    expect(container.textContent).not.toContain('.xlsx');
    expect(screen.getByText('陈实 · 2026 年度')).toBeTruthy();
    expect(screen.getByRole('status').textContent).toBe('已上传 10 / 12 个月（缺 11 月、12 月）');
    expect(screen.getByText('陈实-1月')).toBeTruthy();

    // Hovering Month 1 opens popover with normalized name (no .xlsx), clean period, workdays, and 替换/移除 buttons; keeps 240ms hover-intent grace
    const m1Cell = screen.getByLabelText(/1 月已上传.*28\.5 天/);
    fireEvent.mouseEnter(m1Cell.parentElement!);
    const tooltip = screen.getByRole('tooltip', { name: '1 月文件信息' });
    expect(tooltip.textContent).toContain('陈实-1月');
    expect(tooltip.textContent).not.toContain('.xlsx');
    expect(tooltip.textContent).toContain('2025年12月26日-2026年1月25日');
    expect(tooltip.textContent).toContain('工作量 28.5 天');
    expect(within(tooltip).getByRole('button', { name: /替换/ })).toBeTruthy();
    expect(within(tooltip).getByRole('button', { name: /移除/ })).toBeTruthy();

    fireEvent.mouseLeave(m1Cell.parentElement!);
    fireEvent.mouseEnter(tooltip);
    await new Promise((r) => setTimeout(r, 260));
    expect(screen.getByRole('tooltip', { name: '1 月文件信息' })).toBeTruthy();

    // Clicking 移除 calls onRemoveMonth(1)
    fireEvent.click(within(tooltip).getByRole('button', { name: /移除/ }));
    expect(onRemoveMonth).toHaveBeenCalledWith(1);

    // Re-open hover preview and verify leaving closes it after grace delay
    fireEvent.mouseEnter(m1Cell.parentElement!);
    const tooltipAgain = screen.getByRole('tooltip', { name: '1 月文件信息' });
    fireEvent.mouseLeave(tooltipAgain);
    await waitFor(() => {
      expect(screen.queryByRole('tooltip', { name: '1 月文件信息' })).toBeNull();
    });

    // 3-Stage Confirmation Modal (Incomplete: 10 / 12 months)
    fireEvent.click(screen.getByRole('button', { name: '汇总生成年度考核表' }));

    // Stage 1: Checklist
    const stage1 = screen.getByRole('dialog');
    expect(stage1.textContent).toContain('第 1 / 3 步：核对各月文件清单');
    expect(stage1.textContent).toContain('陈实-1月');
    expect(stage1.textContent).toContain('未上传');
    expect(stage1.textContent).not.toContain('.xlsx');
    fireEvent.click(within(stage1).getByRole('button', { name: '返回修改' }));
    expect(screen.queryByRole('dialog')).toBeNull();

    fireEvent.click(screen.getByRole('button', { name: '汇总生成年度考核表' }));
    fireEvent.click(within(screen.getByRole('dialog')).getByRole('button', { name: '清单无误，下一步' }));

    // Stage 2: Missing-month risk disclosure
    const stage2 = screen.getByRole('dialog');
    expect(stage2.textContent).toContain('第 2 / 3 步：完整度与风险告知');
    expect(stage2.textContent).toContain('目前共上传 10 / 12 个月，尚缺 11 月、12 月');
    expect(stage2.textContent).toContain('缺失月份将不计入年度总工时与述职内容');
    fireEvent.click(within(stage2).getByRole('button', { name: '上一步' }));
    expect(screen.getByRole('dialog').textContent).toContain('第 1 / 3 步：核对各月文件清单');
    fireEvent.click(within(screen.getByRole('dialog')).getByRole('button', { name: '清单无误，下一步' }));
    fireEvent.click(within(screen.getByRole('dialog')).getByRole('button', { name: '我已知晓，下一步' }));

    // Stage 3: Final irreversible freeze warning
    const stage3 = screen.getByRole('dialog');
    expect(stage3.textContent).toContain('第 3 / 3 步：最终冻结确认');
    expect(stage3.textContent).toContain('立即冻结且不可再修改、补传或移除');
    expect(onEnterWorkbench).not.toHaveBeenCalled();
    fireEvent.click(within(stage3).getByRole('button', { name: '确认冻结并生成' }));
    expect(onEnterWorkbench).toHaveBeenCalledTimes(1);
    expect(screen.queryByRole('dialog')).toBeNull();

    // Rerender with full 12/12 months covered -> Stage 2 shows full-year copy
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

    fireEvent.click(screen.getByRole('button', { name: '汇总生成年度考核表' }));
    fireEvent.click(within(screen.getByRole('dialog')).getByRole('button', { name: '清单无误，下一步' }));
    const fullStage2 = screen.getByRole('dialog');
    expect(fullStage2.textContent).toContain('已收齐 2026 年全年 12 个月工作总结（陈实，累计工作量 240 天）');
    fireEvent.click(within(fullStage2).getByRole('button', { name: '上一步' }));
    fireEvent.click(within(screen.getByRole('dialog')).getByRole('button', { name: '返回修改' }));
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

    fireEvent.click(screen.getByRole('button', { name: /3 月未上传/ }));
    const singleInput = screen.getByLabelText('选择单月考评表 .xlsx 文件');
    fireEvent.change(singleInput, { target: { files: [slowFile] } });

    // Token must already be captured synchronously BEFORE arrayBuffer() resolves
    expect(onCaptureGuardToken).toHaveBeenCalledTimes(1);
    tokenValid = false;

    resolveBuffer(new Uint8Array([80, 75, 3, 4]).buffer);
    await waitFor(() => expect(onIsGuardTokenValid).toHaveBeenCalledWith('acct:alice::epoch-0'));
    expect(onUploadMonthly).not.toHaveBeenCalled();
  });
});

describe('WorkbenchSidebar & DataCheckPanel (Frozen Read-Only Left Rail + Right On-Demand Data Check)', () => {
  it('renders section jump nav, frozen 已冻结 badge, normalized 姓名-X月 rows (no .xlsx) for read-only preview, and hides all upload/remove/reset controls when frozen', () => {
    const onJumpToSection = vi.fn();
    const files: MonthlyFileInput[] = [
      { filename: '2026年1月.xlsx', buffer: new Uint8Array([1, 2, 3]), targetMonth: 1 },
    ];

    const { container } = render(
      <WorkbenchSidebar
        canvasView="word"
        ledger={makeTestLedger()}
        bundle={SAMPLE_BUNDLE}
        monthlyFiles={files}
        isFrozen={true}
        onJumpToSection={onJumpToSection}
        onUploadMonthly={vi.fn()}
        onRemoveMonthlyFile={vi.fn()}
      />,
    );

    // Section quick navigation in Word view
    fireEvent.click(screen.getByRole('button', { name: '一、本人述职' }));
    expect(onJumpToSection).toHaveBeenCalledWith('itei-sec-duty');

    // Frozen badge shown; zero .xlsx suffix anywhere in sidebar
    expect(screen.getByText('已冻结')).toBeTruthy();
    expect(screen.getByRole('button', { name: '陈实-1月' })).toBeTruthy();
    expect(container.textContent).not.toContain('.xlsx');

    // All upload, remove, reset, and deleted features must be absent
    expect(screen.queryByRole('button', { name: /补传月报/ })).toBeNull();
    expect(screen.queryByLabelText('追加导入月度考评表 .xlsx 文件')).toBeNull();
    expect(screen.queryByRole('button', { name: /移除/ })).toBeNull();
    expect(screen.queryByText(/考核表附图/)).toBeNull();
    expect(screen.queryByText(/恢复快照/)).toBeNull();
    expect(screen.queryByText(/清空重来/)).toBeNull();
    expect(screen.queryByText(/上年考核表/)).toBeNull();
    expect(screen.queryByText(/工时守恒/)).toBeNull();
    expect(screen.queryByText(/项目归并台账/)).toBeNull();

    // Clicking normalized row opens read-only preview modal without .xlsx in header
    fireEvent.click(screen.getByRole('button', { name: '陈实-1月' }));
    const previewDialog = screen.getByRole('dialog');
    expect(previewDialog.textContent).toContain('1 月原始月报摘录 — 陈实-1月');
    expect(previewDialog.textContent).not.toContain('.xlsx');
    fireEvent.click(within(previewDialog).getByRole('button', { name: '关闭' }));
    expect(screen.queryByRole('dialog')).toBeNull();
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

  it('enforces ZERO sensitive fixture names in UI source files (CI leak guard)', () => {
    const rootDir = path.resolve(__dirname, '..');
    for (const relPath of uiFiles) {
      const fullPath = path.join(rootDir, relPath);
      const source = fs.readFileSync(fullPath, 'utf8');
      expect(source).not.toContain('陈实');
      expect(source).not.toContain('23球管可靠性');
    }
  });
});
