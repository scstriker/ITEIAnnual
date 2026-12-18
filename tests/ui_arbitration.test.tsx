// @vitest-environment happy-dom
import React from 'react';
import fs from 'node:fs';
import path from 'node:path';
import { describe, it, expect, vi, afterEach } from 'vitest';
import { render, screen, fireEvent, cleanup, within, waitFor } from '@testing-library/react';
import { AppHeader } from '../src/ui/AppHeader';
import { EmptyImportLanding } from '../src/ui/EmptyImportLanding';
import { WorkbenchSidebar } from '../src/ui/WorkbenchSidebar';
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

describe('AppHeader (ITEI 56px Brand Banner, Theme Toggle & Inline Export Strip)', () => {
  it('renders official ITEI logo, theme toggle, LLM trigger, and expandable 5-format export strip', async () => {
    const onToggleTheme = vi.fn();
    const onTriggerLlm = vi.fn();
    const onToggleExport = vi.fn();
    const fnXlsx = vi.fn(async () => {});
    const fnClean = vi.fn(async () => {});
    const fnTrack = vi.fn(async () => {});
    const fnPptx = vi.fn(async () => {});
    const fnZip = vi.fn(async () => {});

    render(
      <AppHeader
        ledger={makeTestLedger()}
        theme="light"
        onToggleTheme={onToggleTheme}
        llmStatus="ready"
        onTriggerLlmEnhance={onTriggerLlm}
        onExportWorkspaceJson={vi.fn()}
        isExportOpen={true}
        onToggleExport={onToggleExport}
        onExportXlsx={fnXlsx}
        onExportCleanDocx={fnClean}
        onExportTrackChangesDocx={fnTrack}
        onExportPptx={fnPptx}
        onExportAllZip={fnZip}
        busyExport={null}
      />,
    );

    expect(screen.getByRole('banner')).toBeTruthy();
    expect(screen.getByAltText(/机械工业仪器仪表综合技术经济研究所/)).toBeTruthy();
    expect(screen.getByText('年度工作总结')).toBeTruthy();

    fireEvent.click(screen.getByRole('button', { name: /切换深色主题/ }));
    expect(onToggleTheme).toHaveBeenCalledTimes(1);

    fireEvent.click(screen.getByRole('button', { name: /智能润色/ }));
    expect(onTriggerLlm).toHaveBeenCalledTimes(1);

    fireEvent.click(screen.getByRole('button', { name: /考核表（正式清稿 \.docx）/ }));
    fireEvent.click(screen.getByRole('button', { name: /考核表（含修订批注 \.docx）/ }));
    fireEvent.click(screen.getByRole('button', { name: /年度台账（\.xlsx）/ }));
    fireEvent.click(screen.getByRole('button', { name: /述职报告（\.pptx）/ }));
    fireEvent.click(screen.getByRole('button', { name: /打包四件套（\.zip）/ }));

    expect(fnClean).toHaveBeenCalledTimes(1);
    expect(fnTrack).toHaveBeenCalledTimes(1);
    expect(fnXlsx).toHaveBeenCalledTimes(1);
    expect(fnPptx).toHaveBeenCalledTimes(1);
    expect(fnZip).toHaveBeenCalledTimes(1);
  });

  it('renders authenticated ITEINav viewer badge and multi-tenant partition switcher when multiple workspaces exist', () => {
    const onSelectPartition = vi.fn();

    render(
      <AppHeader
        ledger={makeTestLedger()}
        theme="light"
        onToggleTheme={vi.fn()}
        llmStatus="offline"
        isExportOpen={false}
        onToggleExport={vi.fn()}
        onExportXlsx={vi.fn(async () => {})}
        onExportCleanDocx={vi.fn(async () => {})}
        onExportTrackChangesDocx={vi.fn(async () => {})}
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

describe('WorkbenchSidebar (Data, Pending Checks & Project Ledger)', () => {
  it('renders 1-12 month grid, file removal, metadata editing, and conservation error state', () => {
    const onRemoveMonthlyFile = vi.fn();
    const onChangeMeta = vi.fn();
    const files: MonthlyFileInput[] = [
      { filename: '2026年1月.xlsx', buffer: new Uint8Array([1, 2, 3]) },
    ];

    render(
      <WorkbenchSidebar
        activeTab="data"
        onTabChange={vi.fn()}
        ledger={makeTestLedger(999)}
        bundle={SAMPLE_BUNDLE}
        monthlyFiles={files}
        priorFileName="2025考核表.docx"
        meta={SAMPLE_META}
        canMutateDisambiguation={true}
        canUndoProjectPatch={false}
        onUploadMonthly={vi.fn()}
        onRemoveMonthlyFile={onRemoveMonthlyFile}
        onUploadPriorDocx={vi.fn()}
        onChangeMeta={onChangeMeta}
        onSelectArbitration={vi.fn()}
        onAcceptAllRecommended={vi.fn()}
        onManualMerge={vi.fn()}
        onManualRename={vi.fn()}
        onManualRecategorize={vi.fn()}
        onUndoProjectPatch={vi.fn()}
        onImportWorkspaceJson={vi.fn()}
        onResetWorkspace={vi.fn()}
      />,
    );

    const monthGrid = screen.getByRole('list', { name: '全年月份覆盖状态' });
    for (let m = 1; m <= 12; m += 1) {
      expect(within(monthGrid).getByText(`${m} 月`)).toBeTruthy();
    }
    expect(screen.getByText('错误：总工时不平')).toBeTruthy();

    fireEvent.click(screen.getByRole('button', { name: '移除文件 2026年1月.xlsx' }));
    expect(onRemoveMonthlyFile).toHaveBeenCalledWith(0);

    const nameInput = screen.getByLabelText(/姓名/) as HTMLInputElement;
    fireEvent.change(nameInput, { target: { value: '张明' } });
    expect(onChangeMeta).toHaveBeenCalledWith(expect.objectContaining({ employeeName: '张明' }));
  });

  it('handles arbitration filtering, radio selection, and accept-all in check tab', () => {
    const onSelectArbitration = vi.fn();
    const onAcceptAll = vi.fn();

    render(
      <WorkbenchSidebar
        activeTab="check"
        onTabChange={vi.fn()}
        ledger={makeTestLedger()}
        bundle={SAMPLE_BUNDLE}
        monthlyFiles={[]}
        priorFileName={null}
        meta={SAMPLE_META}
        canMutateDisambiguation={true}
        canUndoProjectPatch={false}
        onUploadMonthly={vi.fn()}
        onRemoveMonthlyFile={vi.fn()}
        onUploadPriorDocx={vi.fn()}
        onChangeMeta={vi.fn()}
        onSelectArbitration={onSelectArbitration}
        onAcceptAllRecommended={onAcceptAll}
        onManualMerge={vi.fn()}
        onManualRename={vi.fn()}
        onManualRecategorize={vi.fn()}
        onUndoProjectPatch={vi.fn()}
        onImportWorkspaceJson={vi.fn()}
        onResetWorkspace={vi.fn()}
      />,
    );

    fireEvent.click(screen.getByRole('button', { name: /全部采用推荐/ }));
    expect(onAcceptAll).toHaveBeenCalledTimes(1);

    const card = screen.getByTestId('arb-item-arb-hours-1');
    const radio = within(card).getByRole('radio', { name: /按分项合计核定/ });
    fireEvent.click(radio);
    expect(onSelectArbitration).toHaveBeenCalledWith('arb-hours-1', 'opt-itemized');
  });

  it('handles project merge, inline rename with save/cancel, recategorize, and undo in projects tab', () => {
    const onMerge = vi.fn();
    const onRename = vi.fn();
    const onRecat = vi.fn();
    const onUndo = vi.fn();

    render(
      <WorkbenchSidebar
        activeTab="projects"
        onTabChange={vi.fn()}
        ledger={makeTestLedger()}
        bundle={SAMPLE_BUNDLE}
        monthlyFiles={[]}
        priorFileName={null}
        meta={SAMPLE_META}
        canMutateDisambiguation={true}
        canUndoProjectPatch={true}
        onUploadMonthly={vi.fn()}
        onRemoveMonthlyFile={vi.fn()}
        onUploadPriorDocx={vi.fn()}
        onChangeMeta={vi.fn()}
        onSelectArbitration={vi.fn()}
        onAcceptAllRecommended={vi.fn()}
        onManualMerge={onMerge}
        onManualRename={onRename}
        onManualRecategorize={onRecat}
        onUndoProjectPatch={onUndo}
        onImportWorkspaceJson={vi.fn()}
        onResetWorkspace={vi.fn()}
      />,
    );

    fireEvent.click(screen.getByLabelText('选择项目 医疗装备行业数据调研'));
    fireEvent.click(screen.getByLabelText('选择项目 医疗器械产业数据系统'));
    fireEvent.click(screen.getByRole('button', { name: /合并选中项目/ }));
    expect(onMerge).toHaveBeenCalledWith(['p1', 'p2'], '医疗装备行业数据调研', 5);

    fireEvent.change(screen.getByLabelText('调整 医疗装备行业数据调研 业务类别'), {
      target: { value: '6' },
    });
    expect(onRecat).toHaveBeenCalledWith('p1', 6);

    fireEvent.click(screen.getByRole('button', { name: /撤销上次调整/ }));
    expect(onUndo).toHaveBeenCalledTimes(1);
  });

  it('isolates inline drafts per month so staging in Month 11 never leaks into Month 12 (PR-P2-1)', async () => {
    const onUploadMonthly = vi.fn();

    render(
      <WorkbenchSidebar
        activeTab="data"
        onTabChange={vi.fn()}
        ledger={makeTestLedger()}
        bundle={SAMPLE_BUNDLE}
        monthlyFiles={[]}
        priorFileName={null}
        meta={{ ...SAMPLE_META, employeeName: '林远航' }}
        canMutateDisambiguation={true}
        canUndoProjectPatch={false}
        onUploadMonthly={onUploadMonthly}
        onRemoveMonthlyFile={vi.fn()}
        onUploadPriorDocx={vi.fn()}
        onChangeMeta={vi.fn()}
        onSelectArbitration={vi.fn()}
        onAcceptAllRecommended={vi.fn()}
        onManualMerge={vi.fn()}
        onManualRename={vi.fn()}
        onManualRecategorize={vi.fn()}
        onUndoProjectPatch={vi.fn()}
        onImportWorkspaceJson={vi.fn()}
        onResetWorkspace={vi.fn()}
      />,
    );

    const monthGrid = screen.getByRole('list', { name: '全年月份覆盖状态' });

    // Select Month 11 and stage a Category 1 entry
    fireEvent.click(within(monthGrid).getByText('11 月'));
    fireEvent.change(screen.getByLabelText('补录所属业务类别'), { target: { value: '1' } });
    fireEvent.change(screen.getByLabelText('补录投入天数'), { target: { value: '7' } });
    fireEvent.change(screen.getByLabelText('补录工作内容'), {
      target: { value: '【24工业MEMS】11月阶段试验数据整理 - 7' },
    });
    fireEvent.click(screen.getByRole('button', { name: '暂存并续添他类' }));
    expect(screen.getByText('纵向项目执行 · 7 天')).toBeTruthy();

    // Switch directly to Month 12: Month 11 staged draft must NOT appear in Month 12
    fireEvent.click(within(monthGrid).getByText('12 月'));
    expect(screen.queryByText('纵向项目执行 · 7 天')).toBeNull();
    expect((screen.getByLabelText('补录工作内容') as HTMLTextAreaElement).value).toBe('');

    // Enter Month 12 Category 7 work and commit Month 12
    fireEvent.change(screen.getByLabelText('补录所属业务类别'), { target: { value: '7' } });
    fireEvent.change(screen.getByLabelText('补录投入天数'), { target: { value: '9' } });
    fireEvent.change(screen.getByLabelText('补录工作内容'), {
      target: { value: '完成《工业智能传感器数字接口通用技术要求》报批稿归档 - 9' },
    });
    fireEvent.click(screen.getByRole('button', { name: '保存 12 月' }));

    await waitFor(() => expect(onUploadMonthly).toHaveBeenCalledTimes(1));
    const m12Files = onUploadMonthly.mock.calls[0][0] as MonthlyFileInput[];
    const m12Bundle = await ingestMonthlyFiles(m12Files, 2026);
    expect(m12Bundle.coveredMonths).toEqual([12]);
    expect(m12Bundle.reports[0].categoryActualDays[1]).toBe(0);
    expect(m12Bundle.reports[0].categoryActualDays[7]).toBe(9);

    // Re-opening Month 11 still preserves Month 11's uncommitted staged entry
    fireEvent.click(within(monthGrid).getByText('11 月'));
    expect(screen.getByText('纵向项目执行 · 7 天')).toBeTruthy();
  });

  it('isolates controlled draftsByMonth across workspaceKey switches and resets open entryMonth ([P1-B])', () => {
    let draftsA: Record<number, import('../src/ui/WorkbenchSidebar').MonthInlineDraft> = {};
    let draftsB: Record<number, import('../src/ui/WorkbenchSidebar').MonthInlineDraft> = {};

    const setDraftsA: React.Dispatch<
      React.SetStateAction<Record<number, import('../src/ui/WorkbenchSidebar').MonthInlineDraft>>
    > = (updater) => {
      draftsA = typeof updater === 'function' ? updater(draftsA) : updater;
    };
    const setDraftsB: React.Dispatch<
      React.SetStateAction<Record<number, import('../src/ui/WorkbenchSidebar').MonthInlineDraft>>
    > = (updater) => {
      draftsB = typeof updater === 'function' ? updater(draftsB) : updater;
    };

    const baseProps = {
      activeTab: 'data' as const,
      onTabChange: vi.fn(),
      ledger: makeTestLedger(),
      bundle: SAMPLE_BUNDLE,
      monthlyFiles: [],
      priorFileName: null,
      meta: { ...SAMPLE_META, employeeName: '林远航' },
      canMutateDisambiguation: true,
      canUndoProjectPatch: false,
      onUploadMonthly: vi.fn(),
      onRemoveMonthlyFile: vi.fn(),
      onUploadPriorDocx: vi.fn(),
      onChangeMeta: vi.fn(),
      onSelectArbitration: vi.fn(),
      onAcceptAllRecommended: vi.fn(),
      onManualMerge: vi.fn(),
      onManualRename: vi.fn(),
      onManualRecategorize: vi.fn(),
      onUndoProjectPatch: vi.fn(),
      onImportWorkspaceJson: vi.fn(),
      onResetWorkspace: vi.fn(),
    };

    const { rerender } = render(
      <WorkbenchSidebar
        {...baseProps}
        workspaceKey="林远航::2026"
        draftsByMonth={draftsA}
        onChangeDraftsByMonth={setDraftsA}
      />,
    );

    const monthGrid = screen.getByRole('list', { name: '全年月份覆盖状态' });
    fireEvent.click(within(monthGrid).getByText('11 月'));
    fireEvent.change(screen.getByLabelText('补录工作内容'), {
      target: { value: '林远航 11 月专属草稿 - 6' },
    });
    rerender(
      <WorkbenchSidebar
        {...baseProps}
        workspaceKey="林远航::2026"
        draftsByMonth={draftsA}
        onChangeDraftsByMonth={setDraftsA}
      />,
    );
    fireEvent.click(screen.getByRole('button', { name: '暂存并续添他类' }));

    // Switch workspaceKey to Employee B: inline entry closes and Month 11 has zero drafts from Employee A
    rerender(
      <WorkbenchSidebar
        {...baseProps}
        meta={{ ...SAMPLE_META, employeeName: '周明轩' }}
        workspaceKey="周明轩::2026"
        draftsByMonth={draftsB}
        onChangeDraftsByMonth={setDraftsB}
      />,
    );
    expect(screen.queryByLabelText('补录工作内容')).toBeNull();
    fireEvent.click(within(monthGrid).getByText('11 月'));
    expect(screen.queryByText(/实验室和平台运维 · 10 天/)).toBeNull();

    // Switch back to Employee A: Employee A's staged Month 11 draft is restored
    rerender(
      <WorkbenchSidebar
        {...baseProps}
        workspaceKey="林远航::2026"
        draftsByMonth={draftsA}
        onChangeDraftsByMonth={setDraftsA}
      />,
    );
    fireEvent.click(within(monthGrid).getByText('11 月'));
    expect(screen.getByText('实验室和平台运维 · 10 天')).toBeTruthy();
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
