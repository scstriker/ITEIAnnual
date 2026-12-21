// @vitest-environment happy-dom
import React from 'react';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { cleanup, fireEvent, render, screen, waitFor } from '@testing-library/react';
import JSZip from 'jszip';
import {
  NEXT_YEAR_MOTTOS,
  type CanonicalAnnualLedger,
  type FinalizedDocument,
  type IngestionBundle,
  type MonthlyReportParsed,
  type SourceMonthManifestEntry,
} from '../src/core/contract';
import {
  assembleIngestionBundleFromReports,
  buildSourceSpanIndex,
  ingestMonthlyFiles,
} from '../src/core/ingest';
import { disambiguateProjects } from '../src/core/disambiguate';
import { createEntityPartitionFromDisambiguation } from '../src/core/entityPartition';
import { recomputeWorkbenchFromPartition } from '../src/core/pipeline';
import { buildSlideDeckFromDocument } from '../src/core/slideDeckModel';
import { exportDeliverableBundleZip } from '../src/exporters/zipExporter';
import {
  createDefaultPptDisplayOptions,
  createDefaultQuickPresetSelections,
} from '../src/core/accountStore';
import {
  buildCategoryReconcileSummaries,
  buildFlagshipCandidates,
  buildManifestEntriesByMonth,
  getBookTotalCentiDays,
} from '../src/state/workbenchHelpers';
import { AppHeader } from '../src/ui/AppHeader';
import { LandingCalendarUpload } from '../src/ui/LandingCalendarUpload';
import { QuickModeWizardModal } from '../src/ui/quick/QuickModeWizardModal';
import { QuickResultView } from '../src/ui/quick/QuickResultView';
import { AdvancedPipelineHeader } from '../src/ui/advanced/AdvancedPipelineHeader';
import { ProjectReconcileMatrixView } from '../src/ui/advanced/ProjectReconcileMatrixView';
import { WordFinalizeSplitView } from '../src/ui/advanced/WordFinalizeSplitView';
import { PptDeliverableView } from '../src/ui/advanced/PptDeliverableView';

function makeMinimalReport(month: number, overrides: Partial<MonthlyReportParsed> = {}): MonthlyReportParsed {
  return {
    month,
    yearHint: 2026,
    filename: `测试员-${month}月.xlsx`,
    employeeName: '测试员',
    department: '测试研究室',
    periodText: `2026年${month}月`,
    monthSource: 'sheet_period',
    yearSource: 'sheet_period',
    fileHash: `hash-m${month}`,
    sheetName: '月度总结',
    rawCellsByRef: {
      A3: '1. 纵向项目执行',
      B3: '（1）【测试平台】完成阶段性研发验证测试 - 2',
      C3: '2',
      B13: '下月计划继续开展测试平台联调工作',
    },
    categoryActualDays: { 1: 2, 2: 0, 3: 0, 4: 0, 5: 0, 6: 0, 7: 0, 8: 0 },
    categoryItemizedSumDays: { 1: 2, 2: null, 3: null, 4: null, 5: null, 6: null, 7: null, 8: null },
    categoryActualCentiDays: { 1: 200, 2: 0, 3: 0, 4: 0, 5: 0, 6: 0, 7: 0, 8: 0 },
    categoryItemizedSumCentiDays: { 1: 200, 2: null, 3: null, 4: null, 5: null, 6: null, 7: null, 8: null },
    reportedTotalDays: 2,
    computedCategorySumDays: 2,
    reportedTotalCentiDays: 200,
    computedCategorySumCentiDays: 200,
    hasFormulaOnTotal: true,
    actualItems: [
      {
        spanId: `M${String(month).padStart(2, '0')}#actual.cat1.i0`,
        month,
        sheetName: '月度总结',
        cellRef: 'B3',
        section: 'actual',
        categoryId: 1,
        itemIndex: 0,
        rawText: '（1）【测试平台】完成阶段性研发验证测试 - 2',
        cleanedText: '【测试平台】完成阶段性研发验证测试',
        extractedTitleHint: '测试平台',
        itemizedDays: 2,
        categoryCellDays: 2,
        itemizedCentiDays: 200,
        categoryCellCentiDays: 200,
        isTruncatedFragment: false,
        fileHash: `hash-m${month}`,
        rawCellText: '（1）【测试平台】完成阶段性研发验证测试 - 2',
        rawStart: 0,
        rawEnd: 23,
        relatedPlanCellRef: 'B13',
      },
    ],
    planItems: [
      {
        spanId: `M${String(month).padStart(2, '0')}#plan.cat1.i0`,
        month,
        sheetName: '月度总结',
        cellRef: 'B13',
        section: 'plan',
        categoryId: 1,
        itemIndex: 0,
        rawText: '下月计划继续开展测试平台联调工作',
        cleanedText: '下月计划继续开展测试平台联调工作',
        itemizedDays: null,
        categoryCellDays: 0,
        isTruncatedFragment: false,
      },
    ],
    projectRows: [],
    ipRows: [],
    anomalies: [],
    ...overrides,
  };
}

function buildTestWorkbench(months = [1, 2]) {
  const reports = months.map((m) => makeMinimalReport(m));
  const bundle: IngestionBundle = {
    ...assembleIngestionBundleFromReports(reports, { targetYear: 2026 }),
    sourceSpanIndex: buildSourceSpanIndex(reports),
  };
  const disambig = disambiguateProjects(bundle, null);
  const partition = createEntityPartitionFromDisambiguation({ bundle, disambiguation: disambig });
  const wb = recomputeWorkbenchFromPartition({
    bundle,
    disambiguation: disambig,
    entityPartition: partition,
    meta: { year: 2026, employeeName: '测试员', department: '测试研究室', jobTitle: '工程师' },
    synthesisOptions: {
      accountScope: 'acct-u',
      yearKey: 'year:2026',
      sessionEpoch: 1,
      documentRevision: 1,
    },
  });
  return { bundle, disambig, wb };
}

beforeEach(() => {
  vi.clearAllMocks();
});

afterEach(() => {
  cleanup();
});

describe('Batch 5 Dual-Mode Workbench UI Acceptance (U01–U04)', () => {
  it('U01: LandingCalendarUpload shows ONLY 1-12 month calendar + dual buttons, confirms irreversibility before lock, and hides editable calendar when collapsedLockedQuick', async () => {
    const onConfirmLock = vi.fn();
    const { bundle } = buildTestWorkbench([1, 2]);
    const manifest = buildManifestEntriesByMonth(bundle);

    const { rerender } = render(
      <LandingCalendarUpload
        selectedYear={2026}
        bundle={bundle}
        manifestEntriesByMonth={manifest}
        bookTotalCentiDays={getBookTotalCentiDays(bundle)}
        onUploadFiles={vi.fn()}
        onConfirmLock={onConfirmLock}
      />,
    );

    // 禁止出现已砍功能入口
    expect(screen.queryByText(/往年.*DOCX|基线导入|合同额|在线补录|JSON 快照|示例数据/)).toBeNull();

    // 双入口按钮并排存在
    const quickBtn = screen.getByRole('button', { name: /快速模式/ });
    const advBtn = screen.getByRole('button', { name: /高级模式/ });
    expect(quickBtn).toBeTruthy();
    expect(advBtn).toBeTruthy();

    // 点击快速模式先弹出锁定确认提示，确认前不得触发 onConfirmLock
    fireEvent.click(quickBtn);
    expect(onConfirmLock).not.toHaveBeenCalled();
    expect(screen.getByText(/重新开始/)).toBeTruthy();

    // 取消不锁定
    fireEvent.click(screen.getByRole('button', { name: '取消' }));
    expect(onConfirmLock).not.toHaveBeenCalled();

    // 重新点击并确认锁定
    fireEvent.click(quickBtn);
    const confirmBtn = screen.getByRole('button', { name: /确认锁定|锁定并进入/ });
    fireEvent.click(confirmBtn);
    await waitFor(() => expect(onConfirmLock).toHaveBeenCalledWith('quick'));

    // 锁定后收起快速向导时绝不露出可编辑日历
    const onResume = vi.fn();
    rerender(
      <LandingCalendarUpload
        selectedYear={2026}
        isLocked={true}
        collapsedLockedQuick={true}
        lockedQuickStep={3}
        lockedSourceEmployeeName="测试员"
        lockedCoveredMonths={[1, 2]}
        onResumeQuickWizard={onResume}
        onUploadFiles={vi.fn()}
        onConfirmLock={onConfirmLock}
      />,
    );
    expect(screen.queryByRole('button', { name: /高级模式/ })).toBeNull();
    const resumeBtn = screen.getByRole('button', { name: /继续快速向导/ });
    fireEvent.click(resumeBtn);
    expect(onResume).toHaveBeenCalledTimes(1);
  });

  it('U02: QuickModeWizardModal is 5-step click-only (zero text inputs/textareas), supports 0/1/2/8 flagship bounds, and QuickResultView is strictly read-only', async () => {
    const { bundle, wb } = buildTestWorkbench([1, 2]);
    const manifest = Object.values(buildManifestEntriesByMonth(bundle)).filter(
      (x): x is SourceMonthManifestEntry => Boolean(x),
    );
    const baseSelections = createDefaultQuickPresetSelections();
    const onFinalize = vi.fn();
    const onChangeStep = vi.fn();
    const onCollapse = vi.fn();

    // 覆盖 N=0 候选不足边界（步骤 4 允许空选）
    const { container, rerender } = render(
      <QuickModeWizardModal
        isOpen={true}
        year={2026}
        sourceEmployeeName="测试员"
        step={4}
        onChangeStep={onChangeStep}
        onCollapse={onCollapse}
        lockedFiles={manifest}
        missingMonths={[3, 4, 5, 6, 7, 8, 9, 10, 11, 12]}
        selections={baseSelections}
        onChangeSelections={vi.fn()}
        categorySummaries={buildCategoryReconcileSummaries(wb.ledger)}
        totalReportedCentiDays={400}
        totalReconciledCentiDays={400}
        hoursArbitrations={[]}
        onSelectArbitrationOption={vi.fn()}
        mergeCandidates={[]}
        adoptedCandidateIds={[]}
        onToggleMergeCandidate={vi.fn()}
        flagshipCandidates={[]}
        onFinalize={onFinalize}
      />,
    );
    expect(container.querySelectorAll('input[type="text"], textarea').length).toBe(0);
    // N=0 时下一步按钮应可点击
    expect((screen.getByRole('button', { name: /下一步/ }) as HTMLButtonElement).disabled).toBe(false);

    // 覆盖 N=1 / N=2 / N=8 候选边界（min(2,N)..min(4,N)）
    const makeCand = (i: number) => ({
      projectId: `p-${i}`,
      canonicalName: `标志性项目${i}`,
      categoryId: 1 as const,
      reconciledCentiDays: (10 - i) * 100,
      activeMonths: [1, 2],
    });
    for (const n of [1, 2, 8]) {
      const cands = Array.from({ length: n }, (_, i) => makeCand(i + 1));
      const minNeed = Math.min(2, n);
      rerender(
        <QuickModeWizardModal
          isOpen={true}
          year={2026}
          sourceEmployeeName="测试员"
          step={4}
          onChangeStep={onChangeStep}
          onCollapse={onCollapse}
          lockedFiles={manifest}
          missingMonths={[3, 4, 5, 6, 7, 8, 9, 10, 11, 12]}
          selections={{ ...baseSelections, flagshipProjectIds: cands.slice(0, Math.max(0, minNeed - 1)).map((c) => c.projectId) }}
          onChangeSelections={vi.fn()}
          categorySummaries={buildCategoryReconcileSummaries(wb.ledger)}
          totalReportedCentiDays={400}
          totalReconciledCentiDays={400}
          hoursArbitrations={[]}
          onSelectArbitrationOption={vi.fn()}
          mergeCandidates={[]}
          adoptedCandidateIds={[]}
          onToggleMergeCandidate={vi.fn()}
          flagshipCandidates={cands}
          onFinalize={onFinalize}
        />,
      );
      if (minNeed > 0) {
        expect((screen.getByRole('button', { name: /下一步/ }) as HTMLButtonElement).disabled).toBe(true);
      }
      rerender(
        <QuickModeWizardModal
          isOpen={true}
          year={2026}
          sourceEmployeeName="测试员"
          step={4}
          onChangeStep={onChangeStep}
          onCollapse={onCollapse}
          lockedFiles={manifest}
          missingMonths={[3, 4, 5, 6, 7, 8, 9, 10, 11, 12]}
          selections={{ ...baseSelections, flagshipProjectIds: cands.slice(0, minNeed).map((c) => c.projectId) }}
          onChangeSelections={vi.fn()}
          categorySummaries={buildCategoryReconcileSummaries(wb.ledger)}
          totalReportedCentiDays={400}
          totalReconciledCentiDays={400}
          hoursArbitrations={[]}
          onSelectArbitrationOption={vi.fn()}
          mergeCandidates={[]}
          adoptedCandidateIds={[]}
          onToggleMergeCandidate={vi.fn()}
          flagshipCandidates={cands}
          onFinalize={onFinalize}
        />,
      );
      expect((screen.getByRole('button', { name: /下一步/ }) as HTMLButtonElement).disabled).toBe(false);
    }

    // 切换到第 5 步点选正式生成，全程零文本框
    rerender(
      <QuickModeWizardModal
        isOpen={true}
        year={2026}
        sourceEmployeeName="测试员"
        step={5}
        onChangeStep={onChangeStep}
        onCollapse={onCollapse}
        lockedFiles={manifest}
        missingMonths={[3, 4, 5, 6, 7, 8, 9, 10, 11, 12]}
        selections={{ ...baseSelections, nextYearMotto: NEXT_YEAR_MOTTOS[1] }}
        onChangeSelections={vi.fn()}
        categorySummaries={buildCategoryReconcileSummaries(wb.ledger)}
        totalReportedCentiDays={400}
        totalReconciledCentiDays={400}
        hoursArbitrations={[]}
        onSelectArbitrationOption={vi.fn()}
        mergeCandidates={[]}
        adoptedCandidateIds={[]}
        onToggleMergeCandidate={vi.fn()}
        flagshipCandidates={buildFlagshipCandidates(wb.ledger, 8)}
        onFinalize={onFinalize}
      />,
    );
    expect(container.querySelectorAll('input[type="text"], textarea').length).toBe(0);
    fireEvent.click(screen.getByRole('button', { name: /正式生成/ }));
    await waitFor(() => expect(onFinalize).toHaveBeenCalledTimes(1));

    // Esc 收起向导
    fireEvent.keyDown(window, { key: 'Escape' });
    expect(onCollapse).toHaveBeenCalled();

    // QuickResultView 只读：无高级入口、无编辑入口、无 Excel 台账
    const deck = buildSlideDeckFromDocument(wb.finalizedDocument, createDefaultPptDisplayOptions());
    const { container: resContainer } = render(
      <QuickResultView
        finalized={wb.finalizedDocument}
        slideDeck={deck}
        onDownloadDocx={vi.fn()}
        onDownloadPptx={vi.fn()}
        onDownloadAllZip={vi.fn()}
      />,
    );
    expect(resContainer.querySelectorAll('textarea').length).toBe(0);
    expect(screen.queryByText(/高级模式|Excel 台账|修订红线|JSON 快照/)).toBeNull();
    expect(screen.getByRole('button', { name: /正式清稿/ })).toBeTruthy();
    expect(screen.getByRole('button', { name: /述职报告/ })).toBeTruthy();
    expect(screen.getByRole('button', { name: /打包下载/ })).toBeTruthy();

    // 验证双件套 ZIP 仅含 2 个文件
    const bundleZip = await exportDeliverableBundleZip({ finalized: wb.finalizedDocument, slideDeck: deck });
    const parsedZip = await JSZip.loadAsync(bundleZip.zipBytes);
    const entryNames = Object.keys(parsedZip.files).filter((k) => !parsedZip.files[k].dir);
    expect(entryNames.length).toBe(2);
    expect(entryNames.some((n) => n.endsWith('.docx'))).toBe(true);
    expect(entryNames.some((n) => n.endsWith('.pptx'))).toBe(true);
  });

  it('U03/U04: Advanced 4-step workflow renders inline reset, matrix zero-vs-empty markers, persistent 440px Excel slice inspector, dirty-draft guard & PPT thumbnail nav with zero native dialogs', () => {
    const confirmSpy = vi.spyOn(window, 'confirm');
    const alertSpy = vi.spyOn(window, 'alert');
    const { bundle, wb } = buildTestWorkbench([1, 2]);
    const onRestart = vi.fn();

    // Step 2 header: 内联重新开始确认，无跨模跳转，无 native confirm
    const { unmount: uHeader } = render(
      <AdvancedPipelineHeader
        currentStep={2}
        coveredMonthCount={2}
        coveredMonths={[1, 2]}
        missingMonths={[3, 4, 5, 6, 7, 8, 9, 10, 11, 12]}
        totalAnnualCentiDays={wb.finalizedDocument.totalAnnualCentiDays}
        year={2026}
        employeeName="测试员"
        canUndo={false}
        canRedo={false}
        onSelectStep={vi.fn()}
        onUndo={vi.fn()}
        onRedo={vi.fn()}
        onRestartYear={onRestart}
      />,
    );
    expect(screen.queryByText(/快速模式/)).toBeNull();
    fireEvent.click(screen.getByRole('button', { name: /重新开始/ }));
    expect(confirmSpy).not.toHaveBeenCalled();
    fireEvent.click(screen.getByRole('button', { name: /确认清空当前年度/ }));
    expect(onRestart).toHaveBeenCalledTimes(1);
    uHeader();

    // Step 2 matrix: 无记录格显示 "—" 区分 0 天有记录，点击格表底固定下钻
    const { unmount: uMatrix } = render(
      <ProjectReconcileMatrixView
        ledger={wb.ledger}
        partitionState={wb.entityPartition}
        mergeCandidates={[]}
        arbitrations={[]}
        onAdoptCandidate={vi.fn()}
        onRejectCandidate={vi.fn()}
        onUnapplyCandidate={vi.fn()}
        onAdoptAllCandidates={vi.fn()}
        onSelectArbitrationOption={vi.fn()}
        onMergeEntities={vi.fn()}
        onUnmergeEntity={vi.fn()}
        onRenameEntity={vi.fn()}
        onChangeEntityCategory={vi.fn()}
        onProceedToWord={vi.fn()}
      />,
    );
    expect(screen.getAllByText('—').length).toBeGreaterThan(0);
    expect(screen.getByRole('button', { name: /生成 Word 初稿/ })).toBeTruthy();
    uMatrix();

    // Step 3 split view: 32x10 / 8666 dxa 网格 + 常驻右栏切片 + 脏草稿内联守卫
    const manifest = buildManifestEntriesByMonth(bundle);
    const onCommitSeg = vi.fn();
    const { container: wsContainer, unmount: uWord } = render(
      <WordFinalizeSplitView
        finalized={wb.finalizedDocument}
        sourceSpanIndex={bundle.sourceSpanIndex ?? null}
        manifestEntriesByMonth={manifest}
        onCommitSegmentText={onCommitSeg}
        onRestoreSegmentAuto={vi.fn()}
        onBackToStep2={vi.fn()}
        onExportDocx={vi.fn()}
        onConfirmFinalizePpt={vi.fn()}
      />,
    );
    const table = wsContainer.querySelector('table[data-grid-dxa="8666"]');
    expect(table).not.toBeNull();
    expect(table!.querySelectorAll('tbody > tr').length).toBe(32);
    const firstAnchor = wsContainer.querySelector('.itei-clause-anchor') as HTMLButtonElement;
    expect(firstAnchor).not.toBeNull();
    fireEvent.click(firstAnchor);
    // 常驻右栏可见
    const textarea = wsContainer.querySelector('textarea') as HTMLTextAreaElement;
    expect(textarea).not.toBeNull();
    fireEvent.change(textarea, { target: { value: '脏草稿未确认内容。' } });
    // 脏草稿内联守卫：点击导出清稿应弹出内联提示条（零弹窗）而不直接导出
    fireEvent.click(screen.getByRole('button', { name: /导出正式清稿/ }));
    expect(screen.getByText(/当前段落有未确认修改/)).toBeTruthy();
    expect(onCommitSeg).not.toHaveBeenCalled();
    // 确认修改按钮提交并清除守卫
    fireEvent.click(screen.getByRole('button', { name: '放弃修改' }));
    fireEvent.change(textarea, { target: { value: '手动修改后的测试段落内容。' } });
    // Ctrl+Enter 确认提交
    fireEvent.keyDown(textarea, { key: 'Enter', ctrlKey: true });
    expect(onCommitSeg).toHaveBeenCalledTimes(1);
    uWord();

    // Step 4 PPT view: 左缩略栏 + 右 16:9 画布 + 禁用过期导出
    const deck = buildSlideDeckFromDocument(wb.finalizedDocument, createDefaultPptDisplayOptions());
    render(
      <PptDeliverableView
        deck={deck}
        density="comprehensive"
        nextYearMotto={NEXT_YEAR_MOTTOS[0]}
        isStale={true}
        staleReason="错误：定稿已更新，请重新编译 PPT。"
        onChangeDensity={vi.fn()}
        onChangeMotto={vi.fn()}
        onBackToWord={vi.fn()}
        onExportPptx={vi.fn()}
        onExportCleanDocx={vi.fn()}
        onExportAllZip={vi.fn()}
      />,
    );
    expect(screen.getByText(/错误：/)).toBeTruthy();
    expect((screen.getByRole('button', { name: /打包双件套|打包下载|打包全部|下载 ZIP/ }) as HTMLButtonElement).disabled).toBe(true);

    expect(confirmSpy).not.toHaveBeenCalled();
    expect(alertSpy).not.toHaveBeenCalled();
  });

  it('P2-01: AppHeader stays consistent with viewer, logout, year selector, save status and 错误： prefix', () => {
    render(
      <AppHeader
        selectedYear={2026}
        onSelectYear={vi.fn()}
        viewer={{ authenticated: true, name: '测试工程师' }}
        onLogout={vi.fn()}
        saveStatus="failed"
        onRetrySave={vi.fn()}
      />,
    );
    expect(screen.getByLabelText('当前已登录账号').textContent).toBe('测试工程师');
    expect(screen.getByRole('status').textContent).toBe('错误：本地保存失败');
    expect(screen.getByRole('button', { name: '退出登录' })).toBeTruthy();
    expect(screen.getByLabelText('切换汇总年度')).toBeTruthy();
  });
});
