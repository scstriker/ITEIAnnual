import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import {
  ITEI_CATEGORIES,
  ITEICategoryId,
  PROJECT_PHASE_ORDER,
  ArbitrationItem,
  DisambiguatedCluster,
  DisambiguationResult,
  IngestionBundle,
  MonthlyFileInput,
  MonthlyReportParsed,
  RawWorkItem,
  UserMetaSupplement,
} from '../src/core/contract';
import { disambiguateProjects } from '../src/core/disambiguate';
import { ingestMonthlyFiles } from '../src/core/ingest';
import { inferProjectPhase, reconcileAnnualLedger } from '../src/core/reconcile';
import { WorkdayConservationError, assertWorkdayConservation } from '../src/core/workdays';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const FIXTURES_DIR = path.join(__dirname, 'fixtures');

// ============================================================================
// Test Helpers
// ============================================================================

const BASE_META: UserMetaSupplement = {
  year: 2026,
  employeeName: '陈实',
  department: '传感与仪器中心',
  jobTitle: '工程师',
};

function makeEmptyCategoryRecord<T>(val: T): Record<ITEICategoryId, T> {
  return { 1: val, 2: val, 3: val, 4: val, 5: val, 6: val, 7: val, 8: val };
}

function makeSpan(
  overrides: Partial<RawWorkItem> & Pick<RawWorkItem, 'spanId' | 'month' | 'categoryId' | 'cleanedText'>,
): RawWorkItem {
  const row = overrides.categoryId + 2;
  return {
    spanId: overrides.spanId,
    month: overrides.month,
    sheetName: '陈实',
    cellRef: overrides.cellRef ?? `B${row}`,
    section: overrides.section ?? 'actual',
    categoryId: overrides.categoryId,
    itemIndex: overrides.itemIndex ?? 0,
    rawText: overrides.rawText ?? overrides.cleanedText,
    cleanedText: overrides.cleanedText,
    extractedTitleHint: overrides.extractedTitleHint,
    itemizedDays: overrides.itemizedDays !== undefined ? overrides.itemizedDays : null,
    categoryCellDays: overrides.categoryCellDays ?? 0,
    isTruncatedFragment: overrides.isTruncatedFragment ?? false,
  };
}

function makeMonthlyReport(
  month: number,
  categoryActualDays: Partial<Record<ITEICategoryId, number>>,
  actualItems: RawWorkItem[],
  categoryItemizedOverride?: Partial<Record<ITEICategoryId, number | null>>,
): MonthlyReportParsed {
  const fullActual = makeEmptyCategoryRecord(0);
  for (const cat of ITEI_CATEGORIES) {
    fullActual[cat.id] = categoryActualDays[cat.id] ?? 0;
  }

  const fullItemized = makeEmptyCategoryRecord<number | null>(null);
  for (const cat of ITEI_CATEGORIES) {
    if (categoryItemizedOverride && cat.id in categoryItemizedOverride) {
      fullItemized[cat.id] = categoryItemizedOverride[cat.id] ?? null;
    } else {
      const catItems = actualItems.filter((i) => i.categoryId === cat.id && i.itemizedDays !== null);
      fullItemized[cat.id] =
        catItems.length > 0 ? catItems.reduce((acc, i) => acc + (i.itemizedDays ?? 0), 0) : null;
    }
  }

  const computedSum = Object.values(fullActual).reduce((a, b) => a + b, 0);

  return {
    month,
    yearHint: 2026,
    filename: `monthly_${String(month).padStart(2, '0')}.xlsx`,
    employeeName: '陈实',
    periodText: `2026-${month}`,
    categoryActualDays: fullActual,
    categoryItemizedSumDays: fullItemized,
    reportedTotalDays: computedSum,
    computedCategorySumDays: computedSum,
    hasFormulaOnTotal: true,
    actualItems,
    planItems: [],
    projectRows: [],
    ipRows: [],
    anomalies: [],
  };
}

function assertArithmeticInvariants(ledger: ReturnType<typeof reconcileAnnualLedger>): void {
  expect(Number.isSafeInteger(ledger.totalAnnualCentiDays)).toBe(true);
  expect(ledger.totalAnnualCentiDays!).toBeGreaterThanOrEqual(0);
  expect(ledger.allocatedCentiDaysBySpanId).toBeDefined();

  let sumReconciledCenti = 0;
  let sumPermille = 0;

  for (const catDef of ITEI_CATEGORIES) {
    const cat = ledger.categories[catDef.id];
    expect(cat).toBeDefined();
    expect(Number.isSafeInteger(cat.reconciledCentiDays)).toBe(true);
    expect(Number.isSafeInteger(cat.nonProjectAdjustmentCentiDays)).toBe(true);
    expect(cat.reconciledCentiDays!).toBeGreaterThanOrEqual(0);
    expect(cat.nonProjectAdjustmentCentiDays!).toBeGreaterThanOrEqual(0);

    const projectCentiSum = cat.projects.reduce((acc, p) => acc + p.totalCentiDays!, 0);
    expect(cat.reconciledCentiDays).toBe(projectCentiSum + cat.nonProjectAdjustmentCentiDays!);
    expect(cat.reconciledDays).toBe(cat.reconciledCentiDays! / 100);
    expect(cat.nonProjectDaysAdjustment).toBe(cat.nonProjectAdjustmentCentiDays! / 100);
    sumReconciledCenti += cat.reconciledCentiDays!;

    if (ledger.totalAnnualCentiDays === 0) {
      expect(cat.sharePermille).toBeUndefined();
    } else {
      expect(Number.isSafeInteger(cat.sharePermille)).toBe(true);
      expect(cat.sharePermille!).toBeGreaterThanOrEqual(0);
      sumPermille += cat.sharePermille!;
    }

    for (const proj of cat.projects) {
      expect(proj.categoryId).toBe(catDef.id);
      expect(Number.isSafeInteger(proj.totalCentiDays)).toBe(true);
      expect(proj.totalCentiDays!).toBeGreaterThanOrEqual(0);
      expect(proj.totalDays).toBe(proj.totalCentiDays! / 100);

      let matrixCentiSum = 0;
      for (let m = 1; m <= 12; m++) {
        const cell = proj.monthlyMatrix[m];
        expect(cell).toBeDefined();
        expect(Number.isSafeInteger(cell.allocatedCentiDays)).toBe(true);
        expect(cell.allocatedCentiDays!).toBeGreaterThanOrEqual(0);
        expect(cell.allocatedDays).toBe(cell.allocatedCentiDays! / 100);
        matrixCentiSum += cell.allocatedCentiDays!;
      }
      expect(proj.totalCentiDays).toBe(matrixCentiSum);

      const spanCentiSum = proj.allSourceSpanIds.reduce(
        (acc, sid) => acc + ledger.allocatedCentiDaysBySpanId![sid],
        0,
      );
      expect(proj.totalCentiDays).toBe(spanCentiSum);
    }
  }

  expect(ledger.totalAnnualCentiDays).toBe(sumReconciledCenti);
  expect(ledger.totalAnnualDays).toBe(ledger.totalAnnualCentiDays! / 100);
  if (ledger.totalAnnualCentiDays! > 0) {
    expect(sumPermille).toBe(1000);
  }
}

// ============================================================================
// Suite 1: Lifecycle Phase State Machine (`inferProjectPhase`)
// ============================================================================

describe('inferProjectPhase', () => {
  it('deterministically classifies all 7 ordered lifecycle phases', () => {
    expect(inferProjectPhase('参与国家重点研发计划指南编写、项目申报与立项可行性策划')).toBe('立项论证');
    expect(inferProjectPhase('开展医疗器械行业文献调研，梳理指标框架并编制实施规格书方案')).toBe('调研设计');
    expect(inferProjectPhase('搭建高质量专项管理系统原型Demo，完成爬虫与核心算法开发初样')).toBe('原型研发');
    expect(inferProjectPhase('完成系统v2版本重构与优化，推进第三轮功能扩充及模块合并集成')).toBe('系统迭代');
    expect(inferProjectPhase('组织跨课题接口联调、实验测试、数据复核与用户试用验证')).toBe('测试验证');
    expect(inferProjectPhase('完成软件结题验收、用户手册定稿交付、系统上线及科技数据汇交归档')).toBe('验收交付');
    expect(inferProjectPhase('开展平台日常维护、服务器安全巡检与数据库持续更新运维工作')).toBe('持续运维');
  });

  it('respects phase ordering and avoids false triggers from project title prefixes or spec method nouns', () => {
    expect(inferProjectPhase('传感器指南合并工具：开展需求调研与架构方案梳理')).toBe('调研设计');
    expect(inferProjectPhase('TRL/MRL评价系统：完成Demo第二轮、第三轮修改，持续优化功能')).toBe('系统迭代');
    expect(
      inferProjectPhase(
        '重点专项指南库/传感器专项指南管理软件：完成1.0.0版本整理和交付，将4份申报指南整理为三级结构，形成完整用户手册和交付说明',
      ),
    ).toBe('验收交付');
    expect(
      inferProjectPhase('医疗装备数据调研：确定数据指标227项，梳理每项指标的来源、清洗、使用和归档方法及总体方案'),
    ).toBe('调研设计');
    expect(PROJECT_PHASE_ORDER['立项论证']).toBe(1);
    expect(PROJECT_PHASE_ORDER['持续运维']).toBe(7);
  });
});

// ============================================================================
// Suite 2: Trajectory & Phase Regression Detection
// ============================================================================

describe('Phase trajectory & PHASE_REGRESSION arbitration', () => {
  it('tracks monotonic progression and tolerates 1-level oscillation without flagging regression', () => {
    const s1 = makeSpan({
      spanId: 'M01#actual.cat6.i0',
      month: 1,
      categoryId: 6,
      cleanedText: '智慧平台：开展项目可行性策划与立项申报',
      itemizedDays: 4,
      categoryCellDays: 4,
    });
    const s2 = makeSpan({
      spanId: 'M03#actual.cat6.i0',
      month: 3,
      categoryId: 6,
      cleanedText: '智慧平台：完成系统联调测试与数据验证',
      itemizedDays: 5,
      categoryCellDays: 5,
    });
    const s3 = makeSpan({
      spanId: 'M04#actual.cat6.i0',
      month: 4,
      categoryId: 6,
      cleanedText: '智慧平台：开展v2性能优化与模块重构升级',
      itemizedDays: 3,
      categoryCellDays: 3,
    });
    const s4 = makeSpan({
      spanId: 'M06#actual.cat6.i0',
      month: 6,
      categoryId: 6,
      cleanedText: '智慧平台：完成终版定稿交付与上线归档',
      itemizedDays: 6,
      categoryCellDays: 6,
    });

    const bundle: IngestionBundle = {
      year: 2026,
      employeeName: '陈实',
      coveredMonths: [1, 3, 4, 6],
      missingMonths: [2, 5, 7, 8, 9, 10, 11, 12],
      reports: [
        makeMonthlyReport(1, { 6: 4 }, [s1]),
        makeMonthlyReport(3, { 6: 5 }, [s2]),
        makeMonthlyReport(4, { 6: 3 }, [s3]),
        makeMonthlyReport(6, { 6: 6 }, [s4]),
      ],
      allAnomalies: [],
    };

    const cluster: DisambiguatedCluster = {
      projectId: 'proj_smart_platform',
      canonicalName: '智慧平台',
      aliases: ['智慧平台'],
      primaryCategoryId: 6,
      observedCategories: [6],
      childProjectIds: [],
      confidence: 0.95,
      actualSpans: [s1, s2, s3, s4],
      planBridgeSpans: [],
      mergeRationale: '同名归并',
    };

    const ledger = reconcileAnnualLedger({
      bundle,
      disambiguation: { clusters: [cluster], discardedSpanIds: [], arbitrations: [] },
      meta: BASE_META,
    });

    const proj = ledger.projects[0];
    expect(proj.startPhase).toBe('立项论证');
    expect(proj.currentPhase).toBe('验收交付');
    expect(proj.hasPhaseRegression).toBe(false);
    expect(ledger.arbitrations.filter((a) => a.kind === 'PHASE_REGRESSION')).toHaveLength(0);
    assertArithmeticInvariants(ledger);
  });

  it('detects >= 2 level phase drop (e.g., 验收交付 -> 调研设计), appends PHASE_REGRESSION, and supports monotonic_clamp', () => {
    const s1 = makeSpan({
      spanId: 'M02#actual.cat1.i0',
      month: 2,
      categoryId: 1,
      cleanedText: '22超声：完成课题结题验收与归档交付',
      itemizedDays: 5,
      categoryCellDays: 5,
    });
    const s2 = makeSpan({
      spanId: 'M08#actual.cat1.i0',
      month: 8,
      categoryId: 1,
      cleanedText: '22超声：重新开展二期文献调研与技术框架方案梳理',
      itemizedDays: 4,
      categoryCellDays: 4,
    });

    const bundle: IngestionBundle = {
      year: 2026,
      employeeName: '陈实',
      coveredMonths: [2, 8],
      missingMonths: [1, 3, 4, 5, 6, 7, 9, 10, 11, 12],
      reports: [
        makeMonthlyReport(2, { 1: 5 }, [s1]),
        makeMonthlyReport(8, { 1: 4 }, [s2]),
      ],
      allAnomalies: [],
    };

    const cluster: DisambiguatedCluster = {
      projectId: 'proj_22_us',
      canonicalName: '22超声',
      shortCode: '22超声',
      aliases: ['22超声'],
      primaryCategoryId: 1,
      observedCategories: [1],
      childProjectIds: [],
      confidence: 0.98,
      actualSpans: [s1, s2],
      planBridgeSpans: [],
      mergeRationale: '简称一致',
    };

    const ledger = reconcileAnnualLedger({
      bundle,
      disambiguation: { clusters: [cluster], discardedSpanIds: [], arbitrations: [] },
      meta: BASE_META,
    });

    const proj = ledger.projects[0];
    expect(proj.startPhase).toBe('验收交付');
    expect(proj.currentPhase).toBe('调研设计');
    expect(proj.hasPhaseRegression).toBe(true);

    const regArbs = ledger.arbitrations.filter((a) => a.kind === 'PHASE_REGRESSION');
    expect(regArbs).toHaveLength(1);
    expect(regArbs[0].projectId).toBe('proj_22_us');
    expect(regArbs[0].evidenceSpans).toContain('M02#actual.cat1.i0');
    expect(regArbs[0].evidenceSpans).toContain('M08#actual.cat1.i0');

    // Re-run with monotonic_clamp selected
    const clampedLedger = reconcileAnnualLedger({
      bundle,
      disambiguation: { clusters: [cluster], discardedSpanIds: [], arbitrations: [] },
      meta: BASE_META,
      selectedOptions: { [regArbs[0].id]: 'monotonic_clamp' },
    });
    expect(clampedLedger.projects[0].hasPhaseRegression).toBe(false);
    expect(clampedLedger.projects[0].currentPhase).toBe('验收交付');
    assertArithmeticInvariants(clampedLedger);
  });
});

// ============================================================================
// Suite 3: LATEST_WINS vs ACCUMULATE_DEDUP Metric Semantics Split
// ============================================================================

describe('Metric semantics split (LATEST_WINS vs ACCUMULATE_DEDUP)', () => {
  it('overwrites LATEST_WINS state metrics with supersededHistory while accumulating & deduplicating deliverables', () => {
    const m3 = makeSpan({
      spanId: 'M03#actual.cat6.i0',
      month: 3,
      categoryId: 6,
      cleanedText:
        'MDES产业数据系统：发布v0.5原型，梳理227项指标，覆盖 30 本期刊，累计 200 份入库，完成度 40%，申请专利1项，编制报告2份',
      itemizedDays: 6,
      categoryCellDays: 6,
    });
    const m4 = makeSpan({
      spanId: 'M04#actual.cat6.i0',
      month: 4,
      categoryId: 6,
      cleanedText:
        'MDES产业数据系统：升级至v1.0.0版本，覆盖 80 本期刊，跟进申请专利1项，新增登记软著2项，编制标准草案1项',
      itemizedDays: 7,
      categoryCellDays: 7,
    });
    const m10 = makeSpan({
      spanId: 'M10#actual.cat6.i0',
      month: 10,
      categoryId: 6,
      cleanedText:
        'MDES产业数据系统：完成v2.1.0正式版交付，扩展收敛为8类指标簇，覆盖 150 本期刊，累计 1200 份入库，进度 95%，新增申请专利2项，完成报告3份',
      itemizedDays: 9,
      categoryCellDays: 9,
    });

    const bundle: IngestionBundle = {
      year: 2026,
      employeeName: '陈实',
      coveredMonths: [3, 4, 10],
      missingMonths: [1, 2, 5, 6, 7, 8, 9, 11, 12],
      reports: [
        makeMonthlyReport(3, { 6: 6 }, [m3]),
        makeMonthlyReport(4, { 6: 7 }, [m4]),
        makeMonthlyReport(10, { 6: 9 }, [m10]),
      ],
      allAnomalies: [],
    };

    const cluster: DisambiguatedCluster = {
      projectId: 'proj_mdes',
      canonicalName: 'MDES产业数据系统',
      shortCode: 'MDES',
      aliases: ['MDES产业数据系统'],
      primaryCategoryId: 6,
      observedCategories: [6],
      childProjectIds: [],
      confidence: 0.96,
      actualSpans: [m3, m4, m10],
      planBridgeSpans: [],
      mergeRationale: 'MDES主线归并',
    };

    const ledger = reconcileAnnualLedger({
      bundle,
      disambiguation: { clusters: [cluster], discardedSpanIds: [], arbitrations: [] },
      meta: BASE_META,
    });

    const proj = ledger.projects[0];

    const versionMetric = proj.latestStateMetrics.find((m) => m.key === '版本号');
    expect(versionMetric).toBeDefined();
    expect(versionMetric!.kind).toBe('LATEST_WINS');
    expect(versionMetric!.valueText).toContain('2.1.0');
    expect(versionMetric!.month).toBe(10);
    expect(versionMetric!.supersededHistory).toHaveLength(2);
    expect(versionMetric!.supersededHistory![0].valueText).toContain('0.5');
    expect(versionMetric!.supersededHistory![1].valueText).toContain('1.0.0');

    const indicatorMetric = proj.latestStateMetrics.find((m) => m.key === '指标数量');
    expect(indicatorMetric).toBeDefined();
    expect(indicatorMetric!.valueText).toContain('8类指标簇');
    expect(indicatorMetric!.supersededHistory!.some((h) => h.valueText.includes('227'))).toBe(true);

    const journalMetric = proj.latestStateMetrics.find((m) => m.key === '覆盖期刊');
    expect(journalMetric).toBeDefined();
    expect(journalMetric!.numericValue).toBe(150);
    expect(journalMetric!.supersededHistory).toHaveLength(2);

    const ingestMetric = proj.latestStateMetrics.find((m) => m.key.includes('入库'));
    expect(ingestMetric).toBeDefined();
    expect(ingestMetric!.numericValue).toBe(1200);
    expect(ingestMetric!.supersededHistory).toHaveLength(1);

    const progressMetric = proj.latestStateMetrics.find((m) => m.unit === '%');
    expect(progressMetric).toBeDefined();
    expect(progressMetric!.numericValue).toBe(95);
    expect(progressMetric!.supersededHistory![0].valueText).toContain('40%');

    const patents = proj.accumulatedDeliverables.filter((d) => d.key.includes('专利'));
    expect(patents).toHaveLength(2);
    expect(patents.map((p) => p.numericValue)).toEqual([1, 2]);

    const softCopy = proj.accumulatedDeliverables.filter((d) => d.key.includes('软著') || d.key.includes('软件著作权'));
    expect(softCopy).toHaveLength(1);
    expect(softCopy[0].numericValue).toBe(2);

    const standards = proj.accumulatedDeliverables.filter((d) => d.key.includes('标准'));
    expect(standards).toHaveLength(1);
    expect(standards[0].numericValue).toBe(1);

    const reports = proj.accumulatedDeliverables.filter((d) => d.key.includes('报告'));
    expect(reports).toHaveLength(2);
    expect(reports.map((r) => r.numericValue)).toEqual([2, 3]);

    expect(proj.supersededMilestones).toHaveLength(2);
    expect(proj.supersededMilestones.map((s) => s.month)).toEqual([3, 4]);
    expect(proj.finalMilestoneSummary).toContain('v2.1.0');
    expect(proj.finalMilestoneSummary).toContain('8类指标簇');
    expect(proj.finalMilestoneSummary).toContain('软著');
    assertArithmeticInvariants(ledger);
  });

  it('parses Chinese numerals (八类指标簇, 三项工具的软著, 完成7个可靠性设计报告) and deduplicates named 《...》 deliverables', () => {
    const m2 = makeSpan({
      spanId: 'M02#actual.cat3.i0',
      month: 2,
      categoryId: 3,
      cleanedText: '完成7个可靠性设计报告，修改《便携式生命支持技术要求》标准草案1项，确定数据指标227项',
      itemizedDays: 5,
      categoryCellDays: 5,
    });
    const m6 = makeSpan({
      spanId: 'M06#actual.cat3.i0',
      month: 6,
      categoryId: 3,
      cleanedText: '梳理三项工具的软著申报材料，提交《便携式生命支持技术要求》标准草案1项，扩展面向八类指标簇',
      itemizedDays: 4,
      categoryCellDays: 4,
    });

    const bundle: IngestionBundle = {
      year: 2026,
      employeeName: '陈实',
      coveredMonths: [2, 6],
      missingMonths: [1, 3, 4, 5, 7, 8, 9, 10, 11, 12],
      reports: [makeMonthlyReport(2, { 3: 5 }, [m2]), makeMonthlyReport(6, { 3: 4 }, [m6])],
      allAnomalies: [],
    };

    const cluster: DisambiguatedCluster = {
      projectId: 'proj_cn_num',
      canonicalName: '医疗装备可靠性与指标专项',
      aliases: ['医疗装备可靠性与指标专项'],
      primaryCategoryId: 3,
      observedCategories: [3],
      childProjectIds: [],
      confidence: 1,
      actualSpans: [m2, m6],
      planBridgeSpans: [],
      mergeRationale: '同名',
    };

    const ledger = reconcileAnnualLedger({
      bundle,
      disambiguation: { clusters: [cluster], discardedSpanIds: [], arbitrations: [] },
      meta: BASE_META,
    });

    const proj = ledger.projects[0];
    const ind = proj.latestStateMetrics.find((m) => m.key === '指标数量')!;
    expect(ind.numericValue).toBe(8);
    expect(ind.valueText).toBe('八类指标簇');
    expect(ind.supersededHistory![0].valueText).toContain('227');

    const reports = proj.accumulatedDeliverables.filter((d) => d.key === '编制报告');
    expect(reports).toHaveLength(1);
    expect(reports[0].numericValue).toBe(7);

    const soft = proj.accumulatedDeliverables.filter((d) => d.key === '软件著作权');
    expect(soft).toHaveLength(1);
    expect(soft[0].numericValue).toBe(3);

    const stds = proj.accumulatedDeliverables.filter((d) => d.key === '标准草案');
    expect(stds).toHaveLength(1);
    assertArithmeticInvariants(ledger);
  });
});

// ============================================================================
// Suite 4: Arbitrations, Cross-Category Drift & Intra-Cell Exact Workday Conservation
// ============================================================================

describe('Arbitration option application & strict workday arithmetic conservation', () => {
  function buildComplexScenario() {
    const m5Website = makeSpan({
      spanId: 'M05#actual.cat6.i0',
      month: 5,
      categoryId: 6,
      itemIndex: 0,
      extractedTitleHint: '部门网站设计',
      cleanedText: '部门网站设计：设计树状网站内容思维导图',
      itemizedDays: 7,
      categoryCellDays: 12,
    });
    const m5Mdes = makeSpan({
      spanId: 'M05#actual.cat6.i1',
      month: 5,
      categoryId: 6,
      itemIndex: 1,
      extractedTitleHint: '医疗装备数据调研',
      cleanedText: '医疗装备数据调研：确定数据指标227项与采集方案',
      itemizedDays: 5,
      categoryCellDays: 12,
    });

    const m6MdesCat5 = makeSpan({
      spanId: 'M06#actual.cat5.i0',
      month: 6,
      categoryId: 5,
      itemIndex: 0,
      extractedTitleHint: '医疗装备行业数据调研',
      cleanedText: '医疗装备行业数据调研：梳理进出口及注册证数据原型设计',
      itemizedDays: 3,
      categoryCellDays: 4,
    });
    const m6InfoSec = makeSpan({
      spanId: 'M06#actual.cat5.i1',
      month: 6,
      categoryId: 5,
      itemIndex: 1,
      extractedTitleHint: '信息安全评价',
      cleanedText: '信息安全评价：梳理评价范围与指标框架',
      itemizedDays: 1,
      categoryCellDays: 4,
    });

    const m6Website = makeSpan({
      spanId: 'M06#actual.cat6.i0',
      month: 6,
      categoryId: 6,
      itemIndex: 0,
      extractedTitleHint: '部门网站设计',
      cleanedText: '推进部门网页思维导图优化',
      itemizedDays: 3,
      categoryCellDays: 7,
    });
    const m6MgmtProto = makeSpan({
      spanId: 'M06#actual.cat6.i1',
      month: 6,
      categoryId: 6,
      itemIndex: 1,
      extractedTitleHint: '专项管理系统原型',
      cleanedText: '完成高质量专项管理系统原型搭建',
      itemizedDays: 2,
      categoryCellDays: 7,
    });

    const m7Fragment = makeSpan({
      spanId: 'M07#actual.cat5.i0',
      month: 7,
      categoryId: 5,
      itemIndex: 0,
      cleanedText: '原子级',
      itemizedDays: null,
      categoryCellDays: 0,
      isTruncatedFragment: true,
    });

    const m7Mgmt = makeSpan({
      spanId: 'M07#actual.cat6.i0',
      month: 7,
      categoryId: 6,
      itemIndex: 0,
      extractedTitleHint: '传感器专项管理系统',
      cleanedText: '传感器专项管理系统：完善系统功能与业务流程升级',
      itemizedDays: 2,
      categoryCellDays: 5,
    });
    const m7Mdes = makeSpan({
      spanId: 'M07#actual.cat6.i1',
      month: 7,
      categoryId: 6,
      itemIndex: 1,
      extractedTitleHint: '医疗器械产业数据系统',
      cleanedText: '医疗器械产业数据系统：完成HS编码检索核查与v1.0上线交付',
      itemizedDays: 5,
      categoryCellDays: 5,
    });

    const m8Std1 = makeSpan({
      spanId: 'M08#actual.cat7.i0',
      month: 8,
      categoryId: 7,
      itemIndex: 0,
      extractedTitleHint: '国标答辩PPT',
      cleanedText: '国标答辩PPT：梳理国家标准答辩模板方案',
      itemizedDays: null,
      categoryCellDays: 10,
    });
    const m8Std2 = makeSpan({
      spanId: 'M08#actual.cat7.i1',
      month: 8,
      categoryId: 7,
      itemIndex: 1,
      extractedTitleHint: 'SWG26甘特图',
      cleanedText: 'SWG26甘特图：持续优化标准进度管理模块',
      itemizedDays: null,
      categoryCellDays: 10,
    });
    const m8Std3 = makeSpan({
      spanId: 'M08#actual.cat7.i2',
      month: 8,
      categoryId: 7,
      itemIndex: 2,
      extractedTitleHint: '生命支持标准草案',
      cleanedText: '生命支持标准草案：完成标准草案定稿归档',
      itemizedDays: null,
      categoryCellDays: 10,
    });

    const bundle: IngestionBundle = {
      year: 2026,
      employeeName: '陈实',
      coveredMonths: [5, 6, 7, 8, 9],
      missingMonths: [1, 2, 3, 4, 10, 11, 12],
      reports: [
        makeMonthlyReport(5, { 6: 12 }, [m5Website, m5Mdes]),
        makeMonthlyReport(6, { 5: 4, 6: 7 }, [m6MdesCat5, m6InfoSec, m6Website, m6MgmtProto]),
        makeMonthlyReport(7, { 5: 0, 6: 5 }, [m7Fragment, m7Mgmt, m7Mdes]),
        makeMonthlyReport(8, { 7: 10 }, [m8Std1, m8Std2, m8Std3]),
        makeMonthlyReport(9, { 8: 2 }, []),
      ],
      allAnomalies: [],
    };

    const clusters: DisambiguatedCluster[] = [
      {
        projectId: 'cluster_mdes',
        canonicalName: '医疗器械产业数据系统（MDES）',
        shortCode: 'MDES',
        aliases: ['医疗装备数据调研', '医疗装备行业数据调研', '医疗器械产业数据系统'],
        primaryCategoryId: 6,
        observedCategories: [5, 6],
        childProjectIds: [],
        confidence: 0.9,
        actualSpans: [m5Mdes, m6MdesCat5, m7Mdes],
        planBridgeSpans: [],
        mergeRationale: '跨月演进归并',
      },
      {
        projectId: 'cluster_website',
        canonicalName: '部门网站设计',
        aliases: ['部门网站设计'],
        primaryCategoryId: 6,
        observedCategories: [6],
        childProjectIds: [],
        confidence: 0.95,
        actualSpans: [m5Website, m6Website],
        planBridgeSpans: [],
        mergeRationale: '同名归并',
      },
      {
        projectId: 'cluster_mgmt',
        canonicalName: '传感器专项管理系统',
        aliases: ['专项管理系统原型', '传感器专项管理系统'],
        primaryCategoryId: 6,
        observedCategories: [6],
        childProjectIds: [],
        confidence: 0.82,
        actualSpans: [m6MgmtProto, m7Mgmt],
        planBridgeSpans: [],
        mergeRationale: '原型至正式系统归并',
      },
      {
        projectId: 'cluster_infosec',
        canonicalName: '信息安全评价',
        aliases: ['信息安全评价'],
        primaryCategoryId: 5,
        observedCategories: [5],
        childProjectIds: [],
        confidence: 0.99,
        actualSpans: [m6InfoSec],
        planBridgeSpans: [],
        mergeRationale: '单项',
      },
      {
        projectId: 'cluster_std1',
        canonicalName: '国标答辩PPT',
        aliases: ['国标答辩PPT'],
        primaryCategoryId: 7,
        observedCategories: [7],
        childProjectIds: [],
        confidence: 0.99,
        actualSpans: [m8Std1],
        planBridgeSpans: [],
        mergeRationale: '单项',
      },
      {
        projectId: 'cluster_std2',
        canonicalName: 'SWG26甘特图',
        aliases: ['SWG26甘特图'],
        primaryCategoryId: 7,
        observedCategories: [7],
        childProjectIds: [],
        confidence: 0.99,
        actualSpans: [m8Std2],
        planBridgeSpans: [],
        mergeRationale: '单项',
      },
      {
        projectId: 'cluster_std3',
        canonicalName: '生命支持标准草案',
        aliases: ['生命支持标准草案'],
        primaryCategoryId: 7,
        observedCategories: [7],
        childProjectIds: [],
        confidence: 0.99,
        actualSpans: [m8Std3],
        planBridgeSpans: [],
        mergeRationale: '单项',
      },
    ];

    const arbitrations: ArbitrationItem[] = [
      {
        id: 'arb_frag_m7',
        kind: 'FRAGMENT_DISCARD',
        title: '7月半截废片确认',
        summary: '7月B7 "(1) 原子级" 疑似未写完残片',
        confidence: 0.95,
        month: 7,
        categoryId: 5,
        evidenceSpans: ['M07#actual.cat5.i0'],
        evidenceQuotes: ['[7月 B7] (1) 原子级'],
        options: [
          { optionId: 'discard', label: '丢弃残片', description: '不计入年度项目', payload: { discard: true } },
          { optionId: 'keep', label: '保留条目', description: '作为独立项目保留', payload: { discard: false } },
        ],
        recommendedOptionId: 'discard',
        selectedOptionId: 'discard',
      },
      {
        id: 'arb_merge_mgmt',
        kind: 'ENTITY_MERGE',
        title: '专项管理系统归并确认',
        summary: '专项管理系统原型 -> 传感器专项管理系统',
        confidence: 0.82,
        projectId: 'cluster_mgmt',
        categoryId: 6,
        evidenceSpans: ['M06#actual.cat6.i1', 'M07#actual.cat6.i0'],
        evidenceQuotes: ['专项管理系统原型', '传感器专项管理系统'],
        options: [
          { optionId: 'merge', label: '合并为同一项目', description: '合并演进轨迹', payload: { merge: true } },
          { optionId: 'keep_separate', label: '拆分为独立项目', description: '保持两个独立项目', payload: { merge: false } },
        ],
        recommendedOptionId: 'merge',
        selectedOptionId: 'merge',
      },
      {
        id: 'arb_drift_mdes',
        kind: 'CATEGORY_DRIFT',
        title: 'MDES跨类别归属确认',
        summary: 'MDES在5类（政府支撑）与6类（平台运维）均有填报',
        confidence: 0.88,
        projectId: 'cluster_mdes',
        evidenceSpans: ['M05#actual.cat6.i1', 'M06#actual.cat5.i0', 'M07#actual.cat6.i1'],
        evidenceQuotes: ['5月6类-5天', '6月5类-3天', '7月6类-5天'],
        options: [
          {
            optionId: 'opt-cat6',
            label: '归入（6）实验室和平台运维',
            description: '主阵地为平台系统开发',
            payload: { targetCategoryId: 6 },
          },
          {
            optionId: 'opt-cat5',
            label: '归入（5）政府支撑',
            description: '归入政府支撑专项调研',
            payload: { targetCategoryId: 5 },
          },
        ],
        recommendedOptionId: 'opt-cat6',
        selectedOptionId: 'opt-cat6',
      },
      {
        id: 'arb_hours_m6_c6',
        kind: 'HOURS_CONFLICT',
        title: '6月6类工时冲突',
        summary: '分项和5天 vs C列小计7天',
        confidence: 0.7,
        month: 6,
        categoryId: 6,
        evidenceSpans: ['M06#actual.cat6.i0', 'M06#actual.cat6.i1'],
        evidenceQuotes: ['-3, -2 vs C8=7'],
        options: [
          { optionId: 'itemized', label: '按分项和 5 天', description: '采用B列分项和', payload: {} },
          { optionId: 'cell', label: '按C列小计 7 天', description: '采用C列账面值', payload: {} },
        ],
        recommendedOptionId: 'itemized',
        selectedOptionId: 'itemized',
      },
      {
        id: 'arb_hours_m7_c6',
        kind: 'HOURS_CONFLICT',
        title: '7月6类工时冲突',
        summary: '分项和7天 vs C列小计5天',
        confidence: 0.8,
        month: 7,
        categoryId: 6,
        evidenceSpans: ['M07#actual.cat6.i0', 'M07#actual.cat6.i1'],
        evidenceQuotes: ['-2, -5 vs C8=5'],
        options: [
          { optionId: 'itemized', label: '按分项和 7 天', description: '采用B列分项和', payload: { days: 7 } },
          { optionId: 'cell', label: '按C列小计 5 天', description: '采用C列账面值', payload: { days: 5 } },
        ],
        recommendedOptionId: 'itemized',
        selectedOptionId: 'itemized',
      },
      {
        id: 'arb_phantom_m9_c8',
        kind: 'PHANTOM_HOURS_CONFIRM',
        title: '9月8类幽灵工时确认',
        summary: '9月B10为空但C10填报2天',
        confidence: 0.6,
        month: 9,
        categoryId: 8,
        evidenceSpans: [],
        evidenceQuotes: ['[9月 C10] 2'],
        options: [
          {
            optionId: 'keep_in_category',
            label: '保留 2 天计入其他类',
            description: '作为无项目零散工时保留',
            payload: {},
          },
          { optionId: 'zero_out', label: '清零该笔工时', description: '视为误填清零', payload: {} },
        ],
        recommendedOptionId: 'keep_in_category',
        selectedOptionId: 'keep_in_category',
      },
    ];

    const disambiguation: DisambiguationResult = {
      clusters,
      discardedSpanIds: ['M07#actual.cat5.i0'],
      arbitrations,
    };

    return { bundle, disambiguation };
  }

  it('reconciles default recommended options with cross-category drift, uneven 10/3 split, and phantom hours', () => {
    const { bundle, disambiguation } = buildComplexScenario();
    const ledger = reconcileAnnualLedger({ bundle, disambiguation, meta: BASE_META });

    assertArithmeticInvariants(ledger);

    expect(ledger.totalAnnualDays).toBe(40);
    expect(ledger.categories[5].reportedDaysSum).toBe(4);
    expect(ledger.categories[5].reconciledDays).toBe(1);
    expect(ledger.categories[5].projects.map((p) => p.canonicalName)).toEqual(['信息安全评价']);

    expect(ledger.categories[6].reportedDaysSum).toBe(24);
    expect(ledger.categories[6].reconciledDays).toBe(27);
    const mdes = ledger.categories[6].projects.find((p) => p.projectId === 'cluster_mdes')!;
    expect(mdes.totalDays).toBe(13);
    expect(mdes.monthlyMatrix[6].originalCategoryId).toBe(5);

    expect(ledger.categories[7].reconciledDays).toBe(10);
    expect(ledger.categories[7].reconciledCentiDays).toBe(1000);
    const cat7Centi = ledger.categories[7].projects
      .map((p) => p.totalCentiDays!)
      .sort((a, b) => a - b);
    expect(cat7Centi).toEqual([333, 333, 334]);
    const cat7Days = ledger.categories[7].projects.map((p) => p.totalDays).sort((a, b) => a - b);
    expect(cat7Days).toEqual([3.33, 3.33, 3.34]);

    expect(ledger.categories[8].reconciledDays).toBe(2);
    expect(ledger.categories[8].nonProjectDaysAdjustment).toBe(2);
    expect(ledger.projects.some((p) => p.canonicalName.includes('原子级'))).toBe(false);
  });

  it('applies user selectedOptions overrides across ALL 5 arbitration kinds while preserving strict workday conservation', () => {
    const { bundle, disambiguation } = buildComplexScenario();

    const ledger = reconcileAnnualLedger({
      bundle,
      disambiguation,
      meta: BASE_META,
      selectedOptions: {
        arb_frag_m7: 'keep',
        arb_merge_mgmt: 'keep_separate',
        arb_drift_mdes: 'opt-cat5',
        arb_hours_m6_c6: 'cell',
        arb_hours_m7_c6: 'cell',
        arb_phantom_m9_c8: 'zero_out',
      },
    });

    assertArithmeticInvariants(ledger);

    expect(ledger.totalAnnualDays).toBe(38);
    expect(ledger.totalAnnualCentiDays).toBe(3800);
    expect(ledger.categories[5].projects.some((p) => p.canonicalName.includes('原子级'))).toBe(true);
    // M7 Cat6 chose cell=500 < itemized=700 ([200, 500]) -> Hamilton weighted down-scale [143, 357] (zero negative offset!)
    expect(ledger.allocatedCentiDaysBySpanId!['M07#actual.cat6.i0']).toBe(143);
    expect(ledger.allocatedCentiDaysBySpanId!['M07#actual.cat6.i1']).toBe(357);
    expect(ledger.categories[5].reconciledCentiDays).toBe(1257);
    expect(ledger.categories[5].reconciledDays).toBe(12.57);

    const cat6Names = ledger.categories[6].projects.map((p) => p.canonicalName);
    expect(cat6Names).toContain('专项管理系统原型');
    expect(cat6Names).toContain('传感器专项管理系统');

    // M6 Cat6 positive surplus (+200) is preserved without illegal -200 cancellation from M7 Cat6
    expect(ledger.categories[6].nonProjectAdjustmentCentiDays).toBe(200);
    expect(ledger.categories[6].nonProjectDaysAdjustment).toBe(2);
    expect(ledger.categories[6].reconciledCentiDays).toBe(1543);
    expect(ledger.categories[6].reconciledDays).toBe(15.43);

    expect(ledger.categories[8].reconciledDays).toBe(0);
    expect(ledger.categories[8].nonProjectDaysAdjustment).toBe(0);

    const returnedArbMap = Object.fromEntries(ledger.arbitrations.map((a) => [a.id, a.selectedOptionId]));
    expect(returnedArbMap.arb_frag_m7).toBe('keep');
    expect(returnedArbMap.arb_merge_mgmt).toBe('keep_separate');
    expect(returnedArbMap.arb_drift_mdes).toBe('opt-cat5');
    expect(returnedArbMap.arb_phantom_m9_c8).toBe('zero_out');
  });

  it('allocates positive residual in partially itemized cells to unmarked items evenly', () => {
    const marked = makeSpan({
      spanId: 'M04#actual.cat3.i0',
      month: 4,
      categoryId: 3,
      itemIndex: 0,
      extractedTitleHint: '项目A',
      cleanedText: '项目A：完成可靠性方案设计',
      itemizedDays: 4,
      categoryCellDays: 9,
    });
    const unmarked1 = makeSpan({
      spanId: 'M04#actual.cat3.i1',
      month: 4,
      categoryId: 3,
      itemIndex: 1,
      extractedTitleHint: '项目B',
      cleanedText: '项目B：推进原型搭建',
      itemizedDays: null,
      categoryCellDays: 9,
    });
    const unmarked2 = makeSpan({
      spanId: 'M04#actual.cat3.i2',
      month: 4,
      categoryId: 3,
      itemIndex: 2,
      extractedTitleHint: '项目C',
      cleanedText: '项目C：开展联调测试',
      itemizedDays: null,
      categoryCellDays: 9,
    });

    const bundle: IngestionBundle = {
      year: 2026,
      employeeName: '陈实',
      coveredMonths: [4],
      missingMonths: [1, 2, 3, 5, 6, 7, 8, 9, 10, 11, 12],
      reports: [makeMonthlyReport(4, { 3: 9 }, [marked, unmarked1, unmarked2])],
      allAnomalies: [],
    };

    const clusters: DisambiguatedCluster[] = [marked, unmarked1, unmarked2].map((s, idx) => ({
      projectId: `p_${idx}`,
      canonicalName: s.extractedTitleHint!,
      aliases: [s.extractedTitleHint!],
      primaryCategoryId: 3,
      observedCategories: [3],
      childProjectIds: [],
      confidence: 1,
      actualSpans: [s],
      planBridgeSpans: [],
      mergeRationale: '独立项目',
    }));

    const ledger = reconcileAnnualLedger({
      bundle,
      disambiguation: { clusters, discardedSpanIds: [], arbitrations: [] },
      meta: BASE_META,
    });

    assertArithmeticInvariants(ledger);
    expect(ledger.totalAnnualDays).toBe(9);
    expect(ledger.categories[3].nonProjectDaysAdjustment).toBe(0);
    const byName = Object.fromEntries(ledger.categories[3].projects.map((p) => [p.canonicalName, p.totalDays]));
    expect(byName['项目A']).toBe(4);
    expect(byName['项目B']).toBe(2.5);
    expect(byName['项目C']).toBe(2.5);
  });

  it('H03: distributes 1/4, 1/15, 10/3, and 0.01/3 in exact CentiDays and remains invariant across cluster merges and splits', () => {
    const makeCellItems = (month: number, catId: ITEICategoryId, cellDays: number, count: number) =>
      Array.from({ length: count }, (_, idx) =>
        makeSpan({
          spanId: `M${String(month).padStart(2, '0')}#actual.cat${catId}.i${idx}`,
          month,
          categoryId: catId,
          itemIndex: idx,
          extractedTitleHint: `事项_${month}_${catId}_${idx}`,
          cleanedText: `事项_${month}_${catId}_${idx}：推进工作`,
          itemizedDays: null,
          categoryCellDays: cellDays,
        }),
      );

    const spans1Div4 = makeCellItems(1, 1, 1, 4);
    const spans1Div15 = makeCellItems(2, 2, 1, 15);
    const spans10Div3 = makeCellItems(3, 3, 10, 3);
    const spans001Div3 = makeCellItems(4, 4, 0.01, 3);
    const allSpans = [...spans1Div4, ...spans1Div15, ...spans10Div3, ...spans001Div3];

    const bundle: IngestionBundle = {
      year: 2026,
      employeeName: '陈实',
      coveredMonths: [1, 2, 3, 4],
      missingMonths: [5, 6, 7, 8, 9, 10, 11, 12],
      reports: [
        makeMonthlyReport(1, { 1: 1 }, spans1Div4),
        makeMonthlyReport(2, { 2: 1 }, spans1Div15),
        makeMonthlyReport(3, { 3: 10 }, spans10Div3),
        makeMonthlyReport(4, { 4: 0.01 }, spans001Div3),
      ],
      allAnomalies: [],
    };

    // Split state: every span is its own cluster (reversed cluster order to test order invariance!)
    const splitClusters: DisambiguatedCluster[] = [...allSpans].reverse().map((s) => ({
      projectId: `p_${s.spanId}`,
      canonicalName: s.extractedTitleHint!,
      aliases: [s.extractedTitleHint!],
      primaryCategoryId: s.categoryId,
      observedCategories: [s.categoryId],
      childProjectIds: [],
      confidence: 1,
      actualSpans: [s],
      planBridgeSpans: [],
      mergeRationale: '独立条目',
    }));

    const splitLedger = reconcileAnnualLedger({
      bundle,
      disambiguation: { clusters: splitClusters, discardedSpanIds: [], arbitrations: [] },
      meta: BASE_META,
    });
    assertArithmeticInvariants(splitLedger);

    expect(spans1Div4.map((s) => splitLedger.allocatedCentiDaysBySpanId![s.spanId])).toEqual([
      25, 25, 25, 25,
    ]);
    expect(spans1Div15.map((s) => splitLedger.allocatedCentiDaysBySpanId![s.spanId])).toEqual([
      7, 7, 7, 7, 7, 7, 7, 7, 7, 7, 6, 6, 6, 6, 6,
    ]);
    expect(spans10Div3.map((s) => splitLedger.allocatedCentiDaysBySpanId![s.spanId])).toEqual([
      334, 333, 333,
    ]);
    expect(spans001Div3.map((s) => splitLedger.allocatedCentiDaysBySpanId![s.spanId])).toEqual([
      1, 0, 0,
    ]);
    expect(splitLedger.totalAnnualCentiDays).toBe(1201);
    expect(splitLedger.totalAnnualDays).toBe(12.01);

    // Merged state: merge several cross-month and same-cell spans together in arbitrary order
    const mergedClusterA: DisambiguatedCluster = {
      projectId: 'merged_a',
      canonicalName: '合并课题A',
      aliases: ['合并课题A'],
      primaryCategoryId: 3,
      observedCategories: [2, 3, 4],
      childProjectIds: [],
      confidence: 1,
      actualSpans: [spans10Div3[2], spans1Div15[14], spans001Div3[1], spans10Div3[0]],
      planBridgeSpans: [],
      mergeRationale: '人工合并',
    };
    const claimedInA = new Set(mergedClusterA.actualSpans.map((s) => s.spanId));
    const remainingClusters = splitClusters.filter((c) => !claimedInA.has(c.actualSpans[0].spanId));

    const mergedLedger = reconcileAnnualLedger({
      bundle,
      disambiguation: {
        clusters: [mergedClusterA, ...remainingClusters],
        discardedSpanIds: [],
        arbitrations: [],
      },
      meta: BASE_META,
    });
    assertArithmeticInvariants(mergedLedger);

    // Every single spanId retains the EXACT same CentiDays allocation before and after merge!
    expect(mergedLedger.allocatedCentiDaysBySpanId).toEqual(splitLedger.allocatedCentiDaysBySpanId);
    expect(mergedLedger.totalAnnualCentiDays).toBe(1201);
  });

  it('H02: preserves 1.25 single cell, triggers integer !== HOURS_CONFLICT on 2.01 vs 2 and 1.01 vs 1 defaulting to higher, and ignores discarded fragment marks', () => {
    // Case 1: 1.25 days single cell (no conflict)
    const s125 = makeSpan({
      spanId: 'M01#actual.cat1.i0',
      month: 1,
      categoryId: 1,
      cleanedText: '精密传感器测试：完成1.25天基线验证',
      itemizedDays: 1.25,
      categoryCellDays: 1.25,
    });
    const ledger125 = reconcileAnnualLedger({
      bundle: {
        year: 2026,
        employeeName: '陈实',
        coveredMonths: [1],
        missingMonths: [2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12],
        reports: [makeMonthlyReport(1, { 1: 1.25 }, [s125])],
        allAnomalies: [],
      },
      disambiguation: {
        clusters: [
          {
            projectId: 'p_125',
            canonicalName: '精密传感器测试',
            aliases: ['精密传感器测试'],
            primaryCategoryId: 1,
            observedCategories: [1],
            childProjectIds: [],
            confidence: 1,
            actualSpans: [s125],
            planBridgeSpans: [],
            mergeRationale: '单项',
          },
        ],
        discardedSpanIds: [],
        arbitrations: [],
      },
      meta: BASE_META,
    });
    assertArithmeticInvariants(ledger125);
    expect(ledger125.projects[0].monthlyMatrix[1].allocatedCentiDays).toBe(125);
    expect(ledger125.projects[0].monthlyMatrix[1].allocatedDays).toBe(1.25);
    expect(ledger125.categories[1].reconciledCentiDays).toBe(125);
    expect(ledger125.categories[1].reconciledDays).toBe(1.25);
    expect(ledger125.totalAnnualCentiDays).toBe(125);
    expect(ledger125.totalAnnualDays).toBe(1.25);
    expect(ledger125.arbitrations.filter((a) => a.kind === 'HOURS_CONFLICT')).toHaveLength(0);

    // Case 2 & 3: itemized 2.01 vs cell 2 (month 2 cat 1) AND itemized 1.01 vs cell 1 (month 3 cat 2)
    // Even with empty input arbitrations (simulating legacy 0.01 float tolerance miss), integer !== MUST trigger HOURS_CONFLICT!
    const s201 = makeSpan({
      spanId: 'M02#actual.cat1.i0',
      month: 2,
      categoryId: 1,
      cleanedText: '高精度标定课题：完成标定实验',
      itemizedDays: 2.01,
      categoryCellDays: 2,
    });
    const s101 = makeSpan({
      spanId: 'M03#actual.cat2.i0',
      month: 3,
      categoryId: 2,
      cleanedText: '指南申报论证：编制技术路线',
      itemizedDays: 1.01,
      categoryCellDays: 1,
    });

    const bundle201 = {
      year: 2026,
      employeeName: '陈实',
      coveredMonths: [2, 3],
      missingMonths: [1, 4, 5, 6, 7, 8, 9, 10, 11, 12],
      reports: [
        makeMonthlyReport(2, { 1: 2 }, [s201]),
        makeMonthlyReport(3, { 2: 1 }, [s101]),
      ],
      allAnomalies: [],
    };
    const disamb201: DisambiguationResult = {
      clusters: [
        {
          projectId: 'p_201',
          canonicalName: '高精度标定课题',
          aliases: ['高精度标定课题'],
          primaryCategoryId: 1,
          observedCategories: [1],
          childProjectIds: [],
          confidence: 1,
          actualSpans: [s201],
          planBridgeSpans: [],
          mergeRationale: '单项',
        },
        {
          projectId: 'p_101',
          canonicalName: '指南申报论证',
          aliases: ['指南申报论证'],
          primaryCategoryId: 2,
          observedCategories: [2],
          childProjectIds: [],
          confidence: 1,
          actualSpans: [s101],
          planBridgeSpans: [],
          mergeRationale: '单项',
        },
      ],
      discardedSpanIds: [],
      arbitrations: [],
    };

    const ledgerConflict = reconcileAnnualLedger({
      bundle: bundle201,
      disambiguation: disamb201,
      meta: BASE_META,
    });
    assertArithmeticInvariants(ledgerConflict);

    const hoursArbs = ledgerConflict.arbitrations.filter((a) => a.kind === 'HOURS_CONFLICT');
    expect(hoursArbs).toHaveLength(2);
    expect(hoursArbs.map((a) => a.id)).toEqual(['arb-hours-m02-cat1', 'arb-hours-m03-cat2']);
    expect(hoursArbs[0].recommendedOptionId).toBe('itemized');
    expect(hoursArbs[1].recommendedOptionId).toBe('itemized');
    expect(ledgerConflict.categories[1].reconciledCentiDays).toBe(201);
    expect(ledgerConflict.categories[1].reconciledDays).toBe(2.01);
    expect(ledgerConflict.categories[2].reconciledCentiDays).toBe(101);
    expect(ledgerConflict.categories[2].reconciledDays).toBe(1.01);
    expect(ledgerConflict.totalAnnualCentiDays).toBe(302);
    expect(ledgerConflict.totalAnnualDays).toBe(3.02);

    // User selects lower book option ('cell') on both synthesized arbitrations
    const ledgerBookChosen = reconcileAnnualLedger({
      bundle: bundle201,
      disambiguation: disamb201,
      meta: BASE_META,
      selectedOptions: {
        'arb-hours-m02-cat1': 'cell',
        'arb-hours-m03-cat2': 'cell',
      },
    });
    assertArithmeticInvariants(ledgerBookChosen);
    expect(ledgerBookChosen.categories[1].reconciledCentiDays).toBe(200);
    expect(ledgerBookChosen.categories[2].reconciledCentiDays).toBe(100);
    expect(ledgerBookChosen.totalAnnualCentiDays).toBe(300);

    // Case 4: Retained items determined BEFORE itemized sum (§4.2 L186 & L190: missing mark is never an option!)
    const unmarkedRetained = makeSpan({
      spanId: 'M04#actual.cat3.i0',
      month: 4,
      categoryId: 3,
      itemIndex: 0,
      cleanedText: '常规技术服务：完成现场技术支持',
      itemizedDays: null,
      categoryCellDays: 3,
    });
    const discardedMarkedFrag = makeSpan({
      spanId: 'M04#actual.cat3.i1',
      month: 4,
      categoryId: 3,
      itemIndex: 1,
      cleanedText: '半截',
      itemizedDays: 1,
      categoryCellDays: 3,
      isTruncatedFragment: true,
    });

    const ledgerNoStaleMark = reconcileAnnualLedger({
      bundle: {
        year: 2026,
        employeeName: '陈实',
        coveredMonths: [4],
        missingMonths: [1, 2, 3, 5, 6, 7, 8, 9, 10, 11, 12],
        reports: [makeMonthlyReport(4, { 3: 3 }, [unmarkedRetained, discardedMarkedFrag])],
        allAnomalies: [],
      },
      disambiguation: {
        clusters: [
          {
            projectId: 'p_retained',
            canonicalName: '常规技术服务',
            aliases: ['常规技术服务'],
            primaryCategoryId: 3,
            observedCategories: [3],
            childProjectIds: [],
            confidence: 1,
            actualSpans: [unmarkedRetained],
            planBridgeSpans: [],
            mergeRationale: '单项',
          },
        ],
        discardedSpanIds: ['M04#actual.cat3.i1'],
        arbitrations: [
          {
            id: 'arb-hours-m04-cat3',
            kind: 'HOURS_CONFLICT',
            title: '陈旧分项冲突',
            summary: '残片丢弃前生成的工时冲突',
            confidence: 0.8,
            month: 4,
            categoryId: 3,
            evidenceSpans: ['M04#actual.cat3.i0', 'M04#actual.cat3.i1'],
            evidenceQuotes: [],
            options: [
              { optionId: 'itemized', label: '按分项 1 天', description: '', payload: { mode: 'itemized', days: 1 } },
              { optionId: 'cell', label: '按小计 3 天', description: '', payload: { mode: 'cell', days: 3 } },
            ],
            recommendedOptionId: 'cell',
            selectedOptionId: 'itemized',
          },
        ],
      },
      meta: BASE_META,
    });
    assertArithmeticInvariants(ledgerNoStaleMark);
    // Because the only marked item was discarded, activeMarkedSumCentiDays === null -> cell must use book 300, NOT stale 100!
    expect(ledgerNoStaleMark.totalAnnualCentiDays).toBe(300);
    expect(ledgerNoStaleMark.allocatedCentiDaysBySpanId!['M04#actual.cat3.i0']).toBe(300);
  });

  it('H04: proportionally down-scales [2, 3, 5, 2] to book 5 days (500 units) without negative offset, surviving cross-category merge, split, and undo/redo', () => {
    const m4Surplus = makeSpan({
      spanId: 'M04#actual.cat6.i0',
      month: 4,
      categoryId: 6,
      itemIndex: 0,
      extractedTitleHint: '机房巡检',
      cleanedText: '机房巡检：例行安全检查',
      itemizedDays: 1,
      categoryCellDays: 2.5,
    });
    const m5Cat1Anchor = makeSpan({
      spanId: 'M05#actual.cat1.i0',
      month: 5,
      categoryId: 1,
      itemIndex: 0,
      extractedTitleHint: '23球管可靠性',
      cleanedText: '23球管可靠性：开展加速寿命建模研究',
      itemizedDays: 3,
      categoryCellDays: 3,
    });

    const weightsDays = [2, 3, 5, 2];
    const m6Spans = weightsDays.map((d, idx) =>
      makeSpan({
        spanId: `M06#actual.cat6.i${idx}`,
        month: 6,
        categoryId: 6,
        itemIndex: idx,
        extractedTitleHint: `平台子任务_${idx + 1}`,
        cleanedText: `平台子任务_${idx + 1}：推进模块开发`,
        itemizedDays: d,
        categoryCellDays: 5,
      }),
    );

    const bundle: IngestionBundle = {
      year: 2026,
      employeeName: '陈实',
      coveredMonths: [4, 5, 6],
      missingMonths: [1, 2, 3, 7, 8, 9, 10, 11, 12],
      reports: [
        makeMonthlyReport(4, { 6: 2.5 }, [m4Surplus]),
        makeMonthlyReport(5, { 1: 3 }, [m5Cat1Anchor]),
        makeMonthlyReport(6, { 6: 5 }, m6Spans),
      ],
      allAnomalies: [],
    };

    const initialClusters: DisambiguatedCluster[] = [
      {
        projectId: 'p_m4_surplus',
        canonicalName: '机房巡检',
        aliases: ['机房巡检'],
        primaryCategoryId: 6,
        observedCategories: [6],
        childProjectIds: [],
        confidence: 1,
        actualSpans: [m4Surplus],
        planBridgeSpans: [],
        mergeRationale: '单项',
      },
      {
        projectId: 'p_cat1_anchor',
        canonicalName: '23球管可靠性',
        aliases: ['23球管可靠性'],
        primaryCategoryId: 1,
        observedCategories: [1],
        childProjectIds: [],
        confidence: 1,
        actualSpans: [m5Cat1Anchor],
        planBridgeSpans: [],
        mergeRationale: '单项',
      },
      ...m6Spans.map((s, idx) => ({
        projectId: `p_m6_${idx}`,
        canonicalName: s.extractedTitleHint!,
        aliases: [s.extractedTitleHint!],
        primaryCategoryId: 6 as ITEICategoryId,
        observedCategories: [6 as ITEICategoryId],
        childProjectIds: [],
        confidence: 1,
        actualSpans: [s],
        planBridgeSpans: [],
        mergeRationale: '单项',
      })),
    ];

    const selectedLowBook = {
      'arb-hours-m04-cat6': 'cell', // 250 > 100 -> +150 adjustment in Cat 6
      'arb-hours-m06-cat6': 'cell', // 500 < 1200 ([200,300,500,200]) -> [83, 125, 209, 83], 0 adjustment
    };

    // Step 1 (Initial): active selection of book 5 days (500 units)
    const state1Initial = reconcileAnnualLedger({
      bundle,
      disambiguation: { clusters: initialClusters, discardedSpanIds: [], arbitrations: [] },
      meta: BASE_META,
      selectedOptions: selectedLowBook,
    });
    assertArithmeticInvariants(state1Initial);
    expect(m6Spans.map((s) => state1Initial.allocatedCentiDaysBySpanId![s.spanId])).toEqual([
      83, 125, 209, 83,
    ]);
    expect(
      m6Spans.reduce((acc, s) => acc + state1Initial.allocatedCentiDaysBySpanId![s.spanId], 0),
    ).toBe(500);
    // Cat 6 has +150 from M04 surplus, and 0 negative offset from M06!
    expect(state1Initial.categories[6].nonProjectAdjustmentCentiDays).toBe(150);
    expect(state1Initial.categories[6].reconciledCentiDays).toBe(100 + 500 + 150);
    expect(state1Initial.categories[1].reconciledCentiDays).toBe(300);
    expect(state1Initial.totalAnnualCentiDays).toBe(1050);

    // Step 2 (Cross-category merge): merge m6Spans[2] (209 units, Cat 6) into Cat 1 project
    const mergedClusters: DisambiguatedCluster[] = [
      initialClusters[0],
      {
        ...initialClusters[1],
        observedCategories: [1, 6],
        actualSpans: [m5Cat1Anchor, m6Spans[2]],
      },
      initialClusters[2],
      initialClusters[3],
      initialClusters[5],
    ];
    const state2Merged = reconcileAnnualLedger({
      bundle,
      disambiguation: { clusters: mergedClusters, discardedSpanIds: [], arbitrations: [] },
      meta: BASE_META,
      selectedOptions: selectedLowBook,
    });
    assertArithmeticInvariants(state2Merged);
    // Source-cell allocations MUST NOT change upon cross-category merge!
    expect(state2Merged.allocatedCentiDaysBySpanId).toEqual(
      state1Initial.allocatedCentiDaysBySpanId,
    );
    // Only the span allocation (209) moved to Cat 1; M04's +150 adjustment remained in Cat 6!
    expect(state2Merged.categories[1].reconciledCentiDays).toBe(300 + 209);
    expect(state2Merged.categories[6].nonProjectAdjustmentCentiDays).toBe(150);
    expect(state2Merged.categories[6].reconciledCentiDays).toBe(100 + 83 + 125 + 83 + 150);
    expect(state2Merged.totalAnnualCentiDays).toBe(1050);

    // Step 3 (One-click split): split merged entity back into per-span atomic entities
    const splitBackClusters: DisambiguatedCluster[] = initialClusters.map((c) => ({
      ...c,
      actualSpans: [...c.actualSpans],
    }));
    const state3Split = reconcileAnnualLedger({
      bundle,
      disambiguation: { clusters: splitBackClusters, discardedSpanIds: [], arbitrations: [] },
      meta: BASE_META,
      selectedOptions: selectedLowBook,
    });
    assertArithmeticInvariants(state3Split);
    expect(state3Split.allocatedCentiDaysBySpanId).toEqual(
      state1Initial.allocatedCentiDaysBySpanId,
    );
    expect(state3Split.categories[1].reconciledCentiDays).toBe(300);
    expect(state3Split.categories[6].reconciledCentiDays).toBe(750);

    // Step 4 (Undo -> back to Step 2 merged; Redo -> back to Step 3 split)
    const historyStack = [
      { clusters: initialClusters, selected: selectedLowBook },
      { clusters: mergedClusters, selected: selectedLowBook },
      { clusters: splitBackClusters, selected: selectedLowBook },
    ];
    const undoToMerged = reconcileAnnualLedger({
      bundle,
      disambiguation: {
        clusters: historyStack[1].clusters,
        discardedSpanIds: [],
        arbitrations: [],
      },
      meta: BASE_META,
      selectedOptions: historyStack[1].selected,
    });
    assertArithmeticInvariants(undoToMerged);
    expect(undoToMerged.categories[1].reconciledCentiDays).toBe(509);
    expect(undoToMerged.categories[6].reconciledCentiDays).toBe(541);

    const redoToSplit = reconcileAnnualLedger({
      bundle,
      disambiguation: {
        clusters: historyStack[2].clusters,
        discardedSpanIds: [],
        arbitrations: [],
      },
      meta: BASE_META,
      selectedOptions: historyStack[2].selected,
    });
    assertArithmeticInvariants(redoToSplit);
    expect(redoToSplit.categories[1].reconciledCentiDays).toBe(300);
    expect(redoToSplit.categories[6].reconciledCentiDays).toBe(750);
    expect(redoToSplit.totalAnnualCentiDays).toBe(1050);
  });

  it('H05: handles partial marks, all-marked positive surplus, zero hours, phantom zero-out, and rejects illegal partitions with exact source locators', () => {
    // 1. Valid multi-case bundle:
    // - M01 Cat 1: partial marks (item0=2.5d, item1=unmarked, item2=unmarked, cell=4d -> [250, 75, 75], adj=0)
    // - M02 Cat 2: all marked with surplus (item0=1.5d, item1=2d, cell=5d -> [150, 200], adj=150)
    // - M03 Cat 3: zero-hour text items (item0=0d, item1=unmarked, cell=0d -> [0, 0], adj=0, spans retained!)
    // - M04 Cat 8: phantom hours (no text, cell=3.25d -> default adj=325; zero_out -> adj=0)
    const m1Marked = makeSpan({
      spanId: 'M01#actual.cat1.i0',
      month: 1,
      categoryId: 1,
      itemIndex: 0,
      cleanedText: '部分标记A',
      itemizedDays: 2.5,
      categoryCellDays: 4,
    });
    const m1Unmarked1 = makeSpan({
      spanId: 'M01#actual.cat1.i1',
      month: 1,
      categoryId: 1,
      itemIndex: 1,
      cleanedText: '部分标记B',
      itemizedDays: null,
      categoryCellDays: 4,
    });
    const m1Unmarked2 = makeSpan({
      spanId: 'M01#actual.cat1.i2',
      month: 1,
      categoryId: 1,
      itemIndex: 2,
      cleanedText: '部分标记C',
      itemizedDays: null,
      categoryCellDays: 4,
    });

    const m2AllMarked1 = makeSpan({
      spanId: 'M02#actual.cat2.i0',
      month: 2,
      categoryId: 2,
      itemIndex: 0,
      cleanedText: '全标余量A',
      itemizedDays: 1.5,
      categoryCellDays: 5,
    });
    const m2AllMarked2 = makeSpan({
      spanId: 'M02#actual.cat2.i1',
      month: 2,
      categoryId: 2,
      itemIndex: 1,
      cleanedText: '全标余量B',
      itemizedDays: 2,
      categoryCellDays: 5,
    });

    const m3Zero1 = makeSpan({
      spanId: 'M03#actual.cat3.i0',
      month: 3,
      categoryId: 3,
      itemIndex: 0,
      cleanedText: '零工时记录A',
      itemizedDays: 0,
      categoryCellDays: 0,
    });
    const m3Zero2 = makeSpan({
      spanId: 'M03#actual.cat3.i1',
      month: 3,
      categoryId: 3,
      itemIndex: 1,
      cleanedText: '零工时记录B',
      itemizedDays: null,
      categoryCellDays: 0,
    });
    const m3Plan = makeSpan({
      spanId: 'M03#plan.cat3.i0',
      month: 3,
      categoryId: 3,
      section: 'plan',
      cellRef: 'B15',
      itemIndex: 0,
      cleanedText: '下月横向推进计划',
      itemizedDays: 3,
      categoryCellDays: 3,
    });

    const rep3 = makeMonthlyReport(3, { 3: 0 }, [m3Zero1, m3Zero2]);
    rep3.planItems = [m3Plan];

    const validSpans = [
      m1Marked,
      m1Unmarked1,
      m1Unmarked2,
      m2AllMarked1,
      m2AllMarked2,
      m3Zero1,
      m3Zero2,
    ];
    const bundle: IngestionBundle = {
      year: 2026,
      employeeName: '陈实',
      coveredMonths: [1, 2, 3, 4],
      missingMonths: [5, 6, 7, 8, 9, 10, 11, 12],
      reports: [
        makeMonthlyReport(1, { 1: 4 }, [m1Marked, m1Unmarked1, m1Unmarked2]),
        makeMonthlyReport(2, { 2: 5 }, [m2AllMarked1, m2AllMarked2]),
        rep3,
        makeMonthlyReport(4, { 8: 3.25 }, []),
      ],
      allAnomalies: [],
    };

    const mkClusters = (spans: RawWorkItem[]): DisambiguatedCluster[] =>
      spans.map((s) => ({
        projectId: `proj_${s.spanId}`,
        canonicalName: s.cleanedText,
        aliases: [s.cleanedText],
        primaryCategoryId: s.categoryId,
        observedCategories: [s.categoryId],
        childProjectIds: [],
        confidence: 1,
        actualSpans: [s],
        planBridgeSpans: [],
        mergeRationale: '独立项',
      }));

    // Run with phantom zero_out selected on dynamically synthesized arb-phantom-m04-cat8
    const ledgerZeroPhantom = reconcileAnnualLedger({
      bundle,
      disambiguation: { clusters: mkClusters(validSpans), discardedSpanIds: [], arbitrations: [] },
      meta: BASE_META,
      selectedOptions: {
        'arb-phantom-m04-cat8': 'zero_out',
      },
    });
    assertArithmeticInvariants(ledgerZeroPhantom);

    expect(ledgerZeroPhantom.allocatedCentiDaysBySpanId!['M01#actual.cat1.i0']).toBe(250);
    expect(ledgerZeroPhantom.allocatedCentiDaysBySpanId!['M01#actual.cat1.i1']).toBe(75);
    expect(ledgerZeroPhantom.allocatedCentiDaysBySpanId!['M01#actual.cat1.i2']).toBe(75);
    expect(ledgerZeroPhantom.categories[1].nonProjectAdjustmentCentiDays).toBe(0);

    expect(ledgerZeroPhantom.allocatedCentiDaysBySpanId!['M02#actual.cat2.i0']).toBe(150);
    expect(ledgerZeroPhantom.allocatedCentiDaysBySpanId!['M02#actual.cat2.i1']).toBe(200);
    expect(ledgerZeroPhantom.categories[2].nonProjectAdjustmentCentiDays).toBe(150);
    expect(ledgerZeroPhantom.categories[2].reconciledCentiDays).toBe(500);

    // Zero-hour spans are retained with 0 CentiDays (never lost!)
    expect(ledgerZeroPhantom.allocatedCentiDaysBySpanId!['M03#actual.cat3.i0']).toBe(0);
    expect(ledgerZeroPhantom.allocatedCentiDaysBySpanId!['M03#actual.cat3.i1']).toBe(0);
    expect(ledgerZeroPhantom.categories[3].projects).toHaveLength(2);

    // Phantom zeroed out
    expect(ledgerZeroPhantom.categories[8].nonProjectAdjustmentCentiDays).toBe(0);
    expect(ledgerZeroPhantom.categories[8].reconciledCentiDays).toBe(0);
    expect(ledgerZeroPhantom.totalAnnualCentiDays).toBe(900);

    // Pure zero-hours annual ledger -> sharePermille is undefined on all 8 categories
    const zeroOnlyBundle: IngestionBundle = {
      year: 2026,
      employeeName: '陈实',
      coveredMonths: [3],
      missingMonths: [1, 2, 4, 5, 6, 7, 8, 9, 10, 11, 12],
      reports: [rep3],
      allAnomalies: [],
    };
    const zeroLedger = reconcileAnnualLedger({
      bundle: zeroOnlyBundle,
      disambiguation: {
        clusters: mkClusters([m3Zero1, m3Zero2]),
        discardedSpanIds: [],
        arbitrations: [],
      },
      meta: BASE_META,
    });
    assertArithmeticInvariants(zeroLedger);
    expect(zeroLedger.totalAnnualCentiDays).toBe(0);
    for (const c of ITEI_CATEGORIES) {
      expect(zeroLedger.categories[c.id].sharePermille).toBeUndefined();
    }

    // 2. Illegal partition rejections:
    // 2a. Duplicate spanId across clusters
    const dupClusters = mkClusters(validSpans);
    dupClusters[1] = {
      ...dupClusters[1],
      actualSpans: [m1Unmarked1, m1Marked],
    };
    expect(() =>
      reconcileAnnualLedger({
        bundle,
        disambiguation: { clusters: dupClusters, discardedSpanIds: [], arbitrations: [] },
        meta: BASE_META,
      }),
    ).toThrow(WorkdayConservationError);
    try {
      reconcileAnnualLedger({
        bundle,
        disambiguation: { clusters: dupClusters, discardedSpanIds: [], arbitrations: [] },
        meta: BASE_META,
      });
    } catch (err) {
      const wErr = err as WorkdayConservationError;
      expect(wErr.layer).toBe(1);
      expect(wErr.locator.spanId).toBe('M01#actual.cat1.i0');
      expect(wErr.message.startsWith('错误：')).toBe(true);
    }

    // 2b. Missing retained actualSpan (m3Zero2 omitted without being in discardedSpanIds)
    const missingClusters = mkClusters(validSpans.filter((s) => s.spanId !== 'M03#actual.cat3.i1'));
    try {
      reconcileAnnualLedger({
        bundle,
        disambiguation: { clusters: missingClusters, discardedSpanIds: [], arbitrations: [] },
        meta: BASE_META,
      });
      expect.unreachable('should reject missing retained actualSpan');
    } catch (err) {
      const wErr = err as WorkdayConservationError;
      expect(wErr).toBeInstanceOf(WorkdayConservationError);
      expect(wErr.layer).toBe(1);
      expect(wErr.locator.spanId).toBe('M03#actual.cat3.i1');
    }

    // 2c. Leaked plan span inside actualSpans
    const planLeakedClusters = mkClusters(validSpans);
    planLeakedClusters[5] = {
      ...planLeakedClusters[5],
      actualSpans: [m3Zero1, m3Plan],
    };
    try {
      reconcileAnnualLedger({
        bundle,
        disambiguation: { clusters: planLeakedClusters, discardedSpanIds: [], arbitrations: [] },
        meta: BASE_META,
      });
      expect.unreachable('should reject leaked plan span');
    } catch (err) {
      const wErr = err as WorkdayConservationError;
      expect(wErr).toBeInstanceOf(WorkdayConservationError);
      expect(wErr.layer).toBe(1);
      expect(wErr.locator.spanId).toBe('M03#plan.cat3.i0');
    }
  });

  it('H01: reconciles real monthly_01.xlsx .. monthly_10.xlsx fixtures from book 22500 (225d) to 23300 (233d) with missing [11, 12]', async () => {
    const inputs: MonthlyFileInput[] = Array.from({ length: 10 }, (_, idx) => {
      const mm = String(idx + 1).padStart(2, '0');
      const filename = `monthly_${mm}.xlsx`;
      const buf = fs.readFileSync(path.join(FIXTURES_DIR, filename));
      return { filename, buffer: new Uint8Array(buf) };
    });

    const bundle = await ingestMonthlyFiles(inputs);
    const disambiguation = disambiguateProjects(bundle);
    const ledger = reconcileAnnualLedger({
      bundle,
      disambiguation,
      meta: BASE_META,
    });

    assertArithmeticInvariants(ledger);
    expect(() =>
      assertWorkdayConservation({
        reports: bundle.reports,
        discardedSpanIds: disambiguation.discardedSpanIds,
        arbitrations: disambiguation.arbitrations,
        projects: ledger.projects,
        categories: ledger.categories,
        totalAnnualCentiDays: ledger.totalAnnualCentiDays,
        allocatedCentiDaysBySpanId: ledger.allocatedCentiDaysBySpanId,
      }),
    ).not.toThrow();

    expect(ledger.coveredMonths).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10]);
    expect(ledger.missingMonths).toEqual([11, 12]);

    // Raw book sum across months 1..10 is 225 days (22500 CentiDays)
    const totalBookCenti = ITEI_CATEGORIES.reduce(
      (acc, c) => acc + ledger.categories[c.id].reportedCentiDaysSum!,
      0,
    );
    expect(totalBookCenti).toBe(22500);

    // M06 B8 (month 6, cat 6): itemized 500 vs book 700 -> takes 700 (500 to spans + 200 non-project adjustment)
    const m06Cat6Spans = bundle.reports
      .find((r) => r.month === 6)!
      .actualItems.filter((i) => i.categoryId === 6 && !disambiguation.discardedSpanIds.includes(i.spanId));
    const m06Cat6SpanAlloc = m06Cat6Spans.reduce(
      (acc, s) => acc + ledger.allocatedCentiDaysBySpanId![s.spanId],
      0,
    );
    expect(m06Cat6SpanAlloc).toBe(500);
    expect(ledger.categories[6].nonProjectAdjustmentCentiDays).toBe(200);
    expect(m06Cat6SpanAlloc + ledger.categories[6].nonProjectAdjustmentCentiDays!).toBe(700);

    // M07 B8 (month 7, cat 6): itemized 1200 vs book 500 -> takes 1200 (+700 over book)
    const m07Cat6Spans = bundle.reports
      .find((r) => r.month === 7)!
      .actualItems.filter((i) => i.categoryId === 6 && !disambiguation.discardedSpanIds.includes(i.spanId));
    const m07Cat6SpanAlloc = m07Cat6Spans.reduce(
      (acc, s) => acc + ledger.allocatedCentiDaysBySpanId![s.spanId],
      0,
    );
    expect(m07Cat6SpanAlloc).toBe(1200);

    // M10 B9 (month 10, cat 7): itemized 200 vs book 100 -> takes 200 (+100 over book)
    const m10Cat7Spans = bundle.reports
      .find((r) => r.month === 10)!
      .actualItems.filter((i) => i.categoryId === 7 && !disambiguation.discardedSpanIds.includes(i.spanId));
    const m10Cat7SpanAlloc = m10Cat7Spans.reduce(
      (acc, s) => acc + ledger.allocatedCentiDaysBySpanId![s.spanId],
      0,
    );
    expect(m10Cat7SpanAlloc).toBe(200);

    // M09 B10 (month 9, cat 8): phantom 200 counted ONCE in Category 8 nonProjectAdjustmentCentiDays, zero fabricated M09 Cat 8 project
    expect(ledger.categories[8].nonProjectAdjustmentCentiDays).toBe(200);
    expect(
      ledger.categories[8].projects.some((p) => p.monthlyMatrix[9]?.active),
    ).toBe(false);

    // Final reconciled annual total: 22500 + 700 + 100 = 23300 (233 days)
    expect(ledger.totalAnnualCentiDays).toBe(23300);
    expect(ledger.totalAnnualDays).toBe(233);
  });

  it('Review B2-5: suppresses stale HOURS_CONFLICT when FRAGMENT_DISCARD leaves no marked items or aligns sum with book cell, and suppresses stale PHANTOM_HOURS_CONFIRM when fragment is kept', () => {
    const unmarkedKeep = makeSpan({
      spanId: 'M04#actual.cat2.i0',
      month: 4,
      categoryId: 2,
      itemIndex: 0,
      extractedTitleHint: '产学研横向测试',
      cleanedText: '产学研横向测试：完成接口联调',
      itemizedDays: null,
      itemizedCentiDays: null,
      categoryCellDays: 3,
      categoryCellCentiDays: 300,
    });
    const markedFrag = makeSpan({
      spanId: 'M04#actual.cat2.i1',
      month: 4,
      categoryId: 2,
      itemIndex: 1,
      cleanedText: '半截草稿',
      itemizedDays: 1,
      itemizedCentiDays: 100,
      categoryCellDays: 3,
      categoryCellCentiDays: 300,
      isTruncatedFragment: true,
    });
    const loneFragCat8 = makeSpan({
      spanId: 'M04#actual.cat8.i0',
      month: 4,
      categoryId: 8,
      itemIndex: 0,
      cleanedText: '原子级',
      itemizedDays: null,
      itemizedCentiDays: null,
      categoryCellDays: 2,
      categoryCellCentiDays: 200,
      isTruncatedFragment: true,
    });

    const rep4 = makeMonthlyReport(4, { 2: 3, 8: 2 }, [unmarkedKeep, markedFrag, loneFragCat8]);
    const bundle: IngestionBundle = {
      year: 2026,
      employeeName: '林远航',
      coveredMonths: [4],
      missingMonths: [1, 2, 3, 5, 6, 7, 8, 9, 10, 11, 12],
      reports: [rep4],
      allAnomalies: [],
    };

    const staleHoursArb: ArbitrationItem = {
      id: 'arb-hours-m04-cat2',
      kind: 'HOURS_CONFLICT',
      title: '4月横向项目工时冲突（分项 1 天 vs C列 3 天）',
      summary: '预生成旧工时冲突',
      confidence: 0.9,
      month: 4,
      categoryId: 2,
      evidenceSpans: [unmarkedKeep.spanId, markedFrag.spanId],
      evidenceQuotes: [],
      options: [
        {
          optionId: 'itemized',
          label: '分项 1 天',
          description: '',
          payload: { mode: 'itemized', centiDays: 100, days: 1, month: 4, categoryId: 2 },
        },
        {
          optionId: 'cell',
          label: 'C列 3 天',
          description: '',
          payload: { mode: 'cell', centiDays: 300, days: 3, month: 4, categoryId: 2 },
        },
      ],
      recommendedOptionId: 'cell',
      selectedOptionId: 'itemized',
    };
    const fragArbCat2: ArbitrationItem = {
      id: 'arb-frag-m04-cat2',
      kind: 'FRAGMENT_DISCARD',
      title: '4月残片丢弃',
      summary: '',
      confidence: 0.9,
      month: 4,
      categoryId: 2,
      evidenceSpans: [markedFrag.spanId],
      evidenceQuotes: [],
      options: [
        { optionId: 'discard', label: '丢弃', description: '', payload: { discard: true } },
        { optionId: 'keep', label: '保留', description: '', payload: { discard: false } },
      ],
      recommendedOptionId: 'discard',
      selectedOptionId: 'discard',
    };
    const fragArbCat8: ArbitrationItem = {
      id: 'arb-frag-m04-cat8',
      kind: 'FRAGMENT_DISCARD',
      title: '4月其他类残片',
      summary: '',
      confidence: 0.9,
      month: 4,
      categoryId: 8,
      evidenceSpans: [loneFragCat8.spanId],
      evidenceQuotes: [],
      options: [
        { optionId: 'discard', label: '丢弃', description: '', payload: { discard: true } },
        { optionId: 'keep', label: '保留', description: '', payload: { discard: false } },
      ],
      recommendedOptionId: 'discard',
      selectedOptionId: 'discard',
    };
    const stalePhantomCat8: ArbitrationItem = {
      id: 'arb-phantom-m04-cat8',
      kind: 'PHANTOM_HOURS_CONFIRM',
      title: '4月其他无文本工时',
      summary: '',
      confidence: 0.9,
      month: 4,
      categoryId: 8,
      evidenceSpans: [],
      evidenceQuotes: [],
      options: [
        { optionId: 'keep_in_category', label: '保留', description: '', payload: { keep: true, centiDays: 200 } },
        { optionId: 'zero_out', label: '置零', description: '', payload: { keep: false, centiDays: 0 } },
      ],
      recommendedOptionId: 'keep_in_category',
      selectedOptionId: 'zero_out',
    };

    const clusters: DisambiguatedCluster[] = [
      {
        projectId: 'p_cat2',
        canonicalName: '产学研横向测试',
        aliases: ['产学研横向测试'],
        primaryCategoryId: 2,
        observedCategories: [2],
        childProjectIds: [],
        confidence: 0.95,
        actualSpans: [unmarkedKeep],
        planBridgeSpans: [],
        mergeRationale: '单项',
      },
    ];

    // A. Default discard on Cat 2 fragment leaves ONLY unmarkedKeep (no marked sum!) -> stale HOURS_CONFLICT must be suppressed and unmarkedKeep receives full 300 CentiDays
    const ledgerDiscard = reconcileAnnualLedger({
      bundle,
      disambiguation: {
        clusters,
        discardedSpanIds: [markedFrag.spanId, loneFragCat8.spanId],
        arbitrations: [fragArbCat2, staleHoursArb, fragArbCat8, stalePhantomCat8],
      },
      meta: BASE_META,
      selectedOptions: {
        'arb-hours-m04-cat2': 'itemized',
        'arb-phantom-m04-cat8': 'zero_out',
      },
    });
    expect(ledgerDiscard.arbitrations.some((a) => a.id === 'arb-hours-m04-cat2')).toBe(false);
    expect(ledgerDiscard.categories[2].reconciledCentiDays).toBe(300);
    expect(ledgerDiscard.allocatedCentiDaysBySpanId?.[unmarkedKeep.spanId]).toBe(300);
    // Cat 8 has 0 retained spans so PHANTOM_HOURS_CONFIRM zero_out applies -> 0 CentiDays
    expect(ledgerDiscard.arbitrations.some((a) => a.id === 'arb-phantom-m04-cat8')).toBe(true);
    expect(ledgerDiscard.categories[8].reconciledCentiDays).toBe(0);

    // B. User keeps loneFragCat8 -> retainedSpans.length === 1 in Cat 8, so stale PHANTOM_HOURS_CONFIRM zero_out MUST NOT zero out Cat 8 nor appear in output arbitrations!
    const ledgerKeepCat8 = reconcileAnnualLedger({
      bundle,
      disambiguation: {
        clusters,
        discardedSpanIds: [markedFrag.spanId, loneFragCat8.spanId],
        arbitrations: [fragArbCat2, staleHoursArb, fragArbCat8, stalePhantomCat8],
      },
      meta: BASE_META,
      selectedOptions: {
        'arb-frag-m04-cat8': 'keep',
        'arb-phantom-m04-cat8': 'zero_out',
      },
    });
    expect(ledgerKeepCat8.arbitrations.some((a) => a.id === 'arb-phantom-m04-cat8')).toBe(false);
    expect(ledgerKeepCat8.categories[8].reconciledCentiDays).toBe(200);
    expect(ledgerKeepCat8.allocatedCentiDaysBySpanId?.[loneFragCat8.spanId]).toBe(200);
  });
});
