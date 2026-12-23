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

  // ==========================================================================
  // 2026 B2 T06–T08 Contract Tests
  // 旧预期：按 B 列分项工时覆写 C 列（10 个月真实样本 225d -> 233d）、
  //         Hamilton 分摊到项目、PHANTOM_HOURS_CONFIRM 置零、FRAGMENT_DISCARD 丢弃残片、
  //         跨类归口移动栏目工时（政府支撑 7.5 -> 4.5, 平台运维 109 -> 112）。
  // 新预期（2026 B2 T06–T08）：
  //   - 仅按原始 C3:C10 整数 CentiDays 每格累计一次，B 列不参与工时统计；
  //   - 跨栏归口不挪工时，各栏 reconciledCentiDays 恒等于原表 C3:C10 之和；
  //   - 空文有工时照计不虚构条目，有文零天照录不丢弃残片；
  //   - 10 个月真实样本精确为 22500 CentiDays (225 天)，八栏 [54, 0, 18, 0, 7.5, 109, 22, 14.5]；
  //   - 项目按原始出处顺序排列，不再按工时降序排列。
  // ==========================================================================

  it('2026 B2 T06: keeps original C3:C10 category totals unchanged across cross-category drift and ignores B-column overrides/fragment discards', () => {
    const { bundle, disambiguation } = buildComplexScenario();
    const ledger = reconcileAnnualLedger({ bundle, disambiguation, meta: BASE_META });

    // 原始 C3:C10 之和：cat5=4, cat6=24, cat7=10, cat8=2 -> total 40
    expect(ledger.totalAnnualDays).toBe(40);
    expect(ledger.categories[5].reportedDaysSum).toBe(4);
    expect(ledger.categories[5].reconciledDays).toBe(4);
    expect(ledger.categories[6].reportedDaysSum).toBe(24);
    expect(ledger.categories[6].reconciledDays).toBe(24);
    expect(ledger.categories[7].reconciledDays).toBe(10);
    expect(ledger.categories[8].reconciledDays).toBe(2);

    // B 列不产生 HOURS_CONFLICT 或 PHANTOM_HOURS_CONFIRM
    expect(ledger.arbitrations.filter((a) => a.kind === 'HOURS_CONFLICT')).toHaveLength(0);
    expect(ledger.arbitrations.filter((a) => a.kind === 'PHANTOM_HOURS_CONFIRM')).toHaveLength(0);

    // 残片 M07#actual.cat5.i0 被自动保留不丢弃
    const allSpanIds = ledger.projects.flatMap((p) => p.allSourceSpanIds);
    expect(allSpanIds).toContain('M07#actual.cat5.i0');
    // 所有项目工时为 0（不向项目分摊工时）
    for (const proj of ledger.projects) {
      expect(proj.totalCentiDays).toBe(0);
    }
  });

  it('2026 B2 T06: selectedOptions trying to zero phantom hours or pick B-col itemized cannot alter original C3:C10 totals', () => {
    const { bundle, disambiguation } = buildComplexScenario();
    const ledger = reconcileAnnualLedger({
      bundle,
      disambiguation,
      meta: BASE_META,
      selectedOptions: {
        'arb-hours-m06-cat6': 'itemized',
        'arb-phantom-m09-cat8': 'zero_out',
        'arb-frag-m07-cat5': 'discard',
      },
    });
    expect(ledger.totalAnnualDays).toBe(40);
    expect(ledger.categories[6].reconciledDays).toBe(24);
    expect(ledger.categories[8].reconciledDays).toBe(2);
    expect(ledger.projects.flatMap((p) => p.allSourceSpanIds)).toContain('M07#actual.cat5.i0');
  });

  it('H01 (2026 B2): reconciles real monthly_01.xlsx .. monthly_10.xlsx strictly to 22500 (225d), 76 items, and [54,0,18,0,7.5,109,22,14.5] with missing [11, 12]', async () => {
    const { ingestMonthlyFiles } = await import('../src/core/ingest');
    const { disambiguateProjects } = await import('../src/core/disambiguate');
    const fs = await import('node:fs');
    const path = await import('node:path');
    const fixturesDir = path.resolve(__dirname, 'fixtures');
    const files = Array.from({ length: 10 }, (_, idx) => {
      const m = idx + 1;
      const fname = `monthly_${String(m).padStart(2, '0')}.xlsx`;
      return { filename: fname, buffer: new Uint8Array(fs.readFileSync(path.join(fixturesDir, fname))) };
    });

    const bundle = await ingestMonthlyFiles(files, 2026);
    expect(bundle.missingMonths).toEqual([11, 12]);
    expect(bundle.reports.reduce((acc, r) => acc + r.actualItems.length, 0)).toBe(76);

    const disambig = disambiguateProjects(bundle);
    const ledger = reconcileAnnualLedger({ bundle, disambiguation: disambig, meta: BASE_META });

    expect(ledger.totalAnnualCentiDays).toBe(22500);
    expect(ledger.totalAnnualDays).toBe(225);
    expect([1, 2, 3, 4, 5, 6, 7, 8].map((id) => ledger.categories[id as ITEICategoryId].reconciledCentiDays)).toEqual([
      5400, 0, 1800, 0, 750, 10900, 2200, 1450,
    ]);
    expect(ledger.arbitrations.filter((a) => a.kind === 'HOURS_CONFLICT')).toHaveLength(0);
    expect(ledger.arbitrations.filter((a) => a.kind === 'PHANTOM_HOURS_CONFIRM')).toHaveLength(0);
    expect(ledger.projects.flatMap((p) => p.allSourceSpanIds)).toHaveLength(76);
  });
});