import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import {
  ITEI_CATEGORIES,
  type CanonicalProject,
  type CategoryLedger,
  type ITEICategoryId,
  type MonthlyProjectCell,
  type MonthlyReportParsed,
  type RawWorkItem,
} from '../src/core/contract';
import { buildMonthlyDetailSheetData } from '../src/core/monthlyDetailRows';
import { runAnnualSynthesisPipeline } from '../src/core/pipeline';
import { exportAnnualDocx } from '../src/exporters/docxExporter';
import { exportAnnualPptx } from '../src/exporters/pptxExporter';
import { formatDaysValue } from '../src/ui/labels';
import {
  WorkdayConservationError,
  allocateCentiDays,
  allocateCentiDaysEvenly,
  allocatePermilleShares,
  assertWorkdayConservation,
  centiDaysToDays,
  formatCentiDays,
  formatSignedCentiDays,
  isNonNegativeCentiDays,
  parseDecimalWorkdaysToCentiDays,
  resolveCentiDaysFromNumberOrCenti,
  toCentiDays,
  type WorkdayConservationInput,
} from '../src/core/workdays';

describe('src/core/workdays.ts — Boundary Conversion & Decimal Parsing (P0-05, H02)', () => {
  it('validates non-negative safe integer CentiDays strictly', () => {
    expect(isNonNegativeCentiDays(0)).toBe(true);
    expect(isNonNegativeCentiDays(125)).toBe(true);
    expect(isNonNegativeCentiDays(Number.MAX_SAFE_INTEGER)).toBe(true);

    expect(isNonNegativeCentiDays(-1)).toBe(false);
    expect(isNonNegativeCentiDays(1.25)).toBe(false);
    expect(isNonNegativeCentiDays(Number.NaN)).toBe(false);
    expect(isNonNegativeCentiDays(Number.POSITIVE_INFINITY)).toBe(false);
    expect(isNonNegativeCentiDays(Number.MAX_SAFE_INTEGER + 1)).toBe(false);
    expect(isNonNegativeCentiDays('100')).toBe(false);
    expect(isNonNegativeCentiDays(null)).toBe(false);
    expect(isNonNegativeCentiDays(undefined)).toBe(false);
  });

  it('distinguishes blank inputs from explicit zero values', () => {
    expect(parseDecimalWorkdaysToCentiDays(null)).toEqual({ kind: 'blank' });
    expect(parseDecimalWorkdaysToCentiDays(undefined)).toEqual({ kind: 'blank' });
    expect(parseDecimalWorkdaysToCentiDays('')).toEqual({ kind: 'blank' });
    expect(parseDecimalWorkdaysToCentiDays('   \t\n\u3000 ')).toEqual({ kind: 'blank' });

    expect(parseDecimalWorkdaysToCentiDays(0)).toEqual({
      kind: 'valid',
      centiDays: 0,
      isExplicitZero: true,
      rawText: '0',
      wasRounded: false,
    });
    expect(parseDecimalWorkdaysToCentiDays(-0)).toEqual({
      kind: 'valid',
      centiDays: 0,
      isExplicitZero: true,
      rawText: '0',
      wasRounded: false,
    });
    expect(parseDecimalWorkdaysToCentiDays('0')).toEqual({
      kind: 'valid',
      centiDays: 0,
      isExplicitZero: true,
      rawText: '0',
      wasRounded: false,
    });
    expect(parseDecimalWorkdaysToCentiDays('0.00')).toEqual({
      kind: 'valid',
      centiDays: 0,
      isExplicitZero: true,
      rawText: '0.00',
      wasRounded: false,
    });
    expect(parseDecimalWorkdaysToCentiDays('0天')).toEqual({
      kind: 'valid',
      centiDays: 0,
      isExplicitZero: true,
      rawText: '0天',
      wasRounded: false,
    });
  });

  it('parses decimal strings by exact digit arithmetic without IEEE-754 float drift and rounds half-up', () => {
    expect(parseDecimalWorkdaysToCentiDays('1.25')).toEqual({
      kind: 'valid',
      centiDays: 125,
      isExplicitZero: false,
      rawText: '1.25',
      wasRounded: false,
    });
    expect(parseDecimalWorkdaysToCentiDays('2.01')).toEqual({
      kind: 'valid',
      centiDays: 201,
      isExplicitZero: false,
      rawText: '2.01',
      wasRounded: false,
    });
    expect(parseDecimalWorkdaysToCentiDays('1.01')).toEqual({
      kind: 'valid',
      centiDays: 101,
      isExplicitZero: false,
      rawText: '1.01',
      wasRounded: false,
    });
    expect(parseDecimalWorkdaysToCentiDays('3.34')).toEqual({
      kind: 'valid',
      centiDays: 334,
      isExplicitZero: false,
      rawText: '3.34',
      wasRounded: false,
    });
    // Famous IEEE-754 trap: 1.005 * 100 === 100.49999999999999 in binary float, must be 101 half-up!
    expect(parseDecimalWorkdaysToCentiDays('1.005')).toEqual({
      kind: 'valid',
      centiDays: 101,
      isExplicitZero: false,
      rawText: '1.005',
      wasRounded: true,
    });
    expect(parseDecimalWorkdaysToCentiDays('35.855')).toEqual({
      kind: 'valid',
      centiDays: 3586,
      isExplicitZero: false,
      rawText: '35.855',
      wasRounded: true,
    });
    expect(parseDecimalWorkdaysToCentiDays('1.234')).toEqual({
      kind: 'valid',
      centiDays: 123,
      isExplicitZero: false,
      rawText: '1.234',
      wasRounded: true,
    });
    expect(parseDecimalWorkdaysToCentiDays('1.2500')).toEqual({
      kind: 'valid',
      centiDays: 125,
      isExplicitZero: false,
      rawText: '1.2500',
      wasRounded: false,
    });
    expect(parseDecimalWorkdaysToCentiDays('2.5天')).toEqual({
      kind: 'valid',
      centiDays: 250,
      isExplicitZero: false,
      rawText: '2.5天',
      wasRounded: false,
    });
  });

  it('rejects negative, non-numeric, NaN, Infinity, and out-of-range values without ever coercing to 0', () => {
    const negNum = parseDecimalWorkdaysToCentiDays(-0.5);
    expect(negNum.kind).toBe('invalid');
    if (negNum.kind === 'invalid') {
      expect(negNum.reason).toBe('negative');
      expect(negNum.message.startsWith('错误：')).toBe(true);
    }

    const negTiny = parseDecimalWorkdaysToCentiDays('-0.001');
    expect(negTiny.kind).toBe('invalid');
    if (negTiny.kind === 'invalid') {
      expect(negTiny.reason).toBe('negative');
      expect(negTiny.message.startsWith('错误：')).toBe(true);
    }

    for (const bad of [Number.NaN, Number.POSITIVE_INFINITY, Number.NEGATIVE_INFINITY, 'abc', '1.2.3', 'NaN', true, {}]) {
      const res = parseDecimalWorkdaysToCentiDays(bad);
      expect(res.kind).toBe('invalid');
      if (res.kind === 'invalid') {
        expect(res.reason).toBe('invalid_number');
        expect(res.message.startsWith('错误：')).toBe(true);
      }
    }

    expect(parseDecimalWorkdaysToCentiDays('31', { maxDays: 31 }).kind).toBe('valid');
    const overMax = parseDecimalWorkdaysToCentiDays('31.01', { maxDays: 31 });
    expect(overMax.kind).toBe('invalid');
    if (overMax.kind === 'invalid') {
      expect(overMax.reason).toBe('out_of_range');
      expect(overMax.message.startsWith('错误：')).toBe(true);
    }

    const overMaxUnrounded = parseDecimalWorkdaysToCentiDays('31.004', { maxDays: 31 });
    expect(overMaxUnrounded.kind).toBe('invalid');
    if (overMaxUnrounded.kind === 'invalid') {
      expect(overMaxUnrounded.reason).toBe('out_of_range');
    }
  });

  it('converts boundary numbers via toCentiDays and back via centiDaysToDays', () => {
    expect(toCentiDays(0)).toBe(0);
    expect(Object.is(toCentiDays(-0), 0)).toBe(true);
    expect(toCentiDays(1.25)).toBe(125);
    expect(toCentiDays(2.01)).toBe(201);
    expect(toCentiDays(1.005)).toBe(101);
    expect(toCentiDays(0.1 + 0.2)).toBe(30);

    expect(() => toCentiDays(-1)).toThrow('错误：工时必须为非负有效数字。');
    expect(() => toCentiDays(Number.NaN)).toThrow('错误：工时必须为非负有效数字。');
    expect(() => toCentiDays(Number.POSITIVE_INFINITY)).toThrow('错误：工时必须为非负有效数字。');
    expect(() => toCentiDays(Number.MAX_SAFE_INTEGER)).toThrow('错误：工时必须为非负有效数字。');

    expect(centiDaysToDays(0)).toBe(0);
    expect(centiDaysToDays(125)).toBe(1.25);
    expect(centiDaysToDays(201)).toBe(2.01);
    expect(centiDaysToDays(334)).toBe(3.34);
    expect(() => centiDaysToDays(-10)).toThrow(/^错误：/);
    expect(() => centiDaysToDays(1.5)).toThrow(/^错误：/);
  });

  it('formats unsigned and signed CentiDays purely via integer digit formatting', () => {
    expect(formatCentiDays(0)).toBe('0');
    expect(formatCentiDays(100)).toBe('1');
    expect(formatCentiDays(150)).toBe('1.5');
    expect(formatCentiDays(125)).toBe('1.25');
    expect(formatCentiDays(201)).toBe('2.01');
    expect(formatCentiDays(334)).toBe('3.34');
    expect(formatCentiDays(7)).toBe('0.07');
    expect(formatCentiDays(6)).toBe('0.06');
    expect(formatCentiDays(23300)).toBe('233');
    expect(() => formatCentiDays(-1)).toThrow(/^错误：/);
    expect(() => formatCentiDays(1.25)).toThrow(/^错误：/);

    expect(formatSignedCentiDays(0)).toBe('0');
    expect(formatSignedCentiDays(200)).toBe('+2');
    expect(formatSignedCentiDays(-125)).toBe('-1.25');
    expect(formatSignedCentiDays(1)).toBe('+0.01');
    expect(formatSignedCentiDays(-7)).toBe('-0.07');
    expect(() => formatSignedCentiDays(1.5)).toThrow(/^错误：/);
  });

  it('resolves CentiDays preferring centiValue over floatDaysFallback and rejecting invalid numbers', () => {
    expect(resolveCentiDaysFromNumberOrCenti(201, 2)).toBe(201);
    expect(resolveCentiDaysFromNumberOrCenti(0, 5)).toBe(0);
    expect(resolveCentiDaysFromNumberOrCenti(undefined, 2.01)).toBe(201);
    expect(resolveCentiDaysFromNumberOrCenti(null, 1.25)).toBe(125);
    expect(resolveCentiDaysFromNumberOrCenti(undefined, 0)).toBe(0);
    expect(resolveCentiDaysFromNumberOrCenti(null, null)).toBeNull();
    expect(resolveCentiDaysFromNumberOrCenti(undefined, undefined)).toBeNull();

    expect(() => resolveCentiDaysFromNumberOrCenti(-5, 2)).toThrow(/^错误：/);
    expect(() => resolveCentiDaysFromNumberOrCenti(1.5, 2)).toThrow(/^错误：/);
    expect(() => resolveCentiDaysFromNumberOrCenti(undefined, -1)).toThrow(/^错误：/);
  });

  it('avoids toFixed(6) truncation and double-rounding for numeric inputs and maxDays bounds (P2-6)', () => {
    expect(toCentiDays(1.0049999)).toBe(100);
    expect(parseDecimalWorkdaysToCentiDays(1.0049999)).toEqual({
      kind: 'valid',
      centiDays: 100,
      isExplicitZero: false,
      rawText: '1.0049999',
      wasRounded: true,
    });

    const overBy1e7 = parseDecimalWorkdaysToCentiDays(31.0000001, { maxDays: 31 });
    expect(overBy1e7.kind).toBe('invalid');
    if (overBy1e7.kind === 'invalid') {
      expect(overBy1e7.reason).toBe('out_of_range');
    }

    const tinyOverZero = parseDecimalWorkdaysToCentiDays(1e-7, { maxDays: 0 });
    expect(tinyOverZero.kind).toBe('invalid');
    if (tinyOverZero.kind === 'invalid') {
      expect(tinyOverZero.reason).toBe('out_of_range');
    }

    expect(parseDecimalWorkdaysToCentiDays(1e-7)).toEqual({
      kind: 'valid',
      centiDays: 0,
      isExplicitZero: false,
      rawText: '1e-7',
      wasRounded: true,
    });

    expect(toCentiDays(0.1 + 0.2)).toBe(30);
    expect(toCentiDays(1.005)).toBe(101);

    const overHighPrecisionMax = parseDecimalWorkdaysToCentiDays(10.0049999, {
      maxDays: 10.0049998,
    });
    expect(overHighPrecisionMax.kind).toBe('invalid');
    if (overHighPrecisionMax.kind === 'invalid') {
      expect(overHighPrecisionMax.reason).toBe('out_of_range');
    }

    expect(parseDecimalWorkdaysToCentiDays('1.0049999')).toEqual({
      kind: 'valid',
      centiDays: 100,
      isExplicitZero: false,
      rawText: '1.0049999',
      wasRounded: true,
    });
    expect(parseDecimalWorkdaysToCentiDays('31.0000001', { maxDays: 31 }).kind).toBe('invalid');
    expect(parseDecimalWorkdaysToCentiDays('10.0049999', { maxDays: 10.0049998 }).kind).toBe(
      'invalid',
    );
    expect(parseDecimalWorkdaysToCentiDays('10.0049999', { maxDays: 10.0049999 })).toEqual({
      kind: 'valid',
      centiDays: 1000,
      isExplicitZero: false,
      rawText: '10.0049999',
      wasRounded: true,
    });
    expect(toCentiDays(1e12 + 0.01)).toBe(100000000000001);
    expect(parseDecimalWorkdaysToCentiDays(1e12 + 0.004, { maxDays: 1e12 })).toMatchObject({
      kind: 'invalid',
      reason: 'out_of_range',
    });
  });
});

describe('src/core/workdays.ts — Hamilton Largest Remainder Method (P0-06, H03, H04)', () => {
  it('allocates all mandatory equal-split counterexamples deterministically in original order (H03)', () => {
    // 1 day split 4 ways -> 0.25 each
    expect(allocateCentiDaysEvenly(100, 4)).toEqual([25, 25, 25, 25]);

    // 1 day split 15 ways -> 10 items of 7 (0.07) + 5 items of 6 (0.06)
    const split15 = allocateCentiDaysEvenly(100, 15);
    expect(split15).toEqual([7, 7, 7, 7, 7, 7, 7, 7, 7, 7, 6, 6, 6, 6, 6]);
    expect(split15.reduce((a, b) => a + b, 0)).toBe(100);

    // 10 days split 3 ways -> [334, 333, 333]
    expect(allocateCentiDaysEvenly(1000, 3)).toEqual([334, 333, 333]);

    // 0.01 day split 3 ways -> [1, 0, 0]
    expect(allocateCentiDaysEvenly(1, 3)).toEqual([1, 0, 0]);
  });

  it('allocates weighted proportional down-scaling with remainder desc -> weight desc -> index asc tie-breaking (H04)', () => {
    // Itemized [2, 3, 5, 2] days (weights [200, 300, 500, 200]) scaled to book 5 days (500):
    // floors = [83, 125, 208, 83], remainders = [400, 0, 400, 400].
    // Tie on rem=400 broken by weight descending (w_2 = 500 > 200) -> index 2 receives +1 -> 209.
    const scaled = allocateCentiDays(500, [200, 300, 500, 200]);
    expect(scaled).toEqual([83, 125, 209, 83]);
    expect(scaled.reduce((a, b) => a + b, 0)).toBe(500);
    expect(scaled.every((v) => v >= 0)).toBe(true);
  });

  it('handles zero totals, all-zero weights, empty weights, BigInt overflow stress, and invalid inputs safely', () => {
    expect(allocateCentiDays(0, [200, 300, 500])).toEqual([0, 0, 0]);
    expect(allocateCentiDays(100, [0, 0, 0])).toEqual([34, 33, 33]);
    expect(allocateCentiDays(100, [])).toEqual([]);
    expect(allocateCentiDays(100)).toEqual([]);
    expect(allocateCentiDaysEvenly(100, 0)).toEqual([]);

    // M * w_i = 500_000_000 * 700_000_000 = 3.5e17 >> Number.MAX_SAFE_INTEGER (9.007e15)
    expect(allocateCentiDays(500_000_000, [300_000_000, 700_000_000])).toEqual([
      150_000_000,
      350_000_000,
    ]);
    expect(
      allocateCentiDays(500_000_002, [300_000_000, 300_000_000, 300_000_000]),
    ).toEqual([166_666_668, 166_666_667, 166_666_667]);

    expect(() => allocateCentiDays(-1, [1, 1])).toThrow(/^错误：/);
    expect(() => allocateCentiDays(1.5, [1, 1])).toThrow(/^错误：/);
    expect(() => allocateCentiDays(100, [10, -5])).toThrow(/^错误：/);
    expect(() => allocateCentiDays(100, [10, 1.5])).toThrow(/^错误：/);
    expect(() => allocateCentiDaysEvenly(100, -2)).toThrow(/^错误：/);
    expect(() => allocateCentiDaysEvenly(100, 2.5)).toThrow(/^错误：/);
  });

  it('computes permille shares summing to 1000 and returns null when annual total is 0', () => {
    expect(allocatePermilleShares([0, 0, 0, 0, 0, 0, 0, 0])).toBeNull();
    expect(allocatePermilleShares([])).toBeNull();

    const equalThree = allocatePermilleShares([100, 100, 100, 0, 0, 0, 0, 0]);
    expect(equalThree).toEqual([334, 333, 333, 0, 0, 0, 0, 0]);
    expect(equalThree!.reduce((a, b) => a + b, 0)).toBe(1000);

    expect(() => allocatePermilleShares([100, -1])).toThrow(/^错误：/);
  });
});

describe('src/core/workdays.ts — 5-Layer Workday Conservation Assertion (H05)', () => {
  function buildValidConservationFixture(): WorkdayConservationInput {
    const s1: RawWorkItem = {
      spanId: 'M05#actual.cat6.i0',
      month: 5,
      sheetName: 'Sheet1',
      cellRef: 'B8',
      section: 'actual',
      categoryId: 6,
      itemIndex: 0,
      rawText: '(1) 平台运维A - 1.25',
      cleanedText: '平台运维A',
      itemizedDays: 1.25,
      itemizedCentiDays: 125,
      categoryCellDays: 3,
      categoryCellCentiDays: 300,
      isTruncatedFragment: false,
    };
    const s2Discarded: RawWorkItem = {
      spanId: 'M05#actual.cat5.i0',
      month: 5,
      sheetName: 'Sheet1',
      cellRef: 'B7',
      section: 'actual',
      categoryId: 5,
      itemIndex: 0,
      rawText: '(1) 残片',
      cleanedText: '残片',
      itemizedDays: null,
      itemizedCentiDays: null,
      categoryCellDays: 0,
      categoryCellCentiDays: 0,
      isTruncatedFragment: true,
    };
    const p1Plan: RawWorkItem = {
      spanId: 'M05#plan.cat6.i0',
      month: 5,
      sheetName: 'Sheet1',
      cellRef: 'B18',
      section: 'plan',
      categoryId: 6,
      itemIndex: 0,
      rawText: '(1) 下月计划推进',
      cleanedText: '下月计划推进',
      itemizedDays: 2,
      itemizedCentiDays: 200,
      categoryCellDays: 2,
      categoryCellCentiDays: 200,
      isTruncatedFragment: false,
    };

    const emptyActualDays: Record<ITEICategoryId, number> = {
      1: 0,
      2: 0,
      3: 0,
      4: 0,
      5: 0,
      6: 3,
      7: 0,
      8: 2,
    };
    const emptyActualCenti: Record<ITEICategoryId, number> = {
      1: 0,
      2: 0,
      3: 0,
      4: 0,
      5: 0,
      6: 300,
      7: 0,
      8: 200,
    };
    const emptyItemizedDays: Record<ITEICategoryId, number | null> = {
      1: null,
      2: null,
      3: null,
      4: null,
      5: null,
      6: 1.25,
      7: null,
      8: null,
    };
    const emptyItemizedCenti: Record<ITEICategoryId, number | null> = {
      1: null,
      2: null,
      3: null,
      4: null,
      5: null,
      6: 125,
      7: null,
      8: null,
    };

    const report: MonthlyReportParsed = {
      month: 5,
      yearHint: 2026,
      filename: 'monthly_05.xlsx',
      employeeName: '测试人员',
      periodText: '2026-05',
      categoryActualDays: emptyActualDays,
      categoryItemizedSumDays: emptyItemizedDays,
      categoryActualCentiDays: emptyActualCenti,
      categoryItemizedSumCentiDays: emptyItemizedCenti,
      reportedTotalDays: 5,
      computedCategorySumDays: 5,
      reportedTotalCentiDays: 500,
      computedCategorySumCentiDays: 500,
      hasFormulaOnTotal: true,
      actualItems: [s1, s2Discarded],
      planItems: [p1Plan],
      projectRows: [],
      ipRows: [],
      anomalies: [],
    };

    // Month 5 Cat 6: marked 125 vs cell 300 -> default higher is cell 300 -> span gets 125, adjustment gets 175.
    // Month 5 Cat 8: phantom 200 -> default keep_in_category -> adjustment gets 200.
    // Suppose project moved to Cat 1 (cross-category merge/drift): project 125 moves to Cat 1, adjustment 175 stays in Cat 6!
    const monthlyMatrix: Record<number, MonthlyProjectCell> = {};
    for (let m = 1; m <= 12; m++) {
      monthlyMatrix[m] =
        m === 5
          ? {
              month: 5,
              active: true,
              phase: '调研设计',
              allocatedDays: 1.25,
              allocatedCentiDays: 125,
              summaryText: '平台运维A',
              sourceSpanIds: ['M05#actual.cat6.i0'],
              originalCategoryId: 6,
            }
          : {
              month: m,
              active: false,
              allocatedDays: 0,
              allocatedCentiDays: 0,
              summaryText: '',
              sourceSpanIds: [],
            };
    }

    // T06: B 列分项工时不再分摊到项目，原栏目 C3:C10 工时完整保留在 nonProjectAdjustmentCentiDays / reconciledCentiDays
    monthlyMatrix[5].allocatedDays = 0;
    monthlyMatrix[5].allocatedCentiDays = 0;
    const proj: CanonicalProject = {
      projectId: 'proj_1',
      canonicalName: '平台运维A',
      aliases: ['平台运维A'],
      categoryId: 1,
      observedCategories: [1, 6],
      childProjectIds: [],
      activeMonths: [5],
      startPhase: '调研设计',
      currentPhase: '调研设计',
      phaseTrajectory: [{ month: 5, phase: '调研设计' }],
      hasPhaseRegression: false,
      totalDays: 0,
      totalCentiDays: 0,
      monthlyMatrix,
      latestStateMetrics: [],
      accumulatedDeliverables: [],
      supersededMilestones: [],
      finalMilestoneSummary: '平台运维A',
      allSourceSpanIds: ['M05#actual.cat6.i0'],
    };

    const categories = {} as Record<ITEICategoryId, CategoryLedger>;
    for (const def of ITEI_CATEGORIES) {
      categories[def.id] = {
        categoryId: def.id,
        categoryName: def.name,
        fullLabel: def.fullLabel,
        reportedDaysSum: 0,
        itemizedDaysSum: 0,
        reconciledDays: 0,
        reportedCentiDaysSum: 0,
        itemizedCentiDaysSum: 0,
        reconciledCentiDays: 0,
        projects: [],
        nonProjectDaysAdjustment: 0,
        nonProjectAdjustmentCentiDays: 0,
      };
    }
    categories[1].projects = [proj];
    categories[1].reconciledCentiDays = 0;
    categories[1].reconciledDays = 0;

    categories[6].reportedCentiDaysSum = 300;
    categories[6].reportedDaysSum = 3;
    categories[6].itemizedCentiDaysSum = 0;
    categories[6].itemizedDaysSum = 0;
    categories[6].nonProjectAdjustmentCentiDays = 300;
    categories[6].nonProjectDaysAdjustment = 3;
    categories[6].reconciledCentiDays = 300;
    categories[6].reconciledDays = 3;

    categories[8].reportedCentiDaysSum = 200;
    categories[8].reportedDaysSum = 2;
    categories[8].nonProjectAdjustmentCentiDays = 200;
    categories[8].nonProjectDaysAdjustment = 2;
    categories[8].reconciledCentiDays = 200;
    categories[8].reconciledDays = 2;

    return {
      reports: [report],
      discardedSpanIds: ['M05#actual.cat5.i0'],
      projects: [proj],
      categories,
      totalAnnualCentiDays: 500,
      allocatedCentiDaysBySpanId: { 'M05#actual.cat6.i0': 0 },
      cellAdjustmentsByCellKey: { '5:6': 300, '5:8': 200 },
    };
  }

  it('passes valid 5-layer conservation including cross-category span move and non-project adjustments', () => {
    const valid = buildValidConservationFixture();
    expect(() => assertWorkdayConservation(valid)).not.toThrow();
  });

  it('Layer 1 rejects duplicate spanIds, missing retained actualSpans, leaked planSpans, and leaked discardedSpanIds', () => {
    // 1a. Duplicate spanId across two projects
    const dupInput = buildValidConservationFixture();
    const projClone: CanonicalProject = {
      ...dupInput.projects[0],
      projectId: 'proj_dup',
    };
    dupInput.categories[1].projects.push(projClone);
    try {
      assertWorkdayConservation({ ...dupInput, projects: [...dupInput.projects, projClone] });
      expect.unreachable('should have thrown Layer 1 error');
    } catch (err) {
      expect(err).toBeInstanceOf(WorkdayConservationError);
      const wErr = err as WorkdayConservationError;
      expect(wErr.layer).toBe(1);
      expect(wErr.locator.spanId).toBe('M05#actual.cat6.i0');
      expect(wErr.locator.entityId).toBe('proj_dup');
      expect(wErr.message.startsWith('错误：')).toBe(true);
    }

    // 1b. Missing retained actualSpan
    const missingInput = buildValidConservationFixture();
    try {
      assertWorkdayConservation({ ...missingInput, projects: [] });
      expect.unreachable('should have thrown Layer 1 error');
    } catch (err) {
      const wErr = err as WorkdayConservationError;
      expect(wErr).toBeInstanceOf(WorkdayConservationError);
      expect(wErr.layer).toBe(1);
      expect(wErr.locator.spanId).toBe('M05#actual.cat6.i0');
    }

    // 1c. Leaked planSpan
    const planLeakInput = buildValidConservationFixture();
    const leakedProj: CanonicalProject = {
      ...planLeakInput.projects[0],
      allSourceSpanIds: ['M05#actual.cat6.i0', 'M05#plan.cat6.i0'],
    };
    try {
      assertWorkdayConservation({ ...planLeakInput, projects: [leakedProj] });
      expect.unreachable('should have thrown Layer 1 error');
    } catch (err) {
      const wErr = err as WorkdayConservationError;
      expect(wErr).toBeInstanceOf(WorkdayConservationError);
      expect(wErr.layer).toBe(1);
      expect(wErr.locator.spanId).toBe('M05#plan.cat6.i0');
      expect(wErr.locator.entityId).toBe('proj_1');
    }

    // 1d. Leaked discardedSpanId
    const discardLeakInput = buildValidConservationFixture();
    const discardProj: CanonicalProject = {
      ...discardLeakInput.projects[0],
      allSourceSpanIds: ['M05#actual.cat6.i0', 'M05#actual.cat5.i0'],
    };
    try {
      assertWorkdayConservation({ ...discardLeakInput, projects: [discardProj] });
      expect.unreachable('should have thrown Layer 1 error');
    } catch (err) {
      const wErr = err as WorkdayConservationError;
      expect(wErr).toBeInstanceOf(WorkdayConservationError);
      expect(wErr.layer).toBe(1);
      expect(wErr.locator.spanId).toBe('M05#actual.cat5.i0');
    }
  });

  it('Layer 2 rejects per-source-cell imbalance or negative cell adjustment', () => {
    const badCell = buildValidConservationFixture();
    try {
      assertWorkdayConservation({
        ...badCell,
        cellAdjustmentsByCellKey: { '5:6': 170, '5:8': 200 },
      });
      expect.unreachable('should have thrown Layer 2 error');
    } catch (err) {
      const wErr = err as WorkdayConservationError;
      expect(wErr).toBeInstanceOf(WorkdayConservationError);
      expect(wErr.layer).toBe(2);
      expect(wErr.locator.cellKey).toBe('5:6');
      expect(wErr.locator.categoryId).toBe(6);
    }
  });

  it('Layer 3 rejects mismatch between project.totalCentiDays, 12-month matrix sum, and span allocation sum', () => {
    const badProj = buildValidConservationFixture();
    const brokenProj: CanonicalProject = {
      ...badProj.projects[0],
      totalCentiDays: 130,
    };
    badProj.categories[1].projects = [brokenProj];
    try {
      assertWorkdayConservation({ ...badProj, projects: [brokenProj] });
      expect.unreachable('should have thrown Layer 3 error');
    } catch (err) {
      const wErr = err as WorkdayConservationError;
      expect(wErr).toBeInstanceOf(WorkdayConservationError);
      expect(wErr.layer).toBe(3);
      expect(wErr.locator.entityId).toBe('proj_1');
    }
  });

  it('Layer 4 rejects mismatch between cat.reconciledCentiDays and projects + nonProjectAdjustmentCentiDays', () => {
    const badCat = buildValidConservationFixture();
    badCat.categories[6].reconciledCentiDays = 180;
    try {
      assertWorkdayConservation(badCat);
      expect.unreachable('should have thrown Layer 4 error');
    } catch (err) {
      const wErr = err as WorkdayConservationError;
      expect(wErr).toBeInstanceOf(WorkdayConservationError);
      expect(wErr.layer).toBe(4);
      expect(wErr.locator.categoryId).toBe(6);
    }
  });

  it('Layer 5 rejects global total mismatch or tampered category+total hiding source cell sum', () => {
    // 5a. Direct totalAnnualCentiDays mismatch
    const badTotal = buildValidConservationFixture();
    try {
      assertWorkdayConservation({ ...badTotal, totalAnnualCentiDays: 501 });
      expect.unreachable('should have thrown Layer 5 error');
    } catch (err) {
      const wErr = err as WorkdayConservationError;
      expect(wErr).toBeInstanceOf(WorkdayConservationError);
      expect(wErr.layer).toBe(5);
    }

    // 5b. Tampering category adjustment + category reconciled + annual total together (without cellAdjustments map)
    // Layers 1..4 look locally self-consistent on categories, but Layer 4/5 catches deviation from independent source cells!
    const sneaky = buildValidConservationFixture();
    delete sneaky.cellAdjustmentsByCellKey;
    sneaky.categories[2].nonProjectAdjustmentCentiDays = 50;
    sneaky.categories[2].reconciledCentiDays = 50;
    try {
      assertWorkdayConservation({ ...sneaky, totalAnnualCentiDays: 550 });
      expect.unreachable('should have thrown conservation error');
    } catch (err) {
      const wErr = err as WorkdayConservationError;
      expect(wErr).toBeInstanceOf(WorkdayConservationError);
      expect([4, 5]).toContain(wErr.layer);
    }
  });

  it('Review B2-4: Layer 2 rejects compensating span-allocation deficit via inflated cellAdjustment, and Layer 4 rejects migrating nonProjectAdjustmentCentiDays across categories', () => {
    // 1. Span allocation drops from 125 -> 115 while cellAdjustment inflates from 175 -> 185 (net cell sum still 300!)
    const compensated = buildValidConservationFixture();
    const underProj: CanonicalProject = {
      ...compensated.projects[0],
      totalCentiDays: 115,
      totalDays: 1.15,
      monthlyMatrix: {
        ...compensated.projects[0].monthlyMatrix,
        5: {
          ...compensated.projects[0].monthlyMatrix[5],
          allocatedCentiDays: 115,
          allocatedDays: 1.15,
        },
      },
    };
    compensated.projects = [underProj];
    compensated.categories[1].projects = [underProj];
    compensated.categories[1].reconciledCentiDays = 115;
    compensated.categories[6].nonProjectAdjustmentCentiDays = 185;
    compensated.categories[6].reconciledCentiDays = 185;
    compensated.allocatedCentiDaysBySpanId = { 'M05#actual.cat6.i0': 115 };
    compensated.cellAdjustmentsByCellKey = { '5:6': 185, '5:8': 200 };

    try {
      assertWorkdayConservation(compensated);
      expect.unreachable('should reject compensated cell adjustment');
    } catch (err) {
      const wErr = err as WorkdayConservationError;
      expect(wErr).toBeInstanceOf(WorkdayConservationError);
      expect(wErr.layer).toBe(2);
      expect(wErr.locator.cellKey).toBe('5:6');
    }

    // 2. Cross-category project move illegally drags Cat 6 cell adjustment (175) into Cat 1 (annual total still 500!)
    const migratedAdj = buildValidConservationFixture();
    migratedAdj.categories[1].nonProjectAdjustmentCentiDays = 175;
    migratedAdj.categories[1].reconciledCentiDays = 300; // 125 project + 175 illegally moved adjustment
    migratedAdj.categories[6].nonProjectAdjustmentCentiDays = 0;
    migratedAdj.categories[6].reconciledCentiDays = 0;

    try {
      assertWorkdayConservation(migratedAdj);
      expect.unreachable('should reject cross-category adjustment migration');
    } catch (err) {
      const wErr = err as WorkdayConservationError;
      expect(wErr).toBeInstanceOf(WorkdayConservationError);
      expect(wErr.layer).toBe(4);
    }
  });
});

describe('H02 End-to-End 1.25-Day Lossless Precision Across Matrix, Category, Annual, Word & PPT', () => {
  it('preserves exact 1.25 days (125 CentiDays) across pipeline, matrix, UI labels, synthesized Word XML, and exported PPTX XML without 1.3 rounding', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Sheet1');
    ws.getCell('A1').value = '传感与仪器中心员工月工作考评表（2026年5月）';
    ws.getCell('A2').value = '姓名：测试人员乙';
    ws.getCell('B3').value = '1. 纵向项目执行\n（1）【高精度压力传感器】完成低温标定试验 - 1.25';
    ws.getCell('C3').value = 1.25;
    ws.getCell('C11').value = 1.25;
    const rawBuf = new Uint8Array((await wb.xlsx.writeBuffer()) as ArrayBuffer);

    const { ledger } = await runAnnualSynthesisPipeline({
      monthlyFiles: [{ filename: '测试人员乙-5月.xlsx', buffer: rawBuf }],
    });

    // 1. Ledger & Category exact CentiDays and float days (T06: 工时仅在原栏目/全年统计，不再分摊到项目)
    expect(ledger.totalAnnualCentiDays).toBe(125);
    expect(ledger.totalAnnualDays).toBe(1.25);
    expect(ledger.categories[1].reconciledCentiDays).toBe(125);
    expect(ledger.categories[1].reconciledDays).toBe(1.25);
    expect(ledger.projects[0].totalCentiDays).toBe(0);
    expect(ledger.projects[0].totalDays).toBe(0);
    expect(ledger.projects[0].monthlyMatrix[5].allocatedCentiDays).toBe(0);
    expect(ledger.projects[0].monthlyMatrix[5].allocatedDays).toBe(0);

    // 2. Matrix detail data & UI formatter
    const matrix = buildMonthlyDetailSheetData(ledger);
    expect(matrix.totalAnnualCentiDays).toBe(125);
    expect(matrix.totalAnnualDays).toBe(1.25);
    expect(matrix.projectRows[0].monthlyCells[5].allocatedCentiDays).toBe(0);
    expect(formatDaysValue(matrix.totalAnnualDays)).toBe('1.25');

    // 3. Synthesized document text & exported formal DOCX XML
    expect(ledger.document.reportOverviewIntro).toContain('1.25');
    expect(ledger.document.reportOverviewIntro).not.toContain('1.3');
    const docxBytes = await exportAnnualDocx(ledger, { trackChangesMode: false });
    const docxZip = await JSZip.loadAsync(docxBytes);
    const docXml = await docxZip.file('word/document.xml')!.async('string');
    expect(docXml).toContain('1.25');
    expect(docXml).not.toContain('1.3天');

    // 4. Exported PPTX slides XML
    const pptxBytes = await exportAnnualPptx(ledger);
    const pptxZip = await JSZip.loadAsync(pptxBytes);
    const slideFiles = Object.keys(pptxZip.files).filter((n) =>
      /^ppt\/slides\/slide\d+\.xml$/.test(n),
    );
    const allSlideXml = (
      await Promise.all(slideFiles.map((f) => pptxZip.file(f)!.async('string')))
    ).join('\n');
    expect(allSlideXml).toContain('1.25天');
    expect(allSlideXml).not.toContain('1.3天');
  });
});
