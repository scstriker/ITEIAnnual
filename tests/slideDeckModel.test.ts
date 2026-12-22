import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { describe, expect, it } from 'vitest';
import {
  BUSINESS_HIGHLIGHT_BOX,
  BUSINESS_RESERVED_WHITE_ZONE,
  DEFAULT_NEXT_YEAR_MOTTO,
  ITEI_CATEGORIES,
  NEXT_YEAR_MOTTOS,
  PPT_BRAND_COLORS,
  SLIDE_HEIGHT_EMU,
  SLIDE_HEIGHT_IN,
  SLIDE_HEIGHT_PT,
  SLIDE_WIDTH_EMU,
  SLIDE_WIDTH_IN,
  SLIDE_WIDTH_PT,
  type ClauseProvenance,
  type FinalizedCategoryBlock,
  type FinalizedDocument,
  type FinalizedSegmentSnapshot,
  type ITEICategoryId,
  type SlideBoxRectIn,
  type SlideDeckCompiled,
  type SlideSpec,
} from '../src/core/contract';
import {
  buildSlideDeckFromDocument,
  measureCharWidthEm,
  measureTextWidthPt,
  wrapTextToLines,
} from '../src/core/slideDeckModel';

function rectsOverlap(a: SlideBoxRectIn, b: SlideBoxRectIn, eps = 1e-6): boolean {
  return (
    a.xIn < b.xIn + b.wIn - eps &&
    a.xIn + a.wIn > b.xIn + eps &&
    a.yIn < b.yIn + b.hIn - eps &&
    a.yIn + a.hIn > b.yIn + eps
  );
}

function getTableTotalHeightIn(table: SlideSpec['tables'][number]): number {
  return table.rows.reduce((sum, r) => sum + r.rowHeightIn, 0);
}

function splitGraphemesForCheck(text: string): string[] {
  if (typeof Intl !== 'undefined' && typeof Intl.Segmenter === 'function') {
    const seg = new Intl.Segmenter('zh-CN', { granularity: 'grapheme' });
    return Array.from(seg.segment(text), (part) => part.segment);
  }
  return Array.from(text);
}

function makeEmptyCategoryBlock(categoryId: ITEICategoryId): FinalizedCategoryBlock {
  const def = ITEI_CATEGORIES[categoryId - 1];
  return {
    categoryId,
    categoryName: def.name,
    fullLabel: def.fullLabel,
    reconciledCentiDays: 0,
    nonProjectAdjustmentCentiDays: 0,
    sharePermille: 0,
    validItemCount: 0,
    segments: [],
  };
}

function makeClause(
  clauseId: string,
  text: string,
  sourceSpanIds: string[] = ['M01#actual.cat1.i0'],
): ClauseProvenance {
  return {
    clauseId,
    originKind: 'synthesized',
    clauseText: text,
    sourceSpanIds,
    anchors: sourceSpanIds.map((spanId) => ({ spanId, rawStart: 0, rawEnd: text.length })),
  };
}

function makeSegment(overrides: Partial<FinalizedSegmentSnapshot> & {
  segmentId: string;
  categoryId: ITEICategoryId;
  resolvedBodyText: string;
}): FinalizedSegmentSnapshot {
  const titlePrefix = overrides.titlePrefix ?? `【项目${overrides.segmentId}】`;
  const clauses =
    overrides.clauses ??
    (overrides.resolvedBodyText.length > 0
      ? [makeClause(`${overrides.segmentId}:c0`, overrides.resolvedBodyText)]
      : []);
  return {
    entityId: overrides.entityId ?? `ent-${overrides.segmentId}`,
    role: overrides.role ?? 'project',
    spanSignature: overrides.spanSignature ?? `sig-${overrides.segmentId}`,
    listIndexLabel: overrides.listIndexLabel,
    titlePrefix,
    renderedFullText: `${titlePrefix}${overrides.resolvedBodyText}`,
    isCustomOverridden: overrides.isCustomOverridden ?? false,
    hoursConflictWarning: overrides.hoursConflictWarning,
    reconciledCentiDays: overrides.reconciledCentiDays ?? 100,
    activeMonths: overrides.activeMonths ?? [1],
    startPhase: overrides.startPhase ?? '调研设计',
    currentPhase: overrides.currentPhase ?? '验收交付',
    clauses,
    sourceSpanIds: overrides.sourceSpanIds ?? ['M01#actual.cat1.i0'],
    ...overrides,
  };
}

function makeFinalizedDoc(
  categoriesPatch: Partial<Record<ITEICategoryId, FinalizedCategoryBlock>>,
  overrides: Partial<FinalizedDocument> = {},
): FinalizedDocument {
  const categories = {} as Record<ITEICategoryId, FinalizedCategoryBlock>;
  let totalAnnualCentiDays = 0;
  for (const def of ITEI_CATEGORIES) {
    const block = categoriesPatch[def.id] ?? makeEmptyCategoryBlock(def.id);
    categories[def.id] = block;
    totalAnnualCentiDays += block.reconciledCentiDays;
  }
  const orderedCategoryBlocks = ITEI_CATEGORIES.map((def) => categories[def.id]);
  const categoryGoals = {} as Record<ITEICategoryId, string>;
  for (const def of ITEI_CATEGORIES) {
    categoryGoals[def.id] = categories[def.id].reconciledCentiDays > 0 ? `${def.name}年度目标达成` : '';
  }

  return {
    documentRevision: overrides.documentRevision ?? 1,
    accountScope: overrides.accountScope ?? 'acct-test',
    yearKey: overrides.yearKey ?? 'year:2026',
    sessionEpoch: overrides.sessionEpoch ?? 1,
    sourceManifestHash: overrides.sourceManifestHash ?? 'hash-test',
    coverYear: overrides.coverYear ?? 2026,
    employeeName: overrides.employeeName ?? '测试工程师',
    department: overrides.department ?? '仪器仪表可靠性研究室',
    jobTitle: overrides.jobTitle ?? '高级工程师',
    coveredMonths: overrides.coveredMonths ?? [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12],
    missingMonths: overrides.missingMonths ?? [],
    totalAnnualCentiDays: overrides.totalAnnualCentiDays ?? totalAnnualCentiDays,
    goalsOverview: overrides.goalsOverview ?? '围绕年度重点任务统筹推进科研、支撑与标准工作。',
    categoryGoals: overrides.categoryGoals ?? categoryGoals,
    reportOverviewIntro: overrides.reportOverviewIntro ?? '年度各项工作按计划平稳推进并完成阶段目标。',
    reportOverviewPillars: overrides.reportOverviewPillars ?? '1）核心科研攻关稳步推进；2）标准化与测试支撑按期交付。',
    flagshipProjectIds: overrides.flagshipProjectIds ?? [],
    flagshipSupportAchievements:
      overrides.flagshipSupportAchievements ?? '支撑重点行业评估与专题报告编制工作，按期完成年度节点任务。',
    flagshipTechAchievements:
      overrides.flagshipTechAchievements ?? '完成检测系统架构升级与验证样机联调测试，关键性能指标达标。',
    categoryExecutionIntro: overrides.categoryExecutionIntro ?? {},
    categories,
    orderedCategoryBlocks,
    selfEvaluation:
      overrides.selfEvaluation ?? '全年履职到位，能够按质量与保密要求完成各项任务，跨团队协作效率持续提升。',
    effortDirections:
      overrides.effortDirections ??
      '1）深化底层可靠性机理研究；2）完善标准化验证与知识沉淀机制；3）加强跨室协同推进复杂项目。',
    suggestions: overrides.suggestions ?? '建议进一步强化测试平台共享预约与自动化数据归档能力。',
    nextYearMotto: overrides.nextYearMotto ?? DEFAULT_NEXT_YEAR_MOTTO,
  };
}

function reconstructSegmentRanges(deck: SlideDeckCompiled, segmentId: string, fullText: string) {
  const ranges: Array<{ start: number; end: number; totalLength: number; isContinuation: boolean }> = [];
  for (const slide of deck.slides) {
    for (const range of slide.contentRanges) {
      if (range.segmentId === segmentId) {
        ranges.push({
          start: range.start,
          end: range.end,
          totalLength: range.totalLength,
          isContinuation: range.isContinuation,
        });
      }
    }
  }
  let cursor = 0;
  let rebuilt = '';
  for (const r of ranges) {
    expect(r.totalLength).toBe(fullText.length);
    expect(r.start).toBe(cursor);
    expect(r.end).toBeGreaterThan(r.start);
    rebuilt += fullText.slice(r.start, r.end);
    cursor = r.end;
  }
  expect(cursor).toBe(fullText.length);
  expect(rebuilt).toBe(fullText);
  return ranges;
}

function assertDeckGeometryInvariants(deck: SlideDeckCompiled) {
  expect(deck.widthEmu).toBe(SLIDE_WIDTH_EMU);
  expect(deck.heightEmu).toBe(SLIDE_HEIGHT_EMU);
  expect(deck.widthPt).toBe(SLIDE_WIDTH_PT);
  expect(deck.heightPt).toBe(SLIDE_HEIGHT_PT);
  expect(deck.widthIn).toBeCloseTo(SLIDE_WIDTH_IN, 6);
  expect(deck.heightIn).toBeCloseTo(SLIDE_HEIGHT_IN, 6);
  expect(deck.totalSlides).toBe(deck.slides.length);
  // B5 T11 Old-vs-New: 省略空白 summary 页后最少 3 页（cover/toc/overview）
  expect(deck.totalSlides).toBeGreaterThanOrEqual(3);

  const EPS = 1e-4;
  for (let i = 0; i < deck.slides.length; i++) {
    const slide = deck.slides[i];
    expect(slide.slideNumber).toBe(i + 1);

    // 校验页码文本与 slideNumber 严格一致
    const pageNumBlocks = slide.textBlocks.filter((b) => b.role === 'page_number');
    expect(pageNumBlocks.length).toBeGreaterThanOrEqual(1);
    for (const pn of pageNumBlocks) {
      expect(pn.text.trim()).toBe(String(slide.slideNumber));
    }

    // 所有 textBlocks 在画布内
    for (const tb of slide.textBlocks) {
      expect(tb.rect.xIn).toBeGreaterThanOrEqual(-EPS);
      expect(tb.rect.yIn).toBeGreaterThanOrEqual(-EPS);
      expect(tb.rect.xIn + tb.rect.wIn).toBeLessThanOrEqual(SLIDE_WIDTH_IN + EPS);
      expect(tb.rect.yIn + tb.rect.hIn).toBeLessThanOrEqual(SLIDE_HEIGHT_IN + EPS);
      expect(tb.rect.wIn).toBeGreaterThan(0);
      expect(tb.rect.hIn).toBeGreaterThan(0);
    }

    // 所有 lines 在画布内
    for (const ln of slide.lines) {
      expect(ln.rect.xIn).toBeGreaterThanOrEqual(-EPS);
      expect(ln.rect.yIn).toBeGreaterThanOrEqual(-EPS);
      expect(ln.rect.xIn + ln.rect.wIn).toBeLessThanOrEqual(SLIDE_WIDTH_IN + EPS);
      expect(ln.rect.yIn + ln.rect.hIn).toBeLessThanOrEqual(SLIDE_HEIGHT_IN + EPS);
    }

    // 所有 tables 在画布内，且行高显式为正
    for (const tbl of slide.tables) {
      const totalH = getTableTotalHeightIn(tbl);
      expect(tbl.rect.xIn).toBeGreaterThanOrEqual(-EPS);
      expect(tbl.rect.yIn).toBeGreaterThanOrEqual(-EPS);
      expect(tbl.rect.xIn + tbl.rect.wIn).toBeLessThanOrEqual(SLIDE_WIDTH_IN + EPS);
      expect(tbl.rect.yIn + totalH).toBeLessThanOrEqual(SLIDE_HEIGHT_IN + EPS);
      expect(tbl.rows.length).toBeGreaterThan(0);
      for (const row of tbl.rows) {
        expect(row.rowHeightIn).toBeGreaterThan(0);
      }
    }

    // 重点业务页专项几何契约
    if (slide.pageType === 'business_detail') {
      expect(slide.reservedWhiteZone).toEqual(BUSINESS_RESERVED_WHITE_ZONE);
      const zone = BUSINESS_RESERVED_WHITE_ZONE;

      // 结论句起点 y = 1.15 in
      const conclusion = slide.textBlocks.find((b) => b.role === 'conclusion');
      expect(conclusion).toBeDefined();
      expect(conclusion!.rect.yIn).toBeCloseTo(1.15, 2);

      // B5 T11 Old-vs-New: 已移除左下阶段/工时亮点框，表格改为 2 列 [1.0, 11.28]，底边严格 <= 4.32 in
      const highlight = slide.textBlocks.find((b) => b.role === 'highlight');
      expect(highlight).toBeUndefined();

      for (const tbl of slide.tables) {
        expect(tbl.colWidthsIn).toEqual([1.0, 11.28]);
        const totalH = getTableTotalHeightIn(tbl);
        expect(tbl.rect.yIn + totalH).toBeLessThanOrEqual(4.32 + EPS);
        const tableRect: SlideBoxRectIn = {
          xIn: tbl.rect.xIn,
          yIn: tbl.rect.yIn,
          wIn: tbl.rect.wIn,
          hIn: totalH,
        };
        expect(rectsOverlap(tableRect, zone)).toBe(false);
      }

      // 没有任何 textBlock 或 line 与右下纯白禁入区重叠（含页脚与页码）
      for (const tb of slide.textBlocks) {
        expect(rectsOverlap(tb.rect, zone)).toBe(false);
      }
      for (const ln of slide.lines) {
        expect(rectsOverlap(ln.rect, zone)).toBe(false);
      }

      // 页脚不得与亮点框或禁入区重叠
      const footers = slide.textBlocks.filter((b) => b.role === 'footer' || b.role === 'page_number');
      for (const ft of footers) {
        expect(rectsOverlap(ft.rect, BUSINESS_HIGHLIGHT_BOX)).toBe(false);
        expect(rectsOverlap(ft.rect, zone)).toBe(false);
      }
    }
  }
}

describe('slideDeckModel — 宽度测量与字素簇安全换行', () => {
  it('区分 CJK、数字、窄拉丁、常规拉丁、宽拉丁（W/M/w/m）与粗体系数', () => {
    const narrowI = measureCharWidthEm('i');
    const narrowL = measureCharWidthEm('l');
    const digit = measureCharWidthEm('8');
    const normalA = measureCharWidthEm('a');
    const wideW = measureCharWidthEm('W');
    const wideM = measureCharWidthEm('M');
    const wideLowerW = measureCharWidthEm('w');
    const wideLowerM = measureCharWidthEm('m');
    const cjk = measureCharWidthEm('测');

    expect(narrowI).toBeLessThan(0.42);
    expect(narrowL).toBeLessThan(0.42);
    expect(digit).toBeGreaterThanOrEqual(0.5);
    expect(digit).toBeLessThanOrEqual(0.66);
    expect(normalA).toBeGreaterThan(narrowI);
    expect(wideW).toBeGreaterThanOrEqual(0.86);
    expect(wideM).toBeGreaterThanOrEqual(0.86);
    expect(wideLowerW).toBeGreaterThanOrEqual(0.8);
    expect(wideLowerM).toBeGreaterThanOrEqual(0.8);
    expect(cjk).toBeGreaterThanOrEqual(0.98);
    expect(cjk).toBeLessThanOrEqual(1.08);

    // 严禁将宽拉丁按 0.62em 统一估宽
    expect(measureTextWidthPt('WWWWMMMM', 10)).toBeGreaterThan(8 * 10 * 0.8);
    expect(measureTextWidthPt('测试文本', 12, true)).toBeGreaterThan(measureTextWidthPt('测试文本', 12, false));
  });

  it('组合重音字符 e\\u0301 不双倍计宽且换行不拆分字素簇', () => {
    const baseWidth = measureCharWidthEm('e');
    const combinedWidth = measureCharWidthEm('e\u0301');
    expect(combinedWidth).toBeCloseTo(baseWidth, 2);

    const sample = 'caf' + 'e\u0301'.repeat(20) + '检测';
    const lines = wrapTextToLines(sample, 45, 14, false);
    expect(lines.length).toBeGreaterThan(1);
    expect(lines.join('')).toBe(sample);
    for (const line of lines) {
      // 不允许出现孤立组合重音符号作为行首
      expect(line.startsWith('\u0301')).toBe(false);
    }
  });

  it('支持显式换行、代理对保护与中文行首行尾禁则', () => {
    const surrogate = '\u{1D54F}'; // 数学双线 X（UTF-16 代理对）
    const text = `甲乙丙丁${surrogate}${surrogate}${surrogate}\n第二行（开始）结束，后续。`;
    const lines = wrapTextToLines(text, 64, 14, false);
    expect(lines.length).toBeGreaterThan(2);

    // 代理对完整无孤立半代理
    for (const line of lines) {
      expect(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/.test(line)).toBe(false);
    }

    // 强制换行符保留独立段边界
    const hardSplit = wrapTextToLines('第一段\n\n第三段', 300, 14, false);
    expect(hardSplit).toEqual(['第一段', '', '第三段']);

    // 中文行首禁则：避免常见句读落在新行首
    const kinsokuText = '仪器仪表综合技术经济研究报告完成，系统稳定性达标。后续测试推进（一期）结束。';
    const kLines = wrapTextToLines(kinsokuText, 128, 14, false);
    expect(kLines.join('')).toBe(kinsokuText);
    for (let i = 1; i < kLines.length; i++) {
      const firstG = splitGraphemesForCheck(kLines[i])[0];
      expect(['，', '。', '；', '：', '、', '）', '》', '】']).not.toContain(firstG);
    }
  });

  it('极窄宽度仍保证至少推进 1 个字素簇，绝不死循环', () => {
    const text = 'WWWW测试e\u0301';
    const lines = wrapTextToLines(text, 1, 14, true);
    expect(lines.length).toBe(splitGraphemesForCheck(text).length);
    expect(lines.join('')).toBe(text);
  });
});

describe('slideDeckModel — P01 超长无标点/宽字符/标准号/组合字符与强制换行', () => {
  it('P01: 400 字和 500 字无标点长句、长项目名、WWWWMMMM、YY/T 0310-2025、组合字符、强制换行均完整续页无遗漏', () => {
    const long400 = `首400${'测'.repeat(392)}尾400`;
    expect(long400.length).toBe(400);

    const long500 = `首500${'试'.repeat(492)}尾500`;
    expect(long500.length).toBe(500);

    const edgeText =
      '开头WWWWMMMM标准YY/T 0310-2025组合e\u0301与\u{1D54F}\n第二行含强制换行与WWWWMMMM校验\n第三行末尾标记END';
    const manyNewlines = Array.from({ length: 14 }, (_, idx) => `强制换行第${idx + 1}行内容`).join('\n');
    const longTitle = `超长专名验证项目${'模'.repeat(65)}完整标题`;

    const seg400 = makeSegment({
      segmentId: 'seg-400',
      categoryId: 1,
      titlePrefix: '【长句四百字】',
      resolvedBodyText: long400,
      reconciledCentiDays: 1250,
      activeMonths: [1, 2, 3, 4],
    });
    const seg500 = makeSegment({
      segmentId: 'seg-500',
      categoryId: 1,
      titlePrefix: `【${longTitle}】`,
      resolvedBodyText: long500,
      reconciledCentiDays: 2375,
      activeMonths: [5, 6, 7, 8, 9],
    });
    const segEdge = makeSegment({
      segmentId: 'seg-edge',
      categoryId: 7,
      titlePrefix: '【标准与特殊字符】',
      resolvedBodyText: edgeText,
      reconciledCentiDays: 500,
      activeMonths: [10, 11, 12],
    });
    const segNewlines = makeSegment({
      segmentId: 'seg-nl',
      categoryId: 7,
      titlePrefix: '【跨页强制换行】',
      resolvedBodyText: manyNewlines,
      reconciledCentiDays: 300,
      activeMonths: [11, 12],
    });

    const doc = makeFinalizedDoc({
      1: {
        ...makeEmptyCategoryBlock(1),
        reconciledCentiDays: 3625,
        validItemCount: 2,
        segments: [seg400, seg500],
      },
      7: {
        ...makeEmptyCategoryBlock(7),
        reconciledCentiDays: 800,
        validItemCount: 2,
        segments: [segEdge, segNewlines],
      },
    });

    const deck = buildSlideDeckFromDocument(doc, { pptDensity: 'comprehensive' });
    assertDeckGeometryInvariants(deck);

    // 验证字符区间拼接 100% 完整无遗漏/重复
    const ranges400 = reconstructSegmentRanges(deck, 'seg-400', long400);
    const ranges500 = reconstructSegmentRanges(deck, 'seg-500', long500);
    reconstructSegmentRanges(deck, 'seg-edge', edgeText);
    const rangesNl = reconstructSegmentRanges(deck, 'seg-nl', manyNewlines);
    expect(rangesNl.length).toBeGreaterThan(1);

    expect(ranges400.length).toBeGreaterThanOrEqual(1);
    expect(ranges500.length).toBeGreaterThanOrEqual(1);

    // B5 T11 Old-vs-New: 2 列 ['序号', '工作内容']，无项目工时列；首行序号为 '1'，跨页续行标记 '（续）'
    const businessSlides = deck.slides.filter((s) => s.pageType === 'business_detail');
    const allSeg400Rows = businessSlides
      .flatMap((s) => s.tables.flatMap((t) => t.rows))
      .filter((r) => !r.isHeader && r.sourceSegmentId === 'seg-400');
    expect(allSeg400Rows.length).toBeGreaterThanOrEqual(1);
    expect(allSeg400Rows[0].cells).toHaveLength(2);
    expect(allSeg400Rows[0].cells[0].text).toBe('1');
    const allSegNlRows = businessSlides
      .flatMap((s) => s.tables.flatMap((t) => t.rows))
      .filter((r) => !r.isHeader && r.sourceSegmentId === 'seg-nl');
    expect(allSegNlRows.length).toBeGreaterThan(1);
    for (let i = 1; i < allSegNlRows.length; i++) {
      expect(allSegNlRows[i].cells).toHaveLength(2);
      expect(allSegNlRows[i].cells[0].text).toContain('（续）');
    }

    // 首尾标记与特殊字符串全部存在
    const fullRenderedText = businessSlides
      .flatMap((s) => s.tables.flatMap((t) => t.rows.flatMap((r) => r.cells.map((c) => c.text))))
      .join('\n');
    expect(fullRenderedText).toContain('首400');
    expect(fullRenderedText).toContain('尾400');
    expect(fullRenderedText).toContain('首500');
    expect(fullRenderedText).toContain('尾500');
    expect(fullRenderedText).toContain('YY/T 0310-2025');
    expect(fullRenderedText).toContain('WWWWMMMM');
    expect(fullRenderedText).toContain('e\u0301');
    expect(fullRenderedText).toContain('\u{1D54F}');
    expect(fullRenderedText).toContain('END');

    // 无空业务表格页
    for (const s of businessSlides) {
      const dataRows = s.tables.flatMap((t) => t.rows).filter((r) => !r.isHeader);
      expect(dataRows.length).toBeGreaterThan(0);
    }
  });
});

describe('slideDeckModel — P02 大量散活与跨 12 个月长项目动态分页', () => {
  it.each([15, 30, 60])('P02: 单类 %i 条独立散活与跨 12 个月长项目按实际行高动态分页且表头重复', (count) => {
    const scatterSegs: FinalizedSegmentSnapshot[] = [];
    let catSum = 0;
    for (let i = 1; i <= count; i++) {
      const days = 50; // 0.5 天
      catSum += days;
      scatterSegs.push(
        makeSegment({
          segmentId: `sc-${i}`,
          categoryId: 6,
          role: 'scattered_item',
          listIndexLabel: `（${i}）`,
          titlePrefix: `（${i}）运维巡检事项${i}`,
          resolvedBodyText: `完成实验室第${i}项例行维护与台账记录核对工作，设备状态正常并形成闭环记录。`,
          reconciledCentiDays: days,
          activeMonths: [((i - 1) % 12) + 1],
        }),
      );
    }

    const yearLongSeg = makeSegment({
      segmentId: 'year-long-1',
      categoryId: 1,
      role: 'project',
      titlePrefix: '【年度贯通重点课题】',
      resolvedBodyText: Array.from({ length: 12 }, (_, m) => `第${m + 1}月完成阶段节点推进与技术复核`).join('；'),
      clauses: Array.from({ length: 12 }, (_, m) =>
        makeClause(`yl:c${m}`, `第${m + 1}月完成阶段节点推进与技术复核`, [`M${String(m + 1).padStart(2, '0')}#actual.cat1.i0`]),
      ),
      reconciledCentiDays: 1200,
      activeMonths: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12],
      startPhase: '立项论证',
      currentPhase: '验收交付',
    });

    const doc = makeFinalizedDoc({
      1: {
        ...makeEmptyCategoryBlock(1),
        reconciledCentiDays: 1200,
        validItemCount: 1,
        segments: [yearLongSeg],
      },
      6: {
        ...makeEmptyCategoryBlock(6),
        reconciledCentiDays: catSum,
        validItemCount: count,
        segments: scatterSegs,
      },
    });

    const deck = buildSlideDeckFromDocument(doc, { pptDensity: 'comprehensive' });
    assertDeckGeometryInvariants(deck);

    // B5 T11 Old-vs-New: 续页必须重复两列表头 ['序号', '工作内容']
    const cat6Slides = deck.slides.filter((s) => s.pageType === 'business_detail' && s.categoryId === 6);
    expect(cat6Slides.length).toBeGreaterThan(1);
    for (const s of cat6Slides) {
      expect(s.tables.length).toBe(1);
      const headerRow = s.tables[0].rows[0];
      expect(headerRow.isHeader).toBe(true);
      expect(headerRow.cells.map((c) => c.text)).toEqual(['序号', '工作内容']);
    }

    // 每条散活与跨年长项目均完整重建（无项目工时列）
    for (const seg of [...scatterSegs, yearLongSeg]) {
      const rows = deck.slides
        .filter((s) => s.pageType === 'business_detail')
        .flatMap((s) => s.tables.flatMap((t) => t.rows))
        .filter((r) => !r.isHeader && r.sourceSegmentId === seg.segmentId);
      expect(rows.length).toBeGreaterThanOrEqual(1);
      for (const r of rows) {
        expect(r.cells).toHaveLength(2);
      }
      reconstructSegmentRanges(deck, seg.segmentId, seg.resolvedBodyText);
    }

    // 目录页引用的各章节起始页码与实际页码严格一致（空总结页时不含「末」目录项）
    const tocSlides = deck.slides.filter((s) => s.pageType === 'toc');
    expect(tocSlides.length).toBeGreaterThanOrEqual(1);
    const tocText = tocSlides.flatMap((s) => s.textBlocks.map((b) => b.text)).join('\n');
    const firstCat1 = deck.slides.find((s) => s.pageType === 'business_detail' && s.categoryId === 1)!;
    const firstCat6 = deck.slides.find((s) => s.pageType === 'business_detail' && s.categoryId === 6)!;
    const firstSummary = deck.slides.find((s) => s.pageType === 'summary');
    expect(tocText).toContain(`P${firstCat1.slideNumber}`);
    expect(tocText).toContain(`P${firstCat6.slideNumber}`);
    if (firstSummary) {
      expect(tocText).toContain(`P${firstSummary.slideNumber}`);
    } else {
      expect(tocText).not.toContain('总结评价与来年展望');
    }
  });
});

describe('slideDeckModel — P03 详述版与简报版、无项目调整分类手改稿与零天跳过', () => {
  it('P03: comprehensive 完整拼回全部正文含调整分类手改稿；briefing 按定稿顺序保留手改与代表作并记录选句', () => {
    const flagshipSeg = makeSegment({
      segmentId: 'seg-flag',
      entityId: 'ent-flag',
      categoryId: 1,
      titlePrefix: '【重点代表课题】',
      resolvedBodyText: '第一句立项调研；第二句形成3套原型方案；第三句完成指标验证并形成验收报告。',
      clauses: [
        makeClause('f:c0', '第一句立项调研'),
        makeClause('f:c1', '第二句形成3套原型方案'),
        makeClause('f:c2', '第三句完成指标验证并形成验收报告'),
      ],
      reconciledCentiDays: 1000,
    });

    const regularSeg = makeSegment({
      segmentId: 'seg-reg',
      entityId: 'ent-reg',
      categoryId: 3,
      titlePrefix: '【常规横向项目】',
      resolvedBodyText: '前期开展沟通交流；中期梳理需求清单；补充例行周会记录；最终完成2项技术报告交付并通过评审。',
      clauses: [
        makeClause('r:c0', '前期开展沟通交流'),
        makeClause('r:c1', '中期梳理需求清单'),
        makeClause('r:c2', '补充例行周会记录'),
        makeClause('r:c3', '最终完成2项技术报告交付并通过评审'),
      ],
      reconciledCentiDays: 600,
    });

    const customSeg = makeSegment({
      segmentId: 'seg-custom',
      entityId: 'ent-custom',
      categoryId: 5,
      titlePrefix: '【手改支撑事项】',
      resolvedBodyText: '这是用户人工精修确认的支撑工作表述；保留第二句说明背景与价值；补充第三句结语。',
      clauses: [
        makeClause('c:c0', '这是用户人工精修确认的支撑工作表述'),
        makeClause('c:c1', '保留第二句说明背景与价值'),
        makeClause('c:c2', '补充第三句结语'),
      ],
      isCustomOverridden: true,
      reconciledCentiDays: 400,
    });

    const adjustSeg = makeSegment({
      segmentId: 'seg-adj',
      categoryId: 8,
      role: 'category_adjustment',
      titlePrefix: '未列项工时说明',
      resolvedBodyText: '人工补充说明：含零散行政协调及未单列事务工时，共核定2天。',
      isCustomOverridden: true,
      reconciledCentiDays: 200,
    });

    const doc = makeFinalizedDoc(
      {
        1: {
          ...makeEmptyCategoryBlock(1),
          reconciledCentiDays: 1000,
          validItemCount: 1,
          segments: [flagshipSeg],
        },
        3: {
          ...makeEmptyCategoryBlock(3),
          reconciledCentiDays: 600,
          validItemCount: 1,
          segments: [regularSeg],
        },
        5: {
          ...makeEmptyCategoryBlock(5),
          reconciledCentiDays: 400,
          validItemCount: 1,
          segments: [customSeg],
        },
        8: {
          ...makeEmptyCategoryBlock(8),
          reconciledCentiDays: 200,
          nonProjectAdjustmentCentiDays: 200,
          validItemCount: 0,
          segments: [adjustSeg],
        },
      },
      {
        flagshipProjectIds: ['ent-flag'],
      },
    );

    const compDeck = buildSlideDeckFromDocument(doc, {
      pptDensity: 'comprehensive',
      nextYearMotto: NEXT_YEAR_MOTTOS[1],
      optionsRevision: 3,
    });
    assertDeckGeometryInvariants(compDeck);

    expect(compDeck.optionsRevision).toBe(3);
    expect(compDeck.nextYearMotto).toBe(NEXT_YEAR_MOTTOS[1]);
    // 零天类别 (2, 4, 6, 7) 必须跳过
    expect(compDeck.scope.skippedZeroCategoryIds).toEqual([2, 4, 6, 7]);
    expect(compDeck.scope.includedCategoryIds).toEqual([1, 3, 5, 8]);

    // 详述版拼回所有非空正文（含无项目调整分类手改稿）
    for (const seg of [flagshipSeg, regularSeg, customSeg, adjustSeg]) {
      reconstructSegmentRanges(compDeck, seg.segmentId, seg.resolvedBodyText);
    }

    // B5 T11 Old-vs-New: 仅保留完整版（无 briefing 密度筛句），100% 保留所有分句
    expect(compDeck.scope.density).toBe('comprehensive');
    expect(compDeck.scope.summaryNote.length).toBeGreaterThan(0);
    expect(compDeck.scope.selectedClauseIdsBySegment['seg-flag']).toEqual(['f:c0', 'f:c1', 'f:c2']);
    expect(compDeck.scope.selectedClauseIdsBySegment['seg-custom']).toEqual(['c:c0', 'c:c1', 'c:c2']);
    expect(compDeck.scope.selectedClauseIdsBySegment['seg-adj']).toEqual(['seg-adj:c0']);
    expect(compDeck.scope.selectedClauseIdsBySegment['seg-reg']).toEqual(['r:c0', 'r:c1', 'r:c2', 'r:c3']);

    // 当总结字段全部为空时省略 summary 页与「末」目录项
    const noSummaryDoc: FinalizedDocument = {
      ...doc,
      selfEvaluation: '',
      effortDirections: '',
      suggestions: '',
    };
    const noSummaryDeck = buildSlideDeckFromDocument(noSummaryDoc);
    expect(noSummaryDeck.slides.some((s) => s.pageType === 'summary')).toBe(false);

    // 若存在非空总结字段与方针，则在总结页末尾居中显示红色方针
    const withSummaryDoc: FinalizedDocument = {
      ...doc,
      selfEvaluation: '已完成年度目标核验。',
    };
    const summaryDeck = buildSlideDeckFromDocument(withSummaryDoc, {
      nextYearMotto: NEXT_YEAR_MOTTOS[2],
    });
    const lastSlide = summaryDeck.slides[summaryDeck.slides.length - 1];
    expect(lastSlide.pageType).toBe('summary');
    const mottoBlock = lastSlide.textBlocks.find((b) => b.role === 'motto');
    expect(mottoBlock).toBeDefined();
    expect(mottoBlock!.text).toBe(NEXT_YEAR_MOTTOS[2]);
    expect(mottoBlock!.colorHex).toBe(PPT_BRAND_COLORS.focalRed);

    // 封面母版标记与总览精确工时
    expect(compDeck.slides[0].pageType).toBe('cover');
    expect(compDeck.slides[0].useCoverBackground).toBe(true);
    const overviewSlide = compDeck.slides.find((s) => s.pageType === 'overview')!;
    const overviewConclusion = overviewSlide.textBlocks.find((b) => b.role === 'conclusion')!;
    expect(overviewConclusion.text).toContain('22');
  });
});

describe('slideDeckModel — P04 页序/零图表/敏感词与边界容错', () => {
  it('P04: 零天全空文档省略空白总结页与「末」目录项，仍生成完整合法的封面/目录/总览三页', () => {
    const emptyDoc = makeFinalizedDoc({}, {
      selfEvaluation: '',
      effortDirections: '',
      suggestions: '',
      flagshipSupportAchievements: '',
      flagshipTechAchievements: '',
    });
    const deck = buildSlideDeckFromDocument(emptyDoc);
    assertDeckGeometryInvariants(deck);
    expect(deck.slides.map((s) => s.pageType)).toEqual(['cover', 'toc', 'overview']);
    expect(deck.scope.includedCategoryIds).toEqual([]);
    expect(deck.scope.skippedZeroCategoryIds).toEqual([1, 2, 3, 4, 5, 6, 7, 8]);
  });

  it('生产源码 src/core/slideDeckModel.ts 零敏感词、零全角叹号、零 Emoji、零内联样式', () => {
    const srcPath = resolve(__dirname, '../src/core/slideDeckModel.ts');
    const content = readFileSync(srcPath, 'utf-8');

    const forbiddenStrings = ['\u9648\u5b9e', '23\u7403\u7ba1', '22\u8d85\u58f0', '\u5149\u5b50CT', '\uFF01', 'style='];
    for (const bad of forbiddenStrings) {
      expect(content.includes(bad)).toBe(false);
    }

    // 检查无常见 UI Emoji（Extended_Pictographic）
    expect(/\p{Extended_Pictographic}/u.test(content)).toBe(false);
  });

  it('P01/B2: 超长项目名跨页续行时追加“（续）”绝不覆盖或丢弃标题末尾字符', () => {
    // 构造一个极长且几乎填满每行宽度的项目名 + 极长正文，迫使触发空页续行拆分分支
    const nameChunks = Array.from({ length: 18 }, (_, i) => `智能传感模块测试平台_${String(i + 1).padStart(2, '0')}号`);
    const longTitle = nameChunks.join('');
    const bodyText = Array.from({ length: 32 }, (_, i) => `第${i + 1}阶段完成设备联调测试与指标验证记录并提交阶段评审报告。`).join('');
    const seg = makeSegment({
      segmentId: 'seg-long-title-b2',
      categoryId: 1,
      titlePrefix: longTitle,
      resolvedBodyText: bodyText,
      reconciledCentiDays: 1000,
      activeMonths: [1, 2, 3],
      sourceSpanIds: ['span-b2-1'],
    });
    const finalized = makeFinalizedDoc({
      1: {
        ...makeEmptyCategoryBlock(1),
        reconciledCentiDays: 1000,
        sharePermille: 1000,
        validItemCount: 1,
        introText: '推进超长项目名专项工作。',
        segments: [seg],
      },
    });

    const deck = buildSlideDeckFromDocument(finalized, {
      pptDensity: 'comprehensive',
      nextYearMotto: NEXT_YEAR_MOTTOS[0],
    });

    const bizSlides = deck.slides.filter((s) => s.pageType === 'business_detail' && s.categoryId === 1);
    expect(bizSlides.length).toBeGreaterThanOrEqual(2);

    // B5 T11 Old-vs-New: 2 列表格中 col 0 为序号 ('1' / '1（续）')，col 1 为工作内容（含完整长前缀）
    let firstRowWork = '';
    const contWorks: string[] = [];
    let firstSeq = '';
    const contSeqs: string[] = [];
    for (const s of bizSlides) {
      for (const t of s.tables) {
        for (const r of t.rows) {
          if (r.isHeader || r.sourceSegmentId !== 'seg-long-title-b2') continue;
          const seqText = r.cells[0]?.lines.join('') ?? '';
          const workText = r.cells[1]?.lines.join('') ?? '';
          if (!r.isContinuation) {
            firstSeq += seqText;
            firstRowWork += workText;
          } else {
            contSeqs.push(seqText);
            contWorks.push(workText);
          }
        }
      }
    }

    expect(firstSeq).toBe('1');
    for (const cs of contSeqs) {
      expect(cs).toContain('（续）');
    }
    const combinedWork = (firstRowWork + contWorks.join('')).replace(/\s+/g, '');
    const normalizedExpected = longTitle.replace(/\s+/g, '');
    expect(combinedWork).toContain(normalizedExpected);
  });
});
