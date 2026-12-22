import { describe, expect, it } from 'vitest';
import type {
  ArbitrationItem,
  DisambiguatedCluster,
  DisambiguationResult,
  ITEICategoryId,
  IdentitySlots,
  IngestionBundle,
  MonthlyReportParsed,
  OrphanedDraftReference,
  PersistedSegmentOverrideRecord,
  ProperNameMergeCandidate,
  RawWorkItem,
  UserMetaSupplement,
} from '../src/core/contract';
import { buildSourceSpanIndex } from '../src/core/ingest';
import { WorkdayConservationError } from '../src/core/workdays';
import {
  WorkbenchHistoryController,
  adoptAllRecommendedCandidates,
  adoptMergeCandidate,
  canonicalCannotLinkPair,
  changeEntityCategory,
  computeEntitySpanSignature,
  createEntityPartitionFromDisambiguation,
  manualMergeEntities,
  previewManualMerge,
  pruneInvalidatedArbitrationSelections,
  reconcileLedgerCoreFromPartition,
  renameEntity,
  revertAdoptedCandidate,
  selectPartitionArbitrationOption,
  unmergeEntityToAtomicSpans,
} from '../src/core/entityPartition';

const TEST_META: UserMetaSupplement = {
  year: 2026,
  employeeName: '林远航',
  department: '传感与仪器中心',
  jobTitle: '工程师',
};

function makeActualSpan(params: {
  spanId: string;
  month: number;
  categoryId: ITEICategoryId;
  itemIndex: number;
  titleHint?: string;
  cleanedText: string;
  itemizedCentiDays: number | null;
  cellCentiDays: number;
  isTruncatedFragment?: boolean;
}): RawWorkItem {
  const cellRef = `B${2 + params.categoryId}`;
  return {
    spanId: params.spanId,
    month: params.month,
    sheetName: 'Sheet1',
    cellRef,
    section: 'actual',
    categoryId: params.categoryId,
    itemIndex: params.itemIndex,
    rawText: params.cleanedText,
    cleanedText: params.cleanedText,
    ...(params.titleHint ? { extractedTitleHint: params.titleHint } : {}),
    itemizedDays: params.itemizedCentiDays !== null ? params.itemizedCentiDays / 100 : null,
    itemizedCentiDays: params.itemizedCentiDays,
    categoryCellDays: params.cellCentiDays / 100,
    categoryCellCentiDays: params.cellCentiDays,
    isTruncatedFragment: params.isTruncatedFragment ?? false,
    fileHash: `hash_m${params.month}`,
    rawCellText: params.cleanedText,
    rawStart: 0,
    rawEnd: params.cleanedText.length,
  };
}

function makeReport(
  month: number,
  cellCentiByCat: Partial<Record<ITEICategoryId, number>>,
  actualItems: RawWorkItem[],
  planItems: RawWorkItem[] = [],
): MonthlyReportParsed {
  const categoryActualCentiDays: Record<ITEICategoryId, number> = {
    1: 0,
    2: 0,
    3: 0,
    4: 0,
    5: 0,
    6: 0,
    7: 0,
    8: 0,
  };
  const categoryActualDays: Record<ITEICategoryId, number> = {
    1: 0,
    2: 0,
    3: 0,
    4: 0,
    5: 0,
    6: 0,
    7: 0,
    8: 0,
  };
  const categoryItemizedSumCentiDays: Record<ITEICategoryId, number | null> = {
    1: null,
    2: null,
    3: null,
    4: null,
    5: null,
    6: null,
    7: null,
    8: null,
  };
  const categoryItemizedSumDays: Record<ITEICategoryId, number | null> = {
    1: null,
    2: null,
    3: null,
    4: null,
    5: null,
    6: null,
    7: null,
    8: null,
  };

  for (const cid of [1, 2, 3, 4, 5, 6, 7, 8] as ITEICategoryId[]) {
    const centi = cellCentiByCat[cid] ?? 0;
    categoryActualCentiDays[cid] = centi;
    categoryActualDays[cid] = centi / 100;
    const catMarked = actualItems.filter(
      (i) => i.categoryId === cid && i.itemizedCentiDays !== null && i.itemizedCentiDays !== undefined,
    );
    if (catMarked.length > 0) {
      const sum = catMarked.reduce((acc, i) => acc + (i.itemizedCentiDays ?? 0), 0);
      categoryItemizedSumCentiDays[cid] = sum;
      categoryItemizedSumDays[cid] = sum / 100;
    }
  }

  const totalCenti = Object.values(categoryActualCentiDays).reduce((a, b) => a + b, 0);

  return {
    month,
    yearHint: 2026,
    filename: `monthly_0${month}.xlsx`,
    employeeName: '林远航',
    periodText: `2026年${month}月`,
    monthSource: 'sheet_period',
    yearSource: 'sheet_period',
    fileHash: `hash_m${month}`,
    sheetName: 'Sheet1',
    categoryActualDays,
    categoryActualCentiDays,
    categoryItemizedSumDays,
    categoryItemizedSumCentiDays,
    reportedTotalDays: totalCenti / 100,
    reportedTotalCentiDays: totalCenti,
    computedCategorySumDays: totalCenti / 100,
    computedCategorySumCentiDays: totalCenti,
    hasFormulaOnTotal: true,
    actualItems,
    planItems,
    projectRows: [],
    ipRows: [],
    anomalies: [],
  };
}

function buildE05AndH04Fixture(): {
  bundle: IngestionBundle;
  disambiguation: DisambiguationResult;
  candidates: ProperNameMergeCandidate[];
  identitySlotsBySpanId: Record<string, IdentitySlots>;
} {
  // Month 5 Cat 6 (book = 700, marked sum = 500 -> 200 non-project adjustment stays in Cat 6!)
  const sMdesM5Cat6 = makeActualSpan({
    spanId: 'M05#h_hash5#s_Sheet1#actual.B8.cat6.i0',
    month: 5,
    categoryId: 6,
    itemIndex: 0,
    titleHint: '医疗装备数据调研',
    cleanedText: '医疗装备数据调研：确定数据指标227项与采集方案',
    itemizedCentiDays: 300,
    cellCentiDays: 700,
  });
  const sWebM5Cat6 = makeActualSpan({
    spanId: 'M05#h_hash5#s_Sheet1#actual.B8.cat6.i1',
    month: 5,
    categoryId: 6,
    itemIndex: 1,
    titleHint: '部门网站架构',
    cleanedText: '部门网站架构：梳理门户栏目结构',
    itemizedCentiDays: 200,
    cellCentiDays: 700,
  });

  // Month 6 Cat 5 (MDES cross-category span in Cat 5, book = 400, marked = 400)
  const sMdesM6Cat5 = makeActualSpan({
    spanId: 'M06#h_hash6#s_Sheet1#actual.B7.cat5.i0',
    month: 6,
    categoryId: 5,
    itemIndex: 0,
    titleHint: '医疗装备行业数据调研',
    cleanedText: '医疗装备行业数据调研：推进进出口与注册证原型设计',
    itemizedCentiDays: 400,
    cellCentiDays: 400,
  });

  // Month 6 Cat 6 (MDES formal name in SAME month 6 as sMdesM6Cat5, so Month 6 has spans from BOTH Cat 5 and Cat 6!)
  const sMdesM6Cat6 = makeActualSpan({
    spanId: 'M06#h_hash6#s_Sheet1#actual.B8.cat6.i0',
    month: 6,
    categoryId: 6,
    itemIndex: 0,
    titleHint: '医疗器械产业数据系统（MDES）',
    cleanedText: '医疗器械产业数据系统（MDES）：完成HS编码检索与数据库部署',
    itemizedCentiDays: 600,
    cellCentiDays: 600,
  });

  // Month 7 Cat 1 (H04: 4 marked items [200, 300, 500, 200] = 1200 vs book 500!)
  const sH04A = makeActualSpan({
    spanId: 'M07#h_hash7#s_Sheet1#actual.B3.cat1.i0',
    month: 7,
    categoryId: 1,
    itemIndex: 0,
    titleHint: '高温传感器课题A',
    cleanedText: '高温传感器课题A：完成标定实验',
    itemizedCentiDays: 200,
    cellCentiDays: 500,
  });
  const sH04B = makeActualSpan({
    spanId: 'M07#h_hash7#s_Sheet1#actual.B3.cat1.i1',
    month: 7,
    categoryId: 1,
    itemIndex: 1,
    titleHint: '高温传感器课题B',
    cleanedText: '高温传感器课题B：完成热冲击测试',
    itemizedCentiDays: 300,
    cellCentiDays: 500,
  });
  const sH04C = makeActualSpan({
    spanId: 'M07#h_hash7#s_Sheet1#actual.B3.cat1.i2',
    month: 7,
    categoryId: 1,
    itemIndex: 2,
    titleHint: '高温传感器课题C',
    cleanedText: '高温传感器课题C：完成振动老化测试',
    itemizedCentiDays: 500,
    cellCentiDays: 500,
  });
  const sH04D = makeActualSpan({
    spanId: 'M07#h_hash7#s_Sheet1#actual.B3.cat1.i3',
    month: 7,
    categoryId: 1,
    itemIndex: 3,
    titleHint: '高温传感器课题D',
    cleanedText: '高温传感器课题D：完成寿命评估报告',
    itemizedCentiDays: 200,
    cellCentiDays: 500,
  });

  const planBridgeM5: RawWorkItem = {
    spanId: 'M05#h_hash5#s_Sheet1#plan.B18.cat6.i0',
    month: 5,
    sheetName: 'Sheet1',
    cellRef: 'B18',
    section: 'plan',
    categoryId: 6,
    itemIndex: 0,
    rawText: '推进医疗器械产业数据系统（MDES）原型设计',
    cleanedText: '推进医疗器械产业数据系统（MDES）原型设计',
    itemizedDays: null,
    itemizedCentiDays: null,
    categoryCellDays: 10,
    categoryCellCentiDays: 1000,
    isTruncatedFragment: false,
  };

  const rep5 = makeReport(5, { 6: 700 }, [sMdesM5Cat6, sWebM5Cat6], [planBridgeM5]);
  const rep6 = makeReport(6, { 5: 400, 6: 600 }, [sMdesM6Cat5, sMdesM6Cat6]);
  const rep7 = makeReport(7, { 1: 500 }, [sH04A, sH04B, sH04C, sH04D]);
  const reports = [rep5, rep6, rep7];

  const bundle: IngestionBundle = {
    year: 2026,
    employeeName: '林远航',
    coveredMonths: [5, 6, 7],
    missingMonths: [1, 2, 3, 4, 8, 9, 10, 11, 12],
    reports,
    sourceSpanIndex: buildSourceSpanIndex(reports),
    allAnomalies: [],
  };

  const allSpans = [sMdesM5Cat6, sWebM5Cat6, sMdesM6Cat5, sMdesM6Cat6, sH04A, sH04B, sH04C, sH04D];
  const baseClusters: DisambiguatedCluster[] = allSpans.map((sp, idx) => ({
    projectId: `ent_init_${idx + 1}`,
    canonicalName: sp.extractedTitleHint ?? sp.cleanedText,
    ...(sp.spanId === sMdesM6Cat6.spanId ? { shortCode: 'MDES' } : {}),
    aliases: [sp.extractedTitleHint ?? sp.cleanedText],
    primaryCategoryId: sp.categoryId,
    observedCategories: [sp.categoryId],
    childProjectIds: [],
    confidence: 0.95,
    actualSpans: [sp],
    planBridgeSpans: sp.spanId === sMdesM5Cat6.spanId ? [planBridgeM5] : [],
    mergeRationale: '初始独立条目',
  }));

  const mdesCandidate: ProperNameMergeCandidate = {
    candidateId: 'cand_mdes_all',
    entityIds: ['ent_init_1', 'ent_init_3', 'ent_init_4'],
    memberSpanIds: [sMdesM5Cat6.spanId, sMdesM6Cat5.spanId, sMdesM6Cat6.spanId].sort(),
    planBridgeSpanIds: [planBridgeM5.spanId],
    leftLabel: '医疗装备数据调研',
    rightLabel: '医疗器械产业数据系统（MDES）',
    recommendedCanonicalName: '医疗器械产业数据系统（MDES）',
    recommendedShortCode: 'MDES',
    recommendedCategoryId: 6,
    observedCategories: [5, 6],
    confidence: 0.94,
    highConfidencePrecheck: true,
    isAmbiguousCompetingAnchor: false,
    competingCandidateIds: [],
    matchKinds: ['domain_family_alias', 'plan_bridge'],
    rationale: '医疗装备数据调研演进为医疗器械产业数据系统（MDES）',
    conflictReasons: [],
    evidenceQuotes: [],
  };

  // Hard-conflicting candidate (e.g. topic A vs topic B with conflicting topic numbers) that batch-accept MUST reject
  const hardConflictCandidate: ProperNameMergeCandidate = {
    candidateId: 'cand_conflict_ab',
    entityIds: ['ent_init_5', 'ent_init_6'],
    memberSpanIds: [sH04A.spanId, sH04B.spanId].sort(),
    planBridgeSpanIds: [],
    leftLabel: '高温传感器课题A',
    rightLabel: '高温传感器课题B',
    recommendedCanonicalName: '高温传感器课题',
    recommendedCategoryId: 1,
    observedCategories: [1],
    confidence: 0.91,
    highConfidencePrecheck: true,
    isAmbiguousCompetingAnchor: false,
    competingCandidateIds: [],
    matchKinds: ['edit_distance_proper_name'],
    rationale: '疑似相近标题',
    conflictReasons: [],
    evidenceQuotes: [],
  };

  const identitySlotsBySpanId: Record<string, IdentitySlots> = {};
  for (const sp of allSpans) {
    identitySlotsBySpanId[sp.spanId] = {
      normalizedTitle: sp.extractedTitleHint ?? sp.cleanedText,
      strippedStem: sp.extractedTitleHint ?? sp.cleanedText,
      projectYears: [],
      topicNumbers:
        sp.spanId === sH04A.spanId
          ? ['课题1']
          : sp.spanId === sH04B.spanId
            ? ['课题2']
            : [],
      standardCodes: [],
      modelSpecs: [],
      phaseStages: [],
      distinctiveEnglishCodes: sp.spanId === sMdesM6Cat6.spanId ? ['MDES'] : [],
      isProperName: true,
    };
  }

  const arbitrations: ArbitrationItem[] = [
    {
      id: 'arb-hours-m05-cat6',
      kind: 'HOURS_CONFLICT',
      title: '5月平台运维账实工时不一致（分项 5 天 vs C列 7 天）',
      summary: '',
      confidence: 0.92,
      month: 5,
      categoryId: 6,
      evidenceSpans: [sMdesM5Cat6.spanId, sWebM5Cat6.spanId],
      evidenceQuotes: [],
      options: [
        {
          optionId: 'itemized',
          label: '分项 5 天',
          description: '',
          payload: { mode: 'itemized', centiDays: 500, days: 5, month: 5, categoryId: 6 },
        },
        {
          optionId: 'cell',
          label: 'C列 7 天',
          description: '',
          payload: { mode: 'cell', centiDays: 700, days: 7, month: 5, categoryId: 6 },
        },
      ],
      recommendedOptionId: 'cell',
      selectedOptionId: 'cell',
    },
    {
      id: 'arb-hours-m07-cat1',
      kind: 'HOURS_CONFLICT',
      title: '7月纵向项目账实工时不一致（分项 12 天 vs C列 5 天）',
      summary: '',
      confidence: 0.92,
      month: 7,
      categoryId: 1,
      evidenceSpans: [sH04A.spanId, sH04B.spanId, sH04C.spanId, sH04D.spanId],
      evidenceQuotes: [],
      options: [
        {
          optionId: 'itemized',
          label: '分项 12 天',
          description: '',
          payload: { mode: 'itemized', centiDays: 1200, days: 12, month: 7, categoryId: 1 },
        },
        {
          optionId: 'cell',
          label: 'C列 5 天',
          description: '',
          payload: { mode: 'cell', centiDays: 500, days: 5, month: 7, categoryId: 1 },
        },
      ],
      recommendedOptionId: 'itemized',
      selectedOptionId: 'itemized',
    },
    {
      id: 'arb-drift-mdes',
      kind: 'CATEGORY_DRIFT',
      title: 'MDES跨类别游移归口',
      summary: '',
      confidence: 0.94,
      categoryId: 6,
      projectId: 'ent_init_4',
      evidenceSpans: [sMdesM5Cat6.spanId, sMdesM6Cat5.spanId, sMdesM6Cat6.spanId],
      evidenceQuotes: [],
      options: [
        {
          optionId: 'cat_6',
          label: '（6）实验室和平台运维（推荐）',
          description: '',
          payload: { categoryId: 6 },
        },
        {
          optionId: 'cat_5',
          label: '（5）政府支撑',
          description: '',
          payload: { categoryId: 5 },
        },
      ],
      recommendedOptionId: 'cat_6',
      selectedOptionId: 'cat_6',
    },
  ];

  const disambiguation: DisambiguationResult = {
    clusters: baseClusters,
    baseClusters,
    mergeCandidates: [mdesCandidate, hardConflictCandidate],
    identitySlotsBySpanId,
    discardedSpanIds: [],
    arbitrations,
  };

  return {
    bundle,
    disambiguation,
    candidates: [mdesCandidate, hardConflictCandidate],
    identitySlotsBySpanId,
  };
}

describe('src/core/entityPartition.ts — Single-Authority EntityPartitionState & 30-Step Undo/Redo (E05, H04, D04)', () => {
  it('E05: keeps manual MDES category change (Cat 6 -> Cat 5) strictly above stale CATEGORY_DRIFT and 全部采纳推荐口径, preserves plan bridges & drift evidence, and blocks re-merging after 一键拆散 via cannotLinkPairs', () => {
    const { bundle, disambiguation, candidates, identitySlotsBySpanId } = buildE05AndH04Fixture();
    let partition = createEntityPartitionFromDisambiguation({ bundle, disambiguation });
    expect(partition.orderedEntityIds).toHaveLength(8);

    // 1. Adopt MDES candidate -> merges 3 MDES spans into 1 entity in Cat 6, preserving planBridgeSpanIds and observedCategories [5, 6]
    const adoptRes = adoptMergeCandidate(partition, candidates[0], { identitySlotsBySpanId });
    expect(adoptRes.ok).toBe(true);
    partition = adoptRes.partition;
    expect(partition.orderedEntityIds).toHaveLength(6);

    const mdesEntity = Object.values(partition.entitiesById).find((e) => e.shortCode === 'MDES')!;
    expect(mdesEntity).toBeDefined();
    expect(mdesEntity.categoryId).toBe(6);
    expect(mdesEntity.observedCategories).toEqual([5, 6]);
    expect(mdesEntity.planBridgeSpanIds).toEqual(['M05#h_hash5#s_Sheet1#plan.B18.cat6.i0']);

    // 2. Manually move MDES from Cat 6 -> Cat 5, then click 全部采纳推荐口径
    // Even though arb-drift-mdes recommends cat_6, manual category lock MUST win and NOT jump back to Cat 6!
    partition = changeEntityCategory(partition, mdesEntity.entityId, 5);
    let selectedOptions: Record<string, string> = {};

    const batchAccept1 = adoptAllRecommendedCandidates({
      partition,
      candidates,
      arbitrations: disambiguation.arbitrations,
      selectedOptions,
      identitySlotsBySpanId,
    });
    partition = batchAccept1.partition;
    selectedOptions = batchAccept1.selectedOptions;

    // Hard-conflicting candidate cand_conflict_ab (课题1 vs 课题2) was vetoed by batch accept!
    expect(batchAccept1.skippedCandidateIds).toContain('cand_conflict_ab');
    const mdesAfterBatch = partition.entitiesById[mdesEntity.entityId];
    expect(mdesAfterBatch.categoryId).toBe(5);
    expect(mdesAfterBatch.manualCategoryLocked).toBe(true);

    // Reconcile ledger: MDES (300 + 400 + 600 = 1300 CentiDays) is in Cat 5, while M05 Cat 6 non-project adjustment (200 CentiDays) stays in Cat 6!
    const ledgerAfterCatMove = reconcileLedgerCoreFromPartition({
      bundle,
      partition,
      arbitrations: disambiguation.arbitrations,
      selectedOptions,
      meta: TEST_META,
    });
    expect(ledgerAfterCatMove.categories[5].projects.map((p) => p.shortCode)).toContain('MDES');
    expect(ledgerAfterCatMove.categories[5].reconciledCentiDays).toBe(1300);
    expect(ledgerAfterCatMove.categories[6].nonProjectAdjustmentCentiDays).toBe(200);
    // Website (200) + Cat 6 adjustment (200) = 400 in Cat 6
    expect(ledgerAfterCatMove.categories[6].reconciledCentiDays).toBe(400);

    // Same-month cross-category spans (Month 6 has B7.cat5 AND B8.cat6 in MDES) preserve per-span original categories on monthlyMatrix[6] without letting mSpans[0] represent the whole month (§4.4 L235)
    const mdesProj = ledgerAfterCatMove.categories[5].projects.find((p) => p.shortCode === 'MDES')!;
    expect(mdesProj.monthlyMatrix[6].sourceSpanIds).toHaveLength(2);
    expect(mdesProj.monthlyMatrix[6].originalCategoryIds).toEqual([5, 6]);
    expect(mdesProj.monthlyMatrix[6].originalCategoryId).toBeUndefined();
    expect(mdesProj.monthlyMatrix[6].originalCategoryBySpanId).toEqual({
      'M06#h_hash6#s_Sheet1#actual.B7.cat5.i0': 5,
      'M06#h_hash6#s_Sheet1#actual.B8.cat6.i0': 6,
    });

    // 3. One-click unmerge (一键拆散) on MDES -> restores all 3 original atomic entities in locked (month, cat, cell, item) order with exact per-span hours and records pairwise cannotLinkPairs!
    const unmergeRes = unmergeEntityToAtomicSpans(partition, mdesEntity.entityId, bundle);
    expect(unmergeRes.ok).toBe(true);
    partition = unmergeRes.partition;
    expect(partition.orderedEntityIds).toHaveLength(8);
    expect(partition.cannotLinkPairs).toContain(
      canonicalCannotLinkPair(
        'M05#h_hash5#s_Sheet1#actual.B8.cat6.i0',
        'M06#h_hash6#s_Sheet1#actual.B7.cat5.i0',
      ),
    );
    expect(partition.cannotLinkPairs).toContain(
      canonicalCannotLinkPair(
        'M05#h_hash5#s_Sheet1#actual.B8.cat6.i0',
        'M06#h_hash6#s_Sheet1#actual.B8.cat6.i0',
      ),
    );

    const ledgerUnmerged = reconcileLedgerCoreFromPartition({
      bundle,
      partition,
      arbitrations: disambiguation.arbitrations,
      selectedOptions,
      meta: TEST_META,
    });
    expect(
      ledgerUnmerged.allocatedCentiDaysBySpanId?.['M05#h_hash5#s_Sheet1#actual.B8.cat6.i0'],
    ).toBe(300);
    expect(
      ledgerUnmerged.allocatedCentiDaysBySpanId?.['M06#h_hash6#s_Sheet1#actual.B7.cat5.i0'],
    ).toBe(400);
    expect(
      ledgerUnmerged.allocatedCentiDaysBySpanId?.['M06#h_hash6#s_Sheet1#actual.B8.cat6.i0'],
    ).toBe(600);

    // 4. Running 全部采纳推荐口径 again MUST NOT re-merge the unmerged MDES items!
    const batchAccept2 = adoptAllRecommendedCandidates({
      partition,
      candidates,
      arbitrations: disambiguation.arbitrations,
      selectedOptions,
      identitySlotsBySpanId,
    });
    expect(batchAccept2.partition.orderedEntityIds).toHaveLength(8);
    expect(batchAccept2.adoptedCandidateIds).toHaveLength(0);

    // 5. Explicit manual merge by user clears cannotLinkPairs between the selected items
    const splitMdesIds = batchAccept2.partition.orderedEntityIds.filter((eid) => {
      const ent = batchAccept2.partition.entitiesById[eid];
      return ent.memberSpanIds.some((sid) =>
        [
          'M05#h_hash5#s_Sheet1#actual.B8.cat6.i0',
          'M06#h_hash6#s_Sheet1#actual.B7.cat5.i0',
        ].includes(sid),
      );
    });
    const preview = previewManualMerge(batchAccept2.partition, splitMdesIds, bundle, {
      arbitrations: disambiguation.arbitrations,
      selectedOptions,
    });
    expect(preview.previewTotalCentiDays).toBe(700);
    expect(preview.crossCategoryMove).toBe(true);

    const manualMerged = manualMergeEntities(batchAccept2.partition, splitMdesIds, bundle, {
      targetCanonicalName: '医疗装备专题合并项',
      targetCategoryId: 5,
    });
    expect(manualMerged.ok).toBe(true);
    expect(
      manualMerged.partition.cannotLinkPairs.includes(
        canonicalCannotLinkPair(
          'M05#h_hash5#s_Sheet1#actual.B8.cat6.i0',
          'M06#h_hash6#s_Sheet1#actual.B7.cat5.i0',
        ),
      ),
    ).toBe(false);
  });

  it('§4.4 Revert Suggested Merge: blocks blind overwrite when merged entity membership diverged and reports exact diff', () => {
    const { bundle, disambiguation, candidates, identitySlotsBySpanId } = buildE05AndH04Fixture();
    let partition = createEntityPartitionFromDisambiguation({ bundle, disambiguation });
    const adopted = adoptMergeCandidate(partition, candidates[0], { identitySlotsBySpanId });
    expect(adopted.ok).toBe(true);
    partition = adopted.partition;

    const mdesId = Object.values(partition.entitiesById).find((e) => e.shortCode === 'MDES')!.entityId;
    const webId = Object.values(partition.entitiesById).find((e) =>
      e.canonicalName.includes('部门网站架构'),
    )!.entityId;

    // Now manually merge Website into MDES so MDES membership diverges from cand_mdes_all's snapshot!
    const diverged = manualMergeEntities(partition, [mdesId, webId], bundle, {
      targetCanonicalName: 'MDES与门户联建',
    });
    expect(diverged.ok).toBe(true);
    partition = diverged.partition;

    const revertDiverged = revertAdoptedCandidate(partition, 'cand_mdes_all');
    expect(revertDiverged.ok).toBe(false);
    if (!revertDiverged.ok) {
      expect(revertDiverged.reason).toBe('membership_diverged');
      expect(revertDiverged.addedSpanIds).toEqual(['M05#h_hash5#s_Sheet1#actual.B8.cat6.i1']);
    }
  });

  it('H04 & D04: scales [2, 3, 5, 2] to book 500 ([83, 125, 209, 83]) without negative adjustments, keeps other cells invariant, preserves lower-hours choice across batch-accept, and enforces 30-step atomic Undo/Redo + new-edit redo clearing', () => {
    const { bundle, disambiguation, candidates, identitySlotsBySpanId } = buildE05AndH04Fixture();
    const initialPartition = createEntityPartitionFromDisambiguation({ bundle, disambiguation });

    interface HistoryDomainSnapshot {
      partition: typeof initialPartition;
      selectedOptions: Record<string, string>;
      confirmedArbitrations: Record<string, string>;
      segmentOverrides: Record<string, PersistedSegmentOverrideRecord>;
      orphanedDrafts: OrphanedDraftReference[];
    }

    const history = new WorkbenchHistoryController<HistoryDomainSnapshot>({ maxSteps: 30 });
    let state: HistoryDomainSnapshot = {
      partition: initialPartition,
      selectedOptions: {},
      confirmedArbitrations: {},
      segmentOverrides: {},
      orphanedDrafts: [],
    };

    const commitCommand = (mutator: (prev: HistoryDomainSnapshot) => HistoryDomainSnapshot): void => {
      const next = mutator(structuredClone(state));
      // Verify 5-layer conservation BEFORE accepting command!
      reconcileLedgerCoreFromPartition({
        bundle,
        partition: next.partition,
        arbitrations: disambiguation.arbitrations,
        selectedOptions: next.selectedOptions,
        meta: TEST_META,
      });
      history.recordConfirmedCommand(state);
      state = next;
    };

    // Baseline M05 allocations before touching M07 hours option
    const baselineLedger = reconcileLedgerCoreFromPartition({
      bundle,
      partition: state.partition,
      arbitrations: disambiguation.arbitrations,
      selectedOptions: state.selectedOptions,
      meta: TEST_META,
    });
    const m05AllocBefore = {
      s1: baselineLedger.allocatedCentiDaysBySpanId?.['M05#h_hash5#s_Sheet1#actual.B8.cat6.i0'],
      s2: baselineLedger.allocatedCentiDaysBySpanId?.['M05#h_hash5#s_Sheet1#actual.B8.cat6.i1'],
    };

    // 1. User actively picks lower book 5 days ('cell') on Month 7 Cat 1 ([2, 3, 5, 2] = 12d -> 5d = 500 CentiDays)
    commitCommand((prev) => {
      const nextSel = selectPartitionArbitrationOption({
        partition: prev.partition,
        arbitrations: disambiguation.arbitrations,
        selectedOptions: prev.selectedOptions,
        confirmedArbitrations: prev.confirmedArbitrations,
        arbitrationId: 'arb-hours-m07-cat1',
        optionId: 'cell',
        bundle,
      });
      return {
        ...prev,
        partition: nextSel.partition,
        selectedOptions: nextSel.selectedOptions,
        confirmedArbitrations: nextSel.confirmedArbitrations,
      };
    });

    const ledgerBook5 = reconcileLedgerCoreFromPartition({
      bundle,
      partition: state.partition,
      arbitrations: disambiguation.arbitrations,
      selectedOptions: state.selectedOptions,
      meta: TEST_META,
    });
    expect([
      ledgerBook5.allocatedCentiDaysBySpanId?.['M07#h_hash7#s_Sheet1#actual.B3.cat1.i0'],
      ledgerBook5.allocatedCentiDaysBySpanId?.['M07#h_hash7#s_Sheet1#actual.B3.cat1.i1'],
      ledgerBook5.allocatedCentiDaysBySpanId?.['M07#h_hash7#s_Sheet1#actual.B3.cat1.i2'],
      ledgerBook5.allocatedCentiDaysBySpanId?.['M07#h_hash7#s_Sheet1#actual.B3.cat1.i3'],
    ]).toEqual([83, 125, 209, 83]);
    expect(ledgerBook5.categories[1].reconciledCentiDays).toBe(500);
    expect(ledgerBook5.categories[1].nonProjectAdjustmentCentiDays).toBe(0);
    // Unrelated M05 allocations are 100% invariant!
    expect({
      s1: ledgerBook5.allocatedCentiDaysBySpanId?.['M05#h_hash5#s_Sheet1#actual.B8.cat6.i0'],
      s2: ledgerBook5.allocatedCentiDaysBySpanId?.['M05#h_hash5#s_Sheet1#actual.B8.cat6.i1'],
    }).toEqual(m05AllocBefore);

    // 2. Batch-accept MUST NOT overwrite user's explicit lower-hours choice ('cell' = 500 on arb-hours-m07-cat1)!
    commitCommand((prev) => {
      const accepted = adoptAllRecommendedCandidates({
        partition: prev.partition,
        candidates,
        arbitrations: disambiguation.arbitrations,
        selectedOptions: prev.selectedOptions,
        confirmedArbitrations: prev.confirmedArbitrations,
        identitySlotsBySpanId,
      });
      return {
        ...prev,
        partition: accepted.partition,
        selectedOptions: accepted.selectedOptions,
      };
    });
    expect(state.selectedOptions['arb-hours-m07-cat1']).toBe('cell');

    // 3. Cross-category merge sH04A (Cat 1, 83) + sWebM5Cat6 (Cat 6, 200) into Cat 3 -> original cell allocations [83, 125, 209, 83] & Cat 6 adjustment (200) stay invariant!
    const idA = Object.values(state.partition.entitiesById).find((e) =>
      e.memberSpanIds.includes('M07#h_hash7#s_Sheet1#actual.B3.cat1.i0'),
    )!.entityId;
    const idWeb = Object.values(state.partition.entitiesById).find((e) =>
      e.memberSpanIds.includes('M05#h_hash5#s_Sheet1#actual.B8.cat6.i1'),
    )!.entityId;

    commitCommand((prev) => {
      const merged = manualMergeEntities(prev.partition, [idA, idWeb], bundle, {
        targetCanonicalName: '跨类传感与门户联动专项',
        targetCategoryId: 3,
      });
      expect(merged.ok).toBe(true);
      return { ...prev, partition: merged.partition };
    });

    const ledgerCrossMerge = reconcileLedgerCoreFromPartition({
      bundle,
      partition: state.partition,
      arbitrations: disambiguation.arbitrations,
      selectedOptions: state.selectedOptions,
      meta: TEST_META,
    });
    expect(ledgerCrossMerge.categories[3].reconciledCentiDays).toBe(283); // 83 + 200
    expect(ledgerCrossMerge.categories[1].reconciledCentiDays).toBe(417); // 125 + 209 + 83
    expect(ledgerCrossMerge.categories[6].nonProjectAdjustmentCentiDays).toBe(200);

    // 4. Unmerge back, then Undo & Redo atomically restoring everything!
    const crossId = Object.values(state.partition.entitiesById).find(
      (e) => e.canonicalName === '跨类传感与门户联动专项',
    )!.entityId;
    commitCommand((prev) => {
      const unmerged = unmergeEntityToAtomicSpans(prev.partition, crossId, bundle);
      expect(unmerged.ok).toBe(true);
      return { ...prev, partition: unmerged.partition };
    });

    // Undo unmerge -> back to 跨类传感与门户联动专项 (283 in Cat 3)
    state = history.undo(state)!;
    const afterUndo1 = reconcileLedgerCoreFromPartition({
      bundle,
      partition: state.partition,
      arbitrations: disambiguation.arbitrations,
      selectedOptions: state.selectedOptions,
      meta: TEST_META,
    });
    expect(afterUndo1.categories[3].reconciledCentiDays).toBe(283);

    // Redo unmerge -> Cat 3 back to 0, cannotLinkPairs restored!
    state = history.redo(state)!;
    const afterRedo1 = reconcileLedgerCoreFromPartition({
      bundle,
      partition: state.partition,
      arbitrations: disambiguation.arbitrations,
      selectedOptions: state.selectedOptions,
      meta: TEST_META,
    });
    expect(afterRedo1.categories[3].reconciledCentiDays).toBe(0);
    expect(state.partition.cannotLinkPairs).toContain(
      canonicalCannotLinkPair(
        'M07#h_hash7#s_Sheet1#actual.B3.cat1.i0',
        'M05#h_hash5#s_Sheet1#actual.B8.cat6.i1',
      ),
    );

    // 5. D04: 31 consecutive confirmed edits -> max 30 undo steps; undo + new edit clears redo stack; reset/switch clears all
    history.clear();
    const firstEntityId = state.partition.orderedEntityIds[0];
    for (let step = 1; step <= 31; step += 1) {
      commitCommand((prev) => ({
        ...prev,
        partition: renameEntity(prev.partition, firstEntityId, {
          canonicalName: `已确认改名_第${step}次`,
        }),
      }));
    }
    expect(state.partition.entitiesById[firstEntityId].canonicalName).toBe('已确认改名_第31次');
    expect(history.undoDepth).toBe(30);

    let undoCount = 0;
    while (history.canUndo) {
      state = history.undo(state)!;
      undoCount += 1;
    }
    expect(undoCount).toBe(30);
    // Earliest snapshot kept after 31 edits (30 undo steps) is after step 1!
    expect(state.partition.entitiesById[firstEntityId].canonicalName).toBe('已确认改名_第1次');
    expect(history.redoDepth).toBe(30);

    // New confirmed edit after undo clears redo branch completely!
    commitCommand((prev) => ({
      ...prev,
      partition: renameEntity(prev.partition, firstEntityId, {
        canonicalName: '新分支确认名称',
      }),
    }));
    expect(history.canRedo).toBe(false);
    expect(history.redoDepth).toBe(0);

    // Year switch / reset clears history completely
    history.clear();
    expect(history.canUndo).toBe(false);
  });

  it('§4.4 & §4.2: prunes invalidated arbitration options & confirmation fingerprints together when evidence changes, and rejects illegal corrupted partitions via 5-layer WorkdayConservationError', () => {
    const { bundle, disambiguation } = buildE05AndH04Fixture();
    const arb = disambiguation.arbitrations[0];
    const pruned = pruneInvalidatedArbitrationSelections({
      arbitrations: [
        {
          ...arb,
          evidenceSpans: ['M99#changed'],
        },
      ],
      selectedOptions: { [arb.id]: 'itemized' },
      confirmedArbitrations: { [arb.id]: 'old_fingerprint_mismatch' },
    });
    expect(pruned.selectedOptions[arb.id]).toBeUndefined();
    expect(pruned.confirmedArbitrations[arb.id]).toBeUndefined();

    // Corrupted partition omitting a retained span must throw Layer 1 WorkdayConservationError
    const validPartition = createEntityPartitionFromDisambiguation({ bundle, disambiguation });
    const droppedId = validPartition.orderedEntityIds[0];
    const corruptedEntities = { ...validPartition.entitiesById };
    delete corruptedEntities[droppedId];
    const corruptedPartition = {
      ...validPartition,
      entitiesById: corruptedEntities,
      orderedEntityIds: validPartition.orderedEntityIds.slice(1),
    };

    expect(() =>
      reconcileLedgerCoreFromPartition({
        bundle,
        partition: corruptedPartition,
        arbitrations: disambiguation.arbitrations,
        selectedOptions: {},
        meta: TEST_META,
      }),
    ).toThrow(WorkdayConservationError);

    expect(
      computeEntitySpanSignature(['b', 'a', 'b']),
    ).toBe('1:a|1:b');
  });

  it('[Review BLOCKER-4 & BLOCKER-5] enforces full disambiguate conflict guard even without identitySlotsBySpanId, skips candidates intersecting manual_merge entities, preserves parentEntityId, prevents stale CATEGORY_DRIFT hijack after candidate adoption, and clears atomic locks on unmerge', () => {
    const sProto = makeActualSpan({
      spanId: 'M01#h1#s_Sheet1#actual.B8.cat6.i0',
      month: 1,
      categoryId: 6,
      itemIndex: 0,
      titleHint: '高质量专项管理系统原型',
      cleanedText: '高质量专项管理系统原型：完成原型设计',
      itemizedCentiDays: 300,
      cellCentiDays: 300,
    });
    const sSubSensorM2 = makeActualSpan({
      spanId: 'M02#h2#s_Sheet1#actual.B8.cat6.i0',
      month: 2,
      categoryId: 6,
      itemIndex: 0,
      titleHint: '传感器专项管理系统',
      cleanedText: '传感器专项管理系统：完成申报流程模块',
      itemizedCentiDays: 400,
      cellCentiDays: 400,
    });
    const sSubSensorM3 = makeActualSpan({
      spanId: 'M03#h3#s_Sheet1#actual.B8.cat6.i0',
      month: 3,
      categoryId: 6,
      itemIndex: 0,
      titleHint: '传感器专项管理系统V2',
      cleanedText: '传感器专项管理系统V2：完成专家评审联动',
      itemizedCentiDays: 400,
      cellCentiDays: 400,
    });
    const sSubMed = makeActualSpan({
      spanId: 'M02#h2#s_Sheet1#actual.B8.cat6.i1',
      month: 2,
      categoryId: 6,
      itemIndex: 1,
      titleHint: '医疗装备专项管理系统',
      cleanedText: '医疗装备专项管理系统：完成指南填报模块',
      itemizedCentiDays: 300,
      cellCentiDays: 300,
    });
    const sTopic7Task1 = makeActualSpan({
      spanId: 'M04#h4#s_Sheet1#actual.B3.cat1.i0',
      month: 4,
      categoryId: 1,
      itemIndex: 0,
      titleHint: '行动计划-课题7-任务1',
      cleanedText: '行动计划-课题7-任务1：完成实验A',
      itemizedCentiDays: 500,
      cellCentiDays: 500,
    });
    const sTopic8Task1 = makeActualSpan({
      spanId: 'M05#h5#s_Sheet1#actual.B3.cat1.i0',
      month: 5,
      categoryId: 1,
      itemIndex: 0,
      titleHint: '行动计划-课题8-任务1',
      cleanedText: '行动计划-课题8-任务1：完成实验B',
      itemizedCentiDays: 500,
      cellCentiDays: 500,
    });
    const sEarlyDriftCat5 = makeActualSpan({
      spanId: 'M01#h1#s_Sheet1#actual.B7.cat5.i0',
      month: 1,
      categoryId: 5,
      itemIndex: 0,
      titleHint: '早期装备数据调研',
      cleanedText: '早期装备数据调研：收集基础名录',
      itemizedCentiDays: 100,
      cellCentiDays: 100,
    });
    const sLateMdesCat6 = makeActualSpan({
      spanId: 'M06#h6#s_Sheet1#actual.B8.cat6.i0',
      month: 6,
      categoryId: 6,
      itemIndex: 0,
      titleHint: '医疗器械产业数据系统（MDES）',
      cleanedText: '医疗器械产业数据系统（MDES）：完成检索上线',
      itemizedCentiDays: 900,
      cellCentiDays: 900,
    });

    const reports = [
      makeReport(1, { 5: 100, 6: 300 }, [sEarlyDriftCat5, sProto]),
      makeReport(2, { 6: 700 }, [sSubSensorM2, sSubMed]),
      makeReport(3, { 6: 400 }, [sSubSensorM3]),
      makeReport(4, { 1: 500 }, [sTopic7Task1]),
      makeReport(5, { 1: 500 }, [sTopic8Task1]),
      makeReport(6, { 6: 900 }, [sLateMdesCat6]),
    ];
    const bundle: IngestionBundle = {
      year: 2026,
      employeeName: '林远航',
      coveredMonths: [1, 2, 3, 4, 5, 6],
      missingMonths: [7, 8, 9, 10, 11, 12],
      reports,
      sourceSpanIndex: buildSourceSpanIndex(reports),
      allAnomalies: [],
    };

    const allSpans = [
      sEarlyDriftCat5,
      sProto,
      sSubSensorM2,
      sSubMed,
      sSubSensorM3,
      sTopic7Task1,
      sTopic8Task1,
      sLateMdesCat6,
    ];
    const baseClusters: DisambiguatedCluster[] = allSpans.map((sp, i) => ({
      projectId: `e_${i + 1}`,
      canonicalName: sp.extractedTitleHint ?? sp.cleanedText,
      aliases: [sp.extractedTitleHint ?? sp.cleanedText],
      primaryCategoryId: sp.categoryId,
      observedCategories: [sp.categoryId],
      ...(sp.spanId === sSubSensorM2.spanId || sp.spanId === sSubMed.spanId
        ? { parentProjectId: 'e_2' }
        : {}),
      childProjectIds: sp.spanId === sProto.spanId ? ['e_3', 'e_4'] : [],
      confidence: 0.9,
      actualSpans: [sp],
      planBridgeSpans: [],
      mergeRationale: '初始',
    }));

    // Stale CATEGORY_DRIFT on e_1 (early Cat 5 item) recommending Cat 5
    const staleDriftArb: ArbitrationItem = {
      id: 'arb-drift-e_1',
      kind: 'CATEGORY_DRIFT',
      projectId: 'e_1',
      title: '类别游移',
      summary: '早期游移',
      confidence: 0.8,
      evidenceSpans: [sEarlyDriftCat5.spanId],
      evidenceQuotes: [],
      options: [
        { optionId: 'cat_5', label: '第5类', description: '5', payload: { primaryCategoryId: 5 } },
        { optionId: 'cat_8', label: '第8类', description: '8', payload: { primaryCategoryId: 8 } },
      ],
      recommendedOptionId: 'cat_5',
      selectedOptionId: 'cat_5',
    };

    let part = createEntityPartitionFromDisambiguation({
      bundle,
      disambiguation: {
        clusters: baseClusters,
        baseClusters,
        discardedSpanIds: [],
        arbitrations: [staleDriftArb],
      },
    });

    // 4a: Reject sibling subsystem & multi-prefix topic candidates EVEN WITHOUT passing identitySlotsBySpanId!
    const siblingSubCand: ProperNameMergeCandidate = {
      candidateId: 'cand_sibling_sub',
      entityIds: ['e_3', 'e_4'],
      memberSpanIds: [sSubSensorM2.spanId, sSubMed.spanId],
      planBridgeSpanIds: [],
      leftLabel: '传感器专项管理系统',
      rightLabel: '医疗装备专项管理系统',
      recommendedCanonicalName: '专项管理系统',
      recommendedCategoryId: 6,
      observedCategories: [6],
      confidence: 0.92,
      highConfidencePrecheck: true,
      isAmbiguousCompetingAnchor: false,
      competingCandidateIds: [],
      matchKinds: ['edit_distance_proper_name'],
      rationale: '近似',
      conflictReasons: [],
      evidenceQuotes: [],
    };
    const multiTopicCand: ProperNameMergeCandidate = {
      candidateId: 'cand_topic_7_8',
      entityIds: ['e_6', 'e_7'],
      memberSpanIds: [sTopic7Task1.spanId, sTopic8Task1.spanId],
      planBridgeSpanIds: [],
      leftLabel: '行动计划-课题7-任务1',
      rightLabel: '行动计划-课题8-任务1',
      recommendedCanonicalName: '行动计划任务1',
      recommendedCategoryId: 1,
      observedCategories: [1],
      confidence: 0.92,
      highConfidencePrecheck: true,
      isAmbiguousCompetingAnchor: false,
      competingCandidateIds: [],
      matchKinds: ['edit_distance_proper_name'],
      rationale: '近似',
      conflictReasons: [],
      evidenceQuotes: [],
    };
    expect(adoptMergeCandidate(part, siblingSubCand, { bundle }).ok).toBe(false);
    expect(adoptMergeCandidate(part, multiTopicCand, { bundle }).ok).toBe(false);

    // 4c: manualMergeEntities preserves parentEntityId ('e_2') when merging e_3 + e_5
    const mergedSensor = manualMergeEntities(part, ['e_3', 'e_5'], bundle, {
      targetCanonicalName: '传感器专项管理系统',
      targetCategoryId: 6,
    });
    expect(mergedSensor.ok).toBe(true);
    part = mergedSensor.partition;
    expect(part.entitiesById[mergedSensor.resultingEntityId!].parentEntityId).toBe('e_2');

    // 5a: Adopting MDES candidate [e_1 (Cat 5, 1d), e_8 (Cat 6, 9d)] with recommendedCategoryId = 6 MUST NOT be hijacked back to Cat 5 by stale arb-drift-e_1!
    const mdesCand: ProperNameMergeCandidate = {
      candidateId: 'cand_mdes_1_8',
      entityIds: ['e_1', 'e_8'],
      memberSpanIds: [sEarlyDriftCat5.spanId, sLateMdesCat6.spanId],
      planBridgeSpanIds: [],
      leftLabel: '早期装备数据调研',
      rightLabel: '医疗器械产业数据系统（MDES）',
      recommendedCanonicalName: '医疗器械产业数据系统（MDES）',
      recommendedShortCode: 'MDES',
      recommendedCategoryId: 6,
      observedCategories: [5, 6],
      confidence: 0.95,
      highConfidencePrecheck: true,
      isAmbiguousCompetingAnchor: false,
      competingCandidateIds: [],
      matchKinds: ['domain_family_alias'],
      rationale: '演进',
      conflictReasons: [],
      evidenceQuotes: [],
    };
    const adoptedMdes = adoptMergeCandidate(part, mdesCand, { bundle });
    expect(adoptedMdes.ok).toBe(true);
    const ledgerAdopted = reconcileLedgerCoreFromPartition({
      bundle,
      partition: adoptedMdes.partition,
      arbitrations: [staleDriftArb],
      meta: TEST_META,
    });
    expect(ledgerAdopted.categories[6].projects.some((p) => p.shortCode === 'MDES')).toBe(true);
    expect(ledgerAdopted.categories[5].projects).toHaveLength(0);

    // 4b: If user first manually merged [e_1, e_4] into a custom entity, adoptAllRecommendedCandidates MUST skip mdesCand instead of swallowing e_4!
    const userCustomMerge = manualMergeEntities(part, ['e_1', 'e_4'], bundle, {
      targetCanonicalName: '用户自定义装备调研与专项系统',
      targetCategoryId: 5,
    });
    expect(userCustomMerge.ok).toBe(true);
    const batchAfterManual = adoptAllRecommendedCandidates({
      partition: userCustomMerge.partition,
      candidates: [mdesCand],
      bundle,
    });
    expect(batchAfterManual.skippedCandidateIds).toContain('cand_mdes_1_8');
    expect(batchAfterManual.partition.entitiesById['e_8']).toBeDefined();

    // 5b: Atomic entity manually moved & renamed -> merged with another -> unmerged MUST clear atomic signature locks and restore original locked category & title in ledger!
    let lockPart = changeEntityCategory(part, 'e_8', 5);
    lockPart = renameEntity(lockPart, 'e_8', { canonicalName: '临时改名MDES' });
    const mergedTemp = manualMergeEntities(lockPart, ['e_1', 'e_8'], bundle, {
      targetCanonicalName: '合并临时项目',
      targetCategoryId: 5,
    });
    const unmergedTemp = unmergeEntityToAtomicSpans(
      mergedTemp.partition,
      mergedTemp.resultingEntityId!,
      bundle,
    );
    expect(unmergedTemp.ok).toBe(true);
    const ledgerAfterUnmerge = reconcileLedgerCoreFromPartition({
      bundle,
      partition: unmergedTemp.partition,
      arbitrations: [staleDriftArb],
      meta: TEST_META,
    });
    const restoredMdes = ledgerAfterUnmerge.categories[6].projects.find((p) =>
      p.allSourceSpanIds.includes(sLateMdesCat6.spanId),
    );
    expect(restoredMdes).toBeDefined();
    expect(restoredMdes!.canonicalName).toBe('医疗器械产业数据系统（MDES）');
  });

  it('P2-3: allows explicit single-item adoption of an unblocked competing anchor, blocks sibling while adopted, unlocks sibling after revert, skips both in batch accept, and still rejects real hard conflicts', () => {
    const sYearless = makeActualSpan({
      spanId: 'M01#h1#s_Sheet1#actual.B3.cat1.i0',
      month: 1,
      categoryId: 1,
      itemIndex: 0,
      titleHint: '医养康一体化',
      cleanedText: '医养康一体化：梳理示范应用需求',
      itemizedCentiDays: 300,
      cellCentiDays: 300,
    });
    const s23 = makeActualSpan({
      spanId: 'M02#h2#s_Sheet1#actual.B3.cat1.i0',
      month: 2,
      categoryId: 1,
      itemIndex: 0,
      titleHint: '23医养康一体化',
      cleanedText: '23医养康一体化：开展结题资料整理',
      itemizedCentiDays: 400,
      cellCentiDays: 400,
    });
    const s24 = makeActualSpan({
      spanId: 'M03#h3#s_Sheet1#actual.B3.cat1.i0',
      month: 3,
      categoryId: 1,
      itemIndex: 0,
      titleHint: '24医养康一体化',
      cleanedText: '24医养康一体化：推进年度指标论证',
      itemizedCentiDays: 500,
      cellCentiDays: 500,
    });

    const reports = [
      makeReport(1, { 1: 300 }, [sYearless]),
      makeReport(2, { 1: 400 }, [s23]),
      makeReport(3, { 1: 500 }, [s24]),
    ];
    const bundle: IngestionBundle = {
      year: 2026,
      employeeName: '林远航',
      coveredMonths: [1, 2, 3],
      missingMonths: [4, 5, 6, 7, 8, 9, 10, 11, 12],
      reports,
      sourceSpanIndex: buildSourceSpanIndex(reports),
      allAnomalies: [],
    };
    const baseClusters: DisambiguatedCluster[] = [sYearless, s23, s24].map((sp, idx) => ({
      projectId: `yyk_${idx + 1}`,
      canonicalName: sp.extractedTitleHint ?? sp.cleanedText,
      aliases: [sp.extractedTitleHint ?? sp.cleanedText],
      primaryCategoryId: sp.categoryId,
      observedCategories: [sp.categoryId],
      childProjectIds: [],
      confidence: 0.9,
      actualSpans: [sp],
      planBridgeSpans: [],
      mergeRationale: '初始独立条目',
    }));

    const initialPart = createEntityPartitionFromDisambiguation({
      bundle,
      disambiguation: {
        clusters: baseClusters,
        baseClusters,
        discardedSpanIds: [],
        arbitrations: [],
      },
    });

    // Competing candidates shaped identically to disambiguate.ts Generator C output
    const candA: ProperNameMergeCandidate = {
      candidateId: 'cand_yyk_23',
      entityIds: ['yyk_1', 'yyk_2'],
      memberSpanIds: [sYearless.spanId, s23.spanId],
      planBridgeSpanIds: [],
      leftLabel: '医养康一体化',
      rightLabel: '23医养康一体化',
      recommendedCanonicalName: '23医养康一体化',
      recommendedCategoryId: 1,
      observedCategories: [1],
      confidence: 0.55,
      highConfidencePrecheck: false,
      isAmbiguousCompetingAnchor: true,
      competingCandidateIds: ['cand_yyk_24'],
      matchKinds: ['year_anchor_completion'],
      rationale: '无年份专名同时命中 23 与 24 互斥年份锚点',
      conflictReasons: ['无年份名称「医养康一体化」同时命中 23 与 24 互斥年份锚点'],
      evidenceQuotes: [],
    };
    const candB: ProperNameMergeCandidate = {
      candidateId: 'cand_yyk_24',
      entityIds: ['yyk_1', 'yyk_3'],
      memberSpanIds: [sYearless.spanId, s24.spanId],
      planBridgeSpanIds: [],
      leftLabel: '医养康一体化',
      rightLabel: '24医养康一体化',
      recommendedCanonicalName: '24医养康一体化',
      recommendedCategoryId: 1,
      observedCategories: [1],
      confidence: 0.55,
      highConfidencePrecheck: false,
      isAmbiguousCompetingAnchor: true,
      competingCandidateIds: ['cand_yyk_23'],
      matchKinds: ['year_anchor_completion'],
      rationale: '无年份专名同时命中 23 与 24 互斥年份锚点',
      conflictReasons: ['无年份名称「医养康一体化」同时命中 23 与 24 互斥年份锚点'],
      evidenceQuotes: [],
    };

    // 1. Batch accept MUST skip both competing anchors (even if highConfidencePrecheck is wrongly true)
    const batchRes = adoptAllRecommendedCandidates({
      partition: initialPart,
      candidates: [
        { ...candA, highConfidencePrecheck: true },
        { ...candB, highConfidencePrecheck: true },
      ],
      bundle,
    });
    expect(batchRes.adoptedCandidateIds).toEqual([]);
    expect(batchRes.skippedCandidateIds).toEqual(['cand_yyk_23', 'cand_yyk_24']);
    expect(batchRes.partition.orderedEntityIds).toHaveLength(3);

    // 2. Explicit single-item adopt of unblocked competing anchor A succeeds
    const adoptA = adoptMergeCandidate(initialPart, candA, { bundle });
    expect(adoptA.ok).toBe(true);
    if (!adoptA.ok) return;
    expect(adoptA.partition.orderedEntityIds).toHaveLength(2);

    // 3. Competing sibling B is strictly rejected while A is adopted
    const adoptBWhileAAdopted = adoptMergeCandidate(adoptA.partition, candB, { bundle });
    expect(adoptBWhileAAdopted.ok).toBe(false);
    if (!adoptBWhileAAdopted.ok) {
      expect(adoptBWhileAAdopted.reason).toBe('ambiguous_competing_anchor');
      expect(adoptBWhileAAdopted.details?.length).toBeGreaterThan(0);
    }

    // 4. Reverting A unlocks B so B can now be explicitly adopted
    const revertedA = revertAdoptedCandidate(adoptA.partition, candA.candidateId, bundle);
    expect(revertedA.ok).toBe(true);
    if (!revertedA.ok) return;
    expect(revertedA.partition.orderedEntityIds).toHaveLength(3);

    const adoptBAfterRevert = adoptMergeCandidate(revertedA.partition, candB, { bundle });
    expect(adoptBAfterRevert.ok).toBe(true);
    if (!adoptBAfterRevert.ok) return;
    expect(adoptBAfterRevert.partition.orderedEntityIds).toHaveLength(2);

    // 5. Real internal hard-conflict candidate (23 vs 24 spans) is STILL rejected even if marked ambiguous
    const realHardConflictCand: ProperNameMergeCandidate = {
      candidateId: 'cand_yyk_23_24_bad',
      entityIds: ['yyk_2', 'yyk_3'],
      memberSpanIds: [s23.spanId, s24.spanId],
      planBridgeSpanIds: [],
      leftLabel: '23医养康一体化',
      rightLabel: '24医养康一体化',
      recommendedCanonicalName: '医养康一体化',
      recommendedCategoryId: 1,
      observedCategories: [1],
      confidence: 0.4,
      highConfidencePrecheck: false,
      isAmbiguousCompetingAnchor: true,
      competingCandidateIds: [],
      matchKinds: ['edit_distance_proper_name'],
      rationale: '错误硬冲突',
      conflictReasons: ['立项年份冲突'],
      evidenceQuotes: [],
    };
    const badRes = adoptMergeCandidate(initialPart, realHardConflictCand, { bundle });
    expect(badRes.ok).toBe(false);
    if (!badRes.ok) {
      expect(badRes.reason).toBe('hard_conflict');
    }

    // 6. Non-ambiguous candidate carrying explicit conflictReasons is rejected even without bundle/slots
    const reasonOnlyConflictCand: ProperNameMergeCandidate = {
      ...candA,
      candidateId: 'cand_reason_only_conflict',
      isAmbiguousCompetingAnchor: false,
      competingCandidateIds: [],
      conflictReasons: ['核心业务关键字差异，禁止合并'],
    };
    const reasonOnlyRes = adoptMergeCandidate(initialPart, reasonOnlyConflictCand);
    expect(reasonOnlyRes.ok).toBe(false);
    if (!reasonOnlyRes.ok) {
      expect(reasonOnlyRes.reason).toBe('hard_conflict');
      expect(reasonOnlyRes.details).toEqual(['核心业务关键字差异，禁止合并']);
    }
  });
});
