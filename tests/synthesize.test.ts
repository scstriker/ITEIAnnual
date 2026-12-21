import fs from 'node:fs';
import path from 'node:path';
import { describe, it, expect } from 'vitest';
import {
  ITEI_CATEGORIES,
  ITEI_CATEGORY_MAP,
  NEXT_YEAR_MOTTOS,
  resolveActiveSegmentText,
  type CanonicalAnnualLedger,
  type CanonicalProject,
  type CategoryLedger,
  type ITEICategoryId,
  type LlmSynthesisPatch,
  type MonthlyFileInput,
  type PriorDocxBaseline,
  type UserMetaSupplement,
} from '../src/core/contract';
import {
  lintInstitutionalText,
  synthesizeAssessmentDocument,
  assembleCanonicalLedger,
  computeSpanSignature,
  normalizeOverrideLookupRole,
  buildSegmentOverrideStorageKey,
  computeOrphanedDraftReferences,
  reconcileFlagshipSelections,
  buildFinalizedDocument,
} from '../src/core/synthesize';
import { runAnnualSynthesisPipeline } from '../src/core/pipeline';

function makeEmptyCategories(): Record<ITEICategoryId, CategoryLedger> {
  const rec = {} as Record<ITEICategoryId, CategoryLedger>;
  for (const def of ITEI_CATEGORIES) {
    rec[def.id] = {
      categoryId: def.id,
      categoryName: def.name,
      fullLabel: def.fullLabel,
      reportedDaysSum: 0,
      itemizedDaysSum: 0,
      reconciledDays: 0,
      projects: [],
      nonProjectDaysAdjustment: 0,
    };
  }
  return rec;
}

function makeProject(
  overrides: Partial<CanonicalProject> &
    Pick<CanonicalProject, 'projectId' | 'canonicalName' | 'categoryId'>,
): CanonicalProject {
  const activeMonths = overrides.activeMonths ?? [10];
  const startPhase = overrides.startPhase ?? '系统迭代';
  const currentPhase = overrides.currentPhase ?? '验收交付';
  const defaultSpanId = `M${String(activeMonths[0] ?? 1).padStart(2, '0')}#actual.cat${overrides.categoryId}.i0`;

  const defaultMatrix: CanonicalProject['monthlyMatrix'] = {};
  for (let idx = 0; idx < activeMonths.length; idx += 1) {
    const m = activeMonths[idx];
    const isLast = idx === activeMonths.length - 1;
    const sid = `M${String(m).padStart(2, '0')}#actual.cat${overrides.categoryId}.i0`;
    defaultMatrix[m] = {
      month: m,
      active: true,
      phase: idx === 0 ? startPhase : currentPhase,
      allocatedDays: (overrides.totalDays ?? 5) / activeMonths.length,
      summaryText:
        isLast && overrides.finalMilestoneSummary
          ? overrides.finalMilestoneSummary
          : `${overrides.canonicalName}第${m}月推进工作`,
      sourceSpanIds: [sid],
      originalCategoryId: overrides.categoryId,
    };
  }

  return {
    projectId: overrides.projectId,
    canonicalName: overrides.canonicalName,
    shortCode: overrides.shortCode,
    aliases: overrides.aliases ?? [overrides.canonicalName],
    categoryId: overrides.categoryId,
    observedCategories: overrides.observedCategories ?? [overrides.categoryId],
    parentProjectId: overrides.parentProjectId,
    childProjectIds: overrides.childProjectIds ?? [],
    activeMonths,
    startPhase,
    currentPhase,
    phaseTrajectory:
      overrides.phaseTrajectory ??
      activeMonths.map((m, idx) => ({
        month: m,
        phase: idx === 0 ? startPhase : currentPhase,
      })),
    hasPhaseRegression: overrides.hasPhaseRegression ?? false,
    totalDays: overrides.totalDays ?? 5,
    monthlyMatrix: overrides.monthlyMatrix ?? defaultMatrix,
    latestStateMetrics: overrides.latestStateMetrics ?? [],
    accumulatedDeliverables: overrides.accumulatedDeliverables ?? [],
    supersededMilestones: overrides.supersededMilestones ?? [],
    finalMilestoneSummary:
      overrides.finalMilestoneSummary ??
      `完成${overrides.canonicalName}阶段研究与成果交付`,
    allSourceSpanIds:
      overrides.allSourceSpanIds ??
      Object.values(overrides.monthlyMatrix ?? defaultMatrix).flatMap((c) =>
        c.sourceSpanIds.length ? c.sourceSpanIds : [defaultSpanId],
      ),
  };
}

function makeBaseLedgerCore(overrides?: {
  meta?: Partial<UserMetaSupplement>;
  coveredMonths?: number[];
  missingMonths?: number[];
  categories?: Record<ITEICategoryId, CategoryLedger>;
  projects?: CanonicalProject[];
  projectSheetRecords?: CanonicalAnnualLedger['projectSheetRecords'];
  ipRecords?: CanonicalAnnualLedger['ipRecords'];
}): Omit<CanonicalAnnualLedger, 'document'> {
  const categories = overrides?.categories ?? makeEmptyCategories();
  const projects =
    overrides?.projects ??
    ITEI_CATEGORIES.flatMap((c) => categories[c.id].projects);
  const totalAnnualDays = ITEI_CATEGORIES.reduce(
    (sum, c) => sum + categories[c.id].reconciledDays,
    0,
  );

  return {
    meta: {
      year: 2026,
      employeeName: '陈实',
      department: '传感与仪器中心',
      jobTitle: '工程师',
      ...overrides?.meta,
    },
    coveredMonths: overrides?.coveredMonths ?? [1, 2, 3, 4, 5, 6, 7, 8, 9, 10],
    missingMonths: overrides?.missingMonths ?? [11, 12],
    totalAnnualDays,
    categories,
    projects,
    arbitrations: [],
    anomalies: [],
    ipRecords: overrides?.ipRecords ?? [],
    projectSheetRecords: overrides?.projectSheetRecords ?? [],
  };
}

describe('AC-006: Official Institutional Linter (lintInstitutionalText)', () => {
  it('replaces colloquial "卡脖子" with "关键核心技术" and records official linter reason', () => {
    const res = lintInstitutionalText(
      '围绕高端医疗装备卡脖子难题开展攻关，突破“卡脖子”组件瓶颈。',
    );
    expect(res.text).not.toContain('卡脖子');
    expect(res.text).toBe(
      '围绕高端医疗装备关键核心技术难题开展攻关，突破“关键核心技术”组件瓶颈。',
    );
    expect(res.fixes).toContainEqual({
      original: '卡脖子',
      replacement: '关键核心技术',
      reason: '遵循所内正式报告规范用语',
    });
  });

  it('normalizes accidental double punctuation and trailing semicolons', () => {
    const res = lintInstitutionalText(
      '完成专家抽取系统；；国标入库工具，；推进知识库建设。。阶段交付;',
    );
    expect(res.text).not.toContain('；；');
    expect(res.text).not.toContain('，；');
    expect(res.text).not.toContain('。。');
    expect(res.text.endsWith('。')).toBe(true);
    expect(res.text).toBe(
      '完成专家抽取系统；国标入库工具；推进知识库建设。阶段交付。',
    );
    expect(res.fixes.length).toBeGreaterThan(0);
  });

  it('strips leaked trailing day suffixes (- 3, -2.5) while preserving standard codes and year ranges', () => {
    const leaked1 = lintInstitutionalText(
      '参与绩效评价会，补充测试平台和测试方法报告 - 3',
    );
    expect(leaked1.text).toBe('参与绩效评价会，补充测试平台和测试方法报告');
    expect(leaked1.fixes.length).toBeGreaterThan(0);

    const leaked2 = lintInstitutionalText('准备软件部署 - 2.5 ；');
    expect(leaked2.text).toBe('准备软件部署。');

    const leaked3 = lintInstitutionalText('推进方案编制。-3');
    expect(leaked3.text).toBe('推进方案编制。');

    const preserved = lintInstitutionalText(
      '将2021-2024年度指南与WORD-AI插件结合，补充YY/T 0310-2025评价依据。',
    );
    expect(preserved.text).toContain('2021-2024');
    expect(preserved.text).toContain('WORD-AI');
    expect(preserved.text).toContain('YY/T 0310-2025');
  });

  it('strips emojis and exclamation marks cleanly', () => {
    const res = lintInstitutionalText('按期高质量完成全部交付任务！！🎉🚀');
    expect(res.text).not.toMatch(/[!！]/);
    expect(res.text).not.toMatch(/\p{Extended_Pictographic}/u);
    expect(res.text).toBe('按期高质量完成全部交付任务');
    expect(res.fixes.length).toBeGreaterThanOrEqual(2);
  });

  it('returns empty string and empty fixes for blank input', () => {
    expect(lintInstitutionalText('   ')).toEqual({ text: '', fixes: [] });
  });
});

describe('AC-006: 0-Day Empty Category Rules & 陈实2025 Fidelity', () => {
  it('keeps 0-day categories empty ("", undefined intro, [] segments) and NEVER outputs "无"', () => {
    const categories = makeEmptyCategories();
    const p1 = makeProject({
      projectId: 'p-23tube',
      canonicalName: '23球管可靠性',
      shortCode: '23球管可靠性',
      categoryId: 1,
      activeMonths: [4, 5, 10],
      totalDays: 20,
      finalMilestoneSummary:
        '完成专家函审论证材料准备及性能一致性评价报告修订，补充YY/T 0310-2025等评价依据',
    });
    categories[1].projects = [p1];
    categories[1].reconciledDays = 20;

    // Cat 8 has 15 days (e.g. nonProjectDaysAdjustment), while Cat 2, 3, 4, 5, 6, 7 have 0 days
    categories[8].reconciledDays = 15;
    categories[8].nonProjectDaysAdjustment = 15;

    const ledgerCore = makeBaseLedgerCore({ categories });
    const doc = synthesizeAssessmentDocument(ledgerCore);

    // Cat 2..7 have 0 days -> categoryGoals must be "", intro undefined, segments []
    for (const emptyCatId of [2, 3, 4, 5, 6, 7] as ITEICategoryId[]) {
      expect(doc.categoryGoals[emptyCatId]).toBe('');
      expect(doc.categoryExecutionIntro[emptyCatId]).toBeUndefined();
      expect(doc.categorySegments[emptyCatId]).toEqual([]);
    }

    // Cat 8 is excluded from annual goals in《仪综所考核表》even when reconciledDays > 0
    expect(doc.categoryGoals[8]).toBe('');
    // Cat 8 has 15 phantom/general adjustment days -> honestly states unitemized reconciled hours without fabricating projects
    expect(doc.categoryExecutionIntro[8]).toContain('15');
    expect(doc.categorySegments[8].length).toBe(1);
    expect(doc.categorySegments[8][0].role).toBe('category_adjustment');
    expect(doc.categorySegments[8][0].spanSignature).toBe('cat_adj:8');
    expect(doc.categorySegments[8][0].insertedFinalText).not.toBe('无');
    expect(doc.categorySegments[8][0].insertedFinalText).toContain('15');
    expect(doc.categorySegments[8][0].insertedFinalText).toContain('未列明');

    // Global check: no field equals "无"
    const serialized = JSON.stringify(doc);
    expect(serialized).not.toContain('"无"');
  });
});

describe('AC-006: All 8 Category Writing Styles & Workday Formatting', () => {
  it('synthesizes all 8 categories matching exact prefix and institutional prose conventions', () => {
    const categories = makeEmptyCategories();

    // Cat 1: 纵向项目执行 -> 【简称】 + ，完成...。
    const cat1ProjA = makeProject({
      projectId: 'p-22us',
      canonicalName: '22超声课题',
      shortCode: '22超声',
      categoryId: 1,
      activeMonths: [1, 3],
      startPhase: '测试验证',
      currentPhase: '验收交付',
      totalDays: 5,
      accumulatedDeliverables: [
        {
          key: '申请专利',
          kind: 'ACCUMULATE_DEDUP',
          valueText: '申请专利1项',
          numericValue: 1,
          unit: '项',
          sourceSpanId: 'M03#actual.cat1.i0',
          month: 3,
        },
      ],
      finalMilestoneSummary:
        '参加课题绩效评价会，补充测试方法报告与整改报告，配合牵头单位完成项目验收',
    });
    const cat1ProjB = makeProject({
      projectId: 'p-23tube',
      canonicalName: '23球管可靠性',
      shortCode: '23球管可靠性',
      categoryId: 1,
      activeMonths: [2, 5, 8, 10],
      startPhase: '调研设计',
      currentPhase: '测试验证',
      totalDays: 23,
      finalMilestoneSummary:
        '围绕8项性能指标完成性能一致性评价报告修订及专家函审论证材料准备',
    });
    categories[1].projects = [cat1ProjA, cat1ProjB];
    categories[1].reconciledDays = 28;

    // Cat 2: 纵向项目申报
    const cat2Proj = makeProject({
      projectId: 'p-apply-sensor',
      canonicalName: '智能传感器重点专项申报',
      shortCode: '传感器专项申报',
      categoryId: 2,
      activeMonths: [4],
      startPhase: '立项论证',
      currentPhase: '立项论证',
      totalDays: 6.5,
      finalMilestoneSummary:
        '围绕智能传感器指南方向完成技术路线论证与申报书核心章节编制',
    });
    categories[2].projects = [cat2Proj];
    categories[2].reconciledDays = 6.5;

    // Cat 3: 横向项目执行 -> [项目名]： + closed-loop delivery
    const cat3Proj = makeProject({
      projectId: 'p-zyhj',
      canonicalName: '中元汇吉血球分析仪可靠性设计咨询报告',
      categoryId: 3,
      activeMonths: [5, 6],
      startPhase: '原型研发',
      currentPhase: '验收交付',
      totalDays: 8,
      finalMilestoneSummary:
        '依据合同技术要求完成血球分析仪可靠性设计咨询报告编制、图表补充及多轮修改完善，按期交付',
    });
    categories[3].projects = [cat3Proj];
    categories[3].reconciledDays = 8;

    // Cat 4: 横向项目策划
    const cat4Proj = makeProject({
      projectId: 'p-plan-ct',
      canonicalName: '高端医学影像可靠性测评横向策划',
      categoryId: 4,
      activeMonths: [6],
      startPhase: '立项论证',
      currentPhase: '调研设计',
      totalDays: 4,
      finalMilestoneSummary:
        '对接企业测评需求，完成技术方案与工作量预算策划书编制',
    });
    categories[4].projects = [cat4Proj];
    categories[4].reconciledDays = 4;

    // Cat 5: 政府支撑
    const cat5Proj = makeProject({
      projectId: 'p-gov-comp',
      canonicalName: '医疗装备组件管理要求专题调研',
      categoryId: 5,
      activeMonths: [5],
      startPhase: '调研设计',
      currentPhase: '验收交付',
      totalDays: 12,
      finalMilestoneSummary:
        '调研放疗设备、手术机器人、光子计数CT等五类高端医疗装备共22个代表性产品，聚焦卡脖子核心部件完成专题分析报告',
    });
    categories[5].projects = [cat5Proj];
    categories[5].reconciledDays = 12;

    // Cat 6: 实验室和平台运维
    const cat6Proj = makeProject({
      projectId: 'p-trl',
      canonicalName: 'TRL/MRL评价系统',
      shortCode: 'TRL/MRL',
      categoryId: 6,
      activeMonths: [9, 10],
      startPhase: '原型研发',
      currentPhase: '系统迭代',
      totalDays: 12,
      latestStateMetrics: [
        {
          key: '细则覆盖',
          kind: 'LATEST_WINS',
          valueText: '覆盖77项TRL评价细则与172个事实检查点',
          numericValue: 172,
          unit: '个',
          sourceSpanId: 'M10#actual.cat6.i1',
          month: 10,
        },
      ],
      finalMilestoneSummary:
        '完成Demo第三轮迭代，新增专家评审与专家库模块，推进自动化证据核验方案与软著材料准备',
    });
    categories[6].projects = [cat6Proj];
    categories[6].reconciledDays = 12;

    // Cat 7: 标准化工作 -> wraps standard name in 《...》
    const cat7ProjUnwrapped = makeProject({
      projectId: 'p-std-life',
      canonicalName: '便携式一体化生命支持系统技术要求',
      categoryId: 7,
      activeMonths: [1],
      startPhase: '原型研发',
      currentPhase: '测试验证',
      totalDays: 4,
      finalMilestoneSummary:
        '完成中船海神便携式一体化生命支持系统技术要求标准草案修改完善',
    });
    const cat7ProjWrapped = makeProject({
      projectId: 'p-std-med',
      canonicalName: '《医疗装备组件管理要求》标准答辩支撑',
      categoryId: 7,
      activeMonths: [4],
      startPhase: '测试验证',
      currentPhase: '验收交付',
      totalDays: 6,
      finalMilestoneSummary:
        '完成《医疗装备组件管理要求》国家标准答辩PPT初稿编制与模板架构优化',
    });
    categories[7].projects = [cat7ProjUnwrapped, cat7ProjWrapped];
    categories[7].reconciledDays = 10;

    // Cat 8: 其他
    const cat8Proj = makeProject({
      projectId: 'p-other-soft',
      canonicalName: '科研辅助工具软著申报材料梳理',
      categoryId: 8,
      activeMonths: [6],
      startPhase: '验收交付',
      currentPhase: '验收交付',
      totalDays: 4,
      finalMilestoneSummary:
        '完成草案合并、图片绘制、PPT生成三项工具的软件著作权申报材料整理',
    });
    categories[8].projects = [cat8Proj];
    categories[8].reconciledDays = 4;

    // Total days = 28 + 6.5 + 8 + 4 + 12 + 12 + 10 + 4 = 84.5
    const ledgerCore = makeBaseLedgerCore({
      meta: {
        horizontalContractCount: 1,
        horizontalRevenueWan: 48.5,
      },
      categories,
    });

    const doc = synthesizeAssessmentDocument(ledgerCore);

    // 1. Report overview intro formats 84.5 days cleanly and covers 1—10月
    expect(doc.reportOverviewIntro).toContain('84.5');
    expect(doc.reportOverviewIntro).not.toContain('84.50');
    expect(doc.reportOverviewIntro).toMatch(/1[—-]10月/);

    // Check integer formatting when totalAnnualDays is an integer (e.g., 232)
    const intCategories = makeEmptyCategories();
    intCategories[1].projects = [cat1ProjA];
    intCategories[1].reconciledDays = 232;
    const intDoc = synthesizeAssessmentDocument(
      makeBaseLedgerCore({ categories: intCategories }),
    );
    expect(intDoc.reportOverviewIntro).toContain('232');
    expect(intDoc.reportOverviewIntro).not.toContain('232.0');

    // 2. Report overview pillars & flagship achievements
    expect(doc.goalsOverview).toContain('一是');
    expect(doc.goalsOverview).toContain('二是');
    expect(doc.goalsOverview).toContain('三是');
    expect(doc.reportOverviewPillars).toMatch(/^全年重点完成：1）/);
    expect(doc.reportOverviewPillars).toContain('2）');
    expect(doc.flagshipSupportAchievements).toMatch(/^（1）支撑类：/);
    expect(doc.flagshipTechAchievements).toMatch(/^（2）技术类：/);

    // 3. Cat 1 style: intro summarizes count, titlePrefix is 【shortCode】, starts with ， and has 完成
    expect(doc.categoryExecutionIntro[1]).toContain('参与执行纵向项目2项');
    expect(doc.categorySegments[1][0].titlePrefix).toBe('【22超声】');
    expect(doc.categorySegments[1][0].insertedFinalText.startsWith('，')).toBe(
      true,
    );
    expect(doc.categorySegments[1][0].insertedFinalText).toContain(
      '申请专利1项',
    );
    expect(doc.categorySegments[1][0].insertedFinalText).toContain('完成');

    // 4. Cat 3 style: intro summarizes count & 48.5万元, titlePrefix is [canonicalName]：
    expect(doc.categoryExecutionIntro[3]).toContain('参与执行横向项目1项');
    expect(doc.categoryExecutionIntro[3]).toContain('48.5万元');
    expect(doc.categorySegments[3][0].titlePrefix).toBe(
      '[中元汇吉血球分析仪可靠性设计咨询报告]：',
    );
    expect(doc.categorySegments[3][0].insertedFinalText).toContain('交付');

    // 5. Cat 5 linter check: "卡脖子" inside project summary was automatically linted to "关键核心技术"
    expect(doc.categorySegments[5][0].insertedFinalText).not.toContain(
      '卡脖子',
    );
    expect(doc.categorySegments[5][0].insertedFinalText).toContain(
      '关键核心技术',
    );
    expect(doc.lintFixesApplied).toContainEqual({
      original: '卡脖子',
      replacement: '关键核心技术',
      reason: '遵循所内正式报告规范用语',
    });

    // 6. Cat 6 quantified metric integration
    expect(doc.categorySegments[6][0].insertedFinalText).toContain(
      '172个事实检查点',
    );

    // 7. Cat 7 standard names wrapped in 《...》 without double wrapping 《《...》》
    const cat7Seg0Combined =
      doc.categorySegments[7][0].titlePrefix +
      doc.categorySegments[7][0].insertedFinalText;
    const cat7Seg1Combined =
      doc.categorySegments[7][1].titlePrefix +
      doc.categorySegments[7][1].insertedFinalText;
    expect(cat7Seg0Combined).toContain('《便携式一体化生命支持系统技术要求》');
    expect(cat7Seg1Combined).toContain('《医疗装备组件管理要求》');
    expect(cat7Seg1Combined).not.toContain('《《');

    // 8. All 1..7 active categoryGoals non-empty, categoryGoals[8] === ""
    for (const cid of [1, 2, 3, 4, 5, 6, 7] as ITEICategoryId[]) {
      expect(doc.categoryGoals[cid].length).toBeGreaterThan(0);
    }
    expect(doc.categoryGoals[8]).toBe('');
  });
});

describe('AC-006: Semantic Revision Redline Pairs (<del>/<ins>), Provenance & Fission Lineage', () => {
  it('generates deletedEarlyText, insertedFinalText, conciseFinalText, rawConcatFallbackText, provenance badges, and fission rationale for multi-month evolving projects', () => {
    const categories = makeEmptyCategories();

    const protoParent = makeProject({
      projectId: 'p-proto-mgmt',
      canonicalName: '高质量专项管理系统原型',
      categoryId: 6,
      activeMonths: [6, 7],
      startPhase: '原型研发',
      currentPhase: '原型研发',
      childProjectIds: ['p-sensor-mgmt'],
      totalDays: 4,
      finalMilestoneSummary: '完成高质量专项管理系统通用原型及项目管理流程设计',
    });

    const childSensorMgmt = makeProject({
      projectId: 'p-sensor-mgmt',
      canonicalName: '传感器专项管理系统',
      categoryId: 6,
      parentProjectId: 'p-proto-mgmt',
      activeMonths: [8],
      startPhase: '系统迭代',
      currentPhase: '系统迭代',
      totalDays: 2,
      finalMilestoneSummary:
        '基于专项管理系统架构完成传感器专项早期阶段管理功能及实际业务流程适配',
    });

    const mdesProject = makeProject({
      projectId: 'p-mdes',
      canonicalName: '医疗器械产业数据系统/MDES',
      shortCode: 'MDES',
      aliases: [
        '医疗装备数据调研',
        '医疗装备行业数据调研',
        '医疗器械产业数据系统',
        '医疗器械产业数据系统/MDES',
      ],
      categoryId: 6,
      observedCategories: [5, 6],
      activeMonths: [5, 6, 9, 10],
      startPhase: '调研设计',
      currentPhase: '系统迭代',
      totalDays: 24,
      monthlyMatrix: {
        5: {
          month: 5,
          active: true,
          phase: '调研设计',
          allocatedDays: 5,
          summaryText:
            '医疗装备数据调研：确定数据指标227项，确定每项指标的来源、清洗、使用和归档方法 - 5',
          sourceSpanIds: ['M05#actual.cat6.i1'],
          originalCategoryId: 6,
        },
        6: {
          month: 6,
          active: true,
          phase: '调研设计',
          allocatedDays: 3,
          summaryText:
            '医疗装备行业数据调研：围绕进出口及注册证数据，推进证据卡及数据原型设计 - 3',
          sourceSpanIds: ['M06#actual.cat5.i0'],
          originalCategoryId: 5,
        },
        9: {
          month: 9,
          active: true,
          phase: '原型研发',
          allocatedDays: 7,
          summaryText:
            '医疗器械产业数据系统：完成整机HS编码分类与关键零部件编码清单梳理，形成系统实施规格书',
          sourceSpanIds: ['M09#actual.cat6.i0'],
          originalCategoryId: 6,
        },
        10: {
          month: 10,
          active: true,
          phase: '系统迭代',
          allocatedDays: 9,
          summaryText:
            '医疗器械产业数据系统/MDES：扩展形成面向八类指标簇的实施规格，完成政策数据清理与抓取程序整理',
          sourceSpanIds: ['M10#actual.cat6.i2'],
          originalCategoryId: 6,
        },
      },
      latestStateMetrics: [
        {
          key: '指标体系规模',
          kind: 'LATEST_WINS',
          valueText: '面向八类指标簇的实施规格',
          sourceSpanId: 'M10#actual.cat6.i2',
          month: 10,
          supersededHistory: [
            {
              month: 5,
              valueText: '确定数据指标227项',
              sourceSpanId: 'M05#actual.cat6.i1',
            },
          ],
        },
      ],
      supersededMilestones: [
        {
          month: 5,
          text: '开展医疗装备数据调研，确定数据指标227项及来源清洗归档方法',
          sourceSpanId: 'M05#actual.cat6.i1',
        },
        {
          month: 6,
          text: '围绕进出口及注册证数据推进证据卡及数据原型设计',
          sourceSpanId: 'M06#actual.cat5.i0',
        },
      ],
      finalMilestoneSummary:
        '完成医疗器械产业数据系统（MDES）架构设计与数据采集开发，扩展形成面向进出口、审评注册、产业链等八类指标簇的实施规格，完成HS编码映射及政策数据抓取清理闭环',
      allSourceSpanIds: [
        'M05#actual.cat6.i1',
        'M06#actual.cat5.i0',
        'M09#actual.cat6.i0',
        'M10#actual.cat6.i2',
      ],
    });

    categories[6].projects = [mdesProject, protoParent, childSensorMgmt];
    categories[6].reconciledDays = 30;

    const doc = synthesizeAssessmentDocument(
      makeBaseLedgerCore({
        categories,
        projects: [mdesProject, protoParent, childSensorMgmt],
      }),
    );

    const mdesSeg = doc.categorySegments[6].find(
      (s) => s.projectId === 'p-mdes',
    )!;
    expect(mdesSeg).toBeDefined();

    // <del> early milestone & <ins> full-preserve statement (preserving all 4 active months + ordered clauses)
    expect(mdesSeg.deletedEarlyText).toBeDefined();
    expect(mdesSeg.deletedEarlyText).toMatch(/早期阶段（5[—-]6月）/);
    expect(mdesSeg.deletedEarlyText).toContain('227项');
    expect(mdesSeg.insertedFinalText).toContain('227项');
    expect(mdesSeg.insertedFinalText).toContain('证据卡及数据原型设计');
    expect(mdesSeg.insertedFinalText).toContain('整机HS编码分类');
    expect(mdesSeg.insertedFinalText).toContain('八类指标簇');
    expect(mdesSeg.insertedFinalText).not.toContain('- 5');
    expect(mdesSeg.insertedFinalText).not.toContain('- 3');
    expect(mdesSeg.clauses).toHaveLength(4);
    expect(mdesSeg.clauses?.map((c) => c.sourceSpanIds[0])).toEqual([
      'M05#actual.cat6.i1',
      'M06#actual.cat5.i0',
      'M09#actual.cat6.i0',
      'M10#actual.cat6.i2',
    ]);

    // Concise 1-sentence & raw chronological concat fallback
    expect(mdesSeg.conciseFinalText.length).toBeGreaterThan(10);
    expect(mdesSeg.conciseFinalText.length).toBeLessThanOrEqual(
      mdesSeg.insertedFinalText.length,
    );
    expect(mdesSeg.rawConcatFallbackText).toContain('5月');
    expect(mdesSeg.rawConcatFallbackText).toContain('6月');
    expect(mdesSeg.rawConcatFallbackText).toContain('10月');
    expect(mdesSeg.rawConcatFallbackText).not.toContain('- 5');

    // Mode resolution works across accepted/pending/concise/reverted
    expect(resolveActiveSegmentText(mdesSeg)).toBe(
      mdesSeg.insertedFinalText.trim(),
    );
    expect(resolveActiveSegmentText({ ...mdesSeg, mode: 'concise' })).toBe(
      mdesSeg.conciseFinalText.trim(),
    );
    expect(resolveActiveSegmentText({ ...mdesSeg, mode: 'reverted' })).toBe(
      mdesSeg.rawConcatFallbackText.trim(),
    );

    // Provenance badges track cross-category cellRefs (B8 for Cat 6, B7 for Cat 5)
    expect(mdesSeg.provenance).toHaveLength(4);
    const mayBadge = mdesSeg.provenance.find((b) => b.month === 5)!;
    const junBadge = mdesSeg.provenance.find((b) => b.month === 6)!;
    expect(mayBadge.cellRef).toBe('B8');
    expect(mayBadge.originalCategoryId).toBe(6);
    expect(junBadge.cellRef).toBe('B7');
    expect(junBadge.originalCategoryId).toBe(5);

    // Aliases, phase badge, and rationale
    expect(mdesSeg.aliasesMerged).toContain('医疗装备数据调研');
    expect(mdesSeg.phaseBadge).toBe('调研设计(5月) → 系统迭代(10月)');
    expect(mdesSeg.rationale).toContain('医疗装备数据调研');
    expect(mdesSeg.rationale).toContain(ITEI_CATEGORY_MAP[5].name);

    // Fission lineage in rationale for parent and child projects
    const parentSeg = doc.categorySegments[6].find(
      (s) => s.projectId === 'p-proto-mgmt',
    )!;
    const childSeg = doc.categorySegments[6].find(
      (s) => s.projectId === 'p-sensor-mgmt',
    )!;
    expect(parentSeg.rationale).toContain('传感器专项管理系统');
    expect(childSeg.rationale).toContain('高质量专项管理系统原型');
    // Single-month child project without superseded milestones has no deletedEarlyText
    expect(childSeg.deletedEarlyText).toBeUndefined();
  });
});

describe('AC-006: User Overrides, PriorDocxBaseline, LlmSynthesisPatch & assembleCanonicalLedger', () => {
  it('enforces meta override > llmPatch > priorBaseline/synthesized precedence and lints LLM patch output', () => {
    const categories = makeEmptyCategories();
    const p1 = makeProject({
      projectId: 'p-1',
      canonicalName: '23球管可靠性',
      shortCode: '23球管可靠性',
      categoryId: 1,
      activeMonths: [5, 10],
      startPhase: '调研设计',
      currentPhase: '测试验证',
      totalDays: 30,
      supersededMilestones: [
        { month: 5, text: '完成方案初稿', sourceSpanId: 'M05#actual.cat1.i0' },
      ],
      finalMilestoneSummary: '完成可靠性分析报告修订',
    });
    categories[1].projects = [p1];
    categories[1].reconciledDays = 30;

    const priorBaseline: PriorDocxBaseline = {
      year: 2025,
      employeeName: '陈实',
      department: '传感与仪器中心',
      jobTitle: '工程师',
      annualGoalsOverview:
        '围绕传感与仪器中心2025年度方向，聚焦“平台与工具链能力建设”开展工作：一是保障纵向课题；二是支撑材料；三是工具链建设。',
      categoryGoals: { 1: '完成2025课题' },
      knownProjectAliases: [],
      selfEvaluationSample: '本人注重质量与可追溯性。',
      suggestionsSample: '建议推进共性能力平台化。',
      embeddedMediaCount: 4,
    };

    const llmPatch: LlmSynthesisPatch = {
      goalsOverview:
        'LLM生成目标：一是攻克卡脖子技术；二是深化行业支撑；三是建设数据底座！🚀',
      reportOverviewPillars:
        '全年重点完成：1）突破卡脖子球管可靠性评估技术；；2）构建数字化科研平台。。',
      projectRewrites: {
        'p-1': {
          insertedFinalText:
            '，攻克球管卡脖子可靠性评价技术，完成专家函审与报告交付！',
          conciseFinalText: '，完成球管关键性能评价与专家函审。',
          deletedEarlyText: '早期阶段（5月）：起草初步评价方案',
          rationale:
            'LLM增强归并：整合5-10月球管可靠性试验与专家函审全链条成果。',
        },
      },
    };

    // Case A: Without meta.annualGoalsOverviewOverride -> llmPatch wins and gets linted
    const ledgerA = assembleCanonicalLedger(
      makeBaseLedgerCore({ categories }),
      priorBaseline,
      llmPatch,
    );
    expect(ledgerA.totalAnnualDays).toBe(30);
    expect(ledgerA.document.goalsOverview).toContain('LLM生成目标');
    expect(ledgerA.document.goalsOverview).not.toContain('卡脖子');
    expect(ledgerA.document.goalsOverview).toContain('关键核心技术');
    expect(ledgerA.document.goalsOverview).not.toMatch(/[!！]/);
    expect(ledgerA.document.goalsOverview).not.toMatch(
      /\p{Extended_Pictographic}/u,
    );

    expect(ledgerA.document.reportOverviewPillars).not.toContain('卡脖子');
    expect(ledgerA.document.reportOverviewPillars).not.toContain('；；');
    expect(ledgerA.document.reportOverviewPillars).not.toContain('。。');

    const seg1 = ledgerA.document.categorySegments[1][0];
    expect(seg1.insertedFinalText).toContain('关键核心技术');
    expect(seg1.insertedFinalText).not.toContain('卡脖子');
    expect(seg1.conciseFinalText).toBe('，完成球管关键性能评价与专家函审。');
    expect(seg1.deletedEarlyText).toBe('早期阶段（5月）：起草初步评价方案');
    expect(seg1.rationale).toContain('LLM增强归并');

    // Case B: With meta.annualGoalsOverviewOverride -> meta override beats llmPatch
    const ledgerB = assembleCanonicalLedger(
      makeBaseLedgerCore({
        meta: {
          annualGoalsOverviewOverride:
            '用户人工核定目标：一是纵向按期结题；二是横向创收；三是平台稳定运行。',
          categoryGoalsOverride: { 2: '人工补录纵向申报目标1项。' },
        },
        categories,
      }),
      priorBaseline,
      llmPatch,
    );
    expect(ledgerB.document.goalsOverview).toBe(
      '用户人工核定目标：一是纵向按期结题；二是横向创收；三是平台稳定运行。',
    );
    // Even though Cat 2 has 0 reconciledDays, user explicit categoryGoalsOverride is honored
    expect(ledgerB.document.categoryGoals[2]).toBe(
      '人工补录纵向申报目标1项。',
    );
  });
});

describe('AC-006: Real 2026 Chen Shi 10-Month Fixtures End-to-End Synthesis Verification', () => {
  it('runs full pipeline on monthly_01..10.xlsx + chenshi_2025_annual.docx with exact conservation and zero "无" / leaked "- X" / emojis', async () => {
    const fixturesDir = path.resolve(__dirname, 'fixtures');
    const monthlyFiles: MonthlyFileInput[] = [];
    for (let m = 1; m <= 10; m += 1) {
      const fname = `monthly_${String(m).padStart(2, '0')}.xlsx`;
      const buf = fs.readFileSync(path.join(fixturesDir, fname));
      monthlyFiles.push({
        filename: fname,
        buffer: new Uint8Array(buf),
      });
    }
    const priorBuf = new Uint8Array(
      fs.readFileSync(path.join(fixturesDir, 'chenshi_2025_annual.docx')),
    );

    const state = await runAnnualSynthesisPipeline({
      monthlyFiles,
      priorDocxBuffer: priorBuf,
      metaOverrides: {
        year: 2026,
        employeeName: '陈实',
        department: '传感与仪器中心',
        jobTitle: '工程师',
      },
    });

    const { ledger } = state;
    const { document: doc } = ledger;

    // Total workdays strictly matches sum of 8 categories in integer CentiDays and appears in reportOverviewIntro
    const catCentiSum = ITEI_CATEGORIES.reduce(
      (acc, c) => acc + (ledger.categories[c.id].reconciledCentiDays ?? 0),
      0,
    );
    expect(ledger.totalAnnualCentiDays).toBe(catCentiSum);
    expect(doc.reportOverviewIntro).toContain(String(ledger.totalAnnualDays));

    // Cat 2 & Cat 4 have 0 days in Chen Shi 2026 -> empty goals, undefined intro, [] segments, never "无"
    expect(ledger.categories[2].reconciledDays).toBe(0);
    expect(ledger.categories[4].reconciledDays).toBe(0);
    expect(doc.categoryGoals[2]).toBe('');
    expect(doc.categoryGoals[4]).toBe('');
    expect(doc.categoryGoals[8]).toBe('');
    expect(doc.categoryExecutionIntro[2]).toBeUndefined();
    expect(doc.categoryExecutionIntro[4]).toBeUndefined();
    expect(doc.categorySegments[2]).toEqual([]);
    expect(doc.categorySegments[4]).toEqual([]);

    // Active categories have valid institutional segments with provenance badges
    expect(doc.categorySegments[1].length).toBeGreaterThan(0);
    expect(doc.categorySegments[3].length).toBeGreaterThan(0);
    expect(doc.categorySegments[6].length).toBeGreaterThan(0);
    expect(doc.categorySegments[7].length).toBeGreaterThan(0);

    // At least one multi-month project produces a <del>/<ins> redline pair
    const allSegs = ITEI_CATEGORIES.flatMap((c) => doc.categorySegments[c.id]);
    const redlineSegs = allSegs.filter((s) => Boolean(s.deletedEarlyText));
    expect(redlineSegs.length).toBeGreaterThan(0);

    for (const seg of allSegs) {
      expect(seg.insertedFinalText.length).toBeGreaterThan(0);
      expect(seg.insertedFinalText).not.toContain('卡脖子');
      expect(seg.insertedFinalText).not.toMatch(/;;|；；|。。/);
      expect(seg.insertedFinalText).not.toMatch(/\p{Extended_Pictographic}/u);
    }
  });
});

describe('Batch 3 §4.5: Exact spanSignature & Override Storage Key Helpers', () => {
  it('deduplicates, lexicographically sorts, and length-prefixes spanIds unambiguously', () => {
    expect(computeSpanSignature([])).toBe('');
    expect(computeSpanSignature(['', 'M05#actual.cat6.i1', 'M05#actual.cat6.i1'])).toBe(
      '18:M05#actual.cat6.i1',
    );

    const sigA = computeSpanSignature([
      'M10#actual.cat6.i1',
      'M05#actual.cat6.i0',
      'M10#actual.cat6.i1',
    ]);
    const sigB = computeSpanSignature([
      'M05#actual.cat6.i0',
      'M10#actual.cat6.i1',
    ]);
    expect(sigA).toBe(sigB);
    expect(sigA).toBe('18:M05#actual.cat6.i0|18:M10#actual.cat6.i1');

    // Unambiguous even when spanIds contain "|" or ":" delimiters
    const tricky1 = computeSpanSignature(['a|3:xyz']);
    const tricky2 = computeSpanSignature(['a', 'xyz']);
    expect(tricky1).not.toBe(tricky2);
    expect(tricky1).toBe('7:a|3:xyz');
    expect(tricky2).toBe('1:a|3:xyz');
  });

  it('normalizes span-backed entity roles (project / scattered_item) to identical storage key and scopes adjustment/intro by categoryId', () => {
    expect(normalizeOverrideLookupRole('project')).toBe('project');
    expect(normalizeOverrideLookupRole('scattered_item')).toBe('project');
    expect(normalizeOverrideLookupRole('category_adjustment')).toBe('category_adjustment');
    expect(normalizeOverrideLookupRole('category_intro')).toBe('category_intro');

    const spanSig = computeSpanSignature(['M04#actual.cat6.i0']);
    const keyAsProject = buildSegmentOverrideStorageKey({
      accountScope: 'user-01',
      yearKey: 'year:2026',
      sessionEpoch: 2,
      role: 'project',
      spanSignature: spanSig,
    });
    const keyAsScattered = buildSegmentOverrideStorageKey({
      accountScope: 'user-01',
      yearKey: 'year:2026',
      sessionEpoch: 2,
      role: 'scattered_item',
      spanSignature: spanSig,
    });
    expect(keyAsProject).toBe(
      `user-01::year:2026::e2::project::${spanSig}`,
    );
    expect(keyAsScattered).toBe(keyAsProject);

    const adjKey = buildSegmentOverrideStorageKey({
      accountScope: 'user-01',
      yearKey: 'year:2026',
      sessionEpoch: 2,
      role: 'category_adjustment',
      spanSignature: '',
      categoryId: 8,
    });
    expect(adjKey).toBe('user-01::year:2026::e2::category_adjustment::cat_adj:8');

    const introKey = buildSegmentOverrideStorageKey({
      accountScope: 'user-01',
      yearKey: 'year:2026',
      sessionEpoch: 2,
      role: 'category_intro',
      spanSignature: '',
      categoryId: 3,
    });
    expect(introKey).toBe('user-01::year:2026::e2::category_intro::cat_intro:3');
  });
});

describe('Batch 3 D01: Real M10 Same-Cell Multi-Item Clauses, Cross-Month Deduplication & Scattered Numbering', () => {
  it('D01-a: produces distinct ClauseProvenance entries with non-identical [rawStart, rawEnd) ranges for real M10 TRL/MRL 2 items in B8', async () => {
    const fixturesDir = path.resolve(__dirname, 'fixtures');
    const m10Buf = new Uint8Array(
      fs.readFileSync(path.join(fixturesDir, 'monthly_10.xlsx')),
    );
    const { ledger } = await runAnnualSynthesisPipeline({
      monthlyFiles: [{ filename: 'monthly_10.xlsx', buffer: m10Buf }],
      metaOverrides: { year: 2026 },
    });

    const spanIndex = ledger.sourceSpanIndex!;
    expect(spanIndex).toBeDefined();

    // Locate TRL/MRL segment(s) in Category 6
    const cat6Segs = ledger.document.categorySegments[6];
    const trlClauses = cat6Segs
      .filter(
        (s) =>
          s.titlePrefix.includes('TRL') ||
          s.insertedFinalText.includes('TRL') ||
          s.clauses?.some((c) => c.clauseText.includes('TRL') || c.clauseText.includes('Demo')),
      )
      .flatMap((s) => s.clauses ?? []);

    // Even if disambiguation keeps M10 TRL/MRL items merged in 1 project or split into 2 entities,
    // all M10 B8 TRL/MRL clauses must have distinct non-overlapping [rawStart, rawEnd) anchors!
    const m10B8Anchors = trlClauses
      .flatMap((c) => c.anchors)
      .filter((a) => spanIndex.spansById[a.spanId]?.cellRef === 'B8');
    expect(m10B8Anchors.length).toBeGreaterThanOrEqual(2);

    const [a0, a1] = m10B8Anchors;
    expect(a0.spanId).not.toBe(a1.spanId);
    expect(a0.rawStart).not.toBe(a1.rawStart);
    expect(a0.rawEnd).not.toBe(a1.rawEnd);
    expect(a0.rawEnd).toBeLessThanOrEqual(a1.rawStart);

    const rawCell0 = spanIndex.spansById[a0.spanId].rawCellText;
    const slice0 = rawCell0.slice(a0.rawStart, a0.rawEnd);
    const slice1 = rawCell0.slice(a1.rawStart, a1.rawEnd);
    expect(slice0.length).toBeGreaterThan(5);
    expect(slice1.length).toBeGreaterThan(5);
    expect(slice0).not.toBe(slice1);
    expect(slice0.length).toBeLessThan(rawCell0.length);
    expect(slice1.length).toBeLessThan(rawCell0.length);

    // Plan spans never appear in any segment clauses
    const allClauseSpans = ITEI_CATEGORIES.flatMap((c) =>
      ledger.document.categorySegments[c.id].flatMap((s) =>
        (s.clauses ?? []).flatMap((cl) => cl.sourceSpanIds),
      ),
    );
    for (const sid of allClauseSpans) {
      expect(spanIndex.spansById[sid]?.section).toBe('actual');
    }
  });

  it('D01-b: merges adjacent-month identical sentences within the SAME project (preserving all sourceSpanIds & anchors) while keeping separate scattered entities distinct with （1）（2） numbering and excluding plan spans', () => {
    const categories = makeEmptyCategories();

    const sM3 = 'M03#h_aaa#s_Sheet1#actual.B3.cat1.i0';
    const sM4 = 'M04#h_bbb#s_Sheet1#actual.B3.cat1.i0';
    const sPlan = 'M04#h_bbb#s_Sheet1#plan.B13.cat1.i0';

    const sameProj = makeProject({
      projectId: 'p-repeat',
      canonicalName: '高温压力传感器研制',
      shortCode: '高温传感器',
      categoryId: 1,
      activeMonths: [3, 4],
      totalDays: 7,
      totalCentiDays: 700,
      allSourceSpanIds: [sM3, sM4, sPlan],
    });
    categories[1].projects = [sameProj];
    categories[1].reconciledDays = 7;
    categories[1].reconciledCentiDays = 700;

    // Two distinct scattered entities with identical cleaned text in Month 3 and Month 4
    const scatSpan1 = 'M03#h_aaa#s_Sheet1#actual.B8.cat6.i0';
    const scatSpan2 = 'M04#h_bbb#s_Sheet1#actual.B8.cat6.i0';
    const scat1 = makeProject({
      projectId: 'scat-1',
      canonicalName: '资料搜集与文献归档',
      categoryId: 6,
      activeMonths: [3],
      totalDays: 2,
      totalCentiDays: 200,
      allSourceSpanIds: [scatSpan1],
    });
    const scat2 = makeProject({
      projectId: 'scat-2',
      canonicalName: '资料搜集与文献归档',
      categoryId: 6,
      activeMonths: [4],
      totalDays: 2,
      totalCentiDays: 200,
      allSourceSpanIds: [scatSpan2],
    });
    categories[6].projects = [scat1, scat2];
    categories[6].reconciledDays = 4;
    categories[6].reconciledCentiDays = 400;

    const ledgerCore = makeBaseLedgerCore({
      categories,
      projects: [sameProj, scat1, scat2],
    });
    ledgerCore.sourceSpanIndex = {
      orderedActualSpanIds: [sM3, scatSpan1, sM4, scatSpan2],
      orderedPlanSpanIds: [sPlan],
      spansById: {
        [sM3]: {
          spanId: sM3,
          fileHash: 'aaa',
          filename: 'm3.xlsx',
          sheetName: 'Sheet1',
          confirmedMonth: 3,
          monthSource: 'sheet_period',
          section: 'actual',
          originalCategoryId: 1,
          cellRef: 'B3',
          cColCellRef: 'C3',
          itemIndex: 0,
          rawCellText: '1.纵向项目执行\n(1) 【高温传感器】完成高温老化标定试验 - 3',
          rawStart: 9,
          rawEnd: 34,
          rawText: '(1) 【高温传感器】完成高温老化标定试验 - 3',
          cleanedText: '【高温传感器】完成高温老化标定试验',
          rawBookCellText: '3',
          bookCellCentiDays: 300,
          itemizedCentiDays: 300,
          isTruncatedFragment: false,
        },
        [sM4]: {
          spanId: sM4,
          fileHash: 'bbb',
          filename: 'm4.xlsx',
          sheetName: 'Sheet1',
          confirmedMonth: 4,
          monthSource: 'sheet_period',
          section: 'actual',
          originalCategoryId: 1,
          cellRef: 'B3',
          cColCellRef: 'C3',
          itemIndex: 0,
          rawCellText: '1.纵向项目执行\n1. 【高温传感器】完成高温老化标定试验（4天）',
          rawStart: 9,
          rawEnd: 33,
          rawText: '1. 【高温传感器】完成高温老化标定试验（4天）',
          cleanedText: '【高温传感器】完成高温老化标定试验（4天）',
          rawBookCellText: '4',
          bookCellCentiDays: 400,
          itemizedCentiDays: 400,
          isTruncatedFragment: false,
        },
        [sPlan]: {
          spanId: sPlan,
          fileHash: 'bbb',
          filename: 'm4.xlsx',
          sheetName: 'Sheet1',
          confirmedMonth: 4,
          monthSource: 'sheet_period',
          section: 'plan',
          originalCategoryId: 1,
          cellRef: 'B13',
          cColCellRef: 'C13',
          itemIndex: 0,
          rawCellText: '1.纵向项目执行\n下月计划推进结题预验收',
          rawStart: 9,
          rawEnd: 20,
          rawText: '下月计划推进结题预验收',
          cleanedText: '下月计划推进结题预验收',
          rawBookCellText: '',
          bookCellCentiDays: 0,
          itemizedCentiDays: null,
          isTruncatedFragment: false,
        },
        [scatSpan1]: {
          spanId: scatSpan1,
          fileHash: 'aaa',
          filename: 'm3.xlsx',
          sheetName: 'Sheet1',
          confirmedMonth: 3,
          monthSource: 'sheet_period',
          section: 'actual',
          originalCategoryId: 6,
          cellRef: 'B8',
          cColCellRef: 'C8',
          itemIndex: 0,
          rawCellText: '6.实验室和平台运维\n(1) 资料搜集与文献归档 - 2',
          rawStart: 11,
          rawEnd: 28,
          rawText: '(1) 资料搜集与文献归档 - 2',
          cleanedText: '资料搜集与文献归档',
          rawBookCellText: '2',
          bookCellCentiDays: 200,
          itemizedCentiDays: 200,
          isTruncatedFragment: false,
        },
        [scatSpan2]: {
          spanId: scatSpan2,
          fileHash: 'bbb',
          filename: 'm4.xlsx',
          sheetName: 'Sheet1',
          confirmedMonth: 4,
          monthSource: 'sheet_period',
          section: 'actual',
          originalCategoryId: 6,
          cellRef: 'B8',
          cColCellRef: 'C8',
          itemIndex: 0,
          rawCellText: '6.实验室和平台运维\n(1) 资料搜集与文献归档 - 2',
          rawStart: 11,
          rawEnd: 28,
          rawText: '(1) 资料搜集与文献归档 - 2',
          cleanedText: '资料搜集与文献归档',
          rawBookCellText: '2',
          itemizedCentiDays: 200,
          bookCellCentiDays: 200,
          isTruncatedFragment: false,
        },
      },
    };

    const doc = synthesizeAssessmentDocument(ledgerCore, null, null, {
      scatteredProjectIds: new Set(['scat-1', 'scat-2']),
    });

    // 1. Same confirmed project merges adjacent-month identical sentence ONCE with BOTH spans & anchors, excluding plan span
    const projSeg = doc.categorySegments[1][0];
    expect(projSeg.role).toBe('project');
    expect(projSeg.spanSignature).toBe(computeSpanSignature([sM3, sM4]));
    expect(projSeg.insertedFinalText).toBe('，完成高温老化标定试验。');
    expect(projSeg.insertedFinalText).not.toContain('下月计划');
    expect(projSeg.clauses).toHaveLength(1);
    expect(projSeg.clauses![0].originKind).toBe('raw');
    expect(projSeg.clauses![0].clauseText).toBe('完成高温老化标定试验');
    expect(projSeg.clauses![0].sourceSpanIds).toEqual([sM3, sM4]);
    expect(projSeg.clauses![0].anchors).toEqual([
      { spanId: sM3, rawStart: 9, rawEnd: 34 },
      { spanId: sM4, rawStart: 9, rawEnd: 33 },
    ]);

    // 2. Separate scattered entities NEVER deduplicate across entities; use （1）（2） without month diary tags
    const cat6Segs = doc.categorySegments[6];
    expect(cat6Segs).toHaveLength(2);
    expect(cat6Segs[0].role).toBe('scattered_item');
    expect(cat6Segs[0].listIndexLabel).toBe('（1）');
    expect(cat6Segs[0].titlePrefix).toBe('');
    expect(cat6Segs[0].insertedFinalText).toBe('资料搜集与文献归档。');
    expect(cat6Segs[0].insertedFinalText).not.toMatch(/3月/);

    expect(cat6Segs[1].role).toBe('scattered_item');
    expect(cat6Segs[1].listIndexLabel).toBe('（2）');
    expect(cat6Segs[1].titlePrefix).toBe('');
    expect(cat6Segs[1].insertedFinalText).toBe('资料搜集与文献归档。');
    expect(cat6Segs[1].insertedFinalText).not.toMatch(/4月/);
  });
});

describe('Batch 3 D02–D04: Exact Override Recovery, Hours Conflict Warning, Orphaned References & Manual Provenance', () => {
  it('D02: recovers custom override by exact spanSignature across rename, cross-category move & unrelated merges, warns inline on hours conflict, and honors explicit empty "" override', () => {
    const spansA = ['M04#actual.cat6.i0', 'M08#actual.cat6.i0'];
    const sigA = computeSpanSignature(spansA);
    const keyA = buildSegmentOverrideStorageKey({
      accountScope: 'acc-1',
      yearKey: 'year:2026',
      sessionEpoch: 3,
      role: 'project',
      spanSignature: sigA,
    });

    const customDraftA = '自主编写的系统全链路测试与交付总结（累计投入15天）。';
    const segmentOverrides = {
      [keyA]: {
        storageKey: keyA,
        accountScope: 'acc-1',
        yearKey: 'year:2026' as const,
        sessionEpoch: 3,
        role: 'project' as const,
        categoryId: 6 as ITEICategoryId,
        spanSignature: sigA,
        anchorSpanIds: spansA,
        originalProjectName: '旧版试验平台',
        months: [4, 8],
        customText: customDraftA,
        updatedAtRevision: 4,
      },
    };

    // Unrelated B & C merged in Cat 5 with higher days (so A shifts to index 1 in Cat 5),
    // while A is renamed, moved from Cat 6 -> Cat 5, and reconciled hours changed from 15 -> 12 days!
    const categories = makeEmptyCategories();
    const mergedBC = makeProject({
      projectId: 'p-bc-merged',
      canonicalName: '行业调研联合专项',
      categoryId: 5,
      activeMonths: [2, 6],
      totalDays: 20,
      totalCentiDays: 2000,
      allSourceSpanIds: ['M02#actual.cat5.i0', 'M06#actual.cat5.i0'],
    });
    const movedRenamedA = makeProject({
      projectId: 'p-new-entity-id-for-a',
      canonicalName: '新命名平台支撑专项',
      categoryId: 5,
      observedCategories: [5, 6],
      activeMonths: [4, 8],
      totalDays: 12,
      totalCentiDays: 1200,
      allSourceSpanIds: [...spansA].reverse(),
    });
    categories[5].projects = [mergedBC, movedRenamedA];
    categories[5].reconciledDays = 32;
    categories[5].reconciledCentiDays = 3200;

    const core = makeBaseLedgerCore({
      categories,
      projects: [mergedBC, movedRenamedA],
    });

    const doc = synthesizeAssessmentDocument(core, null, null, {
      accountScope: 'acc-1',
      yearKey: 'year:2026',
      sessionEpoch: 3,
      segmentOverrides,
    });

    const segBC = doc.categorySegments[5][0];
    const segA = doc.categorySegments[5][1];

    // Custom text appears ONLY on segA, never on segBC
    expect(segBC.hasCustomOverride).toBeFalsy();
    expect(resolveActiveSegmentText(segBC)).not.toContain('自主编写');

    expect(segA.mode).toBe('custom');
    expect(segA.hasCustomOverride).toBe(true);
    expect(segA.customText).toBe(customDraftA);
    expect(resolveActiveSegmentText(segA)).toBe(customDraftA);
    // Title prefix refreshed independently to new canonicalName
    expect(segA.titlePrefix).toBe('新命名平台支撑专项：');
    // Inline hours conflict warning triggered (15天 in customText vs 12天 reconciled) without altering customText
    expect(segA.hoursConflictWarning).toBeDefined();
    expect(segA.hoursConflictWarning).toContain('15');
    expect(segA.hoursConflictWarning).toContain('12');

    // Cross-account / cross-year / stale-epoch isolation
    const wrongEpochDoc = synthesizeAssessmentDocument(core, null, null, {
      accountScope: 'acc-1',
      yearKey: 'year:2026',
      sessionEpoch: 4,
      segmentOverrides,
    });
    expect(wrongEpochDoc.categorySegments[5][1].hasCustomOverride).toBeFalsy();

    // Explicit empty string "" override is honored as active empty string, distinct from unset
    const emptyOverrides = {
      [keyA]: {
        ...segmentOverrides[keyA],
        customText: '',
      },
    };
    const emptyDoc = synthesizeAssessmentDocument(core, null, null, {
      accountScope: 'acc-1',
      yearKey: 'year:2026',
      sessionEpoch: 3,
      segmentOverrides: emptyOverrides,
    });
    const emptySegA = emptyDoc.categorySegments[5][1];
    expect(emptySegA.mode).toBe('custom');
    expect(emptySegA.hasCustomOverride).toBe(true);
    expect(emptySegA.customText).toBe('');
    expect(resolveActiveSegmentText(emptySegA)).toBe('');
    expect(emptySegA.clauses).toEqual([]);
  });

  it('D03 & D04: surfaces OrphanedDraftReference cards on merge without auto-concatenation, auto-restores both on exact split-back, tracks manual clause provenance without fake highlights, and permanently clears deleted overrides', () => {
    const spanA = 'M03#actual.cat6.i0';
    const spanB = 'M05#actual.cat6.i0';
    const sigA = computeSpanSignature([spanA]);
    const sigB = computeSpanSignature([spanB]);
    const keyA = buildSegmentOverrideStorageKey({
      accountScope: 'acc-1',
      yearKey: 'year:2026',
      sessionEpoch: 1,
      role: 'project',
      spanSignature: sigA,
    });
    const keyB = buildSegmentOverrideStorageKey({
      accountScope: 'acc-1',
      yearKey: 'year:2026',
      sessionEpoch: 1,
      role: 'project',
      spanSignature: sigB,
    });

    const segmentOverrides: Record<string, any> = {
      [keyA]: {
        storageKey: keyA,
        accountScope: 'acc-1',
        yearKey: 'year:2026' as const,
        sessionEpoch: 1,
        role: 'project' as const,
        categoryId: 6 as ITEICategoryId,
        spanSignature: sigA,
        anchorSpanIds: [spanA],
        originalProjectName: '知识库模块A',
        months: [3],
        customText: '手改稿A：完成检索接口原型验证。',
        updatedAtRevision: 2,
      },
      [keyB]: {
        storageKey: keyB,
        accountScope: 'acc-1',
        yearKey: 'year:2026' as const,
        sessionEpoch: 1,
        role: 'project' as const,
        categoryId: 6 as ITEICategoryId,
        spanSignature: sigB,
        anchorSpanIds: [spanB],
        originalProjectName: '知识库模块B',
        months: [5],
        customText: '手改稿B：完成权限与审计模块联调。',
        updatedAtRevision: 3,
      },
    };

    // 1. Merge A + B into AB -> fresh auto draft on AB, 2 orphaned reference cards linked to AB
    const catMerged = makeEmptyCategories();
    const projAB = makeProject({
      projectId: 'p-ab',
      canonicalName: '知识库一体化平台',
      categoryId: 6,
      activeMonths: [3, 5],
      totalDays: 10,
      totalCentiDays: 1000,
      monthlyMatrix: {
        3: {
          month: 3,
          active: true,
          phase: '原型研发',
          allocatedDays: 4,
          summaryText: '完成检索接口设计',
          sourceSpanIds: [spanA],
          originalCategoryId: 6,
        },
        5: {
          month: 5,
          active: true,
          phase: '系统迭代',
          allocatedDays: 6,
          summaryText: '完成审计日志开发',
          sourceSpanIds: [spanB],
          originalCategoryId: 6,
        },
      },
      allSourceSpanIds: [spanA, spanB],
    });
    catMerged[6].projects = [projAB];
    catMerged[6].reconciledDays = 10;
    catMerged[6].reconciledCentiDays = 1000;

    const mergedDoc = synthesizeAssessmentDocument(
      makeBaseLedgerCore({ categories: catMerged, projects: [projAB] }),
      null,
      null,
      {
        accountScope: 'acc-1',
        yearKey: 'year:2026',
        sessionEpoch: 1,
        segmentOverrides,
      },
    );
    const segAB = mergedDoc.categorySegments[6][0];
    expect(segAB.hasCustomOverride).toBeFalsy();
    expect(resolveActiveSegmentText(segAB)).not.toContain('手改稿A');
    expect(resolveActiveSegmentText(segAB)).not.toContain('手改稿B');

    const orphanedMerged = computeOrphanedDraftReferences({
      accountScope: 'acc-1',
      yearKey: 'year:2026',
      sessionEpoch: 1,
      activeSegments: mergedDoc.categorySegments[6],
      segmentOverrides,
    });
    expect(orphanedMerged.orphanedDrafts).toHaveLength(2);
    expect(orphanedMerged.orphanedBySegmentId[segAB.segmentId]).toHaveLength(2);
    expect(
      orphanedMerged.orphanedDrafts.map((o) => o.originalProjectName).sort(),
    ).toEqual(['知识库模块A', '知识库模块B']);

    // 2. Split AB back into exact original sets A and B -> both custom overrides automatically restore!
    const catSplit = makeEmptyCategories();
    const projA = makeProject({
      projectId: 'p-a-restored',
      canonicalName: '知识库模块A',
      categoryId: 6,
      activeMonths: [3],
      totalDays: 4,
      totalCentiDays: 400,
      allSourceSpanIds: [spanA],
    });
    const projB = makeProject({
      projectId: 'p-b-restored',
      canonicalName: '知识库模块B',
      categoryId: 6,
      activeMonths: [5],
      totalDays: 6,
      totalCentiDays: 600,
      allSourceSpanIds: [spanB],
    });
    catSplit[6].projects = [projA, projB];
    catSplit[6].reconciledDays = 10;
    catSplit[6].reconciledCentiDays = 1000;

    const splitCore = makeBaseLedgerCore({
      categories: catSplit,
      projects: [projA, projB],
    });
    const splitDoc = synthesizeAssessmentDocument(splitCore, null, null, {
      accountScope: 'acc-1',
      yearKey: 'year:2026',
      sessionEpoch: 1,
      segmentOverrides,
    });
    expect(resolveActiveSegmentText(splitDoc.categorySegments[6][0])).toBe(
      '手改稿A：完成检索接口原型验证。',
    );
    expect(resolveActiveSegmentText(splitDoc.categorySegments[6][1])).toBe(
      '手改稿B：完成权限与审计模块联调。',
    );
    const orphanedAfterSplit = computeOrphanedDraftReferences({
      accountScope: 'acc-1',
      yearKey: 'year:2026',
      sessionEpoch: 1,
      activeSegments: splitDoc.categorySegments[6],
      segmentOverrides,
    });
    expect(orphanedAfterSplit.orphanedDrafts).toHaveLength(0);

    // 3. Custom clause provenance rules (§4.5 line 259): verbatim keeps anchors, rewrite gets segment spans + anchors:[], added sentence gets spans:[] + anchors:[]
    const sigAB = computeSpanSignature([spanA, spanB]);
    const keyAB = buildSegmentOverrideStorageKey({
      accountScope: 'acc-1',
      yearKey: 'year:2026',
      sessionEpoch: 1,
      role: 'project',
      spanSignature: sigAB,
    });
    const adjKey8 = buildSegmentOverrideStorageKey({
      accountScope: 'acc-1',
      yearKey: 'year:2026',
      sessionEpoch: 1,
      role: 'category_adjustment',
      spanSignature: 'cat_adj:8',
      categoryId: 8,
    });

    catMerged[8].reconciledDays = 5;
    catMerged[8].reconciledCentiDays = 500;
    catMerged[8].nonProjectDaysAdjustment = 5;
    catMerged[8].nonProjectAdjustmentCentiDays = 500;

    const customClauseDoc = synthesizeAssessmentDocument(
      makeBaseLedgerCore({ categories: catMerged, projects: [projAB] }),
      null,
      null,
      {
        accountScope: 'acc-1',
        yearKey: 'year:2026',
        sessionEpoch: 1,
        segmentOverrides: {
          [keyAB]: {
            storageKey: keyAB,
            accountScope: 'acc-1',
            yearKey: 'year:2026',
            sessionEpoch: 1,
            role: 'project',
            categoryId: 6,
            spanSignature: sigAB,
            anchorSpanIds: [spanA, spanB],
            originalProjectName: '知识库一体化平台',
            months: [3, 5],
            // Verbatim clause 1 ("完成检索接口设计") + rewritten clause 2 + newly added extra sentence!
            customText:
              '完成检索接口设计；重构审计日志与权限核验闭环。人工补充新员工培训分享1场。',
            updatedAtRevision: 5,
          },
          [adjKey8]: {
            storageKey: adjKey8,
            accountScope: 'acc-1',
            yearKey: 'year:2026',
            sessionEpoch: 1,
            role: 'category_adjustment',
            categoryId: 8,
            spanSignature: 'cat_adj:8',
            anchorSpanIds: [],
            originalProjectName: '其他分类调整说明',
            months: [9],
            customText: '承担部门日常保密检查与公共资产盘点配合工作（5天）。',
            updatedAtRevision: 5,
          },
        },
      },
    );

    const editedSegAB = customClauseDoc.categorySegments[6][0];
    expect(editedSegAB.clauses).toHaveLength(3);
    // Clause 0 matched verbatim -> keeps original 'raw' originKind and exact anchor
    expect(editedSegAB.clauses![0].originKind).toBe('raw');
    expect(editedSegAB.clauses![0].sourceSpanIds).toEqual([spanA]);
    expect(editedSegAB.clauses![0].anchors.length).toBe(1);
    // Clause 1 is primary rewritten clause -> 'manual', segment sourceSpanIds, NO fabricated single-cell anchors
    expect(editedSegAB.clauses![1].originKind).toBe('manual');
    expect(editedSegAB.clauses![1].sourceSpanIds).toEqual([spanA, spanB]);
    expect(editedSegAB.clauses![1].anchors).toEqual([]);
    // Clause 2 is extra added sentence -> 'manual', empty sourceSpanIds, empty anchors ("人工补充，无直接来源")
    expect(editedSegAB.clauses![2].originKind).toBe('manual');
    expect(editedSegAB.clauses![2].sourceSpanIds).toEqual([]);
    expect(editedSegAB.clauses![2].anchors).toEqual([]);

    // Adjustment-only segment override in Cat 8
    const editedAdj8 = customClauseDoc.categorySegments[8][0];
    expect(editedAdj8.mode).toBe('custom');
    expect(editedAdj8.hasCustomOverride).toBe(true);
    expect(editedAdj8.hoursConflictWarning).toBeUndefined(); // 5天 === 5天 reconciled
    expect(editedAdj8.clauses).toHaveLength(1);
    expect(editedAdj8.clauses![0].originKind).toBe('manual');
    expect(editedAdj8.clauses![0].sourceSpanIds).toEqual([]);
    expect(editedAdj8.clauses![0].anchors).toEqual([]);

    // 4. D04: Deleting override key ("恢复自动生成稿") permanently clears override and never rebounds
    delete segmentOverrides[keyA];
    const afterClearDoc = synthesizeAssessmentDocument(splitCore, null, null, {
      accountScope: 'acc-1',
      yearKey: 'year:2026',
      sessionEpoch: 1,
      segmentOverrides,
    });
    const clearedSegA = afterClearDoc.categorySegments[6][0];
    expect(clearedSegA.hasCustomOverride).toBeFalsy();
    expect(clearedSegA.customText).toBeUndefined();

    // 5. [Review BLOCKER-6] Multi-sentence full-paragraph free rewrite (zero verbatim matches) keeps segmentSourceSpanIds on the whole rewrite without splitting on '。' to strip sentence 2+
    const fullRewriteDoc = synthesizeAssessmentDocument(
      makeBaseLedgerCore({ categories: catMerged, projects: [projAB] }),
      null,
      null,
      {
        accountScope: 'acc-1',
        yearKey: 'year:2026',
        sessionEpoch: 1,
        segmentOverrides: {
          [keyAB]: {
            storageKey: keyAB,
            accountScope: 'acc-1',
            yearKey: 'year:2026',
            sessionEpoch: 1,
            role: 'project',
            categoryId: 6,
            spanSignature: sigAB,
            anchorSpanIds: [spanA, spanB],
            originalProjectName: '知识库一体化平台',
            months: [3, 5],
            customText:
              '围绕科研知识库一体化平台建设，完成检索接口架构重构。实现权限核验与全链路审计日志闭环运行。',
            updatedAtRevision: 6,
          },
        },
      },
    );
    const fullRewriteSeg = fullRewriteDoc.categorySegments[6][0];
    expect(fullRewriteSeg.clauses).toHaveLength(1);
    expect(fullRewriteSeg.clauses![0].originKind).toBe('manual');
    expect(fullRewriteSeg.clauses![0].sourceSpanIds).toEqual([spanA, spanB]);
    expect(fullRewriteSeg.clauses![0].anchors).toEqual([]);
    expect(resolveActiveSegmentText(clearedSegA)).toBe(
      clearedSegA.insertedFinalText.trim(),
    );
    expect(resolveActiveSegmentText(clearedSegA)).not.toContain('手改稿A');
  });
});

describe('Batch 3 §4.6 & §5.2: QuickPresetSelections, reconcileFlagshipSelections, docFieldOverrides & buildFinalizedDocument', () => {
  function buildMultiCategoryCore() {
    const categories = makeEmptyCategories();
    const pLong = makeProject({
      projectId: 'p-long-1',
      canonicalName: '高精度光纤传感专项',
      shortCode: '光纤传感',
      categoryId: 1,
      activeMonths: [2, 6, 10],
      startPhase: '调研设计',
      currentPhase: '验收交付',
      totalDays: 30,
      totalCentiDays: 3000,
      monthlyMatrix: {
        2: {
          month: 2,
          active: true,
          phase: '调研设计',
          allocatedDays: 8,
          summaryText: '完成光纤传感总体方案论证与指标分解',
          sourceSpanIds: ['M02#actual.cat1.i0'],
          originalCategoryId: 1,
        },
        6: {
          month: 6,
          active: true,
          phase: '原型研发',
          allocatedDays: 10,
          summaryText: '完成传感解调样机搭建与初步联调（完成度60%）',
          sourceSpanIds: ['M06#actual.cat1.i0'],
          originalCategoryId: 1,
        },
        10: {
          month: 10,
          active: true,
          phase: '验收交付',
          allocatedDays: 12,
          summaryText: '完成第三方检测试验与课题结题验收材料交付（完成度100%）',
          sourceSpanIds: ['M10#actual.cat1.i0'],
          originalCategoryId: 1,
        },
      },
      latestStateMetrics: [
        {
          key: '完成进度',
          kind: 'LATEST_WINS',
          valueText: '完成度100%',
          numericValue: 100,
          unit: '%',
          sourceSpanId: 'M10#actual.cat1.i0',
          month: 10,
          supersededHistory: [
            { month: 6, valueText: '完成度60%', sourceSpanId: 'M06#actual.cat1.i0' },
          ],
        },
      ],
      finalMilestoneSummary: '完成第三方检测试验与课题结题验收材料交付（完成度100%）',
      allSourceSpanIds: ['M02#actual.cat1.i0', 'M06#actual.cat1.i0', 'M10#actual.cat1.i0'],
    });
    categories[1].projects = [pLong];
    categories[1].reconciledDays = 30;
    categories[1].reconciledCentiDays = 3000;

    const pGov = makeProject({
      projectId: 'p-gov-1',
      canonicalName: '高端仪器产业链专题调研',
      categoryId: 5,
      activeMonths: [5],
      totalDays: 12,
      totalCentiDays: 1200,
      finalMilestoneSummary: '完成高端仪器产业链专题调研报告并上报主管部门',
      allSourceSpanIds: ['M05#actual.cat5.i0'],
    });
    categories[5].projects = [pGov];
    categories[5].reconciledDays = 12;
    categories[5].reconciledCentiDays = 1200;

    const pPlat = makeProject({
      projectId: 'p-plat-1',
      canonicalName: '科研知识库检索平台',
      categoryId: 6,
      activeMonths: [4, 9],
      totalDays: 18.25,
      totalCentiDays: 1825,
      finalMilestoneSummary: '完成科研知识库检索平台v2.0上线与权限治理',
      allSourceSpanIds: ['M04#actual.cat6.i0', 'M09#actual.cat6.i0'],
    });
    categories[6].projects = [pPlat];
    categories[6].reconciledDays = 18.25;
    categories[6].reconciledCentiDays = 1825;

    const pStd = makeProject({
      projectId: 'p-std-1',
      canonicalName: '智能传感器接口技术规范',
      categoryId: 7,
      activeMonths: [7],
      totalDays: 6,
      totalCentiDays: 600,
      finalMilestoneSummary: '完成智能传感器接口技术规范国家标准征求意见稿编制',
      allSourceSpanIds: ['M07#actual.cat7.i0'],
    });
    categories[7].projects = [pStd];
    categories[7].reconciledDays = 6;
    categories[7].reconciledCentiDays = 600;

    const projects = [pLong, pGov, pPlat, pStd];
    const core = makeBaseLedgerCore({
      meta: {
        employeeName: '林远航',
        department: '传感与仪器中心',
        jobTitle: '工程师',
      },
      categories,
      projects,
    });
    core.totalAnnualCentiDays = 6625;
    core.totalAnnualDays = 66.25;
    return { core, pLong, pGov, pPlat, pStd };
  }

  it('applies QuickPresetSelections (jobTitleOverride, roleFocus, proseVerbosity, flagshipProjectIds, selfEvalTags, nextYearMotto) & reconcileFlagshipSelections', () => {
    const { core, pLong, pGov, pPlat, pStd } = buildMultiCategoryCore();

    // 1. reconcileFlagshipSelections validates existence and exact spanSignature invariance (P1-03)
    const previousSigById: Record<string, string> = {
      [pPlat.projectId]: computeSpanSignature(pPlat.allSourceSpanIds),
      [pLong.projectId]: computeSpanSignature(['M02#actual.cat1.i0']), // mutated after merge!
      'p-deleted': computeSpanSignature(['M01#actual.cat3.i0']),
    };
    const reconciledFlagships = reconcileFlagshipSelections(
      [pPlat.projectId, pLong.projectId, 'p-deleted', pStd.projectId],
      previousSigById,
      [pLong, pGov, pPlat, pStd],
    );
    expect(reconciledFlagships.validProjectIds).toEqual([
      pPlat.projectId,
      pStd.projectId,
    ]);
    expect(reconciledFlagships.invalidatedProjectIds).toEqual([
      pLong.projectId,
      'p-deleted',
    ]);

    // 2. roleFocus reorders overview intro, goalsOverview, and pillars
    const docSupportFocus = synthesizeAssessmentDocument(core, null, null, {
      quickSelections: {
        jobTitleOverride: '正高级工程师',
        roleFocus: 'support_std',
        proseVerbosity: 'phase_summary',
        flagshipProjectIds: [pStd.projectId, pPlat.projectId],
        selfEvalTags: ['quality_secrecy', 'deep_innovation'],
        nextYearMotto: NEXT_YEAR_MOTTOS[1],
      },
    });

    expect(docSupportFocus.jobTitle).toBe('正高级工程师');
    expect(docSupportFocus.employeeName).toBe('林远航');

    // Under support_std focus, policy support / standard themes precede longitudinal research
    expect(
      docSupportFocus.reportOverviewIntro.indexOf('行业政策与专项材料支撑'),
    ).toBeLessThan(
      docSupportFocus.reportOverviewIntro.indexOf('纵向科研项目攻关'),
    );
    expect(docSupportFocus.reportOverviewPillars).toMatch(
      /^全年重点完成：1）(?:完成上级部门|开展技术标准)/,
    );

    const docPlatformFocus = synthesizeAssessmentDocument(core, null, null, {
      quickSelections: {
        roleFocus: 'platform_mgmt',
        proseVerbosity: 'concise_exec',
      },
    });
    expect(
      docPlatformFocus.reportOverviewIntro.indexOf('数字化平台与工具链建设'),
    ).toBeLessThan(
      docPlatformFocus.reportOverviewIntro.indexOf('纵向科研项目攻关'),
    );
    expect(docPlatformFocus.reportOverviewPillars).toMatch(
      /^全年重点完成：1）推进产业数据底座/,
    );

    // 3. proseVerbosity comparison: full_preserve vs phase_summary vs concise_exec
    const docFull = synthesizeAssessmentDocument(core, null, null, {
      quickSelections: { proseVerbosity: 'full_preserve' },
    });
    const segFull = docFull.categorySegments[1][0];
    const segPhase = docSupportFocus.categorySegments[1][0];
    const segConcise = docPlatformFocus.categorySegments[1][0];

    expect(segFull.clauses).toHaveLength(3);
    expect(segPhase.insertedFinalText).toContain('阶段');
    expect(segPhase.insertedFinalText).toContain('完成度100%');
    expect(segPhase.clauses!.every((c) => c.originKind === 'synthesized')).toBe(
      true,
    );
    // All 3 spans are preserved across phase_summary and concise_exec clauses
    expect(
      new Set(segPhase.clauses!.flatMap((c) => c.sourceSpanIds)),
    ).toEqual(new Set(pLong.allSourceSpanIds));
    expect(
      new Set(segConcise.clauses!.flatMap((c) => c.sourceSpanIds)),
    ).toEqual(new Set(pLong.allSourceSpanIds));
    expect(segConcise.insertedFinalText.length).toBeLessThan(
      segFull.insertedFinalText.length,
    );
    expect(segConcise.insertedFinalText.endsWith('。')).toBe(true);

    // 4. flagshipProjectIds drives support & tech achievements
    expect(docSupportFocus.flagshipSupportAchievements).toContain(
      '《智能传感器接口技术规范》',
    );
    expect(docSupportFocus.flagshipTechAchievements).toContain(
      '科研知识库检索平台',
    );

    // 5. selfEvalTags & nextYearMotto drive selfEvaluation and effortDirections
    expect(docSupportFocus.selfEvaluation).toContain('保密');
    expect(docSupportFocus.selfEvaluation).toContain('创新');
    expect(docSupportFocus.effortDirections).toContain(NEXT_YEAR_MOTTOS[1]);
  });

  it('applies docFieldOverrides and builds deeply frozen FinalizedDocument snapshot with exact CentiDays and active empty "" override preservation', () => {
    const { core, pLong, pPlat } = buildMultiCategoryCore();
    const sigLong = computeSpanSignature(pLong.allSourceSpanIds);
    const sigPlat = computeSpanSignature(pPlat.allSourceSpanIds);

    const keyLong = buildSegmentOverrideStorageKey({
      accountScope: 'acc-9',
      yearKey: 'year:2026',
      sessionEpoch: 2,
      role: 'project',
      spanSignature: sigLong,
    });
    const keyPlat = buildSegmentOverrideStorageKey({
      accountScope: 'acc-9',
      yearKey: 'year:2026',
      sessionEpoch: 2,
      role: 'project',
      spanSignature: sigPlat,
    });

    const synthOpts = {
      accountScope: 'acc-9',
      yearKey: 'year:2026' as const,
      sessionEpoch: 2,
      documentRevision: 7,
      sourceManifestHash: 'manifest-sha256-xyz',
      quickSelections: {
        flagshipProjectIds: [pPlat.projectId, 'stale-nonexistent-id'],
        nextYearMotto: NEXT_YEAR_MOTTOS[2],
      },
      docFieldOverrides: {
        employeeName: '周明轩',
        department: '智能传感研究室',
        jobTitle: '高级工程师',
        goalsOverview: '人工审定年度总目标。',
        'categoryGoals:1': '人工审定纵向目标。',
        'categoryIntro:1': '人工审定纵向导语（30天）。',
        selfEvaluation: '人工审定自我评价。',
        suggestions: '人工审定意见建议。',
      },
      segmentOverrides: {
        [keyLong]: {
          storageKey: keyLong,
          accountScope: 'acc-9',
          yearKey: 'year:2026' as const,
          sessionEpoch: 2,
          role: 'project' as const,
          categoryId: 1 as ITEICategoryId,
          spanSignature: sigLong,
          anchorSpanIds: pLong.allSourceSpanIds,
          originalProjectName: pLong.canonicalName,
          months: [2, 6, 10],
          customText: '手改纵向结题总结正文。',
          updatedAtRevision: 6,
        },
        // Explicit empty string "" override on pPlat must NOT fall back to finalMilestoneSummary!
        [keyPlat]: {
          storageKey: keyPlat,
          accountScope: 'acc-9',
          yearKey: 'year:2026' as const,
          sessionEpoch: 2,
          role: 'project' as const,
          categoryId: 6 as ITEICategoryId,
          spanSignature: sigPlat,
          anchorSpanIds: pPlat.allSourceSpanIds,
          originalProjectName: pPlat.canonicalName,
          months: [4, 9],
          customText: '',
          updatedAtRevision: 7,
        },
      },
    };

    const ledger = assembleCanonicalLedger(core, null, null, synthOpts);
    const finalized = buildFinalizedDocument(ledger, synthOpts);

    // Deep immutability check
    expect(Object.isFrozen(finalized)).toBe(true);
    expect(Object.isFrozen(finalized.orderedCategoryBlocks)).toBe(true);
    expect(Object.isFrozen(finalized.categories[1])).toBe(true);
    expect(Object.isFrozen(finalized.categories[1].segments)).toBe(true);
    expect(Object.isFrozen(finalized.categories[1].segments[0])).toBe(true);
    expect(Object.isFrozen(finalized.categories[1].segments[0].clauses)).toBe(true);

    // Metadata & docFieldOverrides
    expect(finalized.documentRevision).toBe(7);
    expect(finalized.accountScope).toBe('acc-9');
    expect(finalized.yearKey).toBe('year:2026');
    expect(finalized.sessionEpoch).toBe(2);
    expect(finalized.sourceManifestHash).toBe('manifest-sha256-xyz');
    expect(finalized.employeeName).toBe('周明轩');
    expect(finalized.department).toBe('智能传感研究室');
    expect(finalized.jobTitle).toBe('高级工程师');
    expect(finalized.goalsOverview).toBe('人工审定年度总目标。');
    expect(finalized.categoryGoals[1]).toBe('人工审定纵向目标。');
    expect(finalized.categoryExecutionIntro[1]).toBe('人工审定纵向导语（30天）。');
    expect(finalized.selfEvaluation).toBe('人工审定自我评价。');
    expect(finalized.suggestions).toBe('人工审定意见建议。');
    expect(finalized.nextYearMotto).toBe(NEXT_YEAR_MOTTOS[2]);
    expect(finalized.flagshipProjectIds).toEqual([pPlat.projectId]);

    // Exact CentiDays conservation across snapshot
    expect(finalized.totalAnnualCentiDays).toBe(6625);
    expect(finalized.reportOverviewIntro).toContain('66.25');
    expect(finalized.orderedCategoryBlocks.map((b) => b.categoryId)).toEqual([
      1, 2, 3, 4, 5, 6, 7, 8,
    ]);
    const blockSum = finalized.orderedCategoryBlocks.reduce(
      (acc, b) => acc + b.reconciledCentiDays,
      0,
    );
    expect(blockSum).toBe(6625);

    // Custom override resolved on Cat 1 segment
    const snapCat1Seg = finalized.categories[1].segments[0];
    expect(snapCat1Seg.isCustomOverridden).toBe(true);
    expect(snapCat1Seg.resolvedBodyText).toBe('手改纵向结题总结正文。');
    expect(snapCat1Seg.renderedFullText).toBe('【光纤传感】手改纵向结题总结正文。');
    expect(snapCat1Seg.reconciledCentiDays).toBe(3000);

    // Active empty "" override on Cat 6 segment stays "" (NEVER falls back to finalMilestoneSummary!)
    const snapCat6Seg = finalized.categories[6].segments[0];
    expect(snapCat6Seg.isCustomOverridden).toBe(true);
    expect(snapCat6Seg.resolvedBodyText).toBe('');
    expect(snapCat6Seg.renderedFullText).toBe('');
    expect(snapCat6Seg.reconciledCentiDays).toBe(1825);
  });
});
