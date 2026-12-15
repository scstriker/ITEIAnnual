import fs from 'node:fs';
import path from 'node:path';
import { describe, it, expect } from 'vitest';
import {
  ITEI_CATEGORIES,
  ITEI_CATEGORY_MAP,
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
  for (const m of activeMonths) {
    const sid = `M${String(m).padStart(2, '0')}#actual.cat${overrides.categoryId}.i0`;
    defaultMatrix[m] = {
      month: m,
      active: true,
      phase: m === activeMonths[0] ? startPhase : currentPhase,
      allocatedDays: (overrides.totalDays ?? 5) / activeMonths.length,
      summaryText: `${overrides.canonicalName}第${m}月推进工作`,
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
    // Cat 8 has 15 phantom/general days -> must still have a clean institutional segment in execution
    expect(doc.categorySegments[8].length).toBe(1);
    expect(doc.categorySegments[8][0].insertedFinalText).not.toBe('无');
    expect(doc.categorySegments[8][0].insertedFinalText).toContain('完成');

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

    // <del> early milestone & <ins> final statement
    expect(mdesSeg.deletedEarlyText).toBeDefined();
    expect(mdesSeg.deletedEarlyText).toMatch(/早期阶段（5[—-]6月）/);
    expect(mdesSeg.deletedEarlyText).toContain('227项');
    expect(mdesSeg.insertedFinalText).toContain('八类指标簇');
    expect(mdesSeg.insertedFinalText).not.toContain('- 5');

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

    // Total workdays strictly matches sum of 8 categories and appears in reportOverviewIntro
    const catSum =
      Math.round(
        ITEI_CATEGORIES.reduce(
          (acc, c) => acc + ledger.categories[c.id].reconciledDays,
          0,
        ) * 10,
      ) / 10;
    expect(ledger.totalAnnualDays).toBe(catSum);
    expect(doc.reportOverviewIntro).toContain(String(catSum));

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
