import { describe, expect, it } from 'vitest';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import {
  ITEI_CATEGORIES,
  ITEI_CATEGORY_MAP,
  type CanonicalAnnualLedger,
  type CanonicalProject,
  type CategoryLedger,
  type ITEICategoryId,
  type RevisionSegment,
} from '../src/core/contract';
import { exportAnnualXlsx } from '../src/exporters/xlsxExporter';
import { buildMonthlyDetailSheetData } from '../src/core/monthlyDetailRows';

const WorkbookCtor: typeof ExcelJS.Workbook =
  ExcelJS.Workbook ?? (ExcelJS as unknown as { default: typeof ExcelJS }).default.Workbook;

function createRealisticChenShiLedger(): CanonicalAnnualLedger {
  const p1: CanonicalProject = {
    projectId: 'PROJ-01',
    canonicalName: '23球管可靠性共性技术研究',
    shortCode: '23球管可靠性',
    aliases: ['23球管可靠性', '医用X射线球管可靠性项目'],
    categoryId: 1,
    observedCategories: [1],
    childProjectIds: [],
    activeMonths: [1, 6, 10],
    startPhase: '调研设计',
    currentPhase: '测试验证',
    phaseTrajectory: [
      { month: 1, phase: '调研设计' },
      { month: 6, phase: '系统迭代' },
      { month: 10, phase: '测试验证' },
    ],
    hasPhaseRegression: false,
    totalDays: 28.5,
    monthlyMatrix: {
      1: {
        month: 1,
        active: true,
        phase: '调研设计',
        allocatedDays: 8.5,
        summaryText: '完成球管寿命加速试验方案梳理',
        sourceSpanIds: ['M01#actual.cat1.i0'],
        originalCategoryId: 1,
      },
      6: {
        month: 6,
        active: true,
        phase: '系统迭代',
        allocatedDays: 10,
        summaryText: '完成华西专家咨询会组织与评价方案修订',
        sourceSpanIds: ['M06#actual.cat1.i0'],
        originalCategoryId: 1,
      },
      10: {
        month: 10,
        active: true,
        phase: '测试验证',
        allocatedDays: 10,
        summaryText: '完成性能一致性对比测试与阶段技术报告',
        sourceSpanIds: ['M10#actual.cat1.i0'],
        originalCategoryId: 1,
      },
    },
    latestStateMetrics: [
      {
        key: '测试样本批次',
        kind: 'LATEST_WINS',
        valueText: '完成3批次对比验证',
        numericValue: 3,
        unit: '批次',
        sourceSpanId: 'M10#actual.cat1.i0',
        month: 10,
      },
    ],
    accumulatedDeliverables: [
      {
        key: '申请专利',
        kind: 'ACCUMULATE_DEDUP',
        valueText: '申报发明专利《一种医用球管热态寿命加速评估方法》1项',
        numericValue: 1,
        unit: '项',
        sourceSpanId: 'M10#actual.cat1.i0',
        month: 10,
      },
    ],
    supersededMilestones: [],
    finalMilestoneSummary: '组织华西专家论证并完成3批次球管性能一致性测试验证，申报发明专利1项。',
    allSourceSpanIds: ['M01#actual.cat1.i0', 'M06#actual.cat1.i0', 'M10#actual.cat1.i0'],
  };

  const p2: CanonicalProject = {
    projectId: 'PROJ-02',
    canonicalName: '中元汇吉体外诊断仪器可靠性技术咨询',
    aliases: ['中元汇吉项目', '中元汇吉可靠性咨询'],
    categoryId: 3,
    observedCategories: [3],
    childProjectIds: [],
    activeMonths: [5, 6],
    startPhase: '调研设计',
    currentPhase: '验收交付',
    phaseTrajectory: [
      { month: 5, phase: '调研设计' },
      { month: 6, phase: '验收交付' },
    ],
    hasPhaseRegression: false,
    totalDays: 15,
    monthlyMatrix: {
      5: {
        month: 5,
        active: true,
        phase: '调研设计',
        allocatedDays: 7,
        summaryText: '开展整机故障模式FMEA摸底分析',
        sourceSpanIds: ['M05#actual.cat3.i0'],
        originalCategoryId: 3,
      },
      6: {
        month: 6,
        active: true,
        phase: '验收交付',
        allocatedDays: 8,
        summaryText: '交付可靠性设计咨询报告终稿并通过客户评审',
        sourceSpanIds: ['M06#actual.cat3.i0'],
        originalCategoryId: 3,
      },
    },
    latestStateMetrics: [],
    accumulatedDeliverables: [],
    supersededMilestones: [],
    finalMilestoneSummary: '完成FMEA摸底与可靠性设计咨询报告终稿交付。',
    allSourceSpanIds: ['M05#actual.cat3.i0', 'M06#actual.cat3.i0'],
  };

  const p3: CanonicalProject = {
    projectId: 'PROJ-03',
    canonicalName: '医疗器械产业数据系统（MDES）',
    shortCode: 'MDES',
    aliases: ['医疗装备行业数据调研', '注册数据调研', '医疗器械产业数据系统/MDES'],
    categoryId: 5,
    observedCategories: [5, 6],
    childProjectIds: [],
    activeMonths: [5, 6, 9],
    startPhase: '调研设计',
    currentPhase: '系统迭代',
    phaseTrajectory: [
      { month: 5, phase: '调研设计' },
      { month: 6, phase: '原型研发' },
      { month: 9, phase: '系统迭代' },
    ],
    hasPhaseRegression: false,
    totalDays: 24,
    monthlyMatrix: {
      5: {
        month: 5,
        active: true,
        phase: '调研设计',
        allocatedDays: 6,
        summaryText: '梳理227项医疗装备进出口与注册指标',
        sourceSpanIds: ['M05#actual.cat6.i1'],
        originalCategoryId: 6,
      },
      6: {
        month: 6,
        active: true,
        phase: '原型研发',
        allocatedDays: 8,
        summaryText: '完成多源数据清洗管线与可视化大屏原型',
        sourceSpanIds: ['M06#actual.cat5.i0'],
        originalCategoryId: 5,
      },
      9: {
        month: 9,
        active: true,
        phase: '系统迭代',
        allocatedDays: 10,
        summaryText: '扩展至412项核心指标并上线产业态势检索服务',
        sourceSpanIds: ['M09#actual.cat6.i0'],
        originalCategoryId: 6,
      },
    },
    latestStateMetrics: [
      {
        key: '指标数量',
        kind: 'LATEST_WINS',
        valueText: '412项核心产业指标',
        numericValue: 412,
        unit: '项',
        sourceSpanId: 'M09#actual.cat6.i0',
        month: 9,
      },
    ],
    accumulatedDeliverables: [],
    supersededMilestones: [],
    finalMilestoneSummary: '构建覆盖412项核心指标的医疗器械产业数据系统（MDES），支撑部委专题研判。',
    allSourceSpanIds: ['M05#actual.cat6.i1', 'M06#actual.cat5.i0', 'M09#actual.cat6.i0'],
  };

  const p4Parent: CanonicalProject = {
    projectId: 'PROJ-04',
    canonicalName: '专项管理系统原型',
    aliases: ['高质量专项管理系统原型'],
    categoryId: 6,
    observedCategories: [6],
    childProjectIds: ['PROJ-05'],
    activeMonths: [6, 7],
    startPhase: '原型研发',
    currentPhase: '原型研发',
    phaseTrajectory: [
      { month: 6, phase: '原型研发' },
      { month: 7, phase: '原型研发' },
    ],
    hasPhaseRegression: false,
    totalDays: 11,
    monthlyMatrix: {
      6: {
        month: 6,
        active: true,
        phase: '原型研发',
        allocatedDays: 4,
        summaryText: '完成高质量专项管理系统原型设计',
        sourceSpanIds: ['M06#actual.cat6.i1'],
        originalCategoryId: 6,
      },
      7: {
        month: 7,
        active: true,
        phase: '原型研发',
        allocatedDays: 7,
        summaryText: '完成多角色权限流转沙盘联调',
        sourceSpanIds: ['M07#actual.cat6.i0'],
        originalCategoryId: 6,
      },
    },
    latestStateMetrics: [],
    accumulatedDeliverables: [],
    supersededMilestones: [],
    finalMilestoneSummary: '完成专项管理通用底座原型研发，孵化后续子系统。',
    allSourceSpanIds: ['M06#actual.cat6.i1', 'M07#actual.cat6.i0'],
  };

  const p5Child: CanonicalProject = {
    projectId: 'PROJ-05',
    canonicalName: '传感器专项管理系统',
    aliases: ['传感器项目调度平台'],
    categoryId: 6,
    observedCategories: [6],
    parentProjectId: 'PROJ-04',
    childProjectIds: [],
    activeMonths: [8, 10],
    startPhase: '系统迭代',
    currentPhase: '持续运维',
    phaseTrajectory: [
      { month: 8, phase: '系统迭代' },
      { month: 10, phase: '持续运维' },
    ],
    hasPhaseRegression: false,
    totalDays: 14,
    monthlyMatrix: {
      8: {
        month: 8,
        active: true,
        phase: '系统迭代',
        allocatedDays: 8,
        summaryText: '基于原型裂变独立部署传感器专项调度模块',
        sourceSpanIds: ['M08#actual.cat6.i0'],
        originalCategoryId: 6,
      },
      10: {
        month: 10,
        active: true,
        phase: '持续运维',
        allocatedDays: 6,
        summaryText: '上线运行并完成软著登记材料提交',
        sourceSpanIds: ['M10#actual.cat6.i1'],
        originalCategoryId: 6,
      },
    },
    latestStateMetrics: [],
    accumulatedDeliverables: [
      {
        key: '软件著作权',
        kind: 'ACCUMULATE_DEDUP',
        valueText: '登记软著《传感器专项全周期管理系统V1.0》1项',
        numericValue: 1,
        unit: '项',
        sourceSpanId: 'M10#actual.cat6.i1',
        month: 10,
      },
    ],
    supersededMilestones: [],
    finalMilestoneSummary: '独立部署传感器专项管理系统并完成软著申报1项。',
    allSourceSpanIds: ['M08#actual.cat6.i0', 'M10#actual.cat6.i1'],
  };

  const p6Std: CanonicalProject = {
    projectId: 'PROJ-06',
    canonicalName: 'SWG26标准进度管理与团体标准研制',
    aliases: ['SWG26标准甘特图管理', '原子级制造团体标准'],
    categoryId: 7,
    observedCategories: [7],
    childProjectIds: [],
    activeMonths: [6, 8],
    startPhase: '调研设计',
    currentPhase: '验收交付',
    phaseTrajectory: [
      { month: 6, phase: '调研设计' },
      { month: 8, phase: '验收交付' },
    ],
    hasPhaseRegression: false,
    totalDays: 12,
    monthlyMatrix: {
      6: {
        month: 6,
        active: true,
        phase: '调研设计',
        allocatedDays: 6,
        summaryText: '推进SWG26标准甘特图管理与团体标准草案编制',
        sourceSpanIds: ['M06#actual.cat7.i0'],
        originalCategoryId: 7,
      },
      8: {
        month: 8,
        active: true,
        phase: '验收交付',
        allocatedDays: 6,
        summaryText: '完成《微机电传感器可靠性试验规范》团体标准送审稿',
        sourceSpanIds: ['M08#actual.cat7.i0'],
        originalCategoryId: 7,
      },
    },
    latestStateMetrics: [],
    accumulatedDeliverables: [
      {
        key: '标准研制',
        kind: 'ACCUMULATE_DEDUP',
        valueText: '形成《微机电传感器可靠性试验规范》团体标准送审稿',
        sourceSpanId: 'M08#actual.cat7.i0',
        month: 8,
      },
    ],
    supersededMilestones: [],
    finalMilestoneSummary: '支撑SWG26全周期标准进度跟踪，形成《微机电传感器可靠性试验规范》团体标准送审稿。',
    allSourceSpanIds: ['M06#actual.cat7.i0', 'M08#actual.cat7.i0'],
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
      projects: [],
      nonProjectDaysAdjustment: 0,
    };
  }

  categories[1] = {
    ...categories[1],
    reportedDaysSum: 28.5,
    itemizedDaysSum: 28.5,
    reconciledDays: 28.5,
    projects: [p1],
  };
  // Category 2 & 4 deliberately 0-day categories!
  categories[3] = {
    ...categories[3],
    reportedDaysSum: 15,
    itemizedDaysSum: 15,
    reconciledDays: 15,
    projects: [p2],
  };
  categories[5] = {
    ...categories[5],
    reportedDaysSum: 20,
    itemizedDaysSum: 24,
    reconciledDays: 24,
    projects: [p3],
  };
  categories[6] = {
    ...categories[6],
    reportedDaysSum: 20,
    itemizedDaysSum: 25,
    reconciledDays: 25,
    projects: [p4Parent, p5Child],
  };
  categories[7] = {
    ...categories[7],
    reportedDaysSum: 12,
    itemizedDaysSum: 12,
    reconciledDays: 12,
    projects: [p6Std],
  };
  // Category 8: Phantom hours non-project adjustment = 2 days (like 9月 B10 empty text, C10=2)
  categories[8] = {
    ...categories[8],
    reportedDaysSum: 2,
    itemizedDaysSum: 0,
    reconciledDays: 2,
    projects: [],
    nonProjectDaysAdjustment: 2,
  };

  const totalAnnualDays = Object.values(categories).reduce((acc, c) => acc + c.reconciledDays, 0);

  const makeSeg = (
    id: string,
    project: CanonicalProject,
    prefix: string,
    mode: RevisionSegment['mode'],
    overrides?: Partial<RevisionSegment>
  ): RevisionSegment => ({
    segmentId: id,
    projectId: project.projectId,
    categoryId: project.categoryId,
    titlePrefix: prefix,
    deletedEarlyText: '早期阶段中间进展表述',
    insertedFinalText: project.finalMilestoneSummary,
    conciseFinalText: `${project.canonicalName}（精简终态版）`,
    rawConcatFallbackText: `${project.canonicalName}（原始月报拼接兜底版）`,
    mode,
    provenance: project.allSourceSpanIds.map((spanId) => ({
      spanId,
      month: 6,
      cellRef: 'B8',
      originalCategoryId: project.categoryId,
      quote: project.canonicalName,
    })),
    aliasesMerged: project.aliases,
    phaseBadge: `${project.startPhase} → ${project.currentPhase}`,
    rationale: '跨月语义归并',
    ...overrides,
  });

  const categorySegments: Record<ITEICategoryId, RevisionSegment[]> = {
    1: [makeSeg('SEG-1', p1, '【23球管可靠性】', 'accepted')],
    2: [],
    3: [
      makeSeg('SEG-3', p2, '[中元汇吉体外诊断仪器可靠性技术咨询]：', 'custom', {
        customText: '按客户审定要求圆满交付可靠性FMEA及设计改进终稿（自定义审定文本）。',
      }),
    ],
    4: [],
    5: [makeSeg('SEG-5', p3, '', 'concise')],
    6: [
      makeSeg('SEG-6A', p4Parent, '', 'accepted'),
      makeSeg('SEG-6B', p5Child, '', 'reverted'),
    ],
    7: [makeSeg('SEG-7', p6Std, '', 'accepted')],
    8: [],
  };

  return {
    meta: {
      year: 2026,
      employeeName: '陈实',
      department: '传感与仪器中心',
      jobTitle: '工程师',
      horizontalContractCount: 1,
      horizontalRevenueWan: 38.5,
    },
    coveredMonths: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10],
    missingMonths: [11, 12],
    totalAnnualDays, // 28.5 + 15 + 24 + 25 + 12 + 2 = 106.5
    categories,
    projects: [p1, p2, p3, p4Parent, p5Child, p6Std],
    anomalies: [
      {
        id: 'ANOM-M07-B8',
        type: 'HOURS_MISMATCH',
        severity: 'warning',
        month: 7,
        categoryId: 6,
        cellRef: 'B8',
        spanId: 'M07#actual.cat6.i0',
        message: '7月 B8 分项提取工时之和(12天)与C8账面小计(5天)不一致',
        cellDays: 5,
        itemizedSumDays: 12,
        recommendedDays: 12,
      },
      {
        id: 'ANOM-M09-B10',
        type: 'PHANTOM_HOURS',
        severity: 'warning',
        month: 9,
        categoryId: 8,
        cellRef: 'B10',
        message: '9月 B10 无工作内容文本，但 C10 填报 2 天幽灵工时',
        cellDays: 2,
        itemizedSumDays: 0,
        recommendedDays: 2,
      },
      {
        id: 'ANOM-M07-B7',
        type: 'TRUNCATED_FRAGMENT',
        severity: 'info',
        month: 7,
        categoryId: 5,
        cellRef: 'B7',
        spanId: 'M07#actual.cat5.i0',
        message: '检出残缺半截废片 "(1) 原子级"',
      },
    ],
    arbitrations: [
      {
        id: 'ARB-HOURS-01',
        kind: 'HOURS_CONFLICT',
        title: '7月实验室和平台运维账实工时冲突',
        summary: '分项之和 12 天 > C8 账面 5 天',
        confidence: 0.92,
        month: 7,
        categoryId: 6,
        evidenceSpans: ['M07#actual.cat6.i0'],
        evidenceQuotes: ['[7月 B8] 专项管理系统多角色权限流转联调 -7'],
        options: [
          {
            optionId: 'OPT-ITEMIZED',
            label: '采用分项工时和（12天）',
            description: '避免漏记实际拆分条目工时',
            payload: { days: 12 },
          },
          {
            optionId: 'OPT-CELL',
            label: '保留C列账面小计（5天）',
            description: '严格以原表C8为准',
            payload: { days: 5 },
          },
        ],
        recommendedOptionId: 'OPT-ITEMIZED',
        selectedOptionId: 'OPT-ITEMIZED',
      },
      {
        id: 'ARB-DRIFT-01',
        kind: 'CATEGORY_DRIFT',
        title: 'MDES跨业务大类游移归口',
        summary: '5月/9月出现在实验室和平台运维，6月出现在政府支撑',
        confidence: 0.88,
        projectId: 'PROJ-03',
        categoryId: 5,
        evidenceSpans: ['M05#actual.cat6.i1', 'M06#actual.cat5.i0', 'M09#actual.cat6.i0'],
        evidenceQuotes: ['[6月 B7] 医疗装备行业数据调研'],
        options: [
          {
            optionId: 'OPT-CAT5',
            label: '统一归口至（5）政府支撑',
            description: '核心服务于部委医疗装备产业研判',
            payload: { categoryId: 5 },
          },
        ],
        recommendedOptionId: 'OPT-CAT5',
        selectedOptionId: 'OPT-CAT5',
      },
    ],
    projectSheetRecords: [
      {
        month: 6,
        tableType: 'longitudinal',
        name: '23球管可靠性',
        projectTypeOrSource: '国家重点研发计划',
        contractAmountWan: 240,
        receivedAmountWan: 120,
      },
      {
        month: 6,
        tableType: 'horizontal',
        name: '中元汇吉项目',
        projectTypeOrSource: '重庆中元汇吉生物技术股份有限公司',
        contractAmountWan: 38.5,
        receivedAmountWan: 38.5,
      },
      {
        month: 9,
        tableType: 'industrialization',
        name: '智能传感检测装备成果转化',
        projectTypeOrSource: '产业化推广合同',
        contractAmountWan: 15,
        receivedAmountWan: 10,
      },
    ],
    ipRecords: [
      {
        month: 10,
        title: '基于复杂网络的仪器仪表标准体系演化分析',
        venue: '仪器仪表学报',
        issue: '2026年第10期',
        authors: '陈实, 杜晓辉',
        rank: '1/2',
        grantNo: 'ISSN-0254-3087',
      },
    ],
    document: {
      coverYear: 2026,
      employeeName: '陈实',
      department: '传感与仪器中心',
      jobTitle: '工程师',
      goalsOverview: '支撑重点专项实施与部门数字化平台建设。',
      categoryGoals: {
        1: '推进23球管可靠性课题研究。',
        2: '',
        3: '完成中元汇吉横向技术服务交付。',
        4: '',
        5: '支撑部委医疗装备产业数据研判。',
        6: '推进部门科研管理信息化平台建设。',
        7: '支撑SWG26标准化工作。',
        8: '',
      },
      reportOverviewIntro: '2026年度累计核定有效工时106.5天。',
      reportOverviewPillars: '1）纵向科研攻关；2）产业数据平台与标准支撑。',
      flagshipSupportAchievements:
        '建成覆盖412项指标的医疗器械产业数据系统（MDES），有力支撑行业监管与SWG26标准推进。',
      flagshipTechAchievements:
        '突破医用球管热态寿命加速评估关键核心技术，完成3批次性能一致性验证与横向FMEA可靠性咨询交付。',
      categoryExecutionIntro: {
        1: '全年承担纵向课题1项：',
        3: '全年执行横向技术服务合同1项（合同额38.5万元）：',
      },
      categorySegments,
      selfEvaluation: '工作扎实严谨。',
      effortDirections: '深化高端医疗装备可靠性研究。',
      suggestions: '持续完善科研数字化底座。',
      lintFixesApplied: [],
    },
  };
}

function collectSheetText(ws: ExcelJS.Worksheet): string {
  const parts: string[] = [];
  ws.eachRow({ includeEmpty: false }, (row) => {
    row.eachCell({ includeEmpty: false }, (cell) => {
      const val = cell.value;
      if (val === null || val === undefined) return;
      if (typeof val === 'object' && 'formula' in val) {
        parts.push(`=${val.formula}=>${String(val.result ?? '')}`);
      } else {
        parts.push(String(val));
      }
    });
  });
  return parts.join('\n');
}

describe('AC-007: exportAnnualXlsx 2-Sheet Plain-Chinese Ledger Exporter', () => {
  it('exports a valid Uint8Array XLSX that round-trips cleanly via ExcelJS with 2 plain-Chinese sheets and fullCalcOnLoad=true', async () => {
    const ledger = createRealisticChenShiLedger();
    const bytes = await exportAnnualXlsx(ledger);

    expect(bytes).toBeInstanceOf(Uint8Array);
    expect(bytes.byteLength).toBeGreaterThan(2000);
    // PK\x03\x04 ZIP magic header
    expect(Array.from(bytes.slice(0, 4))).toEqual([0x50, 0x4b, 0x03, 0x04]);

    // Verify workbook.xml has fullCalcOnLoad="1"
    const zip = await JSZip.loadAsync(bytes);
    const workbookXml = await zip.file('xl/workbook.xml')!.async('string');
    expect(workbookXml).toContain('fullCalcOnLoad="1"');

    // Round-trip load via ExcelJS
    const wb = new WorkbookCtor();
    await wb.xlsx.load(bytes as unknown as ExcelJS.Buffer);

    expect(wb.worksheets.map((ws) => ws.name)).toEqual(['年度工作汇总', '各月进度明细']);
  });

  it('Sheet 1 (年度工作汇总) merges flagship achievements header with 8-category summary, ITEI Navy styles, resolveActiveSegmentText modes, 0-day empty content, and live SUM conservation', async () => {
    const ledger = createRealisticChenShiLedger();
    const bytes = await exportAnnualXlsx(ledger);
    const wb = new WorkbookCtor();
    await wb.xlsx.load(bytes as unknown as ExcelJS.Buffer);

    const ws1 = wb.getWorksheet('年度工作汇总')!;
    expect(ws1).toBeDefined();

    // Row 1 Banner A1:D1 merged with year, employee, department, and month coverage prompt
    const a1 = ws1.getCell('A1');
    expect(a1.isMerged).toBe(true);
    expect(ws1.getCell('D1').master.address).toBe('A1');
    const bannerText = String(a1.value ?? '');
    expect(bannerText).toContain('2026年度工作汇总表（陈实 · 传感与仪器中心）');
    expect(bannerText).toMatch(/1.*10月/);
    expect(bannerText).toMatch(/11.*12/);

    // Rows 2..4: Flagship achievements header merged from old Sheet 3
    expect(String(ws1.getCell('A2').value)).toBe('本年度标志性成果');
    const subFill = ws1.getCell('A2').fill as ExcelJS.FillPattern;
    expect(subFill.fgColor?.argb?.toUpperCase()).toBe('FFEBF1F6');
    expect(String(ws1.getCell('A3').value)).toContain('支撑类');
    expect(String(ws1.getCell('B3').value)).toContain('医疗器械产业数据系统（MDES）');
    expect(String(ws1.getCell('A4').value)).toContain('技术类');
    expect(String(ws1.getCell('B4').value)).toContain('医用球管热态寿命加速评估');

    // Row 6 headers & ITEI Deep Navy #044470 styling
    const expectedHeaders = ['业务分类', '年度主要工作内容', '项目数', '累计天数'];
    expectedHeaders.forEach((title, idx) => {
      const cell = ws1.getRow(6).getCell(idx + 1);
      expect(cell.value).toBe(title);
      const fill = cell.fill as ExcelJS.FillPattern;
      expect(fill.type).toBe('pattern');
      expect(fill.fgColor?.argb?.toUpperCase()).toBe('FF044470');
      expect(cell.font?.name).toBe('微软雅黑');
      expect(cell.font?.size).toBe(11);
      expect(cell.font?.bold).toBe(true);
      expect(cell.font?.color?.argb?.toUpperCase()).toBe('FFFFFFFF');
      expect(cell.alignment?.vertical).toBe('middle');
      expect(cell.alignment?.wrapText).toBe(true);
    });

    // Rows 7..14: Categories 1..8
    expect(String(ws1.getCell('A7').value)).toContain('纵向项目执行');
    expect(String(ws1.getCell('B7').value)).toContain('【23球管可靠性】');
    expect(String(ws1.getCell('B7').value)).toContain(
      '组织华西专家论证并完成3批次球管性能一致性测试验证',
    );
    expect(ws1.getCell('D7').value).toBe(28.5);

    // Cat 2 (Row 8) & Cat 4 (Row 10): 0-day categories -> 0 days and empty content (never "无")
    expect(ws1.getCell('B8').value ?? '').toBe('');
    expect(ws1.getCell('D8').value).toBe(0);
    expect(ws1.getCell('B10').value ?? '').toBe('');
    expect(ws1.getCell('D10').value).toBe(0);

    // Cat 3 (Row 9): custom mode via resolveActiveSegmentText
    expect(String(ws1.getCell('B9').value)).toContain('自定义审定文本');
    expect(ws1.getCell('D9').value).toBe(15);

    // Cat 5 (Row 11): concise mode
    expect(String(ws1.getCell('B11').value)).toContain('医疗器械产业数据系统（MDES）（精简终态版）');
    expect(ws1.getCell('D11').value).toBe(24);

    // Cat 6 (Row 12): accepted + reverted modes
    expect(String(ws1.getCell('B12').value)).toContain('完成专项管理通用底座原型研发');
    expect(String(ws1.getCell('B12').value)).toContain('传感器专项管理系统（原始月报拼接兜底版）');
    expect(ws1.getCell('D12').value).toBe(25);

    // Cat 8 (Row 14): 2 phantom days, no fabricated fake project content
    expect(ws1.getCell('B14').value ?? '').toBe('');
    expect(ws1.getCell('D14').value).toBe(2);

    // Row 15 (全年合计): Live SUM formulas + exact workday conservation
    expect(String(ws1.getCell('A15').value)).toContain('全年合计');
    const c15 = ws1.getCell('C15').value as ExcelJS.CellFormulaValue;
    const d15 = ws1.getCell('D15').value as ExcelJS.CellFormulaValue;
    expect(c15).toEqual({ formula: 'SUM(C7:C14)', result: 6 });
    expect(d15).toEqual({ formula: 'SUM(D7:D14)', result: ledger.totalAnnualDays });

    let sumRowsD = 0;
    for (let r = 7; r <= 14; r++) {
      sumRowsD += Number(ws1.getCell(`D${r}`).value ?? 0);
    }
    expect(sumRowsD).toBe(ledger.totalAnnualDays);
    expect(ledger.totalAnnualDays).toBe(106.5);
  });

  it('Sheet 2 (各月进度明细) renders 12-month progress table with frozen project name column and live SUM formula conserving total days', async () => {
    const ledger = createRealisticChenShiLedger();
    const bytes = await exportAnnualXlsx(ledger);
    const wb = new WorkbookCtor();
    await wb.xlsx.load(bytes as unknown as ExcelJS.Buffer);

    const ws2 = wb.getWorksheet('各月进度明细')!;
    expect(ws2).toBeDefined();

    const headers = [
      '项目名称',
      '所属分类',
      '年度进展',
      '1月',
      '2月',
      '3月',
      '4月',
      '5月',
      '6月',
      '7月',
      '8月',
      '9月',
      '10月',
      '11月',
      '12月',
      '合计天数',
    ];
    headers.forEach((h, idx) => {
      expect(ws2.getRow(2).getCell(idx + 1).value).toBe(h);
    });

    // Row 3 is PROJ-01 (active in months 1, 6, 10; inactive in month 2 -> '—')
    expect(ws2.getCell('A3').value).toBe('23球管可靠性共性技术研究');
    expect(String(ws2.getCell('B3').value)).toBe(ITEI_CATEGORY_MAP[1].name);
    expect(ws2.getCell('C3').value).toBe('调研设计 → 测试验证');

    // Col D = 1月 (active), Col E = 2月 (inactive), Col I = 6月 (active)
    expect(String(ws2.getCell('D3').value)).toBe('完成球管寿命加速试验方案梳理（8.5天）');
    expect(ws2.getCell('E3').value).toBe('—');
    expect(String(ws2.getCell('I3').value)).toBe('完成华西专家咨询会组织与评价方案修订（10天）');
    expect(ws2.getCell('P3').value).toBe(28.5);

    // Check bottom total SUM formula in Column P conserving ledger.totalAnnualDays
    const sheetText = collectSheetText(ws2);
    expect(sheetText).toMatch(/=SUM\(P3:P\d+\)=>106\.5/);
    // No engineering jargon like ADJ-00 or 审计日志
    expect(sheetText).not.toContain('ADJ-00');
    expect(sheetText).not.toContain('审计日志');
  });

  it('handles an empty/minimal 0-project ledger gracefully without broken Excel formula ranges', async () => {
    const base = createRealisticChenShiLedger();
    for (const def of ITEI_CATEGORIES) {
      base.categories[def.id] = {
        categoryId: def.id,
        categoryName: def.name,
        fullLabel: def.fullLabel,
        reportedDaysSum: 0,
        itemizedDaysSum: 0,
        reconciledDays: 0,
        projects: [],
        nonProjectDaysAdjustment: 0,
      };
      base.document.categorySegments[def.id] = [];
    }
    base.projects = [];
    base.totalAnnualDays = 0;
    base.anomalies = [];
    base.arbitrations = [];
    base.ipRecords = [];
    base.projectSheetRecords = [];
    base.coveredMonths = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12];
    base.missingMonths = [];

    const bytes = await exportAnnualXlsx(base);
    const zip = await JSZip.loadAsync(bytes);
    const sheet1Xml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    expect(sheet1Xml).toContain('<f>SUM(D7:D14)</f><v>0</v>');

    const wb = new WorkbookCtor();
    await wb.xlsx.load(bytes as unknown as ExcelJS.Buffer);

    expect(wb.worksheets).toHaveLength(2);
    const ws1 = wb.getWorksheet('年度工作汇总')!;
    const d15 = ws1.getCell('D15').value as ExcelJS.CellFormulaValue;
    expect(d15.formula).toBe('SUM(D7:D14)');
    expect(d15.result ?? 0).toBe(0);
  });

  it('matches buildMonthlyDetailSheetData row-for-row with exported Sheet 2 rows and SUM formula', async () => {
    const ledger = createRealisticChenShiLedger();
    const detailData = buildMonthlyDetailSheetData(ledger);

    expect(detailData.isEmpty).toBe(false);
    expect(detailData.projectCount).toBe(ledger.projects.length);
    expect(detailData.projectRows).toHaveLength(6);
    expect(detailData.sumProjectDays).toBe(104.5);
    expect(detailData.nonProjectDiff).toBe(2);
    expect(detailData.nonProjectAdjustmentRow).toEqual({
      rowId: '__non_project_adjustment__',
      label: '其他零散工作',
      categoryName: '零散事项',
      progressText: '—',
      totalDays: 2,
      totalCentiDays: 200,
    });
    expect(detailData.totalAnnualDays).toBe(106.5);

    const bytes = await exportAnnualXlsx(ledger);
    const wb = new WorkbookCtor();
    await wb.xlsx.load(bytes as unknown as ExcelJS.Buffer);
    const ws2 = wb.getWorksheet('各月进度明细')!;

    detailData.projectRows.forEach((pRow, idx) => {
      const excelRowNum = 3 + idx;
      expect(ws2.getCell(`A${excelRowNum}`).value).toBe(pRow.canonicalName);
      expect(ws2.getCell(`B${excelRowNum}`).value).toBe(pRow.categoryName);
      expect(ws2.getCell(`C${excelRowNum}`).value).toBe(pRow.progressText);
      expect(ws2.getCell(`P${excelRowNum}`).value).toBe(pRow.totalDays);
    });

    const adjRowNum = 3 + detailData.projectRows.length;
    expect(ws2.getCell(`A${adjRowNum}`).value).toBe(detailData.nonProjectAdjustmentRow!.label);
    expect(ws2.getCell(`B${adjRowNum}`).value).toBe(detailData.nonProjectAdjustmentRow!.categoryName);
    expect(ws2.getCell(`C${adjRowNum}`).value).toBe(detailData.nonProjectAdjustmentRow!.progressText);
    expect(ws2.getCell(`P${adjRowNum}`).value).toBe(detailData.nonProjectAdjustmentRow!.totalDays);

    const totalRowNum = adjRowNum + 1;
    expect(ws2.getCell(`P${totalRowNum}`).value).toEqual({
      formula: `SUM(P3:P${adjRowNum})`,
      result: detailData.totalAnnualDays,
    });
  });
});
