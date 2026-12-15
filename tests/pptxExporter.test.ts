import { execFileSync, spawnSync } from 'node:child_process';
import fs from 'node:fs/promises';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import {
  ITEI_CATEGORIES,
  type CanonicalAnnualLedger,
  type CanonicalProject,
  type CategoryLedger,
  type ITEICategoryId,
  type ProjectPhase,
  type RevisionSegment,
} from '../src/core/contract';
import { exportAnnualPptx } from '../src/exporters/pptxExporter';

function makeProject(params: {
  projectId: string;
  canonicalName: string;
  shortCode?: string;
  aliases?: string[];
  categoryId: ITEICategoryId;
  observedCategories?: ITEICategoryId[];
  parentProjectId?: string;
  childProjectIds?: string[];
  activeMonths: number[];
  startPhase: ProjectPhase;
  currentPhase: ProjectPhase;
  totalDays: number;
  finalMilestoneSummary: string;
}): CanonicalProject {
  const monthlyMatrix: CanonicalProject['monthlyMatrix'] = {};
  const perMonthDays = Number((params.totalDays / Math.max(params.activeMonths.length, 1)).toFixed(1));
  params.activeMonths.forEach((m, idx) => {
    const phase = idx === 0 ? params.startPhase : params.currentPhase;
    monthlyMatrix[m] = {
      month: m,
      active: true,
      phase,
      allocatedDays:
        idx === params.activeMonths.length - 1
          ? Number((params.totalDays - perMonthDays * (params.activeMonths.length - 1)).toFixed(1))
          : perMonthDays,
      summaryText: `${params.canonicalName} ${m}月阶段进展`,
      sourceSpanIds: [`M${String(m).padStart(2, '0')}#actual.cat${params.categoryId}.i0`],
      originalCategoryId: params.categoryId,
    };
  });

  return {
    projectId: params.projectId,
    canonicalName: params.canonicalName,
    shortCode: params.shortCode,
    aliases: params.aliases ?? [],
    categoryId: params.categoryId,
    observedCategories: params.observedCategories ?? [params.categoryId],
    parentProjectId: params.parentProjectId,
    childProjectIds: params.childProjectIds ?? [],
    activeMonths: params.activeMonths,
    startPhase: params.startPhase,
    currentPhase: params.currentPhase,
    phaseTrajectory: params.activeMonths.map((m, idx) => ({
      month: m,
      phase: idx === 0 ? params.startPhase : params.currentPhase,
    })),
    hasPhaseRegression: false,
    totalDays: params.totalDays,
    monthlyMatrix,
    latestStateMetrics: [],
    accumulatedDeliverables: [],
    supersededMilestones: [],
    finalMilestoneSummary: params.finalMilestoneSummary,
    allSourceSpanIds: params.activeMonths.map(
      (m) => `M${String(m).padStart(2, '0')}#actual.cat${params.categoryId}.i0`,
    ),
  };
}

function makeSegment(
  proj: CanonicalProject,
  overrides?: Partial<RevisionSegment>,
): RevisionSegment {
  return {
    segmentId: `seg-${proj.projectId}`,
    projectId: proj.projectId,
    categoryId: proj.categoryId,
    titlePrefix: proj.shortCode ? `【${proj.shortCode}】` : `[${proj.canonicalName}]：`,
    deletedEarlyText: `${proj.canonicalName}早期阶段记录`,
    insertedFinalText: proj.finalMilestoneSummary,
    conciseFinalText: `${proj.canonicalName}精简版交付总结。`,
    rawConcatFallbackText: `${proj.canonicalName}原始月报拼接文本。`,
    mode: 'accepted',
    provenance: proj.activeMonths.map((m) => ({
      spanId: `M${String(m).padStart(2, '0')}#actual.cat${proj.categoryId}.i0`,
      month: m,
      cellRef: `B${proj.categoryId + 2}`,
      originalCategoryId: proj.categoryId,
      quote: `${proj.canonicalName}-${m}月`,
    })),
    aliasesMerged: proj.aliases,
    phaseBadge: `${proj.startPhase}(${proj.activeMonths[0]}月) → ${proj.currentPhase}(${proj.activeMonths[proj.activeMonths.length - 1]}月)`,
    rationale: '跨月终态自动合成',
    ...overrides,
  };
}

function buildFixtureLedger(options?: {
  includePhantomOtherCategory?: boolean;
}): CanonicalAnnualLedger {
  const cat1Projects: CanonicalProject[] = [
    makeProject({
      projectId: 'p-cat1-1',
      canonicalName: '医用高频超声换能器阵列可靠性研究',
      shortCode: '22超声',
      categoryId: 1,
      activeMonths: [1, 2, 3, 6, 9],
      startPhase: '原型研发',
      currentPhase: '验收交付',
      totalDays: 16.5,
      finalMilestoneSummary:
        '完成高频换能器声场均匀性对比试验与寿命加速验证报告，支撑课题综合绩效评价材料归档。',
    }),
    makeProject({
      projectId: 'p-cat1-2',
      canonicalName: '医用X射线球管可靠性评估技术研究',
      shortCode: '23球管可靠性',
      categoryId: 1,
      activeMonths: [3, 4, 7, 8, 10],
      startPhase: '调研设计',
      currentPhase: '测试验证',
      totalDays: 12,
      finalMilestoneSummary:
        '构建球管热载荷循环退化评估模型，完成3批次工况监测数据清洗与阶段技术报告编制。',
    }),
  ];

  const cat3Projects: CanonicalProject[] = [
    makeProject({
      projectId: 'p-cat3-1',
      canonicalName: '工业流体传感器标定数据分析委托研发',
      categoryId: 3,
      activeMonths: [4, 5, 8],
      startPhase: '调研设计',
      currentPhase: '验收交付',
      totalDays: 15,
      finalMilestoneSummary:
        '围绕多温区动态标定补偿算法开展闭环验证，交付上位机批处理分析模块并通过委托方验收。',
    }),
  ];

  const cat5Projects: CanonicalProject[] = [
    makeProject({
      projectId: 'p-cat5-1',
      canonicalName: '光子计数CT（PCCT）产业专题调研报告',
      shortCode: 'PCCT专题',
      categoryId: 5,
      activeMonths: [2, 5, 6],
      startPhase: '调研设计',
      currentPhase: '验收交付',
      totalDays: 14,
      finalMilestoneSummary:
        '梳理国内外光子计数探测器核心供应链与注册准入态势，形成专项决策参考报告上报主管部门。',
    }),
  ];

  // Category 6: 6 projects (> 4) to test multi-slide pagination (1/2, 2/2) + long text handling
  const cat6Projects: CanonicalProject[] = [
    makeProject({
      projectId: 'p-cat6-1',
      canonicalName: '医疗器械产业数据系统（MDES）',
      shortCode: 'MDES',
      aliases: ['医疗装备数据调研', '行业数据调研', '注册数据调研'],
      categoryId: 6,
      observedCategories: [5, 6],
      activeMonths: [5, 6, 7, 8, 9, 10],
      startPhase: '调研设计',
      currentPhase: '持续运维',
      totalDays: 28,
      finalMilestoneSummary:
        '贯通国内外注册审评、招采与细分产业链多维数据库，上线智能检索分析看板并支撑日常行业监测查询服务，累计纳管指标体系覆盖六大核心装备领域且实现月度自动化增量同步与质量稽核闭环。',
    }),
    makeProject({
      projectId: 'p-cat6-2',
      canonicalName: '专项管理系统原型底座',
      categoryId: 6,
      childProjectIds: ['p-cat6-3', 'p-cat6-4'],
      activeMonths: [6, 7],
      startPhase: '立项论证',
      currentPhase: '原型研发',
      totalDays: 11,
      finalMilestoneSummary: '完成统一权限模型、表单工作流与多租户台账原型底座设计验证。',
    }),
    makeProject({
      projectId: 'p-cat6-3',
      canonicalName: '传感器专项项目管理系统',
      parentProjectId: 'p-cat6-2',
      categoryId: 6,
      activeMonths: [8, 9, 10],
      startPhase: '系统迭代',
      currentPhase: '持续运维',
      totalDays: 14.5,
      finalMilestoneSummary: '由专项原型裂变独立演进，实现课题里程碑跟踪、经费执行看板与在线材料归档。',
    }),
    makeProject({
      projectId: 'p-cat6-4',
      canonicalName: '技术就绪度（TRL/MRL）综合评价软件',
      shortCode: 'TRL评价系统',
      parentProjectId: 'p-cat6-2',
      categoryId: 6,
      activeMonths: [8, 9, 10],
      startPhase: '系统迭代',
      currentPhase: '测试验证',
      totalDays: 13,
      finalMilestoneSummary: '统一技术与制造成熟度准则矩阵，支持专家在线打分、证据链核验与评估报告一键导出。',
    }),
    makeProject({
      projectId: 'p-cat6-5',
      canonicalName: '行业研究报告协同平台（ITEIResearch）',
      shortCode: 'ITEIResearch',
      aliases: ['研究报告生成平台'],
      categoryId: 6,
      activeMonths: [3, 4, 7, 10],
      startPhase: '原型研发',
      currentPhase: '持续运维',
      totalDays: 16,
      finalMilestoneSummary: '构建结构化文献引证与多章节协同编纂流水线，显著缩短专题研究报告成稿周期。',
    }),
    makeProject({
      projectId: 'p-cat6-6',
      canonicalName: '中心门户导航与语音纪要服务（ITEINav/Whisper）',
      shortCode: 'ITEINav',
      categoryId: 6,
      activeMonths: [1, 4, 8, 9, 10],
      startPhase: '系统迭代',
      currentPhase: '持续运维',
      totalDays: 15,
      finalMilestoneSummary: '完成中心内部工具统一认证门户与多说话人会议语音转写归档服务稳定运维。',
    }),
  ];

  const cat7Projects: CanonicalProject[] = [
    makeProject({
      projectId: 'p-cat7-1',
      canonicalName: 'MEMS流体黏度传感器测试方法国家标准预研',
      categoryId: 7,
      activeMonths: [2, 6, 9],
      startPhase: '立项论证',
      currentPhase: '调研设计',
      totalDays: 10,
      finalMilestoneSummary: '完成国内外标准体系复杂网络比对分析与试验验证草案初稿编制。',
    }),
  ];

  const projectsByCat: Record<ITEICategoryId, CanonicalProject[]> = {
    1: cat1Projects,
    2: [], // 0-day empty category -> MUST BE SKIPPED in slides 4..K
    3: cat3Projects,
    4: [], // 0-day empty category -> MUST BE SKIPPED in slides 4..K
    5: cat5Projects,
    6: cat6Projects,
    7: cat7Projects,
    8: [], // 0-day unless includePhantomOtherCategory is true
  };

  const categories = {} as Record<ITEICategoryId, CategoryLedger>;
  const categorySegments = {} as Record<ITEICategoryId, RevisionSegment[]>;
  const categoryGoals = {} as Record<ITEICategoryId, string>;

  let totalAnnualDays = 0;
  for (const def of ITEI_CATEGORIES) {
    const projs = projectsByCat[def.id];
    const projSum = projs.reduce((acc, p) => acc + p.totalDays, 0);
    const nonProjAdj = def.id === 8 && options?.includePhantomOtherCategory ? 2 : 0;
    const reconciledDays = Number((projSum + nonProjAdj).toFixed(1));
    totalAnnualDays = Number((totalAnnualDays + reconciledDays).toFixed(1));

    categories[def.id] = {
      categoryId: def.id,
      categoryName: def.name,
      fullLabel: def.fullLabel,
      reportedDaysSum: reconciledDays,
      itemizedDaysSum: projSum,
      reconciledDays,
      projects: projs,
      nonProjectDaysAdjustment: nonProjAdj,
    };

    categorySegments[def.id] = projs.map((p) => {
      if (p.projectId === 'p-cat7-1') {
        return makeSegment(p, {
          mode: 'custom',
          customText: '定制修订定稿：完成MEMS流体传感器标准体系网络比对及预研草案编制。',
        });
      }
      return makeSegment(p);
    });
    categoryGoals[def.id] = projs.length > 0 ? `推进${def.name}重点任务按期高质量交付。` : '';
  }

  const allProjects = Object.values(projectsByCat).flat();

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
    totalAnnualDays,
    categories,
    projects: allProjects,
    arbitrations: [],
    anomalies: [],
    ipRecords: [
      {
        month: 9,
        title: '一种多温区传感器动态标定方法及系统',
        venue: '国家发明专利',
        rank: '第一发明人',
      },
    ],
    projectSheetRecords: [],
    document: {
      coverYear: 2026,
      employeeName: '陈实',
      department: '传感与仪器中心',
      jobTitle: '工程师',
      goalsOverview: '围绕研究所与传感与仪器中心年度战略重点，扎实推进科研攻关与数字化平台建设。',
      categoryGoals,
      reportOverviewIntro: `2026年1至10月累计核定投入工作量${totalAnnualDays}天，覆盖5大业务板块共11项重点归并任务。`,
      reportOverviewPillars:
        '全年重点完成：1）推进22超声与23球管可靠性两项纵向课题关键试验；2）高质量交付横向标定算法研发合同；3）报送PCCT产业专题支撑报告；4）构建MDES、TRL评价与ITEIResearch等平台软件矩阵。',
      flagshipSupportAchievements:
        '1）编制光子计数CT（PCCT）产业专题调研报告，深度支撑部委装备司行业态势研判；2）建设医疗器械产业数据系统（MDES），实现跨源注册与招采数据常态化汇聚监测。',
      flagshipTechAchievements:
        '1）突破高频超声换能器声场退化测试与X射线球管热循环可靠性建模方法；2）完成专项管理系统底座向传感器项目管理、TRL/MRL综合评价软件的模块化裂变落地，申请发明专利1项。',
      categoryExecutionIntro: {
        1: '本年度承担纵向课题2项，按计划推进可靠性试验与模型验证。',
        3: '本年度执行横向委托技术开发项目1项，合同经费38.5万元。',
        5: '围绕高端医疗装备产业政策研判开展专项政府支撑1项。',
        6: '持续建设并运维中心科研与行业数据软件平台矩阵共6项。',
        7: '开展传感器领域国家标准预研1项。',
      },
      categorySegments,
      selfEvaluation:
        '全年工作态度严谨务实，能够将传感器可靠性科研攻关与行业数据软件平台工程化落地紧密结合，具备较强的跨领域系统架构与快速交付能力。',
      effortDirections:
        '1）深化医疗装备与传感器垂直领域高质量数据集治理；2）推动TRL/MRL评价工具与标准体系研究成果在重点专项中规模化应用。',
      suggestions:
        '建议进一步打通跨部门专题调研数据底座与共性软件组件库，减少重复建设并提升数据复用效能。',
      lintFixesApplied: [],
    },
  };
}

function extractXmlText(xml: string): string {
  const matches = Array.from(xml.matchAll(/<a:t(?:\s[^>]*)?>([\s\S]*?)<\/a:t>/g));
  return matches
    .map((m) =>
      m[1]
        .replace(/&amp;/g, '&')
        .replace(/&lt;/g, '<')
        .replace(/&gt;/g, '>')
        .replace(/&quot;/g, '"')
        .replace(/&apos;/g, "'"),
    )
    .join(' ');
}

function listSlideXmlPaths(zip: JSZip): string[] {
  return Object.keys(zip.files)
    .filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name))
    .sort((a, b) => {
      const na = Number(a.match(/slide(\d+)\.xml$/)?.[1] ?? 0);
      const nb = Number(b.match(/slide(\d+)\.xml$/)?.[1] ?? 0);
      return na - nb;
    });
}

describe('AC-009: exportAnnualPptx (ITEI 16:9 Brand Presentation Exporter)', () => {
  it('generates a valid 16:9 OOXML .pptx ZIP archive with embedded ITEI master backgrounds', async () => {
    const ledger = buildFixtureLedger();
    const bytes = await exportAnnualPptx(ledger);

    expect(bytes).toBeInstanceOf(Uint8Array);
    expect(bytes.byteLength).toBeGreaterThan(150_000);
    // PK\x03\x04 ZIP magic bytes
    expect(Array.from(bytes.slice(0, 4))).toEqual([0x50, 0x4b, 0x03, 0x04]);

    const zip = await JSZip.loadAsync(bytes);
    expect(zip.file('[Content_Types].xml')).not.toBeNull();
    expect(zip.file('ppt/presentation.xml')).not.toBeNull();

    const presXml = await zip.file('ppt/presentation.xml')!.async('string');
    // LAYOUT_WIDE 16:9 = 13.333 x 7.5 in = 12192000 x 6858000 EMU
    expect(presXml).toContain('cx="12192000"');
    expect(presXml).toContain('cy="6858000"');

    // Active categories: Cat 1 (1 slide), Cat 3 (1 slide), Cat 5 (1 slide), Cat 6 (6 projs -> 2 slides), Cat 7 (1 slide) = 6 category slides
    // Total expected slides = 3 (Cover, Overview, Flagship) + 6 + 3 (Matrix, SelfEval, Ending) = 12 slides
    const slidePaths = listSlideXmlPaths(zip);
    expect(slidePaths).toHaveLength(12);

    // Embedded background media files exist and are non-empty binary images
    const mediaPaths = Object.keys(zip.files).filter(
      (k) => k.startsWith('ppt/media/') && !zip.files[k].dir,
    );
    expect(mediaPaths.length).toBeGreaterThanOrEqual(2);
    for (const mp of mediaPaths) {
      const mediaBytes = await zip.file(mp)!.async('uint8array');
      expect(mediaBytes.byteLength).toBeGreaterThan(50_000);
    }

    // Cover, content, and ending slides reference background media via relationships or slideMaster
    const slide1Rels = await zip.file('ppt/slides/_rels/slide1.xml.rels')!.async('string');
    const slide2Rels = await zip.file('ppt/slides/_rels/slide2.xml.rels')!.async('string');
    const slide12Rels = await zip.file('ppt/slides/_rels/slide12.xml.rels')!.async('string');
    expect(slide1Rels).toContain('relationships/');
    expect(slide2Rels).toContain('relationships/');
    expect(slide12Rels).toContain('relationships/');
  });

  it('synchronizes employee metadata, totalAnnualDays, category days, project names, and active RevisionSegment modes accurately', async () => {
    const ledger = buildFixtureLedger();
    const bytes = await exportAnnualPptx(ledger);
    const zip = await JSZip.loadAsync(bytes);
    const slidePaths = listSlideXmlPaths(zip);
    const slideTexts = await Promise.all(
      slidePaths.map(async (p) => extractXmlText(await zip.file(p)!.async('string'))),
    );

    // Slide 1: Cover Slide
    expect(slideTexts[0]).toContain('2026年度工作总结述职报告');
    expect(slideTexts[0]).toContain('机械工业仪器仪表综合技术经济研究所 · 传感与仪器中心');
    expect(slideTexts[0]).toContain('陈实（工程师）');
    expect(slideTexts[0]).toContain('2026年12月');

    // Slide 2: Executive Overview & Workload Distribution
    expect(slideTexts[1]).toContain(String(ledger.totalAnnualDays)); // 165
    expect(slideTexts[1]).toContain('5大类');
    expect(slideTexts[1]).toContain('11项');
    expect(slideTexts[1]).toContain('年度总体概述与四大主线');
    expect(slideTexts[1]).toContain('八大业务分类工时分布表');
    for (const def of ITEI_CATEGORIES) {
      expect(slideTexts[1]).toContain(def.fullLabel);
      const catDays = ledger.categories[def.id].reconciledDays;
      expect(slideTexts[1]).toContain(`${catDays}天`);
    }

    // Slide 3: Flagship Achievements
    expect(slideTexts[2]).toContain('01');
    expect(slideTexts[2]).toContain('支撑类标志性成果');
    expect(slideTexts[2]).toContain('02');
    expect(slideTexts[2]).toContain('技术类标志性成果');
    expect(slideTexts[2]).toContain('PCCT');

    // Slides 4..9: Active Category Execution Slides
    const categorySlidesText = slideTexts.slice(3, 9).join('\n');
    for (const proj of ledger.projects) {
      expect(categorySlidesText).toContain(proj.canonicalName);
      expect(categorySlidesText).toContain(`${proj.totalDays}天`);
    }
    // Custom RevisionSegment mode respected on p-cat7-1
    expect(categorySlidesText).toContain('定制修订定稿：完成MEMS流体传感器标准体系网络比对及预研草案编制');

    // Slide 10 (K+1): Cross-Month Project Lifecycle Matrix
    expect(slideTexts[9]).toContain('M01');
    expect(slideTexts[9]).toContain('M06');
    expect(slideTexts[9]).toContain('M12');
    expect(slideTexts[9]).toContain('医疗器械产业数据系统（MDES）');

    // Slide 11 (K+2): Self-Evaluation & Next-Year Directions
    expect(slideTexts[10]).toContain('自我评价');
    expect(slideTexts[10]).toContain('努力方向与工作建议');
    expect(slideTexts[10]).toContain('严谨务实');
    expect(slideTexts[10]).toContain('数据复用效能');

    // Slide 12 (K+3): Ending Slide
    expect(slideTexts[11]).toContain('敬请各位领导专家批评指正');
    expect(slideTexts[11]).toContain('传感与仪器中心 · 陈实');
  });

  it('skips 0-day categories, paginates >4 project categories as (1/2) & (2/2), forbids emojis, and keeps all shapes strictly inside 16:9 bounds', async () => {
    const ledger = buildFixtureLedger();
    const bytes = await exportAnnualPptx(ledger);
    const zip = await JSZip.loadAsync(bytes);
    const slidePaths = listSlideXmlPaths(zip);
    const rawXmls = await Promise.all(slidePaths.map((p) => zip.file(p)!.async('string')));
    const slideTexts = rawXmls.map(extractXmlText);

    // Execution slides are index 3..8 (Slides 4..9)
    const executionSlides = slideTexts.slice(3, 9);

    // 0-day categories (2, 4, 8) must NEVER appear as execution slides
    for (const text of executionSlides) {
      expect(text).not.toContain('（2）纵向项目申报');
      expect(text).not.toContain('（4）横向项目策划');
      expect(text).not.toContain('（8）其他');
    }

    // Category 6 (6 projects) must paginate cleanly across 2 consecutive slides
    expect(executionSlides[3]).toContain('（6）实验室和平台运维（1/2）');
    expect(executionSlides[4]).toContain('（6）实验室和平台运维（2/2）');
    // First 4 projects on (1/2), remaining 2 projects on (2/2)
    expect(executionSlides[3]).toContain('医疗器械产业数据系统（MDES）');
    expect(executionSlides[3]).toContain('技术就绪度（TRL/MRL）综合评价软件');
    expect(executionSlides[3]).not.toContain('行业研究报告协同平台（ITEIResearch）');
    expect(executionSlides[4]).toContain('行业研究报告协同平台（ITEIResearch）');
    expect(executionSlides[4]).toContain('中心门户导航与语音纪要服务（ITEINav/Whisper）');

    // Zero emojis across entire deck and strict 16:9 EMU bounding-box compliance
    const MAX_X_EMU = 12_192_000;
    const MAX_Y_EMU = 6_858_000;
    const emojiRegex = /\p{Extended_Pictographic}/u;

    rawXmls.forEach((xml, idx) => {
      const text = slideTexts[idx];
      expect(emojiRegex.test(text)).toBe(false);

      // Every positioned shape/table transform <a:xfrm><a:off x=".." y=".."/><a:ext cx=".." cy=".."/></a:xfrm>
      const xfrmMatches = Array.from(
        xml.matchAll(/<a:xfrm[^>]*>\s*<a:off x="(-?\d+)" y="(-?\d+)"\/>\s*<a:ext cx="(\d+)" cy="(\d+)"\/>/g),
      );
      expect(xfrmMatches.length).toBeGreaterThan(0);
      for (const m of xfrmMatches) {
        const x = Number(m[1]);
        const y = Number(m[2]);
        const cx = Number(m[3]);
        const cy = Number(m[4]);
        expect(x).toBeGreaterThanOrEqual(0);
        expect(y).toBeGreaterThanOrEqual(0);
        expect(x + cx).toBeLessThanOrEqual(MAX_X_EMU);
        expect(y + cy).toBeLessThanOrEqual(MAX_Y_EMU);
      }
    });

    // Also verify phantom-hours non-zero category (e.g. Cat 8 with 2 days, 0 projects) adds 1 slide safely
    const ledgerWithPhantom = buildFixtureLedger({ includePhantomOtherCategory: true });
    const phantomBytes = await exportAnnualPptx(ledgerWithPhantom);
    const phantomZip = await JSZip.loadAsync(phantomBytes);
    expect(listSlideXmlPaths(phantomZip)).toHaveLength(13);
  });

  const hasLibreOfficeAndPdfInfo =
    spawnSync('libreoffice', ['--version'], { stdio: 'ignore' }).status === 0 &&
    spawnSync('pdfinfo', ['-v'], { stdio: 'ignore' }).status === 0;

  it.skipIf(!hasLibreOfficeAndPdfInfo)(
    'passes Headless LibreOffice Smoke Gate converting .pptx to a valid multi-page 16:9 PDF with exit code 0',
    async () => {
    const ledger = buildFixtureLedger();
    const bytes = await exportAnnualPptx(ledger);

    const uniqueId = `${process.pid}_${Date.now()}`;
    const baseTmp = tmpdir();
    const outDir = path.join(baseTmp, `itei_pptx_test_out_${uniqueId}`);
    const loProfileDir = path.join(baseTmp, `lo_pptx_test_${uniqueId}`);
    const pptxPath = path.join(outDir, 'annual_report.pptx');
    const pdfPath = path.join(outDir, 'annual_report.pdf');

    await fs.mkdir(outDir, { recursive: true });
    try {
      await fs.writeFile(pptxPath, bytes);
      execFileSync(
        'libreoffice',
        [
          `-env:UserInstallation=${pathToFileURL(loProfileDir).href}`,
          '--headless',
          '--convert-to',
          'pdf',
          '--outdir',
          outDir,
          pptxPath,
        ],
        {
          stdio: 'pipe',
          timeout: 45_000,
          env: { ...process.env, HOME: baseTmp, TMPDIR: baseTmp },
        },
      );

      const pdfBytes = await fs.readFile(pdfPath);
      expect(pdfBytes.byteLength).toBeGreaterThan(50_000);
      const header = new TextDecoder().decode(pdfBytes.slice(0, 5));
      expect(header).toBe('%PDF-');

      const infoOut = execFileSync('pdfinfo', [pdfPath]).toString();
      const pagesMatch = infoOut.match(/Pages:\s+(\d+)/);
      expect(pagesMatch).not.toBeNull();
      expect(Number(pagesMatch![1])).toBe(12);
    } finally {
      await fs.rm(outDir, { recursive: true, force: true });
      await fs.rm(loProfileDir, { recursive: true, force: true });
    }
  }, 60_000);
});
