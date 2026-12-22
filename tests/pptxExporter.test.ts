import { execFileSync, spawnSync } from 'node:child_process';
import fs from 'node:fs/promises';
import { readFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import { Window } from 'happy-dom';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import {
  BUSINESS_RESERVED_WHITE_ZONE,
  ITEI_CATEGORIES,
  NEXT_YEAR_MOTTOS,
  SLIDE_HEIGHT_EMU,
  SLIDE_WIDTH_EMU,
  type CanonicalAnnualLedger,
  type CanonicalProject,
  type CategoryLedger,
  type ITEICategoryId,
  type ProjectPhase,
  type RevisionSegment,
} from '../src/core/contract';
import { buildSlideDeckFromDocument } from '../src/core/slideDeckModel';
import { buildFinalizedDocument } from '../src/core/synthesize';
import { exportAnnualPptx, exportPptxFromSlideDeck } from '../src/exporters/pptxExporter';

const domWindow = new Window();
const EMU_PER_IN = 914_400;

function parseXml(xml: string) {
  const parser = new domWindow.DOMParser();
  return parser.parseFromString(xml, 'application/xml');
}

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
  totalCentiDays: number;
  finalMilestoneSummary: string;
}): CanonicalProject {
  const monthlyMatrix: CanonicalProject['monthlyMatrix'] = {};
  const count = Math.max(params.activeMonths.length, 1);
  const baseCenti = Math.floor(params.totalCentiDays / count);
  params.activeMonths.forEach((m, idx) => {
    const phase = idx === 0 ? params.startPhase : params.currentPhase;
    const allocatedCentiDays =
      idx === count - 1
        ? params.totalCentiDays - baseCenti * (count - 1)
        : baseCenti;
    monthlyMatrix[m] = {
      month: m,
      active: true,
      phase,
      allocatedDays: allocatedCentiDays / 100,
      allocatedCentiDays,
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
    totalDays: params.totalCentiDays / 100,
    totalCentiDays: params.totalCentiDays,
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
    role: 'project',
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
      canonicalName: '高频超声换能器阵列可靠性研究',
      shortCode: '22超声',
      categoryId: 1,
      activeMonths: [1, 2, 3, 6, 9],
      startPhase: '原型研发',
      currentPhase: '验收交付',
      totalCentiDays: 1625, // 16.25天精确工时
      finalMilestoneSummary:
        '完成高频换能器声场均匀性对比试验与寿命加速验证报告，支撑课题综合绩效评价材料归档。',
    }),
    makeProject({
      projectId: 'p-cat1-2',
      canonicalName: '射线球管热载荷评估技术研究',
      shortCode: '23球管',
      categoryId: 1,
      activeMonths: [3, 4, 7, 8, 10],
      startPhase: '调研设计',
      currentPhase: '测试验证',
      totalCentiDays: 1200,
      finalMilestoneSummary:
        '构建球管热载荷循环退化评估模型，完成3批次工况监测数据清洗与阶段技术报告编制。',
    }),
  ];

  const cat3Projects: CanonicalProject[] = [
    makeProject({
      projectId: 'p-cat3-1',
      canonicalName: '工业流体传感器标定算法委托研发',
      categoryId: 3,
      activeMonths: [4, 5, 8],
      startPhase: '调研设计',
      currentPhase: '验收交付',
      totalCentiDays: 1500,
      finalMilestoneSummary:
        '围绕多温区动态标定补偿算法开展闭环验证，交付上位机批处理分析模块并通过委托方验收。',
    }),
  ];

  const cat5Projects: CanonicalProject[] = [
    makeProject({
      projectId: 'p-cat5-1',
      canonicalName: '行业专题调研报告编制支撑',
      shortCode: '专题支撑',
      categoryId: 5,
      activeMonths: [2, 5, 6],
      startPhase: '调研设计',
      currentPhase: '验收交付',
      totalCentiDays: 1400,
      finalMilestoneSummary:
        '梳理国内外探测器核心供应链与注册准入态势，形成专项决策参考报告上报主管部门。',
    }),
  ];

  // Category 6: 6 projects including a long summary (>200 chars) to verify dynamic continuation without truncation
  const cat6Projects: CanonicalProject[] = [
    makeProject({
      projectId: 'p-cat6-1',
      canonicalName: '产业数据系统建设与运维',
      shortCode: '数据系统',
      categoryId: 6,
      observedCategories: [5, 6],
      activeMonths: [5, 6, 7, 8, 9, 10],
      startPhase: '调研设计',
      currentPhase: '持续运维',
      totalCentiDays: 2800,
      finalMilestoneSummary:
        '贯通国内外注册审评、招采与细分产业链多维数据库，上线智能检索分析看板并支撑日常行业监测查询服务；累计纳管指标体系覆盖六大核心装备领域且实现月度自动化增量同步与质量稽核闭环；同步完成权限模型升级与检索性能压测，末尾完整核验标记END_FULL_TRACE。',
    }),
    makeProject({
      projectId: 'p-cat6-2',
      canonicalName: '专项管理系统原型底座',
      categoryId: 6,
      activeMonths: [6, 7],
      startPhase: '立项论证',
      currentPhase: '原型研发',
      totalCentiDays: 1100,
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
      totalCentiDays: 1450,
      finalMilestoneSummary: '实现课题里程碑跟踪、经费执行看板与在线材料归档。',
    }),
    makeProject({
      projectId: 'p-cat6-4',
      canonicalName: '成熟度综合评价软件',
      shortCode: '评价软件',
      parentProjectId: 'p-cat6-2',
      categoryId: 6,
      activeMonths: [8, 9, 10],
      startPhase: '系统迭代',
      currentPhase: '测试验证',
      totalCentiDays: 1300,
      finalMilestoneSummary: '统一技术与制造成熟度准则矩阵，支持专家在线打分、证据链核验与评估报告一键导出。',
    }),
    makeProject({
      projectId: 'p-cat6-5',
      canonicalName: '研究报告协同编纂平台',
      categoryId: 6,
      activeMonths: [3, 4, 7, 10],
      startPhase: '原型研发',
      currentPhase: '持续运维',
      totalCentiDays: 1600,
      finalMilestoneSummary: '构建结构化文献引证与多章节协同编纂流水线，缩短专题研究报告成稿周期。',
    }),
    makeProject({
      projectId: 'p-cat6-6',
      canonicalName: '内部工具门户与语音转写服务',
      categoryId: 6,
      activeMonths: [1, 4, 8, 9, 10],
      startPhase: '系统迭代',
      currentPhase: '持续运维',
      totalCentiDays: 1500,
      finalMilestoneSummary: '完成中心内部工具统一认证门户与多说话人会议语音转写归档服务稳定运维。',
    }),
  ];

  const cat7Projects: CanonicalProject[] = [
    makeProject({
      projectId: 'p-cat7-1',
      canonicalName: '传感器测试方法国家标准预研',
      categoryId: 7,
      activeMonths: [2, 6, 9],
      startPhase: '立项论证',
      currentPhase: '调研设计',
      totalCentiDays: 1000,
      finalMilestoneSummary: '完成国内外标准体系比对分析与试验验证草案初稿编制。',
    }),
  ];

  const projectsByCat: Record<ITEICategoryId, CanonicalProject[]> = {
    1: cat1Projects,
    2: [], // 0-day empty category -> skipped
    3: cat3Projects,
    4: [], // 0-day empty category -> skipped
    5: cat5Projects,
    6: cat6Projects,
    7: cat7Projects,
    8: [],
  };

  const categories = {} as Record<ITEICategoryId, CategoryLedger>;
  const categorySegments = {} as Record<ITEICategoryId, RevisionSegment[]>;
  const categoryGoals = {} as Record<ITEICategoryId, string>;

  let totalAnnualCentiDays = 0;
  for (const def of ITEI_CATEGORIES) {
    const projs = projectsByCat[def.id];
    const projCentiSum = projs.reduce((acc, p) => acc + (p.totalCentiDays ?? 0), 0);
    const nonProjAdjCenti = def.id === 8 && options?.includePhantomOtherCategory ? 200 : 0;
    const reconciledCenti = projCentiSum + nonProjAdjCenti;
    totalAnnualCentiDays += reconciledCenti;

    categories[def.id] = {
      categoryId: def.id,
      categoryName: def.name,
      fullLabel: def.fullLabel,
      reportedDaysSum: reconciledCenti / 100,
      itemizedDaysSum: projCentiSum / 100,
      reconciledDays: reconciledCenti / 100,
      reportedCentiDaysSum: reconciledCenti,
      itemizedCentiDaysSum: projCentiSum,
      reconciledCentiDays: reconciledCenti,
      projects: projs,
      nonProjectDaysAdjustment: nonProjAdjCenti / 100,
      nonProjectAdjustmentCentiDays: nonProjAdjCenti,
    };

    categorySegments[def.id] = projs.map((p) => {
      if (p.projectId === 'p-cat7-1') {
        return makeSegment(p, {
          mode: 'custom',
          customText: '定制修订定稿：完成传感器标准体系比对及预研草案编制。',
          hasCustomOverride: true,
        });
      }
      return makeSegment(p);
    });

    if (def.id === 8 && options?.includePhantomOtherCategory) {
      categorySegments[8] = [
        {
          segmentId: 'seg-cat8-adj',
          categoryId: 8,
          role: 'category_adjustment',
          spanSignature: 'cat_adj:8',
          titlePrefix: '',
          insertedFinalText: '本类别核定未列明项目工时2天，按原表汇总保留。',
          conciseFinalText: '未列明项目工时2天。',
          rawConcatFallbackText: '未列明项目工时2天。',
          mode: 'accepted',
          provenance: [],
          aliasesMerged: [],
          phaseBadge: '',
          rationale: '空文工时调整',
        },
      ];
    }

    categoryGoals[def.id] = projs.length > 0 ? `推进${def.name}重点任务按期高质量交付。` : '';
  }

  const allProjects = Object.values(projectsByCat).flat();

  return {
    meta: {
      year: 2026,
      employeeName: '林远航',
      department: '传感与仪器中心',
      jobTitle: '工程师',
      horizontalContractCount: 1,
      horizontalRevenueWan: 38.5,
    },
    coveredMonths: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10],
    missingMonths: [11, 12],
    totalAnnualDays: totalAnnualCentiDays / 100,
    totalAnnualCentiDays,
    categories,
    projects: allProjects,
    arbitrations: [],
    anomalies: [],
    ipRecords: [],
    projectSheetRecords: [],
    document: {
      coverYear: 2026,
      employeeName: '林远航',
      department: '传感与仪器中心',
      jobTitle: '工程师',
      goalsOverview: '围绕部门年度战略重点，扎实推进科研攻关与数字化平台建设。',
      categoryGoals,
      reportOverviewIntro: `2026年1至10月累计核定投入工作量${(totalAnnualCentiDays / 100).toFixed(2)}天。`,
      reportOverviewPillars: '全年重点完成：1）纵向课题试验验证；2）横向标定算法交付；3）专题支撑报告报送；4）平台软件矩阵运维。',
      flagshipSupportAchievements: '1）完成行业专题调研报告；2）建设产业数据系统常态化监测能力。',
      flagshipTechAchievements: '1）突破高频超声声场退化测试方法；2）完成评价软件工程化落地。',
      categoryExecutionIntro: {
        1: '本年度承担纵向课题2项。',
        3: '本年度执行横向委托项目1项。',
        5: '开展专项政府支撑1项。',
        6: '持续建设并运维平台软件矩阵共6项。',
        7: '开展国家标准预研1项。',
      },
      categorySegments,
      selfEvaluation: '全年工作态度严谨务实，注重事实与证据闭环。',
      effortDirections: '1）深化高质量数据集治理；2）推动标准成果规模化应用。',
      suggestions: '建议进一步完善共性软件组件库。',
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

function rectsOverlapEmu(
  a: { x: number; y: number; cx: number; cy: number },
  b: { x: number; y: number; cx: number; cy: number },
): boolean {
  const tol = 2; // 2 EMU rounding tolerance
  return (
    a.x < b.x + b.cx - tol &&
    a.x + a.cx > b.x + tol &&
    a.y < b.y + b.cy - tol &&
    a.y + a.cy > b.y + tol
  );
}

describe('P01-P04: pptxExporter (SlideDeckCompiled isomorphic OOXML exporter)', () => {
  it('contains zero Node-only imports or Buffer globals in src/exporters/pptxExporter.ts', () => {
    const source = readFileSync(path.join(process.cwd(), 'src/exporters/pptxExporter.ts'), 'utf8');
    expect(source).not.toMatch(/from\s+['"]node:/);
    expect(source).not.toMatch(/from\s+['"](?:fs|path|child_process|crypto|stream|buffer|os)['"]/);
    expect(source).not.toMatch(/\bBuffer\b/);
  });

  it('compiles exact same slide count and content order as SlideDeckCompiled with zero charts and zero decorative images', async () => {
    const ledger = buildFixtureLedger();
    const finalized = buildFinalizedDocument(ledger);
    const deck = buildSlideDeckFromDocument(finalized, {
      pptDensity: 'comprehensive',
      nextYearMotto: NEXT_YEAR_MOTTOS[1],
      optionsRevision: 2,
    });

    const bytesFromDeck = await exportPptxFromSlideDeck(deck);
    const bytesFromLedger = await exportAnnualPptx(ledger, {
      pptDensity: 'comprehensive',
      nextYearMotto: NEXT_YEAR_MOTTOS[1],
      optionsRevision: 2,
    });

    expect(bytesFromDeck).toBeInstanceOf(Uint8Array);
    expect(Array.from(bytesFromDeck.slice(0, 4))).toEqual([0x50, 0x4b, 0x03, 0x04]);

    const zipDeck = await JSZip.loadAsync(bytesFromDeck);
    const zipLedger = await JSZip.loadAsync(bytesFromLedger);

    const presXml = await zipDeck.file('ppt/presentation.xml')!.async('string');
    expect(presXml).toContain(`cx="${SLIDE_WIDTH_EMU}"`);
    expect(presXml).toContain(`cy="${SLIDE_HEIGHT_EMU}"`);

    const slidePaths = listSlideXmlPaths(zipDeck);
    const ledgerSlidePaths = listSlideXmlPaths(zipLedger);
    expect(slidePaths).toHaveLength(deck.totalSlides);
    expect(ledgerSlidePaths).toHaveLength(deck.totalSlides);

    // Zero chart parts, chart content-types, or chart relationships anywhere in the PPTX package
    // (Note: PptxGenJS initializes empty directory entries ppt/charts/ and ppt/charts/_rels/)
    const allPaths = Object.keys(zipDeck.files);
    const chartFiles = allPaths.filter((p) => !zipDeck.files[p].dir && p.startsWith('ppt/charts/'));
    expect(chartFiles).toEqual([]);
    const contentTypesXml = await zipDeck.file('[Content_Types].xml')!.async('string');
    expect(contentTypesXml).not.toContain('chart+xml');
    for (const relPath of allPaths.filter((p) => !zipDeck.files[p].dir && p.endsWith('.rels'))) {
      const relXml = await zipDeck.file(relPath)!.async('string');
      expect(relXml, `${relPath} must not contain chart relationship`).not.toContain(
        'relationships/chart',
      );
    }

    const slideTexts = await Promise.all(
      slidePaths.map(async (p) => extractXmlText(await zipDeck.file(p)!.async('string'))),
    );
    const fullText = slideTexts.join('\n');

    // B5 T11 Old-vs-New: project-level hours (16.25天) removed; exact 2-decimal category total (28.25) preserved
    expect(fullText).toContain('28.25');
    expect(fullText).not.toContain('28.3天');
    expect(fullText).not.toContain('16.25天');

    // Comprehensive density preserves end of long summary and custom edited text
    expect(fullText).toContain('END_FULL_TRACE');
    expect(fullText).toContain('定制修订定稿：完成传感器标准体系比对及预研草案编制');

    // Motto placed verbatim on final summary slide (preserving ideographic spaces)
    expect(slideTexts[slideTexts.length - 1]).toContain(NEXT_YEAR_MOTTOS[1]);

    // Zero-day categories (2, 4, 8) must NOT produce business_detail slides
    const businessIndices = deck.slides
      .map((s, idx) => (s.pageType === 'business_detail' ? idx : -1))
      .filter((i) => i >= 0);
    expect(businessIndices.length).toBeGreaterThanOrEqual(5);
    for (const bi of businessIndices) {
      expect(slideTexts[bi]).not.toContain('（2）纵向项目申报');
      expect(slideTexts[bi]).not.toContain('（4）横向项目策划');
      expect(slideTexts[bi]).not.toContain('（8）其他');
    }
  });

  it('P04 deep OOXML geometry: checks a:xfrm, p:graphicFrame/p:xfrm, sum(a:tr/@h), <=4.36in upper table, and pure white bottom-right zone on business_detail slides', async () => {
    const ledger = buildFixtureLedger();
    const finalized = buildFinalizedDocument(ledger);
    const deck = buildSlideDeckFromDocument(finalized, { pptDensity: 'comprehensive' });
    const bytes = await exportPptxFromSlideDeck(deck);
    const zip = await JSZip.loadAsync(bytes);
    const slidePaths = listSlideXmlPaths(zip);
    expect(slidePaths).toHaveLength(deck.slides.length);

    const reservedEmu = {
      x: Math.round(BUSINESS_RESERVED_WHITE_ZONE.xIn * EMU_PER_IN),
      y: Math.round(BUSINESS_RESERVED_WHITE_ZONE.yIn * EMU_PER_IN),
      cx: Math.round(BUSINESS_RESERVED_WHITE_ZONE.wIn * EMU_PER_IN),
      cy: Math.round(BUSINESS_RESERVED_WHITE_ZONE.hIn * EMU_PER_IN),
    };
    const upperTableMaxYEmu = Math.round(4.36 * EMU_PER_IN) + 2_000; // tiny EMU rounding allowance
    const emojiRegex = /\p{Extended_Pictographic}/u;

    for (let i = 0; i < slidePaths.length; i++) {
      const xml = await zip.file(slidePaths[i])!.async('string');
      const spec = deck.slides[i];
      const text = extractXmlText(xml);
      expect(emojiRegex.test(text), `slide ${i + 1} must not contain emojis`).toBe(false);

      const doc = parseXml(xml);
      expect(doc.getElementsByTagName('parsererror').length, `slide ${i + 1} XML parse`).toBe(0);

      // 1. Check all shapes (<p:sp>) inside spTree
      const shapes = Array.from(doc.getElementsByTagName('p:sp'));
      for (const sp of shapes) {
        const xfrm = sp.getElementsByTagName('a:xfrm')[0];
        if (!xfrm) continue;
        const off = xfrm.getElementsByTagName('a:off')[0];
        const ext = xfrm.getElementsByTagName('a:ext')[0];
        if (!off || !ext) continue;
        const box = {
          x: Number(off.getAttribute('x')),
          y: Number(off.getAttribute('y')),
          cx: Number(ext.getAttribute('cx')),
          cy: Number(ext.getAttribute('cy')),
        };
        expect(box.x, `slide ${i + 1} sp x`).toBeGreaterThanOrEqual(0);
        expect(box.y, `slide ${i + 1} sp y`).toBeGreaterThanOrEqual(0);
        expect(box.x + box.cx, `slide ${i + 1} sp right`).toBeLessThanOrEqual(SLIDE_WIDTH_EMU + 2_000);
        expect(box.y + box.cy, `slide ${i + 1} sp bottom`).toBeLessThanOrEqual(SLIDE_HEIGHT_EMU + 2_000);

        if (spec.pageType === 'business_detail') {
          expect(
            rectsOverlapEmu(box, reservedEmu),
            `slide ${i + 1} (business_detail) shape overlaps reserved white zone`,
          ).toBe(false);
        }
      }

      // 2. Check all graphicFrames / native tables (<p:graphicFrame>)
      const frames = Array.from(doc.getElementsByTagName('p:graphicFrame'));
      for (const frame of frames) {
        const xfrm = frame.getElementsByTagName('p:xfrm')[0];
        expect(xfrm, `slide ${i + 1} graphicFrame missing p:xfrm`).toBeDefined();
        const off = xfrm.getElementsByTagName('a:off')[0];
        const ext = xfrm.getElementsByTagName('a:ext')[0];
        const box = {
          x: Number(off.getAttribute('x')),
          y: Number(off.getAttribute('y')),
          cx: Number(ext.getAttribute('cx')),
          cy: Number(ext.getAttribute('cy')),
        };
        expect(box.x, `slide ${i + 1} table x`).toBeGreaterThanOrEqual(0);
        expect(box.y, `slide ${i + 1} table y`).toBeGreaterThanOrEqual(0);
        expect(box.x + box.cx, `slide ${i + 1} table right`).toBeLessThanOrEqual(SLIDE_WIDTH_EMU + 2_000);
        expect(box.y + box.cy, `slide ${i + 1} table bottom`).toBeLessThanOrEqual(SLIDE_HEIGHT_EMU + 2_000);

        const rows = Array.from(frame.getElementsByTagName('a:tr'));
        const rowHeightSum = rows.reduce((sum, tr) => sum + Number(tr.getAttribute('h') ?? 0), 0);
        expect(
          box.y + rowHeightSum,
          `slide ${i + 1} sum(a:tr/@h) exceeds slide height`,
        ).toBeLessThanOrEqual(SLIDE_HEIGHT_EMU + 2_000);

        if (spec.pageType === 'business_detail') {
          expect(
            box.y + rowHeightSum,
            `slide ${i + 1} (business_detail) upper table exceeds 4.36 in`,
          ).toBeLessThanOrEqual(upperTableMaxYEmu);
          expect(
            rectsOverlapEmu({ ...box, cy: Math.max(box.cy, rowHeightSum) }, reservedEmu),
            `slide ${i + 1} (business_detail) table overlaps reserved white zone`,
          ).toBe(false);
        }
      }
    }

    // Verify phantom non-zero Cat 8 adds a slide cleanly
    const ledgerWithPhantom = buildFixtureLedger({ includePhantomOtherCategory: true });
    const deckWithPhantom = buildSlideDeckFromDocument(buildFinalizedDocument(ledgerWithPhantom));
    expect(deckWithPhantom.totalSlides).toBeGreaterThan(deck.totalSlides);
  });

  it('M7: exportDeliverableBundleZip 拒绝同时传入不一致的 slideDeck 与 pptOptions', async () => {
    const { exportDeliverableBundleZip } = await import('../src/exporters/zipExporter');
    const ledger = buildFixtureLedger();
    const finalized = buildFinalizedDocument(ledger);
    const deck = buildSlideDeckFromDocument(finalized, { pptDensity: 'comprehensive' });

    // B5 Old-vs-New: briefing removed; test mismatch rejection via optionsRevision
    await expect(
      exportDeliverableBundleZip({
        finalized,
        slideDeck: deck,
        pptOptions: { optionsRevision: 99 },
      }),
    ).rejects.toThrow(/错误：/);
  });

  const hasLibreOfficeAndPdfInfo =
    spawnSync('libreoffice', ['--version'], { stdio: 'ignore' }).status === 0 &&
    spawnSync('pdfinfo', ['-v'], { stdio: 'ignore' }).status === 0;

  it.skipIf(!hasLibreOfficeAndPdfInfo)(
    'passes Headless LibreOffice Smoke Gate converting .pptx to a valid multi-page 16:9 PDF matching SlideDeckCompiled.totalSlides',
    async () => {
      const ledger = buildFixtureLedger();
      const finalized = buildFinalizedDocument(ledger);
      const deck = buildSlideDeckFromDocument(finalized);
      const bytes = await exportPptxFromSlideDeck(deck);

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
        expect(pdfBytes.byteLength).toBeGreaterThan(30_000);
        const header = new TextDecoder().decode(pdfBytes.slice(0, 5));
        expect(header).toBe('%PDF-');

        const infoOut = execFileSync('pdfinfo', [pdfPath]).toString();
        const pagesMatch = infoOut.match(/Pages:\s+(\d+)/);
        expect(pagesMatch).not.toBeNull();
        expect(Number(pagesMatch![1])).toBe(deck.totalSlides);
      } finally {
        await fs.rm(outDir, { recursive: true, force: true });
        await fs.rm(loProfileDir, { recursive: true, force: true });
      }
    },
    60_000,
  );
});
