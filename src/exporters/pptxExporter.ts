import PptxGenJSImport from 'pptxgenjs';
import {
  ITEI_CATEGORIES,
  resolveActiveSegmentText,
  type CanonicalAnnualLedger,
  type CanonicalProject,
  type CategoryLedger,
  type ITEICategoryId,
  type ProjectPhase,
  type RevisionSegment,
} from '../core/contract';
import {
  formatCentiDays,
  resolveCentiDaysFromNumberOrCenti,
  toCentiDays,
} from '../core/workdays';
import { loadIteiPptBackgrounds } from '../template/pptAssets';

type PptxGenJSCtor = typeof PptxGenJSImport;
const PptxGenJS: PptxGenJSCtor =
  (PptxGenJSImport as unknown as { default?: PptxGenJSCtor }).default ?? PptxGenJSImport;

type PptxInstance = InstanceType<PptxGenJSCtor>;
type PptxSlide = ReturnType<PptxInstance['addSlide']>;
type PptxTableRow = Parameters<PptxSlide['addTable']>[0][number];
type PptxTextProps = PptxGenJSImport.TextProps;

// ============================================================================
// ITEI 16:9 品牌视觉规范常量 (design/itei/AGENTS.md — LAYOUT_WIDE 13.333 x 7.5 in)
// ============================================================================

const FONT_SANS = 'Microsoft YaHei';

const COLOR: Record<
  | 'NAVY'
  | 'NAVY_MID'
  | 'ACCENT_RED'
  | 'SKY_LINE'
  | 'BORDER'
  | 'SURFACE'
  | 'SURFACE_ALT'
  | 'INFO_BG'
  | 'PHASE_ACTIVE_BG'
  | 'INK'
  | 'INK_MUTED'
  | 'INK_SUBTLE'
  | 'ON_NAVY_MUTED',
  string
> = {
  NAVY: '044470',
  NAVY_MID: '1B5E8A',
  ACCENT_RED: 'B81C27', // 每屏至多一处焦点强调
  SKY_LINE: '2B7BB9',
  BORDER: 'D5DDE5',
  SURFACE: 'FFFFFF',
  SURFACE_ALT: 'F4F7FA',
  INFO_BG: 'EAF1F8',
  PHASE_ACTIVE_BG: 'DCEAF7',
  INK: '1D2939',
  INK_MUTED: '475467',
  INK_SUBTLE: '98A2B3',
  ON_NAVY_MUTED: 'DCE8F2',
};

const MAX_PROJECTS_PER_CATEGORY_SLIDE = 4;
const MAX_PROJECTS_IN_MATRIX = 8;

const PHASE_SHORT_LABEL: Record<ProjectPhase, string> = {
  立项论证: '立项',
  调研设计: '调研',
  原型研发: '原型',
  系统迭代: '迭代',
  测试验证: '测试',
  验收交付: '验收',
  持续运维: '运维',
};

interface DeckMeta {
  year: number;
  employeeName: string;
  department: string;
  jobTitle: string;
}

interface CategorySlidePage {
  categoryId: ITEICategoryId;
  category: CategoryLedger;
  pageIndex: number;
  totalPages: number;
  slideTitleLabel: string;
  projects: CanonicalProject[];
}

// ============================================================================
// 纯函数文本与数值格式化工具（零 Emoji、零截断残字、跨端安全）
// ============================================================================

function sanitizeText(raw: string | undefined | null): string {
  if (!raw) return '';
  return raw
    .replace(/\p{Extended_Pictographic}/gu, '')
    .replace(/\uFE0F/g, '')
    .replace(/\*\*/g, '')
    .replace(/\r\n/g, '\n')
    .trim();
}

function formatDays(days: number, centiDays?: number): string {
  const resolved = resolveCentiDaysFromNumberOrCenti(
    centiDays,
    Number.isFinite(days) && days >= 0 ? days : 0,
  );
  return formatCentiDays(resolved ?? 0);
}

function formatSharePct(
  partDays: number,
  totalDays: number,
  sharePermille?: number,
  totalCentiDays?: number,
): string {
  const resolvedTotalCenti =
    resolveCentiDaysFromNumberOrCenti(
      totalCentiDays,
      Number.isFinite(totalDays) && totalDays >= 0 ? totalDays : 0,
    ) ?? 0;
  if (resolvedTotalCenti <= 0) return '—';
  if (typeof sharePermille === 'number' && Number.isFinite(sharePermille)) {
    return `${(sharePermille / 10).toFixed(1)}%`;
  }
  const partCenti = toCentiDays(Number.isFinite(partDays) && partDays >= 0 ? partDays : 0);
  return `${((partCenti / resolvedTotalCenti) * 100).toFixed(1)}%`;
}

function formatCoveredMonths(coveredMonths: number[]): string {
  const sorted = Array.from(new Set(coveredMonths.filter((m) => m >= 1 && m <= 12))).sort(
    (a, b) => a - b,
  );
  if (sorted.length === 0) return '待导入考评月';
  if (sorted.length === 1) return `${sorted[0]}月（1个月）`;
  const isContiguous = sorted.every((m, idx) => idx === 0 || m === sorted[idx - 1] + 1);
  if (isContiguous) {
    if (sorted[0] === 1 && sorted[sorted.length - 1] === 12) {
      return '1-12月（全年12个月）';
    }
    return `${sorted[0]}-${sorted[sorted.length - 1]}月（共${sorted.length}个月）`;
  }
  return `${sorted.join('、')}月（共${sorted.length}个月）`;
}

function trimClauseCleanly(input: string, maxChars: number): string {
  const cleaned = sanitizeText(input).replace(/\s+/g, ' ');
  const chars = Array.from(cleaned);
  if (chars.length <= maxChars) {
    return cleaned;
  }
  const slice = chars.slice(0, maxChars).join('');
  const minCut = Math.floor(maxChars * 0.6);
  const boundaryChars = ['。', '；', '，', '、'];
  let bestCut = -1;
  for (const bc of boundaryChars) {
    const idx = slice.lastIndexOf(bc);
    if (idx >= minCut && idx > bestCut) {
      bestCut = idx;
    }
  }
  if (bestCut >= minCut) {
    return `${slice.slice(0, bestCut).replace(/[，、；。]+$/u, '')}。`;
  }
  return `${slice.replace(/[，、；。（(【[\s]+$/u, '')}。`;
}

function trimTitleLabel(input: string, maxChars: number): string {
  const cleaned = sanitizeText(input).replace(/\s+/g, ' ');
  const chars = Array.from(cleaned);
  if (chars.length <= maxChars) {
    return cleaned;
  }
  return chars
    .slice(0, maxChars)
    .join('')
    .replace(/[，、；。（(【[\s]+$/u, '');
}

function splitStructuredPoints(
  raw: string | undefined,
  maxItems: number,
  maxCharsPerItem: number,
): string[] {
  const cleaned = sanitizeText(raw);
  if (!cleaned) return [];

  // 去除前导总起短语如 "全年重点完成："
  const strippedLead = cleaned.replace(/^全年重点完成[:：]\s*/u, '');

  // 按编号标记 1） / (1) / （1） / 1. / 1、 或分号/换行切分
  const parts = strippedLead
    .split(/(?:\n+|；|;|\s*(?:[（(]\d+[)）]|\d+[）.)、])\s*)/u)
    .map((s) => s.replace(/^[：:、，,\s]+|[；;。\s]+$/gu, '').trim())
    .filter((s) => s.length > 0);

  if (parts.length === 0) return [];
  return parts.slice(0, maxItems).map((item) => trimClauseCleanly(item, maxCharsPerItem));
}

function resolveMeta(ledger: CanonicalAnnualLedger): DeckMeta {
  const year = ledger.meta?.year || ledger.document?.coverYear || 2026;
  const employeeName =
    sanitizeText(ledger.meta?.employeeName || ledger.document?.employeeName) || '述职人';
  const department =
    sanitizeText(ledger.meta?.department || ledger.document?.department) || '业务部门';
  const jobTitle = sanitizeText(ledger.meta?.jobTitle || ledger.document?.jobTitle);
  return { year, employeeName, department, jobTitle };
}

function buildCategorySlidePages(ledger: CanonicalAnnualLedger): CategorySlidePage[] {
  const pages: CategorySlidePage[] = [];

  for (const def of ITEI_CATEGORIES) {
    const cat = ledger.categories[def.id];
    if (!cat || cat.reconciledDays <= 0) {
      continue;
    }

    const baseLabel = sanitizeText(cat.fullLabel) || def.fullLabel;
    const projects = cat.projects ?? [];

    if (projects.length === 0) {
      pages.push({
        categoryId: def.id,
        category: cat,
        pageIndex: 1,
        totalPages: 1,
        slideTitleLabel: baseLabel,
        projects: [],
      });
      continue;
    }

    const totalPages = Math.ceil(projects.length / MAX_PROJECTS_PER_CATEGORY_SLIDE);
    for (let p = 0; p < totalPages; p += 1) {
      const slice = projects.slice(
        p * MAX_PROJECTS_PER_CATEGORY_SLIDE,
        (p + 1) * MAX_PROJECTS_PER_CATEGORY_SLIDE,
      );
      const pageNo = p + 1;
      const slideTitleLabel =
        totalPages > 1 ? `${baseLabel}（${pageNo}/${totalPages}）` : baseLabel;
      pages.push({
        categoryId: def.id,
        category: cat,
        pageIndex: pageNo,
        totalPages,
        slideTitleLabel,
        projects: slice,
      });
    }
  }

  return pages;
}

function findSegmentForProject(
  ledger: CanonicalAnnualLedger,
  categoryId: ITEICategoryId,
  proj: CanonicalProject,
): RevisionSegment | undefined {
  const segments = ledger.document?.categorySegments?.[categoryId] ?? [];
  const byId = segments.find((seg) => seg.projectId === proj.projectId);
  if (byId) return byId;
  return segments.find((seg) => {
    const prefix = sanitizeText(seg.titlePrefix);
    if (!prefix) return false;
    return (
      (proj.shortCode && prefix.includes(proj.shortCode)) ||
      prefix.includes(proj.canonicalName)
    );
  });
}

function resolveProjectDeliverableText(
  ledger: CanonicalAnnualLedger,
  categoryId: ITEICategoryId,
  proj: CanonicalProject,
): string {
  const seg = findSegmentForProject(ledger, categoryId, proj);
  const raw = seg ? resolveActiveSegmentText(seg) : proj.finalMilestoneSummary;
  let cleaned = sanitizeText(raw);

  // 若正文开头重复携带与第一列完全相同的【简称】或 [项目名]：前缀，则平滑剥离避免冗余
  if (seg?.titlePrefix) {
    const cleanPrefix = sanitizeText(seg.titlePrefix);
    if (cleanPrefix && cleaned.startsWith(cleanPrefix)) {
      cleaned = cleaned.slice(cleanPrefix.length).replace(/^[:：\s]+/u, '');
    }
  }
  if (proj.shortCode) {
    const bracketCode = `【${proj.shortCode}】`;
    if (cleaned.startsWith(bracketCode)) {
      cleaned = cleaned.slice(bracketCode.length).replace(/^[:：\s]+/u, '');
    }
  }
  const bracketName = `[${proj.canonicalName}]`;
  if (cleaned.startsWith(bracketName)) {
    cleaned = cleaned.slice(bracketName.length).replace(/^[:：\s]+/u, '');
  }
  cleaned = cleaned.replace(/^[，,：:；;\s]+/u, '');

  if (!cleaned) {
    cleaned = sanitizeText(proj.finalMilestoneSummary) || '按计划推进阶段任务并完成年度节点交付。';
  }
  return trimClauseCleanly(cleaned, 116);
}

function formatMonthSpan(months: number[]): string {
  const sorted = Array.from(new Set(months)).sort((a, b) => a - b);
  if (sorted.length === 0) return '年度统筹';
  if (sorted.length === 1) return `${sorted[0]}月`;
  return `${sorted[0]}月-${sorted[sorted.length - 1]}月（${sorted.length}个月）`;
}

function getDistinctAliases(proj: CanonicalProject): string[] {
  const canonical = sanitizeText(proj.canonicalName);
  return Array.from(
    new Set(
      (proj.aliases ?? [])
        .map((a) => sanitizeText(a))
        .filter((a) => a.length > 0 && a !== canonical),
    ),
  );
}

// ============================================================================
// 公共母版装饰：内容页顶栏标题 + 底栏页脚（严格锚定 bg-content 几何安全区）
// ============================================================================

function applyContentSlideChrome(
  slide: PptxSlide,
  contentDataUrl: string,
  sectionTitle: string,
  meta: DeckMeta,
  slideNo: number,
  totalSlides: number,
): void {
  slide.background = { data: contentDataUrl };

  // 顶部右侧深蓝横幅区（x=4.30..12.80, y=0.16..0.74）
  slide.addText(sanitizeText(sectionTitle), {
    x: 4.3,
    y: 0.16,
    w: 8.48,
    h: 0.56,
    fontFace: FONT_SANS,
    fontSize: 20,
    bold: true,
    color: COLOR.SURFACE,
    align: 'left',
    valign: 'middle',
    margin: 0,
  });

  // 底部深海蓝页脚条（避开右侧 x=11.0 处白色斜切装饰）
  slide.addText(
    `${meta.year}年度工作总结述职报告  |  机械工业仪器仪表综合技术经济研究所 · ${meta.department} · ${meta.employeeName}`,
    {
      x: 0.55,
      y: 7.08,
      w: 8.2,
      h: 0.32,
      fontFace: FONT_SANS,
      fontSize: 9.5,
      color: COLOR.ON_NAVY_MUTED,
      align: 'left',
      valign: 'middle',
      margin: 0,
    },
  );

  slide.addText(`${String(slideNo).padStart(2, '0')} / ${String(totalSlides).padStart(2, '0')}`, {
    x: 8.85,
    y: 7.08,
    w: 1.55,
    h: 0.32,
    fontFace: FONT_SANS,
    fontSize: 10,
    bold: true,
    color: COLOR.SURFACE,
    align: 'right',
    valign: 'middle',
    margin: 0,
  });
}

function addSharpCard(
  slide: PptxSlide,
  opts: {
    x: number;
    y: number;
    w: number;
    h: number;
    fillColor?: string;
    borderColor?: string;
  },
): void {
  slide.addShape('rect', {
    x: opts.x,
    y: opts.y,
    w: opts.w,
    h: opts.h,
    fill: { color: opts.fillColor ?? COLOR.SURFACE },
    line: { color: opts.borderColor ?? COLOR.BORDER, pt: 0.75 },
  });
}

// ============================================================================
// 各幻灯片精细排版渲染器（所有元素严格约束在 0.55..12.78 x 1.06..6.84 安全区内）
// ============================================================================

function renderCoverSlide(slide: PptxSlide, coverDataUrl: string, meta: DeckMeta): void {
  slide.background = { data: coverDataUrl };

  // 单一焦点红横线（封面唯一品牌红点缀）
  slide.addShape('rect', {
    x: 6.067,
    y: 1.82,
    w: 1.2,
    h: 0.045,
    fill: { color: COLOR.ACCENT_RED },
    line: { color: COLOR.ACCENT_RED, pt: 0 },
  });

  // 主标题（位于母版 y=4.38 蓝色分隔线之上安全白区）
  slide.addText(`${meta.year}年度工作总结述职报告`, {
    x: 1.167,
    y: 2.02,
    w: 11.0,
    h: 0.96,
    fontFace: FONT_SANS,
    fontSize: 36,
    bold: true,
    color: COLOR.NAVY,
    align: 'center',
    valign: 'middle',
    margin: 0,
  });

  // 单位与部门副标题
  slide.addText(`机械工业仪器仪表综合技术经济研究所 · ${meta.department}`, {
    x: 1.467,
    y: 3.16,
    w: 10.4,
    h: 0.56,
    fontFace: FONT_SANS,
    fontSize: 19,
    bold: true,
    color: COLOR.NAVY,
    align: 'center',
    valign: 'middle',
    margin: 0,
  });

  // 汇报人（位于母版 y=4.38 分隔线之下居中安全区）
  const reporterLine = meta.jobTitle
    ? `${meta.employeeName}（${meta.jobTitle}）`
    : meta.employeeName;

  slide.addText(reporterLine, {
    x: 2.167,
    y: 4.8,
    w: 9.0,
    h: 0.58,
    fontFace: FONT_SANS,
    fontSize: 24,
    bold: true,
    color: COLOR.NAVY,
    align: 'center',
    valign: 'middle',
    margin: 0,
  });

  // 报告日期
  slide.addText(`${meta.year}年12月`, {
    x: 2.167,
    y: 5.48,
    w: 9.0,
    h: 0.46,
    fontFace: FONT_SANS,
    fontSize: 18,
    bold: false,
    color: COLOR.INK_MUTED,
    align: 'center',
    valign: 'middle',
    margin: 0,
  });
}

function renderOverviewSlide(
  slide: PptxSlide,
  contentDataUrl: string,
  ledger: CanonicalAnnualLedger,
  meta: DeckMeta,
  slideNo: number,
  totalSlides: number,
): void {
  applyContentSlideChrome(
    slide,
    contentDataUrl,
    '一、年度总体概述与工作量分布',
    meta,
    slideNo,
    totalSlides,
  );

  const activeCategories = ITEI_CATEGORIES.filter(
    (def) => (ledger.categories[def.id]?.reconciledDays ?? 0) > 0,
  );
  const coveredMonthsText = formatCoveredMonths(ledger.coveredMonths);

  // 顶部 4 卡片 KPI 横幅条（y=1.08, h=0.90）
  const kpis = [
    {
      label: '年度核定总工作量',
      value: `${formatDays(ledger.totalAnnualDays)}天`,
      isFocalRed: true,
    },
    {
      label: '开展业务板块',
      value: `${activeCategories.length}大类`,
      isFocalRed: false,
    },
    {
      label: '重点归并项目',
      value: `${ledger.projects.length}项`,
      isFocalRed: false,
    },
    {
      label: '覆盖考评周期',
      value: coveredMonthsText,
      isFocalRed: false,
    },
  ];

  const kpiGap = 0.17;
  const kpiW = (12.23 - kpiGap * 3) / 4; // 2.93 in
  kpis.forEach((kpi, idx) => {
    const x = Number((0.55 + idx * (kpiW + kpiGap)).toFixed(3));
    addSharpCard(slide, {
      x,
      y: 1.08,
      w: kpiW,
      h: 0.9,
      fillColor: COLOR.SURFACE_ALT,
      borderColor: COLOR.BORDER,
    });
    const topStripColor = kpi.isFocalRed ? COLOR.ACCENT_RED : COLOR.NAVY;
    slide.addShape('rect', {
      x,
      y: 1.08,
      w: kpiW,
      h: 0.05,
      fill: { color: topStripColor },
      line: { color: topStripColor, pt: 0 },
    });
    slide.addText(
      [
        {
          text: `${kpi.label}\n`,
          options: { fontFace: FONT_SANS, fontSize: 10.5, color: COLOR.INK_MUTED, bold: false },
        },
        {
          text: kpi.value,
          options: {
            fontFace: FONT_SANS,
            fontSize: kpi.value.length > 9 ? 14.5 : 18,
            color: COLOR.NAVY,
            bold: true,
          },
        },
      ],
      {
        x: x + 0.14,
        y: 1.16,
        w: kpiW - 0.28,
        h: 0.76,
        align: 'left',
        valign: 'middle',
        margin: 0,
      },
    );
  });

  // 左栏：年度总体概述与四大主线（x=0.55, y=2.12, w=5.82, h=4.68）
  addSharpCard(slide, {
    x: 0.55,
    y: 2.12,
    w: 5.82,
    h: 4.68,
    fillColor: COLOR.SURFACE,
    borderColor: COLOR.BORDER,
  });
  slide.addShape('rect', {
    x: 0.55,
    y: 2.12,
    w: 5.82,
    h: 0.44,
    fill: { color: COLOR.NAVY },
    line: { color: COLOR.NAVY, pt: 0 },
  });
  slide.addText('年度总体概述与四大主线', {
    x: 0.73,
    y: 2.12,
    w: 5.46,
    h: 0.44,
    fontFace: FONT_SANS,
    fontSize: 13.5,
    bold: true,
    color: COLOR.SURFACE,
    align: 'left',
    valign: 'middle',
    margin: 0,
  });

  const overviewIntro = trimClauseCleanly(
    ledger.document?.reportOverviewIntro ||
      `${meta.year}年度累计核定工作量${formatDays(ledger.totalAnnualDays)}天，覆盖${activeCategories.length}大业务板块共${ledger.projects.length}项重点任务。`,
    115,
  );

  let pillarItems = splitStructuredPoints(ledger.document?.reportOverviewPillars, 4, 68);
  if (pillarItems.length === 0) {
    pillarItems = activeCategories.slice(0, 4).map((def) => {
      const cat = ledger.categories[def.id];
      const sampleNames = cat.projects
        .slice(0, 2)
        .map((p) => p.shortCode || p.canonicalName)
        .join('、');
      return trimClauseCleanly(
        `${def.name}：累计投入${formatDays(cat.reconciledDays)}天${sampleNames ? `，重点推进${sampleNames}` : ''}。`,
        68,
      );
    });
  }

  // 总述摘要底纹块
  addSharpCard(slide, {
    x: 0.73,
    y: 2.68,
    w: 5.46,
    h: 0.86,
    fillColor: COLOR.INFO_BG,
    borderColor: COLOR.BORDER,
  });
  slide.addText(overviewIntro, {
    x: 0.85,
    y: 2.74,
    w: 5.22,
    h: 0.74,
    fontFace: FONT_SANS,
    fontSize: 11,
    bold: true,
    color: COLOR.NAVY,
    align: 'left',
    valign: 'middle',
    lineSpacingMultiple: 1.25,
    margin: 0,
  });

  // 四大主线结构化条目
  pillarItems.forEach((item, idx) => {
    const rowY = Number((3.68 + idx * 0.75).toFixed(3));
    slide.addShape('rect', {
      x: 0.73,
      y: rowY + 0.04,
      w: 0.42,
      h: 0.32,
      fill: { color: COLOR.NAVY },
      line: { color: COLOR.NAVY, pt: 0 },
    });
    slide.addText(`0${idx + 1}`, {
      x: 0.73,
      y: rowY + 0.04,
      w: 0.42,
      h: 0.32,
      fontFace: FONT_SANS,
      fontSize: 10.5,
      bold: true,
      color: COLOR.SURFACE,
      align: 'center',
      valign: 'middle',
      margin: 0,
    });
    slide.addText(item, {
      x: 1.25,
      y: rowY,
      w: 4.94,
      h: 0.66,
      fontFace: FONT_SANS,
      fontSize: 11,
      color: COLOR.INK,
      align: 'left',
      valign: 'top',
      lineSpacingMultiple: 1.25,
      margin: 0,
    });
  });

  // 右栏：八大业务分类工时分布表（x=6.55, y=2.12, w=6.23, h=4.68）
  addSharpCard(slide, {
    x: 6.55,
    y: 2.12,
    w: 6.23,
    h: 4.68,
    fillColor: COLOR.SURFACE,
    borderColor: COLOR.BORDER,
  });
  slide.addShape('rect', {
    x: 6.55,
    y: 2.12,
    w: 6.23,
    h: 0.44,
    fill: { color: COLOR.INFO_BG },
    line: { color: COLOR.BORDER, pt: 0.75 },
  });
  slide.addText('八大业务分类工时分布表', {
    x: 6.73,
    y: 2.12,
    w: 5.87,
    h: 0.44,
    fontFace: FONT_SANS,
    fontSize: 13.5,
    bold: true,
    color: COLOR.NAVY,
    align: 'left',
    valign: 'middle',
    margin: 0,
  });

  const borderSpec = { type: 'solid' as const, pt: 0.5, color: COLOR.BORDER };
  const tableRows: PptxTableRow[] = [
    [
      {
        text: '业务分类',
        options: {
          bold: true,
          color: COLOR.NAVY,
          fill: { color: COLOR.SURFACE_ALT },
          align: 'left',
          valign: 'middle',
          border: borderSpec,
        },
      },
      {
        text: '项目数',
        options: {
          bold: true,
          color: COLOR.NAVY,
          fill: { color: COLOR.SURFACE_ALT },
          align: 'center',
          valign: 'middle',
          border: borderSpec,
        },
      },
      {
        text: '核定工时',
        options: {
          bold: true,
          color: COLOR.NAVY,
          fill: { color: COLOR.SURFACE_ALT },
          align: 'right',
          valign: 'middle',
          border: borderSpec,
        },
      },
      {
        text: '工时占比',
        options: {
          bold: true,
          color: COLOR.NAVY,
          fill: { color: COLOR.SURFACE_ALT },
          align: 'right',
          valign: 'middle',
          border: borderSpec,
        },
      },
    ],
  ];

  ITEI_CATEGORIES.forEach((def, idx) => {
    const cat = ledger.categories[def.id];
    const days = cat?.reconciledDays ?? 0;
    const projCount = cat?.projects?.length ?? 0;
    const isActive = days > 0;
    const rowFill = idx % 2 === 0 ? COLOR.SURFACE : COLOR.SURFACE_ALT;
    const textColor = isActive ? COLOR.INK : COLOR.INK_SUBTLE;

    tableRows.push([
      {
        text: sanitizeText(cat?.fullLabel) || def.fullLabel,
        options: {
          bold: isActive,
          color: isActive ? COLOR.NAVY : COLOR.INK_SUBTLE,
          fill: { color: rowFill },
          align: 'left',
          valign: 'middle',
          border: borderSpec,
        },
      },
      {
        text: projCount > 0 ? `${projCount}项` : isActive ? '统筹' : '0项',
        options: {
          color: textColor,
          fill: { color: rowFill },
          align: 'center',
          valign: 'middle',
          border: borderSpec,
        },
      },
      {
        text: `${formatDays(days, cat?.reconciledCentiDays)}天`,
        options: {
          bold: isActive,
          color: textColor,
          fill: { color: rowFill },
          align: 'right',
          valign: 'middle',
          border: borderSpec,
        },
      },
      {
        text: formatSharePct(
          days,
          ledger.totalAnnualDays,
          cat?.sharePermille,
          ledger.totalAnnualCentiDays,
        ),
        options: {
          color: textColor,
          fill: { color: rowFill },
          align: 'right',
          valign: 'middle',
          border: borderSpec,
        },
      },
    ]);
  });

  tableRows.push([
    {
      text: '年度核定合计（守恒闭环）',
      options: {
        bold: true,
        color: COLOR.NAVY,
        fill: { color: COLOR.INFO_BG },
        align: 'left',
        valign: 'middle',
        border: borderSpec,
      },
    },
    {
      text: `${ledger.projects.length}项`,
      options: {
        bold: true,
        color: COLOR.NAVY,
        fill: { color: COLOR.INFO_BG },
        align: 'center',
        valign: 'middle',
        border: borderSpec,
      },
    },
    {
      text: `${formatDays(ledger.totalAnnualDays, ledger.totalAnnualCentiDays)}天`,
      options: {
        bold: true,
        color: COLOR.NAVY,
        fill: { color: COLOR.INFO_BG },
        align: 'right',
        valign: 'middle',
        border: borderSpec,
      },
    },
    {
      text:
        (ledger.totalAnnualCentiDays ??
          (ledger.totalAnnualDays > 0 ? toCentiDays(ledger.totalAnnualDays) : 0)) > 0
          ? '100.0%'
          : '—',
      options: {
        bold: true,
        color: COLOR.NAVY,
        fill: { color: COLOR.INFO_BG },
        align: 'right',
        valign: 'middle',
        border: borderSpec,
      },
    },
  ]);

  // 10 行高度总和 = 0.38 + 8 * 0.42 + 0.42 = 4.16 in -> bottom = 2.58 + 4.16 = 6.74 <= 6.80
  slide.addTable(tableRows, {
    x: 6.55,
    y: 2.58,
    w: 6.23,
    colW: [2.68, 0.95, 1.3, 1.3],
    rowH: [0.38, 0.42, 0.42, 0.42, 0.42, 0.42, 0.42, 0.42, 0.42, 0.42],
    fontFace: FONT_SANS,
    fontSize: 10.5,
    margin: [2, 6, 2, 6],
  });
}

function renderFlagshipSlide(
  slide: PptxSlide,
  contentDataUrl: string,
  ledger: CanonicalAnnualLedger,
  meta: DeckMeta,
  slideNo: number,
  totalSlides: number,
): void {
  applyContentSlideChrome(
    slide,
    contentDataUrl,
    '二、标志性工作成果',
    meta,
    slideNo,
    totalSlides,
  );

  const renderAchievementCard = (opts: {
    x: number;
    badge: string;
    title: string;
    rawText: string;
    fallbackProjects: CanonicalProject[];
    hasRedTopRule: boolean;
    footerNote?: string;
  }) => {
    const cardY = 1.12;
    const cardW = 5.98;
    const cardH = 5.66;

    addSharpCard(slide, {
      x: opts.x,
      y: cardY,
      w: cardW,
      h: cardH,
      fillColor: COLOR.SURFACE,
      borderColor: COLOR.BORDER,
    });

    if (opts.hasRedTopRule) {
      slide.addShape('rect', {
        x: opts.x,
        y: cardY - 0.05,
        w: cardW,
        h: 0.05,
        fill: { color: COLOR.ACCENT_RED },
        line: { color: COLOR.ACCENT_RED, pt: 0 },
      });
    }

    // Navy Header
    slide.addShape('rect', {
      x: opts.x,
      y: cardY,
      w: cardW,
      h: 0.54,
      fill: { color: COLOR.NAVY },
      line: { color: COLOR.NAVY, pt: 0 },
    });

    slide.addText(`${opts.badge} ${opts.title}`, {
      x: opts.x + 0.22,
      y: cardY,
      w: cardW - 0.44,
      h: 0.54,
      fontFace: FONT_SANS,
      fontSize: 15.5,
      bold: true,
      color: COLOR.SURFACE,
      align: 'left',
      valign: 'middle',
      margin: 0,
    });

    let points = splitStructuredPoints(opts.rawText, 4, 105);
    if (points.length === 0) {
      points = opts.fallbackProjects.slice(0, 4).map((p) =>
        trimClauseCleanly(`${p.canonicalName}：${p.finalMilestoneSummary}`, 105),
      );
    }
    if (points.length === 0) {
      points = ['按年度考核目标有序推进相关支撑与研发任务，阶段节点按期闭环。'];
    }

    const bodyMaxBottom = opts.footerNote ? 5.98 : 6.58;
    const bodyStartY = 1.84;
    const slotH = Number(
      ((bodyMaxBottom - bodyStartY) / Math.max(points.length, 1)).toFixed(3),
    );

    points.forEach((pt, idx) => {
      const itemY = Number((bodyStartY + idx * slotH).toFixed(3));
      const boxH = Number(Math.min(1.12, slotH - 0.1).toFixed(3));

      addSharpCard(slide, {
        x: opts.x + 0.2,
        y: itemY,
        w: cardW - 0.4,
        h: boxH,
        fillColor: idx % 2 === 0 ? COLOR.SURFACE_ALT : COLOR.SURFACE,
        borderColor: COLOR.BORDER,
      });

      slide.addShape('rect', {
        x: opts.x + 0.2,
        y: itemY,
        w: 0.06,
        h: boxH,
        fill: { color: COLOR.NAVY },
        line: { color: COLOR.NAVY, pt: 0 },
      });

      slide.addText(`成果 0${idx + 1}`, {
        x: opts.x + 0.36,
        y: itemY + 0.08,
        w: 1.1,
        h: 0.24,
        fontFace: FONT_SANS,
        fontSize: 10,
        bold: true,
        color: COLOR.NAVY,
        align: 'left',
        valign: 'middle',
        margin: 0,
      });

      slide.addText(pt, {
        x: opts.x + 0.36,
        y: itemY + 0.34,
        w: cardW - 0.72,
        h: Math.max(0.45, boxH - 0.4),
        fontFace: FONT_SANS,
        fontSize: 11.5,
        color: COLOR.INK,
        align: 'left',
        valign: 'top',
        lineSpacingMultiple: 1.25,
        margin: 0,
      });
    });

    if (opts.footerNote) {
      addSharpCard(slide, {
        x: opts.x + 0.2,
        y: 6.1,
        w: cardW - 0.4,
        h: 0.52,
        fillColor: COLOR.INFO_BG,
        borderColor: COLOR.BORDER,
      });
      slide.addText(opts.footerNote, {
        x: opts.x + 0.34,
        y: 6.14,
        w: cardW - 0.68,
        h: 0.44,
        fontFace: FONT_SANS,
        fontSize: 10.5,
        bold: true,
        color: COLOR.NAVY,
        align: 'left',
        valign: 'middle',
        margin: 0,
      });
    }
  };

  const supportFallbacks = [
    ...(ledger.categories[5]?.projects ?? []),
    ...(ledger.categories[6]?.projects ?? []),
    ...(ledger.categories[7]?.projects ?? []),
  ];
  const techFallbacks = [
    ...(ledger.categories[1]?.projects ?? []),
    ...(ledger.categories[3]?.projects ?? []),
  ];

  const ipSummary =
    ledger.ipRecords.length > 0
      ? trimClauseCleanly(
          `知识产权与学术产出：累计${ledger.ipRecords.length}项（${ledger.ipRecords
            .slice(0, 2)
            .map((ip) => sanitizeText(ip.title))
            .join('；')}）`,
          58,
        )
      : undefined;

  renderAchievementCard({
    x: 0.55,
    badge: '01',
    title: '支撑类标志性成果',
    rawText: ledger.document?.flagshipSupportAchievements ?? '',
    fallbackProjects: supportFallbacks,
    hasRedTopRule: false,
  });

  renderAchievementCard({
    x: 6.8,
    badge: '02',
    title: '技术类标志性成果',
    rawText: ledger.document?.flagshipTechAchievements ?? '',
    fallbackProjects: techFallbacks,
    hasRedTopRule: true,
    footerNote: ipSummary,
  });
}

function renderCategoryExecutionSlide(
  slide: PptxSlide,
  contentDataUrl: string,
  ledger: CanonicalAnnualLedger,
  page: CategorySlidePage,
  meta: DeckMeta,
  slideNo: number,
  totalSlides: number,
): void {
  applyContentSlideChrome(
    slide,
    contentDataUrl,
    `三、重点工作执行情况 — ${page.slideTitleLabel}`,
    meta,
    slideNo,
    totalSlides,
  );

  const cat = page.category;
  const sharePct = formatSharePct(
    cat.reconciledDays,
    ledger.totalAnnualDays,
    cat.sharePermille,
    ledger.totalAnnualCentiDays,
  );
  const rawIntro = sanitizeText(ledger.document?.categoryExecutionIntro?.[page.categoryId]);
  const introLine = rawIntro
    ? trimClauseCleanly(rawIntro, 52)
    : `围绕${cat.categoryName}板块推进年度重点任务落实与阶段成果闭环交付。`;

  // 类别统计横幅（y=1.08, h=0.58）
  addSharpCard(slide, {
    x: 0.55,
    y: 1.08,
    w: 12.23,
    h: 0.58,
    fillColor: COLOR.SURFACE_ALT,
    borderColor: COLOR.BORDER,
  });
  // 每页唯一焦点红色左侧竖条
  slide.addShape('rect', {
    x: 0.55,
    y: 1.08,
    w: 0.07,
    h: 0.58,
    fill: { color: COLOR.ACCENT_RED },
    line: { color: COLOR.ACCENT_RED, pt: 0 },
  });

  slide.addText(
    [
      {
        text: `${page.slideTitleLabel}  `,
        options: { fontFace: FONT_SANS, fontSize: 14, bold: true, color: COLOR.NAVY },
      },
      {
        text: `|  ${introLine}`,
        options: { fontFace: FONT_SANS, fontSize: 11, bold: false, color: COLOR.INK_MUTED },
      },
    ],
    {
      x: 0.74,
      y: 1.12,
      w: 7.95,
      h: 0.5,
      align: 'left',
      valign: 'middle',
      margin: 0,
    },
  );

  const nonProjText =
    cat.nonProjectDaysAdjustment !== 0
      ? `（含综合统筹${formatDays(cat.nonProjectDaysAdjustment)}天）`
      : '';
  slide.addText(
    `类别核定工时：${formatDays(cat.reconciledDays)}天${nonProjText}  |  占比：${sharePct}  |  项目：${cat.projects.length}项`,
    {
      x: 8.72,
      y: 1.12,
      w: 3.92,
      h: 0.5,
      fontFace: FONT_SANS,
      fontSize: 10.5,
      bold: true,
      color: COLOR.NAVY,
      align: 'right',
      valign: 'middle',
      margin: 0,
    },
  );

  // 列标题栏（y=1.76, h=0.40）
  const colX = {
    name: 0.55,
    phase: 3.35,
    days: 5.35,
    deliverable: 6.55,
  };
  const colW = {
    name: 2.8,
    phase: 2.0,
    days: 1.2,
    deliverable: 6.23,
  };

  slide.addShape('rect', {
    x: 0.55,
    y: 1.76,
    w: 12.23,
    h: 0.4,
    fill: { color: COLOR.NAVY },
    line: { color: COLOR.NAVY, pt: 0 },
  });

  const headers: Array<{ text: string; x: number; w: number; align: 'left' | 'center' | 'right' }> =
    [
      { text: '项目名称 / 简称', x: colX.name + 0.14, w: colW.name - 0.2, align: 'left' },
      { text: '阶段演进（起→终）', x: colX.phase + 0.08, w: colW.phase - 0.16, align: 'center' },
      { text: '投入工时', x: colX.days + 0.08, w: colW.days - 0.16, align: 'center' },
      {
        text: '年度核心交付成果',
        x: colX.deliverable + 0.14,
        w: colW.deliverable - 0.28,
        align: 'left',
      },
    ];

  for (const h of headers) {
    slide.addText(h.text, {
      x: h.x,
      y: 1.76,
      w: h.w,
      h: 0.4,
      fontFace: FONT_SANS,
      fontSize: 11.5,
      bold: true,
      color: COLOR.SURFACE,
      align: h.align,
      valign: 'middle',
      margin: 0,
    });
  }

  // 若该类别有 >0 核定工时但无具体拆分项目（如幽灵/零散综合工时），生成 1 条统筹说明卡
  if (page.projects.length === 0) {
    addSharpCard(slide, {
      x: 0.55,
      y: 2.24,
      w: 12.23,
      h: 1.12,
      fillColor: COLOR.SURFACE,
      borderColor: COLOR.BORDER,
    });
    slide.addText(`${cat.categoryName}日常综合统筹事务`, {
      x: colX.name + 0.14,
      y: 2.34,
      w: colW.name - 0.24,
      h: 0.92,
      fontFace: FONT_SANS,
      fontSize: 11.5,
      bold: true,
      color: COLOR.NAVY,
      align: 'left',
      valign: 'middle',
      margin: 0,
    });
    slide.addText('常态推进 → 年度闭环', {
      x: colX.phase + 0.08,
      y: 2.34,
      w: colW.phase - 0.16,
      h: 0.92,
      fontFace: FONT_SANS,
      fontSize: 10.5,
      color: COLOR.INK_MUTED,
      align: 'center',
      valign: 'middle',
      margin: 0,
    });
    slide.addText(`${formatDays(cat.reconciledDays)}天`, {
      x: colX.days + 0.08,
      y: 2.34,
      w: colW.days - 0.16,
      h: 0.92,
      fontFace: FONT_SANS,
      fontSize: 13,
      bold: true,
      color: COLOR.NAVY,
      align: 'center',
      valign: 'middle',
      margin: 0,
    });
    slide.addText(
      '根据月度考评账面核定并纳入类别工时守恒闭环的部门综合支撑与日常公共事务投入。',
      {
        x: colX.deliverable + 0.14,
        y: 2.34,
        w: colW.deliverable - 0.28,
        h: 0.92,
        fontFace: FONT_SANS,
        fontSize: 11,
        color: COLOR.INK,
        align: 'left',
        valign: 'middle',
        margin: 0,
      },
    );
    return;
  }

  // 最多 4 行固定高度结构化项目卡片：rowH = 1.09, gap = 0.07 -> 2.22 + 4*1.09 + 3*0.07 = 6.79 <= 6.84 (绝不溢出画布)
  const rowStartY = 2.22;
  const rowH = 1.09;
  const rowGap = 0.07;

  page.projects.forEach((proj, idx) => {
    const y = Number((rowStartY + idx * (rowH + rowGap)).toFixed(3));
    const fill = idx % 2 === 0 ? COLOR.SURFACE : COLOR.SURFACE_ALT;

    addSharpCard(slide, {
      x: 0.55,
      y,
      w: 12.23,
      h: rowH,
      fillColor: fill,
      borderColor: COLOR.BORDER,
    });

    // 列间浅竖分隔线
    for (const dividerX of [colX.phase, colX.days, colX.deliverable]) {
      slide.addShape('rect', {
        x: dividerX,
        y: y + 0.1,
        w: 0.01,
        h: rowH - 0.2,
        fill: { color: COLOR.BORDER },
        line: { color: COLOR.BORDER, pt: 0 },
      });
    }

    // Col 1: 项目名称 / 简称（完整保留 canonicalName 绝不截断）
    const cleanName = sanitizeText(proj.canonicalName);
    const distinctAliases = getDistinctAliases(proj);
    const shortTag =
      proj.shortCode && sanitizeText(proj.shortCode) !== cleanName
        ? `\n简称：${sanitizeText(proj.shortCode)}`
        : distinctAliases.length > 0
          ? `\n归并曾用名：${distinctAliases.length}项`
          : '';

    const nameRuns: PptxTextProps[] = [
      {
        text: cleanName,
        options: {
          fontFace: FONT_SANS,
          fontSize: cleanName.length > 18 ? 10.5 : 11.5,
          bold: true,
          color: COLOR.NAVY,
        },
      },
    ];
    if (shortTag) {
      nameRuns.push({
        text: shortTag,
        options: {
          fontFace: FONT_SANS,
          fontSize: 9.5,
          bold: false,
          color: COLOR.INK_MUTED,
        },
      });
    }

    slide.addText(nameRuns, {
      x: colX.name + 0.12,
      y: y + 0.08,
      w: colW.name - 0.22,
      h: rowH - 0.16,
      align: 'left',
      valign: 'middle',
      lineSpacingMultiple: 1.2,
      margin: 0,
    });

    // Col 2: 阶段演进(起→终) + 活跃月份跨度
    const phaseLine =
      proj.startPhase === proj.currentPhase
        ? proj.currentPhase
        : `${proj.startPhase} → ${proj.currentPhase}`;
    const monthSpanLine = formatMonthSpan(proj.activeMonths);

    slide.addText(
      [
        {
          text: `${phaseLine}\n`,
          options: { fontFace: FONT_SANS, fontSize: 10.5, bold: true, color: COLOR.NAVY },
        },
        {
          text: monthSpanLine,
          options: { fontFace: FONT_SANS, fontSize: 9.5, bold: false, color: COLOR.INK_MUTED },
        },
      ],
      {
        x: colX.phase + 0.08,
        y: y + 0.08,
        w: colW.phase - 0.16,
        h: rowH - 0.16,
        align: 'center',
        valign: 'middle',
        lineSpacingMultiple: 1.25,
        margin: 0,
      },
    );

    // Col 3: 投入工时
    slide.addText(`${formatDays(proj.totalDays)}天`, {
      x: colX.days + 0.06,
      y: y + 0.08,
      w: colW.days - 0.12,
      h: rowH - 0.16,
      fontFace: FONT_SANS,
      fontSize: 13,
      bold: true,
      color: COLOR.NAVY,
      align: 'center',
      valign: 'middle',
      margin: 0,
    });

    // Col 4: 年度核心交付成果（严格调用 resolveActiveSegmentText 并做自然分句收口）
    const deliverableText = resolveProjectDeliverableText(ledger, page.categoryId, proj);
    slide.addText(deliverableText, {
      x: colX.deliverable + 0.14,
      y: y + 0.08,
      w: colW.deliverable - 0.26,
      h: rowH - 0.16,
      fontFace: FONT_SANS,
      fontSize: 10.5,
      color: COLOR.INK,
      align: 'left',
      valign: 'middle',
      lineSpacingMultiple: 1.25,
      margin: 0,
    });
  });
}

function describeLineageHighlight(proj: CanonicalProject): string {
  const tags: string[] = [];
  if (proj.parentProjectId) {
    tags.push('原型拆分子项');
  } else if (proj.childProjectIds.length > 0) {
    tags.push(`拆分${proj.childProjectIds.length}项子系统`);
  }
  if (proj.observedCategories.length > 1) {
    tags.push('跨类归口');
  }
  const distinctAliases = getDistinctAliases(proj);
  if (distinctAliases.length > 0) {
    tags.push(`归并别名×${distinctAliases.length}`);
  }
  if (tags.length === 0) {
    return `${PHASE_SHORT_LABEL[proj.startPhase]}→${PHASE_SHORT_LABEL[proj.currentPhase]}`;
  }
  return tags.join(' / ');
}

function renderLifecycleMatrixSlide(
  slide: PptxSlide,
  contentDataUrl: string,
  ledger: CanonicalAnnualLedger,
  meta: DeckMeta,
  slideNo: number,
  totalSlides: number,
): void {
  applyContentSlideChrome(
    slide,
    contentDataUrl,
    '四、重点项目跨月演进全景',
    meta,
    slideNo,
    totalSlides,
  );

  const sortedProjects = [...ledger.projects].sort((a, b) => b.totalDays - a.totalDays);
  const topProjects = sortedProjects.slice(0, MAX_PROJECTS_IN_MATRIX);

  // 顶部图例说明条（y=1.08, h=0.44）
  addSharpCard(slide, {
    x: 0.55,
    y: 1.08,
    w: 12.23,
    h: 0.44,
    fillColor: COLOR.SURFACE_ALT,
    borderColor: COLOR.BORDER,
  });
  slide.addText(
    '阶段演进序列：立项 → 调研 → 原型 → 迭代 → 测试 → 验收 → 运维（深底色代表当月关键推进或交付节点）',
    {
      x: 0.72,
      y: 1.1,
      w: 8.6,
      h: 0.4,
      fontFace: FONT_SANS,
      fontSize: 10,
      bold: true,
      color: COLOR.NAVY,
      align: 'left',
      valign: 'middle',
      margin: 0,
    },
  );
  slide.addText(
    `展示前 ${topProjects.length} / ${ledger.projects.length} 项重点项目（按核定工时降序）`,
    {
      x: 9.35,
      y: 1.1,
      w: 3.25,
      h: 0.4,
      fontFace: FONT_SANS,
      fontSize: 10,
      color: COLOR.INK_MUTED,
      align: 'right',
      valign: 'middle',
      margin: 0,
    },
  );

  // 跨月演进矩阵表（x=0.55, y=1.60, w=12.23）
  const borderSpec = { type: 'solid' as const, pt: 0.5, color: COLOR.BORDER };
  const monthHeaders = Array.from({ length: 12 }, (_, idx) => ({
    text: `M${String(idx + 1).padStart(2, '0')}`,
    options: {
      bold: true,
      color: COLOR.SURFACE,
      fill: { color: COLOR.NAVY },
      align: 'center' as const,
      valign: 'middle' as const,
      border: borderSpec,
    },
  }));

  const rows: PptxTableRow[] = [
    [
      {
        text: '重点项目名称',
        options: {
          bold: true,
          color: COLOR.SURFACE,
          fill: { color: COLOR.NAVY },
          align: 'left',
          valign: 'middle',
          border: borderSpec,
        },
      },
      {
        text: '工时',
        options: {
          bold: true,
          color: COLOR.SURFACE,
          fill: { color: COLOR.NAVY },
          align: 'center',
          valign: 'middle',
          border: borderSpec,
        },
      },
      ...monthHeaders,
      {
        text: '归并与演进标注',
        options: {
          bold: true,
          color: COLOR.SURFACE,
          fill: { color: COLOR.NAVY },
          align: 'center',
          valign: 'middle',
          border: borderSpec,
        },
      },
    ],
  ];

  if (topProjects.length === 0) {
    rows.push([
      {
        text: '暂无归并项目记录',
        options: { color: COLOR.INK_MUTED, align: 'left', valign: 'middle', border: borderSpec },
      },
      {
        text: '0天',
        options: { color: COLOR.INK_MUTED, align: 'center', valign: 'middle', border: borderSpec },
      },
      ...Array.from({ length: 12 }, () => ({
        text: '-',
        options: {
          color: COLOR.INK_SUBTLE,
          align: 'center' as const,
          valign: 'middle' as const,
          border: borderSpec,
        },
      })),
      {
        text: '-',
        options: { color: COLOR.INK_MUTED, align: 'center', valign: 'middle', border: borderSpec },
      },
    ]);
  } else {
    topProjects.forEach((proj, rowIdx) => {
      const baseFill = rowIdx % 2 === 0 ? COLOR.SURFACE : COLOR.SURFACE_ALT;
      const monthCells = Array.from({ length: 12 }, (_, idx) => {
        const m = idx + 1;
        const cell = proj.monthlyMatrix?.[m];
        const isActive = Boolean(cell?.active) || proj.activeMonths.includes(m);
        if (!isActive) {
          return {
            text: '-',
            options: {
              color: COLOR.INK_SUBTLE,
              fill: { color: baseFill },
              align: 'center' as const,
              valign: 'middle' as const,
              border: borderSpec,
            },
          };
        }
        const phase = cell?.phase ?? proj.currentPhase;
        const shortPhase = PHASE_SHORT_LABEL[phase] ?? '推进';
        const isDeliveryOrOps = phase === '验收交付' || phase === '持续运维';
        return {
          text: shortPhase,
          options: {
            bold: true,
            color: isDeliveryOrOps ? COLOR.SURFACE : COLOR.NAVY,
            fill: { color: isDeliveryOrOps ? COLOR.NAVY_MID : COLOR.PHASE_ACTIVE_BG },
            align: 'center' as const,
            valign: 'middle' as const,
            border: borderSpec,
          },
        };
      });

      const displayName = trimTitleLabel(proj.canonicalName, 34);
      rows.push([
        {
          text: displayName,
          options: {
            bold: true,
            color: COLOR.NAVY,
            fill: { color: baseFill },
            align: 'left',
            valign: 'middle',
            border: borderSpec,
          },
        },
        {
          text: `${formatDays(proj.totalDays)}天`,
          options: {
            bold: true,
            color: COLOR.INK,
            fill: { color: baseFill },
            align: 'center',
            valign: 'middle',
            border: borderSpec,
          },
        },
        ...monthCells,
        {
          text: describeLineageHighlight(proj),
          options: {
            color: COLOR.INK_MUTED,
            fill: { color: baseFill },
            align: 'center',
            valign: 'middle',
            border: borderSpec,
          },
        },
      ]);
    });
  }

  // 列宽总和 = 2.45 + 0.72 + 12 * 0.58 + 2.10 = 12.23 in
  // 行高总和 <= 0.38 + 8 * 0.48 = 4.22 in -> bottom <= 1.60 + 4.22 = 5.82 in
  const dataRowCount = Math.max(topProjects.length, 1);
  const rowHeights = [0.38, ...Array.from({ length: dataRowCount }, () => 0.48)];

  slide.addTable(rows, {
    x: 0.55,
    y: 1.6,
    w: 12.23,
    colW: [2.45, 0.72, 0.58, 0.58, 0.58, 0.58, 0.58, 0.58, 0.58, 0.58, 0.58, 0.58, 0.58, 0.58, 2.1],
    rowH: rowHeights,
    fontFace: FONT_SANS,
    fontSize: 9,
    margin: [2, 3, 2, 3],
  });

  // 底部跨月项目归并与工时核对说明栏（y=6.00, h=0.78）
  const aliasProjects = ledger.projects.filter((p) => getDistinctAliases(p).length > 0);
  const fissionProjects = ledger.projects.filter(
    (p) => Boolean(p.parentProjectId) || p.childProjectIds.length > 0,
  );
  const driftProjects = ledger.projects.filter((p) => p.observedCategories.length > 1);

  const summarySegments: string[] = [];
  if (aliasProjects.length > 0) {
    const sample = aliasProjects[0];
    const sampleAliases = getDistinctAliases(sample);
    summarySegments.push(
      `更名归并 ${aliasProjects.length} 项（如“${sampleAliases.slice(0, 2).join(' / ')}”统一归并至“${sample.canonicalName}”）`,
    );
  }
  if (fissionProjects.length > 0) {
    summarySegments.push(`子项目拆分关联 ${fissionProjects.length} 项（确保早期原型工时不重复计入）`);
  }
  if (driftProjects.length > 0) {
    summarySegments.push(`跨业务大类归口调整 ${driftProjects.length} 项`);
  }
  if (summarySegments.length === 0) {
    summarySegments.push('全部项目跨月推进轨迹连续清晰，账面工时与分类小计已完成分类核对校验');
  }

  addSharpCard(slide, {
    x: 0.55,
    y: 6.0,
    w: 12.23,
    h: 0.78,
    fillColor: COLOR.SURFACE_ALT,
    borderColor: COLOR.BORDER,
  });
  slide.addShape('rect', {
    x: 0.55,
    y: 6.0,
    w: 0.07,
    h: 0.78,
    fill: { color: COLOR.ACCENT_RED },
    line: { color: COLOR.ACCENT_RED, pt: 0 },
  });
  slide.addText(
    [
      {
        text: '跨月项目归并与工时核对说明：',
        options: { fontFace: FONT_SANS, fontSize: 10.5, bold: true, color: COLOR.NAVY },
      },
      {
        text: `${trimClauseCleanly(summarySegments.join('；'), 135)}`,
        options: { fontFace: FONT_SANS, fontSize: 10.5, bold: false, color: COLOR.INK },
      },
    ],
    {
      x: 0.76,
      y: 6.06,
      w: 11.85,
      h: 0.66,
      align: 'left',
      valign: 'middle',
      lineSpacingMultiple: 1.25,
      margin: 0,
    },
  );
}

function renderSelfEvalAndDirectionsSlide(
  slide: PptxSlide,
  contentDataUrl: string,
  ledger: CanonicalAnnualLedger,
  meta: DeckMeta,
  slideNo: number,
  totalSlides: number,
): void {
  applyContentSlideChrome(
    slide,
    contentDataUrl,
    '五、自我评价与下一年工作规划',
    meta,
    slideNo,
    totalSlides,
  );

  // 左面板：自我评价（x=0.55, y=1.12, w=5.98, h=5.66）
  addSharpCard(slide, {
    x: 0.55,
    y: 1.12,
    w: 5.98,
    h: 5.66,
    fillColor: COLOR.SURFACE,
    borderColor: COLOR.BORDER,
  });
  slide.addShape('rect', {
    x: 0.55,
    y: 1.12,
    w: 5.98,
    h: 0.52,
    fill: { color: COLOR.NAVY },
    line: { color: COLOR.NAVY, pt: 0 },
  });
  slide.addText('01  自我评价', {
    x: 0.77,
    y: 1.12,
    w: 5.54,
    h: 0.52,
    fontFace: FONT_SANS,
    fontSize: 15,
    bold: true,
    color: COLOR.SURFACE,
    align: 'left',
    valign: 'middle',
    margin: 0,
  });

  const selfEvalPoints = splitStructuredPoints(ledger.document?.selfEvaluation, 4, 105);
  const selfEvalText =
    selfEvalPoints.length > 1
      ? selfEvalPoints.map((p, i) => `${i + 1}. ${p}`).join('\n')
      : trimClauseCleanly(
          ledger.document?.selfEvaluation ||
            '本年度严格落实研究所及部门各项重点部署，科研攻关与平台工程建设协同推进，按期保质完成年度考核目标。',
          260,
        );

  addSharpCard(slide, {
    x: 0.77,
    y: 1.84,
    w: 5.54,
    h: 4.7,
    fillColor: COLOR.SURFACE_ALT,
    borderColor: COLOR.BORDER,
  });
  slide.addText(selfEvalText, {
    x: 0.97,
    y: 2.0,
    w: 5.14,
    h: 4.38,
    fontFace: FONT_SANS,
    fontSize: 11.5,
    color: COLOR.INK,
    align: 'left',
    valign: 'top',
    lineSpacingMultiple: 1.35,
    paraSpaceAfter: 8,
    margin: 0,
  });

  // 右面板：努力方向与工作建议（x=6.80, y=1.12, w=5.98, h=5.66）+ 单一红顶线点缀
  addSharpCard(slide, {
    x: 6.8,
    y: 1.12,
    w: 5.98,
    h: 5.66,
    fillColor: COLOR.SURFACE,
    borderColor: COLOR.BORDER,
  });
  slide.addShape('rect', {
    x: 6.8,
    y: 1.07,
    w: 5.98,
    h: 0.05,
    fill: { color: COLOR.ACCENT_RED },
    line: { color: COLOR.ACCENT_RED, pt: 0 },
  });
  slide.addShape('rect', {
    x: 6.8,
    y: 1.12,
    w: 5.98,
    h: 0.52,
    fill: { color: COLOR.NAVY },
    line: { color: COLOR.NAVY, pt: 0 },
  });
  slide.addText('02  努力方向与工作建议', {
    x: 7.02,
    y: 1.12,
    w: 5.54,
    h: 0.52,
    fontFace: FONT_SANS,
    fontSize: 15,
    bold: true,
    color: COLOR.SURFACE,
    align: 'left',
    valign: 'middle',
    margin: 0,
  });

  // 上半卡：下一年努力方向
  addSharpCard(slide, {
    x: 7.02,
    y: 1.84,
    w: 5.54,
    h: 2.48,
    fillColor: COLOR.SURFACE_ALT,
    borderColor: COLOR.BORDER,
  });
  slide.addText('下一年努力方向', {
    x: 7.2,
    y: 1.94,
    w: 5.18,
    h: 0.32,
    fontFace: FONT_SANS,
    fontSize: 12.5,
    bold: true,
    color: COLOR.NAVY,
    align: 'left',
    valign: 'middle',
    margin: 0,
  });

  const effortItems = splitStructuredPoints(ledger.document?.effortDirections, 3, 85);
  const effortText =
    effortItems.length > 0
      ? effortItems.map((item, idx) => `0${idx + 1}  ${item}`).join('\n')
      : '01  持续深化核心技术攻关与行业数据平台成果转化应用。';

  slide.addText(effortText, {
    x: 7.2,
    y: 2.32,
    w: 5.18,
    h: 1.88,
    fontFace: FONT_SANS,
    fontSize: 11.5,
    color: COLOR.INK,
    align: 'left',
    valign: 'top',
    lineSpacingMultiple: 1.35,
    margin: 0,
  });

  // 下半卡：工作意见与建议
  addSharpCard(slide, {
    x: 7.02,
    y: 4.48,
    w: 5.54,
    h: 2.06,
    fillColor: COLOR.INFO_BG,
    borderColor: COLOR.BORDER,
  });
  slide.addText('工作意见与建议', {
    x: 7.2,
    y: 4.58,
    w: 5.18,
    h: 0.32,
    fontFace: FONT_SANS,
    fontSize: 12.5,
    bold: true,
    color: COLOR.NAVY,
    align: 'left',
    valign: 'middle',
    margin: 0,
  });

  const suggestionText = trimClauseCleanly(
    ledger.document?.suggestions ||
      '建议持续完善跨团队专题数据共享与共性软件工具复用机制，进一步提升协同研发效率。',
    155,
  );
  slide.addText(suggestionText, {
    x: 7.2,
    y: 4.96,
    w: 5.18,
    h: 1.46,
    fontFace: FONT_SANS,
    fontSize: 11.5,
    color: COLOR.INK,
    align: 'left',
    valign: 'top',
    lineSpacingMultiple: 1.35,
    margin: 0,
  });
}

function renderEndingSlide(slide: PptxSlide, coverDataUrl: string, meta: DeckMeta): void {
  slide.background = { data: coverDataUrl };

  slide.addShape('rect', {
    x: 6.067,
    y: 2.06,
    w: 1.2,
    h: 0.045,
    fill: { color: COLOR.ACCENT_RED },
    line: { color: COLOR.ACCENT_RED, pt: 0 },
  });

  slide.addText('敬请各位领导专家批评指正', {
    x: 1.167,
    y: 2.28,
    w: 11.0,
    h: 1.05,
    fontFace: FONT_SANS,
    fontSize: 36,
    bold: true,
    color: COLOR.NAVY,
    align: 'center',
    valign: 'middle',
    margin: 0,
  });

  slide.addText(`${meta.department} · ${meta.employeeName}`, {
    x: 2.167,
    y: 4.82,
    w: 9.0,
    h: 0.56,
    fontFace: FONT_SANS,
    fontSize: 22,
    bold: true,
    color: COLOR.NAVY,
    align: 'center',
    valign: 'middle',
    margin: 0,
  });

  slide.addText(`机械工业仪器仪表综合技术经济研究所  |  ${meta.year}年12月`, {
    x: 2.167,
    y: 5.48,
    w: 9.0,
    h: 0.44,
    fontFace: FONT_SANS,
    fontSize: 15,
    color: COLOR.INK_MUTED,
    align: 'center',
    valign: 'middle',
    margin: 0,
  });
}

// ============================================================================
// 对外主入口：同源编译 CanonicalAnnualLedger -> ITEI 16:9 品牌述职 PPTX (Uint8Array)
// ============================================================================

export async function exportAnnualPptx(ledger: CanonicalAnnualLedger): Promise<Uint8Array> {
  const { coverDataUrl, contentDataUrl } = await loadIteiPptBackgrounds();
  const meta = resolveMeta(ledger);
  const categoryPages = buildCategorySlidePages(ledger);

  // 总页数 = 1(封面) + 1(总览) + 1(标志性成果) + K'(非空分类分页) + 1(跨月演进矩阵) + 1(自评规划) + 1(封底)
  const totalSlides = 6 + categoryPages.length;

  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_WIDE';
  pptx.author = meta.employeeName;
  pptx.company = '机械工业仪器仪表综合技术经济研究所';
  pptx.subject = `${meta.year}年度工作总结述职报告`;
  pptx.title = `${meta.year}年度工作总结述职报告 - ${meta.employeeName}`;

  let slideCursor = 1;

  // Slide 1: 封面页
  renderCoverSlide(pptx.addSlide(), coverDataUrl, meta);
  slideCursor += 1;

  // Slide 2: 年度总体概述与工时分布页
  renderOverviewSlide(pptx.addSlide(), contentDataUrl, ledger, meta, slideCursor, totalSlides);
  slideCursor += 1;

  // Slide 3: 标志性工作成果（支撑类 / 技术类双栏卡片）
  renderFlagshipSlide(pptx.addSlide(), contentDataUrl, ledger, meta, slideCursor, totalSlides);
  slideCursor += 1;

  // Slides 4..K: 各非空业务分类执行情况（>4 项自动按 1/N、2/N 分页，0 天类别跳过）
  for (const page of categoryPages) {
    renderCategoryExecutionSlide(
      pptx.addSlide(),
      contentDataUrl,
      ledger,
      page,
      meta,
      slideCursor,
      totalSlides,
    );
    slideCursor += 1;
  }

  // Slide K+1: 重点项目跨月演进全景矩阵
  renderLifecycleMatrixSlide(
    pptx.addSlide(),
    contentDataUrl,
    ledger,
    meta,
    slideCursor,
    totalSlides,
  );
  slideCursor += 1;

  // Slide K+2: 自我评价与下一年工作规划
  renderSelfEvalAndDirectionsSlide(
    pptx.addSlide(),
    contentDataUrl,
    ledger,
    meta,
    slideCursor,
    totalSlides,
  );
  slideCursor += 1;

  // Slide K+3: 结束封底页
  renderEndingSlide(pptx.addSlide(), coverDataUrl, meta);

  const output = await pptx.write({ outputType: 'uint8array' });
  if (output instanceof Uint8Array) {
    return new Uint8Array(output);
  }
  if (output instanceof ArrayBuffer) {
    return new Uint8Array(output);
  }
  if (ArrayBuffer.isView(output)) {
    return new Uint8Array(output.buffer.slice(output.byteOffset, output.byteOffset + output.byteLength));
  }
  throw new Error('PptxGenJS write did not return binary Uint8Array or ArrayBuffer.');
}
