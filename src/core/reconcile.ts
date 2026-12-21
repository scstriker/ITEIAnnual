/**
 * ITEIAnnual 核心模块 04：生命周期状态机、指标语义分流与工时守恒台账归并 (AC-005)
 *
 * 核心职责：
 * 1. `inferProjectPhase(text)`：确定性 7 阶段生命周期分类状态机。
 * 2. 应用用户仲裁选择（`selectedOptions` 覆盖 `disambiguation.arbitrations`）：
 *    FRAGMENT_DISCARD / ENTITY_MERGE / CATEGORY_DRIFT / HOURS_CONFLICT / PHANTOM_HOURS_CONFIRM / PHASE_REGRESSION。
 * 3. 单元格内精确整数工时分摊（CentiDays）与跨类归口移动，严格保障五层数学守恒不变量：
 *    - 每个分类：`reconciledCentiDays === sum(projects.totalCentiDays) + nonProjectAdjustmentCentiDays`
 *    - 全局守恒：`totalAnnualCentiDays === sum(categories[1..8].reconciledCentiDays) === 独立原格核定之和`
 * 4. 指标语义分流：`LATEST_WINS`（覆盖旧态并记入 `supersededHistory`）vs `ACCUMULATE_DEDUP`（跨月累加、相邻月同交付物去重）。
 */

import {
  ArbitrationItem,
  ArbitrationOption,
  CanonicalAnnualLedger,
  CanonicalProject,
  CategoryLedger,
  CentiDays,
  DisambiguatedCluster,
  DisambiguationResult,
  IngestionBundle,
  ITEI_CATEGORIES,
  ITEICategoryId,
  MetricRecord,
  MonthlyProjectCell,
  PriorDocxBaseline,
  PROJECT_PHASE_ORDER,
  ProjectPhase,
  RawWorkItem,
  SourceSpanId,
  UserMetaSupplement,
} from './contract';
import {
  WorkdayConservationError,
  allocateCentiDays,
  allocateCentiDaysEvenly,
  allocatePermilleShares,
  assertWorkdayConservation,
  centiDaysToDays,
  extractArbitrationPayloadCentiDays,
  formatCentiDays,
  resolveCentiDaysFromNumberOrCenti,
} from './workdays';

// ============================================================================
// 中文数字与分类工具
// ============================================================================

const CN_DIGIT_MAP: Record<string, number> = {
  零: 0,
  〇: 0,
  一: 1,
  二: 2,
  两: 2,
  三: 3,
  四: 4,
  五: 5,
  六: 6,
  七: 7,
  八: 8,
  九: 9,
};

const CN_UNIT_MAP: Record<string, number> = {
  十: 10,
  百: 100,
  千: 1000,
};

function parseChineseOrArabicNumber(raw: string | undefined): number | undefined {
  if (!raw) return undefined;
  const trimmed = raw.trim();
  if (/^\d+(?:\.\d+)?$/.test(trimmed)) {
    return Number.parseFloat(trimmed);
  }
  let total = 0;
  let current = 0;
  let matchedAny = false;
  for (const ch of trimmed) {
    if (ch in CN_DIGIT_MAP) {
      current = CN_DIGIT_MAP[ch];
      matchedAny = true;
    } else if (ch in CN_UNIT_MAP) {
      const unit = CN_UNIT_MAP[ch];
      matchedAny = true;
      if (current === 0) current = 1;
      total += current * unit;
      current = 0;
    } else {
      return undefined;
    }
  }
  return matchedAny ? total + current : undefined;
}

function isValidCategoryId(val: unknown): val is ITEICategoryId {
  return typeof val === 'number' && Number.isInteger(val) && val >= 1 && val <= 8;
}

function pad2Month(month: number): string {
  return String(month).padStart(2, '0');
}

// ============================================================================
// 1. 生命周期阶段状态机 (`inferProjectPhase`)
// ============================================================================

interface PhaseRule {
  phase: ProjectPhase;
  primaryPatterns: RegExp[];
  secondaryPatterns: RegExp[];
}

const PHASE_RULES: readonly PhaseRule[] = [
  {
    phase: '立项论证',
    primaryPatterns: [
      // 排除软件工程语境中作为数据对象被管理的“指南库/指南文件/份申报指南/PDF指南/指南合并/指南管理”
      /(?<!(?:份申报|年度|PDF|专项))指南(?!(?:库|文件|合并|管理|条目|目录|数据|基本信息))/,
      /申报(?!(?:指南|书附件))/,
      /立项/,
      /策划/,
      /可行性/,
    ],
    secondaryPatterns: [/预算调整/, /投标/, /征集/],
  },
  {
    phase: '调研设计',
    primaryPatterns: [/调研/, /梳理/, /框架/, /方案/, /规格书/, /文献/],
    secondaryPatterns: [/思维导图/, /需求/, /初稿/, /设计/],
  },
  {
    phase: '原型研发',
    primaryPatterns: [/原型/, /初样/, /搭建/, /\bdemo\b/i, /爬虫/, /算法开发/],
    secondaryPatterns: [/本地版本开发/, /抓取程序/, /开发/, /编写.*程序/, /实现/],
  },
  {
    phase: '系统迭代',
    primaryPatterns: [
      /\bv1(?:\.\d+)*\b/i,
      /\bv[2-9]\d*(?:\.\d+)*\b/i,
      /(?:第)?二轮/,
      /(?:第)?三轮/,
      /优化/,
      /重构/,
      /扩充/,
      /升级/,
      /合并/,
      /集成/,
    ],
    secondaryPatterns: [/第二版/, /第三版/, /持续迭代/, /迭代/, /完善/, /修订/, /扩展/],
  },
  {
    phase: '测试验证',
    primaryPatterns: [
      /测试(?!(?:方法报告))/,
      /复核(?!(?:机制|规则|要求))/,
      /实验/,
      /试用/,
      /联调/,
      /验证/,
    ],
    secondaryPatterns: [/等保测评/, /测评/, /漏洞排查/, /事实核查/, /核查/],
  },
  {
    phase: '验收交付',
    primaryPatterns: [
      // 排除方案阶段设计的“验收证据/验收标准/验收指标/验收要求”
      /验收(?!(?:证据|标准|要求|指标|规则|逻辑))/,
      /结题/,
      /交付/,
      /定稿/,
      /上线/,
      // 排除调研阶段制定的“归档方法/归档流程/归档规则/归档策略”
      /归档(?!(?:方法|流程|规则|机制|策略|格式))/,
      /汇交/,
    ],
    secondaryPatterns: [/绩效评价/, /审计材料/],
  },
  {
    phase: '持续运维',
    primaryPatterns: [/运维/, /日常维护/, /巡检/, /持续更新/],
    secondaryPatterns: [/ssl证书/i, /https证书/i, /漏洞.*修复/, /电脑登记/],
  },
];

function stripLeadingTitlePrefix(text: string): string {
  const trimmed = text.trim();
  const colonMatch = trimmed.match(/^([^：:\n]{1,28})[：:]\s*(.+)$/s);
  if (colonMatch && colonMatch[2].trim().length > 0) {
    return colonMatch[2].trim();
  }
  const bracketMatch = trimmed.match(/^(?:【[^】]{1,24}】|\[[^\]]{1,24}\])\s*(.+)$/s);
  if (bracketMatch && bracketMatch[1].trim().length > 0) {
    return bracketMatch[1].trim();
  }
  return trimmed;
}

function scorePhaseOnSegment(segment: string, useSecondary: boolean): ProjectPhase | null {
  let bestPhase: ProjectPhase | null = null;
  let bestCount = 0;
  let bestOrder = 0;

  for (const rule of PHASE_RULES) {
    const patterns = useSecondary ? rule.secondaryPatterns : rule.primaryPatterns;
    let hits = 0;
    for (const pat of patterns) {
      if (pat.test(segment)) {
        hits += 1;
      }
    }
    if (hits > 0) {
      const order = PROJECT_PHASE_ORDER[rule.phase];
      if (hits > bestCount || (hits === bestCount && order > bestOrder)) {
        bestPhase = rule.phase;
        bestCount = hits;
        bestOrder = order;
      }
    }
  }

  return bestPhase;
}

/**
 * 确定性 7 阶段生命周期推导状态机：
 * 1. 优先对去除短项目标题前缀后的业务动作正文匹配一级主关键词；
 * 2. 若正文未命中一级主关键词，则回退对完整文本匹配一级主关键词；
 * 3. 若仍未命中，按相同顺序匹配二级动作关键词；兜底返回 `'调研设计'`。
 * 4. 同一文本命中多阶段时，命中不同关键词数更多者胜出；平票时取更高演进阶段。
 */
export function inferProjectPhase(text: string): ProjectPhase {
  if (!text || !text.trim()) {
    return '调研设计';
  }
  const fullText = text.trim();
  const bodyText = stripLeadingTitlePrefix(fullText);

  if (bodyText !== fullText) {
    const bodyPrimary = scorePhaseOnSegment(bodyText, false);
    if (bodyPrimary) return bodyPrimary;
  }

  const fullPrimary = scorePhaseOnSegment(fullText, false);
  if (fullPrimary) return fullPrimary;

  if (bodyText !== fullText) {
    const bodySecondary = scorePhaseOnSegment(bodyText, true);
    if (bodySecondary) return bodySecondary;
  }

  const fullSecondary = scorePhaseOnSegment(fullText, true);
  if (fullSecondary) return fullSecondary;

  return '调研设计';
}

// ============================================================================
// 2. 指标语义分流（LATEST_WINS vs ACCUMULATE_DEDUP）
// ============================================================================

interface ExtractedLatestCandidate {
  key: string;
  valueText: string;
  numericValue?: number;
  unit?: string;
  index: number;
}

function extractLatestWinsFromSpan(text: string): ExtractedLatestCandidate[] {
  const candidates: ExtractedLatestCandidate[] = [];

  // (A) 版本号 / 迭代轮次
  const versionRanges: Array<[number, number]> = [];
  const vRegex = /\b[vV]\s*(\d+(?:\.\d+){0,3})(?:\s*版本?)?/g;
  for (const m of text.matchAll(vRegex)) {
    const start = m.index ?? 0;
    versionRanges.push([start, start + m[0].length]);
    const majorMinor = Number.parseFloat(m[1].split('.').slice(0, 2).join('.'));
    candidates.push({
      key: '版本号',
      valueText: m[0].trim(),
      numericValue: Number.isFinite(majorMinor) ? majorMinor : undefined,
      unit: '版本',
      index: start,
    });
  }

  const numVerRegex = /(?<![vV.\d])(\d+\.\d+(?:\.\d+)*)\s*版本?/g;
  for (const m of text.matchAll(numVerRegex)) {
    const start = m.index ?? 0;
    const end = start + m[0].length;
    if (versionRanges.some(([s, e]) => start < e && end > s)) continue;
    versionRanges.push([start, end]);
    const majorMinor = Number.parseFloat(m[1].split('.').slice(0, 2).join('.'));
    candidates.push({
      key: '版本号',
      valueText: m[0].trim(),
      numericValue: Number.isFinite(majorMinor) ? majorMinor : undefined,
      unit: '版本',
      index: start,
    });
  }

  if (versionRanges.length === 0) {
    const roundRegex = /第([一二三四五六七八九十\d]+)(版本|版|轮)/g;
    for (const m of text.matchAll(roundRegex)) {
      const start = m.index ?? 0;
      candidates.push({
        key: '版本号',
        valueText: m[0].trim(),
        numericValue: parseChineseOrArabicNumber(m[1]),
        unit: m[2],
        index: start,
      });
    }
  }

  // (B) 指标数量 / 指标簇（统一 key='指标数量'，使 227项指标 -> 8类指标簇 自动覆盖并记录历史）
  const indRanges: Array<[number, number]> = [];
  const indPatterns: Array<{ regex: RegExp; numGroup: number; unitText: string }> = [
    { regex: /(\d+|[一二三四五六七八九十两]+)\s*类指标簇/g, numGroup: 1, unitText: '类指标簇' },
    {
      regex: /(\d+|[一二三四五六七八九十两]+)\s*类\s*(\d+|[一二三四五六七八九十两百千]+)\s*项(?:数据|核心|评价|性能)?指标/g,
      numGroup: 2,
      unitText: '项指标',
    },
    {
      regex: /(?:数据|核心|评价|性能)?指标\s*(\d+|[一二三四五六七八九十两百千]+)\s*项/g,
      numGroup: 1,
      unitText: '项',
    },
    {
      regex: /(\d+|[一二三四五六七八九十两百千]+)\s*项(?:数据|核心|评价|性能)?指标(?!簇)/g,
      numGroup: 1,
      unitText: '项',
    },
  ];

  for (const { regex, numGroup, unitText } of indPatterns) {
    for (const m of text.matchAll(regex)) {
      const start = m.index ?? 0;
      const end = start + m[0].length;
      if (indRanges.some(([s, e]) => start < e && end > s)) continue;
      indRanges.push([start, end]);
      candidates.push({
        key: '指标数量',
        valueText: m[0].trim(),
        numericValue: parseChineseOrArabicNumber(m[numGroup]),
        unit: unitText,
        index: start,
      });
    }
  }

  // (C) 覆盖期刊
  const journalRegex = /覆盖\s*(\d+|[一二三四五六七八九十两百千]+)\s*(本|种|家|类)期刊/g;
  for (const m of text.matchAll(journalRegex)) {
    candidates.push({
      key: '覆盖期刊',
      valueText: m[0].trim(),
      numericValue: parseChineseOrArabicNumber(m[1]),
      unit: m[2],
      index: m.index ?? 0,
    });
  }

  // (D) 累计入库规模
  const ingestRanges: Array<[number, number]> = [];
  const ingestPatterns = [
    /累计(?:完成)?\s*(\d+|[一二三四五六七八九十两百千]+)\s*(份|篇|条|项|册|个)(?:[^\s，。；、,.;0-9]{0,8})入库/g,
    /累计入库\s*(\d+|[一二三四五六七八九十两百千]+)\s*(份|篇|条|项|册|个)/g,
  ];
  for (const regex of ingestPatterns) {
    for (const m of text.matchAll(regex)) {
      const start = m.index ?? 0;
      const end = start + m[0].length;
      if (ingestRanges.some(([s, e]) => start < e && end > s)) continue;
      ingestRanges.push([start, end]);
      candidates.push({
        key: '入库数量',
        valueText: m[0].trim(),
        numericValue: parseChineseOrArabicNumber(m[1]),
        unit: m[2],
        index: start,
      });
    }
  }

  // (E) 完成进度 (%)
  const pctRegex = /(?:(?:完成度|完成率|进度|达成率)\s*(?:达|达到|至|为)?\s*)?(\d+(?:\.\d+)?)\s*%/g;
  for (const m of text.matchAll(pctRegex)) {
    candidates.push({
      key: '完成进度',
      valueText: m[0].trim(),
      numericValue: Number.parseFloat(m[1]),
      unit: '%',
      index: m.index ?? 0,
    });
  }

  // 同一条 span 内若同一 key 出现多次（如“阶段性7类99项指标...扩展形成八类指标簇”），取句末终态匹配
  const latestPerKeyInSpan = new Map<string, ExtractedLatestCandidate>();
  for (const c of candidates.sort((a, b) => a.index - b.index)) {
    latestPerKeyInSpan.set(c.key, c);
  }
  return Array.from(latestPerKeyInSpan.values());
}

interface ExtractedDeliverableCandidate {
  key: string;
  valueText: string;
  numericValue?: number;
  unit?: string;
  dedupSignature: string;
  hasExplicitTitle: boolean;
  index: number;
}

function extractDeliverablesFromSpan(text: string): ExtractedDeliverableCandidate[] {
  const results: ExtractedDeliverableCandidate[] = [];
  const occupied: Array<[number, number]> = [];

  const tryAdd = (
    start: number,
    rawMatch: string,
    key: string,
    numRaw: string | undefined,
    unit: string | undefined,
    explicitTitle?: string,
  ) => {
    const end = start + rawMatch.length;
    if (occupied.some(([s, e]) => start < e && end > s)) return;
    occupied.push([start, end]);
    const numericValue = parseChineseOrArabicNumber(numRaw);
    const cleanTitle = explicitTitle?.trim() || '';
    const hasExplicitTitle = cleanTitle.length > 0;
    const dedupSignature = hasExplicitTitle
      ? `${key}::title:${cleanTitle}`
      : `${key}::${numericValue ?? rawMatch.trim()}::${unit ?? ''}`;
    results.push({
      key,
      valueText: rawMatch.trim(),
      numericValue,
      unit,
      dedupSignature,
      hasExplicitTitle,
      index: start,
    });
  };

  // 1. 专利
  for (const m of text.matchAll(
    /(?:申请|授权|提交|获批)?(?:《([^》]+)》)?(?:发明|实用新型|外观设计)?专利\s*(\d+|[一二三四五六七八九十两]+)\s*(项|件|篇)/g,
  )) {
    tryAdd(m.index ?? 0, m[0], '申请专利', m[2], m[3], m[1]);
  }
  for (const m of text.matchAll(
    /(?:申请|授权|提交|获批)\s*(\d+|[一二三四五六七八九十两]+)\s*(项|件|篇)(?:《([^》]+)》)?(?:发明|实用新型|外观设计)?专利/g,
  )) {
    tryAdd(m.index ?? 0, m[0], '申请专利', m[1], m[2], m[3]);
  }

  // 2. 软著 / 软件著作权
  for (const m of text.matchAll(
    /(?:申请|登记|申报|取得|获批)?(?:《([^》]+)》)?(?:软著|软件著作权)\s*(\d+|[一二三四五六七八九十两]+)\s*(项|件|份)/g,
  )) {
    tryAdd(m.index ?? 0, m[0], '软件著作权', m[2], m[3], m[1]);
  }
  for (const m of text.matchAll(
    /(\d+|[一二三四五六七八九十两]+)\s*(项|件|个)(?:工具|系统|软件)?(?:的)?(?:软著|软件著作权)/g,
  )) {
    tryAdd(m.index ?? 0, m[0], '软件著作权', m[1], m[2]);
  }

  // 3. 标准草案 / 标准
  for (const m of text.matchAll(
    /(?:编制|起草|修改|提交|形成|发布)?(?:《([^》]+)》)?(?:国家|行业|团体|国际)?标准(?:草案|送审稿|报批稿)?\s*(\d+|[一二三四五六七八九十两]+)\s*(项|份|部)/g,
  )) {
    tryAdd(m.index ?? 0, m[0], '标准草案', m[2], m[3], m[1]);
  }
  for (const m of text.matchAll(
    /(?:编制|起草|完成|修改)\s*(\d+|[一二三四五六七八九十两]+)\s*(项|份|部)(?:《([^》]+)》)?(?:国家|行业|团体|国际)?标准(?:草案|送审稿|报批稿|答辩PPT)?/g,
  )) {
    tryAdd(m.index ?? 0, m[0], '标准草案', m[1], m[2], m[3]);
  }

  // 4. 报告
  for (const m of text.matchAll(
    /(?:编制|撰写|完成|形成|出具|提交)?(?:《([^》]+)》)?(?:可靠性设计咨询|可靠性设计研究|可靠性设计|性能一致性评价|行业分析|科技|研究|咨询|总结|结题|验收|测试|效益化)?报告\s*(\d+|[一二三四五六七八九十两]+)\s*(份|篇|个|册)/g,
  )) {
    tryAdd(m.index ?? 0, m[0], '编制报告', m[2], m[3], m[1]);
  }
  for (const m of text.matchAll(
    /(?:编制|撰写|完成|形成|出具|提交)\s*(\d+|[一二三四五六七八九十两]+)\s*(份|篇|个|册)(?:《([^》]+)》)?(?:[^\s，。；、,.;：:（）()0-9]{0,16}?报告)/g,
  )) {
    tryAdd(m.index ?? 0, m[0], '编制报告', m[1], m[2], m[3]);
  }

  // 5. 论文 & 白皮书
  for (const m of text.matchAll(
    /(?:发表|录用|投稿|撰写)?(?:《([^》]+)》)?(?:SCI|EI|核心|学术)?论文\s*(\d+|[一二三四五六七八九十两]+)\s*(篇|份)/g,
  )) {
    tryAdd(m.index ?? 0, m[0], '发表论文', m[2], m[3], m[1]);
  }
  for (const m of text.matchAll(
    /(?:编制|完成|发布)?(?:《([^》]+)》)?白皮书\s*(\d+|[一二三四五六七八九十两]+)\s*(份|部|册)/g,
  )) {
    tryAdd(m.index ?? 0, m[0], '白皮书', m[2], m[3], m[1]);
  }

  return results.sort((a, b) => a.index - b.index);
}

function extractProjectMetrics(sortedSpans: RawWorkItem[]): {
  latestStateMetrics: MetricRecord[];
  accumulatedDeliverables: MetricRecord[];
} {
  const latestMap = new Map<string, MetricRecord>();
  const deliverables: MetricRecord[] = [];
  const lastSeenMonthBySig = new Map<string, number>();
  const seenNamedSig = new Set<string>();

  for (const span of sortedSpans) {
    const text = span.cleanedText || span.rawText;

    // 1. LATEST_WINS
    const latestCandidates = extractLatestWinsFromSpan(text);
    for (const cand of latestCandidates) {
      const existing = latestMap.get(cand.key);
      if (!existing) {
        latestMap.set(cand.key, {
          key: cand.key,
          kind: 'LATEST_WINS',
          valueText: cand.valueText,
          numericValue: cand.numericValue,
          unit: cand.unit,
          sourceSpanId: span.spanId,
          month: span.month,
          supersededHistory: [],
        });
      } else {
        const history = existing.supersededHistory ? [...existing.supersededHistory] : [];
        if (existing.valueText !== cand.valueText || existing.month !== span.month) {
          history.push({
            month: existing.month,
            valueText: existing.valueText,
            sourceSpanId: existing.sourceSpanId,
          });
        }
        latestMap.set(cand.key, {
          key: cand.key,
          kind: 'LATEST_WINS',
          valueText: cand.valueText,
          numericValue: cand.numericValue,
          unit: cand.unit,
          sourceSpanId: span.spanId,
          month: span.month,
          supersededHistory: history,
        });
      }
    }

    // 2. ACCUMULATE_DEDUP
    const delivCandidates = extractDeliverablesFromSpan(text);
    for (const cand of delivCandidates) {
      if (cand.hasExplicitTitle) {
        if (seenNamedSig.has(cand.dedupSignature)) {
          continue;
        }
        seenNamedSig.add(cand.dedupSignature);
      } else {
        const prevMonth = lastSeenMonthBySig.get(cand.dedupSignature);
        if (prevMonth !== undefined && span.month - prevMonth <= 1) {
          lastSeenMonthBySig.set(cand.dedupSignature, span.month);
          continue;
        }
        lastSeenMonthBySig.set(cand.dedupSignature, span.month);
      }

      deliverables.push({
        key: cand.key,
        kind: 'ACCUMULATE_DEDUP',
        valueText: cand.valueText,
        numericValue: cand.numericValue,
        unit: cand.unit,
        sourceSpanId: span.spanId,
        month: span.month,
      });
    }
  }

  return {
    latestStateMetrics: Array.from(latestMap.values()),
    accumulatedDeliverables: deliverables,
  };
}

// ============================================================================
// 3. 仲裁选项解析与实体拆分辅助
// ============================================================================

interface ResolvedArbitration {
  item: ArbitrationItem;
  effectiveOptionId: string;
  chosenOption?: ArbitrationOption;
}

function resolveArbitrations(
  arbitrations: ArbitrationItem[],
  selectedOptions?: Record<string, string>,
): ResolvedArbitration[] {
  return arbitrations.map((arb) => {
    const effectiveOptionId =
      (selectedOptions && arb.id in selectedOptions ? selectedOptions[arb.id] : undefined) ??
      arb.selectedOptionId ??
      arb.recommendedOptionId;
    const chosenOption = arb.options.find((o) => o.optionId === effectiveOptionId);
    return {
      item: {
        ...arb,
        selectedOptionId: effectiveOptionId,
      },
      effectiveOptionId,
      chosenOption,
    };
  });
}

function isFragmentKeepSelected(arb: ResolvedArbitration): boolean {
  const id = arb.effectiveOptionId.toLowerCase();
  const payload = arb.chosenOption?.payload;
  if (payload) {
    if (payload.discard === false || payload.keep === true || payload.action === 'keep') return true;
    if (payload.discard === true || payload.keep === false || payload.action === 'discard') return false;
  }
  if (id === 'keep' || id.includes('keep') || id.includes('retain')) return true;
  return false;
}

function isEntityKeepSeparateSelected(arb: ResolvedArbitration): boolean {
  const id = arb.effectiveOptionId.toLowerCase();
  const payload = arb.chosenOption?.payload;
  if (payload) {
    if (payload.merge === false || payload.keepSeparate === true || payload.action === 'keep_separate') {
      return true;
    }
    if (payload.merge === true || payload.action === 'merge') {
      return false;
    }
  }
  return id === 'keep_separate' || id.includes('separate') || id.includes('split');
}

function resolveCategoryDriftChoice(arb: ResolvedArbitration): ITEICategoryId | null {
  const payload = arb.chosenOption?.payload;
  if (payload) {
    for (const key of ['categoryId', 'targetCategoryId']) {
      if (key in payload) {
        const num = Number(payload[key]);
        if (isValidCategoryId(num)) return num;
        if (num === 0) return null;
      }
    }
  }
  const match =
    arb.effectiveOptionId.match(/(?:^|[_-])cat(?:egory)?[_-]?([1-8])(?:\b|$)/i) ??
    arb.effectiveOptionId.match(/^([1-8])$/);
  if (match) {
    const num = Number(match[1]);
    if (isValidCategoryId(num)) return num;
  }
  return null;
}

function inferSpanSubgroupAlias(span: RawWorkItem, clusterAliases: string[]): string {
  if (span.extractedTitleHint && span.extractedTitleHint.trim()) {
    return span.extractedTitleHint.trim();
  }
  const colonPrefix = (span.cleanedText || span.rawText).match(/^([^：:\n]{1,24})[：:]/);
  if (colonPrefix && colonPrefix[1].trim()) {
    return colonPrefix[1].trim();
  }
  const sortedAliases = [...clusterAliases].sort((a, b) => b.length - a.length);
  const text = span.cleanedText || span.rawText;
  for (const alias of sortedAliases) {
    if (alias && text.includes(alias)) {
      return alias.trim();
    }
  }
  return text.slice(0, 20).trim() || span.spanId;
}

function splitClusterByAliasSubgroups(cluster: DisambiguatedCluster): DisambiguatedCluster[] {
  if (cluster.actualSpans.length <= 1) {
    return [cluster];
  }

  const groups = new Map<string, RawWorkItem[]>();
  for (const span of cluster.actualSpans) {
    const key = inferSpanSubgroupAlias(span, cluster.aliases);
    const list = groups.get(key) ?? [];
    list.push(span);
    groups.set(key, list);
  }

  if (groups.size <= 1) {
    return cluster.actualSpans.map((span, idx) => {
      const label = inferSpanSubgroupAlias(span, cluster.aliases);
      return {
        projectId: `${cluster.projectId}__split_${idx + 1}`,
        canonicalName: `${label}（${span.month}月）`,
        aliases: [label],
        primaryCategoryId: span.categoryId,
        observedCategories: [span.categoryId],
        childProjectIds: [],
        confidence: 1,
        actualSpans: [span],
        planBridgeSpans: [],
        mergeRationale: '用户仲裁拆分为独立项目',
      };
    });
  }

  const splitClusters: DisambiguatedCluster[] = [];
  let idx = 0;
  for (const [aliasName, spans] of groups.entries()) {
    idx += 1;
    const catCounts = new Map<ITEICategoryId, number>();
    for (const s of spans) {
      catCounts.set(s.categoryId, (catCounts.get(s.categoryId) ?? 0) + 1);
    }
    const observed = Array.from(catCounts.keys()).sort((a, b) => a - b);
    let bestCat: ITEICategoryId = spans[0].categoryId;
    let bestFreq = -1;
    for (const [cat, freq] of catCounts.entries()) {
      if (freq > bestFreq || (freq === bestFreq && cat === cluster.primaryCategoryId)) {
        bestCat = cat;
        bestFreq = freq;
      }
    }

    splitClusters.push({
      projectId: `${cluster.projectId}__split_${idx}`,
      canonicalName: aliasName,
      shortCode: aliasName === cluster.shortCode ? cluster.shortCode : undefined,
      aliases: [aliasName],
      primaryCategoryId: bestCat,
      observedCategories: observed,
      childProjectIds: [],
      confidence: 1,
      actualSpans: spans,
      planBridgeSpans: [],
      mergeRationale: '用户仲裁拆分为独立项目',
    });
  }

  return splitClusters;
}

function clusterMatchesArbitration(cluster: DisambiguatedCluster, arb: ArbitrationItem): boolean {
  if (arb.projectId && arb.projectId === cluster.projectId) {
    return true;
  }
  if (!arb.projectId && arb.evidenceSpans.length > 0) {
    const spanSet = new Set(cluster.actualSpans.map((s) => s.spanId));
    return arb.evidenceSpans.some((id) => spanSet.has(id));
  }
  return false;
}

// ============================================================================
// 4. 单元格内精确整数工时分配（Hamilton 最大余数法）
// ============================================================================

function allocateIntraCellWorkdaysCenti(
  effectiveCellCentiDays: CentiDays,
  cellSpans: readonly RawWorkItem[],
): {
  allocationsBySpanId: Map<SourceSpanId, CentiDays>;
  cellNonProjectAdjustmentCentiDays: CentiDays;
} {
  const allocationsBySpanId = new Map<SourceSpanId, CentiDays>();

  if (cellSpans.length === 0) {
    return {
      allocationsBySpanId,
      cellNonProjectAdjustmentCentiDays: effectiveCellCentiDays,
    };
  }

  // 严格按原表单元格内条目顺序排序，确保合拆项目不改变余数分配优先级
  const sortedSpans = [...cellSpans].sort(
    (a, b) => a.itemIndex - b.itemIndex || a.spanId.localeCompare(b.spanId),
  );

  const markedEntries: Array<{ span: RawWorkItem; itemizedCentiDays: CentiDays }> = [];
  const unmarkedSpans: RawWorkItem[] = [];

  for (const span of sortedSpans) {
    const itemCenti = resolveCentiDaysFromNumberOrCenti(span.itemizedCentiDays, span.itemizedDays);
    if (itemCenti !== null) {
      markedEntries.push({ span, itemizedCentiDays: itemCenti });
    } else {
      unmarkedSpans.push(span);
    }
  }

  if (markedEntries.length === 0) {
    const shares = allocateCentiDaysEvenly(effectiveCellCentiDays, sortedSpans.length);
    sortedSpans.forEach((span, idx) => {
      allocationsBySpanId.set(span.spanId, shares[idx]);
    });
    return {
      allocationsBySpanId,
      cellNonProjectAdjustmentCentiDays: 0,
    };
  }

  const markedSumCentiDays = markedEntries.reduce((acc, e) => acc + e.itemizedCentiDays, 0);

  if (effectiveCellCentiDays < markedSumCentiDays) {
    const markedWeights = markedEntries.map((e) => e.itemizedCentiDays);
    const scaledShares = allocateCentiDays(effectiveCellCentiDays, markedWeights);
    markedEntries.forEach((entry, idx) => {
      allocationsBySpanId.set(entry.span.spanId, scaledShares[idx]);
    });
    for (const span of unmarkedSpans) {
      allocationsBySpanId.set(span.spanId, 0);
    }
    return {
      allocationsBySpanId,
      cellNonProjectAdjustmentCentiDays: 0,
    };
  }

  for (const entry of markedEntries) {
    allocationsBySpanId.set(entry.span.spanId, entry.itemizedCentiDays);
  }

  const residualCentiDays = effectiveCellCentiDays - markedSumCentiDays;
  if (residualCentiDays === 0) {
    for (const span of unmarkedSpans) {
      allocationsBySpanId.set(span.spanId, 0);
    }
    return {
      allocationsBySpanId,
      cellNonProjectAdjustmentCentiDays: 0,
    };
  }

  if (unmarkedSpans.length > 0) {
    const unmarkedShares = allocateCentiDaysEvenly(residualCentiDays, unmarkedSpans.length);
    unmarkedSpans.forEach((span, idx) => {
      allocationsBySpanId.set(span.spanId, unmarkedShares[idx]);
    });
    return {
      allocationsBySpanId,
      cellNonProjectAdjustmentCentiDays: 0,
    };
  }

  return {
    allocationsBySpanId,
    cellNonProjectAdjustmentCentiDays: residualCentiDays,
  };
}

// ============================================================================
// 5. 年度统一台账归并主函数 (`reconcileAnnualLedger`)
// ============================================================================

export function reconcileAnnualLedger(params: {
  bundle: IngestionBundle;
  disambiguation: DisambiguationResult;
  meta: UserMetaSupplement;
  priorBaseline?: PriorDocxBaseline | null;
  selectedOptions?: Record<string, string>;
}): Omit<CanonicalAnnualLedger, 'document'> {
  const { bundle, disambiguation, meta, priorBaseline, selectedOptions } = params;

  // Step 1: 解析所有输入仲裁项的最终生效选项（单元格工时冲突与无文本工时在 Step 4 按保留条目动态核实后输出）
  const resolvedArbs = resolveArbitrations(disambiguation.arbitrations, selectedOptions);
  const outputArbitrations: ArbitrationItem[] = resolvedArbs
    .filter(
      (r) => r.item.kind !== 'HOURS_CONFLICT' && r.item.kind !== 'PHANTOM_HOURS_CONFIRM',
    )
    .map((r) => r.item);

  // 建立锁定月报实际条目与计划条目索引，并拦截未指派月份或非法工时月报进入正式台账
  const rawSpanById = new Map<string, RawWorkItem>();
  const reportPlanSpanIds = new Set<string>();
  for (const report of bundle.reports) {
    if (report.isMonthUnassigned || !Number.isInteger(report.month) || report.month < 1 || report.month > 12) {
      throw new Error(`错误：待指派月份月报“${report.filename}”尚未指定月份，不得进入正式年度台账。`);
    }
    const invalidWorkday = report.anomalies.find((a) => a.type === 'INVALID_WORKDAY_VALUE');
    if (invalidWorkday) {
      throw new Error(
        invalidWorkday.message.startsWith('错误：')
          ? invalidWorkday.message
          : `错误：${invalidWorkday.message}`,
      );
    }
    for (const planItem of report.planItems) {
      reportPlanSpanIds.add(planItem.spanId);
    }
    for (const item of report.actualItems) {
      if (item.section === 'plan') {
        reportPlanSpanIds.add(item.spanId);
      } else {
        rawSpanById.set(item.spanId, item);
      }
    }
  }

  // Step 2: 处理 FRAGMENT_DISCARD 确定最终丢弃与恢复的 spanId 集合
  const activeDiscardedSet = new Set<string>(disambiguation.discardedSpanIds);
  const recoveredSpanIds = new Set<string>();

  for (const arb of resolvedArbs) {
    if (arb.item.kind !== 'FRAGMENT_DISCARD') continue;
    const keep = isFragmentKeepSelected(arb);
    for (const spanId of arb.item.evidenceSpans) {
      if (keep) {
        activeDiscardedSet.delete(spanId);
        recoveredSpanIds.add(spanId);
      } else {
        activeDiscardedSet.add(spanId);
        recoveredSpanIds.delete(spanId);
      }
    }
  }

  // Step 3: 处理 CATEGORY_DRIFT 与 ENTITY_MERGE 演化出最终活跃的项目簇列表
  const workingClusters: DisambiguatedCluster[] = [];

  for (const origCluster of disambiguation.clusters) {
    for (const s of origCluster.actualSpans) {
      if (s.section === 'plan' || reportPlanSpanIds.has(s.spanId)) {
        throw new WorkdayConservationError(
          1,
          `错误：计划区条目 ${s.spanId} 不得混入实际项目 ${origCluster.projectId}。`,
          { spanId: s.spanId, entityId: origCluster.projectId },
        );
      }
    }

    const filteredSpans = origCluster.actualSpans.filter((s) => !activeDiscardedSet.has(s.spanId));
    if (filteredSpans.length === 0) {
      continue;
    }

    let targetCategoryId: ITEICategoryId = origCluster.primaryCategoryId;
    for (const arb of resolvedArbs) {
      if (arb.item.kind === 'CATEGORY_DRIFT' && clusterMatchesArbitration(origCluster, arb.item)) {
        const chosenCat = resolveCategoryDriftChoice(arb);
        if (chosenCat !== null) {
          targetCategoryId = chosenCat;
        }
      }
    }

    let enrichedShortCode = origCluster.shortCode;
    if (!enrichedShortCode && priorBaseline?.knownProjectAliases) {
      const matchedAlias = priorBaseline.knownProjectAliases.find(
        (ka) =>
          ka.canonicalCode === origCluster.canonicalName ||
          origCluster.aliases.includes(ka.canonicalCode),
      );
      if (matchedAlias) {
        enrichedShortCode = matchedAlias.canonicalCode;
      }
    }

    const baseCluster: DisambiguatedCluster = {
      ...origCluster,
      shortCode: enrichedShortCode,
      primaryCategoryId: targetCategoryId,
      actualSpans: filteredSpans,
    };

    const shouldSplit = resolvedArbs.some(
      (arb) =>
        arb.item.kind === 'ENTITY_MERGE' &&
        clusterMatchesArbitration(origCluster, arb.item) &&
        isEntityKeepSeparateSelected(arb),
    );

    if (shouldSplit) {
      workingClusters.push(...splitClusterByAliasSubgroups(baseCluster));
    } else {
      workingClusters.push(baseCluster);
    }
  }

  // 严格核验分区无重复归属（禁止静默去重掩盖非法分区），并为恢复的独立残片生成独立簇
  const claimedSpanOwner = new Map<string, string>();
  for (const c of workingClusters) {
    for (const s of c.actualSpans) {
      const prevOwner = claimedSpanOwner.get(s.spanId);
      if (prevOwner !== undefined) {
        throw new WorkdayConservationError(
          1,
          `错误：来源条目 ${s.spanId} 被重复归属至项目 ${prevOwner} 与 ${c.projectId}。`,
          { spanId: s.spanId, entityId: c.projectId },
        );
      }
      claimedSpanOwner.set(s.spanId, c.projectId);
    }
  }

  for (const recId of recoveredSpanIds) {
    if (claimedSpanOwner.has(recId)) continue;
    const rawSpan = rawSpanById.get(recId);
    if (!rawSpan) continue;
    const recProjectId = `recovered_${rawSpan.spanId.replace(/[^a-zA-Z0-9_]/g, '_')}`;
    claimedSpanOwner.set(recId, recProjectId);
    const title =
      rawSpan.extractedTitleHint?.trim() ||
      rawSpan.cleanedText.trim() ||
      rawSpan.rawText.trim() ||
      `恢复条目_${rawSpan.spanId}`;
    workingClusters.push({
      projectId: recProjectId,
      canonicalName: title,
      aliases: [title],
      primaryCategoryId: rawSpan.categoryId,
      observedCategories: [rawSpan.categoryId],
      childProjectIds: [],
      confidence: 0.5,
      actualSpans: [rawSpan],
      planBridgeSpans: [],
      mergeRationale: '用户仲裁保留残缺片段',
    });
  }

  const activeClusters = workingClusters.filter((c) => c.actualSpans.length > 0);

  // Step 4: 计算每个 (month, origCategoryId) 单元格的核定整数工时 effectiveCellCentiDays 并做单元格内分摊
  const reportByMonth = new Map(bundle.reports.map((r) => [r.month, r]));
  const allActiveSpansByCell = new Map<string, RawWorkItem[]>();
  for (const cluster of activeClusters) {
    for (const span of cluster.actualSpans) {
      const key = `${span.month}:${span.categoryId}`;
      const list = allActiveSpansByCell.get(key) ?? [];
      list.push(span);
      allActiveSpansByCell.set(key, list);
    }
  }
  for (const list of allActiveSpansByCell.values()) {
    list.sort((a, b) => a.itemIndex - b.itemIndex || a.spanId.localeCompare(b.spanId));
  }

  const categories = {} as Record<ITEICategoryId, CategoryLedger>;
  for (const catDef of ITEI_CATEGORIES) {
    categories[catDef.id] = {
      categoryId: catDef.id,
      categoryName: catDef.name,
      fullLabel: catDef.fullLabel,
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

  const hoursConflictByCell = new Map<string, ResolvedArbitration>();
  const phantomHoursByCell = new Map<string, ResolvedArbitration>();
  for (const arb of resolvedArbs) {
    const m =
      arb.item.month ??
      (typeof arb.chosenOption?.payload?.month === 'number' ? arb.chosenOption.payload.month : undefined);
    const c =
      arb.item.categoryId ??
      (isValidCategoryId(Number(arb.chosenOption?.payload?.categoryId))
        ? (Number(arb.chosenOption?.payload?.categoryId) as ITEICategoryId)
        : undefined);
    if (m !== undefined && c !== undefined) {
      const cellKey = `${m}:${c}`;
      if (arb.item.kind === 'HOURS_CONFLICT') {
        hoursConflictByCell.set(cellKey, arb);
      } else if (arb.item.kind === 'PHANTOM_HOURS_CONFIRM') {
        phantomHoursByCell.set(cellKey, arb);
      }
    }
  }

  const allocatedCentiDaysBySpanId: Record<SourceSpanId, CentiDays> = {};
  const cellAdjustmentsByCellKey: Record<string, CentiDays> = {};

  const monthsToProcess = Array.from(
    new Set<number>([
      ...bundle.reports.map((r) => r.month),
      ...activeClusters.flatMap((c) => c.actualSpans.map((s) => s.month)),
    ]),
  ).sort((a, b) => a - b);

  for (const month of monthsToProcess) {
    const report = reportByMonth.get(month);

    for (const catDef of ITEI_CATEGORIES) {
      const catId = catDef.id;
      const cellKey = `${month}:${catId}`;
      const cellSpans = allActiveSpansByCell.get(cellKey) ?? [];

      const rawReportedCellCentiDays = report
        ? (resolveCentiDaysFromNumberOrCenti(
            report.categoryActualCentiDays?.[catId],
            report.categoryActualDays[catId] ?? 0,
          ) ?? 0)
        : 0;

      let markedCount = 0;
      let markedSumCentiDays = 0;
      for (const s of cellSpans) {
        const itemCenti = resolveCentiDaysFromNumberOrCenti(s.itemizedCentiDays, s.itemizedDays);
        if (itemCenti !== null) {
          markedCount += 1;
          markedSumCentiDays += itemCenti;
        }
      }
      const activeMarkedSumCentiDays: CentiDays | null = markedCount > 0 ? markedSumCentiDays : null;

      const reportItemizedCentiDays = report
        ? resolveCentiDaysFromNumberOrCenti(
            report.categoryItemizedSumCentiDays?.[catId],
            report.categoryItemizedSumDays[catId],
          )
        : null;
      const rawItemizedCellCentiDays = reportItemizedCentiDays ?? (activeMarkedSumCentiDays ?? 0);

      categories[catId].reportedCentiDaysSum =
        (categories[catId].reportedCentiDaysSum ?? 0) + rawReportedCellCentiDays;
      categories[catId].itemizedCentiDaysSum =
        (categories[catId].itemizedCentiDaysSum ?? 0) + rawItemizedCellCentiDays;

      let effectiveCellCentiDays: CentiDays = report
        ? rawReportedCellCentiDays
        : (activeMarkedSumCentiDays ??
          (resolveCentiDaysFromNumberOrCenti(
            cellSpans[0]?.categoryCellCentiDays,
            cellSpans[0]?.categoryCellDays ?? 0,
          ) ?? 0));

      const hasActiveHoursConflict =
        activeMarkedSumCentiDays !== null &&
        activeMarkedSumCentiDays !== rawReportedCellCentiDays;

      let hoursArb = hasActiveHoursConflict ? hoursConflictByCell.get(cellKey) : undefined;
      if (!hoursArb && hasActiveHoursConflict && activeMarkedSumCentiDays !== null) {
        const genHoursId = `arb-hours-m${pad2Month(month)}-cat${catId}`;
        const recommendedOptionId =
          activeMarkedSumCentiDays >= rawReportedCellCentiDays ? 'itemized' : 'cell';
        const effectiveOptionId =
          (selectedOptions && genHoursId in selectedOptions
            ? selectedOptions[genHoursId]
            : undefined) ?? recommendedOptionId;
        const itemizedFmt = formatCentiDays(activeMarkedSumCentiDays);
        const cellFmt = formatCentiDays(rawReportedCellCentiDays);
        const maxFmt = formatCentiDays(Math.max(activeMarkedSumCentiDays, rawReportedCellCentiDays));
        const cellRef = cellSpans[0]?.cellRef ?? `B${2 + catId}`;

        const synthHoursItem: ArbitrationItem = {
          id: genHoursId,
          kind: 'HOURS_CONFLICT',
          title: `${month}月「${catDef.name}」账实工时不一致（分项 ${itemizedFmt} 天 vs C列 ${cellFmt} 天）`,
          summary: `${month}月 ${cellRef} 各子项工时合计 ${itemizedFmt} 天，与 C 列填报小计 ${cellFmt} 天不符，推荐取较大有效口径（${maxFmt} 天）避免漏记。`,
          confidence: 0.92,
          month,
          categoryId: catId,
          evidenceSpans: cellSpans.map((s) => s.spanId),
          evidenceQuotes: cellSpans.map(
            (s) => `[${s.month}月 ${s.cellRef}] ${s.rawText || s.cleanedText}`,
          ),
          options: [
            {
              optionId: 'itemized',
              label: `按 B 列分项工时之和核定（${itemizedFmt} 天）`,
              description: `采用单元格内各子条目分项标记加总值 ${itemizedFmt} 天`,
              payload: {
                mode: 'itemized',
                centiDays: activeMarkedSumCentiDays,
                days: centiDaysToDays(activeMarkedSumCentiDays),
                resolvedDays: centiDaysToDays(activeMarkedSumCentiDays),
                month,
                categoryId: catId,
              },
            },
            {
              optionId: 'cell',
              label: `按 C 列分类账面小计核定（${cellFmt} 天）`,
              description: `采用月报 C 列工作量单元格填报值 ${cellFmt} 天`,
              payload: {
                mode: 'cell',
                centiDays: rawReportedCellCentiDays,
                days: centiDaysToDays(rawReportedCellCentiDays),
                resolvedDays: centiDaysToDays(rawReportedCellCentiDays),
                month,
                categoryId: catId,
              },
            },
          ],
          recommendedOptionId,
          selectedOptionId: effectiveOptionId,
        };
        outputArbitrations.push(synthHoursItem);
        hoursArb = {
          item: synthHoursItem,
          effectiveOptionId,
          chosenOption: synthHoursItem.options.find((o) => o.optionId === effectiveOptionId),
        };
        hoursConflictByCell.set(cellKey, hoursArb);
      } else if (hoursArb) {
        outputArbitrations.push(hoursArb.item);
      }

      if (hoursArb) {
        const optId = hoursArb.effectiveOptionId.toLowerCase();
        const payload = hoursArb.chosenOption?.payload;
        if (
          optId === 'itemized' ||
          optId.includes('itemized') ||
          optId.includes('b_col') ||
          payload?.mode === 'itemized' ||
          payload?.source === 'itemized'
        ) {
          effectiveCellCentiDays = activeMarkedSumCentiDays ?? rawReportedCellCentiDays;
        } else if (
          optId === 'cell' ||
          optId.includes('cell') ||
          optId.includes('c_col') ||
          payload?.mode === 'cell' ||
          payload?.source === 'cell'
        ) {
          effectiveCellCentiDays = rawReportedCellCentiDays;
        } else {
          const explicitCenti = extractArbitrationPayloadCentiDays(payload);
          if (explicitCenti !== undefined) {
            effectiveCellCentiDays = explicitCenti;
          }
        }
      }

      const hasActivePhantomHours = cellSpans.length === 0 && rawReportedCellCentiDays > 0;
      let phantomArb = hasActivePhantomHours ? phantomHoursByCell.get(cellKey) : undefined;
      if (!phantomArb && hasActivePhantomHours) {
        const genPhantomId = `arb-phantom-m${pad2Month(month)}-cat${catId}`;
        const recommendedOptionId = 'keep_in_category';
        const effectiveOptionId =
          (selectedOptions && genPhantomId in selectedOptions
            ? selectedOptions[genPhantomId]
            : undefined) ?? recommendedOptionId;
        const cellFmt = formatCentiDays(rawReportedCellCentiDays);
        const cellRef = `B${2 + catId}`;

        const synthPhantomItem: ArbitrationItem = {
          id: genPhantomId,
          kind: 'PHANTOM_HOURS_CONFIRM',
          title: `${month}月「${catDef.name}」无文本账面工时确认（${cellFmt} 天）`,
          summary: `${month}月 ${cellRef} 未填写具体工作条目文本，但 C 列记录了 ${cellFmt} 天工时。默认保留计入该类别调整工时以与原月报账面总和对齐，且不伪造正文项目。`,
          confidence: 0.9,
          month,
          categoryId: catId,
          evidenceSpans: [],
          evidenceQuotes: [`[${month}月 ${cellRef}] B列空白无条目文本，C列填报 ${cellFmt} 天`],
          options: [
            {
              optionId: 'keep_in_category',
              label: `保留计入「${catDef.name}」类别总工时（${cellFmt} 天，推荐）`,
              description: '作为类别内非项目工时计入总账，确保与原 Excel 合计一致且不在正文编造条目',
              payload: {
                action: 'keep_in_category',
                keep: true,
                centiDays: rawReportedCellCentiDays,
                days: centiDaysToDays(rawReportedCellCentiDays),
                resolvedDays: centiDaysToDays(rawReportedCellCentiDays),
                month,
                categoryId: catId,
              },
            },
            {
              optionId: 'zero_out',
              label: '置零剔除该笔无文本工时（0 天）',
              description: '不计入该类别与全年核定总工时',
              payload: {
                action: 'zero_out',
                keep: false,
                centiDays: 0,
                days: 0,
                resolvedDays: 0,
                month,
                categoryId: catId,
              },
            },
          ],
          recommendedOptionId,
          selectedOptionId: effectiveOptionId,
        };
        outputArbitrations.push(synthPhantomItem);
        phantomArb = {
          item: synthPhantomItem,
          effectiveOptionId,
          chosenOption: synthPhantomItem.options.find((o) => o.optionId === effectiveOptionId),
        };
        phantomHoursByCell.set(cellKey, phantomArb);
      } else if (phantomArb) {
        outputArbitrations.push(phantomArb.item);
      }

      if (phantomArb && cellSpans.length === 0) {
        const optId = phantomArb.effectiveOptionId.toLowerCase();
        const payload = phantomArb.chosenOption?.payload;
        if (
          payload?.keep === false ||
          payload?.action === 'zero_out' ||
          optId === 'zero' ||
          optId.includes('zero') ||
          optId.includes('discard') ||
          optId.includes('drop') ||
          optId.includes('clear')
        ) {
          effectiveCellCentiDays = 0;
        } else if (
          payload?.keep === true ||
          payload?.action === 'keep_in_category' ||
          optId === 'keep' ||
          optId.includes('keep') ||
          optId.includes('retain')
        ) {
          effectiveCellCentiDays = rawReportedCellCentiDays;
        } else {
          const explicitCenti = extractArbitrationPayloadCentiDays(payload);
          if (explicitCenti !== undefined) {
            effectiveCellCentiDays = explicitCenti;
          }
        }
      }

      const { allocationsBySpanId: cellAllocs, cellNonProjectAdjustmentCentiDays } =
        allocateIntraCellWorkdaysCenti(effectiveCellCentiDays, cellSpans);

      for (const [spanId, alloc] of cellAllocs.entries()) {
        allocatedCentiDaysBySpanId[spanId] = alloc;
      }
      cellAdjustmentsByCellKey[cellKey] = cellNonProjectAdjustmentCentiDays;
      categories[catId].nonProjectAdjustmentCentiDays =
        (categories[catId].nonProjectAdjustmentCentiDays ?? 0) + cellNonProjectAdjustmentCentiDays;
    }
  }

  // Step 5: 构建每个 CanonicalProject（生命周期轨迹、回退检测、指标分流、跨类归口）
  const existingPhaseRegArbByProject = new Map<string, ResolvedArbitration>();
  for (const arb of resolvedArbs) {
    if (arb.item.kind === 'PHASE_REGRESSION' && arb.item.projectId) {
      existingPhaseRegArbByProject.set(arb.item.projectId, arb);
    }
  }

  for (const cluster of activeClusters) {
    const sortedSpans = [...cluster.actualSpans].sort(
      (a, b) => a.month - b.month || a.itemIndex - b.itemIndex || a.spanId.localeCompare(b.spanId),
    );

    const spansByMonth = new Map<number, RawWorkItem[]>();
    for (const span of sortedSpans) {
      const list = spansByMonth.get(span.month) ?? [];
      list.push(span);
      spansByMonth.set(span.month, list);
    }

    const activeMonths = Array.from(spansByMonth.keys()).sort((a, b) => a - b);
    const monthlyMatrix: Record<number, MonthlyProjectCell> = {};
    for (let m = 1; m <= 12; m++) {
      monthlyMatrix[m] = {
        month: m,
        active: false,
        allocatedDays: 0,
        allocatedCentiDays: 0,
        summaryText: '',
        sourceSpanIds: [],
      };
    }

    const rawTrajectory: Array<{ month: number; phase: ProjectPhase }> = [];
    let projectTotalCentiDays = 0;

    for (const month of activeMonths) {
      const mSpans = spansByMonth.get(month)!;
      let monthPhase: ProjectPhase = inferProjectPhase(mSpans[0].cleanedText || mSpans[0].rawText);
      for (let i = 1; i < mSpans.length; i++) {
        const candidatePhase = inferProjectPhase(mSpans[i].cleanedText || mSpans[i].rawText);
        if (PROJECT_PHASE_ORDER[candidatePhase] > PROJECT_PHASE_ORDER[monthPhase]) {
          monthPhase = candidatePhase;
        }
      }

      const monthCentiDays = mSpans.reduce(
        (acc, s) => acc + (allocatedCentiDaysBySpanId[s.spanId] ?? 0),
        0,
      );
      projectTotalCentiDays += monthCentiDays;

      const summaryText = mSpans
        .map((s) => (s.cleanedText || s.rawText).trim())
        .filter(Boolean)
        .join('；');

      const originalCategoryBySpanId: Record<string, ITEICategoryId> = {};
      for (const s of mSpans) {
        originalCategoryBySpanId[s.spanId] = s.categoryId;
      }
      const originalCategoryIds = Array.from(
        new Set(mSpans.map((s) => s.categoryId)),
      ).sort((a, b) => a - b) as ITEICategoryId[];

      monthlyMatrix[month] = {
        month,
        active: true,
        phase: monthPhase,
        allocatedDays: centiDaysToDays(monthCentiDays),
        allocatedCentiDays: monthCentiDays,
        summaryText,
        sourceSpanIds: mSpans.map((s) => s.spanId),
        ...(originalCategoryIds.length === 1
          ? { originalCategoryId: originalCategoryIds[0] }
          : {}),
        originalCategoryIds,
        originalCategoryBySpanId,
      };

      rawTrajectory.push({ month, phase: monthPhase });
    }

    // 检测阶段回退（后续月份相较此前历史最高阶段下降 >= 2 个等级）
    let hasPhaseRegression = false;
    let peakEntry = rawTrajectory[0];
    let regressionPair: {
      peak: { month: number; phase: ProjectPhase };
      regressed: { month: number; phase: ProjectPhase };
    } | null = null;

    for (let i = 1; i < rawTrajectory.length; i++) {
      const curr = rawTrajectory[i];
      const peakOrder = PROJECT_PHASE_ORDER[peakEntry.phase];
      const currOrder = PROJECT_PHASE_ORDER[curr.phase];
      if (peakOrder - currOrder >= 2) {
        hasPhaseRegression = true;
        if (!regressionPair) {
          regressionPair = { peak: peakEntry, regressed: curr };
        }
      }
      if (currOrder > peakOrder) {
        peakEntry = curr;
      }
    }

    const genArbId = `arb_phase_regression_${cluster.projectId}`;
    const existingRegArb = existingPhaseRegArbByProject.get(cluster.projectId);
    const selectedRegOpt =
      selectedOptions?.[existingRegArb?.item.id ?? genArbId] ?? existingRegArb?.effectiveOptionId;

    let finalTrajectory = rawTrajectory;
    if (hasPhaseRegression && regressionPair) {
      if (selectedRegOpt === 'monotonic_clamp') {
        let runningMaxPhase = rawTrajectory[0].phase;
        finalTrajectory = rawTrajectory.map((entry) => {
          if (PROJECT_PHASE_ORDER[entry.phase] < PROJECT_PHASE_ORDER[runningMaxPhase]) {
            monthlyMatrix[entry.month].phase = runningMaxPhase;
            return { month: entry.month, phase: runningMaxPhase };
          }
          runningMaxPhase = entry.phase;
          return entry;
        });
        hasPhaseRegression = false;
      }

      if (!existingRegArb) {
        const peakSpans = spansByMonth.get(regressionPair.peak.month) ?? [];
        const regSpans = spansByMonth.get(regressionPair.regressed.month) ?? [];
        const evidenceSpans = [...peakSpans, ...regSpans].map((s) => s.spanId);
        const evidenceQuotes = [
          ...peakSpans.map((s) => `[${s.month}月 ${s.cellRef}] ${s.cleanedText || s.rawText}`),
          ...regSpans.map((s) => `[${s.month}月 ${s.cellRef}] ${s.cleanedText || s.rawText}`),
        ];
        const chosenId = selectedRegOpt ?? 'confirm_multi_stage';
        outputArbitrations.push({
          id: genArbId,
          kind: 'PHASE_REGRESSION',
          title: `项目阶段回退确认：${cluster.canonicalName}`,
          summary: `${regressionPair.peak.month}月已处于“${regressionPair.peak.phase}”，${regressionPair.regressed.month}月回退至“${regressionPair.regressed.phase}”（跨度 ≥ 2 个阶段），请确认是否为多期子任务或需单调修正。`,
          confidence: 0.78,
          month: regressionPair.regressed.month,
          categoryId: cluster.primaryCategoryId,
          projectId: cluster.projectId,
          evidenceSpans,
          evidenceQuotes,
          options: [
            {
              optionId: 'confirm_multi_stage',
              label: '确认分期/新子项演进（保留真实轨迹）',
              description: '项目进入二期或开启新子模块调研设计，保留跨阶段演进记录',
              payload: { action: 'keep_trajectory' },
            },
            {
              optionId: 'monotonic_clamp',
              label: '按单调阶段平滑修正',
              description: '将回退月份视为前期最高阶段基础上的持续深化',
              payload: { action: 'monotonic_clamp' },
            },
          ],
          recommendedOptionId: 'confirm_multi_stage',
          selectedOptionId: chosenId,
        });
      }
    }

    const startPhase: ProjectPhase = finalTrajectory[0]?.phase ?? '调研设计';
    const currentPhase: ProjectPhase = finalTrajectory[finalTrajectory.length - 1]?.phase ?? startPhase;

    // 指标分流提取
    const { latestStateMetrics, accumulatedDeliverables } = extractProjectMetrics(sortedSpans);

    // 早期被覆盖里程碑 & 终态汇总描述
    const lastMonth = activeMonths[activeMonths.length - 1];
    const supersededMilestones = sortedSpans
      .filter((s) => s.month < lastMonth)
      .map((s) => ({
        month: s.month,
        text: (s.cleanedText || s.rawText).trim(),
        sourceSpanId: s.spanId,
      }));

    const latestMonthSummary = monthlyMatrix[lastMonth]?.summaryText ?? '';
    const summaryParts: string[] = [];
    if (latestMonthSummary) {
      summaryParts.push(latestMonthSummary);
    }
    const missingLatestMetrics = latestStateMetrics
      .map((m) => m.valueText)
      .filter((v) => v && !latestMonthSummary.includes(v));
    if (missingLatestMetrics.length > 0) {
      summaryParts.push(`当前最新状态：${missingLatestMetrics.join('、')}`);
    }
    const missingDeliverables = accumulatedDeliverables
      .map((d) => d.valueText)
      .filter((v) => v && !latestMonthSummary.includes(v));
    if (missingDeliverables.length > 0) {
      summaryParts.push(`累计交付成果：${missingDeliverables.join('、')}`);
    }
    const finalMilestoneSummary = summaryParts.join('；');

    const observedCategories = Array.from(
      new Set<ITEICategoryId>([...cluster.observedCategories, ...sortedSpans.map((s) => s.categoryId)]),
    ).sort((a, b) => a - b);

    const canonicalProject: CanonicalProject = {
      projectId: cluster.projectId,
      canonicalName: cluster.canonicalName,
      shortCode: cluster.shortCode,
      aliases: Array.from(new Set([cluster.canonicalName, ...cluster.aliases].filter(Boolean))),
      categoryId: cluster.primaryCategoryId,
      observedCategories,
      parentProjectId: cluster.parentProjectId,
      childProjectIds: [...cluster.childProjectIds],
      activeMonths,
      startPhase,
      currentPhase,
      phaseTrajectory: finalTrajectory,
      hasPhaseRegression,
      totalDays: centiDaysToDays(projectTotalCentiDays),
      totalCentiDays: projectTotalCentiDays,
      monthlyMatrix,
      latestStateMetrics,
      accumulatedDeliverables,
      supersededMilestones,
      finalMilestoneSummary,
      allSourceSpanIds: sortedSpans.map((s) => s.spanId),
    };

    categories[canonicalProject.categoryId].projects.push(canonicalProject);
  }

  // Step 6: 完成各类别排序、核定整数工时闭环、千分比计算与五层独立守恒断言
  let totalAnnualCentiDays = 0;
  const allProjects: CanonicalProject[] = [];

  for (const catDef of ITEI_CATEGORIES) {
    const catLedger = categories[catDef.id];
    catLedger.projects.sort(
      (a, b) =>
        (b.totalCentiDays ?? 0) - (a.totalCentiDays ?? 0) ||
        (a.activeMonths[0] ?? 99) - (b.activeMonths[0] ?? 99) ||
        a.projectId.localeCompare(b.projectId),
    );

    const reportedCenti = catLedger.reportedCentiDaysSum ?? 0;
    const itemizedCenti = catLedger.itemizedCentiDaysSum ?? 0;
    const adjustmentCenti = catLedger.nonProjectAdjustmentCentiDays ?? 0;
    const projectCentiSum = catLedger.projects.reduce((acc, p) => acc + (p.totalCentiDays ?? 0), 0);
    const reconciledCenti = projectCentiSum + adjustmentCenti;

    catLedger.reportedCentiDaysSum = reportedCenti;
    catLedger.reportedDaysSum = centiDaysToDays(reportedCenti);
    catLedger.itemizedCentiDaysSum = itemizedCenti;
    catLedger.itemizedDaysSum = centiDaysToDays(itemizedCenti);
    catLedger.nonProjectAdjustmentCentiDays = adjustmentCenti;
    catLedger.nonProjectDaysAdjustment = centiDaysToDays(adjustmentCenti);
    catLedger.reconciledCentiDays = reconciledCenti;
    catLedger.reconciledDays = centiDaysToDays(reconciledCenti);

    totalAnnualCentiDays += reconciledCenti;
    allProjects.push(...catLedger.projects);
  }

  const categoryReconciledList = ITEI_CATEGORIES.map(
    (c) => categories[c.id].reconciledCentiDays ?? 0,
  );
  const permilleShares = allocatePermilleShares(categoryReconciledList);
  if (permilleShares !== null) {
    ITEI_CATEGORIES.forEach((c, idx) => {
      categories[c.id].sharePermille = permilleShares[idx];
    });
  }

  assertWorkdayConservation({
    reports: bundle.reports,
    discardedSpanIds: activeDiscardedSet,
    arbitrations: disambiguation.arbitrations,
    selectedOptions,
    projects: allProjects,
    categories,
    totalAnnualCentiDays,
    allocatedCentiDaysBySpanId,
    cellAdjustmentsByCellKey,
    entitySpans: activeClusters.map((c) => ({
      entityId: c.projectId,
      spans: c.actualSpans,
    })),
  });

  const ipRecords = bundle.reports.flatMap((r) => r.ipRows);
  const projectSheetRecords = bundle.reports.flatMap((r) => r.projectRows);

  return {
    meta,
    coveredMonths: [...bundle.coveredMonths].sort((a, b) => a - b),
    missingMonths: [...bundle.missingMonths].sort((a, b) => a - b),
    totalAnnualDays: centiDaysToDays(totalAnnualCentiDays),
    totalAnnualCentiDays,
    allocatedCentiDaysBySpanId,
    ...(bundle.sourceSpanIndex ? { sourceSpanIndex: bundle.sourceSpanIndex } : {}),
    categories,
    projects: allProjects,
    arbitrations: outputArbitrations,
    anomalies: [...bundle.allAnomalies],
    ipRecords,
    projectSheetRecords,
  };
}
