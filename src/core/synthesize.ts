import {
  ITEI_CATEGORIES,
  ITEI_CATEGORY_MAP,
  PROJECT_PHASE_ORDER,
  type CanonicalAnnualLedger,
  type CanonicalProject,
  type CategoryLedger,
  type ITEICategoryId,
  type LinterFixRecord,
  type LlmSynthesisPatch,
  type MetricRecord,
  type PriorDocxBaseline,
  type ProvenanceBadge,
  type RevisionSegment,
  type SynthesizedAssessmentDoc,
} from './contract';
import {
  centiDaysToDays,
  formatCentiDays,
  resolveCentiDaysFromNumberOrCenti,
  toCentiDays,
} from './workdays';

// ============================================================================
// 1. 数值与时间区间格式化工具
// ============================================================================

function formatWorkdays(days: number, centiDays?: number): string {
  const resolved = resolveCentiDaysFromNumberOrCenti(
    centiDays,
    Number.isFinite(days) && days >= 0 ? days : 0,
  );
  return formatCentiDays(resolved ?? 0);
}

function formatMonthSpanLabel(months: number[]): string {
  const sorted = Array.from(new Set(months.filter((m) => m >= 1 && m <= 12))).sort(
    (a, b) => a - b,
  );
  if (sorted.length === 0) return '全年';
  if (sorted.length === 1) return `${sorted[0]}月`;

  let isContiguous = true;
  for (let i = 1; i < sorted.length; i += 1) {
    if (sorted[i] !== sorted[i - 1] + 1) {
      isContiguous = false;
      break;
    }
  }

  if (isContiguous) {
    return `${sorted[0]}-${sorted[sorted.length - 1]}月`;
  }
  if (sorted.length <= 3) {
    return `${sorted.join('、')}月`;
  }
  return `${sorted[0]}-${sorted[sorted.length - 1]}月`;
}

function formatCoveredMonthsRange(coveredMonths: number[]): string {
  const sorted = Array.from(
    new Set(coveredMonths.filter((m) => m >= 1 && m <= 12)),
  ).sort((a, b) => a - b);
  if (sorted.length === 0) return '全年';
  if (sorted.length === 12 && sorted[0] === 1 && sorted[11] === 12) {
    return '全年（1—12月）';
  }
  if (sorted.length === 1) {
    return `${sorted[0]}月`;
  }
  let isContiguous = true;
  for (let i = 1; i < sorted.length; i += 1) {
    if (sorted[i] !== sorted[i - 1] + 1) {
      isContiguous = false;
      break;
    }
  }
  if (isContiguous) {
    return `${sorted[0]}—${sorted[sorted.length - 1]}月`;
  }
  return `${sorted.join('、')}月`;
}

function ensureSentencePeriod(text: string): string {
  const trimmed = text.trim();
  if (!trimmed) return '';
  if (/[。！？]$/.test(trimmed)) return trimmed;
  if (/[；;，,、：:]$/.test(trimmed)) {
    return `${trimmed.slice(0, -1)}。`;
  }
  return `${trimmed}。`;
}

// ============================================================================
// 2. 所内正式公文规范化校验器 (Official Document Linter)
// ============================================================================

const EMOJI_SEQUENCE_RE = /(?!→)[\p{Extended_Pictographic}\uFE0F\u200D]+/gu;
const EXCLAMATION_RE = /[!！]+/g;

// 分支1：带前导空格的月报工时尾缀，如 "撰写PPT - 3"、"部署软件 - 2.5 ；"
const SPACED_TRAILING_DAYS_RE =
  /([ \t]+-[ \t]*\d{1,2}(?:\.\d+)?[ \t]*(?:天)?)(?=[ \t]*[；;。]?[ \t]*(?:$|\n))/gm;

// 分支2：紧跟中文字符或中文闭合标点后的无空格工时尾缀，如 "材料-2"、"编制。-3"、"功能；-1"
// 绝不匹配 "YY/T 0310-2025"、"2021-2024"、"WORD-AI"
const CJK_TRAILING_DAYS_RE =
  /(?<=[\u4e00-\u9fff。；;，,）)】》)])(-[ \t]*\d{1,2}(?:\.\d+)?[ \t]*(?:天)?)(?=[ \t]*[；;。]?[ \t]*(?:$|\n))/gm;

/**
 * 所内正式考核表公文用语与标点规范化 Linter：
 * 1. "卡脖子" -> "关键核心技术"（遵循所内正式报告规范用语）
 * 2. 剔除残留的月报尾随工时标记（如 "- 3"、"-2.5"）
 * 3. 移除表情符号与感叹号
 * 4. 归一化误输入的重言标点（"；；" -> "；"、"。。" -> "。"、"，；" -> "；"）及句末分号转句号
 */
export function lintInstitutionalText(text: string): {
  text: string;
  fixes: LinterFixRecord[];
} {
  if (!text || text.trim() === '') {
    return { text: '', fixes: [] };
  }

  const fixes: LinterFixRecord[] = [];
  let current = text;

  const pushFix = (original: string, replacement: string, reason: string) => {
    const exists = fixes.some(
      (f) =>
        f.original === original &&
        f.replacement === replacement &&
        f.reason === reason,
    );
    if (!exists) {
      fixes.push({ original, replacement, reason });
    }
  };

  // 1. 敏感/口语化科研词汇替换："卡脖子" -> "关键核心技术"
  if (current.includes('卡脖子')) {
    current = current.replace(/卡脖子/g, () => {
      pushFix('卡脖子', '关键核心技术', '遵循所内正式报告规范用语');
      return '关键核心技术';
    });
  }

  // 2. 移除非正式 Emoji 表情符号
  current = current.replace(EMOJI_SEQUENCE_RE, (match) => {
    pushFix(match, '', '移除非正式表情符号');
    return '';
  });

  // 3. 移除感叹号
  current = current.replace(EXCLAMATION_RE, (match) => {
    pushFix(match, '', '移除非正式感叹号');
    return '';
  });

  // 4. 剥离月报子项泄露的尾随 "- 3" / "-2.5" 工时后缀
  current = current.replace(SPACED_TRAILING_DAYS_RE, (match) => {
    pushFix(match.trim(), '', '清理月报遗留工时尾缀');
    return '';
  });
  current = current.replace(CJK_TRAILING_DAYS_RE, (match) => {
    pushFix(match.trim(), '', '清理月报遗留工时尾缀');
    return '';
  });

  // 5. 清理中文全角标点前的多余空白（保留换行符）
  current = current.replace(/[ \t]+([，。；：、）】》;])/g, '$1');

  // 6. 归一化连续重复或混排错误标点
  const punctRules: Array<{
    re: RegExp;
    replacement: string;
    sampleOrig: string;
    reason: string;
  }> = [
    { re: /[，,][ \t]*[；;]+/g, replacement: '；', sampleOrig: '，；', reason: '修正混排复数标点' },
    { re: /[；;]+[ \t]*[，,]/g, replacement: '；', sampleOrig: '；，', reason: '修正混排复数标点' },
    { re: /[；;]{2,}/g, replacement: '；', sampleOrig: '；；', reason: '修正连续重复分号' },
    { re: /。{2,}/g, replacement: '。', sampleOrig: '。。', reason: '修正连续重复句号' },
    { re: /[，]{2,}/g, replacement: '，', sampleOrig: '，，', reason: '修正连续重复逗号' },
    { re: /、{2,}/g, replacement: '、', sampleOrig: '、、', reason: '修正连续重复顿号' },
    { re: /[：]{2,}/g, replacement: '：', sampleOrig: '：：', reason: '修正连续重复冒号' },
    { re: /。[ \t]*[；;]+/g, replacement: '。', sampleOrig: '。；', reason: '修正句末冗余分号' },
    { re: /[；;]+[ \t]*。/g, replacement: '。', sampleOrig: '；。', reason: '修正句末冗余分号' },
  ];

  for (const rule of punctRules) {
    current = current.replace(rule.re, (match) => {
      pushFix(match, rule.replacement, rule.reason);
      return rule.replacement;
    });
  }

  // 7. 句末半角/全角分号统一收敛为全角句号
  current = current.replace(/[;；]+[ \t]*$/, (match) => {
    pushFix(match.trim(), '。', '规范句末分号为句号');
    return '。';
  });

  current = current.trim();
  return { text: current, fixes };
}

// ============================================================================
// 3. 溯源徽章、指标拼装与标准书名号处理辅助函数
// ============================================================================

function parseSpanMetadata(
  spanId: string,
  fallbackMonth: number,
  fallbackCategoryId: ITEICategoryId,
): {
  month: number;
  originalCategoryId: ITEICategoryId;
  cellRef: string;
} {
  const monthMatch = spanId.match(/^M(\d{1,2})(?=#|\b)/i);
  const month = monthMatch ? Number(monthMatch[1]) : fallbackMonth;

  const tail = spanId.includes('#') ? spanId.slice(spanId.lastIndexOf('#') + 1) : spanId;

  const catMatch = tail.match(/(?:^|\.)cat([1-8])(?=\.|\b|$)/i) ?? tail.match(/cat([1-8])\b/i);
  const originalCategoryId = catMatch
    ? (Number(catMatch[1]) as ITEICategoryId)
    : fallbackCategoryId;

  const explicitCellMatch = tail.match(/(?:^|\.)([A-C]\d{1,2})(?=\.|\b|$)/);
  if (explicitCellMatch) {
    return { month, originalCategoryId, cellRef: explicitCellMatch[1] };
  }

  const isPlan = /^plan(?:\.|\b|$)/i.test(tail);
  const rowNumber = isPlan ? originalCategoryId + 12 : originalCategoryId + 2;
  return {
    month,
    originalCategoryId,
    cellRef: `B${rowNumber}`,
  };
}

function buildProjectProvenance(project: CanonicalProject): ProvenanceBadge[] {
  const badgesBySpan = new Map<string, ProvenanceBadge>();
  const supersededTextBySpan = new Map<string, string>();
  for (const sm of project.supersededMilestones) {
    if (sm.sourceSpanId && sm.text) {
      supersededTextBySpan.set(sm.sourceSpanId, sm.text.trim());
    }
  }

  const cells = Object.values(project.monthlyMatrix).sort(
    (a, b) => a.month - b.month,
  );

  for (const cell of cells) {
    if (!cell.active && cell.sourceSpanIds.length === 0 && !cell.summaryText) {
      continue;
    }
    const baseCat = cell.originalCategoryId ?? project.categoryId;
    const rawQuote = lintInstitutionalText(cell.summaryText || project.finalMilestoneSummary).text;

    if (cell.sourceSpanIds.length === 0) {
      const syntheticId = `M${String(cell.month).padStart(2, '0')}#actual.cat${baseCat}.i0`;
      const meta = parseSpanMetadata(syntheticId, cell.month, baseCat);
      badgesBySpan.set(syntheticId, {
        spanId: syntheticId,
        month: meta.month,
        cellRef: meta.cellRef,
        originalCategoryId: meta.originalCategoryId,
        quote: rawQuote,
      });
      continue;
    }

    const splitClauses = cell.summaryText
      .split(/\n+/)
      .map((s) => s.trim())
      .filter(Boolean);

    cell.sourceSpanIds.forEach((spanId, idx) => {
      const meta = parseSpanMetadata(spanId, cell.month, baseCat);
      const specificQuote =
        supersededTextBySpan.get(spanId) ??
        (splitClauses.length === cell.sourceSpanIds.length
          ? splitClauses[idx]
          : cell.summaryText) ??
        project.finalMilestoneSummary;
      badgesBySpan.set(spanId, {
        spanId,
        month: meta.month,
        cellRef: meta.cellRef,
        originalCategoryId: meta.originalCategoryId,
        quote: lintInstitutionalText(specificQuote).text,
      });
    });
  }

  for (const spanId of project.allSourceSpanIds) {
    if (!badgesBySpan.has(spanId)) {
      const fallbackMonth = project.activeMonths[0] ?? 1;
      const meta = parseSpanMetadata(spanId, fallbackMonth, project.categoryId);
      const cellQuote = project.monthlyMatrix[meta.month]?.summaryText;
      const quote =
        supersededTextBySpan.get(spanId) ??
        cellQuote ??
        project.finalMilestoneSummary;
      badgesBySpan.set(spanId, {
        spanId,
        month: meta.month,
        cellRef: meta.cellRef,
        originalCategoryId: meta.originalCategoryId,
        quote: lintInstitutionalText(quote).text,
      });
    }
  }

  return Array.from(badgesBySpan.values()).sort(
    (a, b) => a.month - b.month || a.spanId.localeCompare(b.spanId),
  );
}

function stripRedundantLeadingName(
  text: string,
  project: CanonicalProject,
): string {
  let out = text.trim();
  const candidates = [
    project.canonicalName,
    project.shortCode,
    ...project.aliases,
  ].filter((x): x is string => Boolean(x && x.trim()));

  for (const name of candidates) {
    const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const prefixRe = new RegExp(`^(?:【${escaped}】|\\[${escaped}\\]|${escaped})[：:，,\\s]+`);
    if (prefixRe.test(out)) {
      out = out.replace(prefixRe, '').trim();
      break;
    }
  }
  return out;
}

function collectMissingMetricPhrases(
  baseText: string,
  metrics: MetricRecord[],
): string[] {
  const extras: string[] = [];
  for (const m of metrics) {
    const val = m.valueText.trim();
    if (!val) continue;
    // 若核心数字或文本尚未出现在主叙述中，则补充量化指标
    if (baseText.includes(val)) continue;
    if (
      m.numericValue !== undefined &&
      m.unit &&
      baseText.includes(`${m.numericValue}${m.unit}`)
    ) {
      continue;
    }
    extras.push(val);
  }
  return extras;
}

function extractCoreStandardTitle(rawName: string): string | null {
  const trimmed = rawName.trim();
  if (!trimmed) return null;
  const existingMatch = trimmed.match(/《([^》]+)》/);
  if (existingMatch) return existingMatch[1];

  // 纯软件/工具/进度管理且不含标准文本特征词时不强套书名号
  const isPureTool =
    /(?:软件开发|软件|工具|平台|系统|功能|管理进度|甘特图)$/.test(trimmed) &&
    !/(?:技术要求|管理要求|规范|导则|通则|试验方法|白皮书)/.test(trimmed);
  if (isPureTool) return null;

  const stripped = trimmed
    .replace(
      /(?:标准草案撰写|标准草案研制|标准草案修改|标准草案|国家标准|行业标准|团体标准|标准答辩.*|标准研制)$/,
      '',
    )
    .trim();

  return stripped.length >= 2 ? stripped : trimmed;
}

function ensureCat7Guillemets(
  project: CanonicalProject,
  bodyText: string,
): { titlePrefix: string; bodyText: string } {
  const hasGuillemetsInBody = /《[^》]+》/.test(bodyText);
  const hasGuillemetsInName = /《[^》]+》/.test(project.canonicalName);

  if (hasGuillemetsInBody) {
    return { titlePrefix: '', bodyText };
  }

  if (hasGuillemetsInName) {
    return { titlePrefix: `${project.canonicalName}：`, bodyText };
  }

  const coreTitle = extractCoreStandardTitle(project.canonicalName);
  if (!coreTitle) {
    return { titlePrefix: `${project.canonicalName}：`, bodyText };
  }

  if (bodyText.includes(coreTitle)) {
    return {
      titlePrefix: '',
      bodyText: bodyText.replace(coreTitle, `《${coreTitle}》`),
    };
  }

  return {
    titlePrefix: `《${coreTitle}》：`,
    bodyText,
  };
}

// ============================================================================
// 4. 项目级修订红线段 (RevisionSegment) 生成器
// ============================================================================

function buildPhaseBadge(project: CanonicalProject): string {
  const sortedMonths = [...project.activeMonths].sort((a, b) => a - b);
  if (sortedMonths.length === 0) {
    return `${project.currentPhase}(全年)`;
  }
  const firstM = sortedMonths[0];
  const lastM = sortedMonths[sortedMonths.length - 1];
  if (sortedMonths.length === 1) {
    return `${project.currentPhase}(${firstM}月)`;
  }
  if (project.startPhase !== project.currentPhase) {
    return `${project.startPhase}(${firstM}月) → ${project.currentPhase}(${lastM}月)`;
  }
  return `${project.currentPhase}(${firstM}—${lastM}月)`;
}

function buildDeletedEarlyText(project: CanonicalProject): string | undefined {
  const sortedMonths = [...project.activeMonths].sort((a, b) => a - b);
  if (sortedMonths.length <= 1 && project.supersededMilestones.length === 0) {
    return undefined;
  }

  const hasPhaseEvolution =
    PROJECT_PHASE_ORDER[project.currentPhase] >
      PROJECT_PHASE_ORDER[project.startPhase] ||
    project.startPhase !== project.currentPhase;
  const hasSupersededMetrics = project.latestStateMetrics.some(
    (m) => (m.supersededHistory?.length ?? 0) > 0,
  );
  const hasAliasEvolution = new Set(project.aliases.map((a) => a.trim()).filter(Boolean)).size > 1;

  if (
    project.supersededMilestones.length === 0 &&
    !hasPhaseEvolution &&
    !hasSupersededMetrics &&
    !hasAliasEvolution
  ) {
    return undefined;
  }

  const lastMonth = sortedMonths[sortedMonths.length - 1];
  const earlyMilestones = project.supersededMilestones
    .filter((m) => m.month < lastMonth || project.supersededMilestones.length === 1)
    .sort((a, b) => a.month - b.month);

  let earlyMonths: number[];
  let earlySummaryParts: string[] = [];

  if (earlyMilestones.length > 0) {
    earlyMonths = earlyMilestones.map((m) => m.month);
    earlySummaryParts = earlyMilestones
      .slice(0, 2)
      .map((m) => lintInstitutionalText(m.text).text.replace(/。$/, ''));
  } else {
    earlyMonths = sortedMonths.slice(0, Math.max(1, sortedMonths.length - 1));
    for (const m of earlyMonths.slice(0, 2)) {
      const cellText = project.monthlyMatrix[m]?.summaryText;
      if (cellText) {
        earlySummaryParts.push(
          lintInstitutionalText(cellText).text.replace(/。$/, ''),
        );
      }
    }
  }

  // 若存在被覆盖早期指标历史（如 227项指标）且尚未出现在早期摘要中，补充展示以便对照
  for (const metric of project.latestStateMetrics) {
    for (const hist of metric.supersededHistory ?? []) {
      const hText = hist.valueText.trim();
      if (hText && !earlySummaryParts.some((p) => p.includes(hText))) {
        earlySummaryParts.push(hText);
      }
    }
  }

  const joinedCore = earlySummaryParts.filter(Boolean).join('；');
  if (!joinedCore) return undefined;

  const conciseCore =
    joinedCore.length > 100 ? `${joinedCore.slice(0, 96).replace(/[，、；：]$/, '')}等` : joinedCore;

  return `早期阶段（${formatMonthSpanLabel(earlyMonths)}）：${conciseCore}`;
}

function buildRawConcatFallbackText(project: CanonicalProject): string {
  const cells = Object.values(project.monthlyMatrix)
    .filter((c) => c.active && c.summaryText.trim() !== '')
    .sort((a, b) => a.month - b.month);

  if (cells.length === 0) {
    return ensureSentencePeriod(
      lintInstitutionalText(project.finalMilestoneSummary).text,
    );
  }

  const parts = cells.map((c) => {
    const cleaned = lintInstitutionalText(c.summaryText).text.replace(/[。；;]+$/, '');
    return `${c.month}月：${cleaned}`;
  });

  return ensureSentencePeriod(parts.join('；'));
}

function buildSynthesizedProjectProse(project: CanonicalProject): {
  titlePrefix: string;
  insertedFinalText: string;
  conciseFinalText: string;
} {
  const rawBase =
    project.finalMilestoneSummary.trim() ||
    Object.values(project.monthlyMatrix)
      .sort((a, b) => b.month - a.month)[0]
      ?.summaryText.trim() ||
    `完成${project.canonicalName}年度既定工作任务`;

  const strippedBase = stripRedundantLeadingName(rawBase, project);
  const cleanBase = lintInstitutionalText(strippedBase).text.replace(/[。；;]+$/, '');

  const missingMetrics = collectMissingMetricPhrases(cleanBase, [
    ...project.latestStateMetrics,
    ...project.accumulatedDeliverables,
  ]);
  const metricSuffix =
    missingMetrics.length > 0 ? `，${missingMetrics.join('，')}` : '';

  const firstClause = cleanBase.split(/[；。]/)[0]?.trim() || cleanBase;
  const topMetric = missingMetrics[0] ? `（${missingMetrics[0]}）` : '';

  switch (project.categoryId) {
    case 1:
    case 2: {
      // 纵向项目执行/申报：【简称】 + "，完成...。"
      const label = (project.shortCode || project.canonicalName).trim();
      const titlePrefix = `【${label}】`;
      let body = `${cleanBase}${metricSuffix}`;
      if (!/(?:完成|推进|开展|提交|形成|取得|配合)/.test(body)) {
        body = `完成${body}`;
      } else if (!body.includes('完成') && project.categoryId === 1) {
        body = `${body}，完成年度阶段任务`;
      }
      const insertedFinalText = `，${ensureSentencePeriod(body).replace(/^，+/, '')}`;

      let conciseBody = `${firstClause}${topMetric}`;
      if (!conciseBody.includes('完成') && project.categoryId === 1) {
        conciseBody = `${conciseBody}，完成年度节点任务`;
      }
      let conciseFinalText = `，${ensureSentencePeriod(conciseBody).replace(/^，+/, '')}`;
      if (conciseFinalText.length > insertedFinalText.length) {
        conciseFinalText = insertedFinalText;
      }
      return { titlePrefix, insertedFinalText, conciseFinalText };
    }

    case 3:
    case 4: {
      // 横向项目执行/策划：[项目全称]： + 闭环交付表述
      const titlePrefix = `[${project.canonicalName.trim()}]：`;
      let body = `${cleanBase}${metricSuffix}`;
      if (
        project.categoryId === 3 &&
        !/(?:交付|闭环|验收|结题|完成)/.test(body)
      ) {
        body = `${body}，按合同要求完成交付闭环`;
      } else if (
        project.categoryId === 3 &&
        !/(?:交付|闭环)/.test(body)
      ) {
        body = `${body}，形成合同履约交付闭环`;
      }
      const insertedFinalText = ensureSentencePeriod(body);
      let conciseFinalText = ensureSentencePeriod(`${firstClause}${topMetric}`);
      if (conciseFinalText.length > insertedFinalText.length) {
        conciseFinalText = insertedFinalText;
      }
      return { titlePrefix, insertedFinalText, conciseFinalText };
    }

    case 7: {
      // 标准化工作：确保标准/白皮书名称包裹在《...》中
      const bodyWithMetrics = `${cleanBase}${metricSuffix}`;
      const wrapped = ensureCat7Guillemets(project, bodyWithMetrics);
      const insertedFinalText = ensureSentencePeriod(wrapped.bodyText);
      const conciseWrapped = ensureCat7Guillemets(
        project,
        `${firstClause}${topMetric}`,
      );
      let conciseFinalText = ensureSentencePeriod(conciseWrapped.bodyText);
      if (conciseFinalText.length > insertedFinalText.length) {
        conciseFinalText = insertedFinalText;
      }
      return {
        titlePrefix: wrapped.titlePrefix,
        insertedFinalText,
        conciseFinalText,
      };
    }

    case 5:
    case 6:
    case 8:
    default: {
      const body = `${cleanBase}${metricSuffix}`;
      const normName = project.canonicalName.trim().replace(/[。；;，,：:\s]/g, '');
      const normBody = body.trim().replace(/[。；;，,：:\s]/g, '');
      const isEcho = normName.length > 0 && normBody === normName;
      const titlePrefix = isEcho ? '' : `${project.canonicalName.trim()}：`;
      const effectiveBody =
        isEcho && !/^(?:完成|开展|推进|编制|整理|撰写|支撑|开发|合并)/.test(body.trim())
          ? `完成${body.trim()}`
          : body;
      const insertedFinalText = ensureSentencePeriod(effectiveBody);
      let conciseFinalText = ensureSentencePeriod(
        isEcho ? effectiveBody : `${firstClause}${topMetric}`,
      );
      if (conciseFinalText.length > insertedFinalText.length) {
        conciseFinalText = insertedFinalText;
      }
      return { titlePrefix, insertedFinalText, conciseFinalText };
    }
  }
}

function buildProjectRationale(
  project: CanonicalProject,
  allProjectsById: Map<string, CanonicalProject>,
  hasRedline: boolean,
  llmRationale?: string,
): string {
  const parts: string[] = [];

  if (llmRationale && llmRationale.trim()) {
    parts.push(llmRationale.trim().replace(/。$/, ''));
  }

  const otherAliases = Array.from(
    new Set(
      project.aliases
        .map((a) => a.trim())
        .filter((a) => a && a !== project.canonicalName),
    ),
  );
  if (otherAliases.length > 0) {
    parts.push(
      `跨月项目归并：将曾用名“${otherAliases.join('”、“')}”统一归并至终态名称“${project.canonicalName}”`,
    );
  }

  if (project.observedCategories.length > 1) {
    const catNames = Array.from(new Set(project.observedCategories)).map(
      (cid) => ITEI_CATEGORY_MAP[cid].name,
    );
    parts.push(
      `跨类别归口：曾跨${catNames.join('、')}填报，统一归口至${ITEI_CATEGORY_MAP[project.categoryId].fullLabel}`,
    );
  }

  if (project.parentProjectId) {
    const parent = allProjectsById.get(project.parentProjectId);
    const parentLabel = parent?.canonicalName ?? project.parentProjectId;
    parts.push(
      `由早期原型项目“${parentLabel}”拆分独立推进`,
    );
  }

  if (project.childProjectIds.length > 0) {
    const childLabels = project.childProjectIds.map(
      (cid) => allProjectsById.get(cid)?.canonicalName ?? cid,
    );
    parts.push(
      `拆分衍生：后续拆分衍生出“${childLabels.join('”、“')}”等专项子任务`,
    );
  }

  const sortedMonths = [...project.activeMonths].sort((a, b) => a - b);
  if (hasRedline && sortedMonths.length > 1) {
    const firstM = sortedMonths[0];
    const lastM = sortedMonths[sortedMonths.length - 1];
    parts.push(
      `阶段演进覆盖：由${firstM}月「${project.startPhase}」推进至${lastM}月「${project.currentPhase}」，以终态成果覆盖早期过程记录（累计核定${formatWorkdays(project.totalDays)}天）`,
    );
  } else if (parts.length === 0) {
    const monthDesc =
      sortedMonths.length > 0 ? formatMonthSpanLabel(sortedMonths) : '全年';
    parts.push(
      `归集${monthDesc}工作记录（核定${formatWorkdays(project.totalDays)}天），规范化转换为所内正式述职表述`,
    );
  }

  return ensureSentencePeriod(parts.join('；'));
}

// ============================================================================
// 5. 各章节合成子模块
// ============================================================================

function synthesizeGoalsOverview(
  ledgerCore: Omit<CanonicalAnnualLedger, 'document'>,
  department: string,
  priorBaseline?: PriorDocxBaseline | null,
): string {
  const cats = ledgerCore.categories;
  const clauses: string[] = [];

  // 一是：纵向/横向科研攻关与项目交付
  if (cats[1].reconciledDays > 0 || cats[2].reconciledDays > 0) {
    const extraHoriz =
      cats[3].reconciledDays > 0 ? '，兼顾横向技术咨询与研制合同按期履约' : '';
    clauses.push(
      `一是保障纵向科研课题关键节点推进、专家论证与阶段成果高质量交付${extraHoriz}`,
    );
  } else if (cats[3].reconciledDays > 0 || cats[4].reconciledDays > 0) {
    clauses.push('一是推进横向技术研发与咨询服务合同高质量履约交付');
  } else {
    clauses.push('一是围绕中心重点科研方向推进关键技术研究与任务攻关');
  }

  // 二是：政府支撑与标准研制
  if (cats[5].reconciledDays > 0 && cats[7].reconciledDays > 0) {
    clauses.push(
      '二是以高质量调研报告、政策支撑材料与技术标准研制支撑上级部门及所内重点任务',
    );
  } else if (cats[5].reconciledDays > 0) {
    clauses.push(
      '二是以高质量行业研究报告与专项支撑材料服务上级主管部门及所内重点工作',
    );
  } else if (cats[7].reconciledDays > 0) {
    clauses.push(
      '二是扎实推进国家标准、团体标准及行业白皮书研制与配套支撑工作',
    );
  } else {
    clauses.push('二是以规范化技术材料与专题研究成果支撑所内重点业务布局');
  }

  // 三是：平台建设与数字化工具链
  if (cats[6].reconciledDays > 0) {
    clauses.push(
      '三是以产业数据平台、专业评价软件与数字化科研工具链建设提升团队科研与情报工作的效率、质量与可复用性',
    );
  } else {
    clauses.push(
      '三是持续完善科研方法沉淀、跨项目协同保障与成果转化支撑体系',
    );
  }

  // 若提供了上年度基线，参考其主线焦点定位但严格适配本年度年份
  let focusPhrase = '聚焦“科研攻关、行业支撑与平台工具链能力建设”开展工作';
  if (priorBaseline?.annualGoalsOverview) {
    const focusMatch = priorBaseline.annualGoalsOverview.match(/聚焦“([^”]+)”/);
    if (focusMatch) {
      focusPhrase = `聚焦“${focusMatch[1]}”开展${ledgerCore.meta.year}年度工作`;
    }
  }

  return `围绕${department}年度主责方向，${focusPhrase}：${clauses.join('；')}。`;
}

function synthesizeCategoryGoals(
  ledgerCore: Omit<CanonicalAnnualLedger, 'document'>,
): Record<ITEICategoryId, string> {
  const result = {} as Record<ITEICategoryId, string>;
  const overrides = ledgerCore.meta.categoryGoalsOverride;
  const year = ledgerCore.meta.year;

  for (const def of ITEI_CATEGORIES) {
    const cid = def.id;

    // （8）其他 在《仪综所考核表》年初工作目标中固定留空
    if (!def.includedInAnnualGoals) {
      result[cid] = '';
      continue;
    }

    const userOverride = overrides?.[cid];
    if (userOverride !== undefined && userOverride.trim() !== '') {
      result[cid] = userOverride.trim();
      continue;
    }

    const catLedger = ledgerCore.categories[cid];
    // 0 天空类别严格置空字符串 ""，绝不输出 "无"（对齐所内标准年度考核表）
    if (!catLedger || catLedger.reconciledDays <= 0) {
      result[cid] = '';
      continue;
    }

    const projs = catLedger.projects;
    const topNames = projs
      .slice(0, 4)
      .map((p) => p.shortCode || p.canonicalName)
      .join('、');

    switch (cid) {
      case 1: {
        if (projs.length === 0) {
          result[1] = `按计划推进纵向科研课题${year}年度研究与阶段节点交付工作。`;
        } else {
          const lines = projs.map((p) => {
            const label = p.shortCode || p.canonicalName;
            const summary = stripRedundantLeadingName(
              p.finalMilestoneSummary,
              p,
            );
            const firstGoal = summary.split(/[；。]/)[0]?.trim() || '完成年度研究任务';
            return `【${label}】${ensureSentencePeriod(firstGoal)}`;
          });
          result[1] = `完成${projs.length}项课题任务的${year}年度研究工作，其中包括：\n${lines.join('\n')}`;
        }
        break;
      }
      case 2:
        result[2] = topNames
          ? `围绕中心重点方向推进${topNames}等纵向课题指南论证与申报材料编制工作。`
          : '围绕中心重点科研方向开展纵向项目指南跟踪与申报论证工作。';
        break;
      case 3:
        result[3] = topNames
          ? `按期高质量完成${projs.slice(0, 3).map((p) => `《${p.canonicalName.replace(/[《》]/g, '')}》`).join('、')}等横向合同研究与报告交付。`
          : '按合同要求推进横向技术服务与咨询报告按期交付。';
        break;
      case 4:
        result[4] = topNames
          ? `围绕行业技术需求推进${topNames}等横向项目需求对接、方案策划与合同论证。`
          : '开展横向技术咨询与测评服务需求对接及方案策划工作。';
        break;
      case 5:
        result[5] = topNames
          ? `支撑${topNames}等上级主管部门与所内重点专项调研及政策材料编制工作。`
          : '支撑上级主管部门与所内重点专项调研材料及行业分析报告编制工作。';
        break;
      case 6:
        result[6] = topNames
          ? `推进${topNames}等数字化科研平台工具研发迭代与公共服务平台安全运维工作。`
          : '推进科研数字化工具链系统开发迭代与实验室公共服务平台安全运维工作。';
        break;
      case 7: {
        const stdLabels = projs.slice(0, 3).map((p) => {
          const core = extractCoreStandardTitle(p.canonicalName);
          return core ? `《${core}》` : p.canonicalName;
        });
        result[7] =
          stdLabels.length > 0
            ? `承担${stdLabels.join('、')}等标准草案研制、答辩支撑及配套工具完善工作。`
            : '承担国家及行业标准草案撰写、技术审查支撑与材料完善工作。';
        break;
      }
      default:
        result[cid] = '';
    }
  }

  return result;
}

function synthesizeReportOverviewIntro(
  ledgerCore: Omit<CanonicalAnnualLedger, 'document'>,
): string {
  const cats = ledgerCore.categories;
  const activeThemes: string[] = [];
  if (cats[1].reconciledDays > 0 || cats[2].reconciledDays > 0) {
    activeThemes.push('纵向科研项目攻关');
  }
  if (cats[3].reconciledDays > 0 || cats[4].reconciledDays > 0) {
    activeThemes.push('横向技术咨询交付');
  }
  if (cats[5].reconciledDays > 0) {
    activeThemes.push('行业政策与专项材料支撑');
  }
  if (cats[6].reconciledDays > 0) {
    activeThemes.push('数字化平台与工具链建设');
  }
  if (cats[7].reconciledDays > 0) {
    activeThemes.push('技术标准研制');
  }
  if (activeThemes.length === 0) {
    activeThemes.push('部门重点科研与综合业务支撑');
  }

  const mainline = activeThemes.slice(0, 4).join('、');
  const rangeLabel = formatCoveredMonthsRange(ledgerCore.coveredMonths);
  const daysStr = formatWorkdays(ledgerCore.totalAnnualDays);

  return `${ledgerCore.meta.year}年，围绕${mainline}主线并行推进年度工作，${rangeLabel}累计工作量 ${daysStr} 天。`;
}

function synthesizeReportOverviewPillars(
  ledgerCore: Omit<CanonicalAnnualLedger, 'document'>,
): string {
  const cats = ledgerCore.categories;
  const pillars: string[] = [];

  const summarizeProjs = (projs: CanonicalProject[], limit = 3): string =>
    projs
      .slice(0, limit)
      .map((p) => p.shortCode || p.canonicalName)
      .join('、');

  if (cats[1].reconciledDays > 0 || cats[2].reconciledDays > 0) {
    const pList = [...cats[1].projects, ...cats[2].projects];
    const detail = pList.length > 0 ? `（${summarizeProjs(pList, 4)}）` : '';
    pillars.push(`纵向科研任务的持续推进与阶段性节点交付${detail}`);
  }

  if (cats[3].reconciledDays > 0 || cats[4].reconciledDays > 0) {
    const pList = [...cats[3].projects, ...cats[4].projects];
    const detail = pList.length > 0 ? `（${summarizeProjs(pList, 3)}）` : '';
    pillars.push(`横向技术咨询与研究报告按期履约交付${detail}`);
  }

  if (cats[5].reconciledDays > 0) {
    const detail =
      cats[5].projects.length > 0
        ? `（${summarizeProjs(cats[5].projects, 3)}）`
        : '';
    pillars.push(`完成上级部门与所内行业调研及专项支撑材料编制${detail}`);
  }

  if (cats[6].reconciledDays > 0) {
    const detail =
      cats[6].projects.length > 0
        ? `（${summarizeProjs(cats[6].projects, 5)}等）`
        : '';
    pillars.push(`推进产业数据底座、专业评价软件研发迭代与平台安全运维${detail}`);
  }

  if (cats[7].reconciledDays > 0) {
    const detail =
      cats[7].projects.length > 0
        ? `（${summarizeProjs(cats[7].projects, 3)}）`
        : '';
    pillars.push(`开展技术标准草案研制、答辩支撑与标准化辅助工具开发${detail}`);
  }

  if (pillars.length === 0 && cats[8].reconciledDays > 0) {
    pillars.push('完成部门日常科研管理、总结归档及领导交办的各项支撑任务');
  }

  if (pillars.length === 0) {
    return '全年重点完成：按计划开展部门各项科研与业务支撑工作。';
  }

  const numbered = pillars.map((text, idx) => `${idx + 1}）${text}`).join('；');
  return `全年重点完成：${numbered}。`;
}

function selectFlagshipSupportProjects(
  ledgerCore: Omit<CanonicalAnnualLedger, 'document'>,
): CanonicalProject[] {
  const primarySupport = [
    ...ledgerCore.categories[5].projects,
    ...ledgerCore.categories[7].projects,
  ].sort((a, b) => b.totalDays - a.totalDays);
  if (primarySupport.length >= 2) {
    return primarySupport.slice(0, 3);
  }
  const fallback = [
    ...primarySupport,
    ...ledgerCore.categories[1].projects.filter(
      (p) => !primarySupport.some((s) => s.projectId === p.projectId),
    ),
  ];
  return fallback.slice(0, 3);
}

function synthesizeFlagshipSupport(
  ledgerCore: Omit<CanonicalAnnualLedger, 'document'>,
): string {
  const candidates = selectFlagshipSupportProjects(ledgerCore);

  if (candidates.length === 0) {
    return '（1）支撑类：围绕部门主责业务方向，高质量完成专项调研、技术材料编制及综合业务支撑工作。';
  }

  const clauses = candidates.slice(0, 3).map((p) => {
    const clean = stripRedundantLeadingName(p.finalMilestoneSummary, p).replace(
      /[。；;]+$/,
      '',
    );
    if (p.categoryId === 7) {
      const wrapped = ensureCat7Guillemets(p, clean);
      return wrapped.titlePrefix
        ? `围绕${wrapped.titlePrefix.replace(/：$/, '')}${wrapped.bodyText}`
        : wrapped.bodyText;
    }
    const label = p.shortCode || p.canonicalName;
    return clean.includes(label) ? clean : `围绕${label}，${clean}`;
  });

  return ensureSentencePeriod(`（1）支撑类：${clauses.join('；')}`);
}

function synthesizeFlagshipTech(
  ledgerCore: Omit<CanonicalAnnualLedger, 'document'>,
): string {
  const usedSupportIds = new Set(
    selectFlagshipSupportProjects(ledgerCore).map((p) => p.projectId),
  );
  const rawPool = [
    ...ledgerCore.categories[6].projects,
    ...ledgerCore.categories[1].projects,
    ...ledgerCore.categories[3].projects,
  ].sort((a, b) => b.totalDays - a.totalDays);
  const deduped = rawPool.filter((p) => !usedSupportIds.has(p.projectId));
  const candidates = deduped.length > 0 ? deduped : rawPool;

  if (candidates.length === 0) {
    return '（2）技术类：持续推进科研数据分析方法与数字化辅助工具应用，夯实团队技术沉淀与交付效率。';
  }

  const clauses = candidates.slice(0, 4).map((p) => {
    const clean = stripRedundantLeadingName(p.finalMilestoneSummary, p).replace(
      /[。；;]+$/,
      '',
    );
    const metrics = collectMissingMetricPhrases(clean, p.latestStateMetrics);
    const metricNote = metrics[0] ? `（${metrics[0]}）` : '';
    return `推进${p.canonicalName}建设与研究，${clean.split(/[；。]/)[0]}${metricNote}`;
  });

  return ensureSentencePeriod(
    `（2）技术类：围绕科研数字化基础设施与关键技术攻关，${clauses.join('；')}，为后续规模化数据沉淀与高质量科研产出奠定坚实基础`,
  );
}

function synthesizeCategoryIntro(
  catLedger: CategoryLedger,
  ledgerCore: Omit<CanonicalAnnualLedger, 'document'>,
): string | undefined {
  const cid = catLedger.categoryId;
  // 0 天类别严格返回 undefined，绝不输出 "无"
  if (catLedger.reconciledDays <= 0) {
    return undefined;
  }

  const projCount = catLedger.projects.length;
  const daysStr = formatWorkdays(catLedger.reconciledDays);

  switch (cid) {
    case 1: {
      const count = projCount || 1;
      const doneCount = catLedger.projects.filter(
        (p) => p.currentPhase === '验收交付',
      ).length;
      const ongoingCount = Math.max(0, count - doneCount);
      if (doneCount > 0 && ongoingCount > 0) {
        return `参与执行纵向项目${count}项（其中推进结题/绩效评价验收${doneCount}项，持续推进课题研究攻关${ongoingCount}项），各项目均按计划完成年度执行任务。`;
      }
      if (doneCount > 0) {
        return `参与执行纵向项目${count}项，均按节点推进结题验收与绩效评价，完成年度执行任务。`;
      }
      return `参与执行纵向项目${count}项，各课题均按计划推进技术研究并完成年度阶段执行任务。`;
    }
    case 2:
      return `参与纵向项目申报论证${projCount || 1}项，围绕指南技术方向完成需求梳理与申报材料编制。`;
    case 3: {
      const count =
        ledgerCore.meta.horizontalContractCount ?? (projCount || 1);
      let revenueWan = ledgerCore.meta.horizontalRevenueWan;
      if (revenueWan === undefined) {
        // 按归一化项目名称跨月去重，取各月到款/合同额最大值，避免同一横向合同跨月重复累加
        const dedupByProject = new Map<
          string,
          { contractAmountWan: number | null; receivedAmountWan: number | null }
        >();
        for (const r of ledgerCore.projectSheetRecords) {
          if (r.tableType !== 'horizontal') continue;
          const normKey = r.name
            .toLowerCase()
            .replace(/[\s【】[\]()（）《》“”"'：:、，,。·\-_/]/g, '')
            .trim();
          if (!normKey) continue;
          const existing = dedupByProject.get(normKey);
          if (!existing) {
            dedupByProject.set(normKey, {
              contractAmountWan: r.contractAmountWan ?? null,
              receivedAmountWan: r.receivedAmountWan ?? null,
            });
          } else {
            if (r.contractAmountWan !== null && r.contractAmountWan !== undefined) {
              existing.contractAmountWan = Math.max(
                existing.contractAmountWan ?? 0,
                r.contractAmountWan,
              );
            }
            if (r.receivedAmountWan !== null && r.receivedAmountWan !== undefined) {
              existing.receivedAmountWan = Math.max(
                existing.receivedAmountWan ?? 0,
                r.receivedAmountWan,
              );
            }
          }
        }
        let sheetSum = 0;
        for (const entry of dedupByProject.values()) {
          sheetSum += entry.receivedAmountWan ?? entry.contractAmountWan ?? 0;
        }
        if (sheetSum > 0) revenueWan = sheetSum;
      }
      if (revenueWan !== undefined && revenueWan > 0) {
        return `参与执行横向项目${count}项，累计横向收入${formatWorkdays(revenueWan)}万元，按合同节点高质量完成研究与报告编制交付。`;
      }
      return `参与执行横向项目${count}项，按合同技术要求完成专题研究与报告交付任务。`;
    }
    case 4:
      return `推进横向项目策划${projCount || 1}项，围绕企业技术需求完成方案设计与合作对接。`;
    case 5:
      return `全年围绕上级主管部门及所内专项任务开展行业调研与材料支撑，累计推进重点支撑任务${projCount || 1}项（核定工时${daysStr}天）。`;
    case 6:
      return `围绕科研数字化系统研发与公共服务平台安全运行，全年统筹推进${projCount || 1}项专用软件研发迭代与平台运维任务（核定工时${daysStr}天）。`;
    case 7:
      return projCount > 1
        ? `全年参与${projCount}项技术标准研制、答辩支撑及标准化配套工具建设工作：`
        : undefined;
    case 8:
      return undefined;
    default:
      return undefined;
  }
}

function buildFallbackNonProjectSegment(
  catLedger: CategoryLedger,
): RevisionSegment {
  const cid = catLedger.categoryId;
  const daysStr = formatWorkdays(catLedger.reconciledDays);
  const text =
    cid === 8
      ? '完成部门日常综合管理及领导交办的各项工作。'
      : `完成${catLedger.categoryName}相关日常科研配合与阶段性支撑工作（核定工时${daysStr}天）。`;
  const concise =
    cid === 8
      ? '完成领导交办的各项工作。'
      : `完成${catLedger.categoryName}阶段支撑工作。`;

  return {
    segmentId: `seg-cat${cid}-general`,
    categoryId: cid,
    titlePrefix: '',
    insertedFinalText: text,
    conciseFinalText: concise,
    rawConcatFallbackText: text,
    mode: 'accepted',
    provenance: [],
    aliasesMerged: [],
    phaseBadge: '持续运维(全年)',
    rationale: `归集${catLedger.fullLabel}未单列项目之核定工时（${daysStr}天），按所内考核表规范生成常规述职表述。`,
  };
}

// ============================================================================
// 6. 顶层年度考核表合成与统一台账装配导出函数
// ============================================================================

export function synthesizeAssessmentDocument(
  ledgerCore: Omit<CanonicalAnnualLedger, 'document'>,
  priorBaseline?: PriorDocxBaseline | null,
  llmPatch?: LlmSynthesisPatch | null,
): SynthesizedAssessmentDoc {
  const allFixes: LinterFixRecord[] = [];

  const applyLint = (raw: string): string => {
    const { text, fixes } = lintInstitutionalText(raw);
    for (const f of fixes) {
      const dup = allFixes.some(
        (existing) =>
          existing.original === f.original &&
          existing.replacement === f.replacement &&
          existing.reason === f.reason,
      );
      if (!dup) {
        allFixes.push(f);
      }
    }
    return text;
  };

  const coverYear = ledgerCore.meta.year;
  const employeeName =
    ledgerCore.meta.employeeName.trim() ||
    priorBaseline?.employeeName?.trim() ||
    '未命名';
  const department =
    ledgerCore.meta.department.trim() ||
    priorBaseline?.department?.trim() ||
    '传感与仪器中心';
  const jobTitle =
    ledgerCore.meta.jobTitle.trim() ||
    priorBaseline?.jobTitle?.trim() ||
    '工程师';

  // （一）1. 全所和部门重点工作目标：meta override > llmPatch > synthesized
  const rawGoalsOverview =
    (ledgerCore.meta.annualGoalsOverviewOverride?.trim()
      ? ledgerCore.meta.annualGoalsOverviewOverride.trim()
      : undefined) ??
    (llmPatch?.goalsOverview?.trim() ? llmPatch.goalsOverview.trim() : undefined) ??
    synthesizeGoalsOverview(ledgerCore, department, priorBaseline);
  const goalsOverview = applyLint(rawGoalsOverview);

  // （一）2. 部门各项工作目标（1..7，0天类别置 ""，第8类固定 ""）
  const rawCategoryGoals = synthesizeCategoryGoals(ledgerCore);
  const categoryGoals = {} as Record<ITEICategoryId, string>;
  for (const def of ITEI_CATEGORIES) {
    categoryGoals[def.id] = rawCategoryGoals[def.id]
      ? applyLint(rawCategoryGoals[def.id])
      : '';
  }

  // （二）1. 总体概述
  const rawReportOverviewIntro =
    (llmPatch?.reportOverviewIntro?.trim()
      ? llmPatch.reportOverviewIntro.trim()
      : undefined) ?? synthesizeReportOverviewIntro(ledgerCore);
  const reportOverviewIntro = applyLint(rawReportOverviewIntro);

  const rawReportOverviewPillars =
    (llmPatch?.reportOverviewPillars?.trim()
      ? llmPatch.reportOverviewPillars.trim()
      : undefined) ?? synthesizeReportOverviewPillars(ledgerCore);
  const reportOverviewPillars = applyLint(rawReportOverviewPillars);

  // （二）2. 标志性工作成果说明
  let rawSupportFlagship =
    (llmPatch?.flagshipSupportAchievements?.trim()
      ? llmPatch.flagshipSupportAchievements.trim()
      : undefined) ?? synthesizeFlagshipSupport(ledgerCore);
  if (!rawSupportFlagship.startsWith('（1）支撑类')) {
    rawSupportFlagship = `（1）支撑类：${rawSupportFlagship}`;
  }
  const flagshipSupportAchievements = applyLint(rawSupportFlagship);

  let rawTechFlagship =
    (llmPatch?.flagshipTechAchievements?.trim()
      ? llmPatch.flagshipTechAchievements.trim()
      : undefined) ?? synthesizeFlagshipTech(ledgerCore);
  if (!rawTechFlagship.startsWith('（2）技术类')) {
    rawTechFlagship = `（2）技术类：${rawTechFlagship}`;
  }
  const flagshipTechAchievements = applyLint(rawTechFlagship);

  // （二）3. 工作执行情况（8大类别导语与项目级修订红线段）
  const allProjectsById = new Map<string, CanonicalProject>();
  for (const p of ledgerCore.projects) {
    allProjectsById.set(p.projectId, p);
  }
  for (const def of ITEI_CATEGORIES) {
    for (const p of ledgerCore.categories[def.id]?.projects ?? []) {
      allProjectsById.set(p.projectId, p);
    }
  }

  const categoryExecutionIntro: Partial<Record<ITEICategoryId, string>> = {};
  const categorySegments = {} as Record<ITEICategoryId, RevisionSegment[]>;

  for (const def of ITEI_CATEGORIES) {
    const cid = def.id;
    const catLedger = ledgerCore.categories[cid];

    if (!catLedger || catLedger.reconciledDays <= 0) {
      // 0 天类别严格留空：intro = undefined, segments = []
      categorySegments[cid] = [];
      continue;
    }

    const intro = synthesizeCategoryIntro(catLedger, ledgerCore);
    if (intro !== undefined) {
      categoryExecutionIntro[cid] = applyLint(intro);
    }

    if (catLedger.projects.length === 0) {
      const fallbackSeg = buildFallbackNonProjectSegment(catLedger);
      fallbackSeg.insertedFinalText = applyLint(fallbackSeg.insertedFinalText);
      fallbackSeg.conciseFinalText = applyLint(fallbackSeg.conciseFinalText);
      fallbackSeg.rawConcatFallbackText = applyLint(
        fallbackSeg.rawConcatFallbackText,
      );
      categorySegments[cid] = [fallbackSeg];
      continue;
    }

    categorySegments[cid] = catLedger.projects.map((project, idx) => {
      const synthesizedProse = buildSynthesizedProjectProse(project);
      const llmRewrite = llmPatch?.projectRewrites?.[project.projectId];

      const rawDeletedEarly =
        llmRewrite?.deletedEarlyText !== undefined
          ? llmRewrite.deletedEarlyText
          : buildDeletedEarlyText(project);
      const deletedEarlyText = rawDeletedEarly
        ? applyLint(rawDeletedEarly)
        : undefined;

      const insertedFinalText = applyLint(
        llmRewrite?.insertedFinalText?.trim()
          ? llmRewrite.insertedFinalText
          : synthesizedProse.insertedFinalText,
      );

      const conciseFinalText = applyLint(
        llmRewrite?.conciseFinalText?.trim()
          ? llmRewrite.conciseFinalText
          : synthesizedProse.conciseFinalText,
      );

      const rawConcatFallbackText = applyLint(
        buildRawConcatFallbackText(project),
      );

      const provenance = buildProjectProvenance(project);
      const aliasesMerged = Array.from(
        new Set(project.aliases.map((a) => a.trim()).filter(Boolean)),
      );
      const phaseBadge = buildPhaseBadge(project);
      const rationale = applyLint(
        buildProjectRationale(
          project,
          allProjectsById,
          Boolean(deletedEarlyText),
          llmRewrite?.rationale,
        ),
      );

      return {
        segmentId: `seg-cat${cid}-${idx + 1}-${project.projectId}`,
        projectId: project.projectId,
        categoryId: cid,
        titlePrefix: synthesizedProse.titlePrefix,
        deletedEarlyText,
        insertedFinalText,
        conciseFinalText,
        rawConcatFallbackText,
        mode: deletedEarlyText ? 'pending' : 'accepted',
        provenance,
        aliasesMerged,
        phaseBadge,
        rationale,
      };
    });
  }

  // （三）自我评价及努力方向 & （四）意见建议
  const defaultSelfEval =
    '本人在年度工作执行中注重质量、关键节点与证据可追溯性；在科研课题推进过程中，能够将可靠性分析、数据处理与工程实现相结合，形成可复用的研究方法与技术工具；在行业与政策支撑材料编制方面，能够快速把握业务需求、系统组织数据证据链并高效完成多轮迭代修改；在数字化平台与工具链建设方面，坚持以“业务可用、数据闭环”为导向推进系统研发与持续演进，有效促进团队知识沉淀与整体科研效率提升。';

  const defaultEffort =
    '一是进一步提升科研成果的高水平发表与转化应用能力，强化高价值专利、学术论文与技术标准成果的系统布局；二是加强跨部门、跨单位需求对接与前期口径澄清，减少过程返工并提升成果一次交付通过率；三是推动已研发的产业数据系统与科研辅助工具从“可用原型”向“稳定工程化平台”演进，持续补齐自动化测试、权限审计、安全运维与数据治理能力；四是强化多线并行任务下的关键路径统筹，确保重点专项与平台建设资源投入最优。';

  const defaultSuggestions =
    '建议在部门及全所层面进一步推进产业数据底座、文档知识归档检索与AI科研辅助等共性基础能力平台化建设与规范共享，提升跨课题协同复用效率，降低科研人员重复性事务负担。';

  const selfEvaluation = applyLint(
    (ledgerCore.meta.selfEvaluationOverride?.trim() ||
      llmPatch?.selfEvaluation?.trim() ||
      priorBaseline?.selfEvaluationSample?.trim() ||
      defaultSelfEval),
  );

  const effortDirections = applyLint(
    (ledgerCore.meta.effortDirectionsOverride?.trim() ||
      llmPatch?.effortDirections?.trim() ||
      priorBaseline?.effortDirectionsSample?.trim() ||
      defaultEffort),
  );

  const suggestions = applyLint(
    (ledgerCore.meta.suggestionsOverride?.trim() ||
      llmPatch?.suggestions?.trim() ||
      priorBaseline?.suggestionsSample?.trim() ||
      defaultSuggestions),
  );

  return {
    coverYear,
    employeeName,
    department,
    jobTitle,
    goalsOverview,
    categoryGoals,
    reportOverviewIntro,
    reportOverviewPillars,
    flagshipSupportAchievements,
    flagshipTechAchievements,
    categoryExecutionIntro,
    categorySegments,
    selfEvaluation,
    effortDirections,
    suggestions,
    lintFixesApplied: allFixes,
  };
}

export function assembleCanonicalLedger(
  ledgerCore: Omit<CanonicalAnnualLedger, 'document'>,
  priorBaseline?: PriorDocxBaseline | null,
  llmPatch?: LlmSynthesisPatch | null,
): CanonicalAnnualLedger {
  const categoryCentiSum = ITEI_CATEGORIES.reduce((sum, def) => {
    const cat = ledgerCore.categories[def.id];
    if (!cat) return sum;
    return (
      sum +
      (resolveCentiDaysFromNumberOrCenti(cat.reconciledCentiDays, cat.reconciledDays) ?? 0)
    );
  }, 0);

  const coreTotalCenti =
    resolveCentiDaysFromNumberOrCenti(
      ledgerCore.totalAnnualCentiDays,
      Number.isFinite(ledgerCore.totalAnnualDays) && ledgerCore.totalAnnualDays >= 0
        ? ledgerCore.totalAnnualDays
        : 0,
    ) ?? 0;

  // 保持核定整数总工时与八类核定之和一致，绝不按一位小数二次取整重写
  const preservedTotalCenti =
    ledgerCore.totalAnnualCentiDays !== undefined
      ? coreTotalCenti
      : categoryCentiSum > 0
        ? categoryCentiSum
        : toCentiDays(Math.max(0, ledgerCore.totalAnnualDays || 0));

  const normalizedCore: Omit<CanonicalAnnualLedger, 'document'> = {
    ...ledgerCore,
    totalAnnualCentiDays: preservedTotalCenti,
    totalAnnualDays: centiDaysToDays(preservedTotalCenti),
  };

  const document = synthesizeAssessmentDocument(
    normalizedCore,
    priorBaseline,
    llmPatch,
  );

  return {
    ...normalizedCore,
    document,
  };
}
