import {
  DEFAULT_NEXT_YEAR_MOTTO,
  ITEI_CATEGORIES,
  ITEI_CATEGORY_MAP,
  PROJECT_PHASE_ORDER,
  resolveActiveSegmentText,
  type CanonicalAnnualLedger,
  type CanonicalProject,
  type CategoryLedger,
  type CentiDays,
  type ClauseOriginKind,
  type ClauseProvenance,
  type ClauseSourceAnchor,
  type FinalizedCategoryBlock,
  type FinalizedDocument,
  type FinalizedSegmentSnapshot,
  type ITEICategoryId,
  type LinterFixRecord,
  type LlmSynthesisPatch,
  type MetricRecord,
  type NextYearMotto,
  type OrphanedDraftReference,
  type PersistedSegmentOverrideRecord,
  type PriorDocxBaseline,
  type ProseVerbosityOption,
  type ProvenanceBadge,
  type QuickPresetSelections,
  type RevisionSegment,
  type RoleFocusOption,
  type SegmentRoleKind,
  type SelfEvalTagOption,
  type SourceSpanId,
  type SourceSpanIndex,
  type SynthesizedAssessmentDoc,
  type YearKey,
} from './contract';
import {
  centiDaysToDays,
  formatCentiDays,
  parseDecimalWorkdaysToCentiDays,
  resolveCentiDaysFromNumberOrCenti,
  toCentiDays,
} from './workdays';
import { stripExactMergeTitlePrefix } from './entityPartition';

export interface SynthesisDocumentOptions {
  accountScope?: string;
  yearKey?: YearKey;
  sessionEpoch?: number;
  documentRevision?: number;
  sourceManifestHash?: string | null;
  quickSelections?: Partial<QuickPresetSelections>;
  docFieldOverrides?: Record<string, string | undefined>;
  segmentOverrides?: Record<string, PersistedSegmentOverrideRecord>;
  scatteredProjectIds?: ReadonlySet<string>;
}

export interface SegmentEditDraftState {
  segmentKey: string;
  committedText: string;
  draftText: string;
  isDirty: boolean;
}

export function createSegmentEditDraft(params: {
  segmentKey: string;
  committedText: string;
}): SegmentEditDraftState {
  return {
    segmentKey: params.segmentKey,
    committedText: params.committedText,
    draftText: params.committedText,
    isDirty: false,
  };
}

export function updateSegmentEditDraft(
  state: SegmentEditDraftState,
  nextDraftText: string,
): SegmentEditDraftState {
  return {
    ...state,
    draftText: nextDraftText,
    isDirty: nextDraftText !== state.committedText,
  };
}

export function cancelSegmentEditDraft(state: SegmentEditDraftState): SegmentEditDraftState {
  return {
    ...state,
    draftText: state.committedText,
    isDirty: false,
  };
}

export function confirmSegmentEditDraft(state: SegmentEditDraftState): {
  nextState: SegmentEditDraftState;
  shouldCommit: boolean;
  confirmedText: string;
} {
  if (!state.isDirty) {
    return {
      nextState: state,
      shouldCommit: false,
      confirmedText: state.committedText,
    };
  }
  return {
    nextState: {
      ...state,
      committedText: state.draftText,
      isDirty: false,
    },
    shouldCommit: true,
    confirmedText: state.draftText,
  };
}

/**
 * Deduplicate non-empty SourceSpanIds, sort lexicographically, and serialize
 * with unambiguous length-prefixed encoding (`${s.length}:${s}` joined by `|`).
 */
export function computeSpanSignature(spanIds: ReadonlyArray<SourceSpanId>): string {
  const unique = Array.from(
    new Set(spanIds.filter((s): s is SourceSpanId => typeof s === 'string' && s.length > 0)),
  );
  unique.sort((a, b) => (a < b ? -1 : a > b ? 1 : 0));
  return unique.map((s) => `${s.length}:${s}`).join('|');
}

export function normalizeOverrideLookupRole(
  role: SegmentRoleKind,
): 'project' | 'category_adjustment' | 'category_intro' {
  if (role === 'project' || role === 'scattered_item') {
    return 'project';
  }
  return role;
}

function resolveRoleSpanSignature(
  role: SegmentRoleKind,
  spanSignature: string,
  categoryId?: ITEICategoryId,
): string {
  if (role === 'category_adjustment') {
    return spanSignature || (categoryId !== undefined ? `cat_adj:${categoryId}` : 'cat_adj:unknown');
  }
  if (role === 'category_intro') {
    return spanSignature || (categoryId !== undefined ? `cat_intro:${categoryId}` : 'cat_intro:unknown');
  }
  return spanSignature;
}

export function buildSegmentOverrideStorageKey(params: {
  accountScope: string;
  yearKey: YearKey;
  sessionEpoch: number;
  role: SegmentRoleKind;
  spanSignature: string;
  categoryId?: ITEICategoryId;
}): string {
  const canonicalRole = normalizeOverrideLookupRole(params.role);
  const resolvedSignature = resolveRoleSpanSignature(
    params.role,
    params.spanSignature,
    params.categoryId,
  );
  return `${params.accountScope}::${params.yearKey}::e${params.sessionEpoch}::${canonicalRole}::${resolvedSignature}`;
}

function parseSpanSignature(spanSignature: string): SourceSpanId[] {
  if (!spanSignature) return [];
  const result: SourceSpanId[] = [];
  let cursor = 0;
  while (cursor < spanSignature.length) {
    const colonIdx = spanSignature.indexOf(':', cursor);
    if (colonIdx === -1) break;
    const lenStr = spanSignature.slice(cursor, colonIdx);
    if (!/^\d+$/.test(lenStr)) break;
    const len = Number(lenStr);
    const valStart = colonIdx + 1;
    const valEnd = valStart + len;
    if (valEnd > spanSignature.length) break;
    const spanId = spanSignature.slice(valStart, valEnd);
    if (spanId.length > 0) {
      result.push(spanId);
    }
    cursor = valEnd;
    if (cursor < spanSignature.length && spanSignature[cursor] === '|') {
      cursor += 1;
    }
  }
  return result;
}

function lookupExactSegmentOverride(params: {
  segmentOverrides: Record<string, PersistedSegmentOverrideRecord> | undefined;
  accountScope: string | undefined;
  yearKey: YearKey | undefined;
  sessionEpoch: number | undefined;
  role: SegmentRoleKind;
  spanSignature: string;
  categoryId?: ITEICategoryId;
}): PersistedSegmentOverrideRecord | undefined {
  const { segmentOverrides, accountScope, yearKey, sessionEpoch } = params;
  if (
    !segmentOverrides ||
    accountScope === undefined ||
    yearKey === undefined ||
    sessionEpoch === undefined
  ) {
    return undefined;
  }

  const resolvedSig = resolveRoleSpanSignature(
    params.role,
    params.spanSignature,
    params.categoryId,
  );
  if (!resolvedSig) return undefined;

  const expectedRole = normalizeOverrideLookupRole(params.role);
  const matchesRecord = (rec: PersistedSegmentOverrideRecord | undefined): boolean => {
    if (!rec) return false;
    return (
      rec.accountScope === accountScope &&
      rec.yearKey === yearKey &&
      rec.sessionEpoch === sessionEpoch &&
      normalizeOverrideLookupRole(rec.role) === expectedRole &&
      resolveRoleSpanSignature(rec.role, rec.spanSignature, rec.categoryId) === resolvedSig
    );
  };

  const canonicalKey = buildSegmentOverrideStorageKey({
    accountScope,
    yearKey,
    sessionEpoch,
    role: params.role,
    spanSignature: resolvedSig,
    categoryId: params.categoryId,
  });
  const direct = segmentOverrides[canonicalKey];
  if (matchesRecord(direct)) {
    return direct;
  }

  if (expectedRole === 'project') {
    const altKey = `${accountScope}::${yearKey}::e${sessionEpoch}::scattered_item::${resolvedSig}`;
    const alt = segmentOverrides[altKey];
    if (matchesRecord(alt)) {
      return alt;
    }
  }

  return undefined;
}

function detectHoursConflictWarning(
  customText: string,
  reconciledCentiDays: CentiDays,
): string | undefined {
  if (!customText || !customText.trim()) return undefined;

  const totalPrefixedRe =
    /(?:共|共计|合计|总计|累计|核定(?:工时)?|投入(?:工时)?)\s*(\d+(?:\.\d+)?)\s*(?:个)?(?:工作日|天)/g;
  const totalMentions: Array<{ raw: string; centi: CentiDays }> = [];
  for (const m of customText.matchAll(totalPrefixedRe)) {
    const parsed = parseDecimalWorkdaysToCentiDays(m[1]);
    if (parsed.kind === 'valid') {
      totalMentions.push({ raw: `${m[1]}天`, centi: parsed.centiDays });
    }
  }

  if (totalMentions.length > 0) {
    const mismatchedTotals = totalMentions.filter((m) => m.centi !== reconciledCentiDays);
    if (mismatchedTotals.length > 0) {
      const labels = Array.from(new Set(mismatchedTotals.map((m) => m.raw)));
      return `手改正文内工时表述（${labels.join('、')}）与当前核定工时（${formatCentiDays(reconciledCentiDays)}天）不一致，请核对。`;
    }
    return undefined;
  }

  const anyDayRe = /(?<![\d.])(\d+(?:\.\d+)?)\s*(?:个)?(?:工作日|天)/g;
  const mentions: Array<{ raw: string; centi: CentiDays }> = [];
  for (const m of customText.matchAll(anyDayRe)) {
    const parsed = parseDecimalWorkdaysToCentiDays(m[1]);
    if (parsed.kind === 'valid') {
      mentions.push({ raw: `${m[1]}天`, centi: parsed.centiDays });
    }
  }

  if (mentions.length === 0) return undefined;

  if (mentions.length > 1) {
    const sumCenti = mentions.reduce((acc, item) => acc + item.centi, 0);
    if (
      sumCenti === reconciledCentiDays ||
      mentions.some((m) => m.centi === reconciledCentiDays)
    ) {
      return undefined;
    }
  }

  const mismatched = mentions.filter((m) => m.centi !== reconciledCentiDays);
  if (mismatched.length > 0) {
    const labels = Array.from(new Set(mismatched.map((m) => m.raw)));
    return `手改正文内工时表述（${labels.join('、')}）与当前核定工时（${formatCentiDays(reconciledCentiDays)}天）不一致，请核对。`;
  }
  return undefined;
}

function normalizeVerbatimClauseKey(text: string): string {
  return text.trim().replace(/^，+/, '').replace(/[。；;！？]+$/g, '').trim();
}

function buildCustomOverrideClauses(params: {
  customText: string;
  autoClauses: ReadonlyArray<ClauseProvenance>;
  segmentSourceSpanIds: ReadonlyArray<SourceSpanId>;
  role: SegmentRoleKind;
  spanSignature: string;
}): ClauseProvenance[] {
  const trimmed = params.customText.trim();
  if (!trimmed) {
    return [];
  }

  const autoKeys = params.autoClauses.map((c) => normalizeVerbatimClauseKey(c.clauseText));

  // Split by sentence terminators first; only split a sentence by semicolons if at least one sub-clause matches an autoClause verbatim
  const rawSentences = trimmed
    .split(/[。！？\n]+/)
    .map((s) => s.trim())
    .filter(Boolean);

  const candidateParts: string[] = [];
  for (const sentence of rawSentences) {
    const semiSubs = sentence
      .split(/[；;]+/)
      .map((s) => s.trim())
      .filter(Boolean);
    if (
      semiSubs.length > 1 &&
      semiSubs.some((sub) => autoKeys.includes(normalizeVerbatimClauseKey(sub)))
    ) {
      candidateParts.push(...semiSubs);
    } else {
      candidateParts.push(sentence);
    }
  }

  const usedAutoIndices = new Set<number>();
  const matchedAutoByPartIndex = new Map<number, ClauseProvenance>();

  candidateParts.forEach((part, partIdx) => {
    const key = normalizeVerbatimClauseKey(part);
    if (!key) return;
    for (let i = 0; i < params.autoClauses.length; i += 1) {
      if (usedAutoIndices.has(i)) continue;
      if (autoKeys[i] === key) {
        usedAutoIndices.add(i);
        matchedAutoByPartIndex.set(partIdx, params.autoClauses[i]);
        break;
      }
    }
  });

  // Full-paragraph free rewrite (zero verbatim original clauses matched): keep as a single whole-paragraph clause
  // referencing segmentSourceSpanIds without splitting on punctuation (§4.5 L259).
  if (usedAutoIndices.size === 0) {
    const wholeClean =
      trimmed.replace(/^，+/, '').replace(/[。；;]+$/g, '').trim() || trimmed;
    return [
      {
        clauseId: `cl:manual:${params.role}:primary:${params.spanSignature}`,
        originKind: 'manual',
        clauseText: wholeClean,
        sourceSpanIds: [...params.segmentSourceSpanIds],
        anchors: [],
      },
    ];
  }

  const unmatchedAutoSlots = Math.max(0, params.autoClauses.length - usedAutoIndices.size);
  let assignedRewriteSlots = 0;
  let manualAddedCounter = 0;

  const result: ClauseProvenance[] = [];
  candidateParts.forEach((part, partIdx) => {
    const verbatim = matchedAutoByPartIndex.get(partIdx);
    if (verbatim) {
      result.push({
        ...verbatim,
        sourceSpanIds: [...verbatim.sourceSpanIds],
        anchors: verbatim.anchors.map((a) => ({ ...a })),
      });
      return;
    }

    const cleanPart = part.replace(/^，+/, '').replace(/[。；;]+$/g, '').trim() || part.trim();
    if (params.segmentSourceSpanIds.length > 0 && assignedRewriteSlots < unmatchedAutoSlots) {
      assignedRewriteSlots += 1;
      const slotSuffix = assignedRewriteSlots === 1 ? 'primary' : `rewrite${assignedRewriteSlots}`;
      result.push({
        clauseId: `cl:manual:${params.role}:${slotSuffix}:${params.spanSignature}`,
        originKind: 'manual',
        clauseText: cleanPart,
        sourceSpanIds: [...params.segmentSourceSpanIds],
        anchors: [],
      });
      return;
    }

    manualAddedCounter += 1;
    result.push({
      clauseId: `cl:manual:${params.role}:added${manualAddedCounter}:${params.spanSignature}`,
      originKind: 'manual',
      clauseText: cleanPart,
      sourceSpanIds: [],
      anchors: [],
    });
  });

  return result;
}

export function reconcileFlagshipSelections(
  selectedIds: ReadonlyArray<string>,
  previousSigById: Readonly<Record<string, string>>,
  currentProjects: ReadonlyArray<CanonicalProject>,
): {
  validProjectIds: string[];
  invalidatedProjectIds: string[];
} {
  const currentSigById = new Map<string, string>();
  for (const proj of currentProjects) {
    const actualSpans = proj.allSourceSpanIds.filter((sid) => !isPlanSpanId(sid));
    currentSigById.set(proj.projectId, computeSpanSignature(actualSpans));
  }

  const seen = new Set<string>();
  const validProjectIds: string[] = [];
  const invalidatedProjectIds: string[] = [];

  for (const id of selectedIds) {
    if (!id || seen.has(id)) continue;
    seen.add(id);

    const currentSig = currentSigById.get(id);
    if (currentSig === undefined) {
      invalidatedProjectIds.push(id);
      continue;
    }

    if (
      Object.prototype.hasOwnProperty.call(previousSigById, id) &&
      previousSigById[id] !== undefined &&
      previousSigById[id] !== currentSig
    ) {
      invalidatedProjectIds.push(id);
      continue;
    }

    validProjectIds.push(id);
  }

  return { validProjectIds, invalidatedProjectIds };
}

export function computeOrphanedDraftReferences(params: {
  accountScope: string;
  yearKey: YearKey;
  sessionEpoch: number;
  activeSegments: ReadonlyArray<RevisionSegment>;
  segmentOverrides: Record<string, PersistedSegmentOverrideRecord>;
}): {
  orphanedDrafts: OrphanedDraftReference[];
  orphanedBySegmentId: Record<string, OrphanedDraftReference[]>;
} {
  const activeEntitySignatures = new Set<string>();
  const spansBySegmentId = new Map<string, Set<SourceSpanId>>();

  for (const seg of params.activeSegments) {
    const role = seg.role ?? 'project';
    if (normalizeOverrideLookupRole(role) !== 'project') {
      continue;
    }
    const decodedFromSig = seg.spanSignature ? parseSpanSignature(seg.spanSignature) : [];
    const fromProvenance = seg.provenance.map((p) => p.spanId).filter(Boolean);
    const spanList = decodedFromSig.length > 0 ? decodedFromSig : fromProvenance;
    const effectiveSig = seg.spanSignature || computeSpanSignature(spanList);
    if (effectiveSig) {
      activeEntitySignatures.add(effectiveSig);
    }
    spansBySegmentId.set(seg.segmentId, new Set(spanList));
  }

  const seenOrphanSignatures = new Set<string>();
  const candidateRecords = Object.values(params.segmentOverrides)
    .filter(
      (rec) =>
        Boolean(rec) &&
        rec.accountScope === params.accountScope &&
        rec.yearKey === params.yearKey &&
        rec.sessionEpoch === params.sessionEpoch &&
        normalizeOverrideLookupRole(rec.role) === 'project' &&
        Boolean(rec.spanSignature) &&
        !activeEntitySignatures.has(rec.spanSignature),
    )
    .sort(
      (a, b) =>
        b.updatedAtRevision - a.updatedAtRevision ||
        (a.spanSignature < b.spanSignature ? -1 : a.spanSignature > b.spanSignature ? 1 : 0),
    );

  const orphanedDrafts: OrphanedDraftReference[] = [];
  const orphanedBySegmentId: Record<string, OrphanedDraftReference[]> = {};

  for (const rec of candidateRecords) {
    if (seenOrphanSignatures.has(rec.spanSignature)) continue;
    const anchorSpanIds =
      rec.anchorSpanIds.length > 0
        ? Array.from(new Set(rec.anchorSpanIds))
        : parseSpanSignature(rec.spanSignature);
    if (anchorSpanIds.length === 0) continue;

    const intersectingSegmentIds: string[] = [];
    for (const [segmentId, segSpans] of spansBySegmentId.entries()) {
      if (anchorSpanIds.some((sid) => segSpans.has(sid))) {
        intersectingSegmentIds.push(segmentId);
      }
    }

    if (intersectingSegmentIds.length === 0) continue;

    seenOrphanSignatures.add(rec.spanSignature);
    const orphanRef: OrphanedDraftReference = {
      id: `orphan::${rec.accountScope}::${rec.yearKey}::e${rec.sessionEpoch}::${rec.spanSignature}`,
      spanSignature: rec.spanSignature,
      anchorSpanIds,
      originalProjectName: rec.originalProjectName,
      months: Array.from(new Set(rec.months)).sort((a, b) => a - b),
      customText: rec.customText,
      createdAtRevision: rec.updatedAtRevision,
    };
    orphanedDrafts.push(orphanRef);
    for (const segId of intersectingSegmentIds) {
      if (!orphanedBySegmentId[segId]) {
        orphanedBySegmentId[segId] = [];
      }
      orphanedBySegmentId[segId].push(orphanRef);
    }
  }

  return { orphanedDrafts, orphanedBySegmentId };
}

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

// 分支3：句末括号包裹的工时标记，如 "（4天）"、"(2.5天)"、"（3个工作日）"
const PAREN_TRAILING_DAYS_RE =
  /([ \t]*[（(][ \t]*\d{1,2}(?:\.\d+)?[ \t]*(?:个)?(?:天|工作日)[ \t]*[)）])(?=[ \t]*[；;。]?[ \t]*(?:$|\n))/gm;

const LEADING_LIST_NUMBER_RE =
  /^\s*(?:[（(]\s*\d{1,2}\s*[)）]|[①②③④⑤⑥⑦⑧⑨⑩]|\d{1,2}\s*[.、)）](?!\d))\s*/;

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

  // 4. 剥离月报子项泄露的尾随 "- 3" / "-2.5" / "（4天）" 工时后缀
  current = current.replace(PAREN_TRAILING_DAYS_RE, (match) => {
    pushFix(match.trim(), '', '清理月报遗留工时尾缀');
    return '';
  });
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

function parseRowFromCellRef(cellRef: string, fallbackRow: number): number {
  const m = cellRef.match(/^[A-Z]+(\d+)$/i);
  return m ? Number(m[1]) : fallbackRow;
}

function isPlanSpanId(spanId: SourceSpanId, sourceSpanIndex?: SourceSpanIndex): boolean {
  const rec = sourceSpanIndex?.spansById[spanId];
  if (rec) {
    return rec.section === 'plan';
  }
  const tail = spanId.includes('#') ? spanId.slice(spanId.lastIndexOf('#') + 1) : spanId;
  return /^plan(?:\.|\b|$)/i.test(tail);
}

function parseSpanMetadata(
  spanId: string,
  fallbackMonth: number,
  fallbackCategoryId: ITEICategoryId,
): {
  month: number;
  originalCategoryId: ITEICategoryId;
  cellRef: string;
  cellRow: number;
  itemIndex: number;
} {
  const monthMatch = spanId.match(/^M(\d{1,2})(?=#|\b)/i);
  const month = monthMatch ? Number(monthMatch[1]) : fallbackMonth;

  const tail = spanId.includes('#') ? spanId.slice(spanId.lastIndexOf('#') + 1) : spanId;

  const catMatch = tail.match(/(?:^|\.)cat([1-8])(?=\.|\b|$)/i) ?? tail.match(/cat([1-8])\b/i);
  const originalCategoryId = catMatch
    ? (Number(catMatch[1]) as ITEICategoryId)
    : fallbackCategoryId;

  const itemMatch = tail.match(/(?:^|\.)i(\d+)(?=\.|\b|$)/i);
  const itemIndex = itemMatch ? Number(itemMatch[1]) : 0;

  const explicitCellMatch = tail.match(/(?:^|\.)([A-C]\d{1,2})(?=\.|\b|$)/);
  if (explicitCellMatch) {
    const cellRef = explicitCellMatch[1];
    return {
      month,
      originalCategoryId,
      cellRef,
      cellRow: parseRowFromCellRef(cellRef, originalCategoryId + 2),
      itemIndex,
    };
  }

  const isPlan = /^plan(?:\.|\b|$)/i.test(tail);
  const rowNumber = isPlan ? originalCategoryId + 12 : originalCategoryId + 2;
  return {
    month,
    originalCategoryId,
    cellRef: `B${rowNumber}`,
    cellRow: rowNumber,
    itemIndex,
  };
}

interface ResolvedProjectSpanItem {
  spanId: SourceSpanId;
  confirmedMonth: number;
  cellRef: string;
  cellRow: number;
  itemIndex: number;
  originalCategoryId: ITEICategoryId;
  rawStart: number;
  rawEnd: number;
  rawText: string;
  cleanedItemText: string;
}

function resolveProjectActualSpanItems(
  project: CanonicalProject,
  sourceSpanIndex?: SourceSpanIndex,
): ResolvedProjectSpanItem[] {
  const supersededTextBySpan = new Map<string, string>();
  for (const sm of project.supersededMilestones) {
    if (sm.sourceSpanId && sm.text) {
      supersededTextBySpan.set(sm.sourceSpanId, sm.text.trim());
    }
  }

  const matrixSpanIds = Object.values(project.monthlyMatrix)
    .sort((a, b) => a.month - b.month)
    .flatMap((c) => c.sourceSpanIds);

  const rawCandidateIds =
    project.allSourceSpanIds.length > 0 ? project.allSourceSpanIds : matrixSpanIds;

  const uniqueActualIds = Array.from(
    new Set(
      rawCandidateIds.filter(
        (sid) => Boolean(sid && sid.length > 0) && !isPlanSpanId(sid, sourceSpanIndex),
      ),
    ),
  );

  // Precompute fallback per-span text & synthetic non-overlapping offsets within monthly cells
  const fallbackBySpanId = new Map<
    SourceSpanId,
    { text: string; rawStart: number; rawEnd: number; month: number; origCat?: ITEICategoryId }
  >();
  for (const cell of Object.values(project.monthlyMatrix).sort((a, b) => a.month - b.month)) {
    const activeCellSpans = cell.sourceSpanIds.filter((sid) => !isPlanSpanId(sid, sourceSpanIndex));
    if (activeCellSpans.length === 0) continue;
    const newlineParts = cell.summaryText
      .split(/\n+/)
      .map((s) => s.trim())
      .filter(Boolean);
    const semiParts = cell.summaryText
      .split(/[；;]+/)
      .map((s) => s.trim())
      .filter(Boolean);
    const matchedParts =
      newlineParts.length === activeCellSpans.length
        ? newlineParts
        : semiParts.length === activeCellSpans.length
          ? semiParts
          : null;

    let runningOffset = 0;
    activeCellSpans.forEach((sid, idx) => {
      const partText =
        supersededTextBySpan.get(sid) ??
        (matchedParts ? matchedParts[idx] : cell.summaryText) ??
        project.finalMilestoneSummary;
      const start = runningOffset;
      const end = start + partText.length;
      runningOffset = end + 1;
      fallbackBySpanId.set(sid, {
        text: partText,
        rawStart: start,
        rawEnd: end,
        month: cell.month,
        origCat: cell.originalCategoryBySpanId?.[sid] ?? cell.originalCategoryId,
      });
    });
  }

  const items: ResolvedProjectSpanItem[] = [];
  for (const spanId of uniqueActualIds) {
    const indexed = sourceSpanIndex?.spansById[spanId];
    if (indexed) {
      if (indexed.section === 'plan') continue;
      items.push({
        spanId,
        confirmedMonth: indexed.confirmedMonth,
        cellRef: indexed.cellRef,
        cellRow: parseRowFromCellRef(indexed.cellRef, indexed.originalCategoryId + 2),
        itemIndex: indexed.itemIndex,
        originalCategoryId: indexed.originalCategoryId,
        rawStart: indexed.rawStart,
        rawEnd: indexed.rawEnd,
        rawText: indexed.rawText,
        cleanedItemText: indexed.cleanedText || indexed.rawText,
      });
      continue;
    }

    const fb = fallbackBySpanId.get(spanId);
    const fallbackMonth = fb?.month ?? project.activeMonths[0] ?? 1;
    const fallbackCat = fb?.origCat ?? project.categoryId;
    const meta = parseSpanMetadata(spanId, fallbackMonth, fallbackCat);
    const fallbackText =
      fb?.text ??
      supersededTextBySpan.get(spanId) ??
      project.monthlyMatrix[meta.month]?.summaryText ??
      project.finalMilestoneSummary;
    const start = fb?.rawStart ?? 0;
    const end = fb?.rawEnd ?? fallbackText.length;
    items.push({
      spanId,
      confirmedMonth: meta.month,
      cellRef: meta.cellRef,
      cellRow: meta.cellRow,
      itemIndex: meta.itemIndex,
      originalCategoryId: meta.originalCategoryId,
      rawStart: start,
      rawEnd: end,
      rawText: fallbackText,
      cleanedItemText: fallbackText,
    });
  }

  if (items.length === 0) {
    const fallbackMonth = project.activeMonths[0] ?? 1;
    const syntheticId = `M${String(fallbackMonth).padStart(2, '0')}#actual.cat${project.categoryId}.i0`;
    const meta = parseSpanMetadata(syntheticId, fallbackMonth, project.categoryId);
    const fallbackText =
      project.finalMilestoneSummary.trim() ||
      `完成${project.canonicalName}年度既定工作任务`;
    items.push({
      spanId: syntheticId,
      confirmedMonth: meta.month,
      cellRef: meta.cellRef,
      cellRow: meta.cellRow,
      itemIndex: meta.itemIndex,
      originalCategoryId: meta.originalCategoryId,
      rawStart: 0,
      rawEnd: fallbackText.length,
      rawText: fallbackText,
      cleanedItemText: fallbackText,
    });
  }

  items.sort(
    (a, b) =>
      a.confirmedMonth - b.confirmedMonth ||
      a.cellRow - b.cellRow ||
      a.itemIndex - b.itemIndex ||
      (a.spanId < b.spanId ? -1 : a.spanId > b.spanId ? 1 : 0),
  );

  return items;
}

function buildProjectProvenance(
  project: CanonicalProject,
  sourceSpanIndex?: SourceSpanIndex,
): ProvenanceBadge[] {
  const resolvedItems = resolveProjectActualSpanItems(project, sourceSpanIndex);
  return resolvedItems.map((item) => ({
    spanId: item.spanId,
    month: item.confirmedMonth,
    cellRef: item.cellRef,
    originalCategoryId: item.originalCategoryId,
    quote: item.cleanedItemText || item.rawText,
  }));
}

function stripLeadingListNumber(text: string): string {
  return text.replace(LEADING_LIST_NUMBER_RE, '').trim();
}

function stripRedundantLeadingName(
  text: string,
  project: CanonicalProject,
): string {
  let out = text.trim();
  const candidates = Array.from(
    new Set(
      [project.canonicalName, project.shortCode, ...project.aliases]
        .filter((x): x is string => Boolean(x && x.trim()))
        .map((x) => x.trim()),
    ),
  ).sort((a, b) => b.length - a.length);

  for (const name of candidates) {
    const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const bracketRe = new RegExp(`^(?:【${escaped}】|\\[${escaped}\\])[：:，,\\s]*`);
    if (bracketRe.test(out)) {
      const remainder = out.replace(bracketRe, '').trim();
      if (remainder.length > 0) {
        out = remainder;
        break;
      }
    }
    const bareRe = new RegExp(`^${escaped}[：:，,\\s]+`);
    if (bareRe.test(out)) {
      const remainder = out.replace(bareRe, '').trim();
      if (remainder.length > 0) {
        out = remainder;
        break;
      }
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
    return project.finalMilestoneSummary;
  }

  return cells.map((c) => c.summaryText).join('；');
}

interface BuiltClauseDraft {
  originKind: ClauseOriginKind;
  clauseText: string;
  bodyStart: number;
  bodyEnd: number;
  sourceSpanIds: SourceSpanId[];
  anchors: ClauseSourceAnchor[];
  lastMonth: number;
}

function finalizeClauseDrafts(
  drafts: BuiltClauseDraft[],
  role: SegmentRoleKind,
  spanSignature: string,
): ClauseProvenance[] {
  return drafts.map((draft, idx) => {
    const anchorToken = draft.anchors
      .map((a) => `${a.spanId}@${a.rawStart}-${a.rawEnd}`)
      .join('+');
    return {
      clauseId: `cl:${role}:${draft.originKind}:${idx}:${anchorToken || spanSignature || 'none'}`,
      originKind: draft.originKind,
      clauseText: draft.clauseText,
      bodyStart: draft.bodyStart,
      bodyEnd: draft.bodyEnd,
      sourceSpanIds: [...draft.sourceSpanIds],
      anchors: draft.anchors.map((a) => ({ ...a })),
    };
  });
}

function buildSynthesizedProjectProse(
  project: CanonicalProject,
  params: {
    sourceSpanIndex?: SourceSpanIndex;
    isScattered: boolean;
    proseVerbosity: ProseVerbosityOption;
    applyLint: (raw: string) => string;
  },
): {
  role: SegmentRoleKind;
  spanSignature: string;
  titlePrefix: string;
  insertedFinalText: string;
  conciseFinalText: string;
  clauses: ClauseProvenance[];
  actualSpanIds: SourceSpanId[];
} {
  const { sourceSpanIndex } = params;
  const role: SegmentRoleKind = 'project';
  const resolvedItems = resolveProjectActualSpanItems(project, sourceSpanIndex);
  const actualSpanIds = Array.from(new Set(resolvedItems.map((it) => it.spanId)));
  const spanSignature = computeSpanSignature(actualSpanIds);

  // T09: 未合并项原样输出单段（不加编号、不加标题、不加月份、不改写标点或措辞）
  const isMerged = resolvedItems.length > 1 || project.mergeTitle !== undefined;
  if (!isMerged) {
    const item = resolvedItems[0];
    const bodyText = item ? (item.cleanedItemText || item.rawText) : project.canonicalName;
    const drafts: BuiltClauseDraft[] = item
      ? [
          {
            originKind: 'raw',
            clauseText: bodyText,
            bodyStart: 0,
            bodyEnd: bodyText.length,
            sourceSpanIds: [item.spanId],
            anchors: [
              {
                spanId: item.spanId,
                rawStart: item.rawStart,
                rawEnd: item.rawEnd,
              },
            ],
            lastMonth: item.confirmedMonth,
          },
        ]
      : [];
    return {
      role,
      spanSignature,
      titlePrefix: '',
      insertedFinalText: bodyText,
      conciseFinalText: bodyText,
      clauses: finalizeClauseDrafts(drafts, role, spanSignature),
      actualSpanIds,
    };
  }

  // T09/T13: 人工合并项：严格按 (month, rowNumber, itemIndex, spanId) 顺序拼接
  // - mergeTitle 非空时加 【${mergeTitle}】，并仅剥离成员从第 0 字符起精确匹配的 `${title}：` / `${title}:`
  // - mergeTitle 为空时不加前缀，不剥离任何原文前缀
  // - 仅剥离成员末尾边界标点 [;；。.，,]+$，完整保留内部标点与换行符
  // - 成员之间以「；」连接，段末以「。」收尾；不跨月去重
  const trimmedTitle = (project.mergeTitle ?? '').trim();
  const titlePrefix = trimmedTitle ? `【${trimmedTitle}】` : '';
  const drafts: BuiltClauseDraft[] = [];
  const parts: string[] = [];
  let cursor = 0;

  for (const item of resolvedItems) {
    const rawEntry = (item.cleanedItemText || item.rawText).trim();
    const afterTitle = stripExactMergeTitlePrefix(rawEntry, trimmedTitle);
    const strippedPart = afterTitle.replace(/[;；。.，,]+$/g, '').trim();
    const partText = strippedPart || afterTitle || rawEntry;
    const bodyStart = cursor;
    const bodyEnd = bodyStart + partText.length;
    parts.push(partText);
    drafts.push({
      originKind: 'raw',
      clauseText: partText,
      bodyStart,
      bodyEnd,
      sourceSpanIds: [item.spanId],
      anchors: [
        {
          spanId: item.spanId,
          rawStart: item.rawStart,
          rawEnd: item.rawEnd,
        },
      ],
      lastMonth: item.confirmedMonth,
    });
    cursor = bodyEnd + 1; // '；' separator length
  }

  const insertedFinalText = parts.length > 0 ? `${parts.join('；')}。` : '';
  return {
    role,
    spanSignature,
    titlePrefix,
    insertedFinalText,
    conciseFinalText: insertedFinalText,
    clauses: finalizeClauseDrafts(drafts, role, spanSignature),
    actualSpanIds,
  };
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

type ThemeBucketId = 'long' | 'horiz' | 'support' | 'platform' | 'std';

const THEME_BUCKET_ORDER_BY_FOCUS: Record<RoleFocusOption, readonly ThemeBucketId[]> = {
  balanced: ['long', 'horiz', 'support', 'platform', 'std'],
  research: ['long', 'horiz', 'std', 'platform', 'support'],
  support_std: ['support', 'std', 'long', 'horiz', 'platform'],
  platform_mgmt: ['platform', 'long', 'horiz', 'support', 'std'],
};

const CN_ORDINALS = ['一是', '二是', '三是'] as const;

function synthesizeGoalsOverview(
  ledgerCore: Omit<CanonicalAnnualLedger, 'document'>,
  department: string,
  priorBaseline?: PriorDocxBaseline | null,
  roleFocus: RoleFocusOption = 'balanced',
): string {
  const cats = ledgerCore.categories;

  let researchBody: string;
  if (cats[1].reconciledDays > 0 || cats[2].reconciledDays > 0) {
    const extraHoriz =
      cats[3].reconciledDays > 0 ? '，兼顾横向技术咨询与研制合同按期履约' : '';
    researchBody = `保障纵向科研课题关键节点推进、专家论证与阶段成果高质量交付${extraHoriz}`;
  } else if (cats[3].reconciledDays > 0 || cats[4].reconciledDays > 0) {
    researchBody = '推进横向技术研发与咨询服务合同高质量履约交付';
  } else {
    researchBody = '围绕中心重点科研方向推进关键技术研究与任务攻关';
  }

  let supportStdBody: string;
  if (cats[5].reconciledDays > 0 && cats[7].reconciledDays > 0) {
    supportStdBody =
      '以高质量调研报告、政策支撑材料与技术标准研制支撑上级部门及所内重点任务';
  } else if (cats[5].reconciledDays > 0) {
    supportStdBody =
      '以高质量行业研究报告与专项支撑材料服务上级主管部门及所内重点工作';
  } else if (cats[7].reconciledDays > 0) {
    supportStdBody = '扎实推进国家标准、团体标准及行业白皮书研制与配套支撑工作';
  } else {
    supportStdBody = '以规范化技术材料与专题研究成果支撑所内重点业务布局';
  }

  const platformBody =
    cats[6].reconciledDays > 0
      ? '以产业数据平台、专业评价软件与数字化科研工具链建设提升团队科研与情报工作的效率、质量与可复用性'
      : '持续完善科研方法沉淀、跨项目协同保障与成果转化支撑体系';

  const orderedBodies =
    roleFocus === 'support_std'
      ? [supportStdBody, researchBody, platformBody]
      : roleFocus === 'platform_mgmt'
        ? [platformBody, researchBody, supportStdBody]
        : [researchBody, supportStdBody, platformBody];

  const clauses = orderedBodies.map((body, idx) => `${CN_ORDINALS[idx]}${body}`);

  let focusPhrase =
    roleFocus === 'research'
      ? '聚焦“关键核心技术攻关、项目高质量履约与科研成果沉淀”开展工作'
      : roleFocus === 'support_std'
        ? '聚焦“行业政策支撑、技术标准研制与专项研究服务”开展工作'
        : roleFocus === 'platform_mgmt'
          ? '聚焦“科研数字化平台建设、工具链研发迭代与公共支撑保障”开展工作'
          : '聚焦“科研攻关、行业支撑与平台工具链能力建设”开展工作';

  if (roleFocus === 'balanced' && priorBaseline?.annualGoalsOverview) {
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
  roleFocus: RoleFocusOption = 'balanced',
): string {
  const cats = ledgerCore.categories;
  const byBucket = new Map<ThemeBucketId, string>();
  if (
    resolveCategoryReconciledCentiDays(cats[1]) > 0 ||
    resolveCategoryReconciledCentiDays(cats[2]) > 0
  ) {
    byBucket.set('long', '纵向科研项目攻关');
  }
  if (
    resolveCategoryReconciledCentiDays(cats[3]) > 0 ||
    resolveCategoryReconciledCentiDays(cats[4]) > 0
  ) {
    byBucket.set('horiz', '横向技术咨询交付');
  }
  if (resolveCategoryReconciledCentiDays(cats[5]) > 0) {
    byBucket.set('support', '行业政策与专项材料支撑');
  }
  if (resolveCategoryReconciledCentiDays(cats[6]) > 0) {
    byBucket.set('platform', '数字化平台与工具链建设');
  }
  if (resolveCategoryReconciledCentiDays(cats[7]) > 0) {
    byBucket.set('std', '技术标准研制');
  }

  const bucketOrder = THEME_BUCKET_ORDER_BY_FOCUS[roleFocus];
  const activeThemes = bucketOrder
    .map((b) => byBucket.get(b))
    .filter((x): x is string => Boolean(x));

  if (activeThemes.length === 0) {
    activeThemes.push('部门重点科研与综合业务支撑');
  }

  const mainline = activeThemes.slice(0, 4).join('、');
  const rangeLabel = formatCoveredMonthsRange(ledgerCore.coveredMonths);
  const daysStr = formatWorkdays(
    ledgerCore.totalAnnualDays,
    ledgerCore.totalAnnualCentiDays,
  );

  return `${ledgerCore.meta.year}年，围绕${mainline}主线并行推进年度工作，${rangeLabel}累计工作量 ${daysStr} 天。`;
}

function synthesizeReportOverviewPillars(
  ledgerCore: Omit<CanonicalAnnualLedger, 'document'>,
  roleFocus: RoleFocusOption = 'balanced',
): string {
  const cats = ledgerCore.categories;
  const byBucket = new Map<ThemeBucketId, string>();

  const summarizeProjs = (projs: CanonicalProject[], limit = 3): string =>
    projs
      .slice(0, limit)
      .map((p) => p.shortCode || p.canonicalName)
      .join('、');

  if (
    resolveCategoryReconciledCentiDays(cats[1]) > 0 ||
    resolveCategoryReconciledCentiDays(cats[2]) > 0
  ) {
    const pList = [...cats[1].projects, ...cats[2].projects];
    const detail = pList.length > 0 ? `（${summarizeProjs(pList, 4)}）` : '';
    byBucket.set('long', `纵向科研任务的持续推进与阶段性节点交付${detail}`);
  }

  if (
    resolveCategoryReconciledCentiDays(cats[3]) > 0 ||
    resolveCategoryReconciledCentiDays(cats[4]) > 0
  ) {
    const pList = [...cats[3].projects, ...cats[4].projects];
    const detail = pList.length > 0 ? `（${summarizeProjs(pList, 3)}）` : '';
    byBucket.set('horiz', `横向技术咨询与研究报告按期履约交付${detail}`);
  }

  if (resolveCategoryReconciledCentiDays(cats[5]) > 0) {
    const detail =
      cats[5].projects.length > 0
        ? `（${summarizeProjs(cats[5].projects, 3)}）`
        : '';
    byBucket.set(
      'support',
      `完成上级部门与所内行业调研及专项支撑材料编制${detail}`,
    );
  }

  if (resolveCategoryReconciledCentiDays(cats[6]) > 0) {
    const detail =
      cats[6].projects.length > 0
        ? `（${summarizeProjs(cats[6].projects, 5)}等）`
        : '';
    byBucket.set(
      'platform',
      `推进产业数据底座、专业评价软件研发迭代与平台安全运维${detail}`,
    );
  }

  if (resolveCategoryReconciledCentiDays(cats[7]) > 0) {
    const detail =
      cats[7].projects.length > 0
        ? `（${summarizeProjs(cats[7].projects, 3)}）`
        : '';
    byBucket.set(
      'std',
      `开展技术标准草案研制、答辩支撑与标准化辅助工具开发${detail}`,
    );
  }

  const pillars = THEME_BUCKET_ORDER_BY_FOCUS[roleFocus]
    .map((b) => byBucket.get(b))
    .filter((x): x is string => Boolean(x));

  if (pillars.length === 0 && resolveCategoryReconciledCentiDays(cats[8]) > 0) {
    pillars.push('完成部门日常科研管理、总结归档及综合协调支撑任务');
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
  explicitSelectedProjects?: ReadonlyArray<CanonicalProject>,
): string {
  const candidates =
    explicitSelectedProjects !== undefined
      ? explicitSelectedProjects.filter((p) =>
          p.categoryId === 5 || p.categoryId === 7 || p.categoryId === 8,
        )
      : selectFlagshipSupportProjects(ledgerCore);

  if (candidates.length === 0) {
    return '（1）支撑类：围绕部门主责业务方向，高质量完成专项调研、技术材料编制及综合业务支撑工作。';
  }

  const clauses = candidates.slice(0, 4).map((p) => {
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
  explicitSelectedProjects?: ReadonlyArray<CanonicalProject>,
): string {
  let candidates: CanonicalProject[];
  if (explicitSelectedProjects !== undefined) {
    candidates = explicitSelectedProjects.filter(
      (p) =>
        p.categoryId === 1 ||
        p.categoryId === 2 ||
        p.categoryId === 3 ||
        p.categoryId === 4 ||
        p.categoryId === 6,
    );
  } else {
    const usedSupportIds = new Set(
      selectFlagshipSupportProjects(ledgerCore).map((p) => p.projectId),
    );
    const rawPool = [
      ...ledgerCore.categories[6].projects,
      ...ledgerCore.categories[1].projects,
      ...ledgerCore.categories[3].projects,
    ].sort((a, b) => b.totalDays - a.totalDays);
    const deduped = rawPool.filter((p) => !usedSupportIds.has(p.projectId));
    candidates = deduped.length > 0 ? deduped : rawPool;
  }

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

function resolveCategoryReconciledCentiDays(catLedger: CategoryLedger | undefined): CentiDays {
  if (!catLedger) return 0;
  return (
    resolveCentiDaysFromNumberOrCenti(
      catLedger.reconciledCentiDays,
      catLedger.reconciledDays,
    ) ?? 0
  );
}

function synthesizeCategoryIntro(
  catLedger: CategoryLedger,
  ledgerCore: Omit<CanonicalAnnualLedger, 'document'>,
): string | undefined {
  const cid = catLedger.categoryId;
  const catCenti = resolveCategoryReconciledCentiDays(catLedger);
  // 0 天空类别严格返回 undefined，绝不输出 "无"
  if (catCenti <= 0 && catLedger.projects.length === 0) {
    return undefined;
  }

  const projCount = catLedger.projects.length;
  const daysStr = formatCentiDays(catCenti);

  // 仅有调整工时的分类如实说明未列明项目，不虚报事项数
  if (projCount === 0) {
    return `围绕${catLedger.categoryName}主责方向，本年度有效列明事项0项，账面核定未单列项目调整工时${daysStr}天。`;
  }

  switch (cid) {
    case 1: {
      const doneCount = catLedger.projects.filter(
        (p) => p.currentPhase === '验收交付',
      ).length;
      const ongoingCount = Math.max(0, projCount - doneCount);
      if (doneCount > 0 && ongoingCount > 0) {
        return `围绕纵向科研课题攻关主责方向，参与执行纵向项目${projCount}项（其中推进结题/绩效评价验收${doneCount}项，持续推进课题研究攻关${ongoingCount}项，核定工时${daysStr}天），各项目均按计划完成年度执行任务。`;
      }
      if (doneCount > 0) {
        return `围绕纵向科研课题攻关主责方向，参与执行纵向项目${projCount}项（核定工时${daysStr}天），均按节点推进结题验收与绩效评价，完成年度执行任务。`;
      }
      return `围绕纵向科研课题攻关主责方向，参与执行纵向项目${projCount}项（核定工时${daysStr}天），各课题均按计划推进技术研究并完成年度阶段执行任务。`;
    }
    case 2:
      return `围绕纵向科研项目立项主责方向，参与纵向项目申报论证${projCount}项（核定工时${daysStr}天），围绕指南技术方向完成需求梳理与申报材料编制。`;
    case 3: {
      const count = ledgerCore.meta.horizontalContractCount ?? projCount;
      let revenueWan = ledgerCore.meta.horizontalRevenueWan;
      if (revenueWan === undefined) {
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
        return `围绕横向技术服务主责方向，参与执行横向项目${count}项，累计横向收入${formatWorkdays(revenueWan)}万元（核定工时${daysStr}天），按合同节点高质量完成研究与报告编制交付。`;
      }
      return `围绕横向技术服务主责方向，参与执行横向项目${count}项（核定工时${daysStr}天），按合同技术要求完成专题研究与报告交付任务。`;
    }
    case 4:
      return `围绕横向技术策划与需求拓展主责方向，推进横向项目策划${projCount}项（核定工时${daysStr}天），围绕企业技术需求完成方案设计与合作对接。`;
    case 5:
      return `围绕上级主管部门及所内专项任务主责方向，累计推进重点支撑事项${projCount}项（核定工时${daysStr}天）。`;
    case 6:
      return `围绕科研数字化系统研发与公共服务平台安全运行主责方向，统筹推进软件研发迭代与平台运维事项${projCount}项（核定工时${daysStr}天）。`;
    case 7:
      return `围绕技术标准研制与标准化支撑主责方向，全年参与技术标准研制、答辩支撑及配套工具建设事项${projCount}项（核定工时${daysStr}天）。`;
    case 8:
      return `围绕部门综合事务与日常科研协同方向，全年推进其他有效事项${projCount}项（核定工时${daysStr}天）。`;
    default:
      return undefined;
  }
}

function buildFallbackNonProjectSegment(
  catLedger: CategoryLedger,
): RevisionSegment {
  const cid = catLedger.categoryId;
  const catCenti = resolveCategoryReconciledCentiDays(catLedger);
  const daysStr = formatCentiDays(catCenti);
  const spanSignature = `cat_adj:${cid}`;
  const clauseCore = `本类别账面记录未列明具体项目的核定调整工时${daysStr}天，原月报未填报单列事项明细`;
  const text = `${clauseCore}。`;
  const concise = `未列明具体项目的核定调整工时${daysStr}天。`;

  return {
    segmentId: `seg-cat${cid}-general`,
    categoryId: cid,
    role: 'category_adjustment',
    spanSignature,
    titlePrefix: '',
    insertedFinalText: text,
    conciseFinalText: concise,
    rawConcatFallbackText: text,
    mode: 'accepted',
    clauses: [
      {
        clauseId: `cl:category_adjustment:synthesized:0:${spanSignature}`,
        originKind: 'synthesized',
        clauseText: clauseCore,
        sourceSpanIds: [],
        anchors: [],
      },
    ],
    provenance: [],
    aliasesMerged: [],
    phaseBadge: '持续运维(全年)',
    rationale: `如实记录${catLedger.fullLabel}未列明具体项目之核定调整工时（${daysStr}天），不伪造项目业绩，支持人工审改。`,
  };
}

const SELF_EVAL_TAG_CLAUSES: Record<SelfEvalTagOption, string> = {
  duty_owner:
    '恪守岗位主责主业，坚持关键科研与支撑任务闭环管理及节点按期交付，保持高度责任担当',
  quality_secrecy:
    '严格执行科研质量管理、安全保密与数据合规制度，确保研究过程记录完整与证据链可追溯',
  cross_team:
    '注重跨课题组、跨部门及外部合作单位高效协同沟通，主动支撑团队重点专项攻关',
  deep_innovation:
    '聚焦行业共性痛点持续开展研究方法创新、关键技术攻关与数字化工具沉淀，提升科研创新效能',
};

const EFFORT_TAG_CLAUSES: Record<SelfEvalTagOption, string> = {
  duty_owner:
    '进一步强化多线并行任务下的关键路径统筹与里程碑闭环管控，确保重点项目按期高质量履约',
  quality_secrecy:
    '持续压实科研质量、安全保密与数据治理规范要求，提升技术报告与系统平台的一次交付通过率',
  cross_team:
    '深化跨部门、跨单位需求协同与前期口径对齐机制，提升复杂专项任务的协同响应效率',
  deep_innovation:
    '围绕关键技术攻关与科研数字化方法创新持续深耕，推动高价值专利、标准与工程化平台成果转化',
};

function synthesizeSelfEvaluationWithTags(
  baseText: string,
  tags?: ReadonlyArray<SelfEvalTagOption>,
): string {
  const uniqueTags = Array.from(
    new Set((tags ?? []).filter((t): t is SelfEvalTagOption => t in SELF_EVAL_TAG_CLAUSES)),
  );
  if (uniqueTags.length === 0) {
    return baseText;
  }
  const tagSummary = uniqueTags.map((t) => SELF_EVAL_TAG_CLAUSES[t]).join('；');
  const trimmedBase = baseText.trim().replace(/^本人在年度工作执行中/, '在具体业务实践中，');
  return ensureSentencePeriod(`本人在年度工作执行中，${tagSummary}。${trimmedBase}`);
}

function synthesizeEffortDirectionsWithPresets(
  baseText: string,
  tags?: ReadonlyArray<SelfEvalTagOption>,
  nextYearMotto?: NextYearMotto,
): string {
  const uniqueTags = Array.from(
    new Set((tags ?? []).filter((t): t is SelfEvalTagOption => t in EFFORT_TAG_CLAUSES)),
  );
  let body = baseText.trim();
  if (uniqueTags.length > 0) {
    const extraClauses = uniqueTags.map((t) => EFFORT_TAG_CLAUSES[t]).join('；');
    body = ensureSentencePeriod(`${extraClauses}。同时，${body}`);
  }
  if (nextYearMotto) {
    return ensureSentencePeriod(`下一年度将围绕“${nextYearMotto}”工作方针，${body}`);
  }
  return body;
}

function hasExplicitDocFieldOverride(
  docFieldOverrides: Record<string, string | undefined> | undefined,
  key: string,
): docFieldOverrides is Record<string, string | undefined> {
  return Boolean(
    docFieldOverrides &&
      Object.prototype.hasOwnProperty.call(docFieldOverrides, key) &&
      docFieldOverrides[key] !== undefined,
  );
}

const appliedSynthesisOptionsByDoc = new WeakMap<
  SynthesizedAssessmentDoc,
  SynthesisDocumentOptions | undefined
>();

function deepFreezeSnapshot<T>(value: T): T {
  if (value === null || typeof value !== 'object') {
    return value;
  }
  if (Array.isArray(value)) {
    for (const item of value) {
      deepFreezeSnapshot(item);
    }
  } else {
    for (const prop of Object.values(value as Record<string, unknown>)) {
      deepFreezeSnapshot(prop);
    }
  }
  return Object.freeze(value);
}

// ============================================================================
// 6. 顶层年度考核表合成与统一台账装配导出函数
// ============================================================================

export function synthesizeAssessmentDocument(
  ledgerCore: Omit<CanonicalAnnualLedger, 'document'>,
  priorBaseline?: PriorDocxBaseline | null,
  llmPatch?: LlmSynthesisPatch | null,
  options?: SynthesisDocumentOptions,
): SynthesizedAssessmentDoc {
  const allFixes: LinterFixRecord[] = [];
  const docFieldOverrides = options?.docFieldOverrides;
  const quickSelections = options?.quickSelections;
  const roleFocus: RoleFocusOption = quickSelections?.roleFocus ?? 'balanced';
  const proseVerbosity: ProseVerbosityOption =
    quickSelections?.proseVerbosity ?? 'full_preserve';

  // T10: 禁用一切自动润色、敏感词改写或标点篡改；保持原文逐字输出
  const applyLint = (raw: string): string => raw;

  const allProjectsById = new Map<string, CanonicalProject>();
  for (const p of ledgerCore.projects) {
    allProjectsById.set(p.projectId, p);
  }
  for (const def of ITEI_CATEGORIES) {
    for (const p of ledgerCore.categories[def.id]?.projects ?? []) {
      allProjectsById.set(p.projectId, p);
    }
  }

  const explicitFlagshipProjects: CanonicalProject[] | undefined =
    quickSelections?.flagshipProjectIds !== undefined
      ? Array.from(new Set(quickSelections.flagshipProjectIds))
          .map((id) => allProjectsById.get(id))
          .filter((p): p is CanonicalProject => p !== undefined)
      : undefined;

  const coverYear = ledgerCore.meta.year;
  // T04: 仅保留显式传入或首屏手填的姓名与部门，不回填模板/旧基线/默认部门与默认职称
  const employeeName =
    hasExplicitDocFieldOverride(docFieldOverrides, 'employeeName')
      ? docFieldOverrides.employeeName!.trim()
      : ledgerCore.meta.employeeName.trim();
  const department =
    hasExplicitDocFieldOverride(docFieldOverrides, 'department')
      ? docFieldOverrides.department!.trim()
      : ledgerCore.meta.department.trim();
  const jobTitle =
    hasExplicitDocFieldOverride(docFieldOverrides, 'jobTitle')
      ? docFieldOverrides.jobTitle!.trim()
      : (quickSelections?.jobTitleOverride?.trim() ?? ledgerCore.meta.jobTitle.trim());

  // T10: 所有非执行章节严格留空（仅保留显式 docFieldOverrides），绝不生成预设模板文案或悬挂前缀
  const goalsOverview = hasExplicitDocFieldOverride(docFieldOverrides, 'goalsOverview')
    ? docFieldOverrides.goalsOverview!.trim()
    : '';

  const categoryGoals = {} as Record<ITEICategoryId, string>;
  for (const def of ITEI_CATEGORIES) {
    const goalKey = `categoryGoals:${def.id}`;
    categoryGoals[def.id] =
      def.includedInAnnualGoals && hasExplicitDocFieldOverride(docFieldOverrides, goalKey)
        ? docFieldOverrides[goalKey]!.trim()
        : '';
  }

  const reportOverviewIntro = hasExplicitDocFieldOverride(
    docFieldOverrides,
    'reportOverviewIntro',
  )
    ? docFieldOverrides.reportOverviewIntro!.trim()
    : '';

  const reportOverviewPillars = hasExplicitDocFieldOverride(
    docFieldOverrides,
    'reportOverviewPillars',
  )
    ? docFieldOverrides.reportOverviewPillars!.trim()
    : '';

  const flagshipSupportAchievements = hasExplicitDocFieldOverride(
    docFieldOverrides,
    'flagshipSupportAchievements',
  )
    ? docFieldOverrides.flagshipSupportAchievements!.trim()
    : '';

  const flagshipTechAchievements = hasExplicitDocFieldOverride(
    docFieldOverrides,
    'flagshipTechAchievements',
  )
    ? docFieldOverrides.flagshipTechAchievements!.trim()
    : '';

  // （二）3. 工作执行情况（8大类别导语与原样/人工合并段落）
  const categoryExecutionIntro: Partial<Record<ITEICategoryId, string>> = {};
  const categorySegments = {} as Record<ITEICategoryId, RevisionSegment[]>;

  for (const def of ITEI_CATEGORIES) {
    const cid = def.id;
    const catLedger = ledgerCore.categories[cid];
    const introFieldKey = `categoryIntro:${cid}`;
    const hasDocIntroOverride = hasExplicitDocFieldOverride(docFieldOverrides, introFieldKey);

    const introOverrideRec = lookupExactSegmentOverride({
      segmentOverrides: options?.segmentOverrides,
      accountScope: options?.accountScope,
      yearKey: options?.yearKey,
      sessionEpoch: options?.sessionEpoch,
      role: 'category_intro',
      spanSignature: `cat_intro:${cid}`,
      categoryId: cid,
    });

    if (hasDocIntroOverride) {
      categoryExecutionIntro[cid] = docFieldOverrides[introFieldKey]!.trim();
    } else if (introOverrideRec) {
      categoryExecutionIntro[cid] = introOverrideRec.customText.trim();
    }

    // T10: 无实际条目时严格留空，不生成「未列明具体项目的核定调整工时」等占位段
    if (!catLedger || catLedger.projects.length === 0) {
      categorySegments[cid] = [];
      continue;
    }

    categorySegments[cid] = catLedger.projects.map((project, idx) => {
      const synthesizedProse = buildSynthesizedProjectProse(project, {
        sourceSpanIndex: ledgerCore.sourceSpanIndex,
        isScattered: false,
        proseVerbosity,
        applyLint,
      });
      const insertedFinalText = synthesizedProse.insertedFinalText;
      const conciseFinalText = synthesizedProse.conciseFinalText;
      const rawConcatFallbackText = buildRawConcatFallbackText(project);
      const autoClauses = synthesizedProse.clauses;
      const provenance = buildProjectProvenance(project, ledgerCore.sourceSpanIndex);
      const aliasesMerged = Array.from(
        new Set(project.aliases.map((a) => a.trim()).filter(Boolean)),
      );
      const phaseBadge = buildPhaseBadge(project);
      const rationale = buildProjectRationale(project, allProjectsById, false);

      const matchedOverride = lookupExactSegmentOverride({
        segmentOverrides: options?.segmentOverrides,
        accountScope: options?.accountScope,
        yearKey: options?.yearKey,
        sessionEpoch: options?.sessionEpoch,
        role: synthesizedProse.role,
        spanSignature: synthesizedProse.spanSignature,
        categoryId: cid,
      });

      const projCenti =
        resolveCentiDaysFromNumberOrCenti(project.totalCentiDays, project.totalDays) ?? 0;

      if (matchedOverride) {
        const hoursConflictWarning = detectHoursConflictWarning(
          matchedOverride.customText,
          projCenti,
        );
        const customClauses = buildCustomOverrideClauses({
          customText: matchedOverride.customText,
          autoClauses,
          segmentSourceSpanIds: synthesizedProse.actualSpanIds,
          role: synthesizedProse.role,
          spanSignature: synthesizedProse.spanSignature,
        });
        return {
          segmentId: `seg-cat${cid}-${idx + 1}-${project.projectId}`,
          projectId: project.projectId,
          categoryId: cid,
          role: synthesizedProse.role,
          spanSignature: synthesizedProse.spanSignature,
          titlePrefix: synthesizedProse.titlePrefix,
          insertedFinalText,
          conciseFinalText,
          rawConcatFallbackText,
          mode: 'custom',
          customText: matchedOverride.customText,
          hasCustomOverride: true,
          ...(hoursConflictWarning ? { hoursConflictWarning } : {}),
          clauses: customClauses,
          provenance,
          aliasesMerged,
          phaseBadge,
          rationale,
        };
      }

      return {
        segmentId: `seg-cat${cid}-${idx + 1}-${project.projectId}`,
        projectId: project.projectId,
        categoryId: cid,
        role: synthesizedProse.role,
        spanSignature: synthesizedProse.spanSignature,
        titlePrefix: synthesizedProse.titlePrefix,
        insertedFinalText,
        conciseFinalText,
        rawConcatFallbackText,
        mode: 'accepted',
        clauses: autoClauses,
        provenance,
        aliasesMerged,
        phaseBadge,
        rationale,
      };
    });
  }

  // （三）自我评价及努力方向 & （四）意见建议 — T10 严格留空（仅显式覆写时输出）
  const selfEvaluation = hasExplicitDocFieldOverride(docFieldOverrides, 'selfEvaluation')
    ? docFieldOverrides.selfEvaluation!.trim()
    : '';
  const effortDirections = hasExplicitDocFieldOverride(docFieldOverrides, 'effortDirections')
    ? docFieldOverrides.effortDirections!.trim()
    : '';
  const suggestions = hasExplicitDocFieldOverride(docFieldOverrides, 'suggestions')
    ? docFieldOverrides.suggestions!.trim()
    : '';

  const doc: SynthesizedAssessmentDoc = {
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
  appliedSynthesisOptionsByDoc.set(doc, options);
  return doc;
}

export function buildFinalizedDocument(
  ledger: CanonicalAnnualLedger,
  options?: SynthesisDocumentOptions,
): FinalizedDocument {
  const needsFreshSynthesis = Boolean(
    options &&
      (options.quickSelections ||
        options.docFieldOverrides ||
        options.segmentOverrides ||
        options.scatteredProjectIds) &&
      appliedSynthesisOptionsByDoc.get(ledger.document) !== options,
  );
  const doc = needsFreshSynthesis
    ? synthesizeAssessmentDocument(ledger, null, null, options)
    : ledger.document;

  const allProjectsById = new Map<string, CanonicalProject>();
  for (const p of ledger.projects) {
    allProjectsById.set(p.projectId, p);
  }
  for (const def of ITEI_CATEGORIES) {
    for (const p of ledger.categories[def.id]?.projects ?? []) {
      allProjectsById.set(p.projectId, p);
    }
  }

  let resolvedFlagshipProjectIds: string[];
  if (options?.quickSelections?.flagshipProjectIds !== undefined) {
    resolvedFlagshipProjectIds = Array.from(
      new Set(options.quickSelections.flagshipProjectIds),
    ).filter((id) => allProjectsById.has(id));
  } else {
    const supportDefaults = selectFlagshipSupportProjects(ledger).map((p) => p.projectId);
    const supportSet = new Set(supportDefaults);
    const techPool = [
      ...(ledger.categories[6]?.projects ?? []),
      ...(ledger.categories[1]?.projects ?? []),
      ...(ledger.categories[3]?.projects ?? []),
    ]
      .sort((a, b) => b.totalDays - a.totalDays)
      .filter((p) => !supportSet.has(p.projectId))
      .slice(0, 3)
      .map((p) => p.projectId);
    resolvedFlagshipProjectIds = Array.from(new Set([...supportDefaults, ...techPool]));
  }

  const categories = {} as Record<ITEICategoryId, FinalizedCategoryBlock>;
  const orderedCategoryBlocks: FinalizedCategoryBlock[] = [];

  for (const def of ITEI_CATEGORIES) {
    const cid = def.id;
    const catLedger = ledger.categories[cid];
    const catReconciledCenti = resolveCategoryReconciledCentiDays(catLedger);
    const nonProjectAdjCenti =
      resolveCentiDaysFromNumberOrCenti(
        catLedger?.nonProjectAdjustmentCentiDays,
        catLedger?.nonProjectDaysAdjustment,
      ) ?? 0;

    const rawSegments = doc.categorySegments[cid] ?? [];
    const finalizedSegments: FinalizedSegmentSnapshot[] = rawSegments.map((seg) => {
      const proj = seg.projectId ? allProjectsById.get(seg.projectId) : undefined;
      const role: SegmentRoleKind = seg.role ?? 'project';
      const isCustomOverridden = Boolean(
        seg.mode === 'custom' && (seg.hasCustomOverride || seg.customText !== undefined),
      );
      const resolvedBodyText = resolveActiveSegmentText(seg);
      let renderedFullText = '';
      if (resolvedBodyText.length > 0) {
        const indexPrefix = seg.listIndexLabel ?? '';
        const bodyWithTitle =
          seg.titlePrefix && resolvedBodyText.startsWith(seg.titlePrefix)
            ? resolvedBodyText
            : `${seg.titlePrefix}${resolvedBodyText}`;
        renderedFullText = `${indexPrefix}${bodyWithTitle}`;
      }

      const segReconciledCenti = proj
        ? (resolveCentiDaysFromNumberOrCenti(proj.totalCentiDays, proj.totalDays) ?? 0)
        : role === 'category_adjustment'
          ? nonProjectAdjCenti || catReconciledCenti
          : 0;

      const activeMonths = proj
        ? [...proj.activeMonths].sort((a, b) => a - b)
        : Array.from(new Set(seg.provenance.map((p) => p.month))).sort((a, b) => a - b);

      const decodedSigSpans =
        seg.spanSignature && normalizeOverrideLookupRole(role) === 'project'
          ? parseSpanSignature(seg.spanSignature)
          : [];
      const sourceSpanIds =
        decodedSigSpans.length > 0
          ? decodedSigSpans
          : proj
            ? proj.allSourceSpanIds.filter(
                (sid) => !isPlanSpanId(sid, ledger.sourceSpanIndex),
              )
            : Array.from(new Set(seg.provenance.map((p) => p.spanId).filter(Boolean)));

      const spanSignature =
        seg.spanSignature ??
        (role === 'category_adjustment'
          ? `cat_adj:${cid}`
          : role === 'category_intro'
            ? `cat_intro:${cid}`
            : computeSpanSignature(sourceSpanIds));

      const clonedClauses: ClauseProvenance[] = (seg.clauses ?? []).map((cl) => ({
        clauseId: cl.clauseId,
        originKind: cl.originKind,
        clauseText: cl.clauseText,
        ...(cl.bodyStart !== undefined ? { bodyStart: cl.bodyStart } : {}),
        ...(cl.bodyEnd !== undefined ? { bodyEnd: cl.bodyEnd } : {}),
        sourceSpanIds: [...cl.sourceSpanIds],
        anchors: cl.anchors.map((a) => ({
          spanId: a.spanId,
          rawStart: a.rawStart,
          rawEnd: a.rawEnd,
        })),
      }));

      return {
        segmentId: seg.segmentId,
        ...(seg.projectId ? { entityId: seg.projectId } : {}),
        categoryId: cid,
        role,
        spanSignature,
        ...(seg.listIndexLabel ? { listIndexLabel: seg.listIndexLabel } : {}),
        titlePrefix: seg.titlePrefix,
        resolvedBodyText,
        renderedFullText,
        isCustomOverridden,
        ...(seg.hoursConflictWarning
          ? { hoursConflictWarning: seg.hoursConflictWarning }
          : {}),
        reconciledCentiDays: segReconciledCenti,
        activeMonths,
        ...(proj ? { startPhase: proj.startPhase, currentPhase: proj.currentPhase } : {}),
        clauses: clonedClauses,
        sourceSpanIds,
      };
    });

    const introText = doc.categoryExecutionIntro[cid];
    const block: FinalizedCategoryBlock = {
      categoryId: cid,
      categoryName: catLedger?.categoryName ?? def.name,
      fullLabel: catLedger?.fullLabel ?? def.fullLabel,
      reconciledCentiDays: catReconciledCenti,
      nonProjectAdjustmentCentiDays: nonProjectAdjCenti,
      ...(catLedger?.sharePermille !== undefined
        ? { sharePermille: catLedger.sharePermille }
        : {}),
      validItemCount: catLedger?.projects.length ?? 0,
      ...(introText !== undefined ? { introText } : {}),
      segments: finalizedSegments,
    };

    categories[cid] = block;
    orderedCategoryBlocks.push(block);
  }

  const totalAnnualCentiDays =
    resolveCentiDaysFromNumberOrCenti(
      ledger.totalAnnualCentiDays,
      ledger.totalAnnualDays,
    ) ?? 0;

  const yearKey: YearKey =
    options?.yearKey ?? (`year:${ledger.meta.year}` as YearKey);

  const snapshot: FinalizedDocument = {
    documentRevision: options?.documentRevision ?? 1,
    accountScope: options?.accountScope ?? 'default',
    yearKey,
    sessionEpoch: options?.sessionEpoch ?? 1,
    sourceManifestHash: options?.sourceManifestHash ?? null,
    coverYear: doc.coverYear,
    employeeName: doc.employeeName,
    department: doc.department,
    jobTitle: doc.jobTitle,
    coveredMonths: [...ledger.coveredMonths],
    missingMonths: [...ledger.missingMonths],
    totalAnnualCentiDays,
    goalsOverview: doc.goalsOverview,
    categoryGoals: { ...doc.categoryGoals },
    reportOverviewIntro: doc.reportOverviewIntro,
    reportOverviewPillars: doc.reportOverviewPillars,
    flagshipProjectIds: resolvedFlagshipProjectIds,
    flagshipSupportAchievements: doc.flagshipSupportAchievements,
    flagshipTechAchievements: doc.flagshipTechAchievements,
    categoryExecutionIntro: { ...doc.categoryExecutionIntro },
    categories,
    orderedCategoryBlocks,
    selfEvaluation: doc.selfEvaluation,
    effortDirections: doc.effortDirections,
    suggestions: doc.suggestions,
    nextYearMotto: options?.quickSelections?.nextYearMotto ?? '',
  };

  return deepFreezeSnapshot(snapshot);
}

export function assembleCanonicalLedger(
  ledgerCore: Omit<CanonicalAnnualLedger, 'document'>,
  priorBaseline?: PriorDocxBaseline | null,
  llmPatch?: LlmSynthesisPatch | null,
  options?: SynthesisDocumentOptions,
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
    options,
  );

  return {
    ...normalizedCore,
    document,
  };
}
