/**
 * 单一权威项目实体分区（EntityPartitionState）、人工归口优先级、原子合拆与 30 步撤销重做状态机
 */

import {
  type AppliedCandidateSnapshot,
  type ArbitrationItem,
  type CanonicalAnnualLedger,
  type CentiDays,
  type DisambiguatedCluster,
  type DisambiguationResult,
  type EntityPartitionState,
  type EntityRecord,
  type ITEICategoryId,
  type IdentitySlots,
  type IngestionBundle,
  type PriorDocxBaseline,
  type ProperNameMergeCandidate,
  type RawWorkItem,
  type SourceSpanId,
  type UserMetaSupplement,
} from './contract';
import { computeArbitrationEvidenceFingerprint } from './accountStore';
import { checkGroupIdentityConflict, extractIdentitySlots } from './disambiguate';
import { reconcileAnnualLedger } from './reconcile';
import { WorkdayConservationError } from './workdays';

export { computeArbitrationEvidenceFingerprint };

export const DEFAULT_MAX_HISTORY_STEPS = 30;

export function canonicalCannotLinkPair(spanA: SourceSpanId, spanB: SourceSpanId): string {
  return spanA <= spanB ? `${spanA}::${spanB}` : `${spanB}::${spanA}`;
}

export function computeEntitySpanSignature(spanIds: ReadonlyArray<SourceSpanId>): string {
  const uniqueSorted = Array.from(
    new Set(spanIds.filter((s) => typeof s === 'string' && s.length > 0)),
  ).sort();
  return uniqueSorted.map((s) => `${s.length}:${s}`).join('|');
}

function fnv1aHash6(input: string): string {
  let hash = 0x811c9dc5;
  for (let i = 0; i < input.length; i += 1) {
    hash ^= input.charCodeAt(i);
    hash = Math.imul(hash, 0x01000193) >>> 0;
  }
  return (hash >>> 0).toString(16).padStart(8, '0').slice(0, 6);
}

function buildDeterministicEntityId(
  canonicalName: string,
  memberSpanIds: ReadonlyArray<SourceSpanId>,
  usedIds: ReadonlySet<string>,
): string {
  const slug = canonicalName
    .replace(/[^\u4e00-\u9fa5A-Za-z0-9]+/gu, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 18);
  const sigHash = fnv1aHash6(computeEntitySpanSignature(memberSpanIds));
  const base = `ent_${slug || 'item'}_${sigHash}`;
  let candidate = base;
  let suffix = 2;
  while (usedIds.has(candidate)) {
    candidate = `${base}_${suffix}`;
    suffix += 1;
  }
  return candidate;
}

interface RawSpanLookupMaps {
  actualById: Map<SourceSpanId, RawWorkItem>;
  planById: Map<SourceSpanId, RawWorkItem>;
  canonicalOrderById: Map<SourceSpanId, number>;
}

function parseCellRowNumber(cellRef: string, fallbackCat: ITEICategoryId): number {
  const m = cellRef.match(/^[A-Z]+(\d+)$/i);
  return m ? Number(m[1]) : 2 + fallbackCat;
}

function buildRawSpanLookup(bundle: IngestionBundle): RawSpanLookupMaps {
  const actualList: RawWorkItem[] = [];
  const planById = new Map<SourceSpanId, RawWorkItem>();

  for (const report of bundle.reports) {
    for (const pItem of report.planItems) {
      planById.set(pItem.spanId, pItem);
    }
    for (const aItem of report.actualItems) {
      if (aItem.section === 'plan') {
        planById.set(aItem.spanId, aItem);
      } else {
        actualList.push(aItem);
      }
    }
  }

  actualList.sort(
    (a, b) =>
      a.month - b.month ||
      (a.rowNumber ?? parseCellRowNumber(a.cellRef, a.categoryId)) -
        (b.rowNumber ?? parseCellRowNumber(b.cellRef, b.categoryId)) ||
      a.itemIndex - b.itemIndex ||
      a.spanId.localeCompare(b.spanId),
  );

  const actualById = new Map<SourceSpanId, RawWorkItem>();
  const canonicalOrderById = new Map<SourceSpanId, number>();
  actualList.forEach((item, idx) => {
    actualById.set(item.spanId, item);
    canonicalOrderById.set(item.spanId, idx);
  });

  return { actualById, planById, canonicalOrderById };
}

function sortSpanIdsByCanonicalOrder(
  spanIds: ReadonlyArray<SourceSpanId>,
  lookup?: RawSpanLookupMaps,
): SourceSpanId[] {
  const unique = Array.from(new Set(spanIds));
  if (!lookup) {
    return unique.sort();
  }
  return unique.sort((a, b) => {
    const oa = lookup.canonicalOrderById.get(a);
    const ob = lookup.canonicalOrderById.get(b);
    if (oa !== undefined && ob !== undefined && oa !== ob) {
      return oa - ob;
    }
    return a.localeCompare(b);
  });
}

function computeOrderedEntityIds(
  entitiesById: Record<string, EntityRecord>,
  lookup?: RawSpanLookupMaps,
): string[] {
  return Object.values(entitiesById)
    .sort((a, b) => {
      const firstA = a.memberSpanIds[0];
      const firstB = b.memberSpanIds[0];
      const ordA = firstA && lookup ? (lookup.canonicalOrderById.get(firstA) ?? 999999) : 999999;
      const ordB = firstB && lookup ? (lookup.canonicalOrderById.get(firstB) ?? 999999) : 999999;
      if (ordA !== ordB) return ordA - ordB;
      return a.entityId.localeCompare(b.entityId);
    })
    .map((e) => e.entityId);
}

/**
 * T13: 精确剥离合并标题前缀。
 * - 若 mergeTitle 为空，不删除任何原文前缀；
 * - 若 mergeTitle 非空（如 "设备管理"），仅当正文从第 0 字符起精确匹配 `${title}：` 或 `${title}:` 时省略该前缀；
 *   严格保留 "推进设备管理："、"设备管理一期：" 等非精确前缀。
 */
export function stripExactMergeTitlePrefix(text: string, mergeTitle?: string): string {
  const title = (mergeTitle ?? '').trim();
  if (!title) return text;
  const fullColonPrefix = `${title}：`;
  if (text.startsWith(fullColonPrefix)) {
    return text.slice(fullColonPrefix.length).trimStart();
  }
  const halfColonPrefix = `${title}:`;
  if (text.startsWith(halfColonPrefix)) {
    return text.slice(halfColonPrefix.length).trimStart();
  }
  return text;
}

/**
 * T13: 按原始实际工作项 1:1 构建默认原子分区（零自动合并、零同名归集、零残片丢弃、零推荐）。
 * 严格按 (month, rowNumber, itemIndex, spanId) 顺序排列。
 */
export function createAtomicEntityPartition(bundle: IngestionBundle): EntityPartitionState {
  const lookup = buildRawSpanLookup(bundle);
  const entitiesById: Record<string, EntityRecord> = {};
  const orderedSpanIds = sortSpanIdsByCanonicalOrder(
    Array.from(lookup.actualById.keys()),
    lookup,
  );
  for (const spanId of orderedSpanIds) {
    const item = lookup.actualById.get(spanId)!;
    const entityId = `atom_${spanId.replace(/[^a-zA-Z0-9_-]/g, '_')}`;
    const displayText = (item.cleanedText || item.rawText || '').trim();
    entitiesById[entityId] = {
      entityId,
      memberSpanIds: [spanId],
      canonicalName: displayText,
      aliases: [],
      categoryId: item.categoryId,
      observedCategories: [item.categoryId],
      planBridgeSpanIds: [],
      childEntityIds: [],
      confidence: 1,
      origin: 'initial',
      isProperName: false,
      manualNameLocked: false,
      manualCategoryLocked: false,
      rationale: '原始条目独立保留',
    };
  }
  return {
    entitiesById,
    orderedEntityIds: computeOrderedEntityIds(entitiesById, lookup),
    discardedSpanIds: [],
    cannotLinkPairs: [],
    manualCategoryBySpanSignature: {},
    manualNameBySpanSignature: {},
    rejectedCandidateIds: [],
    appliedCandidateSnapshots: {},
  };
}

function checkAllMemberSpansHardConflict(
  spanIds: ReadonlyArray<SourceSpanId>,
  identitySlotsBySpanId?: Record<SourceSpanId, IdentitySlots>,
  lookup?: RawSpanLookupMaps,
): { conflict: boolean; reasons: string[] } {
  if (spanIds.length < 2) {
    return { conflict: false, reasons: [] };
  }
  const slotsList: IdentitySlots[] = [];
  for (const sid of spanIds) {
    const existing = identitySlotsBySpanId?.[sid];
    if (existing) {
      slotsList.push(existing);
      continue;
    }
    const raw = lookup?.actualById.get(sid);
    if (raw) {
      slotsList.push(extractIdentitySlots(raw));
    }
  }
  if (slotsList.length < 2) {
    return { conflict: false, reasons: [] };
  }
  return checkGroupIdentityConflict(slotsList);
}

function hasCannotLinkWithinSpanSet(
  spanIds: ReadonlyArray<SourceSpanId>,
  cannotLinkSet: ReadonlySet<string>,
): boolean {
  if (cannotLinkSet.size === 0 || spanIds.length < 2) return false;
  for (let i = 0; i < spanIds.length; i += 1) {
    for (let j = i + 1; j < spanIds.length; j += 1) {
      if (cannotLinkSet.has(canonicalCannotLinkPair(spanIds[i], spanIds[j]))) {
        return true;
      }
    }
  }
  return false;
}

function cloneEntityRecord(rec: EntityRecord): EntityRecord {
  return {
    ...rec,
    memberSpanIds: [...rec.memberSpanIds],
    aliases: [...rec.aliases],
    observedCategories: [...rec.observedCategories],
    planBridgeSpanIds: [...rec.planBridgeSpanIds],
    childEntityIds: [...rec.childEntityIds],
  };
}

function clonePartitionState(state: EntityPartitionState): EntityPartitionState {
  const entitiesById: Record<string, EntityRecord> = {};
  for (const [id, rec] of Object.entries(state.entitiesById)) {
    entitiesById[id] = cloneEntityRecord(rec);
  }
  const appliedCandidateSnapshots: Record<string, AppliedCandidateSnapshot> = {};
  for (const [cid, snap] of Object.entries(state.appliedCandidateSnapshots)) {
    appliedCandidateSnapshots[cid] = {
      candidateId: snap.candidateId,
      resultingEntityId: snap.resultingEntityId,
      adoptedMemberSpanIds: [...snap.adoptedMemberSpanIds],
      previousEntities: snap.previousEntities.map(cloneEntityRecord),
    };
  }
  return {
    entitiesById,
    orderedEntityIds: [...state.orderedEntityIds],
    discardedSpanIds: [...state.discardedSpanIds],
    cannotLinkPairs: [...state.cannotLinkPairs],
    manualCategoryBySpanSignature: { ...state.manualCategoryBySpanSignature },
    manualNameBySpanSignature: Object.fromEntries(
      Object.entries(state.manualNameBySpanSignature).map(([k, v]) => [k, { ...v }]),
    ),
    rejectedCandidateIds: [...state.rejectedCandidateIds],
    appliedCandidateSnapshots,
  };
}

/**
 * 从消歧结果建立单一权威实体分区（默认采用未静默吞并的 `baseClusters`）
 */
export function createEntityPartitionFromDisambiguation(params: {
  bundle: IngestionBundle;
  disambiguation: DisambiguationResult;
}): EntityPartitionState {
  const { bundle, disambiguation } = params;
  const lookup = buildRawSpanLookup(bundle);
  const discardedSet = new Set<string>(disambiguation.discardedSpanIds);
  const sourceClusters = disambiguation.baseClusters ?? disambiguation.clusters;

  const entitiesById: Record<string, EntityRecord> = {};
  const ownerBySpanId = new Map<string, string>();

  for (const cluster of sourceClusters) {
    const memberSpanIds: SourceSpanId[] = [];
    for (const s of cluster.actualSpans) {
      if (s.section === 'plan' || lookup.planById.has(s.spanId)) {
        throw new WorkdayConservationError(
          1,
          `错误：计划区条目 ${s.spanId} 不得混入实际项目实体 ${cluster.projectId}。`,
          { spanId: s.spanId, entityId: cluster.projectId },
        );
      }
      if (discardedSet.has(s.spanId)) {
        continue;
      }
      if (ownerBySpanId.has(s.spanId)) {
        throw new WorkdayConservationError(
          1,
          `错误：来源条目 ${s.spanId} 在初始分区中被重复归属。`,
          { spanId: s.spanId, entityId: cluster.projectId },
        );
      }
      ownerBySpanId.set(s.spanId, cluster.projectId);
      memberSpanIds.push(s.spanId);
    }

    if (memberSpanIds.length === 0) continue;

    const sortedMembers = sortSpanIdsByCanonicalOrder(memberSpanIds, lookup);
    const isProper =
      disambiguation.identitySlotsBySpanId !== undefined
        ? sortedMembers.some((sid) => disambiguation.identitySlotsBySpanId?.[sid]?.isProperName)
        : true;

    entitiesById[cluster.projectId] = {
      entityId: cluster.projectId,
      memberSpanIds: sortedMembers,
      canonicalName: cluster.canonicalName,
      ...(cluster.shortCode ? { shortCode: cluster.shortCode } : {}),
      aliases: Array.from(new Set(cluster.aliases)),
      categoryId: cluster.primaryCategoryId,
      observedCategories: Array.from(new Set(cluster.observedCategories)).sort((a, b) => a - b),
      planBridgeSpanIds: cluster.planBridgeSpans.map((p) => p.spanId),
      ...(cluster.parentProjectId ? { parentEntityId: cluster.parentProjectId } : {}),
      childEntityIds: [...cluster.childProjectIds],
      confidence: cluster.confidence,
      origin: 'initial',
      isProperName: isProper,
      rationale: cluster.mergeRationale,
    };
  }

  for (const [spanId, item] of lookup.actualById.entries()) {
    if (discardedSet.has(spanId)) continue;
    if (!ownerBySpanId.has(spanId)) {
      throw new WorkdayConservationError(
        1,
        `错误：保留的实际来源条目 ${spanId} 未归属任何项目实体。`,
        { spanId, cellKey: `${item.month}:${item.categoryId}`, categoryId: item.categoryId },
      );
    }
  }

  return {
    entitiesById,
    orderedEntityIds: computeOrderedEntityIds(entitiesById, lookup),
    discardedSpanIds: Array.from(discardedSet),
    cannotLinkPairs: [],
    manualCategoryBySpanSignature: {},
    manualNameBySpanSignature: {},
    rejectedCandidateIds: [],
    appliedCandidateSnapshots: {},
  };
}

export function pruneInvalidatedArbitrationSelections(params: {
  arbitrations: ReadonlyArray<ArbitrationItem>;
  selectedOptions: Record<string, string>;
  confirmedArbitrations: Record<string, string>;
}): {
  selectedOptions: Record<string, string>;
  confirmedArbitrations: Record<string, string>;
  invalidatedIds: string[];
} {
  const arbById = new Map(params.arbitrations.map((a) => [a.id, a]));
  const nextSelected: Record<string, string> = {};
  const nextConfirmed: Record<string, string> = {};
  const invalidated = new Set<string>();

  const allKeys = new Set([
    ...Object.keys(params.selectedOptions),
    ...Object.keys(params.confirmedArbitrations),
  ]);

  for (const id of allKeys) {
    const arb = arbById.get(id);
    if (!arb) {
      invalidated.add(id);
      continue;
    }
    const currentFp = computeArbitrationEvidenceFingerprint(arb);
    const chosenOpt = params.selectedOptions[id];
    const savedFp = params.confirmedArbitrations[id];

    const optionInvalid =
      chosenOpt !== undefined && !arb.options.some((o) => o.optionId === chosenOpt);
    const fpInvalid = savedFp !== undefined && savedFp !== currentFp;

    if (optionInvalid || fpInvalid) {
      invalidated.add(id);
      continue;
    }

    if (chosenOpt !== undefined) {
      nextSelected[id] = chosenOpt;
    }
    if (savedFp !== undefined) {
      nextConfirmed[id] = savedFp;
    }
  }

  return {
    selectedOptions: nextSelected,
    confirmedArbitrations: nextConfirmed,
    invalidatedIds: Array.from(invalidated).sort(),
  };
}

/**
 * 选择工时口径或残片保留/剔除口径（仅影响对应原格或残片归属）
 */
export function selectPartitionArbitrationOption(params: {
  partition: EntityPartitionState;
  arbitrations: ReadonlyArray<ArbitrationItem>;
  selectedOptions: Record<string, string>;
  confirmedArbitrations?: Record<string, string>;
  arbitrationId: string;
  optionId: string;
  bundle: IngestionBundle;
}): {
  partition: EntityPartitionState;
  selectedOptions: Record<string, string>;
  confirmedArbitrations: Record<string, string>;
} {
  const nextPartition = clonePartitionState(params.partition);
  const nextSelected = { ...params.selectedOptions, [params.arbitrationId]: params.optionId };
  const nextConfirmed = { ...(params.confirmedArbitrations ?? {}) };
  const lookup = buildRawSpanLookup(params.bundle);

  const arb = params.arbitrations.find((a) => a.id === params.arbitrationId);
  if (arb) {
    nextConfirmed[arb.id] = computeArbitrationEvidenceFingerprint(arb);
    if (arb.kind === 'FRAGMENT_DISCARD') {
      const opt = arb.options.find((o) => o.optionId === params.optionId);
      const keep =
        params.optionId === 'keep' ||
        params.optionId.includes('keep') ||
        opt?.payload?.discard === false ||
        opt?.payload?.action === 'keep';
      const discardedSet = new Set(nextPartition.discardedSpanIds);
      const usedIds = new Set(Object.keys(nextPartition.entitiesById));

      for (const sid of arb.evidenceSpans) {
        if (keep) {
          discardedSet.delete(sid);
          const alreadyOwned = Object.values(nextPartition.entitiesById).some((e) =>
            e.memberSpanIds.includes(sid),
          );
          if (!alreadyOwned) {
            const raw = lookup.actualById.get(sid);
            if (raw) {
              const title =
                raw.extractedTitleHint?.trim() ||
                raw.cleanedText.trim() ||
                raw.rawText.trim() ||
                sid;
              const newId = buildDeterministicEntityId(title, [sid], usedIds);
              usedIds.add(newId);
              nextPartition.entitiesById[newId] = {
                entityId: newId,
                memberSpanIds: [sid],
                canonicalName: title,
                aliases: [title],
                categoryId: raw.categoryId,
                observedCategories: [raw.categoryId],
                planBridgeSpanIds: [],
                childEntityIds: [],
                confidence: 0.6,
                origin: 'initial',
                isProperName: false,
                rationale: '人工选择保留疑似残片条目',
              };
            }
          }
        } else {
          discardedSet.add(sid);
          for (const [eid, ent] of Object.entries(nextPartition.entitiesById)) {
            if (ent.memberSpanIds.includes(sid)) {
              const remaining = ent.memberSpanIds.filter((m) => m !== sid);
              if (remaining.length === 0) {
                delete nextPartition.entitiesById[eid];
              } else {
                ent.memberSpanIds = remaining;
              }
            }
          }
        }
      }

      nextPartition.discardedSpanIds = Array.from(discardedSet);
      nextPartition.orderedEntityIds = computeOrderedEntityIds(nextPartition.entitiesById, lookup);
    }
  }

  return {
    partition: nextPartition,
    selectedOptions: nextSelected,
    confirmedArbitrations: nextConfirmed,
  };
}

/**
 * 原位修改项目规范名与简称（记录精确 spanSignature 人工命名锁）
 */
export function renameEntity(
  partition: EntityPartitionState,
  entityId: string,
  nextName: { canonicalName: string; shortCode?: string },
): EntityPartitionState {
  const existing = partition.entitiesById[entityId];
  const trimmedName = nextName.canonicalName.trim();
  if (!existing || !trimmedName) return partition;

  const next = clonePartitionState(partition);
  const target = next.entitiesById[entityId];
  const trimmedShort = nextName.shortCode?.trim();
  target.canonicalName = trimmedName;
  if (nextName.shortCode !== undefined) {
    if (trimmedShort) {
      target.shortCode = trimmedShort;
    } else {
      delete target.shortCode;
    }
  }
  if (!target.aliases.includes(trimmedName)) {
    target.aliases.push(trimmedName);
  }
  target.manualNameLocked = true;

  const sig = computeEntitySpanSignature(target.memberSpanIds);
  next.manualNameBySpanSignature[sig] = {
    canonicalName: trimmedName,
    ...(target.shortCode ? { shortCode: target.shortCode } : {}),
  };

  return next;
}

/**
 * 原位修改项目八类归口（严格优先于旧 CATEGORY_DRIFT 仲裁推荐，不移动原格非项目调整工时）
 */
export function changeEntityCategory(
  partition: EntityPartitionState,
  entityId: string,
  nextCategoryId: ITEICategoryId,
  bundle?: IngestionBundle,
): EntityPartitionState {
  const existing = partition.entitiesById[entityId];
  if (!existing) return partition;

  const next = clonePartitionState(partition);
  const target = next.entitiesById[entityId];
  target.categoryId = nextCategoryId;
  target.manualCategoryLocked = true;

  const sig = computeEntitySpanSignature(target.memberSpanIds);
  next.manualCategoryBySpanSignature[sig] = nextCategoryId;

  const lookup = bundle ? buildRawSpanLookup(bundle) : undefined;
  next.orderedEntityIds = computeOrderedEntityIds(next.entitiesById, lookup);
  return next;
}

export type AdoptCandidateResult =
  | { ok: true; partition: EntityPartitionState; resultingEntityId: string }
  | {
      ok: false;
      partition: EntityPartitionState;
      reason:
        | 'ambiguous_competing_anchor'
        | 'rejected_candidate'
        | 'cannot_link_blocked'
        | 'hard_conflict'
        | 'insufficient_entities';
      details?: string[];
    };

/**
 * 采纳单条专名合并候选（校验硬冲突与 cannotLinkPairs，保留人工归口锁与回退快照）
 */
export function adoptMergeCandidate(
  partition: EntityPartitionState,
  candidate: ProperNameMergeCandidate,
  options?: {
    bundle?: IngestionBundle;
    identitySlotsBySpanId?: Record<SourceSpanId, IdentitySlots>;
  },
): AdoptCandidateResult {
  const hasAdoptedCompetingSibling = candidate.competingCandidateIds.some(
    (compId) =>
      compId !== candidate.candidateId &&
      partition.appliedCandidateSnapshots[compId] !== undefined,
  );
  if (hasAdoptedCompetingSibling) {
    return {
      ok: false,
      partition,
      reason: 'ambiguous_competing_anchor',
      details: ['与已采纳的互斥候选冲突'],
    };
  }
  if (partition.rejectedCandidateIds.includes(candidate.candidateId)) {
    return { ok: false, partition, reason: 'rejected_candidate' };
  }

  const candidateSpanSet = new Set(candidate.memberSpanIds);
  const matchedEntities: EntityRecord[] = [];
  for (const eid of partition.orderedEntityIds) {
    const ent = partition.entitiesById[eid];
    if (!ent) continue;
    if (
      candidate.entityIds.includes(eid) ||
      ent.memberSpanIds.some((sid) => candidateSpanSet.has(sid))
    ) {
      matchedEntities.push(ent);
    }
  }

  if (matchedEntities.length < 2) {
    return { ok: false, partition, reason: 'insufficient_entities' };
  }

  const lookup = options?.bundle ? buildRawSpanLookup(options.bundle) : undefined;
  const combinedSpanIds = sortSpanIdsByCanonicalOrder(
    matchedEntities.flatMap((e) => e.memberSpanIds),
    lookup,
  );

  const cannotLinkSet = new Set(partition.cannotLinkPairs);
  if (hasCannotLinkWithinSpanSet(combinedSpanIds, cannotLinkSet)) {
    return { ok: false, partition, reason: 'cannot_link_blocked' };
  }

  const hardConflict = checkAllMemberSpansHardConflict(
    combinedSpanIds,
    options?.identitySlotsBySpanId,
    lookup,
  );
  if (hardConflict.conflict) {
    return {
      ok: false,
      partition,
      reason: 'hard_conflict',
      details: hardConflict.reasons,
    };
  }
  if (!candidate.isAmbiguousCompetingAnchor && candidate.conflictReasons.length > 0) {
    return {
      ok: false,
      partition,
      reason: 'hard_conflict',
      details: [...candidate.conflictReasons],
    };
  }

  const next = clonePartitionState(partition);
  const previousEntities = matchedEntities.map(cloneEntityRecord);
  const combinedSig = computeEntitySpanSignature(combinedSpanIds);

  const lockedCatEntity = matchedEntities.find((e) => e.manualCategoryLocked);
  const manualCatFromSig = next.manualCategoryBySpanSignature[combinedSig];
  const resolvedCategoryId: ITEICategoryId =
    manualCatFromSig ?? lockedCatEntity?.categoryId ?? candidate.recommendedCategoryId;
  const hasManualCatLock = manualCatFromSig !== undefined || Boolean(lockedCatEntity);

  const lockedNameEntity = matchedEntities.find((e) => e.manualNameLocked);
  const manualNameFromSig = next.manualNameBySpanSignature[combinedSig];
  const resolvedCanonicalName =
    manualNameFromSig?.canonicalName ??
    lockedNameEntity?.canonicalName ??
    candidate.recommendedCanonicalName;
  const resolvedShortCode =
    manualNameFromSig?.shortCode ??
    lockedNameEntity?.shortCode ??
    candidate.recommendedShortCode;
  const hasManualNameLock = manualNameFromSig !== undefined || Boolean(lockedNameEntity);

  const primaryEntityId = matchedEntities[0].entityId;
  const matchedIdSet = new Set(matchedEntities.map((e) => e.entityId));
  const removedIdSet = new Set(matchedEntities.slice(1).map((e) => e.entityId));
  for (const rid of removedIdSet) {
    delete next.entitiesById[rid];
  }
  const inheritedParentEntityId = matchedEntities
    .map((e) => e.parentEntityId)
    .find((pid) => pid !== undefined && !matchedIdSet.has(pid) && next.entitiesById[pid] !== undefined);

  const mergedAliases = Array.from(
    new Set([
      resolvedCanonicalName,
      ...matchedEntities.flatMap((e) => [e.canonicalName, ...e.aliases]),
    ]),
  );
  const mergedObservedCats = Array.from(
    new Set([
      ...candidate.observedCategories,
      ...matchedEntities.flatMap((e) => e.observedCategories),
    ]),
  ).sort((a, b) => a - b);
  const mergedPlanBridges = Array.from(
    new Set([
      ...candidate.planBridgeSpanIds,
      ...matchedEntities.flatMap((e) => e.planBridgeSpanIds),
    ]),
  );
  const mergedChildIds = Array.from(
    new Set(
      matchedEntities
        .flatMap((e) => e.childEntityIds)
        .filter((cid) => cid !== primaryEntityId && next.entitiesById[cid] !== undefined),
    ),
  );

  next.entitiesById[primaryEntityId] = {
    entityId: primaryEntityId,
    memberSpanIds: combinedSpanIds,
    canonicalName: resolvedCanonicalName,
    ...(resolvedShortCode ? { shortCode: resolvedShortCode } : {}),
    aliases: mergedAliases,
    categoryId: resolvedCategoryId,
    observedCategories: mergedObservedCats,
    planBridgeSpanIds: mergedPlanBridges,
    ...(inheritedParentEntityId ? { parentEntityId: inheritedParentEntityId } : {}),
    childEntityIds: mergedChildIds,
    confidence: candidate.confidence,
    origin: 'candidate_adopted',
    isProperName: true,
    ...(hasManualNameLock ? { manualNameLocked: true } : {}),
    ...(hasManualCatLock ? { manualCategoryLocked: true } : {}),
    adoptedCandidateId: candidate.candidateId,
    rationale: candidate.rationale,
  };

  for (const ent of Object.values(next.entitiesById)) {
    if (ent.parentEntityId && removedIdSet.has(ent.parentEntityId)) {
      ent.parentEntityId = ent.entityId === primaryEntityId ? undefined : primaryEntityId;
    }
    ent.childEntityIds = Array.from(
      new Set(
        ent.childEntityIds
          .map((cid) => (removedIdSet.has(cid) ? primaryEntityId : cid))
          .filter((cid) => cid !== ent.entityId && next.entitiesById[cid] !== undefined),
      ),
    );
  }

  if (hasManualCatLock) {
    next.manualCategoryBySpanSignature[combinedSig] = resolvedCategoryId;
  }
  if (hasManualNameLock) {
    next.manualNameBySpanSignature[combinedSig] = {
      canonicalName: resolvedCanonicalName,
      ...(resolvedShortCode ? { shortCode: resolvedShortCode } : {}),
    };
  }

  next.appliedCandidateSnapshots[candidate.candidateId] = {
    candidateId: candidate.candidateId,
    resultingEntityId: primaryEntityId,
    adoptedMemberSpanIds: [...combinedSpanIds],
    previousEntities,
  };
  next.orderedEntityIds = computeOrderedEntityIds(next.entitiesById, lookup);

  return { ok: true, partition: next, resultingEntityId: primaryEntityId };
}

export type RevertCandidateResult =
  | { ok: true; partition: EntityPartitionState }
  | {
      ok: false;
      partition: EntityPartitionState;
      reason: 'snapshot_not_found' | 'membership_diverged';
      currentEntityId?: string;
      addedSpanIds?: SourceSpanId[];
      removedSpanIds?: SourceSpanId[];
    };

/**
 * 撤回已采纳的建议合并：若合并后成员集合已发生变化，先报告差异，严禁按旧 ID 静默覆写
 */
export function revertAdoptedCandidate(
  partition: EntityPartitionState,
  candidateId: string,
  bundle?: IngestionBundle,
): RevertCandidateResult {
  const snapshot = partition.appliedCandidateSnapshots[candidateId];
  if (!snapshot) {
    return { ok: false, partition, reason: 'snapshot_not_found' };
  }

  const current = partition.entitiesById[snapshot.resultingEntityId];
  const expectedSet = new Set(snapshot.adoptedMemberSpanIds);
  const currentSet = new Set(current?.memberSpanIds ?? []);

  const addedSpanIds = Array.from(currentSet).filter((s) => !expectedSet.has(s)).sort();
  const removedSpanIds = Array.from(expectedSet).filter((s) => !currentSet.has(s)).sort();

  if (!current || addedSpanIds.length > 0 || removedSpanIds.length > 0) {
    return {
      ok: false,
      partition,
      reason: 'membership_diverged',
      currentEntityId: snapshot.resultingEntityId,
      addedSpanIds,
      removedSpanIds,
    };
  }

  const next = clonePartitionState(partition);
  delete next.entitiesById[snapshot.resultingEntityId];
  for (const prevEnt of snapshot.previousEntities) {
    next.entitiesById[prevEnt.entityId] = cloneEntityRecord(prevEnt);
  }
  delete next.appliedCandidateSnapshots[candidateId];
  if (!next.rejectedCandidateIds.includes(candidateId)) {
    next.rejectedCandidateIds.push(candidateId);
  }

  const lookup = bundle ? buildRawSpanLookup(bundle) : undefined;
  next.orderedEntityIds = computeOrderedEntityIds(next.entitiesById, lookup);
  return { ok: true, partition: next };
}

export interface ManualMergePreview {
  sourceEntityIds: string[];
  memberSpanIds: SourceSpanId[];
  targetCanonicalName: string;
  targetShortCode?: string;
  targetCategoryId: ITEICategoryId;
  activeMonths: number[];
  overlappingMonths: number[];
  previewTotalCentiDays: CentiDays;
  crossCategoryMove: boolean;
}

export function previewManualMerge(
  partition: EntityPartitionState,
  entityIds: ReadonlyArray<string>,
  bundle: IngestionBundle,
  options?: {
    targetCanonicalName?: string;
    targetCategoryId?: ITEICategoryId;
    arbitrations?: ReadonlyArray<ArbitrationItem>;
    selectedOptions?: Record<string, string>;
  },
): ManualMergePreview {
  const uniqueEntityIds = Array.from(new Set(entityIds)).filter(
    (eid) => partition.entitiesById[eid] !== undefined,
  );
  const selectedEntities = uniqueEntityIds.map((eid) => partition.entitiesById[eid]);
  const lookup = buildRawSpanLookup(bundle);
  const memberSpanIds = sortSpanIdsByCanonicalOrder(
    selectedEntities.flatMap((e) => e.memberSpanIds),
    lookup,
  );

  const monthEntityCount = new Map<number, number>();
  for (const ent of selectedEntities) {
    const entMonths = new Set(
      ent.memberSpanIds.map((sid) => lookup.actualById.get(sid)?.month ?? 0).filter((m) => m > 0),
    );
    for (const m of entMonths) {
      monthEntityCount.set(m, (monthEntityCount.get(m) ?? 0) + 1);
    }
  }
  const activeMonths = Array.from(monthEntityCount.keys()).sort((a, b) => a - b);
  const overlappingMonths = Array.from(monthEntityCount.entries())
    .filter(([, count]) => count >= 2)
    .map(([m]) => m)
    .sort((a, b) => a - b);

  const distinctCats = new Set(selectedEntities.map((e) => e.categoryId));
  const targetCategoryId =
    options?.targetCategoryId ?? selectedEntities[0]?.categoryId ?? (6 as ITEICategoryId);
  const targetCanonicalName =
    options?.targetCanonicalName?.trim() ||
    selectedEntities[selectedEntities.length - 1]?.canonicalName ||
    '合并项目';
  const targetShortCode = selectedEntities.find((e) => e.shortCode)?.shortCode;

  let previewTotalCentiDays = 0;
  if (selectedEntities.length > 0) {
    const ledgerCore = reconcileLedgerCoreFromPartition({
      bundle,
      partition,
      arbitrations: options?.arbitrations ?? [],
      selectedOptions: options?.selectedOptions,
      meta: {
        year: bundle.year,
        employeeName: '',
        department: '',
        jobTitle: '',
      },
    });
    for (const sid of memberSpanIds) {
      previewTotalCentiDays += ledgerCore.allocatedCentiDaysBySpanId?.[sid] ?? 0;
    }
  }

  return {
    sourceEntityIds: uniqueEntityIds,
    memberSpanIds,
    targetCanonicalName,
    ...(targetShortCode ? { targetShortCode } : {}),
    targetCategoryId,
    activeMonths,
    overlappingMonths,
    previewTotalCentiDays,
    crossCategoryMove: distinctCats.size > 1 || !distinctCats.has(targetCategoryId),
  };
}

/**
 * 人工合并所选项目：取成员集合去重并集，解除所选成员间的 cannotLinkPairs，跨类时只移动条目分摊（原格调整保留原类）
 */
export function manualMergeEntities(
  partition: EntityPartitionState,
  entityIds: ReadonlyArray<string>,
  bundle: IngestionBundle,
  options?: {
    targetCanonicalName?: string;
    targetShortCode?: string;
    targetCategoryId?: ITEICategoryId;
  },
): { ok: boolean; partition: EntityPartitionState; resultingEntityId?: string; error?: string } {
  const uniqueIds = Array.from(new Set(entityIds)).filter(
    (eid) => partition.entitiesById[eid] !== undefined,
  );
  if (uniqueIds.length < 2) {
    return {
      ok: false,
      partition,
      error: '错误：请至少选择两个有效项目后再执行合并。',
    };
  }

  const lookup = buildRawSpanLookup(bundle);
  const next = clonePartitionState(partition);
  // T14: 按原始出处顺序（而非勾选点击顺序）排定所选实体
  const sourceEntities = uniqueIds
    .map((eid) => next.entitiesById[eid])
    .sort((a, b) => {
      const oa = a.memberSpanIds[0] ? (lookup.canonicalOrderById.get(a.memberSpanIds[0]) ?? 999999) : 999999;
      const ob = b.memberSpanIds[0] ? (lookup.canonicalOrderById.get(b.memberSpanIds[0]) ?? 999999) : 999999;
      return oa - ob || a.entityId.localeCompare(b.entityId);
    });

  // T14: 禁止二次合并（已合并条目不可再次参与合并）
  if (sourceEntities.some((e) => e.origin === 'manual_merge' || e.memberSpanIds.length > 1)) {
    return {
      ok: false,
      partition,
      error: '错误：已合并的记录不能再次合并，如需调整请先撤销。',
    };
  }

  const combinedSpanIds = sortSpanIdsByCanonicalOrder(
    sourceEntities.flatMap((e) => e.memberSpanIds),
    lookup,
  );
  const combinedSet = new Set(combinedSpanIds);

  next.cannotLinkPairs = next.cannotLinkPairs.filter((pairKey) => {
    const sep = pairKey.indexOf('::');
    if (sep < 0) return true;
    const left = pairKey.slice(0, sep);
    const right = pairKey.slice(sep + 2);
    return !(combinedSet.has(left) && combinedSet.has(right));
  });

  const targetCategoryId = options?.targetCategoryId ?? sourceEntities[0].categoryId;
  // T13: 标题选填，初始为空；不继承规范名/简称，不将最后勾选条目名当作标题
  const explicitMergeTitle = (options?.targetCanonicalName ?? '').trim();
  const targetCanonicalName = explicitMergeTitle;
  const targetShortCode = undefined;

  const primaryId = sourceEntities[0].entityId;
  const orderedIds = sourceEntities.map((e) => e.entityId);
  const mergedIdSet = new Set(orderedIds);
  const removedIdSet = new Set(orderedIds.slice(1));
  for (const rid of removedIdSet) {
    delete next.entitiesById[rid];
  }
  const inheritedParentId = sourceEntities
    .map((e) => e.parentEntityId)
    .find((pid) => pid !== undefined && !mergedIdSet.has(pid) && next.entitiesById[pid] !== undefined);

  const observedCats = Array.from(
    new Set([
      ...sourceEntities.flatMap((e) => e.observedCategories),
      ...combinedSpanIds
        .map((sid) => lookup.actualById.get(sid)?.categoryId)
        .filter((c): c is ITEICategoryId => c !== undefined),
    ]),
  ).sort((a, b) => a - b);

  next.entitiesById[primaryId] = {
    entityId: primaryId,
    memberSpanIds: combinedSpanIds,
    canonicalName: targetCanonicalName,
    mergeTitle: explicitMergeTitle,
    ...(targetShortCode ? { shortCode: targetShortCode } : {}),
    aliases: [],
    categoryId: targetCategoryId,
    observedCategories: observedCats,
    planBridgeSpanIds: Array.from(new Set(sourceEntities.flatMap((e) => e.planBridgeSpanIds))),
    ...(inheritedParentId ? { parentEntityId: inheritedParentId } : {}),
    childEntityIds: Array.from(
      new Set(
        sourceEntities
          .flatMap((e) => e.childEntityIds)
          .filter((cid) => cid !== primaryId && next.entitiesById[cid] !== undefined),
      ),
    ),
    confidence: 1,
    origin: 'manual_merge',
    isProperName: false,
    manualNameLocked: Boolean(explicitMergeTitle),
    manualCategoryLocked: true,
    rationale: '用户人工勾选合并原始条目',
  };

  for (const ent of Object.values(next.entitiesById)) {
    if (ent.parentEntityId && removedIdSet.has(ent.parentEntityId)) {
      ent.parentEntityId = ent.entityId === primaryId ? undefined : primaryId;
    }
    ent.childEntityIds = Array.from(
      new Set(
        ent.childEntityIds
          .map((cid) => (removedIdSet.has(cid) ? primaryId : cid))
          .filter((cid) => cid !== ent.entityId && next.entitiesById[cid] !== undefined),
      ),
    );
  }

  const mergedSig = computeEntitySpanSignature(combinedSpanIds);
  next.manualCategoryBySpanSignature[mergedSig] = targetCategoryId;
  if (options?.targetCanonicalName?.trim()) {
    next.manualNameBySpanSignature[mergedSig] = {
      canonicalName: targetCanonicalName,
      ...(targetShortCode ? { shortCode: targetShortCode } : {}),
    };
  }

  next.orderedEntityIds = computeOrderedEntityIds(next.entitiesById, lookup);
  return { ok: true, partition: next, resultingEntityId: primaryId };
}

/**
 * 一键拆散（§4.4 L237）：按锁定时的原月、原类、源格和条目顺序恢复独立实体（同月多条分别恢复），保留每项分摊并写入 cannotLinkPairs
 */
export function unmergeEntityToAtomicSpans(
  partition: EntityPartitionState,
  entityId: string,
  bundle: IngestionBundle,
  options?: {
    identitySlotsBySpanId?: Record<SourceSpanId, IdentitySlots>;
  },
): { ok: boolean; partition: EntityPartitionState; restoredEntityIds: string[]; error?: string } {
  const target = partition.entitiesById[entityId];
  if (!target) {
    return {
      ok: false,
      partition,
      restoredEntityIds: [],
      error: '错误：未找到待拆散的目标项目。',
    };
  }
  if (target.memberSpanIds.length <= 1) {
    return {
      ok: true,
      partition,
      restoredEntityIds: [entityId],
    };
  }

  const lookup = buildRawSpanLookup(bundle);
  const next = clonePartitionState(partition);
  const sortedSpans = sortSpanIdsByCanonicalOrder(target.memberSpanIds, lookup);

  // 记录两两禁止再次自动合并关系
  const cannotLinkSet = new Set(next.cannotLinkPairs);
  for (let i = 0; i < sortedSpans.length; i += 1) {
    for (let j = i + 1; j < sortedSpans.length; j += 1) {
      cannotLinkSet.add(canonicalCannotLinkPair(sortedSpans[i], sortedSpans[j]));
    }
  }
  next.cannotLinkPairs = Array.from(cannotLinkSet).sort();

  const disbandedSig = computeEntitySpanSignature(sortedSpans);
  delete next.manualCategoryBySpanSignature[disbandedSig];
  delete next.manualNameBySpanSignature[disbandedSig];
  for (const sid of sortedSpans) {
    const atomicSig = computeEntitySpanSignature([sid]);
    delete next.manualCategoryBySpanSignature[atomicSig];
    delete next.manualNameBySpanSignature[atomicSig];
  }

  for (const [cid, snap] of Object.entries(next.appliedCandidateSnapshots)) {
    if (snap.resultingEntityId === entityId || cid === target.adoptedCandidateId) {
      delete next.appliedCandidateSnapshots[cid];
      if (!next.rejectedCandidateIds.includes(cid)) {
        next.rejectedCandidateIds.push(cid);
      }
    }
  }
  if (target.adoptedCandidateId && !next.rejectedCandidateIds.includes(target.adoptedCandidateId)) {
    next.rejectedCandidateIds.push(target.adoptedCandidateId);
  }

  delete next.entitiesById[entityId];
  const usedIds = new Set(Object.keys(next.entitiesById));
  const restoredEntityIds: string[] = [];

  for (const sid of sortedSpans) {
    const raw = lookup.actualById.get(sid);
    const origCat: ITEICategoryId = raw?.categoryId ?? target.categoryId;
    const origTitle =
      raw?.extractedTitleHint?.trim() ||
      raw?.cleanedText.trim() ||
      raw?.rawText.trim() ||
      target.canonicalName;
    const atomicId = buildDeterministicEntityId(origTitle, [sid], usedIds);
    usedIds.add(atomicId);
    restoredEntityIds.push(atomicId);

    const restoredIsProper =
      options?.identitySlotsBySpanId?.[sid]?.isProperName ??
      Boolean(raw?.extractedTitleHint?.trim());

    next.entitiesById[atomicId] = {
      entityId: atomicId,
      memberSpanIds: [sid],
      canonicalName: origTitle,
      aliases: [origTitle],
      categoryId: origCat,
      observedCategories: [origCat],
      planBridgeSpanIds: [],
      childEntityIds: [],
      confidence: 1,
      origin: 'manual_unmerge',
      isProperName: restoredIsProper,
      rationale: '一键拆散恢复原始锁定月报独立条目',
    };
  }

  next.orderedEntityIds = computeOrderedEntityIds(next.entitiesById, lookup);
  return { ok: true, partition: next, restoredEntityIds };
}

/**
 * 2026 整理工作页：一键拆分单条已合并记录，严格按原始 (month, rowNumber, itemIndex) 恢复独立原子记录
 */
export function splitMergedEntityToAtomic2026(
  partition: EntityPartitionState,
  entityId: string,
  bundle: IngestionBundle,
): { ok: boolean; partition: EntityPartitionState; restoredEntityIds: string[]; error?: string } {
  const target = partition.entitiesById[entityId];
  if (!target) {
    return {
      ok: false,
      partition,
      restoredEntityIds: [],
      error: '错误：未找到待拆分的合并记录。',
    };
  }
  if (target.memberSpanIds.length <= 1 && target.origin !== 'manual_merge') {
    return {
      ok: true,
      partition,
      restoredEntityIds: [entityId],
    };
  }

  const lookup = buildRawSpanLookup(bundle);
  const next = clonePartitionState(partition);
  const sortedSpans = sortSpanIdsByCanonicalOrder(target.memberSpanIds, lookup);

  const disbandedSig = computeEntitySpanSignature(sortedSpans);
  delete next.manualCategoryBySpanSignature[disbandedSig];
  delete next.manualNameBySpanSignature[disbandedSig];

  delete next.entitiesById[entityId];
  const usedIds = new Set(Object.keys(next.entitiesById));
  const restoredEntityIds: string[] = [];

  for (const sid of sortedSpans) {
    const item = lookup.actualById.get(sid);
    const origCat: ITEICategoryId = item?.categoryId ?? target.categoryId;
    const displayText = (item?.cleanedText || item?.rawText || '').trim();
    const baseId = `atom_${sid.replace(/[^a-zA-Z0-9_-]/g, '_')}`;
    let atomicId = baseId;
    let suffix = 2;
    while (usedIds.has(atomicId)) {
      atomicId = `${baseId}_${suffix}`;
      suffix += 1;
    }
    usedIds.add(atomicId);
    restoredEntityIds.push(atomicId);

    next.entitiesById[atomicId] = {
      entityId: atomicId,
      memberSpanIds: [sid],
      canonicalName: displayText,
      aliases: [],
      categoryId: origCat,
      observedCategories: [origCat],
      planBridgeSpanIds: [],
      childEntityIds: [],
      confidence: 1,
      origin: 'initial',
      isProperName: false,
      manualNameLocked: false,
      manualCategoryLocked: false,
      rationale: '原始条目独立保留',
    };
  }

  next.orderedEntityIds = computeOrderedEntityIds(next.entitiesById, lookup);
  return { ok: true, partition: next, restoredEntityIds };
}

/**
 * 全部采纳推荐口径（§4.4 L238）：
 * - 只处理仍有效且未裁定的候选与仲裁；
 * - 逐次复核硬冲突、人工拒绝及 cannotLinkPairs；
 * - 严禁覆盖手动归口、已拆散条目或用户已选低值工时口径。
 */
export function adoptAllRecommendedCandidates(params: {
  partition: EntityPartitionState;
  candidates: ReadonlyArray<ProperNameMergeCandidate>;
  arbitrations?: ReadonlyArray<ArbitrationItem>;
  selectedOptions?: Record<string, string>;
  confirmedArbitrations?: Record<string, string>;
  bundle?: IngestionBundle;
  identitySlotsBySpanId?: Record<SourceSpanId, IdentitySlots>;
}): {
  partition: EntityPartitionState;
  selectedOptions: Record<string, string>;
  adoptedCandidateIds: string[];
  skippedCandidateIds: string[];
} {
  let currentPartition = clonePartitionState(params.partition);
  const nextSelectedOptions: Record<string, string> = { ...(params.selectedOptions ?? {}) };
  const adoptedCandidateIds: string[] = [];
  const skippedCandidateIds: string[] = [];
  const blockedCompetingIds = new Set<string>();

  for (const cand of params.candidates) {
    if (
      !cand.highConfidencePrecheck ||
      cand.isAmbiguousCompetingAnchor ||
      cand.conflictReasons.length > 0
    ) {
      skippedCandidateIds.push(cand.candidateId);
      continue;
    }
    if (
      blockedCompetingIds.has(cand.candidateId) ||
      currentPartition.rejectedCandidateIds.includes(cand.candidateId) ||
      currentPartition.appliedCandidateSnapshots[cand.candidateId] !== undefined
    ) {
      skippedCandidateIds.push(cand.candidateId);
      continue;
    }

    // 若候选关联的实体已被用户人工手动合并并包含候选之外的其他条目，视为已人工裁定，绝不覆盖吞并（§4.4 L238）
    const candSpanSet = new Set(cand.memberSpanIds);
    const touchesManualMergeWithExternalSpans = Object.values(currentPartition.entitiesById).some(
      (ent) =>
        (cand.entityIds.includes(ent.entityId) ||
          ent.memberSpanIds.some((sid) => candSpanSet.has(sid))) &&
        ent.origin === 'manual_merge' &&
        ent.memberSpanIds.some((sid) => !candSpanSet.has(sid)),
    );
    if (touchesManualMergeWithExternalSpans) {
      skippedCandidateIds.push(cand.candidateId);
      continue;
    }

    const res = adoptMergeCandidate(currentPartition, cand, {
      bundle: params.bundle,
      identitySlotsBySpanId: params.identitySlotsBySpanId,
    });
    if (res.ok) {
      currentPartition = res.partition;
      adoptedCandidateIds.push(cand.candidateId);
      for (const compId of cand.competingCandidateIds) {
        blockedCompetingIds.add(compId);
      }
    } else {
      skippedCandidateIds.push(cand.candidateId);
    }
  }

  if (params.arbitrations) {
    const confirmedIds = new Set(Object.keys(params.confirmedArbitrations ?? {}));
    for (const arb of params.arbitrations) {
      // 用户已显式选择或确认过的口径（如主动选低值 C 列账面工时）绝不覆盖。
      if (arb.id in nextSelectedOptions || confirmedIds.has(arb.id)) {
        continue;
      }
      if (arb.kind === 'CATEGORY_DRIFT') {
        const arbSpans = new Set(arb.evidenceSpans);
        const matchesManuallyLockedEntity = Object.values(currentPartition.entitiesById).some(
          (ent) =>
            ent.manualCategoryLocked &&
            ent.memberSpanIds.some((sid) => arbSpans.has(sid)),
        );
        if (matchesManuallyLockedEntity) {
          continue;
        }
      }
      nextSelectedOptions[arb.id] = arb.recommendedOptionId;
    }
  }

  return {
    partition: currentPartition,
    selectedOptions: nextSelectedOptions,
    adoptedCandidateIds,
    skippedCandidateIds,
  };
}

/**
 * 将单一权威 `EntityPartitionState` 转换为 `DisambiguatedCluster[]` 并核定年度台账（内置五层守恒断言）
 */
export function buildClustersFromEntityPartition(params: {
  bundle: IngestionBundle;
  partition: EntityPartitionState;
}): DisambiguatedCluster[] {
  const lookup = buildRawSpanLookup(params.bundle);
  const validEntityIds = new Set(params.partition.orderedEntityIds);

  return params.partition.orderedEntityIds
    .map((eid) => params.partition.entitiesById[eid])
    .filter((ent): ent is EntityRecord => ent !== undefined)
    .map((ent) => {
      const actualSpans = ent.memberSpanIds
        .map((sid) => lookup.actualById.get(sid))
        .filter((s): s is RawWorkItem => s !== undefined);
      if (actualSpans.length !== ent.memberSpanIds.length) {
        const missingSid = ent.memberSpanIds.find((sid) => !lookup.actualById.has(sid));
        throw new WorkdayConservationError(
          1,
          `错误：项目实体 ${ent.entityId} 引用了未知或非实际区的来源条目 ${missingSid ?? ''}。`,
          { spanId: missingSid, entityId: ent.entityId },
        );
      }
      const planBridgeSpans = ent.planBridgeSpanIds
        .map((pid) => lookup.planById.get(pid))
        .filter((p): p is RawWorkItem => p !== undefined);

      const sig = computeEntitySpanSignature(ent.memberSpanIds);
      const lockedCat =
        params.partition.manualCategoryBySpanSignature[sig] ??
        (ent.manualCategoryLocked ? ent.categoryId : undefined);
      const lockedName = params.partition.manualNameBySpanSignature[sig];

      return {
        projectId: ent.entityId,
        canonicalName: lockedName?.canonicalName ?? ent.canonicalName,
        ...(ent.mergeTitle !== undefined ? { mergeTitle: ent.mergeTitle } : {}),
        ...(lockedName?.shortCode ?? ent.shortCode
          ? { shortCode: lockedName?.shortCode ?? ent.shortCode }
          : {}),
        aliases: [...ent.aliases],
        primaryCategoryId: lockedCat ?? ent.categoryId,
        observedCategories: [...ent.observedCategories],
        ...(ent.parentEntityId && validEntityIds.has(ent.parentEntityId)
          ? { parentProjectId: ent.parentEntityId }
          : {}),
        childProjectIds: ent.childEntityIds.filter((cid) => validEntityIds.has(cid)),
        confidence: ent.confidence,
        actualSpans,
        planBridgeSpans,
        mergeRationale: ent.rationale,
      };
    });
}

export function reconcileLedgerCoreFromPartition(params: {
  bundle: IngestionBundle;
  partition: EntityPartitionState;
  arbitrations: ReadonlyArray<ArbitrationItem>;
  meta: UserMetaSupplement;
  priorBaseline?: PriorDocxBaseline | null;
  selectedOptions?: Record<string, string>;
}): Omit<CanonicalAnnualLedger, 'document'> {
  const clusters = buildClustersFromEntityPartition({
    bundle: params.bundle,
    partition: params.partition,
  });

  // EntityPartitionState 对成员归属与每个实体的唯一 categoryId 拥有最高权威，
  // 禁止旧 baseClusters 生成的 ENTITY_MERGE / CATEGORY_DRIFT 在台账层二次覆写分区归口（§4.4 L229, L235）
  const effectiveArbitrations = params.arbitrations.filter(
    (arb) => arb.kind !== 'ENTITY_MERGE' && arb.kind !== 'CATEGORY_DRIFT',
  );

  return reconcileAnnualLedger({
    bundle: params.bundle,
    disambiguation: {
      clusters,
      discardedSpanIds: [],
      arbitrations: effectiveArbitrations,
    },
    meta: params.meta,
    priorBaseline: params.priorBaseline,
    selectedOptions: params.selectedOptions,
  });
}

/**
 * 内存 30 步原子撤销/重做控制器（§4.4 L239–243）：
 * - 每次已确认用户命令（含批量全部采纳）仅记录 1 步；
 * - 超过 30 步自动淘汰最早步骤；
 * - 撤销后提交新命令立即清空重做分支；
 * - 切年、登出、重置、刷新或接受远端新版本时调用 `clear()`。
 */
export class WorkbenchHistoryController<TSnapshot> {
  private readonly maxSteps: number;
  private undoStack: TSnapshot[] = [];
  private redoStack: TSnapshot[] = [];

  constructor(options?: { maxSteps?: number }) {
    this.maxSteps = options?.maxSteps ?? DEFAULT_MAX_HISTORY_STEPS;
  }

  get canUndo(): boolean {
    return this.undoStack.length > 0;
  }

  get canRedo(): boolean {
    return this.redoStack.length > 0;
  }

  get undoDepth(): number {
    return this.undoStack.length;
  }

  get redoDepth(): number {
    return this.redoStack.length;
  }

  recordConfirmedCommand(beforeState: TSnapshot): void {
    this.undoStack.push(structuredClone(beforeState));
    if (this.undoStack.length > this.maxSteps) {
      this.undoStack.shift();
    }
    this.redoStack = [];
  }

  undo(currentState: TSnapshot): TSnapshot | null {
    if (this.undoStack.length === 0) return null;
    const previous = this.undoStack.pop()!;
    this.redoStack.push(structuredClone(currentState));
    return structuredClone(previous);
  }

  redo(currentState: TSnapshot): TSnapshot | null {
    if (this.redoStack.length === 0) return null;
    const next = this.redoStack.pop()!;
    this.undoStack.push(structuredClone(currentState));
    if (this.undoStack.length > this.maxSteps) {
      this.undoStack.shift();
    }
    return structuredClone(next);
  }

  clear(): void {
    this.undoStack = [];
    this.redoStack = [];
  }
}
