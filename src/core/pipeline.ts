import {
  ITEI_CATEGORIES,
  type ArbitrationItem,
  type CanonicalAnnualLedger,
  type DisambiguationResult,
  type EntityPartitionState,
  type FinalizedDocument,
  type ITEICategoryId,
  type IngestionBundle,
  type LlmDisambiguationPatch,
  type LlmSynthesisPatch,
  type MonthlyFileInput,
  type MonthlyReportParsed,
  type OrphanedDraftReference,
  type PersistedSegmentOverrideRecord,
  type PriorDocxBaseline,
  type RawWorkItem,
  type SourceSpanId,
  type UserMetaSupplement,
} from './contract';
import type {
  LoadedYearPartitionV2,
  PartitionStatePatchInput,
  PersistedSegmentOverride,
} from './accountStore';
import { ingestMonthlyFiles, isPlaceholderEmployeeName } from './ingest';
import { parsePriorAnnualDocx } from './priorDocxParser';
import {
  applyLlmDisambiguationPatch,
  checkGroupIdentityConflict,
  disambiguateProjects,
  extractIdentitySlots,
  type DisambiguationPatchInput,
} from './disambiguate';
import {
  adoptAllRecommendedCandidates,
  changeEntityCategory,
  computeArbitrationEvidenceFingerprint,
  createEntityPartitionFromDisambiguation,
  manualMergeEntities,
  pruneInvalidatedArbitrationSelections,
  reconcileLedgerCoreFromPartition,
  renameEntity,
  selectPartitionArbitrationOption,
} from './entityPartition';
import { reconcileAnnualLedger } from './reconcile';
import {
  assembleCanonicalLedger,
  buildFinalizedDocument,
  buildSegmentOverrideStorageKey,
  computeOrphanedDraftReferences,
  computeSpanSignature,
  normalizeOverrideLookupRole,
  type SynthesisDocumentOptions,
} from './synthesize';

export interface PipelineBuildOptions {
  monthlyFiles: MonthlyFileInput[];
  seedReports?: MonthlyReportParsed[];
  priorDocxBuffer?: ArrayBuffer | Uint8Array | null;
  priorBaseline?: PriorDocxBaseline | null;
  metaOverrides?: Partial<UserMetaSupplement>;
  selectedArbitrationOptions?: Record<string, string>;
  adoptRecommendedCandidates?: boolean;
  entityPartition?: EntityPartitionState | null;
  synthesisOptions?: SynthesisDocumentOptions;
  llmDisambiguationPatch?: DisambiguationPatchInput | LlmDisambiguationPatch | null;
  llmSynthesisPatch?: LlmSynthesisPatch | null;
}

export interface WorkbenchRecomputeResult {
  entityPartition: EntityPartitionState;
  ledger: CanonicalAnnualLedger;
  orphanedDrafts: OrphanedDraftReference[];
  orphanedBySegmentId: Record<string, OrphanedDraftReference[]>;
  finalizedDocument: FinalizedDocument;
}

export interface PipelineStageState extends WorkbenchRecomputeResult {
  bundle: IngestionBundle;
  priorBaseline: PriorDocxBaseline | null;
  disambiguation: DisambiguationResult;
  resolvedMeta: UserMetaSupplement;
}

export type LegacyPartitionRebuildResult =
  | ({
      status: 'ok';
      bundle: IngestionBundle;
      disambiguation: DisambiguationResult;
      upgradedSegmentOverrides: Record<string, PersistedSegmentOverrideRecord>;
      statePatch: PartitionStatePatchInput;
    } & WorkbenchRecomputeResult)
  | {
      status: 'recovery_required';
      reason: string;
    };

function deriveScatteredProjectIds(
  partition: EntityPartitionState,
  explicitIds?: ReadonlySet<string>,
): Set<string> {
  const result = new Set<string>(explicitIds ? Array.from(explicitIds) : []);
  for (const ent of Object.values(partition.entitiesById)) {
    if (!ent.isProperName && ent.memberSpanIds.length <= 1) {
      result.add(ent.entityId);
    }
  }
  return result;
}

/**
 * 按 §4.6 固定顺序执行：原格工时核定 -> 权威实体分区汇总 -> 结构化文稿合成与精确覆盖 -> 孤儿原稿参考卡计算 -> 只读定稿快照编译。
 */
export function recomputeWorkbenchFromPartition(params: {
  bundle: IngestionBundle;
  disambiguation: DisambiguationResult;
  entityPartition: EntityPartitionState;
  meta: UserMetaSupplement;
  priorBaseline?: PriorDocxBaseline | null;
  selectedOptions?: Record<string, string>;
  llmSynthesisPatch?: LlmSynthesisPatch | null;
  synthesisOptions?: SynthesisDocumentOptions;
}): WorkbenchRecomputeResult {
  const ledgerCore = reconcileLedgerCoreFromPartition({
    bundle: params.bundle,
    partition: params.entityPartition,
    arbitrations: params.disambiguation.arbitrations,
    meta: params.meta,
    priorBaseline: params.priorBaseline,
    selectedOptions: params.selectedOptions,
  });

  const scatteredProjectIds = deriveScatteredProjectIds(
    params.entityPartition,
    params.synthesisOptions?.scatteredProjectIds,
  );
  const mergedSynthOptions: SynthesisDocumentOptions = {
    ...(params.synthesisOptions ?? {}),
    scatteredProjectIds,
  };

  const ledger = assembleCanonicalLedger(
    ledgerCore,
    params.priorBaseline,
    params.llmSynthesisPatch ?? null,
    mergedSynthOptions,
  );

  const activeSegments = ITEI_CATEGORIES.flatMap(
    (def) => ledger.document.categorySegments[def.id] ?? [],
  );
  const orphanInfo =
    mergedSynthOptions.accountScope &&
    mergedSynthOptions.yearKey &&
    mergedSynthOptions.sessionEpoch !== undefined &&
    mergedSynthOptions.segmentOverrides
      ? computeOrphanedDraftReferences({
          accountScope: mergedSynthOptions.accountScope,
          yearKey: mergedSynthOptions.yearKey,
          sessionEpoch: mergedSynthOptions.sessionEpoch,
          activeSegments,
          segmentOverrides: mergedSynthOptions.segmentOverrides,
        })
      : { orphanedDrafts: [], orphanedBySegmentId: {} };

  const finalizedDocument = buildFinalizedDocument(ledger, mergedSynthOptions);

  return {
    entityPartition: params.entityPartition,
    ledger,
    orphanedDrafts: orphanInfo.orphanedDrafts,
    orphanedBySegmentId: orphanInfo.orphanedBySegmentId,
    finalizedDocument,
  };
}

function normalizeTextForAnchorCheck(text: string): string {
  return text.normalize('NFKC').replace(/\s+/g, '').toLowerCase();
}

function buildLegacyToV2ActualSpanResolver(params: {
  actualSpanById: ReadonlyMap<SourceSpanId, RawWorkItem>;
  legacyReports: ReadonlyArray<MonthlyReportParsed>;
}): (rawSpanId: string) => SourceSpanId | null {
  const v2ByCoord = new Map<string, RawWorkItem>();
  for (const item of params.actualSpanById.values()) {
    const coordKey = `${item.month}:actual:${item.categoryId}:${item.itemIndex}`;
    v2ByCoord.set(coordKey, item);
  }

  const legacyTextBySpanId = new Map<string, string>();
  for (const rep of params.legacyReports) {
    if (!rep || !Array.isArray(rep.actualItems)) continue;
    for (const item of rep.actualItems) {
      if (item && typeof item.spanId === 'string' && typeof item.cleanedText === 'string') {
        legacyTextBySpanId.set(item.spanId, normalizeTextForAnchorCheck(item.cleanedText));
      }
    }
  }

  return (rawSpanId: string): SourceSpanId | null => {
    if (typeof rawSpanId !== 'string' || rawSpanId.length === 0) return null;
    if (params.actualSpanById.has(rawSpanId)) return rawSpanId;

    // Parse authentic v1 spanId (e.g. "M07#actual.cat6.i0") or re-hashed v2 coordinate tail
    const monthMatch = rawSpanId.match(/^M(\d{1,2})#/i);
    const tail = rawSpanId.includes('#') ? rawSpanId.slice(rawSpanId.lastIndexOf('#') + 1) : '';
    const tailMatch = tail.match(/^actual(?:\.[A-C]\d{1,2})?\.cat([1-8])\.i(\d+)$/i);
    if (!monthMatch || !tailMatch) return null;

    const month = Number(monthMatch[1]);
    const catId = Number(tailMatch[1]);
    const itemIdx = Number(tailMatch[2]);
    const coordKey = `${month}:actual:${catId}:${itemIdx}`;
    const v2Item = v2ByCoord.get(coordKey);
    if (!v2Item) return null;

    // If legacy bundle/seedReports recorded original text for this spanId, verify text stability
    const expectedText = legacyTextBySpanId.get(rawSpanId);
    if (expectedText && expectedText.length >= 2) {
      const actualText = normalizeTextForAnchorCheck(v2Item.cleanedText || v2Item.rawText);
      if (
        actualText !== expectedText &&
        !actualText.includes(expectedText) &&
        !expectedText.includes(actualText)
      ) {
        return null;
      }
    }
    return v2Item.spanId;
  };
}

function resolveSpanSetsToEntities(
  partition: EntityPartitionState,
  targetSpanIds: ReadonlyArray<SourceSpanId>,
): string[] {
  const spanSet = new Set(targetSpanIds);
  const matchedEntityIds: string[] = [];
  for (const eid of partition.orderedEntityIds) {
    const ent = partition.entitiesById[eid];
    if (!ent) continue;
    if (ent.memberSpanIds.some((sid) => spanSet.has(sid))) {
      matchedEntityIds.push(eid);
    }
  }
  return matchedEntityIds;
}

function applyVerifiableLegacyClustersAndPatches(params: {
  initialPartition: EntityPartitionState;
  bundle: IngestionBundle;
  actualSpanById: ReadonlyMap<SourceSpanId, RawWorkItem>;
  resolveActualSpanId: (rawSpanId: string) => SourceSpanId | null;
  legacyClusters?: ReadonlyArray<{
    projectId: string;
    canonicalName: string;
    shortCode?: string;
    primaryCategoryId: ITEICategoryId;
    spanIds: string[];
  }>;
  patches: ReadonlyArray<{
    patch: DisambiguationPatchInput | LlmDisambiguationPatch;
    enforceConflictGuard: boolean;
  }>;
}): EntityPartitionState {
  let current = params.initialPartition;
  const legacySpansByProjectId = new Map<string, SourceSpanId[]>();

  // 1. Recover verifiable pre-merged clusters / category choices from legacy disambiguation or ledger
  if (params.legacyClusters && params.legacyClusters.length > 0) {
    for (const lc of params.legacyClusters) {
      const mappedSpans: SourceSpanId[] = [];
      let allValid = lc.spanIds.length > 0;
      for (const rawSid of lc.spanIds) {
        if (/#plan(?:\.|\b|$)/i.test(rawSid)) continue;
        const v2Sid = params.resolveActualSpanId(rawSid);
        if (!v2Sid) {
          allValid = false;
          break;
        }
        if (!mappedSpans.includes(v2Sid)) {
          mappedSpans.push(v2Sid);
        }
      }
      if (!allValid || mappedSpans.length === 0) continue;
      legacySpansByProjectId.set(lc.projectId, mappedSpans);

      // Guard against hard identity conflicts when re-grouping legacy clusters under Batch 3 rules
      const slots = mappedSpans
        .map((sid) => params.actualSpanById.get(sid))
        .filter((it): it is RawWorkItem => it !== undefined)
        .map((it) => extractIdentitySlots(it));
      if (slots.length >= 2 && checkGroupIdentityConflict(slots).conflict) {
        continue;
      }

      const targetEntityIds = resolveSpanSetsToEntities(current, mappedSpans);
      // Only merge if those entities cover the exact mapped span set without pulling unrelated spans
      const coveredSpans = targetEntityIds.flatMap(
        (eid) => current.entitiesById[eid]?.memberSpanIds ?? [],
      );
      if (
        targetEntityIds.length >= 2 &&
        coveredSpans.length === mappedSpans.length &&
        coveredSpans.every((s) => mappedSpans.includes(s))
      ) {
        const merged = manualMergeEntities(current, targetEntityIds, params.bundle, {
          targetCanonicalName: lc.canonicalName,
          targetShortCode: lc.shortCode,
          targetCategoryId: lc.primaryCategoryId,
        });
        if (merged.ok) {
          current = merged.partition;
        }
      } else if (targetEntityIds.length === 1 && coveredSpans.length === mappedSpans.length) {
        const onlyId = targetEntityIds[0];
        if (current.entitiesById[onlyId]?.categoryId !== lc.primaryCategoryId) {
          current = changeEntityCategory(current, onlyId, lc.primaryCategoryId);
        }
      }
    }
  }

  // 2. Replay verifiable userDisambigPatches / llmDisambigPatch (mapping v1 -> v2 spanIds & legacy projectIds)
  for (const { patch, enforceConflictGuard } of params.patches) {
    if (patch.merges && patch.merges.length > 0) {
      for (const merge of patch.merges) {
        const extra = merge as {
          anchorSpanIds?: string[];
          sourceAnchorSpanIds?: Record<string, string[]> | string[][];
        };
        const collectedRawSpans: string[] = [];
        let perSourceGroups: string[][] | null = null;
        if (Array.isArray(extra.sourceAnchorSpanIds)) {
          perSourceGroups = extra.sourceAnchorSpanIds.filter(Array.isArray);
          for (const arr of perSourceGroups) {
            collectedRawSpans.push(...arr);
          }
        } else if (
          extra.sourceAnchorSpanIds &&
          typeof extra.sourceAnchorSpanIds === 'object'
        ) {
          perSourceGroups = Object.values(extra.sourceAnchorSpanIds).filter(Array.isArray);
          for (const arr of perSourceGroups) {
            collectedRawSpans.push(...arr);
          }
        } else if (Array.isArray(extra.anchorSpanIds)) {
          collectedRawSpans.push(...extra.anchorSpanIds);
        }

        if (collectedRawSpans.length === 0) {
          for (const pid of merge.sourceProjectIds) {
            const fromLegacyProj = legacySpansByProjectId.get(pid);
            if (fromLegacyProj) {
              collectedRawSpans.push(...fromLegacyProj);
            }
          }
        }

        // If per-source span groups were explicitly specified on a multi-source merge, require every source group to resolve
        if (
          merge.sourceProjectIds.length >= 2 &&
          perSourceGroups &&
          perSourceGroups.length >= 2
        ) {
          const everyGroupResolved = perSourceGroups.every((grp) =>
            grp.some((rawSid) => params.resolveActualSpanId(rawSid) !== null),
          );
          if (!everyGroupResolved) {
            continue;
          }
        }

        const validSpans = Array.from(
          new Set(
            collectedRawSpans
              .map((sid) => params.resolveActualSpanId(sid))
              .filter((sid): sid is SourceSpanId => sid !== null),
          ),
        );
        const directEntityIds = merge.sourceProjectIds.filter(
          (id) => current.entitiesById[id] !== undefined,
        );
        const targetEntityIds =
          validSpans.length > 0
            ? resolveSpanSetsToEntities(current, validSpans)
            : directEntityIds;

        if (targetEntityIds.length >= 2) {
          if (enforceConflictGuard) {
            const candidateMemberSpans = targetEntityIds.flatMap(
              (eid) => current.entitiesById[eid]?.memberSpanIds ?? [],
            );
            const slots = candidateMemberSpans
              .map((sid) => params.actualSpanById.get(sid))
              .filter((it): it is RawWorkItem => it !== undefined)
              .map((it) => extractIdentitySlots(it));
            if (slots.length >= 2 && checkGroupIdentityConflict(slots).conflict) {
              continue;
            }
          }

          const mergedRes = manualMergeEntities(current, targetEntityIds, params.bundle, {
            targetCanonicalName: merge.targetCanonicalName,
            targetShortCode: merge.shortCode,
            targetCategoryId: merge.primaryCategoryId,
          });
          if (mergedRes.ok) {
            current = mergedRes.partition;
          }
        } else if (targetEntityIds.length === 1 && merge.sourceProjectIds.length === 1) {
          const onlyId = targetEntityIds[0];
          if (merge.targetCanonicalName?.trim()) {
            current = renameEntity(current, onlyId, {
              canonicalName: merge.targetCanonicalName,
              ...(merge.shortCode !== undefined ? { shortCode: merge.shortCode } : {}),
            });
          }
          if (merge.primaryCategoryId !== undefined) {
            current = changeEntityCategory(current, onlyId, merge.primaryCategoryId);
          }
        }
      }
    }

    if (patch.renames && patch.renames.length > 0) {
      for (const ren of patch.renames) {
        const renExtra = ren as { anchorSpanIds?: string[] };
        const rawAnchors =
          Array.isArray(renExtra.anchorSpanIds) && renExtra.anchorSpanIds.length > 0
            ? renExtra.anchorSpanIds
            : (legacySpansByProjectId.get(ren.projectId) ?? []);
        const validSpans = rawAnchors
          .map((sid) => params.resolveActualSpanId(sid))
          .filter((sid): sid is SourceSpanId => sid !== null);
        const targetIds =
          validSpans.length > 0
            ? resolveSpanSetsToEntities(current, validSpans)
            : current.entitiesById[ren.projectId]
              ? [ren.projectId]
              : [];
        if (targetIds.length === 1) {
          current = renameEntity(current, targetIds[0], {
            canonicalName: ren.canonicalName,
            ...(ren.shortCode !== undefined ? { shortCode: ren.shortCode } : {}),
          });
        }
      }
    }
  }

  return current;
}

function migrateAndVerifyLegacyArbitrations(params: {
  partition: EntityPartitionState;
  bundle: IngestionBundle;
  v2Arbitrations: ReadonlyArray<ArbitrationItem>;
  legacyArbitrations: ReadonlyArray<ArbitrationItem>;
  rawSelectedOptions: Record<string, string>;
  rawConfirmedArbitrations: Record<string, string>;
  resolveActualSpanId: (rawSpanId: string) => SourceSpanId | null;
}): {
  partition: EntityPartitionState;
  selectedOptions: Record<string, string>;
  confirmedArbitrations: Record<string, string>;
} {
  let currentPartition = params.partition;
  const nextSelected: Record<string, string> = {};
  const nextConfirmed: Record<string, string> = {};

  const v2ArbById = new Map(params.v2Arbitrations.map((a) => [a.id, a]));
  const legacyArbById = new Map(params.legacyArbitrations.map((a) => [a.id, a]));

  const allRawIds = Array.from(
    new Set([
      ...Object.keys(params.rawSelectedOptions),
      ...Object.keys(params.rawConfirmedArbitrations),
    ]),
  );

  for (const rawId of allRawIds) {
    let mappedId = rawId;
    if (!v2ArbById.has(mappedId) && rawId.startsWith('arb-fragment-')) {
      const legacyFragSid = rawId.slice('arb-fragment-'.length);
      const resolvedFragSid = params.resolveActualSpanId(legacyFragSid);
      if (resolvedFragSid) {
        mappedId = `arb-fragment-${resolvedFragSid}`;
      }
    }

    const v2Arb = v2ArbById.get(mappedId);
    if (!v2Arb) continue;

    const chosenOpt = params.rawSelectedOptions[rawId];
    if (chosenOpt !== undefined && !v2Arb.options.some((o) => o.optionId === chosenOpt)) {
      continue;
    }

    // If the legacy record cached the original ArbitrationItem, verify underlying numeric/span evidence invariance
    const legacyArb = legacyArbById.get(rawId);
    if (legacyArb) {
      if (
        legacyArb.kind !== v2Arb.kind ||
        (legacyArb.month ?? 0) !== (v2Arb.month ?? 0) ||
        (legacyArb.categoryId ?? 0) !== (v2Arb.categoryId ?? 0)
      ) {
        continue;
      }
      if (chosenOpt !== undefined) {
        const legOpt = legacyArb.options?.find((o) => o.optionId === chosenOpt);
        const v2Opt = v2Arb.options.find((o) => o.optionId === chosenOpt);
        const legDays = legOpt?.payload?.resolvedDays ?? legOpt?.payload?.days;
        const v2Days = v2Opt?.payload?.resolvedDays ?? v2Opt?.payload?.days;
        if (
          typeof legDays === 'number' &&
          typeof v2Days === 'number' &&
          Math.abs(legDays - v2Days) > 1e-4
        ) {
          continue;
        }
      }
      const nonPlanLegacySpans = (legacyArb.evidenceSpans ?? []).filter(
        (sid) => typeof sid === 'string' && sid.length > 0 && !/#plan(?:\.|\b|$)/i.test(sid),
      );
      if (nonPlanLegacySpans.length > 0) {
        const v2EvidenceSet = new Set(v2Arb.evidenceSpans);
        const allSpansMatch = nonPlanLegacySpans.every((sid) => {
          const resolved = params.resolveActualSpanId(sid);
          return resolved !== null && v2EvidenceSet.has(resolved);
        });
        if (!allSpansMatch) continue;
      }
    }

    const hadLegacyConfirmation =
      typeof params.rawConfirmedArbitrations[rawId] === 'string' &&
      params.rawConfirmedArbitrations[rawId].length > 0;

    if (chosenOpt !== undefined) {
      if (v2Arb.kind === 'FRAGMENT_DISCARD') {
        const applied = selectPartitionArbitrationOption({
          partition: currentPartition,
          arbitrations: params.v2Arbitrations,
          selectedOptions: nextSelected,
          confirmedArbitrations: nextConfirmed,
          arbitrationId: mappedId,
          optionId: chosenOpt,
          bundle: params.bundle,
        });
        currentPartition = applied.partition;
        Object.assign(nextSelected, applied.selectedOptions);
        if (hadLegacyConfirmation) {
          Object.assign(nextConfirmed, applied.confirmedArbitrations);
        } else {
          delete nextConfirmed[mappedId];
        }
      } else {
        nextSelected[mappedId] = chosenOpt;
        if (hadLegacyConfirmation) {
          nextConfirmed[mappedId] = computeArbitrationEvidenceFingerprint(v2Arb);
        }
      }
    } else if (hadLegacyConfirmation) {
      nextConfirmed[mappedId] = computeArbitrationEvidenceFingerprint(v2Arb);
    }
  }

  return {
    partition: currentPartition,
    selectedOptions: nextSelected,
    confirmedArbitrations: nextConfirmed,
  };
}

/**
 * 用 Batch 3 真实新引擎复核并重建迁移后的旧版缓存分区（§3.2 L103、§7 L394）：
 * - 严格保留已锁定的月份绑定（如旧 `filesByMonth[7]` 仍归 7 月），若锁定源文件损坏或被隔离则立即进入恢复态；
 * - 确定性映射旧版 `M07#actual.cat6.i0` -> v2 `spanId`，复核可核实的归口、合拆、仲裁及 `proj:*` / `seg-cat*-general` 手改覆盖；
 * - 无法精确归属的旧手改稿一律转入 `orphanedDrafts` 原稿参考卡，严禁按项目名称猜配；
 * - 剥离已废弃的旧附件与横向合同额字段，校验五层工时守恒。
 */
export async function rebuildMigratedPartitionWithEngine(
  loaded: LoadedYearPartitionV2,
): Promise<LegacyPartitionRebuildResult> {
  const { state, sources } = loaded;
  if (state.state.status === 'recoveryRequired') {
    return { status: 'recovery_required', reason: state.state.reason };
  }

  const isLockedSession = state.state.status !== 'uploading';
  let bundle: IngestionBundle | null = null;
  const sourceEntries = Object.entries(sources?.filesByMonth ?? {})
    .map(([mStr, rec]) => ({ monthSlot: Number(mStr), rec }))
    .filter(
      (item): item is { monthSlot: number; rec: NonNullable<typeof item.rec> } =>
        Boolean(item.rec && item.rec.buffer && item.rec.buffer.byteLength > 0),
    )
    .sort((a, b) => a.monthSlot - b.monthSlot);

  try {
    if (sourceEntries.length > 0) {
      const lockedMonthlyInputs: MonthlyFileInput[] = sourceEntries.map(({ monthSlot, rec }) => ({
        filename: rec.filename,
        buffer: rec.buffer,
        targetMonth: rec.confirmedMonth || rec.targetMonth || monthSlot,
        lastModified: rec.lastModified,
      }));
      bundle = await ingestMonthlyFiles(lockedMonthlyInputs, state.year);
      if (
        isLockedSession &&
        ((bundle.isolatedFiles?.length ?? 0) > 0 ||
          (bundle.unassignedReports?.length ?? 0) > 0 ||
          bundle.reports.length !== sourceEntries.length)
      ) {
        return {
          status: 'recovery_required',
          reason: '旧版已锁定月报存在损坏、跨年冲突或未识别月份，已进入保护恢复态',
        };
      }
    } else if (
      state.bundle &&
      Array.isArray(state.bundle.reports) &&
      state.bundle.reports.length > 0
    ) {
      bundle = await ingestMonthlyFiles([], state.year, {
        seedReports: state.bundle.reports,
      });
    } else if (Array.isArray(state.seedReports) && state.seedReports.length > 0) {
      bundle = await ingestMonthlyFiles([], state.year, {
        seedReports: state.seedReports,
      });
    }
  } catch (err) {
    return {
      status: 'recovery_required',
      reason: err instanceof Error ? err.message : '旧版月报文件二进制解析失败',
    };
  }

  if (!bundle || (isLockedSession && bundle.reports.length === 0)) {
    return {
      status: 'recovery_required',
      reason: '旧版锁定会话缺少可重建的有效月报数据',
    };
  }

  const actualSpanById = new Map<SourceSpanId, RawWorkItem>();
  for (const rep of bundle.reports) {
    for (const item of rep.actualItems) {
      if (item.section === 'actual') {
        actualSpanById.set(item.spanId, item);
      }
    }
  }

  const legacyReportsForVerify: MonthlyReportParsed[] = [
    ...(Array.isArray(state.bundle?.reports) ? state.bundle!.reports : []),
    ...(Array.isArray(state.seedReports) ? state.seedReports : []),
  ];
  const resolveActualSpanId = buildLegacyToV2ActualSpanResolver({
    actualSpanById,
    legacyReports: legacyReportsForVerify,
  });

  const disambiguation = disambiguateProjects(bundle, null);
  let entityPartition: EntityPartitionState;

  try {
    if (state.entityPartition) {
      entityPartition = state.entityPartition;
    } else {
      entityPartition = createEntityPartitionFromDisambiguation({
        bundle,
        disambiguation,
      });

      const legacyClusters: Array<{
        projectId: string;
        canonicalName: string;
        shortCode?: string;
        primaryCategoryId: ITEICategoryId;
        spanIds: string[];
      }> = [];
      if (Array.isArray(state.disambiguation?.clusters)) {
        for (const c of state.disambiguation!.clusters) {
          if (c && Array.isArray(c.actualSpans)) {
            legacyClusters.push({
              projectId: c.projectId,
              canonicalName: c.canonicalName,
              shortCode: c.shortCode,
              primaryCategoryId: c.primaryCategoryId,
              spanIds: c.actualSpans.map((s) => s.spanId),
            });
          }
        }
      } else if (Array.isArray(state.ledger?.projects)) {
        for (const p of state.ledger!.projects) {
          if (p && Array.isArray(p.allSourceSpanIds)) {
            legacyClusters.push({
              projectId: p.projectId,
              canonicalName: p.canonicalName,
              shortCode: p.shortCode,
              primaryCategoryId: p.categoryId,
              spanIds: p.allSourceSpanIds,
            });
          }
        }
      }

      const legacyPatches: Array<{
        patch: DisambiguationPatchInput | LlmDisambiguationPatch;
        enforceConflictGuard: boolean;
      }> = [];
      if (state.llmDisambigPatch) {
        legacyPatches.push({
          patch: state.llmDisambigPatch,
          enforceConflictGuard: true,
        });
      }
      if (Array.isArray(state.userDisambigPatches) && state.userDisambigPatches.length > 0) {
        for (const p of state.userDisambigPatches) {
          legacyPatches.push({
            patch: p,
            enforceConflictGuard: false,
          });
        }
      }

      if (legacyClusters.length > 0 || legacyPatches.length > 0) {
        entityPartition = applyVerifiableLegacyClustersAndPatches({
          initialPartition: entityPartition,
          bundle,
          actualSpanById,
          resolveActualSpanId,
          legacyClusters,
          patches: legacyPatches,
        });
      }
    }
  } catch (err) {
    return {
      status: 'recovery_required',
      reason: err instanceof Error ? err.message : '旧版实体分区结构校验失败',
    };
  }

  const legacyArbsList: ArbitrationItem[] = [
    ...(Array.isArray(state.disambiguation?.arbitrations)
      ? state.disambiguation!.arbitrations
      : []),
    ...(Array.isArray(state.ledger?.arbitrations) ? state.ledger!.arbitrations : []),
  ];
  const prunedArbs = state.entityPartition
    ? pruneInvalidatedArbitrationSelections({
        arbitrations: disambiguation.arbitrations,
        selectedOptions: state.selectedOptions ?? {},
        confirmedArbitrations: state.confirmedArbitrations ?? {},
      })
    : (() => {
        const migratedArbs = migrateAndVerifyLegacyArbitrations({
          partition: entityPartition,
          bundle,
          v2Arbitrations: disambiguation.arbitrations,
          legacyArbitrations: legacyArbsList,
          rawSelectedOptions: state.selectedOptions ?? {},
          rawConfirmedArbitrations: state.confirmedArbitrations ?? {},
          resolveActualSpanId,
        });
        entityPartition = migratedArbs.partition;
        return {
          selectedOptions: migratedArbs.selectedOptions,
          confirmedArbitrations: migratedArbs.confirmedArbitrations,
        };
      })();

  // 严格剥离已删除功能的旧字段（attachments、horizontalContractCount、horizontalRevenueWan，§2.1 #7 & §3.2 #4）
  const cleanMeta: UserMetaSupplement = {
    year: state.year,
    employeeName:
      (!isPlaceholderEmployeeName(state.meta?.employeeName)
        ? state.meta.employeeName.trim()
        : '') ||
      (!isPlaceholderEmployeeName(bundle.employeeName) ? bundle.employeeName : '') ||
      state.employeeName ||
      '待填姓名',
    department: state.meta?.department?.trim() || bundle.department?.trim() || '传感与仪器中心',
    jobTitle: state.meta?.jobTitle?.trim() || '工程师',
    ...(state.meta?.annualGoalsOverviewOverride !== undefined
      ? { annualGoalsOverviewOverride: state.meta.annualGoalsOverviewOverride }
      : {}),
    ...(state.meta?.categoryGoalsOverride !== undefined
      ? { categoryGoalsOverride: state.meta.categoryGoalsOverride }
      : {}),
    ...(state.meta?.selfEvaluationOverride !== undefined
      ? { selfEvaluationOverride: state.meta.selfEvaluationOverride }
      : {}),
    ...(state.meta?.effortDirectionsOverride !== undefined
      ? { effortDirectionsOverride: state.meta.effortDirectionsOverride }
      : {}),
    ...(state.meta?.suggestionsOverride !== undefined
      ? { suggestionsOverride: state.meta.suggestionsOverride }
      : {}),
  };

  // Build exact segmentId / proj:<projectId> -> provenance spanIds lookup from legacy ledger & disambiguation (never by name!)
  const legacyProvenanceSpansByKey = new Map<string, string[]>();
  if (state.ledger?.document?.categorySegments) {
    for (const def of ITEI_CATEGORIES) {
      const segs = state.ledger.document.categorySegments[def.id] ?? [];
      for (const seg of segs) {
        const provSpans = Array.from(
          new Set((seg.provenance ?? []).map((p) => p.spanId).filter(Boolean)),
        );
        if (provSpans.length > 0) {
          if (seg.segmentId) {
            legacyProvenanceSpansByKey.set(seg.segmentId, provSpans);
          }
          if (seg.projectId) {
            legacyProvenanceSpansByKey.set(`proj:${seg.projectId}`, provSpans);
            legacyProvenanceSpansByKey.set(seg.projectId, provSpans);
          }
        }
      }
    }
  }
  if (Array.isArray(state.ledger?.projects)) {
    for (const proj of state.ledger!.projects) {
      if (proj?.projectId && Array.isArray(proj.allSourceSpanIds) && proj.allSourceSpanIds.length > 0) {
        const key = `proj:${proj.projectId}`;
        if (!legacyProvenanceSpansByKey.has(key)) {
          legacyProvenanceSpansByKey.set(key, [...proj.allSourceSpanIds]);
        }
      }
    }
  }
  if (Array.isArray(state.disambiguation?.clusters)) {
    for (const cl of state.disambiguation!.clusters) {
      if (cl?.projectId && Array.isArray(cl.actualSpans) && cl.actualSpans.length > 0) {
        const key = `proj:${cl.projectId}`;
        if (!legacyProvenanceSpansByKey.has(key)) {
          legacyProvenanceSpansByKey.set(
            key,
            cl.actualSpans.map((s) => s.spanId),
          );
        }
      }
    }
  }

  const upgradedSegmentOverrides: Record<string, PersistedSegmentOverrideRecord> = {};
  const unattributableOrphans: OrphanedDraftReference[] = [];

  for (const [rawKey, rawRec] of Object.entries(state.segmentOverrides ?? {})) {
    if (!rawRec || typeof rawRec !== 'object') continue;
    const rec = rawRec as PersistedSegmentOverride;
    const hasCustom = rec.mode === 'custom' || rec.customText !== undefined;
    if (!hasCustom && !rec.storageKey) continue;
    const customText = rec.customText ?? '';

    const legacyAdjMatch = rawKey.match(/^seg-cat([1-8])-general$/);
    const role = rec.role ?? (legacyAdjMatch ? 'category_adjustment' : 'project');
    if (role === 'category_intro' || role === 'category_adjustment') {
      const catId =
        rec.categoryId ?? (legacyAdjMatch ? (Number(legacyAdjMatch[1]) as ITEICategoryId) : undefined);
      const sig =
        rec.spanSignature ||
        (role === 'category_adjustment'
          ? `cat_adj:${catId ?? 1}`
          : `cat_intro:${catId ?? 1}`);
      const storageKey = buildSegmentOverrideStorageKey({
        accountScope: state.accountScope,
        yearKey: state.yearKey,
        sessionEpoch: state.sessionEpoch,
        role,
        spanSignature: sig,
        categoryId: catId,
      });
      upgradedSegmentOverrides[storageKey] = {
        storageKey,
        accountScope: state.accountScope,
        yearKey: state.yearKey,
        sessionEpoch: state.sessionEpoch,
        role,
        ...(catId !== undefined ? { categoryId: catId } : {}),
        spanSignature: sig,
        anchorSpanIds: [],
        originalProjectName: rec.originalProjectName || rec.canonicalName || rawKey,
        months: Array.isArray(rec.months) ? [...rec.months] : [],
        customText,
        updatedAtRevision: rec.updatedAtRevision ?? state.documentRevision ?? 1,
      };
      continue;
    }

    const candidateAnchorSpans =
      Array.isArray(rec.anchorSpanIds) && rec.anchorSpanIds.length > 0
        ? rec.anchorSpanIds
        : (legacyProvenanceSpansByKey.get(rawKey) ?? []);

    const nonPlanRawAnchors = Array.from(
      new Set(
        candidateAnchorSpans.filter(
          (sid) => typeof sid === 'string' && sid.length > 0 && !/#plan(?:\.|\b|$)/i.test(sid),
        ),
      ),
    );
    const mappedV2Anchors: SourceSpanId[] = [];
    let allAnchorsVerifiable = nonPlanRawAnchors.length > 0;
    for (const rawSid of nonPlanRawAnchors) {
      const resolvedSid = resolveActualSpanId(rawSid);
      if (!resolvedSid) {
        allAnchorsVerifiable = false;
        break;
      }
      if (!mappedV2Anchors.includes(resolvedSid)) {
        mappedV2Anchors.push(resolvedSid);
      }
    }

    if (allAnchorsVerifiable && mappedV2Anchors.length > 0) {
      const spanSignature = computeSpanSignature(mappedV2Anchors);
      const storageKey = buildSegmentOverrideStorageKey({
        accountScope: state.accountScope,
        yearKey: state.yearKey,
        sessionEpoch: state.sessionEpoch,
        role: normalizeOverrideLookupRole(role),
        spanSignature,
      });
      const derivedMonths = Array.from(
        new Set(
          mappedV2Anchors
            .map((sid) => actualSpanById.get(sid)?.month)
            .filter((m): m is number => typeof m === 'number' && m >= 1 && m <= 12),
        ),
      ).sort((a, b) => a - b);
      const firstCat = actualSpanById.get(mappedV2Anchors[0])?.categoryId;

      upgradedSegmentOverrides[storageKey] = {
        storageKey,
        accountScope: state.accountScope,
        yearKey: state.yearKey,
        sessionEpoch: state.sessionEpoch,
        role: role === 'scattered_item' ? 'scattered_item' : 'project',
        ...(rec.categoryId ?? firstCat
          ? { categoryId: (rec.categoryId ?? firstCat) as ITEICategoryId }
          : {}),
        spanSignature,
        anchorSpanIds: mappedV2Anchors,
        originalProjectName: rec.originalProjectName || rec.canonicalName || rawKey,
        months:
          Array.isArray(rec.months) && rec.months.length > 0 ? [...rec.months] : derivedMonths,
        customText,
        updatedAtRevision: rec.updatedAtRevision ?? state.documentRevision ?? 1,
      };
    } else if (customText.trim().length > 0) {
      // 无法精确归属至当前实际来源集合的旧改稿保留为原稿参考卡，严禁按名称猜配
      unattributableOrphans.push({
        id: `orphan_legacy::${state.accountScope}::${state.yearKey}::e${state.sessionEpoch}::${rawKey}`,
        spanSignature: rec.spanSignature || `legacy_unattributable:${rawKey}`,
        anchorSpanIds: mappedV2Anchors,
        originalProjectName: rec.originalProjectName || rec.canonicalName || rawKey,
        months: Array.isArray(rec.months) ? [...rec.months] : [],
        customText,
        createdAtRevision: rec.updatedAtRevision ?? state.documentRevision ?? 1,
      });
    }
  }

  let recomputed: WorkbenchRecomputeResult;
  try {
    recomputed = recomputeWorkbenchFromPartition({
      bundle,
      disambiguation,
      entityPartition,
      meta: cleanMeta,
      selectedOptions: prunedArbs.selectedOptions,
      llmSynthesisPatch: state.llmSynthPatch,
      synthesisOptions: {
        accountScope: state.accountScope,
        yearKey: state.yearKey,
        sessionEpoch: state.sessionEpoch,
        documentRevision: state.documentRevision || 1,
        sourceManifestHash: state.sourceManifestHash,
        quickSelections: state.quickSelections,
        docFieldOverrides: state.docFieldOverrides,
        segmentOverrides: upgradedSegmentOverrides,
      },
    });
  } catch (err) {
    return {
      status: 'recovery_required',
      reason: err instanceof Error ? err.message : '旧版台账工时守恒复核未通过',
    };
  }

  const seenOrphanIds = new Set<string>();
  const combinedOrphans: OrphanedDraftReference[] = [];
  for (const item of [
    ...recomputed.orphanedDrafts,
    ...unattributableOrphans,
    ...(state.orphanedDrafts ?? []),
  ]) {
    if (!item || seenOrphanIds.has(item.id)) continue;
    seenOrphanIds.add(item.id);
    combinedOrphans.push(item);
  }

  const statePatch: PartitionStatePatchInput = {
    meta: cleanMeta,
    selectedOptions: prunedArbs.selectedOptions,
    confirmedArbitrations: prunedArbs.confirmedArbitrations,
    entityPartition: recomputed.entityPartition,
    cannotLinkPairs: recomputed.entityPartition.cannotLinkPairs,
    segmentOverrides: upgradedSegmentOverrides,
    orphanedDrafts: combinedOrphans,
    bundle,
    disambiguation,
    ledger: recomputed.ledger,
  };

  return {
    status: 'ok',
    bundle,
    disambiguation,
    ...recomputed,
    orphanedDrafts: combinedOrphans,
    upgradedSegmentOverrides,
    statePatch,
  };
}

/**
 * 端到端确定性 + 可选大模型补丁流水线编排器
 */
export async function runAnnualSynthesisPipeline(
  options: PipelineBuildOptions,
): Promise<PipelineStageState> {
  const priorBaseline = options.priorDocxBuffer
    ? await parsePriorAnnualDocx(options.priorDocxBuffer)
    : (options.priorBaseline ?? null);

  const targetYear =
    typeof options.metaOverrides?.year === 'number' &&
    Number.isFinite(options.metaOverrides.year) &&
    options.metaOverrides.year > 0
      ? options.metaOverrides.year
      : undefined;

  const bundle = await ingestMonthlyFiles(options.monthlyFiles, targetYear, {
    seedReports: options.seedReports,
  });

  let disambiguation = disambiguateProjects(bundle, priorBaseline);
  if (options.llmDisambiguationPatch) {
    disambiguation = applyLlmDisambiguationPatch(disambiguation, options.llmDisambiguationPatch);
  }

  const resolvedMeta: UserMetaSupplement = {
    year: targetYear || bundle.year || 2026,
    employeeName:
      (!isPlaceholderEmployeeName(options.metaOverrides?.employeeName)
        ? options.metaOverrides?.employeeName?.trim()
        : '') ||
      (!isPlaceholderEmployeeName(bundle.employeeName) ? bundle.employeeName : '') ||
      (!isPlaceholderEmployeeName(priorBaseline?.employeeName) ? priorBaseline?.employeeName : '') ||
      '待填姓名',
    department:
      options.metaOverrides?.department?.trim() ||
      priorBaseline?.department ||
      bundle.department?.trim() ||
      '传感与仪器中心',
    jobTitle:
      options.metaOverrides?.jobTitle?.trim() ||
      priorBaseline?.jobTitle ||
      '工程师',
    annualGoalsOverviewOverride: options.metaOverrides?.annualGoalsOverviewOverride,
    categoryGoalsOverride: options.metaOverrides?.categoryGoalsOverride,
    horizontalContractCount: options.metaOverrides?.horizontalContractCount,
    horizontalRevenueWan: options.metaOverrides?.horizontalRevenueWan,
    selfEvaluationOverride: options.metaOverrides?.selfEvaluationOverride,
    effortDirectionsOverride: options.metaOverrides?.effortDirectionsOverride,
    suggestionsOverride: options.metaOverrides?.suggestionsOverride,
    attachments: options.metaOverrides?.attachments,
  };

  let entityPartition: EntityPartitionState;
  let effectiveSelectedOptions = options.selectedArbitrationOptions;

  if (options.entityPartition) {
    entityPartition = options.entityPartition;
  } else {
    const partitionSeedDisambig: DisambiguationResult = options.llmDisambiguationPatch
      ? { ...disambiguation, baseClusters: disambiguation.clusters }
      : disambiguation;
    entityPartition = createEntityPartitionFromDisambiguation({
      bundle,
      disambiguation: partitionSeedDisambig,
    });
    if (options.adoptRecommendedCandidates) {
      const adopted = adoptAllRecommendedCandidates({
        partition: entityPartition,
        candidates: disambiguation.mergeCandidates ?? [],
        arbitrations: disambiguation.arbitrations,
        selectedOptions: effectiveSelectedOptions,
        bundle,
        identitySlotsBySpanId: disambiguation.identitySlotsBySpanId,
      });
      entityPartition = adopted.partition;
      effectiveSelectedOptions = adopted.selectedOptions;
    }
  }

  const recomputed = recomputeWorkbenchFromPartition({
    bundle,
    disambiguation,
    entityPartition,
    meta: resolvedMeta,
    priorBaseline,
    selectedOptions: effectiveSelectedOptions,
    llmSynthesisPatch: options.llmSynthesisPatch ?? null,
    synthesisOptions: options.synthesisOptions,
  });

  return {
    bundle,
    priorBaseline,
    disambiguation,
    resolvedMeta,
    ...recomputed,
  };
}

/**
 * 在已有解析与消歧结果基础上，因用户切换仲裁单选项而瞬时重算统一台账
 */
export function recomputeLedgerWithArbitrations(params: {
  bundle: IngestionBundle;
  disambiguation: DisambiguationResult;
  meta: UserMetaSupplement;
  priorBaseline: PriorDocxBaseline | null;
  selectedOptions: Record<string, string>;
  llmSynthesisPatch?: LlmSynthesisPatch | null;
  synthesisOptions?: SynthesisDocumentOptions;
}): CanonicalAnnualLedger {
  const ledgerCore = reconcileAnnualLedger({
    bundle: params.bundle,
    disambiguation: params.disambiguation,
    meta: params.meta,
    priorBaseline: params.priorBaseline,
    selectedOptions: params.selectedOptions,
  });
  return assembleCanonicalLedger(
    ledgerCore,
    params.priorBaseline,
    params.llmSynthesisPatch ?? null,
    params.synthesisOptions,
  );
}
