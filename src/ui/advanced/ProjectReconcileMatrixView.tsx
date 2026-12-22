import React, { useEffect, useId, useMemo, useRef, useState } from 'react';
import {
  IconAlertCircle,
  IconAlertTriangle,
  IconArrowRight,
  IconArrowsSplit,
  IconCheck,
  IconChevronDown,
  IconChevronUp,
  IconFileSpreadsheet,
  IconGitMerge,
  IconInfoCircle,
  IconSearch,
  IconX,
} from '@tabler/icons-react';
import {
  ITEI_CATEGORIES,
  ITEI_CATEGORY_MAP,
  type ArbitrationItem,
  type CanonicalAnnualLedger,
  type CanonicalProject,
  type CentiDays,
  type EntityPartitionState,
  type EntityRecord,
  type ITEICategoryId,
  type IdentitySlots,
  type ProperNameMergeCandidate,
  type SourceSpanId,
  type SourceSpanRecord,
} from '../../core/contract';
import { checkGroupIdentityConflict, extractIdentitySlots } from '../../core/disambiguate';
import { canonicalCannotLinkPair } from '../../core/entityPartition';
import { DETAIL_MONTHS, buildMonthlyDetailSheetData } from '../../core/monthlyDetailRows';
import { formatCentiDays, resolveCentiDaysFromNumberOrCenti } from '../../core/workdays';
import { getArbitrationKindLabel } from '../labels';

export interface ManualMergeRequest {
  entityIds: string[];
  targetCanonicalName: string;
  targetShortCode?: string;
  targetCategoryId: ITEICategoryId;
}

export interface ProjectReconcileMatrixViewProps {
  ledger: CanonicalAnnualLedger;
  partitionState: EntityPartitionState;
  mergeCandidates?: ProperNameMergeCandidate[];
  arbitrations?: ArbitrationItem[];
  hardConflictReasonsByCandidateId?: Record<string, string[]>;
  identitySlotsBySpanId?: Record<SourceSpanId, IdentitySlots>;
  conservationError?: string | null;
  onAdoptCandidate: (candidateId: string) => void;
  onRejectCandidate: (candidateId: string) => void;
  onUnapplyCandidate: (candidateId: string) => void;
  onAdoptAllCandidates: () => void;
  onSelectArbitrationOption: (arbitrationId: string, optionId: string) => void;
  onMergeEntities: (request: ManualMergeRequest) => boolean | void;
  onUnmergeEntity: (entityId: string) => void;
  onRenameEntity: (entityId: string, canonicalName: string, shortCode?: string) => void;
  onChangeEntityCategory: (entityId: string, categoryId: ITEICategoryId) => void;
  onProceedToWord: () => void;
  className?: string;
}

interface ActiveDrilldownCell {
  projectId: string;
  month: number;
}

type CandidateWithOptionalHardReasons = ProperNameMergeCandidate & {
  hardConflictReasons?: string[];
};

function safeResolveCenti(centi: number | null | undefined, daysFallback: number | null | undefined): CentiDays {
  try {
    return resolveCentiDaysFromNumberOrCenti(centi, daysFallback) ?? 0;
  } catch {
    return 0;
  }
}

function safeFormatDays(centi: CentiDays): string {
  try {
    return formatCentiDays(centi);
  } catch {
    return '0';
  }
}

function getCandidateHardConflictReasons(
  candidate: CandidateWithOptionalHardReasons,
  overrideMap?: Record<string, string[]>,
): string[] {
  const combined = new Set<string>();
  const extra = overrideMap?.[candidate.candidateId];
  if (extra) {
    for (const r of extra) {
      if (r.trim()) combined.add(r.trim());
    }
  }
  if (Array.isArray(candidate.hardConflictReasons)) {
    for (const r of candidate.hardConflictReasons) {
      if (r.trim()) combined.add(r.trim());
    }
  }
  if (!candidate.isAmbiguousCompetingAnchor && Array.isArray(candidate.conflictReasons)) {
    for (const r of candidate.conflictReasons) {
      if (r.trim()) combined.add(r.trim());
    }
  }
  return Array.from(combined);
}

function ensureErrorPrefix(msg: string): string {
  const trimmed = msg.trim();
  if (!trimmed) return '';
  return trimmed.startsWith('错误：') ? trimmed : `错误：${trimmed}`;
}

interface MatrixNameEditorProps {
  entityId: string;
  canonicalName: string;
  shortCode?: string;
  onCommit: (entityId: string, canonicalName: string, shortCode?: string) => void;
}

function MatrixNameEditor(props: MatrixNameEditorProps): JSX.Element {
  const { entityId, canonicalName, shortCode, onCommit } = props;
  const [nameDraft, setNameDraft] = useState(canonicalName);
  const [codeDraft, setCodeDraft] = useState(shortCode ?? '');

  useEffect(() => {
    setNameDraft(canonicalName);
  }, [canonicalName]);

  useEffect(() => {
    setCodeDraft(shortCode ?? '');
  }, [shortCode]);

  const commitName = (): void => {
    const trimmedName = nameDraft.trim();
    const trimmedCode = codeDraft.trim();
    if (!trimmedName) {
      setNameDraft(canonicalName);
      return;
    }
    if (trimmedName !== canonicalName || trimmedCode !== (shortCode ?? '')) {
      onCommit(entityId, trimmedName, trimmedCode || undefined);
    }
  };

  const commitCode = (): void => {
    const trimmedName = nameDraft.trim() || canonicalName;
    const trimmedCode = codeDraft.trim();
    if (trimmedCode !== (shortCode ?? '')) {
      onCommit(entityId, trimmedName, trimmedCode || undefined);
    }
  };

  return (
    <div className="itei-matrix-name-fields">
      <input
        type="text"
        className="itei-matrix-name-input"
        aria-label={`项目规范名：${canonicalName}`}
        value={nameDraft}
        onChange={(e) => setNameDraft(e.target.value)}
        onBlur={commitName}
        onKeyDown={(e) => {
          if (e.key === 'Enter') {
            e.preventDefault();
            e.currentTarget.blur();
          } else if (e.key === 'Escape') {
            e.preventDefault();
            setNameDraft(canonicalName);
            e.currentTarget.blur();
          }
        }}
      />
      <div className="itei-matrix-code-row">
        <span className="itei-matrix-field-hint">简称</span>
        <input
          type="text"
          className="itei-matrix-code-input"
          aria-label={`项目简称：${canonicalName}`}
          placeholder="可选"
          value={codeDraft}
          onChange={(e) => setCodeDraft(e.target.value)}
          onBlur={commitCode}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              e.preventDefault();
              e.currentTarget.blur();
            } else if (e.key === 'Escape') {
              e.preventDefault();
              setCodeDraft(shortCode ?? '');
              e.currentTarget.blur();
            }
          }}
        />
      </div>
    </div>
  );
}

export function ProjectReconcileMatrixView(props: ProjectReconcileMatrixViewProps): JSX.Element {
  const {
    ledger,
    partitionState,
    mergeCandidates = [],
    arbitrations,
    hardConflictReasonsByCandidateId,
    identitySlotsBySpanId,
    conservationError,
    onAdoptCandidate,
    onRejectCandidate,
    onUnapplyCandidate,
    onAdoptAllCandidates,
    onSelectArbitrationOption,
    onMergeEntities,
    onUnmergeEntity,
    onRenameEntity,
    onChangeEntityCategory,
    onProceedToWord,
    className,
  } = props;

  const searchInputId = useId();
  const categoryFilterId = useId();
  const mergeNameInputId = useId();
  const mergeCodeInputId = useId();
  const mergeCatSelectId = useId();

  const [suggestionsExpanded, setSuggestionsExpanded] = useState(true);
  const [searchQuery, setSearchQuery] = useState('');
  const [categoryFilter, setCategoryFilter] = useState<'all' | ITEICategoryId>('all');
  const [selectedEntityIds, setSelectedEntityIds] = useState<string[]>([]);
  const [mergeTargetName, setMergeTargetName] = useState('');
  const [mergeTargetShortCode, setMergeTargetShortCode] = useState('');
  const [mergeTargetCategoryId, setMergeTargetCategoryId] = useState<ITEICategoryId>(1);
  const [activeDrilldown, setActiveDrilldown] = useState<ActiveDrilldownCell | null>(null);
  const [localError, setLocalError] = useState<string | null>(null);

  const cellButtonRefs = useRef<Map<string, HTMLButtonElement>>(new Map());
  const drilldownRef = useRef<HTMLElement | null>(null);

  const effectiveArbitrations = arbitrations ?? ledger.arbitrations ?? [];

  const rejectedSet = useMemo(
    () => new Set(partitionState.rejectedCandidateIds ?? []),
    [partitionState.rejectedCandidateIds],
  );

  const cannotLinkSet = useMemo(
    () => new Set(partitionState.cannotLinkPairs ?? []),
    [partitionState.cannotLinkPairs],
  );

  const projectById = useMemo(() => {
    const map = new Map<string, CanonicalProject>();
    for (const p of ledger.projects) {
      map.set(p.projectId, p);
    }
    return map;
  }, [ledger.projects]);

  const detailData = useMemo(() => buildMonthlyDetailSheetData(ledger), [ledger]);

  const entityRows = useMemo(() => {
    const ids = partitionState.orderedEntityIds ?? Object.keys(partitionState.entitiesById);
    const out: Array<{ entity: EntityRecord; project: CanonicalProject | undefined; totalCentiDays: CentiDays }> = [];
    for (const id of ids) {
      const entity = partitionState.entitiesById[id];
      if (!entity) continue;
      const project = projectById.get(entity.entityId);
      const totalCentiDays = project
        ? safeResolveCenti(project.totalCentiDays, project.totalDays)
        : entity.memberSpanIds.reduce(
            (sum, sid) => sum + (ledger.allocatedCentiDaysBySpanId?.[sid] ?? 0),
            0,
          );
      out.push({ entity, project, totalCentiDays });
    }
    return out;
  }, [partitionState, projectById, ledger.allocatedCentiDaysBySpanId]);

  // 清除已不存在的选中项
  useEffect(() => {
    setSelectedEntityIds((prev) => {
      const next = prev.filter((id) => Boolean(partitionState.entitiesById[id]));
      return next.length === prev.length ? prev : next;
    });
  }, [partitionState.entitiesById]);

  // 当下钻单元格对应项目已移除时清空
  useEffect(() => {
    if (activeDrilldown && !partitionState.entitiesById[activeDrilldown.projectId]) {
      setActiveDrilldown(null);
    }
  }, [activeDrilldown, partitionState.entitiesById]);

  const filteredRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return entityRows.filter(({ entity }) => {
      if (categoryFilter !== 'all' && entity.categoryId !== categoryFilter) {
        return false;
      }
      if (!q) return true;
      const catName = ITEI_CATEGORY_MAP[entity.categoryId]?.name ?? '';
      return (
        entity.canonicalName.toLowerCase().includes(q) ||
        (entity.shortCode ?? '').toLowerCase().includes(q) ||
        entity.aliases.some((a) => a.toLowerCase().includes(q)) ||
        catName.toLowerCase().includes(q)
      );
    });
  }, [entityRows, searchQuery, categoryFilter]);

  const selectedRecords = useMemo(() => {
    return selectedEntityIds
      .map((id) => {
        const entity = partitionState.entitiesById[id];
        if (!entity) return null;
        const project = projectById.get(id);
        const totalCentiDays = project
          ? safeResolveCenti(project.totalCentiDays, project.totalDays)
          : entity.memberSpanIds.reduce(
              (sum, sid) => sum + (ledger.allocatedCentiDaysBySpanId?.[sid] ?? 0),
              0,
            );
        return { entity, project, totalCentiDays };
      })
      .filter((x): x is { entity: EntityRecord; project: CanonicalProject | undefined; totalCentiDays: CentiDays } => x !== null);
  }, [selectedEntityIds, partitionState.entitiesById, projectById, ledger.allocatedCentiDaysBySpanId]);

  const selectionSummaryKey = selectedEntityIds.join('|');
  useEffect(() => {
    if (selectedRecords.length < 2) {
      return;
    }
    const sortedByHours = [...selectedRecords].sort((a, b) => b.totalCentiDays - a.totalCentiDays);
    const primary = sortedByHours[0].entity;
    setMergeTargetName(primary.canonicalName);
    setMergeTargetShortCode(primary.shortCode ?? '');
    setMergeTargetCategoryId(primary.categoryId);
    setLocalError(null);
  }, [selectionSummaryKey]); // eslint-disable-line react-hooks/exhaustive-deps

  const mergePreview = useMemo(() => {
    if (selectedRecords.length < 2) return null;
    const totalCentiDays = selectedRecords.reduce((sum, r) => sum + r.totalCentiDays, 0);
    const monthCounts = new Map<number, number>();
    const allSpanIds: SourceSpanId[] = [];
    let hasCannotLink = false;

    for (const r of selectedRecords) {
      allSpanIds.push(...r.entity.memberSpanIds);
      const activeMonthSet = new Set<number>();
      if (r.project) {
        for (const m of DETAIL_MONTHS) {
          const cell = r.project.monthlyMatrix?.[m];
          if (cell && (cell.active || cell.sourceSpanIds.length > 0)) {
            activeMonthSet.add(m);
          }
        }
      } else {
        for (const sid of r.entity.memberSpanIds) {
          const sp = ledger.sourceSpanIndex?.spansById[sid];
          if (sp && sp.confirmedMonth >= 1 && sp.confirmedMonth <= 12) {
            activeMonthSet.add(sp.confirmedMonth);
          }
        }
      }
      for (const m of activeMonthSet) {
        monthCounts.set(m, (monthCounts.get(m) ?? 0) + 1);
      }
    }

    const overlappingMonths = Array.from(monthCounts.entries())
      .filter(([, count]) => count > 1)
      .map(([m]) => m)
      .sort((a, b) => a - b);

    for (let i = 0; i < selectedRecords.length && !hasCannotLink; i += 1) {
      for (let j = i + 1; j < selectedRecords.length && !hasCannotLink; j += 1) {
        const spansA = selectedRecords[i].entity.memberSpanIds;
        const spansB = selectedRecords[j].entity.memberSpanIds;
        for (const a of spansA) {
          for (const b of spansB) {
            if (cannotLinkSet.has(canonicalCannotLinkPair(a, b))) {
              hasCannotLink = true;
              break;
            }
          }
          if (hasCannotLink) break;
        }
      }
    }

    const slotsList: IdentitySlots[] = [];
    const uniqueSpans = Array.from(new Set(allSpanIds));
    for (const sid of uniqueSpans) {
      if (identitySlotsBySpanId?.[sid]) {
        slotsList.push(identitySlotsBySpanId[sid]);
      } else {
        const sp = ledger.sourceSpanIndex?.spansById[sid];
        if (sp) {
          slotsList.push(extractIdentitySlots(sp.cleanedText || sp.rawText));
        }
      }
    }
    const identityCheck =
      slotsList.length >= 2 ? checkGroupIdentityConflict(slotsList) : { conflict: false, reasons: [] };

    return {
      totalCentiDays,
      overlappingMonths,
      hasCannotLink,
      identityConflictReasons: identityCheck.reasons,
      allCategoryIds: Array.from(new Set(selectedRecords.map((r) => r.entity.categoryId))),
    };
  }, [selectedRecords, cannotLinkSet, identitySlotsBySpanId, ledger.sourceSpanIndex]);

  const blockedByAdoptedCompetingIds = useMemo(() => {
    const appliedSnapshots = partitionState.appliedCandidateSnapshots ?? {};
    const blocked = new Set<string>();
    for (const candidate of mergeCandidates) {
      if (appliedSnapshots[candidate.candidateId]) {
        for (const compId of candidate.competingCandidateIds) {
          if (compId !== candidate.candidateId) {
            blocked.add(compId);
          }
        }
      } else if (
        candidate.competingCandidateIds.some(
          (compId) => compId !== candidate.candidateId && Boolean(appliedSnapshots[compId]),
        )
      ) {
        blocked.add(candidate.candidateId);
      }
    }
    return blocked;
  }, [mergeCandidates, partitionState.appliedCandidateSnapshots]);

  const candidateStates = useMemo(() => {
    return mergeCandidates.map((candidate) => {
      const isApplied = Boolean(partitionState.appliedCandidateSnapshots?.[candidate.candidateId]);
      const isRejected = rejectedSet.has(candidate.candidateId);
      const isBlockedByCompeting = !isApplied && blockedByAdoptedCompetingIds.has(candidate.candidateId);
      const conflictReasonsSet = new Set(
        getCandidateHardConflictReasons(candidate, hardConflictReasonsByCandidateId),
      );
      const uniqueSpans = Array.from(new Set(candidate.memberSpanIds));

      let isBlockedByCannotLink = false;
      if (!isApplied && cannotLinkSet.size > 0 && uniqueSpans.length >= 2) {
        for (let i = 0; i < uniqueSpans.length && !isBlockedByCannotLink; i += 1) {
          for (let j = i + 1; j < uniqueSpans.length && !isBlockedByCannotLink; j += 1) {
            if (cannotLinkSet.has(canonicalCannotLinkPair(uniqueSpans[i], uniqueSpans[j]))) {
              isBlockedByCannotLink = true;
            }
          }
        }
      }

      if (uniqueSpans.length >= 2) {
        const slotsList: IdentitySlots[] = [];
        for (const sid of uniqueSpans) {
          if (identitySlotsBySpanId?.[sid]) {
            slotsList.push(identitySlotsBySpanId[sid]);
          } else {
            const sp = ledger.sourceSpanIndex?.spansById[sid];
            if (sp) {
              slotsList.push(extractIdentitySlots(sp.cleanedText || sp.rawText));
            }
          }
        }
        if (slotsList.length >= 2) {
          const identityCheck = checkGroupIdentityConflict(slotsList);
          if (identityCheck.conflict) {
            for (const r of identityCheck.reasons) {
              if (r.trim()) conflictReasonsSet.add(r.trim());
            }
          }
        }
      }

      const conflictReasons = Array.from(conflictReasonsSet);
      const hasHardConflict = conflictReasons.length > 0;
      const canAdopt =
        !isApplied &&
        !isRejected &&
        !hasHardConflict &&
        !isBlockedByCompeting &&
        !isBlockedByCannotLink;
      const canBatchAdopt =
        !isApplied &&
        !isRejected &&
        !hasHardConflict &&
        !candidate.isAmbiguousCompetingAnchor &&
        candidate.competingCandidateIds.length === 0 &&
        !isBlockedByCompeting &&
        !isBlockedByCannotLink;
      return {
        candidate,
        isApplied,
        isRejected,
        isBlockedByCompeting,
        isBlockedByCannotLink,
        conflictReasons,
        hasHardConflict,
        canAdopt,
        canBatchAdopt,
      };
    });
  }, [
    mergeCandidates,
    partitionState.appliedCandidateSnapshots,
    rejectedSet,
    blockedByAdoptedCompetingIds,
    hardConflictReasonsByCandidateId,
    cannotLinkSet,
    identitySlotsBySpanId,
    ledger.sourceSpanIndex,
  ]);

  const batchAdoptableCount = useMemo(
    () => candidateStates.filter((c) => c.canBatchAdopt).length,
    [candidateStates],
  );

  const pendingSuggestionCount = useMemo(
    () =>
      candidateStates.filter((c) => !c.isApplied && !c.isRejected).length +
      effectiveArbitrations.length,
    [candidateStates, effectiveArbitrations.length],
  );

  const nonProjectAdjustments = useMemo(() => {
    const items: Array<{ categoryId: ITEICategoryId; categoryName: string; centiDays: CentiDays }> = [];
    for (const cat of ITEI_CATEGORIES) {
      const cLedger = ledger.categories[cat.id];
      if (!cLedger) continue;
      const adjCenti = safeResolveCenti(
        cLedger.nonProjectAdjustmentCentiDays,
        cLedger.nonProjectDaysAdjustment,
      );
      if (adjCenti > 0) {
        items.push({
          categoryId: cat.id,
          categoryName: cat.name,
          centiDays: adjCenti,
        });
      }
    }
    return items;
  }, [ledger.categories]);

  const totalNonProjectAdjCenti = useMemo(
    () => nonProjectAdjustments.reduce((sum, item) => sum + item.centiDays, 0),
    [nonProjectAdjustments],
  );

  const detectedConservationError = useMemo(() => {
    if (conservationError) {
      return ensureErrorPrefix(conservationError);
    }
    let catSumCenti = 0;
    for (const cat of ITEI_CATEGORIES) {
      const cLedger = ledger.categories[cat.id];
      if (!cLedger) continue;
      const recCenti = safeResolveCenti(cLedger.reconciledCentiDays, cLedger.reconciledDays);
      const projSumCenti = cLedger.projects.reduce(
        (s, p) => s + safeResolveCenti(p.totalCentiDays, p.totalDays),
        0,
      );
      const adjCenti = safeResolveCenti(
        cLedger.nonProjectAdjustmentCentiDays,
        cLedger.nonProjectDaysAdjustment,
      );
      if (projSumCenti + adjCenti !== recCenti) {
        return `错误：${cat.fullLabel} 核定工时守恒异常（项目与调整之和 ${safeFormatDays(projSumCenti + adjCenti)} 天 ≠ 分类核定 ${safeFormatDays(recCenti)} 天）。`;
      }
      catSumCenti += recCenti;
    }
    const ledgerTotalCenti = safeResolveCenti(ledger.totalAnnualCentiDays, ledger.totalAnnualDays);
    if (catSumCenti !== ledgerTotalCenti) {
      return `错误：年度工时守恒异常（八类之和 ${safeFormatDays(catSumCenti)} 天 ≠ 年度总计 ${safeFormatDays(ledgerTotalCenti)} 天）。`;
    }
    return null;
  }, [conservationError, ledger]);

  const drilldownInfo = useMemo(() => {
    if (!activeDrilldown) return null;
    const entity = partitionState.entitiesById[activeDrilldown.projectId];
    const project = projectById.get(activeDrilldown.projectId);
    if (!entity || !project) return null;
    const cell = project.monthlyMatrix?.[activeDrilldown.month];
    const spanIds = cell?.sourceSpanIds ?? [];
    const spans: Array<{
      spanId: SourceSpanId;
      record: SourceSpanRecord | undefined;
      allocatedCentiDays: CentiDays;
    }> = spanIds.map((sid) => {
      const record = ledger.sourceSpanIndex?.spansById[sid];
      const alloc = ledger.allocatedCentiDaysBySpanId?.[sid] ?? 0;
      return { spanId: sid, record, allocatedCentiDays: alloc };
    });
    const cellAllocatedCenti = cell
      ? safeResolveCenti(cell.allocatedCentiDays, cell.allocatedDays)
      : 0;
    const catAdjCenti = safeResolveCenti(
      ledger.categories[entity.categoryId]?.nonProjectAdjustmentCentiDays,
      ledger.categories[entity.categoryId]?.nonProjectDaysAdjustment,
    );
    return {
      entity,
      project,
      month: activeDrilldown.month,
      cell,
      spans,
      cellAllocatedCenti,
      catAdjCenti,
    };
  }, [activeDrilldown, partitionState.entitiesById, projectById, ledger]);

  const handleToggleSelect = (entityId: string): void => {
    setSelectedEntityIds((prev) =>
      prev.includes(entityId) ? prev.filter((id) => id !== entityId) : [...prev, entityId],
    );
  };

  const handleConfirmMerge = (): void => {
    if (selectedRecords.length < 2) return;
    const trimmedName = mergeTargetName.trim();
    if (!trimmedName) {
      setLocalError('错误：合并目标规范名不能为空。');
      return;
    }
    setLocalError(null);
    const merged = onMergeEntities({
      entityIds: selectedRecords.map((r) => r.entity.entityId),
      targetCanonicalName: trimmedName,
      targetShortCode: mergeTargetShortCode.trim() || undefined,
      targetCategoryId: mergeTargetCategoryId,
    });
    if (merged !== false) {
      setSelectedEntityIds([]);
    }
  };

  const handleCellKeyDown = (
    event: React.KeyboardEvent<HTMLButtonElement>,
    rowIdx: number,
    monthIdx: number,
  ): void => {
    let nextRow = rowIdx;
    let nextCol = monthIdx;
    switch (event.key) {
      case 'ArrowRight':
        nextCol = Math.min(DETAIL_MONTHS.length - 1, monthIdx + 1);
        break;
      case 'ArrowLeft':
        nextCol = Math.max(0, monthIdx - 1);
        break;
      case 'ArrowDown':
        nextRow = Math.min(filteredRows.length - 1, rowIdx + 1);
        break;
      case 'ArrowUp':
        nextRow = Math.max(0, rowIdx - 1);
        break;
      case 'Home':
        nextCol = 0;
        break;
      case 'End':
        nextCol = DETAIL_MONTHS.length - 1;
        break;
      default:
        return;
    }
    event.preventDefault();
    const targetRow = filteredRows[nextRow];
    const targetMonth = DETAIL_MONTHS[nextCol];
    if (!targetRow || !targetMonth) return;
    const key = `${targetRow.entity.entityId}::${targetMonth}`;
    cellButtonRefs.current.get(key)?.focus();
  };

  const handleOpenDrilldown = (projectId: string, month: number): void => {
    setActiveDrilldown({ projectId, month });
    setTimeout(() => {
      drilldownRef.current?.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    }, 0);
  };

  const rootClassName = ['itei-adv-matrix-view', className].filter(Boolean).join(' ');
  const activeErrorBanner = localError || detectedConservationError;

  return (
    <div className={rootClassName}>
      {/* 顶部守恒/操作错误横幅 */}
      {activeErrorBanner ? (
        <div className="itei-adv-error-banner" role="alert">
          <IconAlertTriangle size={16} stroke={2} aria-hidden="true" />
          <span>{activeErrorBanner}</span>
        </div>
      ) : null}

      {/* 顶部建议栏：专名异写候选与工时/残片仲裁 */}
      <section className="itei-adv-panel" aria-label="合拆与工时核定建议">
        <div className="itei-adv-panel-header">
          <div className="itei-adv-panel-title-wrap">
            <h2 className="itei-adv-panel-title">待核对建议与仲裁</h2>
            <span className="itei-adv-count-pill">
              专名候选 {candidateStates.length} 项 · 仲裁 {effectiveArbitrations.length} 项
              {pendingSuggestionCount === 0 ? '（已全部处理）' : ''}
            </span>
          </div>
          <div className="itei-adv-panel-header-actions">
            <button
              type="button"
              className="itei-adv-btn itei-adv-btn-sm itei-adv-btn-primary"
              disabled={batchAdoptableCount === 0}
              title={
                batchAdoptableCount === 0
                  ? '暂无可批量采纳的无冲突未拒绝候选'
                  : '仅采纳有效、无硬冲突、未拒绝且非互斥锚点的候选，不覆盖人工归口'
              }
              onClick={onAdoptAllCandidates}
            >
              <IconCheck size={14} stroke={2} aria-hidden="true" />
              <span>全部采纳（{batchAdoptableCount}）</span>
            </button>
            <button
              type="button"
              className="itei-adv-btn itei-adv-btn-sm"
              aria-expanded={suggestionsExpanded}
              onClick={() => setSuggestionsExpanded((prev) => !prev)}
            >
              {suggestionsExpanded ? (
                <IconChevronUp size={14} stroke={2} aria-hidden="true" />
              ) : (
                <IconChevronDown size={14} stroke={2} aria-hidden="true" />
              )}
              <span>{suggestionsExpanded ? '收起建议' : '展开建议'}</span>
            </button>
          </div>
        </div>

        {suggestionsExpanded ? (
          <div className="itei-adv-suggestions-body">
            {candidateStates.length === 0 && effectiveArbitrations.length === 0 ? (
              <div className="itei-adv-empty-inline">
                <IconInfoCircle size={15} stroke={1.8} aria-hidden="true" />
                <span>当前无待处理的专名异写候选或工时仲裁项，可直接核对下方 12 月互补矩阵。</span>
              </div>
            ) : null}

            {candidateStates.length > 0 ? (
              <div className="itei-adv-suggestion-group">
                <div className="itei-adv-suggestion-group-head">
                  <span>专名异写合并建议</span>
                  <span className="itei-adv-muted-note">
                    全部采纳仅处理无冲突且未拒绝项，已拒绝项目不会被重新合并
                  </span>
                </div>
                <ul className="itei-adv-suggestion-list">
                  {candidateStates.map(
                    ({
                      candidate,
                      isApplied,
                      isRejected,
                      isBlockedByCompeting,
                      isBlockedByCannotLink,
                      conflictReasons,
                      hasHardConflict,
                      canAdopt,
                    }) => {
                      const targetCat = ITEI_CATEGORY_MAP[candidate.recommendedCategoryId];
                      return (
                        <li
                          key={candidate.candidateId}
                          className={`itei-adv-suggestion-row ${hasHardConflict ? 'is-conflict' : ''} ${isApplied ? 'is-applied' : ''} ${isRejected ? 'is-rejected' : ''}`.trim()}
                        >
                          <div className="itei-adv-suggestion-main">
                            <div className="itei-adv-suggestion-head">
                              <span className="itei-adv-tag">专名候选</span>
                              {hasHardConflict ? (
                                <span className="itei-adv-tag is-warning">
                                  <IconAlertTriangle size={12} stroke={2} aria-hidden="true" />
                                  <span>冲突禁合并</span>
                                </span>
                              ) : null}
                              {candidate.isAmbiguousCompetingAnchor ? (
                                <span className="itei-adv-tag is-warning">互斥锚点</span>
                              ) : null}
                              {isBlockedByCompeting ? (
                                <span className="itei-adv-tag is-warning">与已采纳项互斥</span>
                              ) : null}
                              {!isApplied && isBlockedByCannotLink ? (
                                <span className="itei-adv-tag is-warning">拆散禁重并</span>
                              ) : null}
                              {isApplied ? (
                                <span className="itei-adv-tag is-success">已采纳</span>
                              ) : isRejected ? (
                                <span className="itei-adv-tag is-muted">已拒绝</span>
                              ) : null}
                              <span className="itei-adv-suggestion-diff">
                                <span className="itei-adv-diff-before">
                                  {candidate.leftLabel} ＋ {candidate.rightLabel}
                                </span>
                                <IconArrowRight size={13} stroke={2} aria-hidden="true" />
                                <strong className="itei-adv-diff-after">
                                  {candidate.recommendedCanonicalName}
                                  {candidate.recommendedShortCode
                                    ? `（${candidate.recommendedShortCode}）`
                                    : ''}
                                </strong>
                                <span className="itei-adv-diff-cat">{targetCat?.fullLabel}</span>
                              </span>
                            </div>

                            <p className="itei-adv-suggestion-desc">{candidate.rationale}</p>

                            {hasHardConflict ? (
                              <div className="itei-adv-conflict-box" role="note">
                                <IconAlertCircle size={14} stroke={2} aria-hidden="true" />
                                <span>
                                  禁止自动合并原因：{conflictReasons.join('；')}
                                </span>
                              </div>
                            ) : candidate.isAmbiguousCompetingAnchor &&
                              candidate.conflictReasons.length > 0 ? (
                              <div className="itei-adv-conflict-box" role="note">
                                <IconAlertTriangle size={14} stroke={2} aria-hidden="true" />
                                <span>
                                  互斥锚点提示：{candidate.conflictReasons.join('；')}
                                </span>
                              </div>
                            ) : null}

                            {candidate.evidenceQuotes.length > 0 ? (
                              <div className="itei-adv-evidence-list">
                                {candidate.evidenceQuotes.map((q, idx) => (
                                  <span key={idx} className="itei-adv-evidence-item">
                                    {q}
                                  </span>
                                ))}
                              </div>
                            ) : null}
                          </div>

                          <div className="itei-adv-suggestion-actions">
                            {isApplied ? (
                              <button
                                type="button"
                                className="itei-adv-btn itei-adv-btn-sm"
                                onClick={() => onUnapplyCandidate(candidate.candidateId)}
                              >
                                撤回合并
                              </button>
                            ) : isRejected ? (
                              <button
                                type="button"
                                className="itei-adv-btn itei-adv-btn-sm"
                                disabled={
                                  hasHardConflict || isBlockedByCompeting || isBlockedByCannotLink
                                }
                                title={
                                  hasHardConflict
                                    ? '存在硬冲突原因，禁止合并'
                                    : isBlockedByCannotLink
                                      ? '包含已拆散禁止自动合并的条目，请手工勾选合并'
                                      : isBlockedByCompeting
                                        ? '与已采纳的互斥候选冲突，请先撤回已采纳项'
                                        : '重新采纳该候选'
                                }
                                onClick={() => onAdoptCandidate(candidate.candidateId)}
                              >
                                采纳
                              </button>
                            ) : (
                              <>
                                <button
                                  type="button"
                                  className="itei-adv-btn itei-adv-btn-sm itei-adv-btn-primary"
                                  disabled={!canAdopt}
                                  title={
                                    hasHardConflict
                                      ? '存在硬冲突原因，禁止合并'
                                      : isBlockedByCannotLink
                                        ? '包含已拆散禁止自动合并的条目，请手工勾选合并'
                                        : isBlockedByCompeting
                                          ? '与已采纳的互斥候选冲突，请先撤回已采纳项'
                                          : candidate.isAmbiguousCompetingAnchor
                                            ? '存在互斥年份锚点，请核对后单选其中一项；采纳后互斥项将锁定'
                                            : '采纳该合并建议'
                                  }
                                  onClick={() => onAdoptCandidate(candidate.candidateId)}
                                >
                                  采纳
                                </button>
                                <button
                                  type="button"
                                  className="itei-adv-btn itei-adv-btn-sm"
                                  onClick={() => onRejectCandidate(candidate.candidateId)}
                                >
                                  拒绝
                                </button>
                              </>
                            )}
                          </div>
                        </li>
                      );
                    },
                  )}
                </ul>
              </div>
            ) : null}

            {effectiveArbitrations.length > 0 ? (
              <div className="itei-adv-suggestion-group">
                <div className="itei-adv-suggestion-group-head">
                  <span>工时口径与残片仲裁</span>
                  <span className="itei-adv-muted-note">
                    人工改归口独立于推荐口径，切换选项后立即按整数工时重算并校验五层守恒
                  </span>
                </div>
                <ul className="itei-adv-suggestion-list">
                  {effectiveArbitrations.map((arb) => {
                    const relatedEntity = arb.projectId
                      ? partitionState.entitiesById[arb.projectId]
                      : undefined;
                    const isCategoryLocked =
                      arb.kind === 'CATEGORY_DRIFT' && Boolean(relatedEntity?.manualCategoryLocked);

                    return (
                      <li key={arb.id} className="itei-adv-suggestion-row">
                        <div className="itei-adv-suggestion-main">
                          <div className="itei-adv-suggestion-head">
                            <span className="itei-adv-tag is-info">
                              {getArbitrationKindLabel(arb.kind)}
                            </span>
                            {arb.month ? (
                              <span className="itei-adv-tag is-muted">{arb.month}月</span>
                            ) : null}
                            {isCategoryLocked ? (
                              <span className="itei-adv-tag is-warning">已按人工归口锁定</span>
                            ) : null}
                            <strong className="itei-adv-arb-title">{arb.title}</strong>
                          </div>
                          <p className="itei-adv-suggestion-desc">{arb.summary}</p>
                          {arb.evidenceQuotes.length > 0 ? (
                            <div className="itei-adv-evidence-list">
                              {arb.evidenceQuotes.map((q, idx) => (
                                <span key={idx} className="itei-adv-evidence-item">
                                  {q}
                                </span>
                              ))}
                            </div>
                          ) : null}
                          <div
                            className="itei-adv-arb-options"
                            role="radiogroup"
                            aria-label={arb.title}
                          >
                            {arb.options.map((opt) => {
                              const isSelected = arb.selectedOptionId === opt.optionId;
                              const isRecommended = arb.recommendedOptionId === opt.optionId;
                              return (
                                <button
                                  key={opt.optionId}
                                  type="button"
                                  role="radio"
                                  aria-checked={isSelected}
                                  className={`itei-adv-arb-opt-btn ${isSelected ? 'is-selected' : ''}`.trim()}
                                  onClick={() => onSelectArbitrationOption(arb.id, opt.optionId)}
                                >
                                  <span className="itei-adv-arb-opt-label">
                                    {isSelected ? (
                                      <IconCheck size={13} stroke={2.4} aria-hidden="true" />
                                    ) : null}
                                    <span>{opt.label}</span>
                                    {isRecommended ? (
                                      <span className="itei-adv-opt-rec">推荐</span>
                                    ) : null}
                                  </span>
                                  <span className="itei-adv-arb-opt-desc">{opt.description}</span>
                                </button>
                              );
                            })}
                          </div>
                        </div>
                      </li>
                    );
                  })}
                </ul>
              </div>
            ) : null}
          </div>
        ) : null}
      </section>

      {/* 工具栏：搜索、八类筛选与跨筛选选中计数 */}
      <div className="itei-adv-toolbar" role="search" aria-label="项目矩阵筛选">
        <div className="itei-adv-filter-field">
          <label htmlFor={searchInputId} className="itei-adv-filter-label">
            搜索项目
          </label>
          <div className="itei-adv-search-wrap">
            <IconSearch size={14} stroke={2} aria-hidden="true" />
            <input
              id={searchInputId}
              type="search"
              className="itei-adv-search-input"
              aria-label="搜索项目名称、简称或别名"
              placeholder="输入项目名、简称或别名"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
            />
          </div>
        </div>

        <div className="itei-adv-filter-field">
          <label htmlFor={categoryFilterId} className="itei-adv-filter-label">
            归口分类
          </label>
          <select
            id={categoryFilterId}
            className="itei-adv-select"
            aria-label="按八类归口筛选"
            value={categoryFilter === 'all' ? 'all' : String(categoryFilter)}
            onChange={(e) => {
              const val = e.target.value;
              setCategoryFilter(val === 'all' ? 'all' : (Number(val) as ITEICategoryId));
            }}
          >
            <option value="all">全部八类（{entityRows.length} 项）</option>
            {ITEI_CATEGORIES.map((cat) => (
              <option key={cat.id} value={String(cat.id)}>
                {cat.fullLabel}
              </option>
            ))}
          </select>
        </div>

        <div className="itei-adv-toolbar-right">
          <span className="itei-adv-toolbar-stat" role="status">
            当前显示 {filteredRows.length} / {entityRows.length} 项
          </span>
          {selectedRecords.length > 0 ? (
            <span className="itei-adv-selection-badge" role="status">
              已选 {selectedRecords.length} 项
              {mergePreview ? `（共 ${safeFormatDays(mergePreview.totalCentiDays)} 天）` : ''}
            </span>
          ) : null}
          {selectedRecords.length > 0 ? (
            <button
              type="button"
              className="itei-adv-btn itei-adv-btn-sm"
              onClick={() => setSelectedEntityIds([])}
            >
              清空选择
            </button>
          ) : null}
        </div>
      </div>

      {/* 跨筛选保留的选中项范围摘要（即使搜索隐藏部分已选项也完整可见） */}
      {selectedRecords.length > 0 && selectedRecords.length < 2 ? (
        <div className="itei-adv-selection-strip" role="status">
          <span>
            已勾选 1 项：<strong>{selectedRecords[0].entity.canonicalName}</strong>
            （再勾选至少 1 项即可预览并执行合并）
          </span>
        </div>
      ) : null}

      {/* 多选合并预览条（>= 2 项时内联展开） */}
      {selectedRecords.length >= 2 && mergePreview ? (
        <section className="itei-adv-merge-preview" aria-label="多选合并预览">
          <div className="itei-adv-merge-preview-head">
            <div className="itei-adv-merge-title">
              <IconGitMerge size={16} stroke={2} aria-hidden="true" />
              <span>已选中 {selectedRecords.length} 项合并预览（完整范围）</span>
            </div>
            <span className="itei-adv-merge-total">
              合并后总工时：<strong>{safeFormatDays(mergePreview.totalCentiDays)} 天</strong>
            </span>
          </div>

          <div className="itei-adv-merge-scope-list">
            {selectedRecords.map(({ entity, totalCentiDays }) => (
              <span key={entity.entityId} className="itei-adv-scope-chip">
                <span>
                  {entity.canonicalName}（{ITEI_CATEGORY_MAP[entity.categoryId]?.name} ·{' '}
                  {safeFormatDays(totalCentiDays)}天）
                </span>
                <button
                  type="button"
                  className="itei-adv-scope-chip-remove"
                  aria-label={`从合并范围移除 ${entity.canonicalName}`}
                  onClick={() => handleToggleSelect(entity.entityId)}
                >
                  <IconX size={12} stroke={2} aria-hidden="true" />
                </button>
              </span>
            ))}
          </div>

          <div className="itei-adv-merge-meta">
            <span>
              月份重叠：
              <strong>
                {mergePreview.overlappingMonths.length > 0
                  ? mergePreview.overlappingMonths.map((m) => `${m}月`).join('、')
                  : '无重叠（时间互补）'}
              </strong>
            </span>
            {mergePreview.allCategoryIds.length > 1 ? (
              <span className="itei-adv-tag is-info">
                跨类合并（仅移动条目分摊，非项目调整保留原类）
              </span>
            ) : null}
            {mergePreview.hasCannotLink ? (
              <span className="itei-adv-tag is-warning">
                含曾拆散或拒绝组合，确认合并将解除该限制
              </span>
            ) : null}
            {mergePreview.identityConflictReasons.length > 0 ? (
              <span className="itei-adv-tag is-warning">
                身份差异提示：{mergePreview.identityConflictReasons.join('；')}
              </span>
            ) : null}
          </div>

          <div className="itei-adv-merge-form">
            <div className="itei-adv-form-field">
              <label htmlFor={mergeNameInputId} className="itei-adv-filter-label">
                目标规范名
              </label>
              <input
                id={mergeNameInputId}
                type="text"
                className="itei-adv-input"
                value={mergeTargetName}
                onChange={(e) => setMergeTargetName(e.target.value)}
              />
            </div>

            <div className="itei-adv-form-field is-compact">
              <label htmlFor={mergeCodeInputId} className="itei-adv-filter-label">
                简称（可选）
              </label>
              <input
                id={mergeCodeInputId}
                type="text"
                className="itei-adv-input"
                value={mergeTargetShortCode}
                onChange={(e) => setMergeTargetShortCode(e.target.value)}
              />
            </div>

            <div className="itei-adv-form-field">
              <label htmlFor={mergeCatSelectId} className="itei-adv-filter-label">
                目标归口（八类）
              </label>
              <select
                id={mergeCatSelectId}
                className="itei-adv-select"
                value={String(mergeTargetCategoryId)}
                onChange={(e) => setMergeTargetCategoryId(Number(e.target.value) as ITEICategoryId)}
              >
                {ITEI_CATEGORIES.map((cat) => (
                  <option key={cat.id} value={String(cat.id)}>
                    {cat.fullLabel}
                  </option>
                ))}
              </select>
            </div>

            <div className="itei-adv-merge-submit-wrap">
              <button
                type="button"
                className="itei-adv-btn itei-adv-btn-primary"
                onClick={handleConfirmMerge}
              >
                <IconGitMerge size={15} stroke={2} aria-hidden="true" />
                <span>合并所选</span>
              </button>
            </div>
          </div>
        </section>
      ) : null}

      {/* 12 月工时互补矩阵 */}
      <div className="itei-adv-matrix-wrap" role="region" aria-label="12个月工时互补矩阵">
        <table className="itei-adv-matrix-table">
          <thead>
            <tr>
              <th scope="col" className="itei-matrix-sticky-col is-header">
                项目规范名 / 简称 / 归口
              </th>
              {DETAIL_MONTHS.map((m) => (
                <th key={m} scope="col" className="itei-matrix-month-col">
                  {m}月
                </th>
              ))}
              <th scope="col" className="itei-matrix-total-col">
                全年合计 / 操作
              </th>
            </tr>
          </thead>
          <tbody>
            {filteredRows.length === 0 ? (
              <tr>
                <td colSpan={14} className="itei-matrix-empty-cell">
                  {entityRows.length === 0
                    ? '暂无可核对的项目条目。'
                    : '无匹配筛选条件的项目。已勾选的项目仍保留在上方选择汇总中。'}
                </td>
              </tr>
            ) : (
              filteredRows.map(({ entity, project, totalCentiDays }, rowIdx) => {
                const isSelected = selectedEntityIds.includes(entity.entityId);
                const canUnmerge =
                  entity.memberSpanIds.length > 1 ||
                  entity.origin === 'manual_merge' ||
                  entity.origin === 'candidate_adopted';

                return (
                  <tr
                    key={entity.entityId}
                    className={isSelected ? 'is-row-selected' : undefined}
                  >
                    <th scope="row" className="itei-matrix-sticky-col">
                      <div className="itei-matrix-entity-cell">
                        <input
                          type="checkbox"
                          className="itei-matrix-checkbox"
                          checked={isSelected}
                          aria-label={`勾选项目：${entity.canonicalName}`}
                          onChange={() => handleToggleSelect(entity.entityId)}
                        />
                        <div className="itei-matrix-entity-body">
                          <MatrixNameEditor
                            entityId={entity.entityId}
                            canonicalName={entity.canonicalName}
                            shortCode={entity.shortCode}
                            onCommit={onRenameEntity}
                          />
                          <div className="itei-matrix-cat-row">
                            <select
                              className="itei-matrix-cat-select"
                              aria-label={`项目归口：${entity.canonicalName}`}
                              value={String(entity.categoryId)}
                              onChange={(e) =>
                                onChangeEntityCategory(
                                  entity.entityId,
                                  Number(e.target.value) as ITEICategoryId,
                                )
                              }
                            >
                              {ITEI_CATEGORIES.map((cat) => (
                                <option key={cat.id} value={String(cat.id)}>
                                  {cat.fullLabel}
                                </option>
                              ))}
                            </select>
                            {entity.manualCategoryLocked ? (
                              <span className="itei-adv-tag is-info">人工归口</span>
                            ) : null}
                            {entity.observedCategories.length > 1 ? (
                              <span className="itei-adv-tag is-warning">跨类</span>
                            ) : null}
                          </div>
                        </div>
                      </div>
                    </th>

                    {DETAIL_MONTHS.map((m, monthIdx) => {
                      const cell = project?.monthlyMatrix?.[m];
                      const spanCount = cell?.sourceSpanIds?.length ?? 0;
                      const hasRecord = Boolean(cell?.active || spanCount > 0);
                      const cellCenti = cell
                        ? safeResolveCenti(cell.allocatedCentiDays, cell.allocatedDays)
                        : 0;
                      const isZeroWithRecord = hasRecord && cellCenti === 0;
                      const isDrilldownActive =
                        activeDrilldown?.projectId === entity.entityId &&
                        activeDrilldown.month === m;

                      const displayText = !hasRecord
                        ? '—'
                        : isZeroWithRecord
                          ? '0天(有记)'
                          : safeFormatDays(cellCenti);

                      const ariaText = !hasRecord
                        ? `${entity.canonicalName} ${m}月，无记录`
                        : isZeroWithRecord
                          ? `${entity.canonicalName} ${m}月，0天有记录，共 ${spanCount} 条，按回车下钻查看原文`
                          : `${entity.canonicalName} ${m}月，核定 ${safeFormatDays(cellCenti)} 天，共 ${spanCount} 条，按回车下钻查看原文`;

                      const cellKey = `${entity.entityId}::${m}`;
                      const btnClass = [
                        'itei-matrix-month-btn',
                        hasRecord ? 'is-active' : 'is-empty',
                        isZeroWithRecord ? 'is-zero-record' : '',
                        isDrilldownActive ? 'is-drilldown-selected' : '',
                      ]
                        .filter(Boolean)
                        .join(' ');

                      return (
                        <td key={m} className="itei-matrix-month-td">
                          <button
                            ref={(el) => {
                              if (el) {
                                cellButtonRefs.current.set(cellKey, el);
                              } else {
                                cellButtonRefs.current.delete(cellKey);
                              }
                            }}
                            type="button"
                            className={btnClass}
                            aria-label={ariaText}
                            aria-pressed={isDrilldownActive}
                            onClick={() => handleOpenDrilldown(entity.entityId, m)}
                            onKeyDown={(e) => handleCellKeyDown(e, rowIdx, monthIdx)}
                          >
                            {displayText}
                          </button>
                        </td>
                      );
                    })}

                    <td className="itei-matrix-total-td">
                      <div className="itei-matrix-total-wrap">
                        <span className="itei-matrix-total-val">
                          {safeFormatDays(totalCentiDays)} 天
                        </span>
                        <button
                          type="button"
                          className="itei-adv-btn itei-adv-btn-xs"
                          disabled={!canUnmerge}
                          title={
                            canUnmerge
                              ? '按锁定时的原月、原类、源格与条目顺序拆回独立实体'
                              : '当前为单一原始条目，无需拆散'
                          }
                          onClick={() => onUnmergeEntity(entity.entityId)}
                        >
                          <IconArrowsSplit size={12} stroke={2} aria-hidden="true" />
                          <span>一键拆散</span>
                        </button>
                      </div>
                    </td>
                  </tr>
                );
              })
            )}

            {detailData.nonProjectAdjustmentRow ? (
              <tr className="itei-matrix-adj-row">
                <th scope="row" className="itei-matrix-sticky-col is-adj">
                  <div className="itei-matrix-adj-label">
                    <strong>{detailData.nonProjectAdjustmentRow.label}</strong>
                    <span className="itei-adv-muted-note">
                      零散/幽灵核定工时补偿（不虚构项目）
                    </span>
                  </div>
                </th>
                <td colSpan={12} className="itei-matrix-adj-desc">
                  {nonProjectAdjustments.length > 0
                    ? nonProjectAdjustments
                        .map((item) => `${ITEI_CATEGORY_MAP[item.categoryId]?.fullLabel}：${safeFormatDays(item.centiDays)} 天`)
                        .join('；')
                    : '按分类账面核定余额自动闭环'}
                </td>
                <td className="itei-matrix-total-td">
                  <span className="itei-matrix-total-val">
                    {safeFormatDays(detailData.nonProjectAdjustmentRow.totalCentiDays)} 天
                  </span>
                </td>
              </tr>
            ) : null}
          </tbody>
        </table>
      </div>

      {/* 非项目调整工时汇总条 */}
      {totalNonProjectAdjCenti > 0 ? (
        <div className="itei-adv-adj-strip" role="note">
          <IconInfoCircle size={15} stroke={1.9} aria-hidden="true" />
          <span>
            非项目调整工时合计：<strong>{safeFormatDays(totalNonProjectAdjCenti)} 天</strong>（
            {nonProjectAdjustments
              .map((a) => `${a.categoryName} ${safeFormatDays(a.centiDays)} 天`)
              .join('、')}
            ），跨类合并项目时调整值始终保留在原分类。
          </span>
        </div>
      ) : null}

      {/* 表底固定下钻面板（零弹窗） */}
      <section
        ref={drilldownRef}
        className="itei-adv-drilldown"
        aria-label="单元格来源下钻详情"
      >
        <div className="itei-adv-drilldown-head">
          <div className="itei-adv-panel-title-wrap">
            <IconFileSpreadsheet size={16} stroke={2} aria-hidden="true" />
            <h3 className="itei-adv-panel-title">
              {drilldownInfo
                ? `来源下钻：${drilldownInfo.entity.canonicalName}（${drilldownInfo.month}月）`
                : '来源下钻面板'}
            </h3>
            {drilldownInfo ? (
              <span className="itei-adv-count-pill">
                共 {drilldownInfo.spans.length} 条记录 · 本格核定{' '}
                {safeFormatDays(drilldownInfo.cellAllocatedCenti)} 天
              </span>
            ) : null}
          </div>
          {drilldownInfo ? (
            <button
              type="button"
              className="itei-adv-btn itei-adv-btn-sm"
              onClick={() => setActiveDrilldown(null)}
            >
              <IconX size={13} stroke={2} aria-hidden="true" />
              <span>收起详情</span>
            </button>
          ) : null}
        </div>

        {!drilldownInfo ? (
          <p className="itei-adv-drilldown-empty">
            点击上方矩阵任意月份单元格（支持方向键移动并按 Enter 打开），即可在此处就地查看命中条目的文件名、工作表、单元格坐标、原话引述与核定分摊工时。
          </p>
        ) : drilldownInfo.spans.length === 0 ? (
          <p className="itei-adv-drilldown-empty">
            {drilldownInfo.entity.canonicalName} 在 {drilldownInfo.month} 月无原始工作记录。
            {drilldownInfo.catAdjCenti > 0
              ? ` 当前所属分类另含非项目调整工时 ${safeFormatDays(drilldownInfo.catAdjCenti)} 天。`
              : ''}
          </p>
        ) : (
          <div className="itei-adv-drilldown-table-wrap">
            <table className="itei-adv-drilldown-table">
              <thead>
                <tr>
                  <th scope="col">文件名</th>
                  <th scope="col">工作表</th>
                  <th scope="col">坐标</th>
                  <th scope="col">原话引述</th>
                  <th scope="col">原分类</th>
                  <th scope="col">分摊工时</th>
                </tr>
              </thead>
              <tbody>
                {drilldownInfo.spans.map(({ spanId, record, allocatedCentiDays }) => {
                  const origCat = record ? ITEI_CATEGORY_MAP[record.originalCategoryId] : undefined;
                  const quoteText = record
                    ? record.rawText || record.cleanedText || '（原格无正文）'
                    : '原表记录不可用';
                  return (
                    <tr key={spanId}>
                      <td>{record?.filename ?? '原表不可用'}</td>
                      <td>{record?.sheetName ?? '—'}</td>
                      <td className="itei-adv-mono">
                        {record
                          ? record.cColCellRef
                            ? `${record.cellRef}（小计 ${record.cColCellRef}）`
                            : record.cellRef
                          : spanId}
                      </td>
                      <td className="itei-adv-quote-cell">
                        <span>{quoteText}</span>
                        {record?.isTruncatedFragment ? (
                          <span className="itei-adv-tag is-warning">残片标记</span>
                        ) : null}
                      </td>
                      <td>{origCat?.name ?? '—'}</td>
                      <td className="itei-adv-mono">
                        {safeFormatDays(allocatedCentiDays)} 天
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
            {drilldownInfo.catAdjCenti > 0 ? (
              <div className="itei-adv-drilldown-adj-note">
                所属分类「{ITEI_CATEGORY_MAP[drilldownInfo.entity.categoryId]?.fullLabel}」非项目调整工时汇总：
                <strong>{safeFormatDays(drilldownInfo.catAdjCenti)} 天</strong>
              </div>
            ) : null}
          </div>
        )}
      </section>

      {/* 底部推进条 */}
      <footer className="itei-adv-matrix-footer">
        <div className="itei-adv-footer-stats">
          <span>共 {entityRows.length} 个项目实体</span>
          <span>·</span>
          <span>已传 {ledger.coveredMonths.length} 个月</span>
          <span>·</span>
          <span>
            年度核定合计：<strong>{safeFormatDays(detailData.totalAnnualCentiDays)} 天</strong>
          </span>
          {!detectedConservationError ? (
            <span className="itei-adv-tag is-success">
              <IconCheck size={12} stroke={2.4} aria-hidden="true" />
              <span>五层工时已守恒</span>
            </span>
          ) : null}
        </div>
        <button
          type="button"
          className="itei-adv-btn itei-adv-btn-primary"
          disabled={Boolean(detectedConservationError)}
          title={
            detectedConservationError
              ? '请先修复工时守恒异常后再生成 Word 初稿'
              : '完成合拆核对，进入③ Word 定稿'
          }
          onClick={onProceedToWord}
        >
          <span>生成 Word 初稿</span>
          <IconArrowRight size={16} stroke={2} aria-hidden="true" />
        </button>
      </footer>
    </div>
  );
}
