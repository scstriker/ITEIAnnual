import {
  ITEI_CATEGORIES,
  type CanonicalAnnualLedger,
  type CentiDays,
  type DisambiguationResult,
  type EntityPartitionState,
  type FinalizedDocument,
  type IngestionBundle,
  type MonthlyFileInput,
  type MonthlyReportParsed,
  type OrphanedDraftReference,
  type PersistedSegmentOverrideRecord,
  type QuickPresetSelections,
  type SourceMonthManifestEntry,
  type SourceSpanId,
  type SummaryYear,
  type UserMetaSupplement,
  type YearKey,
} from '../core/contract';
import type {
  LoadedYearPartitionV2,
  PersistedSegmentOverride,
  PersistedSourceMonthRecord,
} from '../core/accountStore';
import { computeFileBufferHash } from '../core/ingest';
import {
  createAtomicEntityPartition,
  reconcileLedgerCoreFromPartition,
} from '../core/entityPartition';
import { recomputeWorkbenchFromPartition } from '../core/pipeline';
import { computeSpanSignature, reconcileFlagshipSelections } from '../core/synthesize';
import { centiDaysToDays, resolveCentiDaysFromNumberOrCenti, toCentiDays } from '../core/workdays';
import type {
  QuickCategoryReconcileSummary,
  QuickFlagshipCandidate,
} from '../ui/quick/QuickModeWizardModal';

export const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
export const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
export const ZIP_MIME = 'application/zip';

export function ensureErrorText(msg: string): string {
  const trimmed = msg.trim();
  if (!trimmed) return '错误：操作失败，请重试。';
  return trimmed.startsWith('错误：') ? trimmed : `错误：${trimmed}`;
}

export function triggerBrowserDownload(bytes: Uint8Array, filename: string, mimeType: string): void {
  const safeBytes = new Uint8Array(bytes.byteLength);
  safeBytes.set(bytes);
  const blob = new Blob([safeBytes], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = filename;
  link.rel = 'noopener';
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  window.setTimeout(() => {
    URL.revokeObjectURL(url);
  }, 1500);
}

export function getBookTotalCentiDays(bundle: IngestionBundle | null | undefined): CentiDays {
  if (!bundle) return 0;
  let total = 0;
  for (const report of bundle.reports) {
    if (report.isMonthUnassigned || report.month < 1 || report.month > 12) continue;
    for (const def of ITEI_CATEGORIES) {
      const centi = report.categoryActualCentiDays?.[def.id];
      total +=
        typeof centi === 'number'
          ? centi
          : toCentiDays(report.categoryActualDays[def.id] ?? 0);
    }
  }
  return total;
}

export function buildManifestEntriesByMonth(
  bundle: IngestionBundle | null | undefined,
  persistedSources?: Partial<Record<number, PersistedSourceMonthRecord>> | null,
): Partial<Record<number, SourceMonthManifestEntry>> {
  const result: Partial<Record<number, SourceMonthManifestEntry>> = {};
  if (bundle) {
    for (const report of bundle.reports) {
      if (report.isMonthUnassigned || report.month < 1 || report.month > 12) continue;
      result[report.month] = {
        month: report.month,
        filename: report.filename,
        fileHash: report.fileHash ?? persistedSources?.[report.month]?.fileHash ?? '',
        sheetName: report.sheetName,
        confirmedMonth: report.month,
        monthSource: report.monthSource ?? 'sheet_period',
        sourceEmployeeName: report.employeeName,
        sourceDepartment: report.department,
        sourceYear: report.yearHint,
        yearSource: report.yearSource,
        rawPeriodText: report.periodText,
        inferredSheetMonth: report.inferredSheetMonth,
        inferredFilenameMonth: report.inferredFilenameMonth,
        slotDiscrepancyNote: report.slotDiscrepancyNote,
        rawCellsByRef: report.rawCellsByRef,
      };
    }
  }
  if (persistedSources) {
    for (const [mStr, rec] of Object.entries(persistedSources)) {
      const m = Number(mStr);
      if (!rec || result[m] || m < 1 || m > 12) continue;
      result[m] = {
        month: m,
        filename: rec.filename,
        fileHash: rec.fileHash,
        sheetName: rec.sheetName,
        confirmedMonth: rec.confirmedMonth,
        monthSource: rec.monthSource,
        sourceEmployeeName: rec.sourceEmployeeName,
        sourceYear: rec.sourceYear,
        yearSource: rec.yearSource,
      };
    }
  }
  return result;
}

export function buildCategoryReconcileSummaries(
  ledger: CanonicalAnnualLedger | null | undefined,
): QuickCategoryReconcileSummary[] {
  if (!ledger) return [];
  return ITEI_CATEGORIES.map((def) => {
    const cat = ledger.categories[def.id];
    const reportedCenti =
      resolveCentiDaysFromNumberOrCenti(cat?.reportedCentiDaysSum, cat?.reportedDaysSum) ?? 0;
    const reconciledCenti =
      resolveCentiDaysFromNumberOrCenti(cat?.reconciledCentiDays, cat?.reconciledDays) ?? 0;
    const itemizedCenti =
      cat?.itemizedCentiDaysSum !== undefined
        ? cat.itemizedCentiDaysSum
        : null;
    return {
      categoryId: def.id,
      categoryName: def.name,
      fullLabel: def.fullLabel,
      reportedCentiDays: reportedCenti,
      itemizedCentiDays: itemizedCenti,
      deltaCentiDays: reconciledCenti - reportedCenti,
      reconciledCentiDays: reconciledCenti,
    };
  });
}

export function buildFlagshipCandidates(
  ledger: CanonicalAnnualLedger | null | undefined,
  maxCount = 8,
): QuickFlagshipCandidate[] {
  if (!ledger) return [];
  return [...ledger.projects]
    .filter((p) => (p.totalCentiDays ?? toCentiDays(p.totalDays)) > 0)
    .sort((a, b) => {
      const ca = resolveCentiDaysFromNumberOrCenti(a.totalCentiDays, a.totalDays) ?? 0;
      const cb = resolveCentiDaysFromNumberOrCenti(b.totalCentiDays, b.totalDays) ?? 0;
      if (cb !== ca) return cb - ca;
      return b.activeMonths.length - a.activeMonths.length;
    })
    .slice(0, maxCount)
    .map((p) => {
      const catDef = ITEI_CATEGORIES[p.categoryId - 1];
      return {
        projectId: p.projectId,
        canonicalName: p.canonicalName,
        shortCode: p.shortCode,
        categoryId: p.categoryId,
        categoryName: catDef?.name,
        reconciledCentiDays: resolveCentiDaysFromNumberOrCenti(p.totalCentiDays, p.totalDays) ?? 0,
        activeMonths: [...p.activeMonths],
        phaseSummary: `${p.startPhase} → ${p.currentPhase}`,
        highlightSummary: p.finalMilestoneSummary || undefined,
      };
    });
}

export function buildAllocatedCentiDaysBySpanId(
  ledger: CanonicalAnnualLedger | null | undefined,
): Record<SourceSpanId, CentiDays> {
  // B1: 严格复用 reconcile.ts 输出的真实整数分摊（Hamilton/分项标记），绝不退化为等权平分
  if (!ledger?.allocatedCentiDaysBySpanId) return {};
  return { ...ledger.allocatedCentiDaysBySpanId };
}

export function computeNextFlagshipSelectionState(params: {
  selectedIds: ReadonlyArray<string>;
  previousProjects: CanonicalAnnualLedger['projects'];
  nextPartition: EntityPartitionState;
  bundle: IngestionBundle;
  disambiguation: DisambiguationResult;
  meta: UserMetaSupplement;
  selectedOptions: Record<string, string>;
}): { validProjectIds: string[]; warningMessages: string[] } {
  if (params.selectedIds.length === 0) {
    return { validProjectIds: [], warningMessages: [] };
  }
  const previousSigById: Record<string, string> = {};
  const previousNameById: Record<string, string> = {};
  for (const proj of params.previousProjects) {
    const actualSpans = proj.allSourceSpanIds.filter((sid) => !sid.includes('#plan.'));
    previousSigById[proj.projectId] = computeSpanSignature(actualSpans);
    previousNameById[proj.projectId] = proj.canonicalName;
  }
  const nextCore = reconcileLedgerCoreFromPartition({
    bundle: params.bundle,
    partition: params.nextPartition,
    arbitrations: params.disambiguation.arbitrations,
    meta: params.meta,
    selectedOptions: params.selectedOptions,
  });
  const rec = reconcileFlagshipSelections(
    params.selectedIds,
    previousSigById,
    nextCore.projects,
  );
  return {
    validProjectIds: rec.validProjectIds,
    warningMessages: rec.invalidatedProjectIds.map(
      (id) => `标志性成果候选已变更，原选项目“${previousNameById[id] || id}”已失效并自动移除。`,
    ),
  };
}

export function getHighConfidenceQuickCandidateIds(
  disambiguation: DisambiguationResult | null | undefined,
  rejectedCandidateIds?: ReadonlyArray<string>,
): string[] {
  const candidates = disambiguation?.mergeCandidates ?? [];
  const rejectedSet = new Set(rejectedCandidateIds ?? []);
  const chosen: string[] = [];
  const blockedIds = new Set<string>();
  for (const cand of candidates) {
    if (
      !cand.highConfidencePrecheck ||
      cand.isAmbiguousCompetingAnchor ||
      cand.conflictReasons.length > 0 ||
      rejectedSet.has(cand.candidateId) ||
      blockedIds.has(cand.candidateId)
    ) {
      continue;
    }
    chosen.push(cand.candidateId);
    for (const compId of cand.competingCandidateIds) {
      blockedIds.add(compId);
    }
  }
  return chosen;
}

export function buildPersistedSourcesByMonth(
  reports: ReadonlyArray<MonthlyReportParsed>,
  fileInputsByHash: ReadonlyMap<string, MonthlyFileInput>,
): Partial<Record<number, PersistedSourceMonthRecord>> {
  const out: Partial<Record<number, PersistedSourceMonthRecord>> = {};
  for (const report of reports) {
    if (report.isMonthUnassigned || report.month < 1 || report.month > 12) continue;
    const hash = report.fileHash ?? '';
    const input = hash ? fileInputsByHash.get(hash) : undefined;
    const rawBuf = input?.buffer;
    const bytes = rawBuf
      ? rawBuf instanceof Uint8Array
        ? new Uint8Array(rawBuf)
        : new Uint8Array(rawBuf)
      : new Uint8Array(0);
    if (bytes.byteLength === 0) continue;
    out[report.month] = {
      month: report.month,
      filename: report.filename,
      buffer: bytes,
      fileHash: hash || computeFileBufferHash(bytes),
      sheetName: report.sheetName,
      confirmedMonth: report.month,
      monthSource: report.monthSource ?? 'sheet_period',
      sourceEmployeeName: report.employeeName,
      sourceYear: report.yearHint,
      yearSource: report.yearSource,
      targetMonth: input?.targetMonth,
      lastModified: input?.lastModified,
    };
  }
  return out;
}

export function buildSafeExportFilenames(finalized: FinalizedDocument): {
  docx: string;
  pptx: string;
  zip: string;
} {
  const emp = (finalized.employeeName || '员工').replace(/[\\/:*?"<>|]/g, '_').trim() || '员工';
  const yr = finalized.coverYear;
  return {
    docx: `仪综所${yr}年度考核表_${emp}.docx`,
    pptx: `${yr}年度工作总结述职报告_${emp}.pptx`,
    zip: `仪综所${yr}年度考核与述职材料_${emp}.zip`,
  };
}

export function resolveEffectiveMeta(
  _bundle: IngestionBundle,
  partitionMeta: UserMetaSupplement | undefined,
  year: SummaryYear,
  jobTitleOverride?: string,
): UserMetaSupplement {
  const baseName = partitionMeta?.employeeName?.trim() ?? '';
  const baseDept = partitionMeta?.department?.trim() ?? '';
  const baseTitle = jobTitleOverride?.trim() ?? partitionMeta?.jobTitle?.trim() ?? '';
  return {
    ...(partitionMeta ?? {}),
    year,
    employeeName: baseName,
    department: baseDept,
    jobTitle: baseTitle,
  };
}

function normalizeOverridesForSynthesis(
  overrides: Record<string, PersistedSegmentOverride> | undefined,
): Record<string, PersistedSegmentOverrideRecord> | undefined {
  if (!overrides) return undefined;
  const out: Record<string, PersistedSegmentOverrideRecord> = {};
  for (const [k, v] of Object.entries(overrides)) {
    if (!v) continue;
    out[k] = {
      storageKey: v.storageKey ?? k,
      accountScope: v.accountScope ?? 'local-offline',
      yearKey: v.yearKey ?? 'year:2026',
      sessionEpoch: v.sessionEpoch ?? 1,
      role: v.role ?? 'project',
      categoryId: v.categoryId,
      spanSignature: v.spanSignature ?? '',
      anchorSpanIds: v.anchorSpanIds ?? [],
      originalProjectName: v.originalProjectName ?? v.canonicalName ?? '',
      months: v.months ?? [],
      customText: v.customText ?? '',
      updatedAtRevision: v.updatedAtRevision ?? 0,
    };
  }
  return out;
}

export function computePartitionWorkbenchBundle(params: {
  accountScope: string;
  yearKey: YearKey;
  year: SummaryYear;
  sessionEpoch: number;
  bundle: IngestionBundle;
  disambiguation?: DisambiguationResult | null;
  entityPartition?: EntityPartitionState | null;
  meta: UserMetaSupplement;
  selectedOptions?: Record<string, string>;
  quickSelections?: QuickPresetSelections;
  docFieldOverrides?: Record<string, string | undefined>;
  segmentOverrides?: Record<string, PersistedSegmentOverride>;
  documentRevision?: number;
}): {
  disambiguation: DisambiguationResult;
  entityPartition: EntityPartitionState;
  ledger: CanonicalAnnualLedger;
  orphanedDrafts: OrphanedDraftReference[];
  orphanedBySegmentId: Record<string, OrphanedDraftReference[]>;
  finalizedDocument: FinalizedDocument;
} {
  // T13: 2026 默认直接按原始实际条目 1:1 原子分区（跳过消歧、推荐、仲裁与同名自动归集）
  const disambig: DisambiguationResult = params.disambiguation ?? {
    clusters: [],
    discardedSpanIds: [],
    arbitrations: [],
    mergeCandidates: [],
  };
  const partition = params.entityPartition ?? createAtomicEntityPartition(params.bundle);
  const result = recomputeWorkbenchFromPartition({
    bundle: params.bundle,
    disambiguation: disambig,
    entityPartition: partition,
    meta: params.meta,
    selectedOptions: params.selectedOptions,
    synthesisOptions: {
      accountScope: params.accountScope,
      yearKey: params.yearKey,
      sessionEpoch: params.sessionEpoch,
      quickSelections: params.quickSelections,
      docFieldOverrides: params.docFieldOverrides,
      segmentOverrides: normalizeOverridesForSynthesis(params.segmentOverrides),
      documentRevision: params.documentRevision,
    },
  });
  return {
    disambiguation: disambig,
    entityPartition: result.entityPartition,
    ledger: result.ledger,
    orphanedDrafts: result.orphanedDrafts,
    orphanedBySegmentId: result.orphanedBySegmentId,
    finalizedDocument: result.finalizedDocument,
  };
}

export function extractPersistedFileInputs(
  partition: LoadedYearPartitionV2,
): MonthlyFileInput[] {
  const filesByMonth = partition.sources?.filesByMonth;
  if (!filesByMonth) return [];
  const list: MonthlyFileInput[] = [];
  for (const rec of Object.values(filesByMonth)) {
    if (!rec || !rec.buffer || rec.buffer.byteLength === 0) continue;
    list.push({
      filename: rec.filename,
      buffer: new Uint8Array(rec.buffer),
      targetMonth: rec.targetMonth ?? rec.confirmedMonth,
      lastModified: rec.lastModified,
    });
  }
  return list;
}

export function formatSessionSummaryLine(
  _year: SummaryYear,
  employeeName: string,
  coveredCount: number,
  totalCentiDays: CentiDays,
): string {
  const totalDays = centiDaysToDays(totalCentiDays);
  const emp = employeeName.trim();
  return emp
    ? `${emp} · ${coveredCount} / 12 月 · ${totalDays} 天`
    : `${coveredCount} / 12 月 · ${totalDays} 天`;
}
