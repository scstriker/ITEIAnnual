import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  DEFAULT_NEXT_YEAR_MOTTO,
  type AdvancedPipelineStep,
  type EntityPartitionState,
  type ITEICategoryId,
  type IngestionBundle,
  type IsolatedUploadRecord,
  type LockedTrackMode,
  type MonthlyFileInput,
  type MonthlyReportParsed,
  type NextYearMotto,
  type OrphanedDraftReference,
  type PptDensityOption,
  type QuickPresetSelections,
  type QuickWizardStep,
  type YearKey,
} from './core/contract';
import {
  assembleIngestionBundleFromReports,
  computeFileBufferHash,
  inspectMonthlyUploadBatch,
  isPlaceholderEmployeeName,
  rebindParsedReportMonth,
  type DuplicateUploadRecord,
} from './core/ingest';
import { disambiguateProjects } from './core/disambiguate';
import {
  adoptAllRecommendedCandidates,
  adoptMergeCandidate,
  changeEntityCategory,
  createEntityPartitionFromDisambiguation,
  manualMergeEntities,
  renameEntity,
  revertAdoptedCandidate,
  selectPartitionArbitrationOption,
  unmergeEntityToAtomicSpans,
} from './core/entityPartition';
import { buildSegmentOverrideStorageKey, computeSpanSignature } from './core/synthesize';
import { buildSlideDeckFromDocument } from './core/slideDeckModel';
import { exportFinalizedDocx } from './exporters/docxExporter';
import { exportPptxFromSlideDeck } from './exporters/pptxExporter';
import { exportDeliverableBundleZip } from './exporters/zipExporter';
import {
  createDefaultPptDisplayOptions,
  createDefaultQuickPresetSelections,
  parseYearFromYearKey,
  type PersistedSegmentOverride,
  type PersistedSourceMonthRecord,
} from './core/accountStore';
import { sanitizeSameOriginAuthPath, type CapturedSessionFence } from './state/sessionFence';
import { useAnnualSession } from './state/useAnnualSession';
import {
  DOCX_MIME, PPTX_MIME, ZIP_MIME,
  buildAllocatedCentiDaysBySpanId, buildCategoryReconcileSummaries,
  buildFlagshipCandidates, buildManifestEntriesByMonth,
  buildPersistedSourcesByMonth, buildSafeExportFilenames,
  computeNextFlagshipSelectionState, computePartitionWorkbenchBundle,
  ensureErrorText, extractPersistedFileInputs, formatSessionSummaryLine,
  getBookTotalCentiDays, getHighConfidenceQuickCandidateIds,
  resolveEffectiveMeta, triggerBrowserDownload,
} from './state/workbenchHelpers';
import { AppHeader } from './ui/AppHeader';
import { LandingCalendarUpload, type LandingMonthConflictItem, type LandingUnassignedFile } from './ui/LandingCalendarUpload';
import { QuickModeWizardModal } from './ui/quick/QuickModeWizardModal';
import { QuickResultView } from './ui/quick/QuickResultView';
import { AdvancedPipelineHeader } from './ui/advanced/AdvancedPipelineHeader';
import { ProjectReconcileMatrixView, type ManualMergeRequest } from './ui/advanced/ProjectReconcileMatrixView';
import { WordFinalizeSplitView, type WordCoverEditableField, type WordEditableDocField, type WordExternalGuardAction } from './ui/advanced/WordFinalizeSplitView';
import { PptDeliverableView } from './ui/advanced/PptDeliverableView';

export { sanitizeSameOriginAuthPath };
export interface AppProps { onNavigateToUrl?: (url: string) => void; }
interface ConflictEntry { item: LandingMonthConflictItem; incomingReport: MonthlyReportParsed; incomingInput?: MonthlyFileInput; }
interface UnassignedEntry { item: LandingUnassignedFile; report: MonthlyReportParsed; input?: MonthlyFileInput; }

export function App(props: AppProps = {}): JSX.Element {
  const session = useAnnualSession({ onNavigateToUrl: props.onNavigateToUrl });
  const { activePartition, activeYearKey, selectedYear, accountScope, isHydrated, captureFence } = session;
  const yearState = activePartition.state.state;
  const sessionEpoch = activePartition.state.sessionEpoch;
  const documentRevision = activePartition.state.documentRevision;
  const optionsRevision = activePartition.state.optionsRevision;

  const [pendingState, setPendingState] = useState<{ yearKey: string; reports: MonthlyReportParsed[] }>({ yearKey: activeYearKey, reports: [] });
  const pendingReports = pendingState.yearKey === activeYearKey ? pendingState.reports : [];
  const [unassignedQueue, setUnassignedQueue] = useState<UnassignedEntry[]>([]);
  const [conflictQueue, setConflictQueue] = useState<ConflictEntry[]>([]);
  const [duplicateFiles, setDuplicateFiles] = useState<DuplicateUploadRecord[]>([]);
  const [isolatedFiles, setIsolatedFiles] = useState<IsolatedUploadRecord[]>([]);
  const [uploadError, setUploadError] = useState<string | null>(null);
  const [isReadingUpload, setIsReadingUpload] = useState(false);
  const [isParsingUpload, setIsParsingUpload] = useState(false);
  const [isLocking, setIsLocking] = useState(false);
  const [isFinalizingQuick, setIsFinalizingQuick] = useState(false);
  const [isPptOptionSyncing, setIsPptOptionSyncing] = useState(false);
  const [quickError, setQuickError] = useState<string | null>(null);
  const [collapsedLockedQuick, setCollapsedLockedQuick] = useState(false);
  const [busyExport, setBusyExport] = useState<string | null>(null);
  const [actionError, setActionError] = useState<string | null>(null);
  const [invalidatedFlagshipWarnings, setInvalidatedFlagshipWarnings] = useState<string[]>([]);
  const [quickPendingCandIds, setQuickPendingCandIds] = useState<string[] | null>(null);
  const [hydratedBundle, setHydratedBundle] = useState<IngestionBundle | null>(null);
  const [isHydratingBundle, setIsHydratingBundle] = useState(false);

  const fileInputsByHashRef = useRef<Map<string, MonthlyFileInput>>(new Map());
  const pendingReportsRef = useRef<MonthlyReportParsed[]>([]);
  const activePartitionRef = useRef(activePartition);
  activePartitionRef.current = activePartition;
  const unassignedQueueRef = useRef<UnassignedEntry[]>([]);
  unassignedQueueRef.current = unassignedQueue;
  const conflictQueueRef = useRef<ConflictEntry[]>([]);
  conflictQueueRef.current = conflictQueue;
  const wordGuardRef = useRef<((action: WordExternalGuardAction) => void) | null>(null);
  const workspaceIdentityRef = useRef<string | null>(null);
  const lastSyncedUploadRevRef = useRef<{ identity: string; revision: number } | null>(null);
  const pendingUploadCountRef = useRef(0);
  const uploadSerialRef = useRef<Promise<void>>(Promise.resolve());
  const syncPendingReports = useCallback((next: MonthlyReportParsed[], targetYearKey: string = activeYearKey) => {
    pendingReportsRef.current = next;
    setPendingState({ yearKey: targetYearKey, reports: next });
  }, [activeYearKey]);

  const hydrateFileInputsFromSources = useCallback((filesByMonth?: Partial<Record<number, PersistedSourceMonthRecord>> | null) => {
    if (!filesByMonth) return;
    for (const rec of Object.values(filesByMonth)) {
      if (rec?.fileHash && rec.buffer?.byteLength && !fileInputsByHashRef.current.has(rec.fileHash)) {
        fileInputsByHashRef.current.set(rec.fileHash, {
          filename: rec.filename,
          buffer: new Uint8Array(rec.buffer),
          targetMonth: rec.targetMonth ?? rec.confirmedMonth,
          lastModified: rec.lastModified,
        });
      }
    }
  }, []);

  // B2/B8: 仅在账号/年度/代次真正变化时清空队列与错误，避免水合完成瞬间清掉在途上传队列
  useEffect(() => {
    const identity = `${accountScope ?? ''}|${activeYearKey}|e${sessionEpoch}`;
    const identityChanged = workspaceIdentityRef.current !== identity;
    if (identityChanged) {
      workspaceIdentityRef.current = identity;
      lastSyncedUploadRevRef.current = null;
      const initialReports = yearState.status === 'uploading' ? (activePartition.state.bundle?.reports ?? []) : [];
      syncPendingReports(initialReports, activeYearKey);
      setUnassignedQueue([]); setConflictQueue([]); setDuplicateFiles([]); setIsolatedFiles([]);
      setUploadError(null); setActionError(null); setQuickError(null);
      setCollapsedLockedQuick(false); setInvalidatedFlagshipWarnings([]);
      setQuickPendingCandIds(null); setHydratedBundle(null);
      fileInputsByHashRef.current = new Map();
      hydrateFileInputsFromSources(activePartition.sources?.filesByMonth);
      if (isHydrated && yearState.status === 'uploading') {
        lastSyncedUploadRevRef.current = { identity, revision: activePartition.state.revision };
      }
    } else if (isHydrated) {
      hydrateFileInputsFromSources(activePartition.sources?.filesByMonth);
      if (yearState.status === 'uploading' && pendingUploadCountRef.current === 0 && !lastSyncedUploadRevRef.current) {
        const remoteReports = activePartition.state.bundle?.reports ?? [];
        if (remoteReports.length > 0 || pendingReportsRef.current.length === 0) {
          syncPendingReports(remoteReports, activeYearKey);
        }
        lastSyncedUploadRevRef.current = { identity, revision: activePartition.state.revision };
      }
    }
  }, [accountScope, activeYearKey, sessionEpoch, isHydrated]);

  // P1-3: uploading 态感知远端分区版本更新，同步 pendingReportsRef、fileInputsByHashRef 与待处理队列
  useEffect(() => {
    hydrateFileInputsFromSources(activePartition.sources?.filesByMonth);
    if (!isHydrated || yearState.status !== 'uploading') return;
    const identity = `${accountScope ?? ''}|${activeYearKey}|e${sessionEpoch}`;
    const rev = activePartition.state.revision;
    if (lastSyncedUploadRevRef.current?.identity === identity && lastSyncedUploadRevRef.current.revision === rev) {
      return;
    }
    if (pendingUploadCountRef.current > 0) return;

    const remoteReports = activePartition.state.bundle?.reports ?? [];
    syncPendingReports(remoteReports, activeYearKey);
    const remoteHashes = new Set(remoteReports.map((r) => r.fileHash).filter(Boolean));
    const remoteByMonth = new Map(remoteReports.map((r) => [r.month, r]));
    if (remoteHashes.size > 0) {
      setUnassignedQueue((prev) => {
        const next = prev.filter((u) => !u.report.fileHash || !remoteHashes.has(u.report.fileHash));
        return next.length === prev.length ? prev : next;
      });
    }
    setConflictQueue((prev) => {
      let changed = false;
      const next: ConflictEntry[] = [];
      for (const entry of prev) {
        if (entry.incomingReport.fileHash && remoteHashes.has(entry.incomingReport.fileHash)) {
          changed = true;
          continue;
        }
        const liveRemote = remoteByMonth.get(entry.item.month);
        if (liveRemote && liveRemote.fileHash !== entry.item.existingHash) {
          changed = true;
          next.push({
            ...entry,
            item: {
              ...entry.item,
              existingFilename: liveRemote.filename,
              existingHash: liveRemote.fileHash,
              existingPeriodText: liveRemote.periodText,
            },
          });
        } else {
          next.push(entry);
        }
      }
      return changed ? next : prev;
    });
    lastSyncedUploadRevRef.current = { identity, revision: rev };
  }, [accountScope, activePartition.sources, activePartition.state.bundle, activePartition.state.revision, activeYearKey, hydrateFileInputsFromSources, isHydrated, isParsingUpload, sessionEpoch, syncPendingReports, yearState.status]);

  // B8: 仅依赖稳定 captureFence，绝不因 session 对象引用变化无限重解析；追踪 loading 状态防止永久卡在重建中
  useEffect(() => {
    if (activePartition.state.bundle) {
      setHydratedBundle(activePartition.state.bundle);
      setIsHydratingBundle(false);
      return;
    }
    if (yearState.status === 'uploading' || !activePartition.sources) {
      setHydratedBundle(null);
      setIsHydratingBundle(false);
      return;
    }
    const inputs = extractPersistedFileInputs(activePartition);
    if (inputs.length === 0) {
      setHydratedBundle(null);
      setIsHydratingBundle(false);
      return;
    }
    let cancelled = false;
    setIsHydratingBundle(true);
    const fence = captureFence();
    void inspectMonthlyUploadBatch(inputs, { selectedYear })
      .then((insp) => {
        if (cancelled || !fence.isValid()) return;
        if (insp.acceptedReports.length > 0) {
          try {
            setHydratedBundle(assembleIngestionBundleFromReports(insp.acceptedReports, { targetYear: selectedYear }));
          } catch {
            setHydratedBundle(null);
          }
        } else {
          setHydratedBundle(null);
        }
      })
      .catch(() => {
        if (!cancelled && fence.isValid()) setHydratedBundle(null);
      })
      .finally(() => {
        if (!cancelled) setIsHydratingBundle(false);
      });
    return () => { cancelled = true; };
  }, [activePartition.sources, activePartition.state.bundle, captureFence, selectedYear, yearState.status]);

  const activeBundle = useMemo<IngestionBundle | null>(() => {
    if (yearState.status === 'uploading') {
      const safeReports = pendingReports.filter((r) => !r.yearHint || r.yearHint === selectedYear);
      if (safeReports.length === 0) return null;
      try {
        return assembleIngestionBundleFromReports(safeReports, { targetYear: selectedYear });
      } catch {
        return null;
      }
    }
    return activePartition.state.bundle ?? hydratedBundle;
  }, [activePartition.state.bundle, hydratedBundle, pendingReports, selectedYear, yearState.status]);

  const quickSel: QuickPresetSelections = useMemo(
    () => activePartition.state.quickSelections ?? createDefaultQuickPresetSelections(),
    [activePartition.state.quickSelections],
  );
  const pptOpts = useMemo(
    () => activePartition.state.pptOptions ?? createDefaultPptDisplayOptions(),
    [activePartition.state.pptOptions],
  );

  const effectiveMeta = useMemo(
    () => activeBundle ? resolveEffectiveMeta(activeBundle, activePartition.state.meta, selectedYear, session.lockedTrackMode === 'quick' ? quickSel.jobTitleOverride : undefined) : null,
    [activeBundle, activePartition.state.meta, quickSel.jobTitleOverride, selectedYear, session.lockedTrackMode],
  );

  const workbench = useMemo(() => {
    if (!activeBundle || !effectiveMeta) return null;
    try {
      return computePartitionWorkbenchBundle({
        accountScope: accountScope || 'local-offline', yearKey: activeYearKey, year: selectedYear, sessionEpoch,
        bundle: activeBundle,
        disambiguation: activePartition.state.disambiguation ?? activePartition.state.baseDisambiguation,
        entityPartition: activePartition.state.entityPartition ?? null,
        meta: effectiveMeta, selectedOptions: activePartition.state.selectedOptions,
        quickSelections: session.lockedTrackMode === 'quick' ? quickSel : undefined,
        docFieldOverrides: activePartition.state.docFieldOverrides,
        segmentOverrides: activePartition.state.segmentOverrides,
        documentRevision,
      });
    } catch {
      return null;
    }
  }, [accountScope, activeBundle, activePartition.state, activeYearKey, documentRevision, effectiveMeta, quickSel, selectedYear, session.lockedTrackMode, sessionEpoch]);

  // B7: 快速模式第 3 步首次进入时默认预勾选无歧义高置信项（排除已拒绝项，避免用户取消后返回第 3 步再次自动勾上）
  const activeQuickCandIds = useMemo(() => {
    if (quickPendingCandIds !== null) return quickPendingCandIds;
    if (!workbench) return [];
    const adopted = Object.keys(workbench.entityPartition.appliedCandidateSnapshots);
    return adopted.length > 0
      ? adopted
      : getHighConfidenceQuickCandidateIds(workbench.disambiguation, workbench.entityPartition.rejectedCandidateIds);
  }, [quickPendingCandIds, workbench]);

  const slideDeck = useMemo(() => {
    if (!workbench) return null;
    if (yearState.status !== 'quickResult' && !(yearState.status === 'advancedLocked' && yearState.step === 4)) return null;
    return buildSlideDeckFromDocument(workbench.finalizedDocument, {
      pptDensity: pptOpts.pptDensity,
      nextYearMotto: pptOpts.nextYearMotto ?? DEFAULT_NEXT_YEAR_MOTTO,
      optionsRevision,
    });
  }, [optionsRevision, pptOpts, workbench, yearState]);

  const manifestEntriesByMonth = useMemo(() => buildManifestEntriesByMonth(activeBundle, activePartition.sources?.filesByMonth), [activeBundle, activePartition.sources?.filesByMonth]);
  const allocatedBySpanId = useMemo(() => buildAllocatedCentiDaysBySpanId(workbench?.ledger), [workbench?.ledger]);
  const bookTotalCentiDays = useMemo(() => getBookTotalCentiDays(activeBundle), [activeBundle]);
  const categorySummaries = useMemo(() => buildCategoryReconcileSummaries(workbench?.ledger), [workbench?.ledger]);
  const flagshipCandidates = useMemo(() => buildFlagshipCandidates(workbench?.ledger, 8), [workbench?.ledger]);
  const mergeCandidates = workbench?.disambiguation.mergeCandidates ?? [];

  // B6: 历史快照包含 meta，确保封面修改可完整撤销
  const persistPatch = useCallback(
    (patch: Parameters<typeof session.scheduleDebouncedStateSave>[0], opts?: { bumpDocumentRevision?: boolean; bumpOptionsRevision?: boolean; recordHistory?: boolean }) => {
      if (opts?.recordHistory && workbench) {
        session.pushHistorySnapshot({
          meta: { ...activePartition.state.meta },
          entityPartition: activePartition.state.entityPartition ?? workbench.entityPartition,
          selectedOptions: { ...activePartition.state.selectedOptions },
          confirmedArbitrations: { ...activePartition.state.confirmedArbitrations },
          docFieldOverrides: { ...activePartition.state.docFieldOverrides },
          segmentOverrides: { ...activePartition.state.segmentOverrides },
          quickSelections: quickSel, pptOptions: pptOpts,
        });
      }
      session.scheduleDebouncedStateSave(patch, { bumpDocumentRevision: opts?.bumpDocumentRevision, bumpOptionsRevision: opts?.bumpOptionsRevision });
    },
    [activePartition.state, pptOpts, quickSel, session, workbench],
  );

  // P1-7: 统一汇总 pendingReports + unassignedQueue + conflictQueue 的人员基线
  const getLockedEmployeeBaseline = useCallback((confirmedReports: MonthlyReportParsed[]): string | null => {
    const candidates: MonthlyReportParsed[] = [
      ...confirmedReports,
      ...unassignedQueueRef.current.map((u) => u.report),
      ...conflictQueueRef.current.map((c) => c.incomingReport),
    ];
    for (const r of candidates) {
      const name = (r.employeeName || '').trim();
      if (name && !isPlaceholderEmployeeName(name)) return name;
    }
    return null;
  }, []);

  // B3/P1-2/P1-3/P1-7: 先做隔离校验，显式绑定目标年度与 fence，拒绝过期本地视图覆写远端新增月份
  const commitUploadingReports = useCallback(async (
    nextReports: MonthlyReportParsed[],
    opts?: {
      targetYearKey?: YearKey;
      expectedSessionEpoch?: number;
      fence?: CapturedSessionFence;
      allowStaleBaseSync?: boolean;
    },
  ): Promise<boolean> => {
    const targetYearKey = opts?.targetYearKey ?? activeYearKey;
    const targetYear = parseYearFromYearKey(targetYearKey);
    if (opts?.fence && !opts.fence.isValid()) return false;

    const livePartition = activePartitionRef.current;
    const liveIdentity = workspaceIdentityRef.current;
    if (
      !opts?.allowStaleBaseSync &&
      liveIdentity &&
      lastSyncedUploadRevRef.current?.identity === liveIdentity &&
      livePartition.state.revision > lastSyncedUploadRevRef.current.revision
    ) {
      const remoteReports = livePartition.state.bundle?.reports ?? [];
      syncPendingReports(remoteReports, targetYearKey);
      lastSyncedUploadRevRef.current = { identity: liveIdentity, revision: livePartition.state.revision };
      setUploadError('错误：其他标签页已更新月报清单，已同步为最新状态，请确认后再操作。');
      return false;
    }

    const sorted = [...nextReports].sort((a, b) => a.month - b.month);
    const commitOptions = {
      targetYearKey,
      expectedAccountScope: opts?.fence?.snapshot.accountScope ?? undefined,
      expectedDbInstanceId: opts?.fence?.snapshot.dbInstanceId,
      expectedSessionEpoch: opts?.expectedSessionEpoch ?? opts?.fence?.snapshot.sessionEpoch,
      expectedWorkspaceEpoch: opts?.fence?.snapshot.workspaceEpoch,
      fence: opts?.fence,
    };

    if (sorted.length === 0) {
      const res = await session.commitSourcesInUploading(
        { sourceEmployeeName: '', filesByMonth: {} },
        { employeeName: '', bundle: null },
        commitOptions,
      );
      if (!res.ok) {
        if (res.reason !== 'fence_invalid') setUploadError(ensureErrorText(res.error ?? '保存上传记录失败'));
        return false;
      }
      syncPendingReports([], targetYearKey);
      if (res.stateRecord && workspaceIdentityRef.current) {
        lastSyncedUploadRevRef.current = { identity: workspaceIdentityRef.current, revision: res.stateRecord.revision };
      }
      return true;
    }

    let nextBundle: IngestionBundle;
    try {
      nextBundle = assembleIngestionBundleFromReports(sorted, { targetYear });
    } catch (err) {
      setUploadError(ensureErrorText(err instanceof Error ? err.message : String(err)));
      return false;
    }

    const built = buildPersistedSourcesByMonth(sorted, fileInputsByHashRef.current);
    const filesByMonth: Partial<Record<number, PersistedSourceMonthRecord>> = { ...(livePartition.sources?.filesByMonth ?? {}) };
    for (const k of Object.keys(filesByMonth)) {
      if (!sorted.some((r) => r.month === Number(k))) delete filesByMonth[Number(k)];
    }
    Object.assign(filesByMonth, built);

    const res = await session.commitSourcesInUploading(
      { sourceEmployeeName: nextBundle.employeeName || '', filesByMonth },
      { employeeName: nextBundle.employeeName || '', bundle: nextBundle },
      commitOptions,
    );
    if (!res.ok) {
      if (res.reason !== 'fence_invalid') setUploadError(ensureErrorText(res.error ?? '保存上传记录失败'));
      return false;
    }
    syncPendingReports(sorted, targetYearKey);
    if (res.stateRecord && workspaceIdentityRef.current) {
      lastSyncedUploadRevRef.current = { identity: workspaceIdentityRef.current, revision: res.stateRecord.revision };
    }
    return true;
  }, [activeYearKey, session, syncPendingReports]);

  // B4/P1-2/P1-3/P1-7: 复用选文件时捕获的 fence，解析前后双重校验，并与远端新增月份合并避免覆盖
  const handleUploadFiles = useCallback(async (files: MonthlyFileInput[], preCapturedFence?: CapturedSessionFence | null) => {
    if (yearState.status !== 'uploading' || files.length === 0) return;
    const fence = preCapturedFence ?? captureFence();
    if (!fence.isValid()) return;
    const targetYearKey = fence.snapshot.yearKey;
    const targetYear = parseYearFromYearKey(targetYearKey);

    setUploadError(null); pendingUploadCountRef.current += 1; setIsParsingUpload(true);
    const task = uploadSerialRef.current.then(async () => {
      try {
        if (!fence.isValid()) return;
        const existingBaseline: MonthlyReportParsed[] = [
          ...pendingReportsRef.current,
          ...unassignedQueueRef.current.map((u) => u.report),
        ];
        const lockedEmployeeName = getLockedEmployeeBaseline(pendingReportsRef.current);
        const res = await inspectMonthlyUploadBatch(files, {
          selectedYear: targetYear,
          existingReports: existingBaseline,
          lockedEmployeeName,
        });
        if (!fence.isValid()) return;
        const inputByHash = new Map<string, MonthlyFileInput>();
        for (const f of files) {
          const bytes = f.buffer instanceof Uint8Array ? f.buffer : new Uint8Array(f.buffer);
          inputByHash.set(computeFileBufferHash(bytes), { ...f, buffer: new Uint8Array(bytes) });
        }
        for (const rep of [...res.acceptedReports, ...res.unassignedReports, ...res.monthConflicts.map((c) => c.incomingReport)]) {
          if (rep.fileHash && inputByHash.has(rep.fileHash)) fileInputsByHashRef.current.set(rep.fileHash, inputByHash.get(rep.fileHash)!);
        }
        const extraDuplicates: DuplicateUploadRecord[] = [];
        const extraConflicts: ConflictEntry[] = [];
        const existingConflictHashes = new Set(conflictQueueRef.current.map((c) => c.incomingReport.fileHash).filter(Boolean));
        if (res.isolatedFiles.length > 0) setIsolatedFiles((p) => [...p, ...res.isolatedFiles]);
        if (res.acceptedReports.length > 0) {
          const liveIdentity = workspaceIdentityRef.current;
          const remoteAdvanced = Boolean(
            liveIdentity
            && lastSyncedUploadRevRef.current?.identity === liveIdentity
            && activePartitionRef.current.state.revision > lastSyncedUploadRevRef.current.revision,
          );
          const remoteReports = activePartitionRef.current.state.bundle?.reports ?? [];
          const baseMap = new Map<number, MonthlyReportParsed>();
          for (const r of remoteReports) baseMap.set(r.month, r);
          if (!remoteAdvanced) {
            for (const r of pendingReportsRef.current) {
              if (!baseMap.has(r.month)) baseMap.set(r.month, r);
            }
          }
          let didAddAccepted = false;
          for (const r of res.acceptedReports) {
            if (r.fileHash && existingConflictHashes.has(r.fileHash)) {
              extraDuplicates.push({
                filename: r.filename,
                fileHash: r.fileHash,
                matchedFilename: r.filename,
                matchedMonth: r.month,
              });
              continue;
            }
            const existing = baseMap.get(r.month);
            if (existing && existing.fileHash && existing.fileHash === r.fileHash) {
              extraDuplicates.push({
                filename: r.filename,
                fileHash: r.fileHash,
                matchedFilename: existing.filename,
                matchedMonth: existing.month,
              });
            } else if (existing && existing.fileHash !== r.fileHash) {
              extraConflicts.push({
                incomingReport: r,
                incomingInput: r.fileHash ? inputByHash.get(r.fileHash) : undefined,
                item: {
                  id: `c-sync-${r.month}-${r.fileHash ?? Date.now()}`,
                  month: r.month,
                  existingFilename: existing.filename,
                  incomingFilename: r.filename,
                  existingHash: existing.fileHash,
                  incomingHash: r.fileHash,
                  existingPeriodText: existing.periodText,
                  incomingPeriodText: r.periodText,
                },
              });
            } else {
              baseMap.set(r.month, r);
              didAddAccepted = true;
            }
          }
          if (didAddAccepted) {
            await commitUploadingReports(Array.from(baseMap.values()), {
              targetYearKey,
              expectedSessionEpoch: fence.snapshot.sessionEpoch,
              fence,
              allowStaleBaseSync: true,
            });
          }
        }
        if (res.duplicateFiles.length > 0 || extraDuplicates.length > 0) {
          setDuplicateFiles((p) => [...p, ...res.duplicateFiles, ...extraDuplicates]);
        }
        if (res.unassignedReports.length > 0) {
          setUnassignedQueue((prev) => [...prev, ...res.unassignedReports.map((rep, i) => ({
            report: rep, input: rep.fileHash ? inputByHash.get(rep.fileHash) : undefined,
            item: { id: `u-${rep.fileHash ?? Date.now()}-${prev.length + i}`, filename: rep.filename, fileHash: rep.fileHash, reason: '未识别出明确考评月份，请人工指定 1—12 月或移除。', inferredSheetMonth: rep.inferredSheetMonth, inferredFilenameMonth: rep.inferredFilenameMonth, report: rep },
          }))]);
        }
        if (res.monthConflicts.length > 0 || extraConflicts.length > 0) {
          setConflictQueue((prev) => [...prev, ...res.monthConflicts.map((c, i) => ({
            incomingReport: c.incomingReport, incomingInput: c.incomingReport.fileHash ? inputByHash.get(c.incomingReport.fileHash) : undefined,
            item: { id: `c-${c.month}-${c.incomingReport.fileHash ?? Date.now()}-${prev.length + i}`, month: c.month, existingFilename: c.existingReport.filename, incomingFilename: c.incomingReport.filename, existingHash: c.existingReport.fileHash, incomingHash: c.incomingReport.fileHash, existingPeriodText: c.existingReport.periodText, incomingPeriodText: c.incomingReport.periodText },
          })), ...extraConflicts]);
        }
      } catch (err) {
        if (fence.isValid()) setUploadError(ensureErrorText(err instanceof Error ? err.message : String(err)));
      } finally {
        pendingUploadCountRef.current = Math.max(0, pendingUploadCountRef.current - 1);
        if (pendingUploadCountRef.current === 0) setIsParsingUpload(false);
      }
    });
    uploadSerialRef.current = task.catch(() => {});
    await task;
  }, [captureFence, commitUploadingReports, getLockedEmployeeBaseline, yearState.status]);

  // B2: 锁定复用已持久化源字节，返回 boolean 告知确认层是否成功
  const handleConfirmLock = useCallback(async (mode: LockedTrackMode): Promise<boolean> => {
    const reports = pendingReportsRef.current.length > 0 ? pendingReportsRef.current : (activeBundle?.reports ?? []);
    if (!activeBundle || reports.length === 0) { setUploadError('错误：请先上传至少 1 份有效月度工作总结表。'); return false; }
    setIsLocking(true); setActionError(null);
    try {
      const disambig = disambiguateProjects(activeBundle, null);
      const partition = createEntityPartitionFromDisambiguation({ bundle: activeBundle, disambiguation: disambig });
      const built = buildPersistedSourcesByMonth(reports, fileInputsByHashRef.current);
      const filesByMonth = Object.keys(built).length > 0 ? built : (activePartition.sources?.filesByMonth ?? {});
      const res = await session.lockCurrentYearTrack(mode, {
        hasPendingSourceOps: pendingUploadCountRef.current > 0 || unassignedQueue.length > 0 || conflictQueue.length > 0,
        sourcesPatch: { sourceEmployeeName: activeBundle.employeeName || '', filesByMonth },
        statePatch: { employeeName: activeBundle.employeeName || '', bundle: activeBundle, baseDisambiguation: disambig, disambiguation: disambig, entityPartition: partition, selectedOptions: {}, confirmedArbitrations: {}, docFieldOverrides: {}, segmentOverrides: {}, quickSelections: createDefaultQuickPresetSelections(), pptOptions: createDefaultPptDisplayOptions() },
      });
      if (!res.ok) { setUploadError(ensureErrorText(res.error ?? '锁定失败')); return false; }
      return true;
    } finally { setIsLocking(false); }
  }, [activeBundle, activePartition.sources?.filesByMonth, conflictQueue.length, session, unassignedQueue.length]);

  // B5/M1/P2-5: 导出前先等待待定修改落盘，按最新已提交状态重算文稿并捕获最新 fence，确保首导包含最新修改
  const runFencedExport = useCallback(async (kind: 'docx' | 'pptx' | 'zip') => {
    if (!activeBundle || !effectiveMeta) return;
    const preFlushFence = captureFence();
    setBusyExport(kind === 'docx' ? 'docx-clean' : kind); setActionError(null);
    let fence: CapturedSessionFence | null = null;
    try {
      const flushRes = await session.flushPendingSave();
      if (!preFlushFence.isValid()) return;
      if (flushRes && !flushRes.ok) {
        setActionError(ensureErrorText(flushRes.error ?? '待保存修改尚未完成提交，请重试。'));
        return;
      }
      const liveStateRec = flushRes?.stateRecord ?? activePartitionRef.current.state;
      const liveMeta = resolveEffectiveMeta(
        activeBundle,
        liveStateRec.meta,
        selectedYear,
        session.lockedTrackMode === 'quick' ? (liveStateRec.quickSelections?.jobTitleOverride ?? quickSel.jobTitleOverride) : undefined,
      );
      const liveWorkbench = computePartitionWorkbenchBundle({
        accountScope: accountScope || 'local-offline',
        yearKey: activeYearKey,
        year: selectedYear,
        sessionEpoch: liveStateRec.sessionEpoch,
        bundle: activeBundle,
        disambiguation: liveStateRec.disambiguation ?? liveStateRec.baseDisambiguation,
        entityPartition: liveStateRec.entityPartition ?? null,
        meta: liveMeta,
        selectedOptions: liveStateRec.selectedOptions,
        quickSelections: session.lockedTrackMode === 'quick' ? (liveStateRec.quickSelections ?? quickSel) : undefined,
        docFieldOverrides: liveStateRec.docFieldOverrides,
        segmentOverrides: liveStateRec.segmentOverrides,
        documentRevision: liveStateRec.documentRevision,
      });
      const livePptOpts = liveStateRec.pptOptions ?? pptOpts;
      fence = captureFence({ requireDocumentRevision: true, requireOptionsRevision: kind !== 'docx' });
      const names = buildSafeExportFilenames(liveWorkbench.finalizedDocument);
      if (kind === 'docx') {
        const bytes = await exportFinalizedDocx(liveWorkbench.finalizedDocument);
        const check = await session.verifyExportBeforeDownload(fence, 'docx');
        if (!check.ok) { if (fence.isValid()) setActionError(ensureErrorText(check.error)); return; }
        triggerBrowserDownload(bytes, names.docx, DOCX_MIME);
      } else {
        const deck = buildSlideDeckFromDocument(liveWorkbench.finalizedDocument, {
          pptDensity: livePptOpts.pptDensity,
          nextYearMotto: livePptOpts.nextYearMotto ?? DEFAULT_NEXT_YEAR_MOTTO,
          optionsRevision: liveStateRec.optionsRevision,
        });
        if (kind === 'pptx') {
          const bytes = await exportPptxFromSlideDeck(deck);
          const check = await session.verifyExportBeforeDownload(fence, 'pptx');
          if (!check.ok) { if (fence.isValid()) setActionError(ensureErrorText(check.error)); return; }
          triggerBrowserDownload(bytes, names.pptx, PPTX_MIME);
        } else {
          const zip = await exportDeliverableBundleZip({ finalized: liveWorkbench.finalizedDocument, slideDeck: deck, docxFilename: names.docx, pptxFilename: names.pptx });
          const check = await session.verifyExportBeforeDownload(fence, 'zip');
          if (!check.ok) { if (fence.isValid()) setActionError(ensureErrorText(check.error)); return; }
          triggerBrowserDownload(zip.zipBytes, names.zip, ZIP_MIME);
        }
      }
    } catch (err) {
      if (!fence ? preFlushFence.isValid() : fence.isValid()) setActionError(ensureErrorText(err instanceof Error ? err.message : String(err)));
    } finally { setBusyExport(null); }
  }, [accountScope, activeBundle, activeYearKey, captureFence, effectiveMeta, pptOpts, quickSel, selectedYear, session]);

  const execCommand = useCallback(async (cmd: Parameters<typeof session.commitYearCommand>[0], patch?: Parameters<typeof session.commitYearCommand>[1], opts?: Parameters<typeof session.commitYearCommand>[2]) => {
    const res = await session.commitYearCommand(cmd, patch, opts);
    if (!res.ok) { setActionError(ensureErrorText(res.error ?? '状态切换失败')); }
    return res;
  }, [session]);

  const applyPartitionUpdate = useCallback((nextPartition: EntityPartitionState, extraPatch?: Record<string, unknown>) => {
    if (!workbench || !activeBundle || !effectiveMeta) return;
    let nextQuick = quickSel;
    if (quickSel.flagshipProjectIds.length > 0) {
      const checked = computeNextFlagshipSelectionState({
        selectedIds: quickSel.flagshipProjectIds, previousProjects: workbench.ledger.projects,
        nextPartition, bundle: activeBundle, disambiguation: workbench.disambiguation,
        meta: effectiveMeta, selectedOptions: (extraPatch?.selectedOptions as Record<string, string> | undefined) ?? activePartition.state.selectedOptions,
      });
      if (checked.warningMessages.length > 0) {
        setInvalidatedFlagshipWarnings(checked.warningMessages);
        nextQuick = { ...quickSel, flagshipProjectIds: checked.validProjectIds };
      }
    }
    persistPatch({ entityPartition: nextPartition, quickSelections: nextQuick, ...(extraPatch ?? {}) }, { bumpDocumentRevision: true, recordHistory: true });
  }, [activeBundle, activePartition.state.selectedOptions, effectiveMeta, persistPatch, quickSel, workbench]);

  const findSegment = useCallback((segmentId: string) =>
    workbench ? Object.values(workbench.finalizedDocument.categories).flatMap((c) => c.segments).find((s) => s.segmentId === segmentId) : undefined, [workbench]);

  const handleCommitSegmentText = useCallback((segmentId: string, nextText: string) => {
    const seg = findSegment(segmentId); if (!seg) return;
    const key = buildSegmentOverrideStorageKey({ accountScope: accountScope || 'local-offline', yearKey: activeYearKey, sessionEpoch, role: seg.role, spanSignature: seg.spanSignature || computeSpanSignature(seg.sourceSpanIds), categoryId: seg.categoryId });
    const nextOverrides: Record<string, PersistedSegmentOverride> = {
      ...activePartition.state.segmentOverrides,
      [key]: { customText: nextText, anchorSpanIds: seg.sourceSpanIds, storageKey: key, accountScope: accountScope || 'local-offline', yearKey: activeYearKey, sessionEpoch, role: seg.role, categoryId: seg.categoryId, spanSignature: seg.spanSignature, originalProjectName: seg.titlePrefix, months: seg.activeMonths, updatedAtRevision: documentRevision + 1 },
    };
    persistPatch({ segmentOverrides: nextOverrides }, { bumpDocumentRevision: true, recordHistory: true });
  }, [accountScope, activePartition.state.segmentOverrides, activeYearKey, documentRevision, findSegment, persistPatch, sessionEpoch]);

  const handleRestoreSegmentAuto = useCallback((segmentId: string) => {
    const seg = findSegment(segmentId); if (!seg) return;
    const key = buildSegmentOverrideStorageKey({ accountScope: accountScope || 'local-offline', yearKey: activeYearKey, sessionEpoch, role: seg.role, spanSignature: seg.spanSignature || computeSpanSignature(seg.sourceSpanIds), categoryId: seg.categoryId });
    const nextOverrides = { ...activePartition.state.segmentOverrides }; delete nextOverrides[key];
    persistPatch({ segmentOverrides: nextOverrides }, { bumpDocumentRevision: true, recordHistory: true });
  }, [accountScope, activePartition.state.segmentOverrides, activeYearKey, findSegment, persistPatch, sessionEpoch]);

  const handleUpdatePptOptions = useCallback(async (patch: Partial<typeof pptOpts>) => {
    setIsPptOptionSyncing(true);
    try {
      persistPatch({ pptOptions: { ...pptOpts, ...patch } }, { bumpOptionsRevision: true });
      await session.flushPendingSave();
    } finally { setIsPptOptionSyncing(false); }
  }, [persistPatch, pptOpts, session]);

  if (session.authStatus !== 'authenticated') {
    const checking = session.authStatus === 'checking';
    return (
      <div className="itei-app-shell">
        <AppHeader viewer={session.viewer} saveStatus="idle" />
        <main className="itei-dual-main" aria-label={checking ? 'ITEINav 身份认证检测中' : session.authStatus === 'service_unavailable' ? '认证服务暂不可用' : 'ITEINav 统一登录门禁'}>
          <section className="itei-recovery-panel" role="region" aria-label="登录认证门禁">
            <h2>{checking ? '正在校验登录状态' : '需要完成统一认证登录'}</h2>
            <p>{checking ? '系统正在验证 ITEINav 身份会话，校验通过前不会读取任何本地年度数据。' : session.authStatus === 'service_unavailable' ? '错误：认证服务暂时不可用，已保持安全门禁，请稍后重试。' : session.authStatus === 'logged_out' ? '您已安全退出登录，本地会话已锁定。' : '错误：当前未登录或会话已失效，请前往统一入口重新登录。'}</p>
            <div className="itei-header-banner-actions">
              {session.authStatus === 'service_unavailable' ? <button type="button" className="itei-btn-primary itei-btn-sm" onClick={session.retryHealthProbe}>重新验证</button> : !checking ? <button type="button" className="itei-btn-primary itei-btn-sm" onClick={session.navigateToLogin}>前往统一登录</button> : null}
            </div>
          </section>
        </main>
      </div>
    );
  }

  const trackLabel = yearState.status === 'quickLocked' || yearState.status === 'quickResult' ? '快速模式' : yearState.status === 'advancedLocked' ? '高级模式' : null;
  const summaryLine = workbench ? formatSessionSummaryLine(selectedYear, workbench.finalizedDocument.employeeName, workbench.finalizedDocument.coveredMonths.length, workbench.finalizedDocument.totalAnnualCentiDays) : null;

  return (
    <div className={`itei-app-shell ${yearState.status === 'advancedLocked' ? 'is-workbench' : ''}`}>
      <AppHeader
        selectedYear={selectedYear} onSelectYear={(yr) => void session.selectYear(yr)}
        viewer={session.viewer} onLogout={() => void session.handleLogout()} isLoggingOut={session.isLoggingOut}
        saveStatus={session.saveStatus} onRetrySave={() => void session.retryFailedSave()}
        sessionSummary={summaryLine} trackLabel={trackLabel}
        canResetYear={isHydrated && yearState.status !== 'recoveryRequired' && (yearState.status !== 'advancedLocked' || !workbench) && (yearState.status !== 'uploading' || pendingReports.length > 0)}
        disableYearSwitch={isParsingUpload || isReadingUpload || isLocking || isFinalizingQuick || busyExport !== null}
        onResetCurrentYear={async () => { await session.resetCurrentYear(); }}
      />
      {session.conflictDraft ? (
        <div className="itei-header-banner-bar is-error" role="alert">
          <span>错误：检测到其他标签页已更新本年度数据，您有未保存的本地改动。</span>
          <div className="itei-header-banner-actions">
            <button type="button" className="itei-btn-primary itei-btn-sm" onClick={() => void session.applyConflictDraft()}>保留本地改动并覆盖</button>
            <button type="button" className="itei-btn-secondary itei-btn-sm" onClick={session.dismissConflictDraft}>丢弃本地改动</button>
          </div>
        </div>
      ) : null}
      {actionError || session.storeError ? (
        <div className="itei-header-banner-bar is-error" role="alert">
          <span>{ensureErrorText(actionError || session.storeError || '')}</span>
          {actionError ? <button type="button" className="itei-btn-secondary itei-btn-sm" onClick={() => setActionError(null)}>关闭提示</button> : null}
        </div>
      ) : null}
      <main className={`itei-dual-main ${yearState.status === 'advancedLocked' ? 'is-fixed-viewport' : ''}`}>
        {!isHydrated ? (
          <section className="itei-recovery-panel" role="status" aria-label="正在加载年度数据">
            <h2>正在加载年度数据</h2>
            <p>正在读取并校验本机历史缓存，请稍候。</p>
          </section>
        ) : yearState.status === 'recoveryRequired' ? (
          <section className="itei-recovery-panel" role="alert">
            <h2>错误：当前年度需要恢复</h2>
            <p>{yearState.reason || '本年度缓存存在异常，其他年度数据仍可正常访问。'}</p>
            <button type="button" className="itei-btn-danger-outline" onClick={() => void session.resetCurrentYear()}>清空当前年度并重新开始</button>
          </section>
        ) : yearState.status === 'uploading' || (yearState.status === 'quickLocked' && collapsedLockedQuick) ? (
          <LandingCalendarUpload
            selectedYear={selectedYear} isProcessing={isParsingUpload}
            isLocked={yearState.status === 'quickLocked'} collapsedLockedQuick={yearState.status === 'quickLocked' && collapsedLockedQuick}
            lockedQuickStep={yearState.status === 'quickLocked' ? yearState.step : undefined}
            lockedSourceEmployeeName={activeBundle?.employeeName} lockedCoveredMonths={activeBundle?.coveredMonths}
            onResumeQuickWizard={() => setCollapsedLockedQuick(false)}
            bundle={activeBundle} manifestEntriesByMonth={manifestEntriesByMonth} bookTotalCentiDays={bookTotalCentiDays}
            duplicateFiles={duplicateFiles} isolatedFiles={isolatedFiles}
            unassignedFiles={unassignedQueue.map((u) => u.item)} monthConflicts={conflictQueue.map((c) => c.item)}
            uploadError={uploadError} isLocking={isLocking}
            hasPendingSourceOps={isParsingUpload || isReadingUpload || unassignedQueue.length > 0 || conflictQueue.length > 0}
            onCaptureUploadFence={captureFence}
            onReadingStateChange={setIsReadingUpload}
            onUploadFiles={(files, fence) => void handleUploadFiles(files, fence)}
            onRemoveMonth={(m) => {
              const fence = captureFence();
              const base = activePartitionRef.current.state.bundle?.reports ?? pendingReportsRef.current;
              void commitUploadingReports(base.filter((r) => r.month !== m), {
                targetYearKey: fence.snapshot.yearKey,
                expectedSessionEpoch: fence.snapshot.sessionEpoch,
                fence,
              });
            }}
            onAssignUnassignedFile={(id, targetMonth) => {
              const found = unassignedQueue.find((u) => u.item.id === id); if (!found) return;
              const fence = captureFence();
              const targetYear = parseYearFromYearKey(fence.snapshot.yearKey);
              const base = activePartitionRef.current.state.bundle?.reports ?? pendingReportsRef.current;
              const rebound = rebindParsedReportMonth(found.report, targetMonth, targetYear, 'slot');
              const existing = base.find((r) => r.month === targetMonth);
              if (existing && existing.fileHash !== rebound.fileHash) {
                try {
                  assembleIngestionBundleFromReports([...base, rebound], { targetYear });
                } catch (err) {
                  setUploadError(ensureErrorText(err instanceof Error ? err.message : String(err)));
                  return;
                }
                setUnassignedQueue((p) => p.filter((u) => u.item.id !== id));
                setConflictQueue((p) => {
                  if (p.some((c) => c.item.month === targetMonth && c.incomingReport.fileHash === rebound.fileHash)) {
                    return p;
                  }
                  return [...p, { incomingReport: rebound, incomingInput: found.input, item: { id: `c-assign-${targetMonth}-${rebound.fileHash ?? Date.now()}-${p.length}`, month: targetMonth, existingFilename: existing.filename, incomingFilename: rebound.filename, existingHash: existing.fileHash, incomingHash: rebound.fileHash, existingPeriodText: existing.periodText, incomingPeriodText: rebound.periodText } }];
                });
              } else {
                void commitUploadingReports([...base.filter((r) => r.month !== targetMonth), rebound], {
                  targetYearKey: fence.snapshot.yearKey,
                  expectedSessionEpoch: fence.snapshot.sessionEpoch,
                  fence,
                }).then((ok) => {
                  if (ok) setUnassignedQueue((p) => p.filter((u) => u.item.id !== id));
                });
              }
            }}
            onRemoveUnassignedFile={(id) => setUnassignedQueue((p) => p.filter((u) => u.item.id !== id))}
            onResolveMonthConflict={(cid, dec) => {
              const found = conflictQueue.find((c) => c.item.id === cid); if (!found) return;
              if (dec === 'replace') {
                const fence = captureFence();
                const base = activePartitionRef.current.state.bundle?.reports ?? pendingReportsRef.current;
                const liveExisting = base.find((r) => r.month === found.item.month);
                if (liveExisting && found.item.existingHash && liveExisting.fileHash !== found.item.existingHash) {
                  setConflictQueue((p) => p.map((entry) => entry.item.id === cid ? {
                    ...entry,
                    item: {
                      ...entry.item,
                      existingFilename: liveExisting.filename,
                      existingHash: liveExisting.fileHash,
                      existingPeriodText: liveExisting.periodText,
                    },
                  } : entry));
                  setUploadError('错误：该月份原文件已被其他标签页更新，请重新核对后再确认替换。');
                  return;
                }
                void commitUploadingReports([...base.filter((r) => r.month !== found.item.month), found.incomingReport], {
                  targetYearKey: fence.snapshot.yearKey,
                  expectedSessionEpoch: fence.snapshot.sessionEpoch,
                  fence,
                }).then((ok) => {
                  if (ok) setConflictQueue((p) => p.filter((c) => c.item.id !== cid));
                });
              } else {
                setConflictQueue((p) => p.filter((c) => c.item.id !== cid));
              }
            }}
            onDismissDuplicateNotices={() => setDuplicateFiles([])} onDismissIsolatedNotices={() => setIsolatedFiles([])}
            onDismissUploadError={() => setUploadError(null)} onConfirmLock={(mode) => handleConfirmLock(mode)}
          />
        ) : yearState.status === 'quickLocked' && workbench ? (
          <QuickModeWizardModal
            isOpen={!collapsedLockedQuick} year={selectedYear} sourceEmployeeName={workbench.finalizedDocument.employeeName}
            step={yearState.step}
            onChangeStep={(s: QuickWizardStep) => {
              if (yearState.step === 3 && s > 3) {
                let nextP = workbench.entityPartition;
                const desiredSet = new Set(activeQuickCandIds);
                for (const appliedId of Object.keys(nextP.appliedCandidateSnapshots)) {
                  if (desiredSet.has(appliedId)) continue;
                  const rev = revertAdoptedCandidate(nextP, appliedId, activeBundle ?? undefined);
                  if (rev.ok) {
                    nextP = rev.partition;
                  } else {
                    setQuickError(ensureErrorText('取消归拢候选失败，请重试。'));
                    return;
                  }
                }
                for (const cid of activeQuickCandIds) {
                  if (nextP.appliedCandidateSnapshots[cid]) continue;
                  const cand = mergeCandidates.find((c) => c.candidateId === cid);
                  if (!cand) continue;
                  const clearedP = nextP.rejectedCandidateIds.includes(cid)
                    ? { ...nextP, rejectedCandidateIds: nextP.rejectedCandidateIds.filter((id) => id !== cid) }
                    : nextP;
                  const r = adoptMergeCandidate(clearedP, cand, { bundle: activeBundle ?? undefined });
                  if (r.ok) {
                    nextP = r.partition;
                  } else {
                    setQuickError(ensureErrorText(
                      r.reason === 'hard_conflict'
                        ? `存在身份硬冲突，无法归拢：${(r.details ?? []).join('；')}`
                        : r.reason === 'ambiguous_competing_anchor'
                          ? '存在互斥的竞争年份锚点，请只保留其中一项。'
                          : '候选归拢失败，请核对后重试。',
                    ));
                    return;
                  }
                }
                const uncheckedPrecheckIds = mergeCandidates
                  .filter(
                    (c) =>
                      c.highConfidencePrecheck &&
                      !c.isAmbiguousCompetingAnchor &&
                      c.conflictReasons.length === 0 &&
                      !desiredSet.has(c.candidateId) &&
                      !nextP.rejectedCandidateIds.includes(c.candidateId),
                  )
                  .map((c) => c.candidateId);
                if (uncheckedPrecheckIds.length > 0) {
                  nextP = {
                    ...nextP,
                    rejectedCandidateIds: Array.from(new Set([...nextP.rejectedCandidateIds, ...uncheckedPrecheckIds])),
                  };
                }
                if (nextP !== workbench.entityPartition) applyPartitionUpdate(nextP);
                setQuickPendingCandIds(null);
                setQuickError(null);
              }
              void execCommand({ type: 'QUICK_GO_TO_STEP', targetStep: s });
            }}
            onCollapse={() => setCollapsedLockedQuick(true)}
            lockedFiles={Object.values(manifestEntriesByMonth).filter((x): x is NonNullable<typeof x> => Boolean(x))}
            missingMonths={workbench.finalizedDocument.missingMonths} selections={quickSel}
            onChangeSelections={(next) => persistPatch({ quickSelections: next }, { bumpDocumentRevision: true })}
            categorySummaries={categorySummaries} totalReportedCentiDays={bookTotalCentiDays}
            totalReconciledCentiDays={workbench.finalizedDocument.totalAnnualCentiDays}
            hoursArbitrations={workbench.ledger.arbitrations.filter((a) => a.kind === 'HOURS_CONFLICT' || a.kind === 'PHANTOM_HOURS_CONFIRM' || a.kind === 'FRAGMENT_DISCARD')}
            onSelectArbitrationOption={(aid, oid) => {
              if (!activeBundle) return;
              const u = selectPartitionArbitrationOption({ partition: workbench.entityPartition, arbitrations: workbench.ledger.arbitrations, selectedOptions: activePartition.state.selectedOptions, confirmedArbitrations: activePartition.state.confirmedArbitrations, arbitrationId: aid, optionId: oid, bundle: activeBundle });
              applyPartitionUpdate(u.partition, { selectedOptions: u.selectedOptions, confirmedArbitrations: u.confirmedArbitrations });
            }}
            mergeCandidates={mergeCandidates} adoptedCandidateIds={activeQuickCandIds}
            onToggleMergeCandidate={(cid, adopted) => setQuickPendingCandIds((prev) => {
              const base = prev ?? activeQuickCandIds;
              return adopted ? Array.from(new Set([...base, cid])) : base.filter((id) => id !== cid);
            })}
            flagshipCandidates={flagshipCandidates} invalidatedFlagshipWarnings={invalidatedFlagshipWarnings}
            isFinalizing={isFinalizingQuick} errorMessage={quickError}
            onFinalize={async (finalSel) => {
              setIsFinalizingQuick(true); setQuickError(null);
              try {
                const res = await execCommand({ type: 'FINALIZE_QUICK_RESULT', documentRevision }, { quickSelections: finalSel, pptOptions: { pptDensity: finalSel.pptDensity, nextYearMotto: finalSel.nextYearMotto } }, { bumpOptionsRevision: true });
                if (!res.ok) setQuickError(ensureErrorText(res.error ?? '正式生成失败'));
              } finally { setIsFinalizingQuick(false); }
            }}
          />
        ) : yearState.status === 'quickResult' && workbench && slideDeck ? (
          <QuickResultView finalized={workbench.finalizedDocument} slideDeck={slideDeck} onDownloadDocx={() => void runFencedExport('docx')} onDownloadPptx={() => void runFencedExport('pptx')} onDownloadAllZip={() => void runFencedExport('zip')} busyExport={busyExport} exportError={actionError} />
        ) : yearState.status === 'advancedLocked' && workbench ? (
          <>
            <AdvancedPipelineHeader
              currentStep={yearState.step} coveredMonthCount={workbench.finalizedDocument.coveredMonths.length}
              coveredMonths={workbench.finalizedDocument.coveredMonths} missingMonths={workbench.finalizedDocument.missingMonths}
              totalAnnualCentiDays={workbench.finalizedDocument.totalAnnualCentiDays} year={selectedYear} employeeName={workbench.finalizedDocument.employeeName}
              canNavigateStep4={yearState.step === 4} canUndo={session.canUndo} canRedo={session.canRedo}
              onSelectStep={(step: AdvancedPipelineStep) => {
                if (yearState.step === 3 && step !== 3 && wordGuardRef.current) {
                  if (step === 2) wordGuardRef.current({ kind: 'back_to_step2' });
                  else if (step === 4) wordGuardRef.current({ kind: 'confirm_finalize_ppt' });
                  return;
                }
                void execCommand({ type: 'ADVANCED_GO_TO_STEP', targetStep: step });
              }}
              onUndo={() => void session.undo()} onRedo={() => void session.redo()} onRestartYear={async () => { await session.resetCurrentYear(); }}
              onExportCleanDocx={yearState.step >= 3 ? () => {
                if (yearState.step === 3 && wordGuardRef.current) {
                  wordGuardRef.current({ kind: 'export_docx' });
                  return;
                }
                void runFencedExport('docx');
              } : undefined}
              onExportPptx={yearState.step === 4 ? () => void runFencedExport('pptx') : undefined}
              onExportAllZip={yearState.step === 4 ? () => void runFencedExport('zip') : undefined} busyExport={busyExport}
            />
            {yearState.step === 2 ? (
              <ProjectReconcileMatrixView
                ledger={workbench.ledger} partitionState={workbench.entityPartition}
                mergeCandidates={mergeCandidates} arbitrations={workbench.ledger.arbitrations}
                onAdoptCandidate={(cid) => {
                  const c = mergeCandidates.find((x) => x.candidateId === cid);
                  if (!c) return;
                  const clearedP = workbench.entityPartition.rejectedCandidateIds.includes(cid)
                    ? { ...workbench.entityPartition, rejectedCandidateIds: workbench.entityPartition.rejectedCandidateIds.filter((id) => id !== cid) }
                    : workbench.entityPartition;
                  const r = adoptMergeCandidate(clearedP, c, { bundle: activeBundle ?? undefined });
                  if (r.ok) {
                    setActionError(null);
                    applyPartitionUpdate(r.partition);
                  } else {
                    const reasonText =
                      r.reason === 'cannot_link_blocked'
                        ? '该候选包含曾拆散并禁止自动合并的项目对，请使用手工勾选合并。'
                        : r.reason === 'hard_conflict'
                          ? `存在身份硬冲突：${(r.details ?? []).join('；') || '请核对年份/编号/型号'}`
                          : r.reason === 'ambiguous_competing_anchor'
                            ? '与已采纳的互斥年份锚点冲突，请先撤回已采纳项后再采纳。'
                            : '当前候选无法采纳，请刷新后重试。';
                    setActionError(ensureErrorText(reasonText));
                  }
                }}
                onRejectCandidate={(cid) => applyPartitionUpdate({ ...workbench.entityPartition, rejectedCandidateIds: Array.from(new Set([...workbench.entityPartition.rejectedCandidateIds, cid])) })}
                onUnapplyCandidate={(cid) => { const r = revertAdoptedCandidate(workbench.entityPartition, cid, activeBundle ?? undefined); if (r.ok) applyPartitionUpdate(r.partition); else setActionError(ensureErrorText('撤回合并失败：当前成员结构已发生变化，请手动核对。')); }}
                onAdoptAllCandidates={() => applyPartitionUpdate(adoptAllRecommendedCandidates({ partition: workbench.entityPartition, candidates: mergeCandidates, bundle: activeBundle ?? undefined }).partition)}
                onSelectArbitrationOption={(aid, oid) => { if (!activeBundle) return; const u = selectPartitionArbitrationOption({ partition: workbench.entityPartition, arbitrations: workbench.ledger.arbitrations, selectedOptions: activePartition.state.selectedOptions, confirmedArbitrations: activePartition.state.confirmedArbitrations, arbitrationId: aid, optionId: oid, bundle: activeBundle }); applyPartitionUpdate(u.partition, { selectedOptions: u.selectedOptions, confirmedArbitrations: u.confirmedArbitrations }); }}
                onMergeEntities={(req: ManualMergeRequest) => { if (!activeBundle) return false; const r = manualMergeEntities(workbench.entityPartition, req.entityIds, activeBundle, { targetCanonicalName: req.targetCanonicalName, targetShortCode: req.targetShortCode, targetCategoryId: req.targetCategoryId }); if (r.ok) { applyPartitionUpdate(r.partition); return true; } if (r.error) setActionError(ensureErrorText(r.error)); return false; }}
                onUnmergeEntity={(eid) => { if (!activeBundle) return; const r = unmergeEntityToAtomicSpans(workbench.entityPartition, eid, activeBundle); if (r.ok) applyPartitionUpdate(r.partition); else if (r.error) setActionError(ensureErrorText(r.error)); }}
                onRenameEntity={(eid, canonicalName, shortCode) => applyPartitionUpdate(renameEntity(workbench.entityPartition, eid, { canonicalName, shortCode }))}
                onChangeEntityCategory={(eid, catId: ITEICategoryId) => applyPartitionUpdate(changeEntityCategory(workbench.entityPartition, eid, catId, activeBundle ?? undefined))}
                onProceedToWord={() => void execCommand({ type: 'ADVANCED_GO_TO_STEP', targetStep: 3 })}
              />
            ) : yearState.step === 3 ? (
              <WordFinalizeSplitView
                finalized={workbench.finalizedDocument} sourceSpanIndex={activeBundle?.sourceSpanIndex ?? null}
                manifestEntriesByMonth={manifestEntriesByMonth} allocatedCentiDaysBySpanId={allocatedBySpanId}
                orphanedDraftsBySegmentId={workbench.orphanedBySegmentId} workspaceKey={`${accountScope ?? ''}:${activeYearKey}:e${sessionEpoch}`}
                canUndo={session.canUndo} canRedo={session.canRedo}
                onCommitSegmentText={handleCommitSegmentText} onRestoreSegmentAuto={handleRestoreSegmentAuto}
                onApplyOrphanDraft={(segId, draft: OrphanedDraftReference) => handleCommitSegmentText(segId, draft.customText)}
                onUpdateCoverField={(field: WordCoverEditableField, value: string) => persistPatch({ meta: { ...activePartition.state.meta, [field]: value } }, { bumpDocumentRevision: true, recordHistory: true })}
                onUpdateDocField={(field: WordEditableDocField, value: string) => persistPatch({ docFieldOverrides: { ...activePartition.state.docFieldOverrides, [field]: value } }, { bumpDocumentRevision: true, recordHistory: true })}
                onUndo={() => void session.undo()} onRedo={() => void session.redo()}
                onBackToStep2={() => void execCommand({ type: 'ADVANCED_GO_TO_STEP', targetStep: 2 })}
                onExportDocx={() => void runFencedExport('docx')}
                onConfirmFinalizePpt={() => void execCommand({ type: 'FINALIZE_ADVANCED_WORD', documentRevision: workbench.finalizedDocument.documentRevision })}
                isBusy={busyExport !== null} errorMessage={actionError}
                externalGuardRef={wordGuardRef}
              />
            ) : (
              <PptDeliverableView
                deck={slideDeck} density={pptOpts.pptDensity} nextYearMotto={pptOpts.nextYearMotto ?? DEFAULT_NEXT_YEAR_MOTTO}
                isCompiling={isPptOptionSyncing} busyExport={busyExport} errorMessage={actionError}
                onChangeDensity={(pptDensity: PptDensityOption) => void handleUpdatePptOptions({ pptDensity })}
                onChangeMotto={(nextYearMotto: NextYearMotto) => void handleUpdatePptOptions({ nextYearMotto })}
                onBackToWord={() => void execCommand({ type: 'ADVANCED_GO_TO_STEP', targetStep: 3 })}
                onExportPptx={() => void runFencedExport('pptx')} onExportCleanDocx={() => void runFencedExport('docx')} onExportAllZip={() => void runFencedExport('zip')}
              />
            )}
          </>
        ) : isHydratingBundle && !activeBundle ? (
          <section className="itei-recovery-panel" role="status" aria-label="正在重建月报视图">
            <h2>正在重建月报视图</h2>
            <p>正在从本机冻结源文件重新解析并校核台账，请稍候。</p>
          </section>
        ) : (
          <section className="itei-recovery-panel" role="alert">
            <h2>错误：当前年度工作台数据异常</h2>
            <p>当前已锁定年度缺少可重建的有效工作台数据，可重置当前年度后重新上传（其他年度数据不受影响）。</p>
            <button type="button" className="itei-btn-danger-outline" onClick={() => void session.resetCurrentYear()}>清空当前年度并重新开始</button>
          </section>
        )}
      </main>
    </div>
  );
}
export default App;
