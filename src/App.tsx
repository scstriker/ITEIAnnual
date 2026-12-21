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
} from './core/contract';
import {
  assembleIngestionBundleFromReports,
  computeFileBufferHash,
  inspectMonthlyUploadBatch,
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
  type PersistedSegmentOverride,
  type PersistedSourceMonthRecord,
} from './core/accountStore';
import { sanitizeSameOriginAuthPath } from './state/sessionFence';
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
import { WordFinalizeSplitView, type WordCoverEditableField, type WordEditableDocField } from './ui/advanced/WordFinalizeSplitView';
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

  const fileInputsByHashRef = useRef<Map<string, MonthlyFileInput>>(new Map());
  const pendingReportsRef = useRef<MonthlyReportParsed[]>([]);
  const pendingUploadCountRef = useRef(0);
  const uploadSerialRef = useRef<Promise<void>>(Promise.resolve());
  const syncPendingReports = useCallback((next: MonthlyReportParsed[]) => {
    pendingReportsRef.current = next;
    setPendingState({ yearKey: activeYearKey, reports: next });
  }, [activeYearKey]);

  // B2/B8: 切年/换号/重置/完成水合时恢复或清空 uploading 态报告与缓存
  useEffect(() => {
    const initialReports = yearState.status === 'uploading' ? (activePartition.state.bundle?.reports ?? []) : [];
    syncPendingReports(initialReports);
    setUnassignedQueue([]); setConflictQueue([]); setDuplicateFiles([]); setIsolatedFiles([]);
    setUploadError(null); setActionError(null); setQuickError(null);
    setCollapsedLockedQuick(false); setInvalidatedFlagshipWarnings([]);
    setQuickPendingCandIds(null); setHydratedBundle(null);
    fileInputsByHashRef.current = new Map();
    if (activePartition.sources?.filesByMonth) {
      for (const rec of Object.values(activePartition.sources.filesByMonth)) {
        if (rec?.fileHash && rec.buffer?.byteLength) {
          fileInputsByHashRef.current.set(rec.fileHash, {
            filename: rec.filename, buffer: new Uint8Array(rec.buffer),
            targetMonth: rec.targetMonth ?? rec.confirmedMonth, lastModified: rec.lastModified,
          });
        }
      }
    }
  }, [accountScope, activeYearKey, sessionEpoch, isHydrated]);

  // B8: 仅依赖稳定 captureFence，绝不因 session 对象引用变化无限重解析
  useEffect(() => {
    if (activePartition.state.bundle) { setHydratedBundle(activePartition.state.bundle); return; }
    if (yearState.status === 'uploading' || !activePartition.sources) { setHydratedBundle(null); return; }
    const inputs = extractPersistedFileInputs(activePartition);
    if (inputs.length === 0) { setHydratedBundle(null); return; }
    let cancelled = false;
    const fence = captureFence();
    void inspectMonthlyUploadBatch(inputs, { selectedYear }).then((insp) => {
      if (cancelled || !fence.isValid()) return;
      if (insp.acceptedReports.length > 0) {
        setHydratedBundle(assembleIngestionBundleFromReports(insp.acceptedReports, { targetYear: selectedYear }));
      }
    });
    return () => { cancelled = true; };
  }, [activePartition.sources, activePartition.state.bundle, captureFence, selectedYear, yearState.status]);

  const activeBundle = useMemo<IngestionBundle | null>(() => {
    if (yearState.status === 'uploading') {
      const safeReports = pendingReports.filter((r) => !r.yearHint || r.yearHint === selectedYear);
      return safeReports.length === 0 ? null : assembleIngestionBundleFromReports(safeReports, { targetYear: selectedYear });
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
  }, [accountScope, activeBundle, activePartition.state, activeYearKey, documentRevision, effectiveMeta, quickSel, selectedYear, session.lockedTrackMode, sessionEpoch]);

  // B7: 快速模式第 3 步首次进入时默认预勾选无歧义高置信项（用户确认前不改写 entityPartition）
  const activeQuickCandIds = useMemo(() => {
    if (quickPendingCandIds !== null) return quickPendingCandIds;
    if (!workbench) return [];
    const adopted = Object.keys(workbench.entityPartition.appliedCandidateSnapshots);
    return adopted.length > 0 ? adopted : getHighConfidenceQuickCandidateIds(workbench.disambiguation);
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

  // B3: 统一持久化上传态源变更（删末月显式清空 bundle 与 sourcesPatch）
  const commitUploadingReports = useCallback(async (nextReports: MonthlyReportParsed[]) => {
    const sorted = [...nextReports].sort((a, b) => a.month - b.month);
    syncPendingReports(sorted);
    if (sorted.length === 0) {
      await session.commitSourcesInUploading({ sourceEmployeeName: '', filesByMonth: {} }, { employeeName: '', bundle: null });
      return;
    }
    const nextBundle = assembleIngestionBundleFromReports(sorted, { targetYear: selectedYear });
    const built = buildPersistedSourcesByMonth(sorted, fileInputsByHashRef.current);
    const filesByMonth: Partial<Record<number, PersistedSourceMonthRecord>> = { ...(activePartition.sources?.filesByMonth ?? {}) };
    for (const k of Object.keys(filesByMonth)) {
      if (!sorted.some((r) => r.month === Number(k))) delete filesByMonth[Number(k)];
    }
    Object.assign(filesByMonth, built);
    const res = await session.commitSourcesInUploading(
      { sourceEmployeeName: nextBundle.employeeName || '', filesByMonth },
      { employeeName: nextBundle.employeeName || '', bundle: nextBundle },
    );
    if (!res.ok) setUploadError(ensureErrorText(res.error ?? '保存上传记录失败'));
  }, [activePartition.sources?.filesByMonth, selectedYear, session, syncPendingReports]);

  // B4: 串行解析队列 + 完整 fence.isValid() 校验 + 不缓存隔离文件
  const handleUploadFiles = useCallback(async (files: MonthlyFileInput[]) => {
    if (yearState.status !== 'uploading' || files.length === 0) return;
    setUploadError(null); pendingUploadCountRef.current += 1; setIsParsingUpload(true);
    const fence = captureFence();
    const task = uploadSerialRef.current.then(async () => {
      try {
        if (!fence.isValid()) return;
        const res = await inspectMonthlyUploadBatch(files, { selectedYear, existingReports: pendingReportsRef.current });
        if (!fence.isValid()) return;
        const inputByHash = new Map<string, MonthlyFileInput>();
        for (const f of files) {
          const bytes = f.buffer instanceof Uint8Array ? f.buffer : new Uint8Array(f.buffer);
          inputByHash.set(computeFileBufferHash(bytes), { ...f, buffer: new Uint8Array(bytes) });
        }
        for (const rep of [...res.acceptedReports, ...res.unassignedReports, ...res.monthConflicts.map((c) => c.incomingReport)]) {
          if (rep.fileHash && inputByHash.has(rep.fileHash)) fileInputsByHashRef.current.set(rep.fileHash, inputByHash.get(rep.fileHash)!);
        }
        if (res.duplicateFiles.length > 0) setDuplicateFiles((p) => [...p, ...res.duplicateFiles]);
        if (res.isolatedFiles.length > 0) setIsolatedFiles((p) => [...p, ...res.isolatedFiles]);
        if (res.acceptedReports.length > 0) {
          const map = new Map<number, MonthlyReportParsed>(pendingReportsRef.current.map((r) => [r.month, r]));
          for (const r of res.acceptedReports) map.set(r.month, r);
          await commitUploadingReports(Array.from(map.values()));
        }
        if (res.unassignedReports.length > 0) {
          setUnassignedQueue((prev) => [...prev, ...res.unassignedReports.map((rep, i) => ({
            report: rep, input: rep.fileHash ? inputByHash.get(rep.fileHash) : undefined,
            item: { id: `u-${rep.fileHash ?? Date.now()}-${prev.length + i}`, filename: rep.filename, fileHash: rep.fileHash, reason: '未识别出明确考评月份，请人工指定 1—12 月或移除。', inferredSheetMonth: rep.inferredSheetMonth, inferredFilenameMonth: rep.inferredFilenameMonth, report: rep },
          }))]);
        }
        if (res.monthConflicts.length > 0) {
          setConflictQueue((prev) => [...prev, ...res.monthConflicts.map((c, i) => ({
            incomingReport: c.incomingReport, incomingInput: c.incomingReport.fileHash ? inputByHash.get(c.incomingReport.fileHash) : undefined,
            item: { id: `c-${c.month}-${c.incomingReport.fileHash ?? Date.now()}-${prev.length + i}`, month: c.month, existingFilename: c.existingReport.filename, incomingFilename: c.incomingReport.filename, existingHash: c.existingReport.fileHash, incomingHash: c.incomingReport.fileHash, existingPeriodText: c.existingReport.periodText, incomingPeriodText: c.incomingReport.periodText },
          }))]);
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
  }, [captureFence, commitUploadingReports, selectedYear, yearState.status]);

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

  // B5/M1: 仅在需要 PPT/ZIP 时编译 SlideDeck；导出后检查 fence.isValid()；docx-clean 对齐 spinner
  const runFencedExport = useCallback(async (kind: 'docx' | 'pptx' | 'zip') => {
    if (!workbench) return;
    const fence = captureFence({ requireDocumentRevision: true, requireOptionsRevision: kind !== 'docx' });
    setBusyExport(kind === 'docx' ? 'docx-clean' : kind); setActionError(null);
    try {
      const names = buildSafeExportFilenames(workbench.finalizedDocument);
      if (kind === 'docx') {
        const bytes = await exportFinalizedDocx(workbench.finalizedDocument);
        const check = await session.verifyExportBeforeDownload(fence, 'docx');
        if (!check.ok) { if (fence.isValid()) setActionError(ensureErrorText(check.error)); return; }
        triggerBrowserDownload(bytes, names.docx, DOCX_MIME);
      } else {
        const deck = slideDeck ?? buildSlideDeckFromDocument(workbench.finalizedDocument, { pptDensity: pptOpts.pptDensity, nextYearMotto: pptOpts.nextYearMotto, optionsRevision });
        if (kind === 'pptx') {
          const bytes = await exportPptxFromSlideDeck(deck);
          const check = await session.verifyExportBeforeDownload(fence, 'pptx');
          if (!check.ok) { if (fence.isValid()) setActionError(ensureErrorText(check.error)); return; }
          triggerBrowserDownload(bytes, names.pptx, PPTX_MIME);
        } else {
          const zip = await exportDeliverableBundleZip({ finalized: workbench.finalizedDocument, slideDeck: deck, docxFilename: names.docx, pptxFilename: names.pptx });
          const check = await session.verifyExportBeforeDownload(fence, 'zip');
          if (!check.ok) { if (fence.isValid()) setActionError(ensureErrorText(check.error)); return; }
          triggerBrowserDownload(zip.zipBytes, names.zip, ZIP_MIME);
        }
      }
    } catch (err) {
      if (fence.isValid()) setActionError(ensureErrorText(err instanceof Error ? err.message : String(err)));
    } finally { setBusyExport(null); }
  }, [captureFence, optionsRevision, pptOpts, session, slideDeck, workbench]);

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
        canResetYear={yearState.status !== 'advancedLocked' && (yearState.status !== 'uploading' || pendingReports.length > 0)}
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
        {yearState.status === 'recoveryRequired' ? (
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
            hasPendingSourceOps={isParsingUpload || unassignedQueue.length > 0 || conflictQueue.length > 0}
            onUploadFiles={(files) => void handleUploadFiles(files)}
            onRemoveMonth={(m) => void commitUploadingReports(pendingReportsRef.current.filter((r) => r.month !== m))}
            onAssignUnassignedFile={(id, targetMonth) => {
              const found = unassignedQueue.find((u) => u.item.id === id); if (!found) return;
              const rebound = rebindParsedReportMonth(found.report, targetMonth, selectedYear, 'slot');
              setUnassignedQueue((p) => p.filter((u) => u.item.id !== id));
              const existing = pendingReportsRef.current.find((r) => r.month === targetMonth);
              if (existing && existing.fileHash !== rebound.fileHash) {
                setConflictQueue((p) => [...p, { incomingReport: rebound, incomingInput: found.input, item: { id: `c-assign-${targetMonth}-${Date.now()}`, month: targetMonth, existingFilename: existing.filename, incomingFilename: rebound.filename, existingHash: existing.fileHash, incomingHash: rebound.fileHash, existingPeriodText: existing.periodText, incomingPeriodText: rebound.periodText } }]);
              } else {
                void commitUploadingReports([...pendingReportsRef.current.filter((r) => r.month !== targetMonth), rebound]);
              }
            }}
            onRemoveUnassignedFile={(id) => setUnassignedQueue((p) => p.filter((u) => u.item.id !== id))}
            onResolveMonthConflict={(cid, dec) => {
              const found = conflictQueue.find((c) => c.item.id === cid); if (!found) return;
              setConflictQueue((p) => p.filter((c) => c.item.id !== cid));
              if (dec === 'replace') void commitUploadingReports([...pendingReportsRef.current.filter((r) => r.month !== found.item.month), found.incomingReport]);
            }}
            onDismissDuplicateNotices={() => setDuplicateFiles([])} onDismissIsolatedNotices={() => setIsolatedFiles([])}
            onDismissUploadError={() => setUploadError(null)} onConfirmLock={(mode) => handleConfirmLock(mode)}
          />
        ) : yearState.status === 'quickLocked' && workbench ? (
          <QuickModeWizardModal
            isOpen={!collapsedLockedQuick} year={selectedYear} sourceEmployeeName={workbench.finalizedDocument.employeeName}
            step={yearState.step}
            onChangeStep={(s: QuickWizardStep) => {
              if (yearState.step === 3 && s > 3 && activeQuickCandIds.length > 0) {
                let nextP = workbench.entityPartition;
                for (const cid of activeQuickCandIds) {
                  if (nextP.appliedCandidateSnapshots[cid]) continue;
                  const cand = mergeCandidates.find((c) => c.candidateId === cid);
                  if (cand) { const r = adoptMergeCandidate(nextP, cand, { bundle: activeBundle ?? undefined }); if (r.ok) nextP = r.partition; }
                }
                if (nextP !== workbench.entityPartition) applyPartitionUpdate(nextP);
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
              onSelectStep={(step: AdvancedPipelineStep) => void execCommand({ type: 'ADVANCED_GO_TO_STEP', targetStep: step })}
              onUndo={() => void session.undo()} onRedo={() => void session.redo()} onRestartYear={async () => { await session.resetCurrentYear(); }}
              onExportCleanDocx={yearState.step >= 3 ? () => void runFencedExport('docx') : undefined}
              onExportPptx={yearState.step === 4 ? () => void runFencedExport('pptx') : undefined}
              onExportAllZip={yearState.step === 4 ? () => void runFencedExport('zip') : undefined} busyExport={busyExport}
            />
            {yearState.step === 2 ? (
              <ProjectReconcileMatrixView
                ledger={workbench.ledger} partitionState={workbench.entityPartition}
                mergeCandidates={mergeCandidates} arbitrations={workbench.ledger.arbitrations}
                onAdoptCandidate={(cid) => { const c = mergeCandidates.find((x) => x.candidateId === cid); if (c) { const r = adoptMergeCandidate(workbench.entityPartition, c, { bundle: activeBundle ?? undefined }); if (r.ok) applyPartitionUpdate(r.partition); } }}
                onRejectCandidate={(cid) => applyPartitionUpdate({ ...workbench.entityPartition, rejectedCandidateIds: Array.from(new Set([...workbench.entityPartition.rejectedCandidateIds, cid])) })}
                onUnapplyCandidate={(cid) => { const r = revertAdoptedCandidate(workbench.entityPartition, cid, activeBundle ?? undefined); if (r.ok) applyPartitionUpdate(r.partition); }}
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
        ) : null}
      </main>
    </div>
  );
}
export default App;
