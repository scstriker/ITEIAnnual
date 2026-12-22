import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  DEFAULT_NEXT_YEAR_MOTTO,
  type EntityPartitionState,
  type ITEICategoryId,
  type IngestionBundle,
  type IsolatedUploadRecord,
  type MonthlyFileInput,
  type MonthlyReportParsed,
  type OrphanedDraftReference,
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
import { buildSlideDeckFromDocument } from './core/slideDeckModel';
import { exportFinalizedDocx } from './exporters/docxExporter';
import { exportPptxFromSlideDeck } from './exporters/pptxExporter';
import { exportDeliverableBundleZip } from './exporters/zipExporter';
import { computeSourceManifestHash } from './core/accountStore';
import { sanitizeSameOriginAuthPath, type CapturedSessionFence } from './state/sessionFence';
import {
  canExportInWorkflow2026,
  canProceedFromUpload2026,
  type Workflow2026Step,
} from './state/sessionStateMachine';
import { FIXED_YEAR_2026, useAnnualSession } from './state/useAnnualSession';
import {
  DOCX_MIME,
  PPTX_MIME,
  ZIP_MIME,
  buildAllocatedCentiDaysBySpanId,
  buildManifestEntriesByMonth,
  buildSafeExportFilenames,
  computePartitionWorkbenchBundle,
  ensureErrorText,
  formatSessionSummaryLine,
  getBookTotalCentiDays,
  resolveEffectiveMeta,
  triggerBrowserDownload,
} from './state/workbenchHelpers';
import { AppHeader } from './ui/AppHeader';
import {
  LandingCalendarUpload,
  type LandingMonthConflictItem,
  type LandingUnassignedFile,
} from './ui/LandingCalendarUpload';
import {
  ProjectReconcileMatrixView,
  type ManualMergeRequest,
} from './ui/advanced/ProjectReconcileMatrixView';
import { WordFinalizeSplitView } from './ui/advanced/WordFinalizeSplitView';
import { PptDeliverableView } from './ui/advanced/PptDeliverableView';

export { sanitizeSameOriginAuthPath };
export interface AppProps {
  onNavigateToUrl?: (url: string) => void;
}

interface ConflictEntry {
  item: LandingMonthConflictItem;
  incomingReport: MonthlyReportParsed;
  incomingInput?: MonthlyFileInput;
}

interface UnassignedEntry {
  item: LandingUnassignedFile;
  report: MonthlyReportParsed;
  input?: MonthlyFileInput;
}

function computeManifestHashFromReports(reports: ReadonlyArray<MonthlyReportParsed>): string {
  const byMonth: Partial<
    Record<
      number,
      {
        month: number;
        fileHash: string;
        confirmedMonth: number;
        filename: string;
        monthSource: 'sheet_period';
        sourceEmployeeName: string;
        sourceYear: number;
      }
    >
  > = {};
  for (const r of reports) {
    if (!r.isMonthUnassigned && r.month >= 1 && r.month <= 12) {
      byMonth[r.month] = {
        month: r.month,
        fileHash: r.fileHash ?? '',
        confirmedMonth: r.month,
        filename: r.filename,
        monthSource: 'sheet_period',
        sourceEmployeeName: '',
        sourceYear: FIXED_YEAR_2026,
      };
    }
  }
  return computeSourceManifestHash(byMonth);
}

export function App(props: AppProps = {}): JSX.Element {
  const session = useAnnualSession({ onNavigateToUrl: props.onNavigateToUrl });
  const {
    accountScope,
    documentRevision,
    employeeName,
    department,
    isBusy,
    sessionGeneration,
    tabLockStatus,
    captureFence,
    bumpDocumentRevision,
    runSerialOp,
    setHasActiveWork,
  } = session;

  const [step, setStep] = useState<Workflow2026Step>('upload');
  const [confirmedReports, setConfirmedReports] = useState<MonthlyReportParsed[]>([]);
  const [unassignedQueue, setUnassignedQueue] = useState<UnassignedEntry[]>([]);
  const [conflictQueue, setConflictQueue] = useState<ConflictEntry[]>([]);
  const [duplicateFiles, setDuplicateFiles] = useState<DuplicateUploadRecord[]>([]);
  const [isolatedFiles, setIsolatedFiles] = useState<IsolatedUploadRecord[]>([]);
  const [uploadError, setUploadError] = useState<string | null>(null);
  const [actionError, setActionError] = useState<string | null>(null);
  const [isReadingUpload, setIsReadingUpload] = useState(false);
  const [busyExport, setBusyExport] = useState<string | null>(null);
  const [entityPartitionState, setEntityPartitionState] = useState<EntityPartitionState | null>(null);
  const [undoStack, setUndoStack] = useState<EntityPartitionState[]>([]);
  const [pendingImpactConfirm, setPendingImpactConfirm] = useState<{
    message: string;
    run: () => Promise<void>;
  } | null>(null);

  const confirmedReportsRef = useRef<MonthlyReportParsed[]>([]);
  confirmedReportsRef.current = confirmedReports;
  const unassignedQueueRef = useRef<UnassignedEntry[]>([]);
  unassignedQueueRef.current = unassignedQueue;
  const conflictQueueRef = useRef<ConflictEntry[]>([]);
  conflictQueueRef.current = conflictQueue;
  const undoStackRef = useRef<EntityPartitionState[]>([]);
  undoStackRef.current = undoStack;
  const manifestHashRef = useRef<string>('');
  const prevGenerationRef = useRef<number>(sessionGeneration);
  const isBusyRef = useRef<boolean>(isBusy);
  isBusyRef.current = isBusy;

  const updateUnassignedQueue = useCallback(
    (updater: (prev: UnassignedEntry[]) => UnassignedEntry[]) => {
      const next = updater(unassignedQueueRef.current);
      unassignedQueueRef.current = next;
      setUnassignedQueue(next);
    },
    [],
  );

  const updateConflictQueue = useCallback(
    (updater: (prev: ConflictEntry[]) => ConflictEntry[]) => {
      const next = updater(conflictQueueRef.current);
      conflictQueueRef.current = next;
      setConflictQueue(next);
    },
    [],
  );

  const hasManualMerges = useMemo(() => {
    if (undoStack.length > 0) return true;
    if (!entityPartitionState) return false;
    return Object.values(entityPartitionState.entitiesById).some(
      (e) => e.origin === 'manual_merge' || e.memberSpanIds.length > 1,
    );
  }, [entityPartitionState, undoStack.length]);
  const hasManualMergesRef = useRef<boolean>(hasManualMerges);
  hasManualMergesRef.current = hasManualMerges;

  // 会话代次变更（重置、登出、切换账户）时彻底清空内存业务状态与署名之外的队列
  useEffect(() => {
    if (prevGenerationRef.current !== sessionGeneration) {
      prevGenerationRef.current = sessionGeneration;
      setStep('upload');
      confirmedReportsRef.current = [];
      setConfirmedReports([]);
      unassignedQueueRef.current = [];
      setUnassignedQueue([]);
      conflictQueueRef.current = [];
      setConflictQueue([]);
      setDuplicateFiles([]);
      setIsolatedFiles([]);
      setUploadError(null);
      setActionError(null);
      setIsReadingUpload(false);
      setBusyExport(null);
      setEntityPartitionState(null);
      setUndoStack([]);
      setPendingImpactConfirm(null);
      manifestHashRef.current = '';
    }
  }, [sessionGeneration]);

  // 同步 beforeunload 状态（空白页不提示）
  useEffect(() => {
    const active =
      employeeName.trim().length > 0 ||
      department.trim().length > 0 ||
      confirmedReports.length > 0 ||
      unassignedQueue.length > 0 ||
      conflictQueue.length > 0 ||
      hasManualMerges;
    setHasActiveWork(active);
  }, [
    conflictQueue.length,
    confirmedReports.length,
    department,
    employeeName,
    hasManualMerges,
    setHasActiveWork,
    unassignedQueue.length,
  ]);

  const activeBundle = useMemo<IngestionBundle | null>(() => {
    if (confirmedReports.length === 0) return null;
    try {
      return assembleIngestionBundleFromReports(confirmedReports, {
        targetYear: FIXED_YEAR_2026,
      });
    } catch {
      return null;
    }
  }, [confirmedReports]);

  const effectiveMeta = useMemo(
    () =>
      activeBundle
        ? resolveEffectiveMeta(
            activeBundle,
            { year: FIXED_YEAR_2026, employeeName, department, jobTitle: '' },
            FIXED_YEAR_2026,
          )
        : null,
    [activeBundle, department, employeeName],
  );

  const workbench = useMemo(() => {
    if (!activeBundle || !effectiveMeta) return null;
    try {
      return computePartitionWorkbenchBundle({
        accountScope: accountScope || 'local-offline',
        yearKey: 'year:2026',
        year: FIXED_YEAR_2026,
        sessionEpoch: sessionGeneration,
        bundle: activeBundle,
        entityPartition: entityPartitionState,
        meta: effectiveMeta,
        documentRevision,
      });
    } catch {
      return null;
    }
  }, [accountScope, activeBundle, documentRevision, effectiveMeta, entityPartitionState, sessionGeneration]);

  const slideDeck = useMemo(() => {
    if (!workbench || step !== 'ppt') return null;
    return buildSlideDeckFromDocument(workbench.finalizedDocument, {
      pptDensity: 'comprehensive',
      nextYearMotto: DEFAULT_NEXT_YEAR_MOTTO,
      optionsRevision: 0,
    });
  }, [step, workbench]);

  const manifestEntriesByMonth = useMemo(
    () => buildManifestEntriesByMonth(activeBundle, null),
    [activeBundle],
  );
  const allocatedBySpanId = useMemo(
    () => buildAllocatedCentiDaysBySpanId(workbench?.ledger),
    [workbench?.ledger],
  );
  const bookTotalCentiDays = useMemo(
    () => getBookTotalCentiDays(activeBundle),
    [activeBundle],
  );
  const mergeCandidates = workbench?.disambiguation.mergeCandidates ?? [];

  /**
   * 仅当已确认月报清单哈希实际变化时才清空手动合并、撤销历史并递增版本作废旧导出（T05）
   */
  const commitConfirmedReports = useCallback(
    (nextReports: MonthlyReportParsed[]): boolean => {
      const sorted = [...nextReports].sort((a, b) => a.month - b.month);
      // 最终提交前再次执行跨月 fileHash 唯一复核（T02）
      const seenHashes = new Set<string>();
      const uniqueByHash: MonthlyReportParsed[] = [];
      for (const r of sorted) {
        const h = (r.fileHash ?? '').trim();
        if (h && seenHashes.has(h)) {
          continue;
        }
        if (h) seenHashes.add(h);
        uniqueByHash.push(r);
      }

      if (uniqueByHash.length > 0) {
        try {
          assembleIngestionBundleFromReports(uniqueByHash, {
            targetYear: FIXED_YEAR_2026,
          });
        } catch (err) {
          setUploadError(ensureErrorText(err instanceof Error ? err.message : String(err)));
          return false;
        }
      }

      const nextHash = computeManifestHashFromReports(uniqueByHash);
      const changed = nextHash !== manifestHashRef.current;
      confirmedReportsRef.current = uniqueByHash;
      setConfirmedReports(uniqueByHash);

      if (changed) {
        manifestHashRef.current = nextHash;
        setEntityPartitionState(null);
        setUndoStack([]);
        bumpDocumentRevision();
      }
      return true;
    },
    [bumpDocumentRevision],
  );

  const handleUploadFiles = useCallback(
    async (files: MonthlyFileInput[], preCapturedFence?: CapturedSessionFence | null) => {
      if (files.length === 0) return;
      if (preCapturedFence && !preCapturedFence.isValid()) return;

      await runSerialOp(async (ctx) => {
        setUploadError(null);
        // 仅以已确认月报作为 existingReports 基线，避免待确认冲突候选覆盖真正的原文件名（T02）
        const res = await inspectMonthlyUploadBatch(files, {
          selectedYear: FIXED_YEAR_2026,
          existingReports: confirmedReportsRef.current,
          lockedEmployeeName: null,
        });
        if (!ctx.isStillValid() || (preCapturedFence && !preCapturedFence.isValid())) return;

        const inputByHash = new Map<string, MonthlyFileInput>();
        for (const f of files) {
          const bytes = f.buffer instanceof Uint8Array ? f.buffer : new Uint8Array(f.buffer);
          inputByHash.set(computeFileBufferHash(bytes), {
            ...f,
            buffer: new Uint8Array(bytes),
          });
        }

        if (res.isolatedFiles.length > 0) {
          setIsolatedFiles((p) => [...p, ...res.isolatedFiles]);
        }

        const extraDuplicates: DuplicateUploadRecord[] = [];
        const extraConflicts: ConflictEntry[] = [];
        // 全局跨队列 SHA-256 哈希索引（已确认 + 待指派 + 冲突候选），确保重复提示指向真实原文件名
        const knownByHash = new Map<string, { filename: string; month?: number }>();
        for (const r of confirmedReportsRef.current) {
          const h = (r.fileHash ?? '').trim();
          if (h && !knownByHash.has(h)) {
            knownByHash.set(h, { filename: r.filename, month: r.month });
          }
        }
        for (const u of unassignedQueueRef.current) {
          const h = (u.report.fileHash ?? '').trim();
          if (h && !knownByHash.has(h)) {
            knownByHash.set(h, { filename: u.report.filename });
          }
        }
        for (const c of conflictQueueRef.current) {
          const h = (c.incomingReport.fileHash ?? '').trim();
          if (h && !knownByHash.has(h)) {
            // 冲突候选尚未进入已确认月份，不写 month，避免 UI 错提示为“与已确认月份相同”
            knownByHash.set(h, { filename: c.incomingReport.filename });
          }
        }

        const nextConfirmedMap = new Map<number, MonthlyReportParsed>();
        for (const r of confirmedReportsRef.current) {
          nextConfirmedMap.set(r.month, r);
        }

        const newConfirmedList: MonthlyReportParsed[] = [];
        for (const rep of res.acceptedReports) {
          const h = (rep.fileHash ?? '').trim();
          const matched = h ? knownByHash.get(h) : undefined;
          if (matched) {
            extraDuplicates.push({
              filename: rep.filename,
              fileHash: h,
              matchedFilename: matched.filename,
              ...(matched.month !== undefined ? { matchedMonth: matched.month } : {}),
            });
            continue;
          }
          const existing = nextConfirmedMap.get(rep.month);
          if (existing) {
            extraConflicts.push({
              incomingReport: rep,
              incomingInput: h ? inputByHash.get(h) : undefined,
              item: {
                id: `c-${rep.month}-${h || Date.now()}-${extraConflicts.length}`,
                month: rep.month,
                existingFilename: existing.filename,
                incomingFilename: rep.filename,
                existingHash: existing.fileHash,
                incomingHash: h,
                existingPeriodText: existing.periodText,
                incomingPeriodText: rep.periodText,
              },
            });
          } else {
            nextConfirmedMap.set(rep.month, rep);
            newConfirmedList.push(rep);
          }
          if (h) knownByHash.set(h, { filename: rep.filename, month: rep.month });
        }

        const addedUnassigned: UnassignedEntry[] = [];
        if (res.unassignedReports.length > 0) {
          for (let i = 0; i < res.unassignedReports.length; i += 1) {
            const rep = res.unassignedReports[i];
            const h = (rep.fileHash ?? '').trim();
            const matched = h ? knownByHash.get(h) : undefined;
            if (matched) {
              extraDuplicates.push({
                filename: rep.filename,
                fileHash: h,
                matchedFilename: matched.filename,
                ...(matched.month !== undefined ? { matchedMonth: matched.month } : {}),
              });
              continue;
            }
            if (h) knownByHash.set(h, { filename: rep.filename });
            addedUnassigned.push({
              report: rep,
              input: h ? inputByHash.get(h) : undefined,
              item: {
                id: `u-${h || Date.now()}-${unassignedQueueRef.current.length + i}`,
                filename: rep.filename,
                fileHash: h,
                reason: '未识别出明确考评月份，请人工选择 1—12 月或移除。',
                inferredSheetMonth: rep.inferredSheetMonth,
                inferredFilenameMonth: rep.inferredFilenameMonth,
                report: rep,
              },
            });
          }
        }

        const mappedConflicts: ConflictEntry[] = [];
        if (res.monthConflicts.length > 0) {
          for (let i = 0; i < res.monthConflicts.length; i += 1) {
            const c = res.monthConflicts[i];
            const h = (c.incomingReport.fileHash ?? '').trim();
            const matched = h ? knownByHash.get(h) : undefined;
            if (matched) {
              extraDuplicates.push({
                filename: c.incomingReport.filename,
                fileHash: h,
                matchedFilename: matched.filename,
                ...(matched.month !== undefined ? { matchedMonth: matched.month } : {}),
              });
              continue;
            }
            if (h) knownByHash.set(h, { filename: c.incomingReport.filename });
            mappedConflicts.push({
              incomingReport: c.incomingReport,
              incomingInput: h ? inputByHash.get(h) : undefined,
              item: {
                id: `c-${c.month}-${h || Date.now()}-${conflictQueueRef.current.length + i}`,
                month: c.month,
                existingFilename: c.existingReport.filename,
                incomingFilename: c.incomingReport.filename,
                existingHash: c.existingReport.fileHash,
                incomingHash: h,
                existingPeriodText: c.existingReport.periodText,
                incomingPeriodText: c.incomingReport.periodText,
              },
            });
          }
        }

        const rewrittenBatchDuplicates = res.duplicateFiles.map((dup) => {
          const h = (dup.fileHash ?? '').trim();
          const priorMatch = h ? knownByHash.get(h) : undefined;
          if (!priorMatch) return dup;
          return {
            ...dup,
            matchedFilename: priorMatch.filename,
            ...(priorMatch.month !== undefined ? { matchedMonth: priorMatch.month } : { matchedMonth: undefined }),
          };
        });
        if (rewrittenBatchDuplicates.length > 0 || extraDuplicates.length > 0) {
          setDuplicateFiles((p) => [...p, ...rewrittenBatchDuplicates, ...extraDuplicates]);
        }
        if (addedUnassigned.length > 0) {
          updateUnassignedQueue((prev) => [...prev, ...addedUnassigned]);
        }
        if (mappedConflicts.length > 0 || extraConflicts.length > 0) {
          updateConflictQueue((prev) => [...prev, ...mappedConflicts, ...extraConflicts]);
        }

        if (newConfirmedList.length > 0) {
          const nextReportsToCommit = Array.from(nextConfirmedMap.values());
          if (hasManualMergesRef.current) {
            const monthsText = newConfirmedList.map((r) => `${r.month} 月`).join('、');
            setPendingImpactConfirm({
              message: `新增 ${monthsText} 月报将清除当前手动合并与撤销记录（其余月份和署名保留）。确定继续吗？`,
              run: async () => {
                await runSerialOp(async (confirmCtx) => {
                  if (!confirmCtx.isStillValid()) return;
                  commitConfirmedReports(nextReportsToCommit);
                });
              },
            });
          } else {
            commitConfirmedReports(nextReportsToCommit);
          }
        }
      });
    },
    [commitConfirmedReports, runSerialOp],
  );

  const executeRemoveMonth = useCallback(
    async (month: number) => {
      await runSerialOp(async (ctx) => {
        if (!ctx.isStillValid()) return;
        const next = confirmedReportsRef.current.filter((r) => r.month !== month);
        commitConfirmedReports(next);
      });
    },
    [commitConfirmedReports, runSerialOp],
  );

  const handleRemoveMonth = useCallback(
    (month: number) => {
      if (isBusyRef.current) return;
      if (hasManualMergesRef.current) {
        setPendingImpactConfirm({
          message: `移除 ${month} 月月报将清除当前手动合并与撤销记录（其余月份和署名保留）。确定继续吗？`,
          run: () => executeRemoveMonth(month),
        });
        return;
      }
      void executeRemoveMonth(month);
    },
    [executeRemoveMonth],
  );

  const executeAssignUnassigned = useCallback(
    async (id: string, targetMonth: number) => {
      await runSerialOp(async (ctx) => {
        if (!ctx.isStillValid()) return;
        const found = unassignedQueueRef.current.find((u) => u.item.id === id);
        if (!found) return;
        const rebound = rebindParsedReportMonth(found.report, targetMonth, FIXED_YEAR_2026, 'slot');

        // 明确跨年文件不可借人工指派混入 2026（T02）
        if (
          rebound.yearSource &&
          rebound.yearSource !== 'fallback' &&
          rebound.yearHint !== FIXED_YEAR_2026
        ) {
          setIsolatedFiles((prev) => [
            ...prev,
            {
              filename: rebound.filename,
              fileHash: rebound.fileHash,
              reason: 'cross_year',
              detectedYear: rebound.yearHint,
              message: `错误：文件“${rebound.filename}”所属年度为 ${rebound.yearHint} 年，不可指派至 2026 年。`,
            },
          ]);
          updateUnassignedQueue((p) => p.filter((u) => u.item.id !== id));
          return;
        }

        // 全局跨月 SHA-256 去重复核（T02）
        const hash = (rebound.fileHash ?? '').trim();
        const dupInConfirmed = hash
          ? confirmedReportsRef.current.find((r) => r.fileHash === hash)
          : undefined;
        const dupInConflicts = hash
          ? conflictQueueRef.current.find((c) => c.incomingReport.fileHash === hash)
          : undefined;
        if (dupInConfirmed || dupInConflicts) {
          setDuplicateFiles((prev) => [
            ...prev,
            {
              filename: rebound.filename,
              fileHash: hash,
              matchedFilename: dupInConfirmed?.filename ?? dupInConflicts!.incomingReport.filename,
              ...(dupInConfirmed ? { matchedMonth: dupInConfirmed.month } : {}),
            },
          ]);
          updateUnassignedQueue((p) => p.filter((u) => u.item.id !== id));
          return;
        }

        const existing = confirmedReportsRef.current.find((r) => r.month === targetMonth);
        if (existing) {
          updateUnassignedQueue((p) => p.filter((u) => u.item.id !== id));
          updateConflictQueue((p) => [
            ...p,
            {
              incomingReport: rebound,
              incomingInput: found.input,
              item: {
                id: `c-assign-${targetMonth}-${hash || Date.now()}-${p.length}`,
                month: targetMonth,
                existingFilename: existing.filename,
                incomingFilename: rebound.filename,
                existingHash: existing.fileHash,
                incomingHash: hash,
                existingPeriodText: existing.periodText,
                incomingPeriodText: rebound.periodText,
              },
            },
          ]);
          return;
        }

        if (hasManualMergesRef.current) {
          setPendingImpactConfirm({
            message: `将“${rebound.filename}”指派至 ${targetMonth} 月将清除当前手动合并与撤销记录（其余月份和署名保留）。确定继续吗？`,
            run: async () => {
              await runSerialOp(async (confirmCtx) => {
                if (!confirmCtx.isStillValid()) return;
                const ok = commitConfirmedReports([
                  ...confirmedReportsRef.current.filter((r) => r.month !== targetMonth),
                  rebound,
                ]);
                if (ok) {
                  updateUnassignedQueue((p) => p.filter((u) => u.item.id !== id));
                }
              });
            },
          });
          return;
        }

        const ok = commitConfirmedReports([
          ...confirmedReportsRef.current.filter((r) => r.month !== targetMonth),
          rebound,
        ]);
        if (ok) {
          updateUnassignedQueue((p) => p.filter((u) => u.item.id !== id));
        }
      });
    },
    [commitConfirmedReports, runSerialOp, updateConflictQueue, updateUnassignedQueue],
  );

  const handleRemoveUnassignedFile = useCallback(
    (id: string) => {
      void runSerialOp(async (ctx) => {
        if (!ctx.isStillValid()) return;
        updateUnassignedQueue((p) => p.filter((u) => u.item.id !== id));
      });
    },
    [runSerialOp, updateUnassignedQueue],
  );

  const handleResolveMonthConflict = useCallback(
    (conflictId: string, decision: 'keep' | 'replace') => {
      if (isBusyRef.current) return;
      if (decision === 'keep') {
        void runSerialOp(async (ctx) => {
          if (!ctx.isStillValid()) return;
          updateConflictQueue((p) => p.filter((c) => c.item.id !== conflictId));
        });
        return;
      }
      const doReplace = async () => {
        await runSerialOp(async (ctx) => {
          if (!ctx.isStillValid()) return;
          const found = conflictQueueRef.current.find((c) => c.item.id === conflictId);
          if (!found) return;
          const ok = commitConfirmedReports([
            ...confirmedReportsRef.current.filter((r) => r.month !== found.item.month),
            found.incomingReport,
          ]);
          if (ok) {
            updateConflictQueue((p) => p.filter((c) => c.item.id !== conflictId));
          }
        });
      };
      if (hasManualMergesRef.current) {
        const found = conflictQueueRef.current.find((c) => c.item.id === conflictId);
        setPendingImpactConfirm({
          message: `替换 ${found?.item.month ?? ''} 月月报将清除当前手动合并与撤销记录（其余月份和署名保留）。确定继续吗？`,
          run: doReplace,
        });
        return;
      }
      void doReplace();
    },
    [commitConfirmedReports, runSerialOp, updateConflictQueue],
  );

  const handleProceedFromUpload = useCallback(
    (target: 'organize' | 'preview') => {
      void runSerialOp(async (ctx) => {
        if (!ctx.isStillValid()) return;
        const check = canProceedFromUpload2026({
          employeeName,
          validMonthCount: confirmedReportsRef.current.length,
          hasPendingSourceOps:
            unassignedQueueRef.current.length > 0 || conflictQueueRef.current.length > 0,
        });
        if (!check.ok) {
          setUploadError(check.error);
          return;
        }
        setUploadError(null);
        setActionError(null);
        setStep(target);
      });
    },
    [employeeName, runSerialOp],
  );

  const navigateStep = useCallback(
    (target: Workflow2026Step) => {
      void runSerialOp(async (ctx) => {
        if (!ctx.isStillValid()) return;
        setStep(target);
      });
    },
    [runSerialOp],
  );

  const applyPartitionUpdate = useCallback(
    (nextPartition: EntityPartitionState) => {
      void runSerialOp(async (ctx) => {
        if (!ctx.isStillValid()) return;
        if (workbench?.entityPartition) {
          setUndoStack((prev) => [...prev.slice(-29), structuredClone(workbench.entityPartition)]);
        }
        setEntityPartitionState(nextPartition);
        bumpDocumentRevision();
      });
    },
    [bumpDocumentRevision, runSerialOp, workbench?.entityPartition],
  );

  const handleUndo = useCallback(() => {
    void runSerialOp(async (ctx) => {
      if (!ctx.isStillValid()) return;
      const stack = undoStackRef.current;
      if (stack.length === 0) return;
      const restored = stack[stack.length - 1];
      const nextStack = stack.slice(0, -1);
      undoStackRef.current = nextStack;
      setUndoStack(nextStack);
      setEntityPartitionState(restored);
      bumpDocumentRevision();
    });
  }, [bumpDocumentRevision, runSerialOp]);

  const runExport = useCallback(
    async (kind: 'docx' | 'pptx' | 'zip') => {
      if (!workbench) return;
      if (!canExportInWorkflow2026(step, confirmedReportsRef.current.length, employeeName)) {
        setActionError('错误：请先在首屏填写姓名并上传至少 1 份有效 2026 年月报后再导出。');
        return;
      }
      await runSerialOp(async (ctx) => {
        const exportFence = captureFence({ requireDocumentRevision: true });
        setBusyExport(kind === 'docx' ? 'docx-clean' : kind);
        setActionError(null);
        try {
          const names = buildSafeExportFilenames(workbench.finalizedDocument);
          if (kind === 'docx') {
            const bytes = await exportFinalizedDocx(workbench.finalizedDocument);
            const check = session.verifyExportBeforeDownload(exportFence, 'docx', ctx.generation);
            if (!check.ok) {
              if (ctx.isStillValid()) setActionError(ensureErrorText(check.error));
              return;
            }
            triggerBrowserDownload(bytes, names.docx, DOCX_MIME);
          } else {
            const deck = buildSlideDeckFromDocument(workbench.finalizedDocument, {
              pptDensity: 'comprehensive',
              nextYearMotto: DEFAULT_NEXT_YEAR_MOTTO,
              optionsRevision: 0,
            });
            if (kind === 'pptx') {
              const bytes = await exportPptxFromSlideDeck(deck);
              const check = session.verifyExportBeforeDownload(exportFence, 'pptx', ctx.generation);
              if (!check.ok) {
                if (ctx.isStillValid()) setActionError(ensureErrorText(check.error));
                return;
              }
              triggerBrowserDownload(bytes, names.pptx, PPTX_MIME);
            } else {
              const zip = await exportDeliverableBundleZip({
                finalized: workbench.finalizedDocument,
                slideDeck: deck,
                docxFilename: names.docx,
                pptxFilename: names.pptx,
              });
              const check = session.verifyExportBeforeDownload(exportFence, 'zip', ctx.generation);
              if (!check.ok) {
                if (ctx.isStillValid()) setActionError(ensureErrorText(check.error));
                return;
              }
              triggerBrowserDownload(zip.zipBytes, names.zip, ZIP_MIME);
            }
          }
        } catch (err) {
          if (ctx.isStillValid()) {
            setActionError(ensureErrorText(err instanceof Error ? err.message : String(err)));
          }
        } finally {
          if (ctx.isStillValid()) {
            setBusyExport(null);
          }
        }
      });
    },
    [captureFence, employeeName, runSerialOp, session, step, workbench],
  );

  // 未登录鉴权门禁
  if (session.authStatus !== 'authenticated') {
    const checking = session.authStatus === 'checking';
    return (
      <div className="itei-app-shell">
        <AppHeader viewer={session.viewer} />
        <main
          className="itei-dual-main"
          aria-label={
            checking
              ? 'ITEINav 身份认证检测中'
              : session.authStatus === 'service_unavailable'
                ? '认证服务暂不可用'
                : 'ITEINav 统一登录门禁'
          }
        >
          <section className="itei-recovery-panel" role="region" aria-label="登录认证门禁">
            <h2>{checking ? '正在校验登录状态' : '需要完成统一认证登录'}</h2>
            <p>
              {checking
                ? '系统正在验证 ITEINav 身份会话，请稍候。'
                : session.authStatus === 'service_unavailable'
                  ? '错误：认证服务暂时不可用，已保持安全门禁，请稍后重试。'
                  : session.authStatus === 'logged_out'
                    ? '您已安全退出登录，本地会话已清空。'
                    : '错误：当前未登录或会话已失效，请前往统一入口重新登录。'}
            </p>
            <div className="itei-header-banner-actions">
              {session.authStatus === 'service_unavailable' ? (
                <button
                  type="button"
                  className="itei-btn-primary itei-btn-sm"
                  onClick={session.retryHealthProbe}
                >
                  重新验证
                </button>
              ) : !checking ? (
                <button
                  type="button"
                  className="itei-btn-primary itei-btn-sm"
                  onClick={session.navigateToLogin}
                >
                  前往统一登录
                </button>
              ) : null}
            </div>
          </section>
        </main>
      </div>
    );
  }

  // 单工作页独占锁阻断态（T01）
  if (tabLockStatus === 'blocked') {
    return (
      <div className="itei-app-shell">
        <AppHeader
          viewer={session.viewer}
          onLogout={() => void session.handleLogout()}
          isLoggingOut={session.isLoggingOut}
        />
        <main className="itei-dual-main" aria-label="工作页已被占用">
          <section className="itei-recovery-panel" role="alert">
            <h2>当前账户已在其他页面打开</h2>
            <p>为避免文件清单与合并结果互相覆盖，同一浏览器、站点和账户仅允许一个工作页操作。请关闭原工作页后点击“重新进入”。</p>
            <div className="itei-header-banner-actions">
              <button
                type="button"
                className="itei-btn-primary itei-btn-sm"
                onClick={session.retryTabLock}
              >
                重新进入
              </button>
            </div>
          </section>
        </main>
      </div>
    );
  }

  const summaryLine =
    confirmedReports.length > 0 && activeBundle
      ? formatSessionSummaryLine(
          FIXED_YEAR_2026,
          employeeName.trim(),
          activeBundle.coveredMonths.length,
          bookTotalCentiDays,
        )
      : null;

  const canReset =
    employeeName.trim().length > 0 ||
    department.trim().length > 0 ||
    confirmedReports.length > 0 ||
    unassignedQueue.length > 0 ||
    conflictQueue.length > 0 ||
    hasManualMerges;

  return (
    <div className={`itei-app-shell ${step !== 'upload' ? 'is-workbench' : ''}`}>
      <AppHeader
        viewer={session.viewer}
        onLogout={() => void session.handleLogout()}
        isLoggingOut={session.isLoggingOut}
        sessionSummary={summaryLine}
        canReset={canReset}
        isBusy={isBusy}
        onResetSession={() => session.resetInMemorySession()}
      />

      {pendingImpactConfirm ? (
        <div className="itei-header-banner-bar is-warning" role="alertdialog" aria-label="月报变更影响确认">
          <span>{pendingImpactConfirm.message}</span>
          <div className="itei-header-banner-actions">
            <button
              type="button"
              className="itei-btn-primary itei-btn-sm"
              onClick={() => {
                const run = pendingImpactConfirm.run;
                setPendingImpactConfirm(null);
                void run();
              }}
            >
              确认继续
            </button>
            <button
              type="button"
              className="itei-btn-secondary itei-btn-sm"
              onClick={() => setPendingImpactConfirm(null)}
            >
              取消
            </button>
          </div>
        </div>
      ) : null}

      {actionError ? (
        <div className="itei-header-banner-bar is-error" role="alert">
          <span>{ensureErrorText(actionError)}</span>
          <button
            type="button"
            className="itei-btn-secondary itei-btn-sm"
            onClick={() => setActionError(null)}
          >
            关闭
          </button>
        </div>
      ) : null}

      <main className={`itei-dual-main ${step !== 'upload' ? 'is-workbench' : ''}`}>
        {tabLockStatus === 'acquiring' ? (
          <section className="itei-recovery-panel" role="status">
            <h2>正在准备 2026 年度工作台</h2>
            <p>正在获取单页操作权限，请稍候。</p>
          </section>
        ) : step === 'upload' ? (
          <LandingCalendarUpload
            employeeName={employeeName}
            department={department}
            onChangeEmployeeName={session.setEmployeeName}
            onChangeDepartment={session.setDepartment}
            isProcessing={isBusy || isReadingUpload}
            bundle={activeBundle}
            manifestEntriesByMonth={manifestEntriesByMonth}
            bookTotalCentiDays={bookTotalCentiDays}
            duplicateFiles={duplicateFiles}
            isolatedFiles={isolatedFiles}
            unassignedFiles={unassignedQueue.map((u) => u.item)}
            monthConflicts={conflictQueue.map((c) => c.item)}
            uploadError={uploadError}
            hasPendingSourceOps={isBusy}
            hasManualMerges={hasManualMerges}
            onCaptureUploadFence={() => captureFence()}
            onReadingStateChange={setIsReadingUpload}
            onUploadFiles={(files, fence) => void handleUploadFiles(files, fence)}
            onRemoveMonth={handleRemoveMonth}
            onAssignUnassignedFile={(id, targetMonth) => {
              void executeAssignUnassigned(id, targetMonth);
            }}
            onRemoveUnassignedFile={handleRemoveUnassignedFile}
            onResolveMonthConflict={handleResolveMonthConflict}
            onDismissDuplicateNotices={() => setDuplicateFiles([])}
            onDismissIsolatedNotices={() => setIsolatedFiles([])}
            onDismissUploadError={() => setUploadError(null)}
            onGoToOrganize={() => handleProceedFromUpload('organize')}
            onGoToPreview={() => handleProceedFromUpload('preview')}
          />
        ) : step === 'organize' && workbench ? (
          <div className="itei-adv-flow-wrap">
            <div className="itei-flow-subbar">
              <button
                type="button"
                className="itei-q-btn itei-q-btn-sm"
                disabled={isBusy}
                onClick={() => navigateStep('upload')}
              >
                返回上传月报
              </button>
              <button
                type="button"
                className="itei-q-btn itei-q-btn-sm"
                disabled={undoStack.length === 0 || isBusy}
                onClick={handleUndo}
              >
                撤销
              </button>
              <button
                type="button"
                className="itei-q-btn itei-q-btn-sm itei-q-btn-primary"
                disabled={isBusy}
                onClick={() => navigateStep('preview')}
              >
                跳过并预览下载
              </button>
            </div>
            <ProjectReconcileMatrixView
              ledger={workbench.ledger}
              partitionState={workbench.entityPartition}
              mergeCandidates={mergeCandidates}
              arbitrations={workbench.ledger.arbitrations}
              onAdoptCandidate={(cid) => {
                const c = mergeCandidates.find((x) => x.candidateId === cid);
                if (!c) return;
                const r = adoptMergeCandidate(workbench.entityPartition, c, {
                  bundle: activeBundle ?? undefined,
                });
                if (r.ok) applyPartitionUpdate(r.partition);
              }}
              onRejectCandidate={(cid) =>
                applyPartitionUpdate({
                  ...workbench.entityPartition,
                  rejectedCandidateIds: Array.from(
                    new Set([...workbench.entityPartition.rejectedCandidateIds, cid]),
                  ),
                })
              }
              onUnapplyCandidate={(cid) => {
                const r = revertAdoptedCandidate(
                  workbench.entityPartition,
                  cid,
                  activeBundle ?? undefined,
                );
                if (r.ok) applyPartitionUpdate(r.partition);
              }}
              onAdoptAllCandidates={() =>
                applyPartitionUpdate(
                  adoptAllRecommendedCandidates({
                    partition: workbench.entityPartition,
                    candidates: mergeCandidates,
                    bundle: activeBundle ?? undefined,
                  }).partition,
                )
              }
              onSelectArbitrationOption={(aid, oid) => {
                if (!activeBundle) return;
                const u = selectPartitionArbitrationOption({
                  partition: workbench.entityPartition,
                  arbitrations: workbench.ledger.arbitrations,
                  selectedOptions: {},
                  confirmedArbitrations: {},
                  arbitrationId: aid,
                  optionId: oid,
                  bundle: activeBundle,
                });
                applyPartitionUpdate(u.partition);
              }}
              onMergeEntities={(req: ManualMergeRequest) => {
                if (!activeBundle) return false;
                const r = manualMergeEntities(workbench.entityPartition, req.entityIds, activeBundle, {
                  targetCanonicalName: req.targetCanonicalName,
                  targetShortCode: req.targetShortCode,
                  targetCategoryId: req.targetCategoryId,
                });
                if (r.ok) {
                  applyPartitionUpdate(r.partition);
                  return true;
                }
                if (r.error) setActionError(ensureErrorText(r.error));
                return false;
              }}
              onUnmergeEntity={(eid) => {
                if (!activeBundle) return;
                const r = unmergeEntityToAtomicSpans(
                  workbench.entityPartition,
                  eid,
                  activeBundle,
                );
                if (r.ok) applyPartitionUpdate(r.partition);
              }}
              onRenameEntity={(eid, canonicalName, shortCode) =>
                applyPartitionUpdate(
                  renameEntity(workbench.entityPartition, eid, { canonicalName, shortCode }),
                )
              }
              onChangeEntityCategory={(eid, catId: ITEICategoryId) =>
                applyPartitionUpdate(
                  changeEntityCategory(
                    workbench.entityPartition,
                    eid,
                    catId,
                    activeBundle ?? undefined,
                  ),
                )
              }
              onProceedToWord={() => navigateStep('preview')}
            />
          </div>
        ) : step === 'preview' && workbench ? (
          <div className="itei-adv-flow-wrap">
            <div className="itei-flow-subbar">
              <button
                type="button"
                className="itei-q-btn itei-q-btn-sm"
                disabled={isBusy}
                onClick={() => navigateStep('upload')}
              >
                返回上传月报
              </button>
              <button
                type="button"
                className="itei-q-btn itei-q-btn-sm"
                disabled={isBusy}
                onClick={() => navigateStep('organize')}
              >
                整理工作
              </button>
              <button
                type="button"
                className="itei-q-btn itei-q-btn-sm"
                disabled={isBusy}
                onClick={() => navigateStep('ppt')}
              >
                预览 PPT
              </button>
              <button
                type="button"
                className="itei-q-btn itei-q-btn-sm itei-q-btn-primary"
                disabled={isBusy || busyExport !== null}
                onClick={() => void runExport('docx')}
              >
                {busyExport === 'docx-clean' ? '正在生成 Word...' : '下载 Word (.docx)'}
              </button>
            </div>
            <WordFinalizeSplitView
              finalized={workbench.finalizedDocument}
              sourceSpanIndex={activeBundle?.sourceSpanIndex ?? null}
              manifestEntriesByMonth={manifestEntriesByMonth}
              allocatedCentiDaysBySpanId={allocatedBySpanId}
              orphanedDraftsBySegmentId={workbench.orphanedBySegmentId}
              workspaceKey={`${accountScope ?? ''}:year:2026:e${sessionGeneration}`}
              canUndo={undoStack.length > 0}
              canRedo={false}
              onCommitSegmentText={() => {}}
              onRestoreSegmentAuto={() => {}}
              onApplyOrphanDraft={(_segId: string, _draft: OrphanedDraftReference) => {}}
              onUndo={handleUndo}
              onBackToStep2={() => navigateStep('organize')}
              onExportDocx={() => void runExport('docx')}
              onConfirmFinalizePpt={() => navigateStep('ppt')}
              isBusy={isBusy || busyExport !== null}
              errorMessage={actionError}
            />
          </div>
        ) : step === 'ppt' && workbench && slideDeck ? (
          <div className="itei-adv-flow-wrap">
            <div className="itei-flow-subbar">
              <button
                type="button"
                className="itei-q-btn itei-q-btn-sm"
                disabled={isBusy}
                onClick={() => navigateStep('upload')}
              >
                返回上传月报
              </button>
            </div>
            <PptDeliverableView
              deck={slideDeck}
              density="comprehensive"
              nextYearMotto={DEFAULT_NEXT_YEAR_MOTTO}
              isCompiling={false}
              busyExport={busyExport}
              errorMessage={actionError}
              onChangeDensity={() => {}}
              onChangeMotto={() => {}}
              onBackToWord={() => navigateStep('preview')}
              onExportPptx={() => void runExport('pptx')}
              onExportCleanDocx={() => void runExport('docx')}
              onExportAllZip={() => void runExport('zip')}
            />
          </div>
        ) : (
          <section className="itei-recovery-panel" role="alert">
            <h2>当前未上传有效月报</h2>
            <p>请返回上传页添加至少 1 份 2026 年月报文件。</p>
            <button
              type="button"
              className="itei-btn-primary itei-btn-sm"
              onClick={() => navigateStep('upload')}
            >
              返回上传月报
            </button>
          </section>
        )}
      </main>
    </div>
  );
}

export default App;
