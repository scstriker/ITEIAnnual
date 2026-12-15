declare const __ITEI_CANVAS_STANDALONE__: boolean;
import React, { useCallback, useEffect, useState } from 'react';
import JSZip from 'jszip';
import {
  IconAlertCircle,
  IconChecks,
  IconFileSpreadsheet,
  IconFileWord,
  IconLayoutSidebarRight,
  IconPresentation,
  IconX,
} from '@tabler/icons-react';
import {
  ITEI_CATEGORIES,
  type CanonicalAnnualLedger,
  type DisambiguationResult,
  type IngestionBundle,
  type ITEICategoryId,
  type LlmDisambiguationPatch,
  type LlmSynthesisPatch,
  type MonthlyFileInput,
  type PriorDocxBaseline,
  type RevisionSegment,
  type UserMetaSupplement,
} from './core/contract';
import {
  recomputeLedgerWithArbitrations,
  runAnnualSynthesisPipeline,
} from './core/pipeline';
import { applyLlmDisambiguationPatch } from './core/disambiguate';
import { loadBuiltinDemoMonthlyFiles } from './core/demoDataset';
import { exportAnnualXlsx } from './exporters/xlsxExporter';
import { exportAnnualDocx } from './exporters/docxExporter';
import { exportAnnualPptx } from './exporters/pptxExporter';
import { AppHeader } from './ui/AppHeader';
import { EmptyImportLanding } from './ui/EmptyImportLanding';
import { WorkbenchSidebar, type SidebarTab } from './ui/WorkbenchSidebar';
import { AssessmentWordView, type EditableDocField } from './ui/AssessmentWordView';
import { ExcelLedgerInlinePreview, PptxDeckInlinePreview } from './ui/SlideAndLedgerPreview';
import { inferMonthFromFilename } from './ui/labels';

type CanvasView = 'word' | 'excel' | 'pptx';

function triggerBrowserDownload(bytes: Uint8Array, filename: string, mimeType: string): void {
  const blob = new Blob([new Uint8Array(bytes)], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = filename;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

function shouldProbeWorkerApi(): boolean {
  if (typeof window === 'undefined') return false;
  const proto = window.location?.protocol ?? '';
  const host = window.location?.hostname ?? '';
  if (proto !== 'https:' && proto !== 'http:') return false;
  return host.endsWith('sensor-cloud.org');
}

function deduplicateMonthlyFiles(
  existing: MonthlyFileInput[],
  incoming: MonthlyFileInput[],
): MonthlyFileInput[] {
  const result = [...existing];
  for (const file of incoming) {
    const incomingMonth = inferMonthFromFilename(file.filename);
    const matchIdx = result.findIndex((item) => {
      if (item.filename === file.filename) return true;
      if (incomingMonth !== null) {
        return inferMonthFromFilename(item.filename) === incomingMonth;
      }
      return false;
    });
    if (matchIdx >= 0) {
      result[matchIdx] = file;
    } else {
      result.push(file);
    }
  }
  return result;
}

function getInitialTheme(): 'light' | 'dark' {
  if (typeof window === 'undefined') return 'light';
  try {
    const saved = window.localStorage?.getItem('itei-theme');
    if (saved === 'dark' || saved === 'light') return saved;
  } catch {
    // ignore storage errors
  }
  return 'light';
}

export function App(): JSX.Element {
  const [theme, setTheme] = useState<'light' | 'dark'>(getInitialTheme);
  const [sidebarTab, setSidebarTab] = useState<SidebarTab>('data');
  const [canvasView, setCanvasView] = useState<CanvasView>('word');
  const [inspectorOpen, setInspectorOpen] = useState<boolean>(true);
  const [isExportOpen, setIsExportOpen] = useState<boolean>(false);

  const [monthlyFiles, setMonthlyFiles] = useState<MonthlyFileInput[]>([]);
  const [priorFileName, setPriorFileName] = useState<string | null>(null);
  const [priorBuffer, setPriorBuffer] = useState<Uint8Array | null>(null);
  const [meta, setMeta] = useState<UserMetaSupplement>({
    year: 2026,
    employeeName: '',
    department: '传感与仪器中心',
    jobTitle: '工程师',
  });

  const [bundle, setBundle] = useState<IngestionBundle | null>(null);
  const [priorBaseline, setPriorBaseline] = useState<PriorDocxBaseline | null>(null);
  const [baseDisambiguation, setBaseDisambiguation] = useState<DisambiguationResult | null>(null);
  const [disambiguation, setDisambiguation] = useState<DisambiguationResult | null>(null);
  const [selectedOptions, setSelectedOptions] = useState<Record<string, string>>({});
  const [userDisambigPatches, setUserDisambigPatches] = useState<LlmDisambiguationPatch[]>([]);
  const [llmDisambigPatch, setLlmDisambigPatch] = useState<LlmDisambiguationPatch | null>(null);
  const [llmSynthPatch, setLlmSynthPatch] = useState<LlmSynthesisPatch | null>(null);
  const [ledger, setLedger] = useState<CanonicalAnnualLedger | null>(null);

  const [isProcessing, setIsProcessing] = useState(false);
  const [busyExport, setBusyExport] = useState<string | null>(null);
  const [llmStatus, setLlmStatus] = useState<'offline' | 'ready' | 'running'>('offline');
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [toastMessage, setToastMessage] = useState<string | null>(null);

  useEffect(() => {
    if (typeof document !== 'undefined') {
      document.documentElement.setAttribute('data-theme', theme);
    }
    try {
      window.localStorage?.setItem('itei-theme', theme);
    } catch {
      // ignore storage errors
    }
  }, [theme]);

  useEffect(() => {
    if (!toastMessage) return;
    const timer = setTimeout(() => setToastMessage(null), 5000);
    return () => clearTimeout(timer);
  }, [toastMessage]);

  useEffect(() => {
    if (__ITEI_CANVAS_STANDALONE__ || !shouldProbeWorkerApi()) return;
    let cancelled = false;
    fetch('./api/annual/health')
      .then(async (res) => {
        if (!res.ok) return;
        const data = (await res.json()) as { llmConfigured?: boolean; activeProvider?: string };
        if (
          !cancelled &&
          (data.llmConfigured ||
            (data.activeProvider && data.activeProvider !== 'offline-deterministic'))
        ) {
          setLlmStatus('ready');
        }
      })
      .catch(() => {});
    return () => {
      cancelled = true;
    };
  }, []);

  const applyAllPatches = useCallback(
    (
      rawDis: DisambiguationResult,
      llmPatch: LlmDisambiguationPatch | null,
      manualPatches: LlmDisambiguationPatch[],
    ) => {
      let cur = rawDis;
      if (llmPatch) cur = applyLlmDisambiguationPatch(cur, llmPatch);
      for (const mp of manualPatches) {
        cur = applyLlmDisambiguationPatch(cur, mp);
      }
      return cur;
    },
    [],
  );

  const ingestAndBuild = useCallback(
    async (
      nextFiles: MonthlyFileInput[],
      nextPriorBuf: Uint8Array | null,
      metaHint: UserMetaSupplement,
      patchesOverride?: LlmDisambiguationPatch[],
    ) => {
      setErrorMessage(null);
      if (nextFiles.length === 0) {
        setMonthlyFiles([]);
        setBundle(null);
        setBaseDisambiguation(null);
        setDisambiguation(null);
        setLedger(null);
        return;
      }
      setIsProcessing(true);
      try {
        const activePatches = patchesOverride ?? userDisambigPatches;
        const state = await runAnnualSynthesisPipeline({
          monthlyFiles: nextFiles,
          priorDocxBuffer: nextPriorBuf,
          metaOverrides: metaHint,
          llmDisambiguationPatch: llmDisambigPatch,
          llmSynthesisPatch: llmSynthPatch,
        });
        const patchedDis = applyAllPatches(state.disambiguation, null, activePatches);
        const initSelections: Record<string, string> = {};
        for (const arb of patchedDis.arbitrations) {
          initSelections[arb.id] =
            selectedOptions[arb.id] || arb.selectedOptionId || arb.recommendedOptionId;
        }
        const rebuiltLedger = recomputeLedgerWithArbitrations({
          bundle: state.bundle,
          disambiguation: patchedDis,
          meta: state.resolvedMeta,
          priorBaseline: state.priorBaseline,
          selectedOptions: initSelections,
          llmSynthesisPatch: llmSynthPatch,
        });
        setMonthlyFiles(nextFiles);
        setBundle(state.bundle);
        setPriorBaseline(state.priorBaseline);
        setBaseDisambiguation(state.disambiguation);
        setDisambiguation(patchedDis);
        setMeta(state.resolvedMeta);
        setSelectedOptions(initSelections);
        setLedger(rebuiltLedger);
      } catch (err) {
        setErrorMessage(err instanceof Error ? err.message : '月度考评表解析失败，请检查文件格式');
      } finally {
        setIsProcessing(false);
      }
    },
    [applyAllPatches, llmDisambigPatch, llmSynthPatch, selectedOptions, userDisambigPatches],
  );

  const handleUploadMonthly = useCallback(
    async (incoming: MonthlyFileInput[]) => {
      const mergedList = deduplicateMonthlyFiles(monthlyFiles, incoming);
      await ingestAndBuild(mergedList, priorBuffer, meta);
      setToastMessage(`已载入 ${incoming.length} 份月报，当前共 ${mergedList.length} 份。`);
    },
    [monthlyFiles, priorBuffer, meta, ingestAndBuild],
  );

  const handleRemoveMonthlyFile = useCallback(
    async (index: number) => {
      const nextFiles = monthlyFiles.filter((_, idx) => idx !== index);
      await ingestAndBuild(nextFiles, priorBuffer, meta);
      setToastMessage(nextFiles.length > 0 ? '已移除该月报文件并重算年度汇总。' : '已移除全部月报文件。');
    },
    [monthlyFiles, priorBuffer, meta, ingestAndBuild],
  );

  const handleLoadDemoSample = useCallback(async () => {
    const demoFiles = loadBuiltinDemoMonthlyFiles();
    setUserDisambigPatches([]);
    await ingestAndBuild(
      demoFiles,
      priorBuffer,
      {
        ...meta,
        year: 2026,
        employeeName: '',
        department: '传感与仪器中心',
        jobTitle: '工程师',
      },
      [],
    );
    setCanvasView('word');
    setToastMessage('已载入 1–10 月示例数据，可在左侧核对工时或在右侧直接审阅导出。');
  }, [ingestAndBuild, priorBuffer, meta]);

  const handleUploadPriorDocx = useCallback(
    async (name: string, buf: Uint8Array) => {
      setErrorMessage(null);
      setPriorFileName(name);
      setPriorBuffer(buf);
      if (monthlyFiles.length === 0) {
        setToastMessage(`已附带上年度考核表《${name}》，请继续导入本年度月报。`);
        return;
      }
      await ingestAndBuild(monthlyFiles, buf, meta);
      setToastMessage(`已应用上年度考核表《${name}》基线信息。`);
    },
    [monthlyFiles, meta, ingestAndBuild],
  );

  const handleChangeMeta = useCallback(
    (nextMeta: UserMetaSupplement) => {
      setMeta(nextMeta);
      if (bundle && disambiguation) {
        const nextLedger = recomputeLedgerWithArbitrations({
          bundle,
          disambiguation,
          meta: nextMeta,
          priorBaseline,
          selectedOptions,
          llmSynthesisPatch: llmSynthPatch,
        });
        setLedger(nextLedger);
      } else {
        setLedger((prev) =>
          prev
            ? {
                ...prev,
                meta: nextMeta,
                document: {
                  ...prev.document,
                  coverYear: nextMeta.year,
                  employeeName: nextMeta.employeeName,
                  department: nextMeta.department,
                  jobTitle: nextMeta.jobTitle,
                },
              }
            : prev,
        );
      }
    },
    [bundle, disambiguation, priorBaseline, selectedOptions, llmSynthPatch],
  );

  const rebuildFromManualPatches = useCallback(
    (nextPatches: LlmDisambiguationPatch[], notice: string) => {
      if (!bundle || !baseDisambiguation) return;
      setUserDisambigPatches(nextPatches);
      const nextDis = applyAllPatches(baseDisambiguation, llmDisambigPatch, nextPatches);
      setDisambiguation(nextDis);
      const nextLedger = recomputeLedgerWithArbitrations({
        bundle,
        disambiguation: nextDis,
        meta,
        priorBaseline,
        selectedOptions,
        llmSynthesisPatch: llmSynthPatch,
      });
      setLedger(nextLedger);
      setToastMessage(notice);
    },
    [
      bundle,
      baseDisambiguation,
      applyAllPatches,
      llmDisambigPatch,
      meta,
      priorBaseline,
      selectedOptions,
      llmSynthPatch,
    ],
  );

  const handleManualMerge = useCallback(
    (sourceProjectIds: string[], targetCanonicalName: string, primaryCategoryId: ITEICategoryId) => {
      rebuildFromManualPatches(
        [
          ...userDisambigPatches,
          {
            merges: [
              {
                sourceProjectIds,
                targetCanonicalName,
                primaryCategoryId,
                rationale: '用户在项目台账中手动确认合并',
              },
            ],
          },
        ],
        `已将 ${sourceProjectIds.length} 项项目合并为「${targetCanonicalName}」。`,
      );
    },
    [userDisambigPatches, rebuildFromManualPatches],
  );

  const handleManualRename = useCallback(
    (projectId: string, canonicalName: string, shortCode?: string) => {
      rebuildFromManualPatches(
        [...userDisambigPatches, { renames: [{ projectId, canonicalName, shortCode }] }],
        `已更新项目名称为「${canonicalName}」。`,
      );
    },
    [userDisambigPatches, rebuildFromManualPatches],
  );

  const handleManualRecategorize = useCallback(
    (projectId: string, newCategoryId: ITEICategoryId) => {
      const target = ledger?.projects.find((p) => p.projectId === projectId);
      if (!target) return;
      rebuildFromManualPatches(
        [
          ...userDisambigPatches,
          {
            merges: [
              {
                sourceProjectIds: [projectId],
                targetCanonicalName: target.canonicalName,
                shortCode: target.shortCode,
                primaryCategoryId: newCategoryId,
                rationale: '用户在项目台账中调整所属业务类别',
              },
            ],
          },
        ],
        `已将「${target.canonicalName}」调整至新业务类别。`,
      );
    },
    [ledger, userDisambigPatches, rebuildFromManualPatches],
  );

  const handleUndoProjectPatch = useCallback(() => {
    if (userDisambigPatches.length === 0) return;
    rebuildFromManualPatches(userDisambigPatches.slice(0, -1), '已撤销最近一次项目调整。');
  }, [userDisambigPatches, rebuildFromManualPatches]);

  const handleSelectArbitration = useCallback(
    (arbitrationId: string, optionId: string) => {
      if (!bundle || !disambiguation) return;
      const nextSelections = { ...selectedOptions, [arbitrationId]: optionId };
      setSelectedOptions(nextSelections);
      const nextLedger = recomputeLedgerWithArbitrations({
        bundle,
        disambiguation,
        meta,
        priorBaseline,
        selectedOptions: nextSelections,
        llmSynthesisPatch: llmSynthPatch,
      });
      setLedger(nextLedger);
    },
    [bundle, disambiguation, meta, priorBaseline, selectedOptions, llmSynthPatch],
  );

  const handleAcceptAllRecommended = useCallback(() => {
    if (!bundle || !disambiguation || !ledger) return;
    const rec: Record<string, string> = {};
    for (const arb of ledger.arbitrations) {
      rec[arb.id] = arb.recommendedOptionId;
    }
    setSelectedOptions(rec);
    const nextLedger = recomputeLedgerWithArbitrations({
      bundle,
      disambiguation,
      meta,
      priorBaseline,
      selectedOptions: rec,
      llmSynthesisPatch: llmSynthPatch,
    });
    setLedger(nextLedger);
    setToastMessage(`已采用全部 ${ledger.arbitrations.length} 项推荐核对方案。`);
  }, [bundle, disambiguation, ledger, meta, priorBaseline, llmSynthPatch]);

  const handleExportWorkspaceJson = useCallback(() => {
    if (!ledger) return;
    const snapshot = JSON.stringify(
      {
        version: 2,
        ledger,
        bundle,
        baseDisambiguation,
        disambiguation,
        selectedOptions,
        userDisambigPatches,
      },
      null,
      2,
    );
    const bytes = new TextEncoder().encode(snapshot);
    triggerBrowserDownload(
      bytes,
      `${ledger.meta.employeeName || '年度总结'}_${ledger.meta.year}_工作台快照.json`,
      'application/json',
    );
    setToastMessage('已保存工作台快照，可在任意浏览器恢复审阅进度。');
  }, [ledger, bundle, baseDisambiguation, disambiguation, selectedOptions, userDisambigPatches]);

  const handleImportWorkspaceJson = useCallback((jsonText: string) => {
    try {
      const parsed = JSON.parse(jsonText) as {
        version?: number;
        ledger?: CanonicalAnnualLedger;
        bundle?: IngestionBundle | null;
        baseDisambiguation?: DisambiguationResult | null;
        disambiguation?: DisambiguationResult | null;
        selectedOptions?: Record<string, string>;
        userDisambigPatches?: LlmDisambiguationPatch[];
      };
      if (!parsed?.ledger?.document || !parsed?.ledger?.categories) {
        setErrorMessage('快照文件缺少年度汇总结构，请检查文件是否完整');
        return;
      }
      setLedger(parsed.ledger);
      setMeta(parsed.ledger.meta);
      if (parsed.bundle && parsed.disambiguation) {
        setBundle(parsed.bundle);
        setBaseDisambiguation(parsed.baseDisambiguation ?? parsed.disambiguation);
        setDisambiguation(parsed.disambiguation);
        setSelectedOptions(parsed.selectedOptions ?? {});
        setUserDisambigPatches(parsed.userDisambigPatches ?? []);
      } else {
        setBundle(null);
        setBaseDisambiguation(null);
        setDisambiguation(null);
      }
      setCanvasView('word');
      setErrorMessage(null);
      setToastMessage(`已恢复「${parsed.ledger.meta.employeeName || '考核人'}」的工作台进度。`);
    } catch {
      setErrorMessage('快照 JSON 格式无效，请确认文件未损坏后重试');
    }
  }, []);

  const handleResetWorkspace = useCallback(() => {
    setMonthlyFiles([]);
    setPriorFileName(null);
    setPriorBuffer(null);
    setBundle(null);
    setPriorBaseline(null);
    setBaseDisambiguation(null);
    setDisambiguation(null);
    setSelectedOptions({});
    setUserDisambigPatches([]);
    setLedger(null);
    setIsExportOpen(false);
    setErrorMessage(null);
    setToastMessage('已清空工作台。');
  }, []);

  const handleTriggerLlmEnhance = useCallback(async () => {
    if (__ITEI_CANVAS_STANDALONE__) return;
    if (!bundle || !disambiguation || !ledger || llmStatus === 'running') return;
    setLlmStatus('running');
    setErrorMessage(null);
    try {
      const disRes = await fetch('./api/annual/disambiguate', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          year: ledger.meta.year,
          clusters: disambiguation.clusters.map((c) => ({
            projectId: c.projectId,
            canonicalName: c.canonicalName,
            primaryCategoryId: c.primaryCategoryId,
            aliases: c.aliases,
            sampleTexts: c.actualSpans.slice(0, 4).map((s) => s.cleanedText),
            months: Array.from(new Set(c.actualSpans.map((s) => s.month))),
          })),
        }),
      });
      let nextDisPatch = llmDisambigPatch;
      if (disRes.ok) {
        nextDisPatch = (await disRes.json()) as LlmDisambiguationPatch;
        setLlmDisambigPatch(nextDisPatch);
      }

      const synRes = await fetch('./api/annual/synthesize', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          year: ledger.meta.year,
          employeeName: ledger.meta.employeeName,
          department: ledger.meta.department,
          totalAnnualDays: ledger.totalAnnualDays,
          categories: ITEI_CATEGORIES.map((cat) => ({
            categoryId: cat.id,
            categoryName: cat.name,
            reconciledDays: ledger.categories[cat.id].reconciledDays,
            projects: ledger.categories[cat.id].projects.map((p) => ({
              projectId: p.projectId,
              canonicalName: p.canonicalName,
              shortCode: p.shortCode,
              activeMonths: p.activeMonths,
              startPhase: p.startPhase,
              currentPhase: p.currentPhase,
              totalDays: p.totalDays,
              monthlySummaries: Object.values(p.monthlyMatrix)
                .filter((m) => m.active)
                .map((m) => ({ month: m.month, text: m.summaryText })),
            })),
          })),
        }),
      });
      let nextSynPatch = llmSynthPatch;
      if (synRes.ok) {
        nextSynPatch = (await synRes.json()) as LlmSynthesisPatch;
        setLlmSynthPatch(nextSynPatch);
      }

      const rebuilt = await runAnnualSynthesisPipeline({
        monthlyFiles,
        priorDocxBuffer: priorBuffer,
        metaOverrides: meta,
        selectedArbitrationOptions: selectedOptions,
        llmDisambiguationPatch: nextDisPatch,
        llmSynthesisPatch: nextSynPatch,
      });
      const patchedDis = applyAllPatches(rebuilt.disambiguation, null, userDisambigPatches);
      setDisambiguation(patchedDis);
      setLedger(
        recomputeLedgerWithArbitrations({
          bundle: rebuilt.bundle,
          disambiguation: patchedDis,
          meta: rebuilt.resolvedMeta,
          priorBaseline: rebuilt.priorBaseline,
          selectedOptions,
          llmSynthesisPatch: nextSynPatch,
        }),
      );
      setLlmStatus('ready');
      setToastMessage('智能润色已完成并同步更新成稿。');
    } catch (err) {
      setErrorMessage(err instanceof Error ? `智能润色调用失败（${err.message}）` : '智能润色调用失败');
      setLlmStatus('offline');
    }
  }, [
    bundle,
    disambiguation,
    ledger,
    llmStatus,
    llmDisambigPatch,
    llmSynthPatch,
    monthlyFiles,
    priorBuffer,
    meta,
    selectedOptions,
    applyAllPatches,
    userDisambigPatches,
  ]);

  const handleUpdateSegment = useCallback(
    (segmentId: string, patch: Partial<Pick<RevisionSegment, 'mode' | 'customText'>>) => {
      setLedger((prev) => {
        if (!prev) return prev;
        const nextSegments = { ...prev.document.categorySegments };
        for (const cat of ITEI_CATEGORIES) {
          nextSegments[cat.id] = (nextSegments[cat.id] ?? []).map((seg) =>
            seg.segmentId === segmentId ? { ...seg, ...patch } : seg,
          );
        }
        return {
          ...prev,
          document: {
            ...prev.document,
            categorySegments: nextSegments,
          },
        };
      });
    },
    [],
  );

  const handleUpdateDocField = useCallback((field: EditableDocField, value: string) => {
    setLedger((prev) => {
      if (!prev) return prev;
      return {
        ...prev,
        document: {
          ...prev.document,
          [field]: value,
        },
      };
    });
  }, []);

  const handleAcceptAllRevisions = useCallback(() => {
    setLedger((prev) => {
      if (!prev) return prev;
      const nextSegments = { ...prev.document.categorySegments };
      for (const cat of ITEI_CATEGORIES) {
        nextSegments[cat.id] = (nextSegments[cat.id] ?? []).map((seg) =>
          seg.mode === 'pending' ? { ...seg, mode: 'accepted' } : seg,
        );
      }
      return {
        ...prev,
        document: {
          ...prev.document,
          categorySegments: nextSegments,
        },
      };
    });
    setToastMessage('已将全部段落标记为已审阅。');
  }, []);

  const baseFileStem = ledger
    ? `${ledger.meta.employeeName || '考核人'}${ledger.meta.year}年度`
    : '仪综所年度总结';

  const handleExportXlsx = useCallback(async () => {
    if (!ledger) return;
    setBusyExport('xlsx');
    try {
      const bytes = await exportAnnualXlsx(ledger);
      triggerBrowserDownload(
        bytes,
        '年度总结.xlsx',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      );
      setToastMessage('导出完成：年度总结.xlsx');
    } finally {
      setBusyExport(null);
    }
  }, [ledger]);

  const handleExportCleanDocx = useCallback(async () => {
    if (!ledger) return;
    setBusyExport('docx-clean');
    try {
      const bytes = await exportAnnualDocx(ledger, { trackChangesMode: false });
      triggerBrowserDownload(
        bytes,
        `${baseFileStem}年终总结_正式清稿.docx`,
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      );
      setToastMessage(`导出完成：${baseFileStem}年终总结_正式清稿.docx`);
    } finally {
      setBusyExport(null);
    }
  }, [ledger, baseFileStem]);

  const handleExportTrackDocx = useCallback(async () => {
    if (!ledger) return;
    setBusyExport('docx-track');
    try {
      const bytes = await exportAnnualDocx(ledger, { trackChangesMode: true });
      triggerBrowserDownload(
        bytes,
        `${baseFileStem}年终总结_修订溯源版.docx`,
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      );
      setToastMessage(`导出完成：${baseFileStem}年终总结_修订溯源版.docx`);
    } finally {
      setBusyExport(null);
    }
  }, [ledger, baseFileStem]);

  const handleExportPptx = useCallback(async () => {
    if (!ledger) return;
    setBusyExport('pptx');
    try {
      const bytes = await exportAnnualPptx(ledger);
      triggerBrowserDownload(
        bytes,
        `${baseFileStem}述职报告.pptx`,
        'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      );
      setToastMessage(`导出完成：${baseFileStem}述职报告.pptx`);
    } finally {
      setBusyExport(null);
    }
  }, [ledger, baseFileStem]);

  const handleExportAllZip = useCallback(async () => {
    if (!ledger) return;
    setBusyExport('zip');
    try {
      const [xlsxBytes, cleanDocxBytes, trackDocxBytes, pptxBytes] = await Promise.all([
        exportAnnualXlsx(ledger),
        exportAnnualDocx(ledger, { trackChangesMode: false }),
        exportAnnualDocx(ledger, { trackChangesMode: true }),
        exportAnnualPptx(ledger),
      ]);
      const zip = new JSZip();
      zip.file('年度总结.xlsx', xlsxBytes);
      zip.file(`${baseFileStem}年终总结_正式清稿.docx`, cleanDocxBytes);
      zip.file(`${baseFileStem}年终总结_修订溯源版.docx`, trackDocxBytes);
      zip.file(`${baseFileStem}述职报告.pptx`, pptxBytes);
      const zipBytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
      triggerBrowserDownload(zipBytes, `${baseFileStem}年度总结四件套.zip`, 'application/zip');
      setToastMessage(`导出完成：${baseFileStem}年度总结四件套.zip`);
    } finally {
      setBusyExport(null);
    }
  }, [ledger, baseFileStem]);

  return (
    <div className="itei-app-shell">
      <AppHeader
        ledger={ledger}
        theme={theme}
        onToggleTheme={() => setTheme((t) => (t === 'dark' ? 'light' : 'dark'))}
        llmStatus={llmStatus}
        onTriggerLlmEnhance={llmStatus === 'ready' ? handleTriggerLlmEnhance : undefined}
        onExportWorkspaceJson={handleExportWorkspaceJson}
        isExportOpen={isExportOpen}
        onToggleExport={() => setIsExportOpen((v) => !v)}
        onExportXlsx={handleExportXlsx}
        onExportCleanDocx={handleExportCleanDocx}
        onExportTrackChangesDocx={handleExportTrackDocx}
        onExportPptx={handleExportPptx}
        onExportAllZip={handleExportAllZip}
        busyExport={busyExport}
      />

      {errorMessage ? (
        <div className="itei-notice-bar itei-notice-error" role="alert">
          <span className="itei-notice-text">
            <IconAlertCircle size={16} stroke={2} aria-hidden="true" />
            <span>错误：{errorMessage}</span>
          </span>
          <button
            type="button"
            className="itei-icon-btn"
            aria-label="关闭错误提示"
            onClick={() => setErrorMessage(null)}
          >
            <IconX size={15} stroke={2} aria-hidden="true" />
          </button>
        </div>
      ) : null}

      {toastMessage ? (
        <div className="itei-notice-bar itei-notice-info" role="status">
          <span>{toastMessage}</span>
          <button
            type="button"
            className="itei-icon-btn"
            aria-label="关闭状态提示"
            onClick={() => setToastMessage(null)}
          >
            <IconX size={15} stroke={2} aria-hidden="true" />
          </button>
        </div>
      ) : null}

      {!ledger ? (
        <EmptyImportLanding
          defaultYear={meta.year}
          priorFileName={priorFileName}
          isProcessing={isProcessing}
          onUploadMonthly={(files) => void handleUploadMonthly(files)}
          onUploadPriorDocx={(name, buf) => void handleUploadPriorDocx(name, buf)}
          onLoadDemoSample={() => void handleLoadDemoSample()}
          onImportWorkspaceJson={handleImportWorkspaceJson}
        />
      ) : (
        <div className="itei-workbench">
          <WorkbenchSidebar
            activeTab={sidebarTab}
            onTabChange={setSidebarTab}
            ledger={ledger}
            bundle={bundle}
            monthlyFiles={monthlyFiles}
            priorFileName={priorFileName}
            meta={meta}
            canMutateDisambiguation={bundle !== null && disambiguation !== null}
            canUndoProjectPatch={userDisambigPatches.length > 0}
            onUploadMonthly={(files) => void handleUploadMonthly(files)}
            onRemoveMonthlyFile={(idx) => void handleRemoveMonthlyFile(idx)}
            onUploadPriorDocx={(name, buf) => void handleUploadPriorDocx(name, buf)}
            onChangeMeta={handleChangeMeta}
            onSelectArbitration={handleSelectArbitration}
            onAcceptAllRecommended={handleAcceptAllRecommended}
            onManualMerge={handleManualMerge}
            onManualRename={handleManualRename}
            onManualRecategorize={handleManualRecategorize}
            onUndoProjectPatch={handleUndoProjectPatch}
            onImportWorkspaceJson={handleImportWorkspaceJson}
            onResetWorkspace={handleResetWorkspace}
          />

          <main className="itei-canvas" aria-label="年度成稿主工作区">
            <div className="itei-canvas-bar">
              <div className="itei-canvas-tabs" role="tablist" aria-label="成稿视图切换">
                <button
                  type="button"
                  role="tab"
                  aria-selected={canvasView === 'word'}
                  className={`itei-canvas-tab ${canvasView === 'word' ? 'is-active' : ''}`.trim()}
                  onClick={() => setCanvasView('word')}
                >
                  <IconFileWord size={16} stroke={2} aria-hidden="true" />
                  <span>考核表</span>
                </button>

                <button
                  type="button"
                  role="tab"
                  aria-selected={canvasView === 'excel'}
                  className={`itei-canvas-tab ${canvasView === 'excel' ? 'is-active' : ''}`.trim()}
                  onClick={() => setCanvasView('excel')}
                >
                  <IconFileSpreadsheet size={16} stroke={2} aria-hidden="true" />
                  <span>Excel 台账</span>
                </button>

                <button
                  type="button"
                  role="tab"
                  aria-selected={canvasView === 'pptx'}
                  className={`itei-canvas-tab ${canvasView === 'pptx' ? 'is-active' : ''}`.trim()}
                  onClick={() => setCanvasView('pptx')}
                >
                  <IconPresentation size={16} stroke={2} aria-hidden="true" />
                  <span>述职 PPT</span>
                </button>
              </div>

              <div className="itei-canvas-tools">
                {ledger.document.lintFixesApplied.length > 0 ? (
                  <span className="itei-caption">
                    规范校对已处理 {ledger.document.lintFixesApplied.length} 处
                  </span>
                ) : null}

                {canvasView === 'word' ? (
                  <>
                    <button
                      type="button"
                      className="itei-btn-ghost itei-btn-xs"
                      onClick={handleAcceptAllRevisions}
                    >
                      <IconChecks size={14} stroke={2} aria-hidden="true" />
                      <span>全部标为已审阅</span>
                    </button>
                    <button
                      type="button"
                      className="itei-btn itei-btn-xs"
                      aria-pressed={inspectorOpen}
                      onClick={() => setInspectorOpen((v) => !v)}
                    >
                      <IconLayoutSidebarRight size={14} stroke={2} aria-hidden="true" />
                      <span>{inspectorOpen ? '收起出处栏' : '展开出处栏'}</span>
                    </button>
                  </>
                ) : null}
              </div>
            </div>

            {canvasView === 'word' ? (
              <AssessmentWordView
                ledger={ledger}
                inspectorOpen={inspectorOpen}
                onUpdateSegment={handleUpdateSegment}
                onUpdateDocField={handleUpdateDocField}
              />
            ) : canvasView === 'excel' ? (
              <ExcelLedgerInlinePreview ledger={ledger} />
            ) : (
              <PptxDeckInlinePreview ledger={ledger} />
            )}
          </main>
        </div>
      )}

      <footer className="itei-footer">
        <span className="itei-footer-deco" aria-hidden="true" />
        <span className="itei-footer-item">{meta.year} 年度</span>
        <span className="itei-footer-item">机械工业仪器仪表综合技术经济研究所（ITEI）</span>
        <span className="itei-footer-item itei-footer-right">本地浏览器安全处理</span>
      </footer>
    </div>
  );
}
