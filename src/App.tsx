declare const __ITEI_CANVAS_STANDALONE__: boolean;
import React, { useCallback, useEffect, useMemo, useState } from 'react';
import JSZip from 'jszip';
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
import { StepUploadAndMeta } from './ui/StepUploadAndMeta';
import { OnlineMonthlyEntryPanel } from './ui/OnlineMonthlyEntryPanel';
import { StepArbitrationDesk } from './ui/StepArbitrationDesk';
import { ProjectGraphWorkbench } from './ui/ProjectGraphWorkbench';
import { StepRevisionPreview, type EditableDocField } from './ui/StepRevisionPreview';
import { ExportToolbar } from './ui/ExportToolbar';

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
  if (!host || host === 'localhost' || host === '127.0.0.1' || host.endsWith('.googleusercontent.com')) {
    return host.endsWith('sensor-cloud.org');
  }
  return host.endsWith('sensor-cloud.org');
}

export function App(): JSX.Element {
  const [activeStep, setActiveStep] = useState<1 | 2 | 3>(1);
  const [step2View, setStep2View] = useState<'arbitration' | 'graph'>('arbitration');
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

  // 仅在部署至 *.sensor-cloud.org 线上同源环境时探测后端 API；Canvas 预览态保持纯客户端零网络请求
  useEffect(() => {
    if (__ITEI_CANVAS_STANDALONE__ || !shouldProbeWorkerApi()) return;
    let cancelled = false;
    if (!__ITEI_CANVAS_STANDALONE__) fetch('./api/annual/health')
      .then(async (res) => {
        if (!res.ok) return;
        const data = (await res.json()) as { llmConfigured?: boolean; activeProvider?: string };
        if (!cancelled && (data.llmConfigured || (data.activeProvider && data.activeProvider !== 'offline-deterministic'))) {
          setLlmStatus('ready');
        }
      })
      .catch(() => {});
    return () => {
      cancelled = true;
    };
  }, []);

  const applyAllPatches = useCallback(
    (rawDis: DisambiguationResult, llmPatch: LlmDisambiguationPatch | null, manualPatches: LlmDisambiguationPatch[]) => {
      let cur = rawDis;
      if (llmPatch) cur = applyLlmDisambiguationPatch(cur, llmPatch);
      for (const mp of manualPatches) {
        cur = applyLlmDisambiguationPatch(cur, mp);
      }
      return cur;
    },
    []
  );

  const ingestAndBuild = useCallback(
    async (nextFiles: MonthlyFileInput[], nextPriorBuf: Uint8Array | null, metaHint: UserMetaSupplement) => {
      setErrorMessage(null);
      setIsProcessing(true);
      try {
        const state = await runAnnualSynthesisPipeline({
          monthlyFiles: nextFiles,
          priorDocxBuffer: nextPriorBuf,
          metaOverrides: metaHint,
          llmDisambiguationPatch: llmDisambigPatch,
          llmSynthesisPatch: llmSynthPatch,
        });
        const patchedDis = applyAllPatches(state.disambiguation, null, userDisambigPatches);
        const initSelections: Record<string, string> = {};
        for (const arb of patchedDis.arbitrations) {
          initSelections[arb.id] = selectedOptions[arb.id] || arb.selectedOptionId || arb.recommendedOptionId;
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
        setErrorMessage(err instanceof Error ? err.message : '月度考评表解析失败');
      } finally {
        setIsProcessing(false);
      }
    },
    [applyAllPatches, llmDisambigPatch, llmSynthPatch, selectedOptions, userDisambigPatches]
  );

  const handleUploadMonthly = useCallback(
    async (incoming: MonthlyFileInput[]) => {
      const mergedList = [...monthlyFiles, ...incoming];
      await ingestAndBuild(mergedList, priorBuffer, meta);
      setToastMessage(`已导入 ${incoming.length} 份月度考评表，当前共覆盖 ${mergedList.length} 份输入。`);
    },
    [monthlyFiles, priorBuffer, meta, ingestAndBuild]
  );

  const handleLoadDemoSample = useCallback(async () => {
    const demoFiles = loadBuiltinDemoMonthlyFiles();
    setUserDisambigPatches([]);
    await ingestAndBuild(demoFiles, priorBuffer, {
      ...meta,
      year: 2026,
      employeeName: '',
      department: '传感与仪器中心',
      jobTitle: '工程师',
    });
    setToastMessage('已加载内置 1-10 月真实结构测试月报，可直接进入步骤 02 体验消歧合拆或步骤 03 预览导出。');
  }, [ingestAndBuild, priorBuffer, meta]);

  const handleUploadPriorDocx = useCallback(
    async (name: string, buf: Uint8Array) => {
      setErrorMessage(null);
      setPriorFileName(name);
      setPriorBuffer(buf);
      if (monthlyFiles.length === 0) {
        setToastMessage(`已挂载上年度考核表基线《${name}》，请继续导入或录入本年度月报。`);
        return;
      }
      await ingestAndBuild(monthlyFiles, buf, meta);
    },
    [monthlyFiles, meta, ingestAndBuild]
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
      }
    },
    [bundle, disambiguation, priorBaseline, selectedOptions, llmSynthPatch]
  );

  const pushManualDisambigPatch = useCallback(
    (patch: LlmDisambiguationPatch, notice: string) => {
      if (!bundle || !baseDisambiguation) return;
      const nextPatches = [...userDisambigPatches, patch];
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
      userDisambigPatches,
      applyAllPatches,
      llmDisambigPatch,
      meta,
      priorBaseline,
      selectedOptions,
      llmSynthPatch,
    ]
  );

  const handleManualMerge = useCallback(
    (sourceProjectIds: string[], targetCanonicalName: string, primaryCategoryId: ITEICategoryId) => {
      pushManualDisambigPatch(
        {
          merges: [
            {
              sourceProjectIds,
              targetCanonicalName,
              primaryCategoryId,
              rationale: '用户在项目实体图谱工作台手动确认归并',
            },
          ],
        },
        `已将 ${sourceProjectIds.length} 个项目实体归并为「${targetCanonicalName}」，工时与三端文本已同步重算。`
      );
    },
    [pushManualDisambigPatch]
  );

  const handleManualRename = useCallback(
    (projectId: string, canonicalName: string, shortCode?: string) => {
      pushManualDisambigPatch(
        { renames: [{ projectId, canonicalName, shortCode }] },
        `已更新项目规范名称为「${canonicalName}」。`
      );
    },
    [pushManualDisambigPatch]
  );

  const handleManualRecategorize = useCallback(
    (projectId: string, newCategoryId: ITEICategoryId) => {
      const target = ledger?.projects.find((p) => p.projectId === projectId);
      if (!target) return;
      pushManualDisambigPatch(
        {
          merges: [
            {
              sourceProjectIds: [projectId],
              targetCanonicalName: target.canonicalName,
              shortCode: target.shortCode,
              primaryCategoryId: newCategoryId,
              rationale: '用户在工作台手动调整所属业务大类',
            },
          ],
        },
        `已将「${target.canonicalName}」调整至新业务大类，全表工时自动保持守恒。`
      );
    },
    [ledger, pushManualDisambigPatch]
  );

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
    [bundle, disambiguation, meta, priorBaseline, selectedOptions, llmSynthPatch]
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
    setToastMessage(`已一键应用全部 ${ledger.arbitrations.length} 项推荐裁决。`);
  }, [bundle, disambiguation, ledger, meta, priorBaseline, llmSynthPatch]);

  const handleExportWorkspaceJson = useCallback(() => {
    if (!ledger) return;
    const snapshot = JSON.stringify({ version: 1, ledger }, null, 2);
    const bytes = new TextEncoder().encode(snapshot);
    triggerBrowserDownload(
      bytes,
      `${ledger.meta.employeeName || '年度总结'}_${ledger.meta.year}_工作区快照.json`,
      'application/json'
    );
    setToastMessage('已导出工作区快照 JSON，可随时在任意浏览器恢复审阅进度。');
  }, [ledger]);

  const handleImportWorkspaceJson = useCallback((jsonText: string) => {
    try {
      const parsed = JSON.parse(jsonText) as { ledger?: CanonicalAnnualLedger };
      if (!parsed?.ledger?.document || !parsed?.ledger?.categories) {
        setErrorMessage('快照文件格式无效：缺少统一台账结构');
        return;
      }
      setLedger(parsed.ledger);
      setMeta(parsed.ledger.meta);
      setActiveStep(3);
      setToastMessage(`已从快照恢复「${parsed.ledger.meta.employeeName}」的年度总结工作台状态。`);
    } catch {
      setErrorMessage('快照 JSON 解析失败，请检查文件格式');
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
    setActiveStep(1);
    setErrorMessage(null);
    setToastMessage('已清空当前工作台，可重新导入其他员工月报。');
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
        })
      );
      setLlmStatus('ready');
    } catch (err) {
      setErrorMessage(err instanceof Error ? `大模型增强调用失败（${err.message}）` : '大模型增强调用失败');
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
            seg.segmentId === segmentId ? { ...seg, ...patch } : seg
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
    []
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
          seg.mode === 'pending' ? { ...seg, mode: 'accepted' } : seg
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
    setToastMessage('已将全部段落标记为已审阅接受状态。');
  }, []);

  const categoriesSummary = useMemo(() => {
    if (!ledger) return [];
    return ITEI_CATEGORIES.map((c) => ({
      categoryId: c.id,
      name: c.name,
      reportedDays: ledger.categories[c.id].reportedDaysSum,
      reconciledDays: ledger.categories[c.id].reconciledDays,
    }));
  }, [ledger]);

  const baseFileStem = ledger
    ? `${ledger.meta.employeeName}${ledger.meta.year}年度`
    : '仪综所年度总结';

  const handleExportXlsx = useCallback(async () => {
    if (!ledger) return;
    setBusyExport('xlsx');
    try {
      const bytes = await exportAnnualXlsx(ledger);
      triggerBrowserDownload(
        bytes,
        '年度总结.xlsx',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      );
      setToastMessage('已生成并触发下载：年度总结.xlsx（含 4 张工作表与原生公式）');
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
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      );
      setToastMessage(`已生成并触发下载：${baseFileStem}年终总结_正式清稿.docx`);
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
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      );
      setToastMessage(`已生成并触发下载：${baseFileStem}年终总结_修订溯源版.docx（含 Word 原生修订与跨月出处批注）`);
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
        'application/vnd.openxmlformats-officedocument.presentationml.presentation'
      );
      setToastMessage(`已生成并触发下载：${baseFileStem}述职报告.pptx（仪综所 16:9 品牌母版）`);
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
      setToastMessage(`已打包下载四件套归档：${baseFileStem}年度总结四件套.zip`);
    } finally {
      setBusyExport(null);
    }
  }, [ledger, baseFileStem]);

  return (
    <div className="itei-app-shell">
      <AppHeader
        activeStep={activeStep}
        onStepChange={setActiveStep}
        canEnterStep2={ledger !== null}
        canEnterStep3={ledger !== null}
        llmStatus={llmStatus}
        onTriggerLlmEnhance={llmStatus === 'ready' ? handleTriggerLlmEnhance : undefined}
      />

      <main className="itei-main">
        {toastMessage && (
          <div className="itei-toast" role="status">
            <span>{toastMessage}</span>
            <button type="button" className="itei-btn" onClick={() => setToastMessage(null)}>
              关闭提示
            </button>
          </div>
        )}

        {errorMessage && (
          <div className="itei-card" role="alert">
            <strong>错误：{errorMessage}</strong>
          </div>
        )}

        {activeStep === 1 && (
          <>
            <OnlineMonthlyEntryPanel
              defaultYear={meta.year}
              defaultEmployeeName={meta.employeeName}
              hasActiveData={ledger !== null}
              onAddGeneratedMonthly={(file) => void handleUploadMonthly([file])}
              onExportWorkspaceJson={handleExportWorkspaceJson}
              onImportWorkspaceJson={handleImportWorkspaceJson}
              onResetWorkspace={handleResetWorkspace}
            />
            <StepUploadAndMeta
              files={monthlyFiles}
              priorFileName={priorFileName}
              meta={meta}
              bundle={bundle}
              onUploadMonthly={(files) => void handleUploadMonthly(files)}
              onUploadPriorDocx={(name, buf) => void handleUploadPriorDocx(name, buf)}
              onLoadDemoSample={() => void handleLoadDemoSample()}
              onChangeMeta={handleChangeMeta}
              onProceed={() => setActiveStep(2)}
              isProcessing={isProcessing}
            />
          </>
        )}

        {activeStep === 2 && ledger && (
          <div>
            <div className="itei-toolbar-row">
              <div className="itei-toolbar-actions">
                <button
                  type="button"
                  className={step2View === 'arbitration' ? 'itei-btn-primary' : 'itei-btn'}
                  onClick={() => setStep2View('arbitration')}
                >
                  02-A 异常工时与低置信度仲裁卡（{ledger.arbitrations.length} 项）
                </button>
                <button
                  type="button"
                  className={step2View === 'graph' ? 'itei-btn-primary' : 'itei-btn'}
                  onClick={() => setStep2View('graph')}
                >
                  02-B 项目实体图谱与手工合拆改名台（{ledger.projects.length} 项）
                </button>
              </div>
              <button
                type="button"
                className="itei-btn-primary"
                onClick={() => setActiveStep(3)}
              >
                进入修订溯源预览与三端导出
              </button>
            </div>

            {step2View === 'arbitration' ? (
              <StepArbitrationDesk
                arbitrations={ledger.arbitrations}
                categoriesSummary={categoriesSummary}
                totalAnnualDays={ledger.totalAnnualDays}
                onSelectOption={handleSelectArbitration}
                onAcceptAllRecommended={handleAcceptAllRecommended}
                onBack={() => setActiveStep(1)}
                onProceedToPreview={() => setActiveStep(3)}
              />
            ) : (
              <ProjectGraphWorkbench
                projects={ledger.projects}
                onManualMerge={handleManualMerge}
                onManualRename={handleManualRename}
                onManualRecategorize={handleManualRecategorize}
              />
            )}
          </div>
        )}

        {activeStep === 3 && ledger && (
          <StepRevisionPreview
            ledger={ledger}
            onUpdateSegment={handleUpdateSegment}
            onUpdateDocField={handleUpdateDocField}
            onAcceptAllRevisions={handleAcceptAllRevisions}
            onBack={() => setActiveStep(2)}
            toolbarSlot={
              <ExportToolbar
                ledger={ledger}
                onExportXlsx={handleExportXlsx}
                onExportCleanDocx={handleExportCleanDocx}
                onExportTrackChangesDocx={handleExportTrackDocx}
                onExportPptx={handleExportPptx}
                onExportAllZip={handleExportAllZip}
                busyTarget={busyExport}
              />
            }
          />
        )}
      </main>

      <footer className="itei-footer">
        机械工业仪器仪表综合技术经济研究所（ITEI） · 年度总结自动归并与三端（XLSX / DOCX / PPTX）同源生成工作台
      </footer>
    </div>
  );
}
