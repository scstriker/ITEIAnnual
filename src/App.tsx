import React, { useCallback, useEffect, useMemo, useState } from 'react';
import JSZip from 'jszip';
import {
  ITEI_CATEGORIES,
  type CanonicalAnnualLedger,
  type DisambiguationResult,
  type IngestionBundle,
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
import { exportAnnualXlsx } from './exporters/xlsxExporter';
import { exportAnnualDocx } from './exporters/docxExporter';
import { exportAnnualPptx } from './exporters/pptxExporter';
import { AppHeader } from './ui/AppHeader';
import { StepUploadAndMeta } from './ui/StepUploadAndMeta';
import { StepArbitrationDesk } from './ui/StepArbitrationDesk';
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

export function App(): JSX.Element {
  const [activeStep, setActiveStep] = useState<1 | 2 | 3>(1);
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
  const [disambiguation, setDisambiguation] = useState<DisambiguationResult | null>(null);
  const [selectedOptions, setSelectedOptions] = useState<Record<string, string>>({});
  const [llmDisambigPatch, setLlmDisambigPatch] = useState<LlmDisambiguationPatch | null>(null);
  const [llmSynthPatch, setLlmSynthPatch] = useState<LlmSynthesisPatch | null>(null);
  const [ledger, setLedger] = useState<CanonicalAnnualLedger | null>(null);

  const [isProcessing, setIsProcessing] = useState(false);
  const [busyExport, setBusyExport] = useState<string | null>(null);
  const [llmStatus, setLlmStatus] = useState<'offline' | 'ready' | 'running'>('offline');
  const [errorMessage, setErrorMessage] = useState<string | null>(null);

  // 探测后端 /api/annual/health 是否已配置云端 Gemini 或所内 4x4090 Qwen
  useEffect(() => {
    let cancelled = false;
    fetch('./api/annual/health')
      .then(async (res) => {
        if (!res.ok) return;
        const data = (await res.json()) as { llmConfigured?: boolean };
        if (!cancelled && data.llmConfigured) {
          setLlmStatus('ready');
        }
      })
      .catch(() => {
        // 离线纯前端确定性引擎兜底
      });
    return () => {
      cancelled = true;
    };
  }, []);

  const handleUploadMonthly = useCallback(
    async (incoming: MonthlyFileInput[]) => {
      setErrorMessage(null);
      setIsProcessing(true);
      try {
        const mergedList = [...monthlyFiles, ...incoming];
        setMonthlyFiles(mergedList);
        const state = await runAnnualSynthesisPipeline({
          monthlyFiles: mergedList,
          priorDocxBuffer: priorBuffer,
          metaOverrides: meta,
          llmDisambiguationPatch: llmDisambigPatch,
          llmSynthesisPatch: llmSynthPatch,
        });
        const initSelections: Record<string, string> = {};
        for (const arb of state.ledger.arbitrations) {
          initSelections[arb.id] = arb.selectedOptionId || arb.recommendedOptionId;
        }
        setBundle(state.bundle);
        setPriorBaseline(state.priorBaseline);
        setDisambiguation(state.disambiguation);
        setMeta(state.resolvedMeta);
        setSelectedOptions(initSelections);
        setLedger(state.ledger);
      } catch (err) {
        setErrorMessage(err instanceof Error ? err.message : '月度考评表解析失败');
      } finally {
        setIsProcessing(false);
      }
    },
    [monthlyFiles, priorBuffer, meta, llmDisambigPatch, llmSynthPatch]
  );

  const handleUploadPriorDocx = useCallback(
    async (name: string, buf: Uint8Array) => {
      setErrorMessage(null);
      setPriorFileName(name);
      setPriorBuffer(buf);
      if (monthlyFiles.length === 0) return;
      setIsProcessing(true);
      try {
        const state = await runAnnualSynthesisPipeline({
          monthlyFiles,
          priorDocxBuffer: buf,
          metaOverrides: meta,
          selectedArbitrationOptions: selectedOptions,
          llmDisambiguationPatch: llmDisambigPatch,
          llmSynthesisPatch: llmSynthPatch,
        });
        setPriorBaseline(state.priorBaseline);
        setDisambiguation(state.disambiguation);
        setMeta(state.resolvedMeta);
        setLedger(state.ledger);
      } catch (err) {
        setErrorMessage(err instanceof Error ? err.message : '上年度考核表解析失败');
      } finally {
        setIsProcessing(false);
      }
    },
    [monthlyFiles, meta, selectedOptions, llmDisambigPatch, llmSynthPatch]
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
  }, [bundle, disambiguation, ledger, meta, priorBaseline, llmSynthPatch]);

  const handleTriggerLlmEnhance = useCallback(async () => {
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
      setDisambiguation(rebuilt.disambiguation);
      setLedger(rebuilt.ledger);
      setLlmStatus('ready');
    } catch (err) {
      setErrorMessage(err instanceof Error ? `错误：大模型增强调用失败（${err.message}）` : '错误：大模型增强调用失败');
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
        `${baseFileStem}工作总结台账.xlsx`,
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      );
    } finally {
      setBusyExport(null);
    }
  }, [ledger, baseFileStem]);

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
        {errorMessage && (
          <div className="itei-card" role="alert">
            <strong>错误：{errorMessage}</strong>
          </div>
        )}

        {activeStep === 1 && (
          <StepUploadAndMeta
            files={monthlyFiles}
            priorFileName={priorFileName}
            meta={meta}
            bundle={bundle}
            onUploadMonthly={(files) => void handleUploadMonthly(files)}
            onUploadPriorDocx={(name, buf) => void handleUploadPriorDocx(name, buf)}
            onChangeMeta={handleChangeMeta}
            onProceed={() => setActiveStep(2)}
            isProcessing={isProcessing}
          />
        )}

        {activeStep === 2 && ledger && (
          <StepArbitrationDesk
            arbitrations={ledger.arbitrations}
            categoriesSummary={categoriesSummary}
            totalAnnualDays={ledger.totalAnnualDays}
            onSelectOption={handleSelectArbitration}
            onAcceptAllRecommended={handleAcceptAllRecommended}
            onBack={() => setActiveStep(1)}
            onProceedToPreview={() => setActiveStep(3)}
          />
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
        机械工业仪器仪表综合技术经济研究所（ITEI） · 传感与仪器中心 · 年度总结自动归并与三端同源生成系统
      </footer>
    </div>
  );
}
