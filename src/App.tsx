declare const __ITEI_CANVAS_STANDALONE__: boolean;
import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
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
  type MonthlyReportParsed,
  type PriorDocxBaseline,
  type RawWorkItem,
  type RevisionSegment,
  type UserMetaSupplement,
} from './core/contract';
import {
  isPlaceholderEmployeeName,
  parseMonthlyWorkbook,
  partitionReportsByEmployeeYear,
} from './core/ingest';
import {
  recomputeLedgerWithArbitrations,
  runAnnualSynthesisPipeline,
} from './core/pipeline';
import { applyLlmDisambiguationPatch } from './core/disambiguate';
import { loadBuiltinDemoMonthlyFiles } from './core/demoDataset';
import { exportAnnualXlsx } from './exporters/xlsxExporter';
import { exportAnnualDocx } from './exporters/docxExporter';
import { exportAnnualPptx } from './exporters/pptxExporter';
import {
  AppHeader,
  type AppHeaderViewer,
  type PartitionOptionItem,
} from './ui/AppHeader';
import { EmptyImportLanding } from './ui/EmptyImportLanding';
import { WorkbenchSidebar, type SidebarTab } from './ui/WorkbenchSidebar';
import { AssessmentWordView, type EditableDocField } from './ui/AssessmentWordView';
import { ExcelLedgerInlinePreview, PptxDeckInlinePreview } from './ui/SlideAndLedgerPreview';

type CanvasView = 'word' | 'excel' | 'pptx';
type SegmentOverridePatch = Partial<Pick<RevisionSegment, 'mode' | 'customText'>>;

const DEFAULT_YEAR = 2026;
const MAX_OFFICE_FILE_BYTES = 20 * 1024 * 1024;
const MAX_SNAPSHOT_JSON_BYTES = 15 * 1024 * 1024;
const ACTIVE_SUBJECT_STORAGE_KEY = 'itei-annual-active-subject';

interface SavedPartitionWorkspace {
  key: string;
  label: string;
  employeeName: string;
  year: number;
  yearLocked: boolean;
  seedReports: MonthlyReportParsed[];
  monthlyFiles: MonthlyFileInput[];
  filesByMonth: Record<number, MonthlyFileInput>;
  priorFileName: string | null;
  priorBuffer: Uint8Array | null;
  priorBaseline: PriorDocxBaseline | null;
  meta: UserMetaSupplement;
  bundle: IngestionBundle | null;
  baseDisambiguation: DisambiguationResult | null;
  disambiguation: DisambiguationResult | null;
  selectedOptions: Record<string, string>;
  userDisambigPatches: LlmDisambiguationPatch[];
  llmDisambigPatch: LlmDisambiguationPatch | null;
  llmSynthPatch: LlmSynthesisPatch | null;
  docFieldOverrides: Partial<Record<EditableDocField, string>>;
  segmentOverrides: Record<string, SegmentOverridePatch>;
  ledger: CanonicalAnnualLedger | null;
}

function createDefaultMeta(year = DEFAULT_YEAR): UserMetaSupplement {
  return {
    year,
    employeeName: '',
    department: '传感与仪器中心',
    jobTitle: '工程师',
  };
}

function formatPartitionLabel(employeeName: string, year: number): string {
  const displayName = !isPlaceholderEmployeeName(employeeName) ? employeeName.trim() : '未填姓名';
  return `${displayName} · ${year} 年度`;
}

function getBufferByteLength(buf: ArrayBuffer | Uint8Array): number {
  return buf instanceof Uint8Array ? buf.byteLength : buf.byteLength;
}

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
  if (host.endsWith('sensor-cloud.org')) return true;
  const pathname = window.location?.pathname ?? '';
  if (pathname.startsWith('/annual')) return true;
  if (typeof (globalThis.fetch as unknown as { mock?: unknown })?.mock === 'object') return true;
  return false;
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

function getSegmentOverrideKey(seg: Pick<RevisionSegment, 'segmentId' | 'projectId'>): string {
  return seg.projectId ? `proj:${seg.projectId}` : seg.segmentId;
}

function applyUserDocumentOverrides(
  baseLedger: CanonicalAnnualLedger,
  docOverrides: Partial<Record<EditableDocField, string>>,
  segOverrides: Record<string, SegmentOverridePatch>,
): CanonicalAnnualLedger {
  const docEntries = Object.entries(docOverrides) as Array<[EditableDocField, string | undefined]>;
  const hasDocOverrides = docEntries.some(([, v]) => v !== undefined);
  const hasSegOverrides = Object.keys(segOverrides).length > 0;
  if (!hasDocOverrides && !hasSegOverrides) return baseLedger;

  const nextDoc = { ...baseLedger.document };
  for (const [field, val] of docEntries) {
    if (val !== undefined) {
      nextDoc[field] = val;
    }
  }

  if (hasSegOverrides) {
    const nextCategorySegments = { ...nextDoc.categorySegments };
    for (const cat of ITEI_CATEGORIES) {
      const list = nextCategorySegments[cat.id];
      if (!list || list.length === 0) continue;
      nextCategorySegments[cat.id] = list.map((seg) => {
        const key = getSegmentOverrideKey(seg);
        const patch = segOverrides[key] ?? segOverrides[seg.segmentId];
        return patch ? { ...seg, ...patch } : seg;
      });
    }
    nextDoc.categorySegments = nextCategorySegments;
  }

  return {
    ...baseLedger,
    document: nextDoc,
  };
}

function extractSegmentOverridesFromLedger(
  sourceLedger: CanonicalAnnualLedger,
): Record<string, SegmentOverridePatch> {
  const extracted: Record<string, SegmentOverridePatch> = {};
  for (const cat of ITEI_CATEGORIES) {
    for (const seg of sourceLedger.document.categorySegments[cat.id] ?? []) {
      if (seg.mode === 'custom' || seg.mode === 'concise' || seg.mode === 'reverted') {
        const patch: SegmentOverridePatch = {
          mode: seg.mode,
          ...(seg.customText !== undefined ? { customText: seg.customText } : {}),
        };
        extracted[getSegmentOverrideKey(seg)] = patch;
        extracted[seg.segmentId] = patch;
      }
    }
  }
  return extracted;
}

function synthesizeSeedReportsFromLegacyLedger(
  legacyLedger: CanonicalAnnualLedger,
): MonthlyReportParsed[] {
  const year = legacyLedger.meta.year || legacyLedger.document.coverYear || DEFAULT_YEAR;
  const employeeName =
    legacyLedger.meta.employeeName?.trim() ||
    legacyLedger.document.employeeName?.trim() ||
    '未知姓名';
  const coveredMonths = Array.from(
    new Set((legacyLedger.coveredMonths ?? []).filter((m) => m >= 1 && m <= 12)),
  ).sort((a, b) => a - b);

  return coveredMonths.map((month) => {
    const padMonth = String(month).padStart(2, '0');
    const categoryActualDays = {} as Record<ITEICategoryId, number>;
    const categoryItemizedSumDays = {} as Record<ITEICategoryId, number | null>;
    const itemsByCat = new Map<ITEICategoryId, RawWorkItem[]>();

    for (const cat of ITEI_CATEGORIES) {
      categoryActualDays[cat.id] = 0;
      categoryItemizedSumDays[cat.id] = null;
      itemsByCat.set(cat.id, []);
    }

    for (const proj of legacyLedger.projects ?? []) {
      const matrixEntries = Object.keys(proj.monthlyMatrix ?? {});
      const matrixCell = proj.monthlyMatrix?.[month];
      const activeByFallback =
        matrixEntries.length === 0 && (proj.activeMonths ?? []).includes(month);
      if (!matrixCell?.active && !activeByFallback) continue;

      const cid = proj.categoryId;
      const allocated = matrixCell?.active
        ? Math.round(matrixCell.allocatedDays * 100) / 100
        : Math.round((proj.totalDays / Math.max(1, proj.activeMonths.length)) * 100) / 100;
      const rawSummary = (
        matrixCell?.summaryText ||
        proj.finalMilestoneSummary ||
        proj.canonicalName
      ).trim();
      const hasNameInText =
        rawSummary.includes(proj.canonicalName) ||
        (Boolean(proj.shortCode) && rawSummary.includes(proj.shortCode!));
      const cleanedText = hasNameInText
        ? rawSummary
        : `【${proj.shortCode || proj.canonicalName}】${rawSummary}`;
      const list = itemsByCat.get(cid)!;
      const idx = list.length;
      const spanId =
        matrixCell?.sourceSpanIds?.[0] || `M${padMonth}#actual.cat${cid}.i${idx}`;

      list.push({
        spanId,
        month,
        sheetName: employeeName,
        cellRef: `B${2 + cid}`,
        section: 'actual',
        categoryId: cid,
        itemIndex: idx,
        rawText: `${cleanedText} - ${allocated}`,
        cleanedText,
        extractedTitleHint: proj.shortCode || proj.canonicalName,
        itemizedDays: allocated,
        categoryCellDays: 0,
        isTruncatedFragment: false,
      });
    }

    let computedSum = 0;
    const actualItems: RawWorkItem[] = [];

    for (const cat of ITEI_CATEGORIES) {
      const catItems = itemsByCat.get(cat.id)!;
      if (catItems.length > 0) {
        const sum =
          Math.round(
            catItems.reduce((acc, item) => acc + (item.itemizedDays ?? 0), 0) * 100,
          ) / 100;
        categoryActualDays[cat.id] = sum;
        categoryItemizedSumDays[cat.id] = sum;
        computedSum = Math.round((computedSum + sum) * 100) / 100;
        for (const item of catItems) {
          item.categoryCellDays = sum;
          actualItems.push(item);
        }
      }
    }

    if (actualItems.length === 0 && legacyLedger.totalAnnualDays > 0) {
      let bestCat: ITEICategoryId = 6;
      let maxDays = -1;
      for (const cat of ITEI_CATEGORIES) {
        const d = legacyLedger.categories[cat.id]?.reconciledDays ?? 0;
        if (d > maxDays) {
          maxDays = d;
          bestCat = cat.id;
        }
      }
      const fallbackDays =
        Math.round((legacyLedger.totalAnnualDays / Math.max(1, coveredMonths.length)) * 100) /
        100;
      categoryActualDays[bestCat] = fallbackDays;
      categoryItemizedSumDays[bestCat] = fallbackDays;
      computedSum = fallbackDays;
      actualItems.push({
        spanId: `M${padMonth}#actual.cat${bestCat}.i0`,
        month,
        sheetName: employeeName,
        cellRef: `B${2 + bestCat}`,
        section: 'actual',
        categoryId: bestCat,
        itemIndex: 0,
        rawText: `${ITEI_CATEGORIES[bestCat - 1].name}阶段工作记录 - ${fallbackDays}`,
        cleanedText: `${ITEI_CATEGORIES[bestCat - 1].name}阶段工作记录`,
        itemizedDays: fallbackDays,
        categoryCellDays: fallbackDays,
        isTruncatedFragment: false,
      });
    }

    return {
      month,
      yearHint: year,
      filename: `快照恢复_${year}年${padMonth}月.xlsx`,
      employeeName,
      periodText: `${year}年${month}月`,
      categoryActualDays,
      categoryItemizedSumDays,
      reportedTotalDays: computedSum,
      computedCategorySumDays: computedSum,
      hasFormulaOnTotal: true,
      actualItems,
      planItems: [],
      projectRows: (legacyLedger.projectSheetRecords ?? []).filter((r) => r.month === month),
      ipRows: (legacyLedger.ipRecords ?? []).filter((r) => r.month === month),
      anomalies: (legacyLedger.anomalies ?? []).filter((a) => a.month === month),
    };
  });
}

async function readApiErrorMessage(res: Response): Promise<string> {
  try {
    const payload = (await res.json()) as {
      error?: { message?: string } | string;
      message?: string;
    };
    if (typeof payload?.error === 'object' && payload.error?.message) {
      return payload.error.message;
    }
    if (typeof payload?.error === 'string' && payload.error) {
      return payload.error;
    }
    if (typeof payload?.message === 'string' && payload.message) {
      return payload.message;
    }
  } catch {
    // ignore non-JSON error body
  }
  return `HTTP ${res.status}`;
}

export function App(): JSX.Element {
  const [theme, setTheme] = useState<'light' | 'dark'>(getInitialTheme);
  const [sidebarTab, setSidebarTab] = useState<SidebarTab>('data');
  const [canvasView, setCanvasView] = useState<CanvasView>('word');
  const [inspectorOpen, setInspectorOpen] = useState<boolean>(true);
  const [isExportOpen, setIsExportOpen] = useState<boolean>(false);

  const [activePartitionKey, setActivePartitionKey] = useState<string | null>(null);
  const [partitionsByKey, setPartitionsByKey] = useState<Record<string, SavedPartitionWorkspace>>(
    {},
  );
  const [yearLocked, setYearLocked] = useState<boolean>(false);
  const [seedReports, setSeedReports] = useState<MonthlyReportParsed[]>([]);
  const [monthlyFiles, setMonthlyFiles] = useState<MonthlyFileInput[]>([]);
  const [filesByMonth, setFilesByMonth] = useState<Record<number, MonthlyFileInput>>({});
  const [priorFileName, setPriorFileName] = useState<string | null>(null);
  const [priorBuffer, setPriorBuffer] = useState<Uint8Array | null>(null);
  const [meta, setMeta] = useState<UserMetaSupplement>(createDefaultMeta);

  const [bundle, setBundle] = useState<IngestionBundle | null>(null);
  const [priorBaseline, setPriorBaseline] = useState<PriorDocxBaseline | null>(null);
  const [baseDisambiguation, setBaseDisambiguation] = useState<DisambiguationResult | null>(null);
  const [disambiguation, setDisambiguation] = useState<DisambiguationResult | null>(null);
  const [selectedOptions, setSelectedOptions] = useState<Record<string, string>>({});
  const [userDisambigPatches, setUserDisambigPatches] = useState<LlmDisambiguationPatch[]>([]);
  const [llmDisambigPatch, setLlmDisambigPatch] = useState<LlmDisambiguationPatch | null>(null);
  const [llmSynthPatch, setLlmSynthPatch] = useState<LlmSynthesisPatch | null>(null);
  const [docFieldOverrides, setDocFieldOverrides] = useState<
    Partial<Record<EditableDocField, string>>
  >({});
  const [segmentOverrides, setSegmentOverrides] = useState<Record<string, SegmentOverridePatch>>(
    {},
  );
  const [ledger, setLedger] = useState<CanonicalAnnualLedger | null>(null);

  const [viewer, setViewer] = useState<AppHeaderViewer | null>(null);
  const [isProcessing, setIsProcessing] = useState(false);
  const [busyExport, setBusyExport] = useState<string | null>(null);
  const [llmStatus, setLlmStatus] = useState<'offline' | 'ready' | 'running'>('offline');
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [toastMessage, setToastMessage] = useState<string | null>(null);

  const workspaceEpochRef = useRef<number>(0);
  const viewerSubjectRef = useRef<string | null>(null);

  const clearWorkspaceStateInternal = useCallback(() => {
    workspaceEpochRef.current += 1;
    setActivePartitionKey(null);
    setPartitionsByKey({});
    setYearLocked(false);
    setSeedReports([]);
    setMonthlyFiles([]);
    setFilesByMonth({});
    setPriorFileName(null);
    setPriorBuffer(null);
    setPriorBaseline(null);
    setMeta(createDefaultMeta());
    setBundle(null);
    setBaseDisambiguation(null);
    setDisambiguation(null);
    setSelectedOptions({});
    setUserDisambigPatches([]);
    setLlmDisambigPatch(null);
    setLlmSynthPatch(null);
    setDocFieldOverrides({});
    setSegmentOverrides({});
    setLedger(null);
    setSidebarTab('data');
    setCanvasView('word');
    setIsExportOpen(false);
    setIsProcessing(false);
    setLlmStatus((prev) => (prev === 'running' ? 'ready' : prev));
    setErrorMessage(null);
  }, []);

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

    const probeHealth = () => {
      fetch('./api/annual/health')
        .then(async (res) => {
          if (!res.ok || cancelled) return;
          const data = (await res.json()) as {
            llmConfigured?: boolean;
            activeProvider?: string;
            viewer?: AppHeaderViewer;
          };
          if (cancelled) return;

          if (
            data.llmConfigured ||
            (data.activeProvider && data.activeProvider !== 'offline-deterministic')
          ) {
            setLlmStatus((prev) => (prev === 'running' ? prev : 'ready'));
          }

          if (data.viewer?.authenticated && data.viewer.subject) {
            const incomingSubject = data.viewer.subject;
            let storedSubject: string | null = null;
            try {
              storedSubject = window.sessionStorage?.getItem(ACTIVE_SUBJECT_STORAGE_KEY) ?? null;
              window.sessionStorage?.setItem(ACTIVE_SUBJECT_STORAGE_KEY, incomingSubject);
            } catch {
              // ignore sessionStorage errors
            }
            if (
              (storedSubject && storedSubject !== incomingSubject) ||
              (viewerSubjectRef.current && viewerSubjectRef.current !== incomingSubject)
            ) {
              clearWorkspaceStateInternal();
              setToastMessage('检测到登录账号切换，已隔离并清空上一账号的本地工作区。');
            }
            viewerSubjectRef.current = incomingSubject;
            setViewer({
              authenticated: true,
              subject: incomingSubject,
              name: data.viewer.name,
              email: data.viewer.email,
            });
          } else if (data.viewer && data.viewer.authenticated === false) {
            if (viewerSubjectRef.current !== null) {
              viewerSubjectRef.current = null;
              try {
                window.sessionStorage?.removeItem(ACTIVE_SUBJECT_STORAGE_KEY);
              } catch {
                // ignore sessionStorage errors
              }
              clearWorkspaceStateInternal();
            }
            setViewer({ authenticated: false });
          }
        })
        .catch(() => {});
    };

    probeHealth();

    const onVisibilityChange = () => {
      if (typeof document !== 'undefined' && document.visibilityState === 'visible') {
        probeHealth();
      }
    };
    if (typeof document !== 'undefined') {
      document.addEventListener('visibilitychange', onVisibilityChange);
    }

    return () => {
      cancelled = true;
      if (typeof document !== 'undefined') {
        document.removeEventListener('visibilitychange', onVisibilityChange);
      }
    };
  }, [clearWorkspaceStateInternal]);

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

  const snapshotCurrentActiveWorkspace = useCallback((): SavedPartitionWorkspace | null => {
    if (!activePartitionKey || (!ledger && !bundle && seedReports.length === 0)) {
      return null;
    }
    const empName = meta.employeeName || bundle?.employeeName || '未填姓名';
    const yr = meta.year || bundle?.year || DEFAULT_YEAR;
    return {
      key: activePartitionKey,
      label: formatPartitionLabel(empName, yr),
      employeeName: empName,
      year: yr,
      yearLocked,
      seedReports,
      monthlyFiles,
      filesByMonth,
      priorFileName,
      priorBuffer,
      priorBaseline,
      meta,
      bundle,
      baseDisambiguation,
      disambiguation,
      selectedOptions,
      userDisambigPatches,
      llmDisambigPatch,
      llmSynthPatch,
      docFieldOverrides,
      segmentOverrides,
      ledger,
    };
  }, [
    activePartitionKey,
    ledger,
    bundle,
    seedReports,
    meta,
    yearLocked,
    monthlyFiles,
    filesByMonth,
    priorFileName,
    priorBuffer,
    priorBaseline,
    baseDisambiguation,
    disambiguation,
    selectedOptions,
    userDisambigPatches,
    llmDisambigPatch,
    llmSynthPatch,
    docFieldOverrides,
    segmentOverrides,
  ]);

  const applyPartitionToActiveState = useCallback((ws: SavedPartitionWorkspace) => {
    setActivePartitionKey(ws.key);
    setYearLocked(ws.yearLocked);
    setSeedReports(ws.seedReports);
    setMonthlyFiles(ws.monthlyFiles);
    setFilesByMonth(ws.filesByMonth);
    setPriorFileName(ws.priorFileName);
    setPriorBuffer(ws.priorBuffer);
    setPriorBaseline(ws.priorBaseline);
    setMeta(ws.meta);
    setBundle(ws.bundle);
    setBaseDisambiguation(ws.baseDisambiguation);
    setDisambiguation(ws.disambiguation);
    setSelectedOptions(ws.selectedOptions);
    setUserDisambigPatches(ws.userDisambigPatches);
    setLlmDisambigPatch(ws.llmDisambigPatch);
    setLlmSynthPatch(ws.llmSynthPatch);
    setDocFieldOverrides(ws.docFieldOverrides);
    setSegmentOverrides(ws.segmentOverrides);
    setLedger(ws.ledger);
  }, []);

  const buildWorkspaceFromInputs = useCallback(
    async (params: {
      key: string;
      partitionEmployeeName: string;
      partitionYear: number;
      nextSeedReports: MonthlyReportParsed[];
      nextMonthlyFiles: MonthlyFileInput[];
      nextFilesByMonth: Record<number, MonthlyFileInput>;
      nextPriorFileName: string | null;
      nextPriorBuf: Uint8Array | null;
      metaHint: UserMetaSupplement;
      nextYearLocked: boolean;
      existingSelections: Record<string, string>;
      manualPatches: LlmDisambiguationPatch[];
      activeLlmDisPatch: LlmDisambiguationPatch | null;
      activeLlmSynPatch: LlmSynthesisPatch | null;
      activeDocOverrides: Partial<Record<EditableDocField, string>>;
      activeSegOverrides: Record<string, SegmentOverridePatch>;
    }): Promise<SavedPartitionWorkspace> => {
      const effectiveMetaHint: UserMetaSupplement = {
        ...params.metaHint,
        year: params.partitionYear,
        employeeName: !isPlaceholderEmployeeName(params.metaHint.employeeName)
          ? params.metaHint.employeeName
          : !isPlaceholderEmployeeName(params.partitionEmployeeName)
            ? params.partitionEmployeeName
            : '',
      };

      const state = await runAnnualSynthesisPipeline({
        monthlyFiles: params.nextMonthlyFiles,
        seedReports: params.nextSeedReports,
        priorDocxBuffer: params.nextPriorBuf,
        metaOverrides: effectiveMetaHint,
        llmDisambiguationPatch: params.activeLlmDisPatch,
        llmSynthesisPatch: params.activeLlmSynPatch,
      });

      const patchedDis = applyAllPatches(state.disambiguation, null, params.manualPatches);
      const initSelections: Record<string, string> = {};
      for (const arb of patchedDis.arbitrations) {
        initSelections[arb.id] =
          params.existingSelections[arb.id] || arb.selectedOptionId || arb.recommendedOptionId;
      }

      const rawLedger = recomputeLedgerWithArbitrations({
        bundle: state.bundle,
        disambiguation: patchedDis,
        meta: state.resolvedMeta,
        priorBaseline: state.priorBaseline,
        selectedOptions: initSelections,
        llmSynthesisPatch: params.activeLlmSynPatch,
      });

      const overriddenLedger = applyUserDocumentOverrides(
        rawLedger,
        params.activeDocOverrides,
        params.activeSegOverrides,
      );

      const finalEmpName = state.resolvedMeta.employeeName || params.partitionEmployeeName;
      const finalYear = state.resolvedMeta.year || params.partitionYear;

      return {
        key: params.key,
        label: formatPartitionLabel(finalEmpName, finalYear),
        employeeName: finalEmpName,
        year: finalYear,
        yearLocked: params.nextYearLocked,
        seedReports: params.nextSeedReports,
        monthlyFiles: params.nextMonthlyFiles,
        filesByMonth: params.nextFilesByMonth,
        priorFileName: params.nextPriorFileName,
        priorBuffer: params.nextPriorBuf,
        priorBaseline: state.priorBaseline,
        meta: state.resolvedMeta,
        bundle: state.bundle,
        baseDisambiguation: state.disambiguation,
        disambiguation: patchedDis,
        selectedOptions: initSelections,
        userDisambigPatches: params.manualPatches,
        llmDisambigPatch: params.activeLlmDisPatch,
        llmSynthPatch: params.activeLlmSynPatch,
        docFieldOverrides: params.activeDocOverrides,
        segmentOverrides: params.activeSegOverrides,
        ledger: overriddenLedger,
      };
    },
    [applyAllPatches],
  );

  const ingestAndBuild = useCallback(
    async (params: {
      nextSeedReports: MonthlyReportParsed[];
      nextMonthlyFiles: MonthlyFileInput[];
      nextFilesByMonth: Record<number, MonthlyFileInput>;
      nextPriorFileName: string | null;
      nextPriorBuf: Uint8Array | null;
      metaHint: UserMetaSupplement;
      nextYearLocked: boolean;
      patchesOverride?: LlmDisambiguationPatch[];
      cleanContext?: boolean;
    }): Promise<boolean> => {
      setErrorMessage(null);
      const reqEpoch = workspaceEpochRef.current;

      if (params.nextMonthlyFiles.length === 0 && params.nextSeedReports.length === 0) {
        if (activePartitionKey && Object.keys(partitionsByKey).length > 1) {
          const nextMap = { ...partitionsByKey };
          delete nextMap[activePartitionKey];
          const remainingKeys = Object.keys(nextMap);
          setPartitionsByKey(nextMap);
          if (remainingKeys.length > 0) {
            applyPartitionToActiveState(nextMap[remainingKeys[0]]);
            return true;
          }
        }
        setSeedReports([]);
        setMonthlyFiles([]);
        setFilesByMonth({});
        setBundle(null);
        setBaseDisambiguation(null);
        setDisambiguation(null);
        setLedger(null);
        setActivePartitionKey(null);
        setPartitionsByKey({});
        return true;
      }

      setIsProcessing(true);
      try {
        const useClean = params.cleanContext === true;
        const targetYear = params.nextYearLocked
          ? bundle?.year ?? params.metaHint.year
          : params.metaHint.year;
        const built = await buildWorkspaceFromInputs({
          key:
            activePartitionKey ??
            `${params.metaHint.employeeName || '未填姓名'}::${targetYear || DEFAULT_YEAR}`,
          partitionEmployeeName: params.metaHint.employeeName,
          partitionYear: params.nextYearLocked ? (bundle?.year ?? params.metaHint.year) : 0,
          nextSeedReports: params.nextSeedReports,
          nextMonthlyFiles: params.nextMonthlyFiles,
          nextFilesByMonth: params.nextFilesByMonth,
          nextPriorFileName: params.nextPriorFileName,
          nextPriorBuf: params.nextPriorBuf,
          metaHint: params.metaHint,
          nextYearLocked: params.nextYearLocked,
          existingSelections: useClean ? {} : selectedOptions,
          manualPatches: params.patchesOverride ?? (useClean ? [] : userDisambigPatches),
          activeLlmDisPatch: useClean ? null : llmDisambigPatch,
          activeLlmSynPatch: useClean ? null : llmSynthPatch,
          activeDocOverrides: useClean ? {} : docFieldOverrides,
          activeSegOverrides: useClean ? {} : segmentOverrides,
        });

        if (workspaceEpochRef.current !== reqEpoch) return false;

        const canonicalKey = `${
          !isPlaceholderEmployeeName(built.bundle?.employeeName)
            ? built.bundle!.employeeName
            : !isPlaceholderEmployeeName(built.meta.employeeName)
              ? built.meta.employeeName
              : '未填姓名'
        }::${built.bundle?.year || built.meta.year || DEFAULT_YEAR}`;

        const finalizedWs: SavedPartitionWorkspace = {
          ...built,
          key: canonicalKey,
          label: formatPartitionLabel(built.meta.employeeName, built.meta.year),
        };

        applyPartitionToActiveState(finalizedWs);
        setPartitionsByKey((prev) => {
          if (useClean || Object.keys(prev).length <= 1) {
            return { [canonicalKey]: finalizedWs };
          }
          const next = { ...prev };
          if (activePartitionKey && activePartitionKey !== canonicalKey) {
            delete next[activePartitionKey];
          }
          next[canonicalKey] = finalizedWs;
          return next;
        });
        return true;
      } catch (err) {
        if (workspaceEpochRef.current === reqEpoch) {
          setErrorMessage(
            err instanceof Error ? err.message : '月度考评表解析失败，请检查文件格式',
          );
        }
        return false;
      } finally {
        if (workspaceEpochRef.current === reqEpoch) {
          setIsProcessing(false);
        }
      }
    },
    [
      activePartitionKey,
      partitionsByKey,
      applyPartitionToActiveState,
      bundle,
      buildWorkspaceFromInputs,
      selectedOptions,
      userDisambigPatches,
      llmDisambigPatch,
      llmSynthPatch,
      docFieldOverrides,
      segmentOverrides,
    ],
  );

  const handleUploadMonthly = useCallback(
    async (incoming: MonthlyFileInput[]) => {
      if (incoming.length === 0) return;

      const oversized = incoming.find((f) => getBufferByteLength(f.buffer) > MAX_OFFICE_FILE_BYTES);
      if (oversized) {
        setErrorMessage(`文件「${oversized.filename}」超过 20 MB 大小上限，请检查后重新选择。`);
        return;
      }

      setErrorMessage(null);
      setIsProcessing(true);
      const reqEpoch = workspaceEpochRef.current;

      const reportToFile = new Map<MonthlyReportParsed, MonthlyFileInput>();
      const actualItemsToFile = new Map<RawWorkItem[], MonthlyFileInput>();

      const registerPair = (report: MonthlyReportParsed, file?: MonthlyFileInput) => {
        if (!file) return;
        reportToFile.set(report, file);
        actualItemsToFile.set(report.actualItems, file);
      };

      const incomingReports: MonthlyReportParsed[] = [];
      try {
        for (const file of incoming) {
          const parsed = await parseMonthlyWorkbook(file);
          registerPair(parsed, file);
          incomingReports.push(parsed);
        }
      } catch (err) {
        if (workspaceEpochRef.current === reqEpoch) {
          setErrorMessage(
            err instanceof Error ? err.message : '月度考评表解析失败，请检查文件格式',
          );
          setIsProcessing(false);
        }
        return;
      }

      if (workspaceEpochRef.current !== reqEpoch) return;

      try {
        const activeSnapshot = snapshotCurrentActiveWorkspace();
        const savedMapSnapshot: Record<string, SavedPartitionWorkspace> = {
          ...partitionsByKey,
          ...(activeSnapshot ? { [activeSnapshot.key]: activeSnapshot } : {}),
        };

        const existingActiveReports = bundle?.reports ?? seedReports;
        for (const rep of existingActiveReports) {
          registerPair(rep, filesByMonth[rep.month]);
        }

        const combined = [...existingActiveReports, ...incomingReports];
        const partitions = partitionReportsByEmployeeYear(combined, {
          fallbackEmployeeName: meta.employeeName,
          fallbackYear: yearLocked ? meta.year : undefined,
        });

        if (partitions.length === 0) {
          setIsProcessing(false);
          return;
        }

        const lastIncoming = incomingReports[incomingReports.length - 1];
        const targetPartition =
          partitions.find((p) =>
            p.reports.some(
              (r) => r === lastIncoming || r.actualItems === lastIncoming.actualItems,
            ),
          ) ?? partitions[partitions.length - 1];

        const isSingleWorkspaceContinuation =
          partitions.length === 1 && Object.keys(savedMapSnapshot).length <= 1;

        const nextPartitionsMap: Record<string, SavedPartitionWorkspace> = {
          ...savedMapSnapshot,
        };

        if (
          isSingleWorkspaceContinuation &&
          activePartitionKey &&
          activePartitionKey !== partitions[0].key
        ) {
          delete nextPartitionsMap[activePartitionKey];
        }

        for (const part of partitions) {
          // Merge with any previously saved inactive partition sharing the exact same key
          let mergedPartReports = part.reports;
          const prevSaved = savedMapSnapshot[part.key];
          if (prevSaved && part.key !== activePartitionKey) {
            const prevReports = prevSaved.bundle?.reports ?? prevSaved.seedReports;
            for (const prevRep of prevReports) {
              registerPair(prevRep, prevSaved.filesByMonth[prevRep.month]);
            }
            const byMonth = new Map<number, MonthlyReportParsed>();
            for (const r of prevReports) byMonth.set(r.month, r);
            for (const r of part.reports) byMonth.set(r.month, r);
            mergedPartReports = Array.from(byMonth.values()).sort((a, b) => a.month - b.month);
          }

          const partSeedReports: MonthlyReportParsed[] = [];
          const partMonthlyFiles: MonthlyFileInput[] = [];
          const partFilesByMonth: Record<number, MonthlyFileInput> = {};

          for (const rep of mergedPartReports) {
            const matchedFile =
              reportToFile.get(rep) ?? actualItemsToFile.get(rep.actualItems);
            if (matchedFile) {
              partFilesByMonth[rep.month] = matchedFile;
              partMonthlyFiles.push(matchedFile);
            } else {
              partSeedReports.push(rep);
            }
          }

          const inheritActiveState =
            isSingleWorkspaceContinuation ||
            (activeSnapshot !== null && part.key === activeSnapshot.key);
          const baseWs = inheritActiveState ? activeSnapshot : prevSaved ?? null;

          const baseMeta: UserMetaSupplement = baseWs
            ? {
                ...baseWs.meta,
                year: part.year,
                employeeName: !isPlaceholderEmployeeName(baseWs.meta.employeeName)
                  ? baseWs.meta.employeeName
                  : !isPlaceholderEmployeeName(part.employeeName)
                    ? part.employeeName
                    : '',
              }
            : {
                ...createDefaultMeta(part.year),
                employeeName: !isPlaceholderEmployeeName(part.employeeName)
                  ? part.employeeName
                  : !isPlaceholderEmployeeName(meta.employeeName) && isSingleWorkspaceContinuation
                    ? meta.employeeName
                    : '',
                department: meta.department || '传感与仪器中心',
                jobTitle: meta.jobTitle || '工程师',
              };

          const builtWs = await buildWorkspaceFromInputs({
            key: part.key,
            partitionEmployeeName: part.employeeName,
            partitionYear: part.year,
            nextSeedReports: partSeedReports,
            nextMonthlyFiles: partMonthlyFiles,
            nextFilesByMonth: partFilesByMonth,
            nextPriorFileName: inheritActiveState
              ? priorFileName
              : baseWs?.priorFileName ?? null,
            nextPriorBuf: inheritActiveState ? priorBuffer : baseWs?.priorBuffer ?? null,
            metaHint: baseMeta,
            nextYearLocked: inheritActiveState ? yearLocked : baseWs?.yearLocked ?? false,
            existingSelections: inheritActiveState
              ? selectedOptions
              : baseWs?.selectedOptions ?? {},
            manualPatches: inheritActiveState
              ? userDisambigPatches
              : baseWs?.userDisambigPatches ?? [],
            activeLlmDisPatch: inheritActiveState
              ? llmDisambigPatch
              : baseWs?.llmDisambigPatch ?? null,
            activeLlmSynPatch: inheritActiveState
              ? llmSynthPatch
              : baseWs?.llmSynthPatch ?? null,
            activeDocOverrides: inheritActiveState
              ? docFieldOverrides
              : baseWs?.docFieldOverrides ?? {},
            activeSegOverrides: inheritActiveState
              ? segmentOverrides
              : baseWs?.segmentOverrides ?? {},
          });

          nextPartitionsMap[part.key] = builtWs;
        }

        if (workspaceEpochRef.current !== reqEpoch) return;

        // If the previous active workspace had no remaining reports in this split (e.g. empty placeholder replaced), clean stale key
        if (
          activePartitionKey &&
          !partitions.some((p) => p.key === activePartitionKey) &&
          !savedMapSnapshot[activePartitionKey]?.ledger
        ) {
          delete nextPartitionsMap[activePartitionKey];
        }

        const nextActiveWs = nextPartitionsMap[targetPartition.key];
        setPartitionsByKey(nextPartitionsMap);
        applyPartitionToActiveState(nextActiveWs);

        const totalPartitionsCount = Object.keys(nextPartitionsMap).length;
        const splitOccurred =
          partitions.length > 1 ||
          (totalPartitionsCount > 1 &&
            activePartitionKey !== null &&
            targetPartition.key !== activePartitionKey);

        if (splitOccurred) {
          setToastMessage('检测到不同人员或年度的月报，已按姓名与年度自动分仓隔离。');
        } else {
          const totalLoadedMonths =
            nextActiveWs.bundle?.reports.length ??
            nextActiveWs.monthlyFiles.length + nextActiveWs.seedReports.length;
          setToastMessage(`已载入 ${incoming.length} 份月报，当前共 ${totalLoadedMonths} 份。`);
        }
      } catch (err) {
        if (workspaceEpochRef.current === reqEpoch) {
          setErrorMessage(
            err instanceof Error ? err.message : '月度考评表解析失败，请检查文件格式',
          );
        }
      } finally {
        if (workspaceEpochRef.current === reqEpoch) {
          setIsProcessing(false);
        }
      }
    },
    [
      snapshotCurrentActiveWorkspace,
      partitionsByKey,
      bundle,
      seedReports,
      filesByMonth,
      meta,
      yearLocked,
      activePartitionKey,
      buildWorkspaceFromInputs,
      priorFileName,
      priorBuffer,
      selectedOptions,
      userDisambigPatches,
      llmDisambigPatch,
      llmSynthPatch,
      docFieldOverrides,
      segmentOverrides,
      applyPartitionToActiveState,
    ],
  );

  const handleSelectPartition = useCallback(
    (nextKey: string) => {
      if (!nextKey || nextKey === activePartitionKey) return;
      const target = partitionsByKey[nextKey];
      if (!target) return;

      const currentSnap = snapshotCurrentActiveWorkspace();
      if (currentSnap) {
        setPartitionsByKey((prev) => ({
          ...prev,
          [currentSnap.key]: currentSnap,
        }));
      }

      workspaceEpochRef.current += 1;
      setLlmStatus((prev) => (prev === 'running' ? 'ready' : prev));
      setErrorMessage(null);
      setIsExportOpen(false);
      applyPartitionToActiveState(target);
      setToastMessage(`已切换至「${target.label}」独立工作区。`);
    },
    [
      activePartitionKey,
      partitionsByKey,
      snapshotCurrentActiveWorkspace,
      applyPartitionToActiveState,
    ],
  );

  const handleRemoveMonthlyFile = useCallback(
    async (index: number) => {
      let nextSeedReports = [...seedReports];
      const nextFilesByMonth = { ...filesByMonth };

      if (bundle && bundle.reports.length > 0) {
        const targetReport = bundle.reports[index];
        if (!targetReport) return;
        const targetMonth = targetReport.month;
        nextSeedReports = nextSeedReports.filter((r) => r.month !== targetMonth);
        delete nextFilesByMonth[targetMonth];
      } else {
        const nextList = monthlyFiles.filter((_, idx) => idx !== index);
        const ok = await ingestAndBuild({
          nextSeedReports: [],
          nextMonthlyFiles: nextList,
          nextFilesByMonth: {},
          nextPriorFileName: priorFileName,
          nextPriorBuf: priorBuffer,
          metaHint: meta,
          nextYearLocked: yearLocked,
        });
        if (ok) {
          setToastMessage(
            nextList.length > 0 ? '已移除该月报文件并重算年度汇总。' : '已移除全部月报文件。',
          );
        }
        return;
      }

      const sortedMonths = Object.keys(nextFilesByMonth)
        .map((m) => Number(m))
        .sort((a, b) => a - b);
      const nextMonthlyFiles = sortedMonths.map((m) => nextFilesByMonth[m]);
      const hasRemaining = nextMonthlyFiles.length > 0 || nextSeedReports.length > 0;

      const ok = await ingestAndBuild({
        nextSeedReports,
        nextMonthlyFiles,
        nextFilesByMonth,
        nextPriorFileName: priorFileName,
        nextPriorBuf: priorBuffer,
        metaHint: meta,
        nextYearLocked: yearLocked,
      });
      if (ok) {
        setToastMessage(
          hasRemaining ? '已移除该月报文件并重算年度汇总。' : '已移除全部月报文件。',
        );
      }
    },
    [
      seedReports,
      filesByMonth,
      bundle,
      monthlyFiles,
      ingestAndBuild,
      priorFileName,
      priorBuffer,
      meta,
      yearLocked,
    ],
  );

  const handleLoadDemoSample = useCallback(async () => {
    clearWorkspaceStateInternal();
    const reqEpoch = workspaceEpochRef.current;
    setIsProcessing(true);

    try {
      const demoFiles = await loadBuiltinDemoMonthlyFiles();
      if (workspaceEpochRef.current !== reqEpoch) return;

      const demoFilesByMonth: Record<number, MonthlyFileInput> = {};
      for (const file of demoFiles) {
        const parsed = await parseMonthlyWorkbook(file);
        demoFilesByMonth[parsed.month] = file;
      }
      if (workspaceEpochRef.current !== reqEpoch) return;

      const sortedMonths = Object.keys(demoFilesByMonth)
        .map((m) => Number(m))
        .sort((a, b) => a - b);
      const orderedDemoFiles = sortedMonths.map((m) => demoFilesByMonth[m]);

      const ok = await ingestAndBuild({
        nextSeedReports: [],
        nextMonthlyFiles: orderedDemoFiles,
        nextFilesByMonth: demoFilesByMonth,
        nextPriorFileName: null,
        nextPriorBuf: null,
        metaHint: createDefaultMeta(DEFAULT_YEAR),
        nextYearLocked: false,
        patchesOverride: [],
        cleanContext: true,
      });
      if (ok && workspaceEpochRef.current === reqEpoch) {
        setCanvasView('word');
        setSidebarTab('data');
        setToastMessage('已载入 1–10 月示例数据，可在左侧核对工时或在右侧直接审阅导出。');
      }
    } catch (err) {
      if (workspaceEpochRef.current === reqEpoch) {
        setErrorMessage(err instanceof Error ? err.message : '载入示例数据失败');
        setIsProcessing(false);
      }
    }
  }, [clearWorkspaceStateInternal, ingestAndBuild]);

  const handleUploadPriorDocx = useCallback(
    async (name: string, buf: Uint8Array) => {
      if (buf.byteLength > MAX_OFFICE_FILE_BYTES) {
        setErrorMessage(`文件「${name}」超过 20 MB 大小上限，请检查后重新选择。`);
        return;
      }
      setErrorMessage(null);
      setPriorFileName(name);
      setPriorBuffer(buf);
      if (monthlyFiles.length === 0 && seedReports.length === 0) {
        setToastMessage(`已附带上年度考核表《${name}》，请继续导入本年度月报。`);
        return;
      }
      const ok = await ingestAndBuild({
        nextSeedReports: seedReports,
        nextMonthlyFiles: monthlyFiles,
        nextFilesByMonth: filesByMonth,
        nextPriorFileName: name,
        nextPriorBuf: buf,
        metaHint: meta,
        nextYearLocked: yearLocked,
      });
      if (ok) {
        setToastMessage(`已应用上年度考核表《${name}》基线信息。`);
      }
    },
    [monthlyFiles, seedReports, filesByMonth, meta, yearLocked, ingestAndBuild],
  );

  const handleChangeMeta = useCallback(
    (nextMeta: UserMetaSupplement) => {
      if (nextMeta.year !== meta.year) {
        setYearLocked(true);
      }

      const nextDocOverrides: Partial<Record<EditableDocField, string>> = {
        ...docFieldOverrides,
      };
      if (nextMeta.annualGoalsOverviewOverride !== meta.annualGoalsOverviewOverride) {
        if (nextMeta.annualGoalsOverviewOverride?.trim()) {
          nextDocOverrides.goalsOverview = nextMeta.annualGoalsOverviewOverride;
        } else {
          delete nextDocOverrides.goalsOverview;
        }
      }
      if (nextMeta.selfEvaluationOverride !== meta.selfEvaluationOverride) {
        if (nextMeta.selfEvaluationOverride?.trim()) {
          nextDocOverrides.selfEvaluation = nextMeta.selfEvaluationOverride;
        } else {
          delete nextDocOverrides.selfEvaluation;
        }
      }
      if (nextMeta.effortDirectionsOverride !== meta.effortDirectionsOverride) {
        if (nextMeta.effortDirectionsOverride?.trim()) {
          nextDocOverrides.effortDirections = nextMeta.effortDirectionsOverride;
        } else {
          delete nextDocOverrides.effortDirections;
        }
      }
      if (nextMeta.suggestionsOverride !== meta.suggestionsOverride) {
        if (nextMeta.suggestionsOverride?.trim()) {
          nextDocOverrides.suggestions = nextMeta.suggestionsOverride;
        } else {
          delete nextDocOverrides.suggestions;
        }
      }

      setDocFieldOverrides(nextDocOverrides);
      setMeta(nextMeta);

      if (bundle && disambiguation) {
        const rawNextLedger = recomputeLedgerWithArbitrations({
          bundle,
          disambiguation,
          meta: nextMeta,
          priorBaseline,
          selectedOptions,
          llmSynthesisPatch: llmSynthPatch,
        });
        setLedger(applyUserDocumentOverrides(rawNextLedger, nextDocOverrides, segmentOverrides));
      } else {
        setLedger((prev) => {
          if (!prev) return prev;
          const baseUpdated: CanonicalAnnualLedger = {
            ...prev,
            meta: nextMeta,
            document: {
              ...prev.document,
              coverYear: nextMeta.year,
              employeeName: nextMeta.employeeName,
              department: nextMeta.department,
              jobTitle: nextMeta.jobTitle,
            },
          };
          return applyUserDocumentOverrides(baseUpdated, nextDocOverrides, segmentOverrides);
        });
      }
    },
    [
      meta,
      docFieldOverrides,
      bundle,
      disambiguation,
      priorBaseline,
      selectedOptions,
      llmSynthPatch,
      segmentOverrides,
    ],
  );

  const rebuildFromManualPatches = useCallback(
    (nextPatches: LlmDisambiguationPatch[], notice: string) => {
      if (!bundle || !baseDisambiguation) return;
      setUserDisambigPatches(nextPatches);
      const nextDis = applyAllPatches(baseDisambiguation, llmDisambigPatch, nextPatches);
      setDisambiguation(nextDis);
      const rawNextLedger = recomputeLedgerWithArbitrations({
        bundle,
        disambiguation: nextDis,
        meta,
        priorBaseline,
        selectedOptions,
        llmSynthesisPatch: llmSynthPatch,
      });
      setLedger(applyUserDocumentOverrides(rawNextLedger, docFieldOverrides, segmentOverrides));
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
      docFieldOverrides,
      segmentOverrides,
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
      const rawNextLedger = recomputeLedgerWithArbitrations({
        bundle,
        disambiguation,
        meta,
        priorBaseline,
        selectedOptions: nextSelections,
        llmSynthesisPatch: llmSynthPatch,
      });
      setLedger(applyUserDocumentOverrides(rawNextLedger, docFieldOverrides, segmentOverrides));
    },
    [
      bundle,
      disambiguation,
      meta,
      priorBaseline,
      selectedOptions,
      llmSynthPatch,
      docFieldOverrides,
      segmentOverrides,
    ],
  );

  const handleAcceptAllRecommended = useCallback(() => {
    if (!bundle || !disambiguation || !ledger) return;
    const rec: Record<string, string> = {};
    for (const arb of ledger.arbitrations) {
      rec[arb.id] = arb.recommendedOptionId;
    }
    setSelectedOptions(rec);
    const rawNextLedger = recomputeLedgerWithArbitrations({
      bundle,
      disambiguation,
      meta,
      priorBaseline,
      selectedOptions: rec,
      llmSynthesisPatch: llmSynthPatch,
    });
    setLedger(applyUserDocumentOverrides(rawNextLedger, docFieldOverrides, segmentOverrides));
    setToastMessage(`已采用全部 ${ledger.arbitrations.length} 项推荐核对方案。`);
  }, [
    bundle,
    disambiguation,
    ledger,
    meta,
    priorBaseline,
    llmSynthPatch,
    docFieldOverrides,
    segmentOverrides,
  ]);

  const handleExportWorkspaceJson = useCallback(() => {
    if (!ledger) return;
    try {
      const snapshot = JSON.stringify(
        {
          version: 2,
          ledger,
          bundle,
          baseDisambiguation,
          disambiguation,
          selectedOptions,
          userDisambigPatches,
          docFieldOverrides,
          segmentOverrides,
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
    } catch (err) {
      setErrorMessage(err instanceof Error ? `保存工作台快照失败：${err.message}` : '保存工作台快照失败');
    }
  }, [
    ledger,
    bundle,
    baseDisambiguation,
    disambiguation,
    selectedOptions,
    userDisambigPatches,
    docFieldOverrides,
    segmentOverrides,
  ]);

  const handleImportWorkspaceJson = useCallback(
    (jsonText: string) => {
      if (new TextEncoder().encode(jsonText).byteLength > MAX_SNAPSHOT_JSON_BYTES) {
        setErrorMessage('快照文件超过 15 MB 大小上限，请检查后重新选择。');
        return;
      }

      try {
        const parsed = JSON.parse(jsonText) as {
          version?: number;
          ledger?: CanonicalAnnualLedger;
          bundle?: IngestionBundle | null;
          baseDisambiguation?: DisambiguationResult | null;
          disambiguation?: DisambiguationResult | null;
          selectedOptions?: Record<string, string>;
          userDisambigPatches?: LlmDisambiguationPatch[];
          docFieldOverrides?: Partial<Record<EditableDocField, string>>;
          segmentOverrides?: Record<string, SegmentOverridePatch>;
        };
        if (!parsed?.ledger?.document || !parsed?.ledger?.categories) {
          setErrorMessage('快照文件缺少年度汇总结构，请检查文件是否完整');
          return;
        }

        // Completely reset prior workspace state so zero previous employee/attachment/LLM state leaks
        clearWorkspaceStateInternal();

        const restoredDocOverrides = parsed.docFieldOverrides ?? {};
        const restoredSegOverrides: Record<string, SegmentOverridePatch> = {
          ...extractSegmentOverridesFromLedger(parsed.ledger),
          ...(parsed.segmentOverrides ?? {}),
        };
        const restoredLedger = applyUserDocumentOverrides(
          parsed.ledger,
          restoredDocOverrides,
          restoredSegOverrides,
        );

        const hasFullBundleReports =
          Boolean(parsed.bundle?.reports) && parsed.bundle!.reports.length > 0;
        const nextSeeds = hasFullBundleReports
          ? parsed.bundle!.reports
          : synthesizeSeedReportsFromLegacyLedger(restoredLedger);

        const empKeyName = !isPlaceholderEmployeeName(restoredLedger.meta.employeeName)
          ? restoredLedger.meta.employeeName.trim()
          : '未填姓名';
        const restoredYear = restoredLedger.meta.year || DEFAULT_YEAR;
        const partKey = `${empKeyName}::${restoredYear}`;

        const nextBundle = parsed.bundle && parsed.disambiguation ? parsed.bundle : null;
        const nextBaseDis =
          parsed.bundle && parsed.disambiguation
            ? (parsed.baseDisambiguation ?? parsed.disambiguation)
            : null;
        const nextDis = parsed.bundle && parsed.disambiguation ? parsed.disambiguation : null;
        const nextSelOpts =
          parsed.bundle && parsed.disambiguation ? (parsed.selectedOptions ?? {}) : {};
        const nextUserPatches =
          parsed.bundle && parsed.disambiguation ? (parsed.userDisambigPatches ?? []) : [];

        const restoredWs: SavedPartitionWorkspace = {
          key: partKey,
          label: formatPartitionLabel(restoredLedger.meta.employeeName, restoredYear),
          employeeName: restoredLedger.meta.employeeName,
          year: restoredYear,
          yearLocked: true,
          seedReports: nextSeeds,
          monthlyFiles: [],
          filesByMonth: {},
          priorFileName: null,
          priorBuffer: null,
          priorBaseline: null,
          meta: restoredLedger.meta,
          bundle: nextBundle,
          baseDisambiguation: nextBaseDis,
          disambiguation: nextDis,
          selectedOptions: nextSelOpts,
          userDisambigPatches: nextUserPatches,
          llmDisambigPatch: null,
          llmSynthPatch: null,
          docFieldOverrides: restoredDocOverrides,
          segmentOverrides: restoredSegOverrides,
          ledger: restoredLedger,
        };

        applyPartitionToActiveState(restoredWs);
        setPartitionsByKey({ [partKey]: restoredWs });
        setCanvasView('word');
        setSidebarTab('data');
        setErrorMessage(null);
        setToastMessage(`已恢复「${restoredLedger.meta.employeeName || '考核人'}」的工作台进度。`);
      } catch {
        setErrorMessage('快照 JSON 格式无效，请确认文件未损坏后重试');
      }
    },
    [clearWorkspaceStateInternal, applyPartitionToActiveState],
  );

  const handleResetWorkspace = useCallback(() => {
    clearWorkspaceStateInternal();
    setToastMessage('已清空工作台。');
  }, [clearWorkspaceStateInternal]);

  const handleTriggerLlmEnhance = useCallback(async () => {
    if (__ITEI_CANVAS_STANDALONE__) return;
    if (!bundle || !disambiguation || !ledger || llmStatus === 'running') return;

    const reqEpoch = workspaceEpochRef.current;
    const rawBaseDis = baseDisambiguation ?? disambiguation;
    const preLlmDis = applyAllPatches(rawBaseDis, null, userDisambigPatches);

    setLlmStatus('running');
    setErrorMessage(null);

    try {
      const disRes = await fetch('./api/annual/disambiguate', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          year: ledger.meta.year,
          clusters: preLlmDis.clusters.map((c) => ({
            projectId: c.projectId,
            canonicalName: c.canonicalName,
            primaryCategoryId: c.primaryCategoryId,
            aliases: c.aliases,
            sampleTexts: c.actualSpans.slice(0, 4).map((s) => s.cleanedText),
            months: Array.from(new Set(c.actualSpans.map((s) => s.month))),
          })),
        }),
      });
      if (!disRes.ok) {
        const msg = await readApiErrorMessage(disRes);
        throw new Error(msg);
      }
      const nextDisPatch = (await disRes.json()) as LlmDisambiguationPatch;
      if (workspaceEpochRef.current !== reqEpoch) return;

      // Immediately apply disambiguation patch and recompute intermediate ledger so /synthesize receives post-merge project IDs & hours
      const midDis = applyAllPatches(rawBaseDis, nextDisPatch, userDisambigPatches);
      const midSelections: Record<string, string> = {};
      for (const arb of midDis.arbitrations) {
        midSelections[arb.id] =
          selectedOptions[arb.id] || arb.selectedOptionId || arb.recommendedOptionId;
      }
      const midLedger = recomputeLedgerWithArbitrations({
        bundle,
        disambiguation: midDis,
        meta,
        priorBaseline,
        selectedOptions: midSelections,
        llmSynthesisPatch: null,
      });

      const synRes = await fetch('./api/annual/synthesize', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          year: midLedger.meta.year,
          employeeName: midLedger.meta.employeeName,
          department: midLedger.meta.department,
          totalAnnualDays: midLedger.totalAnnualDays,
          categories: ITEI_CATEGORIES.map((cat) => ({
            categoryId: cat.id,
            categoryName: cat.name,
            reconciledDays: midLedger.categories[cat.id].reconciledDays,
            projects: midLedger.categories[cat.id].projects.map((p) => ({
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
      if (!synRes.ok) {
        const msg = await readApiErrorMessage(synRes);
        throw new Error(msg);
      }
      const nextSynPatch = (await synRes.json()) as LlmSynthesisPatch;
      if (workspaceEpochRef.current !== reqEpoch) return;

      const finalRawLedger = recomputeLedgerWithArbitrations({
        bundle,
        disambiguation: midDis,
        meta,
        priorBaseline,
        selectedOptions: midSelections,
        llmSynthesisPatch: nextSynPatch,
      });
      const finalLedger = applyUserDocumentOverrides(
        finalRawLedger,
        docFieldOverrides,
        segmentOverrides,
      );

      if (workspaceEpochRef.current !== reqEpoch) return;

      setLlmDisambigPatch(nextDisPatch);
      setLlmSynthPatch(nextSynPatch);
      setDisambiguation(midDis);
      setSelectedOptions(midSelections);
      setLedger(finalLedger);
      setLlmStatus('ready');
      setToastMessage('智能润色已完成并同步更新成稿。');
    } catch (err) {
      if (workspaceEpochRef.current !== reqEpoch) return;
      setErrorMessage(
        err instanceof Error ? `智能润色调用失败（${err.message}）` : '智能润色调用失败',
      );
      setLlmStatus('ready');
    }
  }, [
    bundle,
    disambiguation,
    baseDisambiguation,
    ledger,
    llmStatus,
    applyAllPatches,
    userDisambigPatches,
    selectedOptions,
    meta,
    priorBaseline,
    docFieldOverrides,
    segmentOverrides,
  ]);

  const handleUpdateSegment = useCallback(
    (segmentId: string, patch: SegmentOverridePatch) => {
      setLedger((prev) => {
        if (!prev) return prev;
        let matchedKey: string | null = null;
        const nextSegments = { ...prev.document.categorySegments };
        for (const cat of ITEI_CATEGORIES) {
          nextSegments[cat.id] = (nextSegments[cat.id] ?? []).map((seg) => {
            if (seg.segmentId === segmentId) {
              matchedKey = getSegmentOverrideKey(seg);
              return { ...seg, ...patch };
            }
            return seg;
          });
        }
        setSegmentOverrides((prevOverrides) => {
          const baseExisting =
            (matchedKey ? prevOverrides[matchedKey] : undefined) ??
            prevOverrides[segmentId] ??
            {};
          const mergedPatch = { ...baseExisting, ...patch };
          return {
            ...prevOverrides,
            ...(matchedKey ? { [matchedKey]: mergedPatch } : {}),
            [segmentId]: mergedPatch,
          };
        });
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
    setDocFieldOverrides((prev) => ({
      ...prev,
      [field]: value,
    }));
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
      const acceptedKeys: Record<string, SegmentOverridePatch> = {};
      const nextSegments = { ...prev.document.categorySegments };
      for (const cat of ITEI_CATEGORIES) {
        nextSegments[cat.id] = (nextSegments[cat.id] ?? []).map((seg) => {
          if (seg.mode === 'pending') {
            acceptedKeys[getSegmentOverrideKey(seg)] = { mode: 'accepted' };
            acceptedKeys[seg.segmentId] = { mode: 'accepted' };
            return { ...seg, mode: 'accepted' };
          }
          return seg;
        });
      }
      if (Object.keys(acceptedKeys).length > 0) {
        setSegmentOverrides((prevOverrides) => {
          const next = { ...prevOverrides };
          for (const [k, p] of Object.entries(acceptedKeys)) {
            next[k] = { ...(next[k] ?? {}), ...p };
          }
          return next;
        });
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

  const partitionOptions: PartitionOptionItem[] = useMemo(() => {
    const keys = Object.keys(partitionsByKey);
    if (keys.length <= 1) return [];
    return keys.map((key) => {
      if (key === activePartitionKey && ledger) {
        return {
          key,
          label: formatPartitionLabel(ledger.meta.employeeName, ledger.meta.year),
        };
      }
      return {
        key,
        label: partitionsByKey[key].label,
      };
    });
  }, [partitionsByKey, activePartitionKey, ledger]);

  const baseFileStem = ledger
    ? `${ledger.meta.employeeName || '考核人'}${ledger.meta.year}年度`
    : '仪综所年度总结';

  const handleExportXlsx = useCallback(async () => {
    if (!ledger) return;
    setBusyExport('xlsx');
    setErrorMessage(null);
    try {
      const bytes = await exportAnnualXlsx(ledger);
      triggerBrowserDownload(
        bytes,
        '年度总结.xlsx',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      );
      setToastMessage('导出完成：年度总结.xlsx');
    } catch (err) {
      setErrorMessage(err instanceof Error ? `导出年度台账失败：${err.message}` : '导出年度台账失败');
    } finally {
      setBusyExport(null);
    }
  }, [ledger]);

  const handleExportCleanDocx = useCallback(async () => {
    if (!ledger) return;
    setBusyExport('docx-clean');
    setErrorMessage(null);
    try {
      const bytes = await exportAnnualDocx(ledger, { trackChangesMode: false });
      triggerBrowserDownload(
        bytes,
        `${baseFileStem}年终总结_正式清稿.docx`,
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      );
      setToastMessage(`导出完成：${baseFileStem}年终总结_正式清稿.docx`);
    } catch (err) {
      setErrorMessage(err instanceof Error ? `导出正式清稿失败：${err.message}` : '导出正式清稿失败');
    } finally {
      setBusyExport(null);
    }
  }, [ledger, baseFileStem]);

  const handleExportTrackDocx = useCallback(async () => {
    if (!ledger) return;
    setBusyExport('docx-track');
    setErrorMessage(null);
    try {
      const bytes = await exportAnnualDocx(ledger, { trackChangesMode: true });
      triggerBrowserDownload(
        bytes,
        `${baseFileStem}年终总结_修订溯源版.docx`,
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      );
      setToastMessage(`导出完成：${baseFileStem}年终总结_修订溯源版.docx`);
    } catch (err) {
      setErrorMessage(
        err instanceof Error ? `导出修订溯源版失败：${err.message}` : '导出修订溯源版失败',
      );
    } finally {
      setBusyExport(null);
    }
  }, [ledger, baseFileStem]);

  const handleExportPptx = useCallback(async () => {
    if (!ledger) return;
    setBusyExport('pptx');
    setErrorMessage(null);
    try {
      const bytes = await exportAnnualPptx(ledger);
      triggerBrowserDownload(
        bytes,
        `${baseFileStem}述职报告.pptx`,
        'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      );
      setToastMessage(`导出完成：${baseFileStem}述职报告.pptx`);
    } catch (err) {
      setErrorMessage(err instanceof Error ? `导出述职报告失败：${err.message}` : '导出述职报告失败');
    } finally {
      setBusyExport(null);
    }
  }, [ledger, baseFileStem]);

  const handleExportAllZip = useCallback(async () => {
    if (!ledger) return;
    setBusyExport('zip');
    setErrorMessage(null);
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
    } catch (err) {
      setErrorMessage(err instanceof Error ? `打包导出失败：${err.message}` : '打包导出失败');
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
        partitions={partitionOptions}
        activePartitionKey={activePartitionKey}
        onSelectPartition={handleSelectPartition}
        viewer={viewer}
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
          onUploadError={(msg) => setErrorMessage(msg)}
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
            onUploadError={(msg) => setErrorMessage(msg)}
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
