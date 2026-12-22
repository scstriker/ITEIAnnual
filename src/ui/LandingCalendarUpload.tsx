import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  IconAdjustments,
  IconAlertCircle,
  IconAlertTriangle,
  IconArrowRight,
  IconBolt,
  IconCheck,
  IconInfoCircle,
  IconLoader2,
  IconLock,
  IconPlayerPlay,
  IconRefresh,
  IconTrash,
  IconUpload,
  IconX,
} from '@tabler/icons-react';
import type {
  CentiDays,
  IngestionBundle,
  IsolatedUploadRecord,
  LockedTrackMode,
  MonthlyFileInput,
  MonthlyReportParsed,
  QuickWizardStep,
  SourceMonthManifestEntry,
  SummaryYear,
} from '../core/contract';
import {
  formatNormalizedReportDisplayName,
  isPlaceholderEmployeeName,
  type DuplicateUploadRecord,
} from '../core/ingest';
import { formatCentiDays, toCentiDays } from '../core/workdays';
import type { CapturedSessionFence } from '../state/sessionFence';
import { readFileBytes } from './labels';
import '../styles/quickMode.css';

const ALL_MONTHS = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12] as const;
const MAX_SINGLE_FILE_BYTES = 20 * 1024 * 1024;

export interface LandingUnassignedFile {
  id: string;
  filename: string;
  fileHash?: string;
  reason: string;
  inferredSheetMonth?: number | null;
  inferredFilenameMonth?: number | null;
  report?: MonthlyReportParsed;
}

export interface LandingMonthConflictItem {
  id: string;
  month: number;
  existingFilename: string;
  incomingFilename: string;
  existingHash?: string;
  incomingHash?: string;
  existingPeriodText?: string;
  incomingPeriodText?: string;
}

export interface LandingCalendarUploadProps {
  selectedYear: SummaryYear;
  isProcessing?: boolean;
  isLocked?: boolean;
  collapsedLockedQuick?: boolean;
  lockedQuickStep?: QuickWizardStep;
  lockedSourceEmployeeName?: string | null;
  lockedCoveredMonths?: number[];
  onResumeQuickWizard?: () => void;
  bundle?: IngestionBundle | null;
  manifestEntriesByMonth?: Partial<Record<number, SourceMonthManifestEntry>>;
  bookTotalCentiDays?: CentiDays;
  duplicateFiles?: DuplicateUploadRecord[];
  isolatedFiles?: IsolatedUploadRecord[];
  unassignedFiles?: LandingUnassignedFile[];
  monthConflicts?: LandingMonthConflictItem[];
  uploadError?: string | null;
  isLocking?: boolean;
  hasPendingSourceOps?: boolean;
  onCaptureUploadFence?: () => CapturedSessionFence | null;
  onReadingStateChange?: (isReading: boolean) => void;
  onUploadFiles: (files: MonthlyFileInput[], preCapturedFence?: CapturedSessionFence | null) => void;
  onRemoveMonth?: (month: number) => void;
  onAssignUnassignedFile?: (id: string, targetMonth: number) => void;
  onRemoveUnassignedFile?: (id: string) => void;
  onResolveMonthConflict?: (conflictId: string, decision: 'keep' | 'replace') => void;
  onDismissDuplicateNotices?: () => void;
  onDismissIsolatedNotices?: () => void;
  onDismissUploadError?: () => void;
  onConfirmLock: (mode: LockedTrackMode) => boolean | void | Promise<boolean | void>;
}

function ensureErrorPrefix(message: string): string {
  const trimmed = message.trim();
  if (!trimmed) return '';
  return trimmed.startsWith('错误：') ? trimmed : `错误：${trimmed}`;
}

function formatMonthList(months: number[]): string {
  const sorted = [...new Set(months)].filter((m) => m >= 1 && m <= 12).sort((a, b) => a - b);
  if (sorted.length === 0) return '无';
  return `${sorted.join('、')} 月`;
}

function formatIsolatedReasonLabel(reason: IsolatedUploadRecord['reason']): string {
  switch (reason) {
    case 'cross_year':
      return '跨年已隔离';
    case 'cross_employee':
      return '跨人已隔离';
    case 'oversized':
      return '超过20MB已拦截';
    case 'corrupted':
      return '文件损坏已隔离';
    case 'invalid_workday':
      return '工时异常已隔离';
  }
}

function computeReportBookCentiDays(report: MonthlyReportParsed): CentiDays {
  if (typeof report.computedCategorySumCentiDays === 'number') {
    return report.computedCategorySumCentiDays;
  }
  if (typeof report.reportedTotalCentiDays === 'number') {
    return report.reportedTotalCentiDays;
  }
  return toCentiDays(Math.max(0, report.computedCategorySumDays || report.reportedTotalDays || 0));
}

function formatPeriodSummary(report?: MonthlyReportParsed, entry?: SourceMonthManifestEntry): string {
  const raw = (report?.periodText ?? entry?.rawPeriodText ?? '').replace(/\u3000/g, ' ').trim();
  if (!raw) {
    const year = report?.yearHint ?? entry?.sourceYear;
    const month = report?.month ?? entry?.confirmedMonth;
    return year && month ? `${year}年${month}月` : '';
  }
  const lines = raw
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter(Boolean);
  return lines[0] ?? raw;
}

function formatMonthSourceTag(source?: SourceMonthManifestEntry['monthSource']): string | null {
  switch (source) {
    case 'slot':
      return '人工指定';
    case 'sheet_period':
      return '表内周期';
    case 'sheet_aux':
      return '附表识别';
    case 'filename':
      return '文件名识别';
    default:
      return null;
  }
}

function isAcceptedExcelFile(file: File): boolean {
  return /\.xlsx$/i.test(file.name);
}

export function LandingCalendarUpload(props: LandingCalendarUploadProps): JSX.Element {
  const {
    selectedYear,
    isProcessing = false,
    isLocked = false,
    collapsedLockedQuick = false,
    lockedQuickStep = 1,
    lockedSourceEmployeeName,
    lockedCoveredMonths,
    onResumeQuickWizard,
    bundle,
    manifestEntriesByMonth,
    bookTotalCentiDays,
    duplicateFiles = [],
    isolatedFiles = [],
    unassignedFiles = [],
    monthConflicts = [],
    uploadError,
    isLocking = false,
    hasPendingSourceOps = false,
    onCaptureUploadFence,
    onReadingStateChange,
    onUploadFiles,
    onRemoveMonth,
    onAssignUnassignedFile,
    onRemoveUnassignedFile,
    onResolveMonthConflict,
    onDismissDuplicateNotices,
    onDismissIsolatedNotices,
    onDismissUploadError,
    onConfirmLock,
  } = props;

  const [isBatchDragActive, setIsBatchDragActive] = useState(false);
  const [dragOverMonth, setDragOverMonth] = useState<number | null>(null);
  const [localError, setLocalError] = useState<string | null>(null);
  const [isReadingLocal, setIsReadingLocal] = useState(false);
  const [pendingLockMode, setPendingLockMode] = useState<LockedTrackMode | null>(null);
  const [assignDraftById, setAssignDraftById] = useState<Record<string, number>>({});

  const batchInputRef = useRef<HTMLInputElement | null>(null);
  const singleSlotInputRef = useRef<HTMLInputElement | null>(null);
  const pendingSlotMonthRef = useRef<number | null>(null);
  const selectedYearRef = useRef(selectedYear);
  selectedYearRef.current = selectedYear;
  const readingCountRef = useRef(0);

  const reportsByMonth = useMemo(() => {
    const map = new Map<number, MonthlyReportParsed>();
    for (const report of bundle?.reports ?? []) {
      if (report.month >= 1 && report.month <= 12) {
        map.set(report.month, report);
      }
    }
    return map;
  }, [bundle]);

  const coveredMonths = useMemo(() => {
    const monthSet = new Set<number>();
    for (const m of bundle?.coveredMonths ?? []) {
      if (m >= 1 && m <= 12) monthSet.add(m);
    }
    for (const report of bundle?.reports ?? []) {
      if (report.month >= 1 && report.month <= 12) monthSet.add(report.month);
    }
    if (manifestEntriesByMonth) {
      for (const m of ALL_MONTHS) {
        if (manifestEntriesByMonth[m]) monthSet.add(m);
      }
    }
    return [...monthSet].sort((a, b) => a - b);
  }, [bundle, manifestEntriesByMonth]);

  const missingMonths = useMemo(() => {
    const coveredSet = new Set(coveredMonths);
    return ALL_MONTHS.filter((m) => !coveredSet.has(m));
  }, [coveredMonths]);

  const sourceEmployeeName = useMemo(() => {
    const candidate = bundle?.employeeName ?? '';
    if (candidate && !isPlaceholderEmployeeName(candidate)) {
      return candidate;
    }
    for (const m of ALL_MONTHS) {
      const name = manifestEntriesByMonth?.[m]?.sourceEmployeeName ?? reportsByMonth.get(m)?.employeeName;
      if (name && !isPlaceholderEmployeeName(name)) {
        return name;
      }
    }
    return null;
  }, [bundle, manifestEntriesByMonth, reportsByMonth]);

  const totalBookCentiDays = useMemo(() => {
    if (typeof bookTotalCentiDays === 'number' && Number.isSafeInteger(bookTotalCentiDays) && bookTotalCentiDays >= 0) {
      return bookTotalCentiDays;
    }
    let sum = 0;
    for (const report of bundle?.reports ?? []) {
      sum += computeReportBookCentiDays(report);
    }
    return sum;
  }, [bookTotalCentiDays, bundle]);

  const mergedDuplicateNames = useMemo<DuplicateUploadRecord[]>(() => {
    if (duplicateFiles.length > 0) return duplicateFiles;
    const legacyNames = bundle?.duplicateFilenames ?? [];
    return legacyNames.map((filename) => ({
      filename,
      fileHash: '',
      matchedFilename: '已导入文件',
    }));
  }, [duplicateFiles, bundle]);

  const mergedIsolatedFiles = useMemo(() => {
    if (isolatedFiles.length > 0) return isolatedFiles;
    return bundle?.isolatedFiles ?? [];
  }, [isolatedFiles, bundle]);

  const invalidWorkdayAnomalies = useMemo(() => {
    return (bundle?.allAnomalies ?? []).filter(
      (item) =>
        item.type === 'INVALID_WORKDAY_VALUE' ||
        item.type === 'CONFLICTING_SHEET_PERIOD',
    );
  }, [bundle]);

  const displayError = useMemo(() => {
    const raw = uploadError ?? localError;
    return raw ? ensureErrorPrefix(raw) : null;
  }, [uploadError, localError]);

  const isBusy = isProcessing || isReadingLocal || isLocking;
  const hasBlockingPending =
    hasPendingSourceOps || unassignedFiles.length > 0 || monthConflicts.length > 0;
  const canLock = !isLocked && coveredMonths.length > 0 && !isBusy && !hasBlockingPending;

  const lockDisabledReason = useMemo(() => {
    if (isReadingLocal || isProcessing) return '正在读取并核验月报文件，完成后可选择模式。';
    if (isLocking) return '正在提交锁定事务，请稍候。';
    if (unassignedFiles.length > 0) return '存在待指派月份的文件，请先指派 1–12 月或移除后再锁定。';
    if (monthConflicts.length > 0) return '存在同月冲突文件，请先确认保留原文件或替换为新文件。';
    if (hasPendingSourceOps) return '当前仍有待完成的上传或核验操作，请稍候。';
    if (coveredMonths.length === 0) return '请先上传至少 1 份月度工作考评表（.xlsx）。';
    return null;
  }, [
    isReadingLocal,
    isProcessing,
    isLocking,
    unassignedFiles.length,
    monthConflicts.length,
    hasPendingSourceOps,
    coveredMonths.length,
  ]);

  useEffect(() => {
    if (!pendingLockMode) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !isLocking) {
        setPendingLockMode(null);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [pendingLockMode, isLocking]);

  const processSelectedFiles = useCallback(
    async (fileList: FileList | File[], explicitMonth?: number) => {
      const files = Array.from(fileList);
      if (files.length === 0) return;

      const targetYearAtStart = selectedYearRef.current;
      const uploadFence = onCaptureUploadFence?.() ?? null;
      const isStillValid = (): boolean =>
        uploadFence ? uploadFence.isValid() : selectedYearRef.current === targetYearAtStart;
      if (!isStillValid()) return;

      readingCountRef.current += 1;
      setLocalError(null);
      setIsReadingLocal(true);
      onReadingStateChange?.(true);
      const validInputs: MonthlyFileInput[] = [];
      const errors: string[] = [];

      try {
        for (const file of files) {
          if (/\.xls$/i.test(file.name)) {
            errors.push(`文件“${file.name}”为旧版 .xls 格式，请使用 Excel 另存为 .xlsx 后上传。`);
            continue;
          }
          if (!isAcceptedExcelFile(file)) {
            errors.push(`文件“${file.name}”不是 .xlsx 月报格式，请上传有效的 .xlsx 文件。`);
            continue;
          }
          if (file.size > MAX_SINGLE_FILE_BYTES) {
            errors.push(`文件“${file.name}”超过 20 MB 单文件上限，已拦截。`);
            continue;
          }
          try {
            const buffer = await readFileBytes(file);
            if (!isStillValid()) return;
            validInputs.push({
              filename: file.name,
              buffer,
              lastModified: file.lastModified,
              targetMonth: explicitMonth,
            });
          } catch {
            if (!isStillValid()) return;
            errors.push(`文件“${file.name}”读取失败，请确认文件未被占用后重试。`);
          }
        }

        if (!isStillValid()) return;
        if (errors.length > 0) {
          setLocalError(ensureErrorPrefix(errors.join(' ')));
        }
        if (validInputs.length > 0) {
          onUploadFiles(validInputs, uploadFence);
        }
      } finally {
        readingCountRef.current = Math.max(0, readingCountRef.current - 1);
        if (readingCountRef.current === 0) {
          setIsReadingLocal(false);
          onReadingStateChange?.(false);
        }
      }
    },
    [onCaptureUploadFence, onReadingStateChange, onUploadFiles],
  );

  const handleBatchInputChange = useCallback(
    (e: React.ChangeEvent<HTMLInputElement>) => {
      const files = e.target.files;
      if (files && files.length > 0) {
        void processSelectedFiles(files);
      }
      e.target.value = '';
    },
    [processSelectedFiles],
  );

  const handleSingleSlotInputChange = useCallback(
    (e: React.ChangeEvent<HTMLInputElement>) => {
      const files = e.target.files;
      const targetMonth = pendingSlotMonthRef.current ?? undefined;
      pendingSlotMonthRef.current = null;
      if (files && files.length > 0) {
        const firstOnly = [files[0]];
        void processSelectedFiles(firstOnly, targetMonth);
      }
      e.target.value = '';
    },
    [processSelectedFiles],
  );

  const openSingleMonthPicker = useCallback(
    (month: number) => {
      if (isLocked || isBusy) return;
      pendingSlotMonthRef.current = month;
      singleSlotInputRef.current?.click();
    },
    [isLocked, isBusy],
  );

  const handlePanelDragOver = useCallback(
    (e: React.DragEvent<HTMLDivElement>) => {
      if (isLocked || isBusy) return;
      e.preventDefault();
      if (!isBatchDragActive) setIsBatchDragActive(true);
    },
    [isLocked, isBusy, isBatchDragActive],
  );

  const handlePanelDragLeave = useCallback((e: React.DragEvent<HTMLDivElement>) => {
    if (e.currentTarget.contains(e.relatedTarget as Node | null)) return;
    setIsBatchDragActive(false);
    setDragOverMonth(null);
  }, []);

  const handlePanelDrop = useCallback(
    (e: React.DragEvent<HTMLDivElement>) => {
      if (isLocked || isBusy) return;
      e.preventDefault();
      setIsBatchDragActive(false);
      setDragOverMonth(null);
      if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
        void processSelectedFiles(e.dataTransfer.files);
      }
    },
    [isLocked, isBusy, processSelectedFiles],
  );

  const handleCellDragOver = useCallback(
    (month: number, e: React.DragEvent<HTMLDivElement>) => {
      if (isLocked || isBusy) return;
      e.preventDefault();
      e.stopPropagation();
      setDragOverMonth(month);
      setIsBatchDragActive(false);
    },
    [isLocked, isBusy],
  );

  const handleCellDragLeave = useCallback(
    (month: number, e: React.DragEvent<HTMLDivElement>) => {
      if (e.currentTarget.contains(e.relatedTarget as Node | null)) return;
      if (dragOverMonth === month) setDragOverMonth(null);
    },
    [dragOverMonth],
  );

  const handleCellDrop = useCallback(
    (month: number, e: React.DragEvent<HTMLDivElement>) => {
      if (isLocked || isBusy) return;
      e.preventDefault();
      e.stopPropagation();
      setDragOverMonth(null);
      setIsBatchDragActive(false);
      if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
        const firstOnly = [e.dataTransfer.files[0]];
        void processSelectedFiles(firstOnly, month);
      }
    },
    [isLocked, isBusy, processSelectedFiles],
  );

  const handleDismissError = useCallback(() => {
    setLocalError(null);
    onDismissUploadError?.();
  }, [onDismissUploadError]);

  const handleConfirmPendingLock = useCallback(async () => {
    if (!pendingLockMode || isLocking) return;
    const mode = pendingLockMode;
    try {
      const outcome = await onConfirmLock(mode);
      if (outcome !== false) {
        setPendingLockMode(null);
      }
    } catch {
      // 由外层保留错误提示与确认层
    }
  }, [pendingLockMode, isLocking, onConfirmLock]);

  // 锁定且处于收起向导态：仅展示极简恢复卡片，绝不露出可编辑日历
  if (isLocked && collapsedLockedQuick) {
    const lockedCount = (lockedCoveredMonths ?? coveredMonths).length;
    const lockedEmp = lockedSourceEmployeeName || sourceEmployeeName || '已锁定人员';
    return (
      <main className="itei-landing-root" aria-label="快速模式恢复入口">
        <section className="itei-collapsed-resume-card" aria-labelledby="itei-resume-title">
          <div className="itei-collapsed-resume-head">
            <h2 id="itei-resume-title" className="itei-collapsed-resume-title">
              快速模式向导已收起
            </h2>
            <span className="itei-q-badge itei-q-badge-navy">
              <IconLock size={14} stroke={1.75} aria-hidden="true" />
              源表已锁定
            </span>
          </div>

          <div className="itei-collapsed-resume-meta">
            <div>
              <span className="itei-collapsed-resume-meta-label">考评年度</span>
              <span className="itei-q-tabular">{selectedYear} 年</span>
            </div>
            <div>
              <span className="itei-collapsed-resume-meta-label">源人员</span>
              <span>{lockedEmp}</span>
            </div>
            <div>
              <span className="itei-collapsed-resume-meta-label">已锁定月报</span>
              <span className="itei-q-tabular">{lockedCount} 个月</span>
            </div>
            <div>
              <span className="itei-collapsed-resume-meta-label">当前向导进度</span>
              <span className="itei-q-tabular">第 {lockedQuickStep} / 5 步</span>
            </div>
          </div>

          <div className="itei-q-banner itei-q-banner-info" role="status">
            <div className="itei-q-banner-main">
              <IconInfoCircle size={16} stroke={1.75} className="itei-q-banner-icon" aria-hidden="true" />
              <div className="itei-q-banner-content">
                已保存当前向导进度与点选内容。锁定后不可补传、替换或删除单月文件，如需更改源文件只能点击顶栏“重新开始”清空当前年度。
              </div>
            </div>
          </div>

          <div className="itei-collapsed-resume-foot">
            <span className="itei-landing-upload-hint">可继续完成 5 步纯点选并正式生成清稿与述职报告。</span>
            <button
              type="button"
              className="itei-q-btn itei-q-btn-primary"
              onClick={onResumeQuickWizard}
              disabled={!onResumeQuickWizard}
            >
              <IconPlayerPlay size={16} stroke={1.75} aria-hidden="true" />
              继续快速向导
            </button>
          </div>
        </section>
      </main>
    );
  }

  return (
    <main className="itei-landing-root" aria-label="月度考评表日历上传">
      <input
        ref={batchInputRef}
        type="file"
        accept=".xlsx"
        multiple
        className="itei-q-hidden-input"
        aria-label="批量选择月度工作考评表"
        onChange={handleBatchInputChange}
      />
      <input
        ref={singleSlotInputRef}
        type="file"
        accept=".xlsx"
        className="itei-q-hidden-input"
        aria-label="选择单月工作考评表"
        onChange={handleSingleSlotInputChange}
      />

      <section
        className={`itei-landing-panel${isBatchDragActive ? ' is-drag-active' : ''}`}
        onDragOver={handlePanelDragOver}
        onDragLeave={handlePanelDragLeave}
        onDrop={handlePanelDrop}
      >
        {/* 汇总摘要栏 */}
        <div className="itei-landing-summary-bar">
          <div className="itei-landing-metrics" role="region" aria-label="上传汇总摘要">
            <div className="itei-landing-metric">
              <span className="itei-landing-metric-label">考评年度</span>
              <span className="itei-landing-metric-value">{selectedYear} 年</span>
            </div>
            <div className="itei-landing-metric">
              <span className="itei-landing-metric-label">源人员</span>
              <span className={`itei-landing-metric-value${sourceEmployeeName ? '' : ' is-muted'}`}>
                {sourceEmployeeName ?? '待识别'}
              </span>
            </div>
            <div className="itei-landing-metric">
              <span className="itei-landing-metric-label">已识别月数</span>
              <span className="itei-landing-metric-value">{coveredMonths.length} / 12 月</span>
            </div>
            <div className="itei-landing-metric">
              <span className="itei-landing-metric-label">缺月</span>
              <span className={`itei-landing-metric-value${missingMonths.length === 0 ? '' : ' is-muted'}`}>
                {missingMonths.length === 0 ? '无缺月' : formatMonthList(missingMonths)}
              </span>
            </div>
            <div className="itei-landing-metric">
              <span className="itei-landing-metric-label">账面天数</span>
              <span className="itei-landing-metric-value">{formatCentiDays(totalBookCentiDays)} 天</span>
            </div>
          </div>

          <div className="itei-landing-upload-actions">
            <span className="itei-landing-upload-hint">支持点击单格、拖入单格或批量拖入（单文件上限 20 MB）</span>
            <button
              type="button"
              className="itei-q-btn itei-q-btn-primary"
              disabled={isLocked || isBusy}
              onClick={() => batchInputRef.current?.click()}
            >
              {isBusy ? (
                <IconLoader2 size={16} stroke={1.75} aria-hidden="true" />
              ) : (
                <IconUpload size={16} stroke={1.75} aria-hidden="true" />
              )}
              {isBusy ? '正在解析月报...' : '批量选择月报'}
            </button>
          </div>
        </div>

        {/* 日历内联异常 / 去重 / 隔离 / 待指派 / 同月冲突提示区 */}
        {(displayError ||
          unassignedFiles.length > 0 ||
          monthConflicts.length > 0 ||
          mergedIsolatedFiles.length > 0 ||
          mergedDuplicateNames.length > 0 ||
          invalidWorkdayAnomalies.length > 0) && (
          <div className="itei-landing-notices">
            {/* 错误横幅：本页唯一允许使用 --brand-red 的位置 */}
            {displayError && (
              <div className="itei-q-banner itei-q-banner-danger" role="alert">
                <div className="itei-q-banner-main">
                  <IconAlertCircle size={16} stroke={1.75} className="itei-q-banner-icon" aria-hidden="true" />
                  <div className="itei-q-banner-content">
                    <p className="itei-q-banner-title">{displayError}</p>
                  </div>
                </div>
                <button
                  type="button"
                  className="itei-q-btn itei-q-btn-sm"
                  onClick={handleDismissError}
                  aria-label="关闭错误提示"
                >
                  关闭
                </button>
              </div>
            )}

            {/* 待指派月份队列 */}
            {unassignedFiles.length > 0 && (
              <div className="itei-q-banner itei-q-banner-warning" role="region" aria-label="待指派月份文件">
                <div className="itei-q-banner-main">
                  <IconAlertTriangle size={16} stroke={1.75} className="itei-q-banner-icon" aria-hidden="true" />
                  <div className="itei-q-banner-content">
                    <p className="itei-q-banner-title">
                      待指派月份（{unassignedFiles.length} 份）：请人工指定归属 1–12 月或移除
                    </p>
                    <ul className="itei-landing-inline-list">
                      {unassignedFiles.map((item) => {
                        const suggested =
                          item.inferredSheetMonth ?? item.inferredFilenameMonth ?? 1;
                        const selectedMonth = assignDraftById[item.id] ?? suggested;
                        return (
                          <li key={item.id} className="itei-landing-inline-item">
                            <div className="itei-landing-inline-item-meta">
                              <span className="itei-landing-inline-item-title">{item.filename}</span>
                              <span className="itei-landing-inline-item-sub">
                                {item.reason}
                                {item.inferredSheetMonth ? ` · 表内线索：${item.inferredSheetMonth} 月` : ''}
                                {item.inferredFilenameMonth ? ` · 文件名线索：${item.inferredFilenameMonth} 月` : ''}
                              </span>
                            </div>
                            <div className="itei-landing-inline-item-actions">
                              <select
                                className="itei-landing-select"
                                aria-label={`为 ${item.filename} 选择目标月份`}
                                value={selectedMonth}
                                disabled={isLocked || isBusy}
                                onChange={(e) => {
                                  const nextMonth = Number(e.target.value);
                                  setAssignDraftById((prev) => ({ ...prev, [item.id]: nextMonth }));
                                }}
                              >
                                {ALL_MONTHS.map((m) => (
                                  <option key={m} value={m}>
                                    {m} 月{reportsByMonth.has(m) ? '（已有文件）' : ''}
                                  </option>
                                ))}
                              </select>
                              <button
                                type="button"
                                className="itei-q-btn itei-q-btn-sm itei-q-btn-primary"
                                disabled={isLocked || isBusy || !onAssignUnassignedFile}
                                onClick={() => onAssignUnassignedFile?.(item.id, selectedMonth)}
                              >
                                指派至 {selectedMonth} 月
                              </button>
                              <button
                                type="button"
                                className="itei-q-btn itei-q-btn-sm"
                                disabled={isLocked || isBusy || !onRemoveUnassignedFile}
                                onClick={() => onRemoveUnassignedFile?.(item.id)}
                              >
                                移除
                              </button>
                            </div>
                          </li>
                        );
                      })}
                    </ul>
                  </div>
                </div>
              </div>
            )}

            {/* 同月异哈希冲突 */}
            {monthConflicts.length > 0 && (
              <div className="itei-q-banner itei-q-banner-warning" role="region" aria-label="同月文件冲突">
                <div className="itei-q-banner-main">
                  <IconAlertTriangle size={16} stroke={1.75} className="itei-q-banner-icon" aria-hidden="true" />
                  <div className="itei-q-banner-content">
                    <p className="itei-q-banner-title">
                      同月文件冲突（{monthConflicts.length} 处）：请确认保留原文件或替换为新文件
                    </p>
                    <ul className="itei-landing-inline-list">
                      {monthConflicts.map((conflict) => (
                        <li key={conflict.id} className="itei-landing-inline-item">
                          <div className="itei-landing-inline-item-meta">
                            <span className="itei-landing-inline-item-title">
                              {conflict.month} 月：{conflict.existingFilename} 与 {conflict.incomingFilename}
                            </span>
                            <span className="itei-landing-inline-item-sub">
                              内容哈希不一致，需人工确认最终采用的月报版本。
                            </span>
                          </div>
                          <div className="itei-landing-inline-item-actions">
                            <button
                              type="button"
                              className="itei-q-btn itei-q-btn-sm"
                              disabled={isLocked || isBusy || !onResolveMonthConflict}
                              onClick={() => onResolveMonthConflict?.(conflict.id, 'keep')}
                            >
                              保留原文件
                            </button>
                            <button
                              type="button"
                              className="itei-q-btn itei-q-btn-sm itei-q-btn-primary"
                              disabled={isLocked || isBusy || !onResolveMonthConflict}
                              onClick={() => onResolveMonthConflict?.(conflict.id, 'replace')}
                            >
                              替换为新文件
                            </button>
                          </div>
                        </li>
                      ))}
                    </ul>
                  </div>
                </div>
              </div>
            )}

            {/* 跨年/跨人/损坏/超限隔离提示 */}
            {mergedIsolatedFiles.length > 0 && (
              <div className="itei-q-banner itei-q-banner-warning" role="status">
                <div className="itei-q-banner-main">
                  <IconAlertTriangle size={16} stroke={1.75} className="itei-q-banner-icon" aria-hidden="true" />
                  <div className="itei-q-banner-content">
                    <p className="itei-q-banner-title">
                      已隔离异常文件（{mergedIsolatedFiles.length} 份），不阻塞其余有效月份
                    </p>
                    <ul className="itei-landing-inline-list">
                      {mergedIsolatedFiles.map((rec, idx) => (
                        <li key={`${rec.filename}-${rec.reason}-${idx}`} className="itei-landing-inline-item">
                          <div className="itei-landing-inline-item-meta">
                            <span className="itei-landing-inline-item-title">
                              {rec.filename}（{formatIsolatedReasonLabel(rec.reason)}）
                            </span>
                            <span className="itei-landing-inline-item-sub">
                              {ensureErrorPrefix(rec.message)}
                            </span>
                          </div>
                        </li>
                      ))}
                    </ul>
                  </div>
                </div>
                {onDismissIsolatedNotices && (
                  <button
                    type="button"
                    className="itei-q-btn itei-q-btn-sm"
                    onClick={onDismissIsolatedNotices}
                  >
                    知道了
                  </button>
                )}
              </div>
            )}

            {/* 重复文件哈希去重提示 */}
            {mergedDuplicateNames.length > 0 && (
              <div className="itei-q-banner itei-q-banner-info" role="status">
                <div className="itei-q-banner-main">
                  <IconInfoCircle size={16} stroke={1.75} className="itei-q-banner-icon" aria-hidden="true" />
                  <div className="itei-q-banner-content">
                    <p className="itei-q-banner-title">
                      已自动去重 {mergedDuplicateNames.length} 份重复文件（按原始字节 SHA-256 校验，仅计入一次）
                    </p>
                    <p className="itei-q-banner-desc">
                      {mergedDuplicateNames
                        .map((dup) =>
                          dup.matchedMonth
                            ? `${dup.filename}（与 ${dup.matchedMonth} 月相同）`
                            : dup.filename,
                        )
                        .join('、')}
                    </p>
                  </div>
                </div>
                {onDismissDuplicateNotices && (
                  <button
                    type="button"
                    className="itei-q-btn itei-q-btn-sm"
                    onClick={onDismissDuplicateNotices}
                  >
                    知道了
                  </button>
                )}
              </div>
            )}

            {/* 解析级工时或周期异常内联提示 */}
            {invalidWorkdayAnomalies.length > 0 && (
              <div className="itei-q-banner itei-q-banner-warning" role="status">
                <div className="itei-q-banner-main">
                  <IconAlertTriangle size={16} stroke={1.75} className="itei-q-banner-icon" aria-hidden="true" />
                  <div className="itei-q-banner-content">
                    <p className="itei-q-banner-title">
                      检测到 {invalidWorkdayAnomalies.length} 项单元格异常，请核对原表
                    </p>
                    <p className="itei-q-banner-desc">
                      {invalidWorkdayAnomalies.map((a) => ensureErrorPrefix(a.message)).join('；')}
                    </p>
                  </div>
                </div>
              </div>
            )}
          </div>
        )}

        {/* 1—12 月日历格子 */}
        <div className="itei-landing-grid" role="list" aria-label="1至12月考评表状态日历">
          {ALL_MONTHS.map((month) => {
            const report = reportsByMonth.get(month);
            const manifestEntry = manifestEntriesByMonth?.[month];
            const isFilled = Boolean(report || manifestEntry);
            const isDragOver = dragOverMonth === month;
            const monthLabel = String(month).padStart(2, '0');
            const sourceTag = formatMonthSourceTag(report?.monthSource ?? manifestEntry?.monthSource);
            const slotNote = report?.slotDiscrepancyNote ?? manifestEntry?.slotDiscrepancyNote;
            const displayName = report
              ? report.displayName ||
                formatNormalizedReportDisplayName(report.employeeName || sourceEmployeeName || '', month)
              : manifestEntry?.filename ?? '';
            const filename = report?.filename ?? manifestEntry?.filename ?? '';
            const periodText = formatPeriodSummary(report, manifestEntry);
            const monthDaysText = report
              ? `${formatCentiDays(computeReportBookCentiDays(report))} 天`
              : manifestEntry
                ? '已就绪'
                : '';

            const cellClass = [
              'itei-month-cell',
              isFilled ? 'is-filled' : 'is-empty',
              isDragOver && 'is-drag-over',
            ]
              .filter(Boolean)
              .join(' ');

            return (
              <div
                key={month}
                role="listitem"
                tabIndex={isFilled ? undefined : isLocked || isBusy ? -1 : 0}
                className={cellClass}
                aria-label={`${month} 月：${isFilled ? `已识别 ${filename}` : '待上传，点击或拖入文件'}`}
                onClick={isFilled ? undefined : () => openSingleMonthPicker(month)}
                onKeyDown={
                  isFilled
                    ? undefined
                    : (e) => {
                        if (e.key === 'Enter' || e.key === ' ') {
                          e.preventDefault();
                          openSingleMonthPicker(month);
                        }
                      }
                }
                onDragOver={(e) => handleCellDragOver(month, e)}
                onDragLeave={(e) => handleCellDragLeave(month, e)}
                onDrop={(e) => handleCellDrop(month, e)}
              >
                <div className="itei-month-cell-head">
                  <span className="itei-month-num">
                    {monthLabel}
                    <span className="itei-month-num-unit">月</span>
                  </span>
                  {isFilled ? (
                    <span
                      className={`itei-q-badge ${
                        slotNote ? 'itei-q-badge-warning' : 'itei-q-badge-success'
                      }`}
                    >
                      {slotNote ? (
                        <IconAlertTriangle size={12} stroke={1.75} aria-hidden="true" />
                      ) : (
                        <IconCheck size={12} stroke={1.75} aria-hidden="true" />
                      )}
                      {slotNote ? '有提示' : '已识别'}
                    </span>
                  ) : (
                    <span className="itei-q-badge">待上传</span>
                  )}
                </div>

                {isFilled ? (
                  <>
                    <div className="itei-month-cell-body">
                      <p className="itei-month-filename" title={filename}>
                        {displayName || filename}
                      </p>
                      <span className="itei-month-meta">
                        {periodText}
                        {sourceTag ? ` · ${sourceTag}` : ''}
                      </span>
                      <span className="itei-month-days">{monthDaysText}</span>
                      {slotNote && <span className="itei-month-note">{slotNote}</span>}
                    </div>
                    {!isLocked && (
                      <div className="itei-month-cell-actions">
                        <button
                          type="button"
                          className="itei-q-btn itei-q-btn-sm"
                          disabled={isBusy}
                          onClick={() => openSingleMonthPicker(month)}
                        >
                          <IconRefresh size={13} stroke={1.75} aria-hidden="true" />
                          替换
                        </button>
                        {onRemoveMonth && (
                          <button
                            type="button"
                            className="itei-q-btn itei-q-btn-sm"
                            disabled={isBusy}
                            onClick={() => onRemoveMonth(month)}
                          >
                            <IconTrash size={13} stroke={1.75} aria-hidden="true" />
                            移除
                          </button>
                        )}
                      </div>
                    )}
                  </>
                ) : (
                  <div className="itei-month-empty-cta">
                    <IconUpload size={16} stroke={1.75} aria-hidden="true" />
                    <span>点击或拖入本月 Excel</span>
                  </div>
                )}
              </div>
            );
          })}
        </div>

        {/* 底部并排双入口按钮 */}
        <div className="itei-landing-entry-bar">
          <button
            type="button"
            className="itei-entry-btn is-quick"
            disabled={!canLock}
            onClick={() => setPendingLockMode('quick')}
          >
            <span className="itei-entry-btn-text">
              <span className="itei-entry-btn-title">
                <IconBolt size={18} stroke={1.75} aria-hidden="true" />
                快速模式
              </span>
              <span className="itei-entry-btn-desc">5 步纯点选向导，一键生成只读清稿与述职报告</span>
            </span>
            <IconArrowRight size={20} stroke={1.75} aria-hidden="true" />
          </button>

          <button
            type="button"
            className="itei-entry-btn is-advanced"
            disabled={!canLock}
            onClick={() => setPendingLockMode('advanced')}
          >
            <span className="itei-entry-btn-text">
              <span className="itei-entry-btn-title">
                <IconAdjustments size={18} stroke={1.75} aria-hidden="true" />
                高级模式
              </span>
              <span className="itei-entry-btn-desc">互补矩阵合拆、Word 点句溯源改稿与 PPT 生成</span>
            </span>
            <IconArrowRight size={20} stroke={1.75} aria-hidden="true" />
          </button>
        </div>

        {lockDisabledReason && (
          <div className="itei-landing-entry-reason" role="status">
            {lockDisabledReason}
          </div>
        )}
      </section>

      {/* 双入口锁定确认层：高级模式严格内联展开（零弹窗），快速模式可用确认层（用户确认前绝不触发 onConfirmLock） */}
      {pendingLockMode && (
        <div
          className={pendingLockMode === 'advanced' ? 'itei-inline-lock-confirm' : 'itei-q-backdrop'}
          role={pendingLockMode === 'advanced' ? 'region' : 'dialog'}
          aria-modal={pendingLockMode === 'advanced' ? undefined : 'true'}
          aria-labelledby="itei-lock-dialog-title"
          onClick={(e) => {
            if (pendingLockMode === 'quick' && e.target === e.currentTarget && !isLocking) {
              setPendingLockMode(null);
            }
          }}
        >
          <div className="itei-lock-dialog">
            <div className="itei-lock-dialog-head">
              <h2 id="itei-lock-dialog-title" className="itei-lock-dialog-title">
                <IconLock size={18} stroke={1.75} aria-hidden="true" />
                确认锁定源文件并进入{pendingLockMode === 'quick' ? '快速模式' : '高级模式'}
              </h2>
              <button
                type="button"
                className="itei-q-btn itei-q-btn-icon"
                disabled={isLocking}
                aria-label="关闭确认框"
                onClick={() => setPendingLockMode(null)}
              >
                <IconX size={16} stroke={1.75} aria-hidden="true" />
              </button>
            </div>

            <div className="itei-lock-dialog-body">
              <div className="itei-lock-kv-grid">
                <div className="itei-lock-kv-cell">
                  <div className="itei-lock-kv-label">将锁定年度</div>
                  <div className="itei-lock-kv-value">{selectedYear} 年</div>
                </div>
                <div className="itei-lock-kv-cell">
                  <div className="itei-lock-kv-label">源人员</div>
                  <div className="itei-lock-kv-value">{sourceEmployeeName ?? '未识别人员'}</div>
                </div>
                <div className="itei-lock-kv-cell">
                  <div className="itei-lock-kv-label">有效月份（{coveredMonths.length} 个月）</div>
                  <div className="itei-lock-kv-value">{formatMonthList(coveredMonths)}</div>
                </div>
                <div className="itei-lock-kv-cell">
                  <div className="itei-lock-kv-label">缺月</div>
                  <div className="itei-lock-kv-value">{missingMonths.length === 0 ? '无' : formatMonthList(missingMonths)}</div>
                </div>
                <div className="itei-lock-kv-cell">
                  <div className="itei-lock-kv-label">账面合计工时</div>
                  <div className="itei-lock-kv-value">{formatCentiDays(totalBookCentiDays)} 天</div>
                </div>
                <div className="itei-lock-kv-cell">
                  <div className="itei-lock-kv-label">目标轨道</div>
                  <div className="itei-lock-kv-value">
                    {pendingLockMode === 'quick' ? '快速模式（5步纯点选）' : '高级模式（四步工作台）'}
                  </div>
                </div>
              </div>

              <div className="itei-q-banner itei-q-banner-warning" role="note">
                <div className="itei-q-banner-main">
                  <IconAlertTriangle size={16} stroke={1.75} className="itei-q-banner-icon" aria-hidden="true" />
                  <div className="itei-q-banner-content">
                    锁定后不可补传、替换或删除单月文件，如需更改源文件只能点击顶栏“重新开始”清空当前年度。同一年度会话内不可跨模式切换。
                  </div>
                </div>
              </div>
            </div>

            <div className="itei-lock-dialog-foot">
              <button
                type="button"
                className="itei-q-btn"
                disabled={isLocking}
                onClick={() => setPendingLockMode(null)}
              >
                取消
              </button>
              <button
                type="button"
                className="itei-q-btn itei-q-btn-primary"
                disabled={isLocking}
                onClick={() => void handleConfirmPendingLock()}
              >
                {isLocking ? (
                  <IconLoader2 size={16} stroke={1.75} aria-hidden="true" />
                ) : (
                  <IconLock size={16} stroke={1.75} aria-hidden="true" />
                )}
                {isLocking
                  ? '正在锁定...'
                  : `确认锁定并进入${pendingLockMode === 'quick' ? '快速模式' : '高级模式'}`}
              </button>
            </div>
          </div>
        </div>
      )}
    </main>
  );
}
