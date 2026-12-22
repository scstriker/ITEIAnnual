import React, { useCallback, useMemo, useRef, useState } from 'react';
import {
  IconAlertCircle,
  IconAlertTriangle,
  IconArrowRight,
  IconCheck,
  IconInfoCircle,
  IconListDetails,
  IconLoader2,
  IconRefresh,
  IconTrash,
  IconUpload,
} from '@tabler/icons-react';
import type {
  CentiDays,
  IngestionBundle,
  IsolatedUploadRecord,
  MonthlyFileInput,
  MonthlyReportParsed,
  SourceMonthManifestEntry,
} from '../core/contract';
import type { DuplicateUploadRecord } from '../core/ingest';
import { formatCentiDays, toCentiDays } from '../core/workdays';
import type { CapturedSessionFence } from '../state/sessionFence';
import { readFileBytes } from './labels';
import '../styles/quickMode.css';

const ALL_MONTHS = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12] as const;
const MAX_SINGLE_FILE_BYTES = 20 * 1024 * 1024;
const FIXED_YEAR = 2026;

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
  employeeName: string;
  department: string;
  onChangeEmployeeName: (value: string) => void;
  onChangeDepartment: (value: string) => void;
  isProcessing?: boolean;
  bundle?: IngestionBundle | null;
  manifestEntriesByMonth?: Partial<Record<number, SourceMonthManifestEntry>>;
  bookTotalCentiDays?: CentiDays;
  duplicateFiles?: DuplicateUploadRecord[];
  isolatedFiles?: IsolatedUploadRecord[];
  unassignedFiles?: LandingUnassignedFile[];
  monthConflicts?: LandingMonthConflictItem[];
  uploadError?: string | null;
  hasPendingSourceOps?: boolean;
  hasManualMerges?: boolean;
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
  onGoToOrganize: () => void;
  onGoToPreview: () => void;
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
      return '非 2026 年已隔离';
    case 'oversized':
      return '超过 20MB 已拦截';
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
    employeeName,
    department,
    onChangeEmployeeName,
    onChangeDepartment,
    isProcessing = false,
    bundle,
    manifestEntriesByMonth,
    bookTotalCentiDays,
    duplicateFiles = [],
    isolatedFiles = [],
    unassignedFiles = [],
    monthConflicts = [],
    uploadError,
    hasPendingSourceOps = false,
    hasManualMerges = false,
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
    onGoToOrganize,
    onGoToPreview,
  } = props;

  const [isBatchDragActive, setIsBatchDragActive] = useState(false);
  const [dragOverMonth, setDragOverMonth] = useState<number | null>(null);
  const [localError, setLocalError] = useState<string | null>(null);
  const [isReadingLocal, setIsReadingLocal] = useState(false);
  const [assignDraftById, setAssignDraftById] = useState<Record<string, string>>({});

  const batchInputRef = useRef<HTMLInputElement | null>(null);
  const singleSlotInputRef = useRef<HTMLInputElement | null>(null);
  const pendingSlotMonthRef = useRef<number | null>(null);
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
    return [];
  }, [duplicateFiles]);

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

  const isBusy = isProcessing || isReadingLocal;
  const hasBlockingPending =
    hasPendingSourceOps || unassignedFiles.length > 0 || monthConflicts.length > 0;
  const hasName = employeeName.trim().length > 0;
  const canProceed = hasName && coveredMonths.length > 0 && !isBusy && !hasBlockingPending;

  const proceedDisabledReason = useMemo(() => {
    if (isReadingLocal || isProcessing) return '正在处理月报文件，请稍候。';
    if (unassignedFiles.length > 0) return '存在待指派月份的文件，请先指定 1–12 月或移除。';
    if (monthConflicts.length > 0) return '存在同月冲突文件，请先确认保留原文件或替换为新文件。';
    if (hasPendingSourceOps) return '当前仍有正在进行的操作，请稍候。';
    if (coveredMonths.length === 0) return '请先上传至少 1 份 2026 年月度工作考评表（.xlsx）。';
    if (!hasName) return '请先填写姓名（必填）后再继续。';
    return null;
  }, [
    isReadingLocal,
    isProcessing,
    unassignedFiles.length,
    monthConflicts.length,
    hasPendingSourceOps,
    coveredMonths.length,
    hasName,
  ]);

  const processSelectedFiles = useCallback(
    async (fileList: FileList | File[], explicitMonth?: number) => {
      const files = Array.from(fileList);
      if (files.length === 0) return;

      const uploadFence = onCaptureUploadFence?.() ?? null;
      const isStillValid = (): boolean => (uploadFence ? uploadFence.isValid() : true);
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
            errors.push(`文件“${file.name}”为旧版 .xls 格式，请另存为 .xlsx 后上传。`);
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
        void processSelectedFiles([files[0]], targetMonth);
      }
      e.target.value = '';
    },
    [processSelectedFiles],
  );

  const openSingleMonthPicker = useCallback(
    (month: number) => {
      if (isBusy) return;
      pendingSlotMonthRef.current = month;
      singleSlotInputRef.current?.click();
    },
    [isBusy],
  );

  const handlePanelDragOver = useCallback(
    (e: React.DragEvent<HTMLDivElement>) => {
      if (isBusy) return;
      e.preventDefault();
      if (!isBatchDragActive) setIsBatchDragActive(true);
    },
    [isBusy, isBatchDragActive],
  );

  const handlePanelDragLeave = useCallback((e: React.DragEvent<HTMLDivElement>) => {
    if (e.currentTarget.contains(e.relatedTarget as Node | null)) return;
    setIsBatchDragActive(false);
    setDragOverMonth(null);
  }, []);

  const handlePanelDrop = useCallback(
    (e: React.DragEvent<HTMLDivElement>) => {
      if (isBusy) return;
      e.preventDefault();
      setIsBatchDragActive(false);
      setDragOverMonth(null);
      if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
        void processSelectedFiles(e.dataTransfer.files);
      }
    },
    [isBusy, processSelectedFiles],
  );

  const handleCellDragOver = useCallback(
    (month: number, e: React.DragEvent<HTMLDivElement>) => {
      if (isBusy) return;
      e.preventDefault();
      e.stopPropagation();
      setDragOverMonth(month);
      setIsBatchDragActive(false);
    },
    [isBusy],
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
      if (isBusy) return;
      e.preventDefault();
      e.stopPropagation();
      setDragOverMonth(null);
      setIsBatchDragActive(false);
      if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
        void processSelectedFiles([e.dataTransfer.files[0]], month);
      }
    },
    [isBusy, processSelectedFiles],
  );

  const handleDismissError = useCallback(() => {
    setLocalError(null);
    onDismissUploadError?.();
  }, [onDismissUploadError]);

  return (
    <main className="itei-landing-root" aria-label="2026 年月报上传">
      <input
        ref={batchInputRef}
        type="file"
        accept=".xlsx"
        multiple
        disabled={isBusy}
        className="itei-q-hidden-input"
        aria-label="批量选择月度工作考评表"
        onChange={handleBatchInputChange}
      />
      <input
        ref={singleSlotInputRef}
        type="file"
        accept=".xlsx"
        disabled={isBusy}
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
        {/* 首屏手填署名栏（仅使用本处输入，绝不从文件名或表格中识别姓名） */}
        <div className="itei-signature-bar" role="region" aria-label="考核表署名信息">
          <div className="itei-signature-field">
            <label htmlFor="itei-input-employee-name" className="itei-signature-label">
              姓名
            </label>
            <input
              id="itei-input-employee-name"
              type="text"
              required
              autoComplete="off"
              className="itei-signature-input"
              placeholder="必填，用于封面与导出文件名"
              value={employeeName}
              onChange={(e) => onChangeEmployeeName(e.target.value)}
            />
          </div>
          <div className="itei-signature-field">
            <label htmlFor="itei-input-department" className="itei-signature-label">
              部门（选填）
            </label>
            <input
              id="itei-input-department"
              type="text"
              autoComplete="off"
              className="itei-signature-input"
              placeholder="可留空"
              value={department}
              onChange={(e) => onChangeDepartment(e.target.value)}
            />
          </div>
        </div>

        {/* 汇总摘要栏 */}
        <div className="itei-landing-summary-bar">
          <div className="itei-landing-metrics" role="region" aria-label="上传汇总摘要">
            <div className="itei-landing-metric">
              <span className="itei-landing-metric-label">考评年度</span>
              <span className="itei-landing-metric-value">{FIXED_YEAR} 年</span>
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
              <span className="itei-landing-metric-label">原表天数</span>
              <span className="itei-landing-metric-value">{formatCentiDays(totalBookCentiDays)} 天</span>
            </div>
          </div>

          <div className="itei-landing-upload-actions">
            <span className="itei-landing-upload-hint">支持点击单格、拖入单格或批量拖入（单文件上限 20 MB，仅限本机内存处理）</span>
            <button
              type="button"
              className="itei-q-btn itei-q-btn-primary"
              disabled={isBusy}
              onClick={() => batchInputRef.current?.click()}
            >
              {isBusy ? (
                <IconLoader2 size={16} stroke={1.75} aria-hidden="true" />
              ) : (
                <IconUpload size={16} stroke={1.75} aria-hidden="true" />
              )}
              {isBusy ? '正在处理月报...' : '批量选择月报'}
            </button>
          </div>
        </div>

        {/* 已有手动合并时的变更影响提示（T05） */}
        {hasManualMerges && (
          <div className="itei-landing-notices">
            <div className="itei-q-banner itei-q-banner-info" role="note">
              <div className="itei-q-banner-main">
                <IconInfoCircle size={16} stroke={1.75} className="itei-q-banner-icon" aria-hidden="true" />
                <div className="itei-q-banner-content">
                  <p className="itei-q-banner-title">当前已有手动合并记录</p>
                  <p className="itei-q-banner-desc">
                    仅查看本页、取消替换或上传重复/无效文件会保留现有合并与撤销记录；实际新增、替换或移除月报成功后，将保留其余月份与署名，并清除手动合并与撤销记录。
                  </p>
                </div>
              </div>
            </div>
          </div>
        )}

        {/* 内联异常 / 去重 / 隔离 / 待指派 / 同月冲突提示区 */}
        {(displayError ||
          unassignedFiles.length > 0 ||
          monthConflicts.length > 0 ||
          mergedIsolatedFiles.length > 0 ||
          mergedDuplicateNames.length > 0 ||
          invalidWorkdayAnomalies.length > 0) && (
          <div className="itei-landing-notices">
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

            {unassignedFiles.length > 0 && (
              <div className="itei-q-banner itei-q-banner-warning" role="region" aria-label="待指派月份文件">
                <div className="itei-q-banner-main">
                  <IconAlertTriangle size={16} stroke={1.75} className="itei-q-banner-icon" aria-hidden="true" />
                  <div className="itei-q-banner-content">
                    <p className="itei-q-banner-title">
                      待指派月份（{unassignedFiles.length} 份）：请人工选择归属 1–12 月或移除
                    </p>
                    <ul className="itei-landing-inline-list">
                      {unassignedFiles.map((item) => {
                        const selectedMonthStr = assignDraftById[item.id] ?? '';
                        const selectedMonthNum = Number(selectedMonthStr);
                        const hasChosenMonth =
                          Number.isInteger(selectedMonthNum) &&
                          selectedMonthNum >= 1 &&
                          selectedMonthNum <= 12;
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
                                value={selectedMonthStr}
                                disabled={isBusy}
                                onChange={(e) => {
                                  setAssignDraftById((prev) => ({ ...prev, [item.id]: e.target.value }));
                                }}
                              >
                                <option value="">请选择月份</option>
                                {ALL_MONTHS.map((m) => (
                                  <option key={m} value={String(m)}>
                                    {m} 月{reportsByMonth.has(m) ? '（已有文件）' : ''}
                                  </option>
                                ))}
                              </select>
                              <button
                                type="button"
                                className="itei-q-btn itei-q-btn-sm itei-q-btn-primary"
                                disabled={isBusy || !hasChosenMonth || !onAssignUnassignedFile}
                                onClick={() => {
                                  if (hasChosenMonth) {
                                    onAssignUnassignedFile?.(item.id, selectedMonthNum);
                                  }
                                }}
                              >
                                确认指派
                              </button>
                              <button
                                type="button"
                                className="itei-q-btn itei-q-btn-sm"
                                disabled={isBusy || !onRemoveUnassignedFile}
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
                              内容哈希不一致，需确认是否替换。
                              {hasManualMerges ? '替换成功后将清除当前手动合并与撤销记录。' : ''}
                            </span>
                          </div>
                          <div className="itei-landing-inline-item-actions">
                            <button
                              type="button"
                              className="itei-q-btn itei-q-btn-sm"
                              disabled={isBusy || !onResolveMonthConflict}
                              onClick={() => onResolveMonthConflict?.(conflict.id, 'keep')}
                            >
                              保留原文件
                            </button>
                            <button
                              type="button"
                              className="itei-q-btn itei-q-btn-sm itei-q-btn-primary"
                              disabled={isBusy || !onResolveMonthConflict}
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
                            : dup.matchedFilename && dup.matchedFilename !== dup.filename
                              ? `${dup.filename}（与 ${dup.matchedFilename} 相同）`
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
                tabIndex={isFilled ? undefined : isBusy ? -1 : 0}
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
                        {filename}
                      </p>
                      <span className="itei-month-meta">
                        {periodText}
                        {sourceTag ? ` · ${sourceTag}` : ''}
                      </span>
                      <span className="itei-month-days">{monthDaysText}</span>
                      {slotNote && <span className="itei-month-note">{slotNote}</span>}
                    </div>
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

        {/* 统一流程入口：整理工作（可跳过） / 直接预览 */}
        <div className="itei-landing-entry-bar">
          <button
            type="button"
            className="itei-entry-btn is-advanced"
            disabled={!canProceed}
            onClick={onGoToOrganize}
          >
            <span className="itei-entry-btn-text">
              <span className="itei-entry-btn-title">
                <IconListDetails size={18} stroke={1.75} aria-hidden="true" />
                整理工作（可选）
              </span>
              <span className="itei-entry-btn-desc">搜索原文、手动合并并支持撤销；也可直接跳过</span>
            </span>
            <IconArrowRight size={20} stroke={1.75} aria-hidden="true" />
          </button>

          <button
            type="button"
            className="itei-entry-btn is-quick"
            disabled={!canProceed}
            onClick={onGoToPreview}
          >
            <span className="itei-entry-btn-text">
              <span className="itei-entry-btn-title">
                <IconArrowRight size={18} stroke={1.75} aria-hidden="true" />
                直接预览并下载
              </span>
              <span className="itei-entry-btn-desc">保留全部原始条目，核对出处并下载 Word</span>
            </span>
            <IconArrowRight size={20} stroke={1.75} aria-hidden="true" />
          </button>
        </div>

        {proceedDisabledReason && (
          <div className="itei-landing-entry-reason" role="status">
            {proceedDisabledReason}
          </div>
        )}
      </section>
    </main>
  );
}
