import React, { useCallback, useMemo, useRef, useState } from 'react';
import {
  IconAlertCircle,
  IconAlertTriangle,
  IconArrowRight,
  IconInfoCircle,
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
import { ConfirmActionModal } from './ConfirmActionModal';
import { readFileBytes } from './labels';
import '../styles/quickMode.css';

type LandingConfirmDialogState =
  | {
      kind: 'remove_month';
      month: number;
      filename: string;
      daysText: string;
    }
  | {
      kind: 'assign_unassigned';
      id: string;
      filename: string;
      targetMonth: number;
      hasExistingInTargetMonth: boolean;
    }
  | {
      kind: 'remove_unassigned';
      id: string;
      filename: string;
    }
  | {
      kind: 'resolve_conflict';
      conflictId: string;
      month: number;
      existingFilename: string;
      incomingFilename: string;
      decision: 'keep' | 'replace';
    }
  | {
      kind: 'go_organize';
    }
  | {
      kind: 'go_preview';
    };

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
  const [confirmDialog, setConfirmDialog] = useState<LandingConfirmDialogState | null>(null);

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

  const missingMonths = useMemo(
    () => ALL_MONTHS.filter((m) => !coveredMonths.includes(m)),
    [coveredMonths],
  );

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
    if (isReadingLocal || isProcessing) return '正在处理月报';
    if (unassignedFiles.length > 0) return '请先指派或移除待定月份文件';
    if (monthConflicts.length > 0) return '请先确认同月冲突文件';
    if (hasPendingSourceOps) return '正在处理，请稍候';
    if (coveredMonths.length === 0) return '请先上传月报';
    if (!hasName) return '请填写姓名';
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
        {/* 顶部单行工具栏：左侧手填署名 + 右侧简洁统计与批量选择 */}
        <div className="itei-landing-toolbar">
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
                placeholder="必填"
                value={employeeName}
                onChange={(e) => onChangeEmployeeName(e.target.value)}
              />
            </div>
            <div className="itei-signature-field">
              <label htmlFor="itei-input-department" className="itei-signature-label">
                部门
              </label>
              <input
                id="itei-input-department"
                type="text"
                autoComplete="off"
                className="itei-signature-input is-dept"
                placeholder="选填"
                value={department}
                onChange={(e) => onChangeDepartment(e.target.value)}
              />
            </div>
          </div>

          <div className="itei-landing-upload-actions" role="region" aria-label="上传汇总摘要">
            <span className={`itei-landing-stat-line${coveredMonths.length === 0 ? ' is-empty' : ''}`}>
              <span>{coveredMonths.length} / 12 月</span>
              <span className="itei-landing-stat-dot" aria-hidden="true">·</span>
              <span>{formatCentiDays(totalBookCentiDays)} 天</span>
            </span>
            <button
              type="button"
              className="itei-q-btn itei-landing-upload-btn"
              disabled={isBusy}
              onClick={() => batchInputRef.current?.click()}
            >
              {isBusy ? (
                <IconLoader2 size={15} stroke={1.75} aria-hidden="true" />
              ) : (
                <IconUpload size={15} stroke={1.75} aria-hidden="true" />
              )}
              {isBusy ? '正在处理...' : '批量选择月报'}
            </button>
          </div>
        </div>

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
                                    setConfirmDialog({
                                      kind: 'assign_unassigned',
                                      id: item.id,
                                      filename: item.filename,
                                      targetMonth: selectedMonthNum,
                                      hasExistingInTargetMonth: reportsByMonth.has(selectedMonthNum),
                                    });
                                  }
                                }}
                              >
                                确认指派
                              </button>
                              <button
                                type="button"
                                className="itei-q-btn itei-q-btn-sm"
                                disabled={isBusy || !onRemoveUnassignedFile}
                                onClick={() =>
                                  setConfirmDialog({
                                    kind: 'remove_unassigned',
                                    id: item.id,
                                    filename: item.filename,
                                  })
                                }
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
                            </span>
                          </div>
                          <div className="itei-landing-inline-item-actions">
                            <button
                              type="button"
                              className="itei-q-btn itei-q-btn-sm"
                              disabled={isBusy || !onResolveMonthConflict}
                              onClick={() =>
                                setConfirmDialog({
                                  kind: 'resolve_conflict',
                                  conflictId: conflict.id,
                                  month: conflict.month,
                                  existingFilename: conflict.existingFilename,
                                  incomingFilename: conflict.incomingFilename,
                                  decision: 'keep',
                                })
                              }
                            >
                              保留原文件
                            </button>
                            <button
                              type="button"
                              className="itei-q-btn itei-q-btn-sm itei-q-btn-primary"
                              disabled={isBusy || !onResolveMonthConflict}
                              onClick={() =>
                                setConfirmDialog({
                                  kind: 'resolve_conflict',
                                  conflictId: conflict.id,
                                  month: conflict.month,
                                  existingFilename: conflict.existingFilename,
                                  incomingFilename: conflict.incomingFilename,
                                  decision: 'replace',
                                })
                              }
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
            const filename = report?.filename ?? manifestEntry?.filename ?? '';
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
                    <span className="itei-month-days">{monthDaysText}</span>
                  ) : (
                    <span className="itei-month-empty-tag">待上传</span>
                  )}
                </div>

                {isFilled ? (
                  <>
                    <div className="itei-month-cell-body">
                      <p className="itei-month-filename" title={filename}>
                        {filename}
                      </p>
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
                          onClick={() =>
                            setConfirmDialog({
                              kind: 'remove_month',
                              month,
                              filename,
                              daysText: monthDaysText,
                            })
                          }
                        >
                          <IconTrash size={13} stroke={1.75} aria-hidden="true" />
                          移除
                        </button>
                      )}
                    </div>
                  </>
                ) : null}
              </div>
            );
          })}
        </div>

        {/* 底部操作栏：次要可选整理 + 醒目主入口直接生成年度总结 */}
        <div className="itei-landing-entry-bar">
          <div className="itei-landing-entry-status">
            {proceedDisabledReason ? (
              <span className="itei-landing-entry-reason" role="status">
                {proceedDisabledReason}
              </span>
            ) : null}
          </div>

          <div className="itei-landing-entry-actions">
            <button
              type="button"
              className="itei-entry-btn is-advanced"
              disabled={!canProceed}
              onClick={() => setConfirmDialog({ kind: 'go_organize' })}
            >
              整理工作（可选）
            </button>

            <button
              type="button"
              className="itei-entry-btn is-quick"
              disabled={!canProceed}
              onClick={() => setConfirmDialog({ kind: 'go_preview' })}
            >
              <span>直接生成年度总结</span>
              <IconArrowRight size={18} stroke={2} aria-hidden="true" />
            </button>
          </div>
        </div>
      </section>

      {confirmDialog?.kind === 'remove_month' ? (
        <ConfirmActionModal
          isOpen={true}
          title={`确认移除 ${confirmDialog.month} 月月报`}
          tone="danger"
          paragraphs={[
            `要把 ${confirmDialog.month} 月的月报（${confirmDialog.filename}，${confirmDialog.daysText}）删掉吗？`,
            '删掉后这一个月的天数和工作内容就不会算进年终总结里了。',
          ]}
          confirmLabel="确定删掉"
          cancelLabel="保留"
          isBusy={isBusy}
          onConfirm={() => {
            const targetMonth = confirmDialog.month;
            setConfirmDialog(null);
            onRemoveMonth?.(targetMonth);
          }}
          onCancel={() => setConfirmDialog(null)}
        />
      ) : null}

      {confirmDialog?.kind === 'assign_unassigned' ? (
        <ConfirmActionModal
          isOpen={true}
          title="确认指派月份"
          tone="primary"
          paragraphs={
            confirmDialog.hasExistingInTargetMonth
              ? [
                  `确定把《${confirmDialog.filename}》算作 ${confirmDialog.targetMonth} 月的月报吗？`,
                  `注意：${confirmDialog.targetMonth} 月目前已经有另一份月报，指派后还需您确认保留哪一份。`,
                ]
              : [`确定把《${confirmDialog.filename}》算作 ${confirmDialog.targetMonth} 月的月报吗？`]
          }
          confirmLabel="确定算作该月"
          cancelLabel="再核对一下"
          isBusy={isBusy}
          onConfirm={() => {
            const { id, targetMonth } = confirmDialog;
            setConfirmDialog(null);
            onAssignUnassignedFile?.(id, targetMonth);
          }}
          onCancel={() => setConfirmDialog(null)}
        />
      ) : null}

      {confirmDialog?.kind === 'remove_unassigned' ? (
        <ConfirmActionModal
          isOpen={true}
          title="确认移除文件"
          tone="danger"
          paragraphs={[
            `确定不要《${confirmDialog.filename}》这份表了吗？`,
            '移除后不会计入年终总结。',
          ]}
          confirmLabel="确定移除"
          cancelLabel="保留"
          isBusy={isBusy}
          onConfirm={() => {
            const { id } = confirmDialog;
            setConfirmDialog(null);
            onRemoveUnassignedFile?.(id);
          }}
          onCancel={() => setConfirmDialog(null)}
        />
      ) : null}

      {confirmDialog?.kind === 'resolve_conflict' ? (
        <ConfirmActionModal
          isOpen={true}
          title={`确认 ${confirmDialog.month} 月月报文件`}
          tone="primary"
          paragraphs={
            confirmDialog.decision === 'keep'
              ? [
                  `${confirmDialog.month} 月目前有两份不同的文件：`,
                  `确定继续采用原来的《${confirmDialog.existingFilename}》，放弃新传的《${confirmDialog.incomingFilename}》吗？`,
                ]
              : [
                  `${confirmDialog.month} 月目前有两份不同的文件：`,
                  `确定改用新传的《${confirmDialog.incomingFilename}》，替换掉原来的《${confirmDialog.existingFilename}》吗？`,
                ]
          }
          confirmLabel={confirmDialog.decision === 'keep' ? '确定保留原文件' : '确定替换为新文件'}
          cancelLabel="返回再看看"
          isBusy={isBusy}
          onConfirm={() => {
            const { conflictId, decision } = confirmDialog;
            setConfirmDialog(null);
            onResolveMonthConflict?.(conflictId, decision);
          }}
          onCancel={() => setConfirmDialog(null)}
        />
      ) : null}

      {confirmDialog?.kind === 'go_organize' ? (
        <ConfirmActionModal
          isOpen={true}
          title="核对信息并去整理工作"
          tone="primary"
          paragraphs={[
            '请核对下面的姓名、部门与已传月份：',
            '进入下一步后将不能再退回补传月报或修改姓名（如需重传只能点右上角“重新开始”）。确定现在去整理工作内容吗？',
          ]}
          highlightBox={{
            tone: missingMonths.length > 0 ? 'warning' : 'normal',
            label: missingMonths.length > 0 ? '请留意缺月提醒' : '当前已核对信息',
            lines: [
              `姓名：${employeeName.trim()}　　部门：${department.trim() || '未填'}`,
              `已上传：共 ${coveredMonths.length} 个月（${coveredMonths.map((m) => `${m}月`).join('、')}），共计 ${formatCentiDays(totalBookCentiDays)} 天`,
              ...(missingMonths.length > 0
                ? [`注意：还有 ${missingMonths.map((m) => `${m}月`).join('、')} 未上传`]
                : ['全年 12 个月月报已齐全']),
            ],
          }}
          confirmLabel="核对无误，去整理"
          cancelLabel="返回再检查一下"
          isBusy={isBusy}
          onConfirm={() => {
            setConfirmDialog(null);
            onGoToOrganize();
          }}
          onCancel={() => setConfirmDialog(null)}
        />
      ) : null}

      {confirmDialog?.kind === 'go_preview' ? (
        <ConfirmActionModal
          isOpen={true}
          title="核对信息并直接生成年度总结"
          tone="primary"
          paragraphs={[
            '选择“直接生成”将不合并跨月工作，直接按每月原记录逐条生成 Word 考核表和述职 PPT。',
            '进入预览页后不能退回修改月报或姓名。确定直接生成吗？',
          ]}
          highlightBox={{
            tone: missingMonths.length > 0 ? 'warning' : 'normal',
            label: missingMonths.length > 0 ? '请留意缺月提醒' : '当前已核对信息',
            lines: [
              `姓名：${employeeName.trim()}　　部门：${department.trim() || '未填'}`,
              `已上传：共 ${coveredMonths.length} 个月（${coveredMonths.map((m) => `${m}月`).join('、')}），共计 ${formatCentiDays(totalBookCentiDays)} 天`,
              ...(missingMonths.length > 0
                ? [`注意：还有 ${missingMonths.map((m) => `${m}月`).join('、')} 未上传`]
                : ['全年 12 个月月报已齐全']),
            ],
          }}
          confirmLabel="确定直接生成"
          cancelLabel="返回检查"
          isBusy={isBusy}
          onConfirm={() => {
            setConfirmDialog(null);
            onGoToPreview();
          }}
          onCancel={() => setConfirmDialog(null)}
        />
      ) : null}
    </main>
  );
}
