import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { IconUpload } from '@tabler/icons-react';
import type {
  CanonicalAnnualLedger,
  IngestionBundle,
  MonthlyFileInput,
  MonthlyReportParsed,
} from '../core/contract';
import {
  formatNormalizedReportDisplayName,
  isPlaceholderEmployeeName,
  parseStrictBatchFilename,
  type StrictBatchFilenameMatch,
} from '../core/ingest';
import { formatDaysValue, readFileBytes } from './labels';

const MAX_OFFICE_FILE_BYTES = 20 * 1024 * 1024;
const ALL_MONTHS = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12] as const;
const POPOVER_CLOSE_DELAY_MS = 240;

type ConfirmStage = null | 1 | 2 | 3;

function formatCleanPeriodText(report: MonthlyReportParsed): string {
  const raw = (report.periodText ?? '').replace(/\u3000/g, ' ').trim();
  if (!raw) {
    return `${report.yearHint}年${report.month}月`;
  }
  const rangeMatch = raw.match(
    /20\d{2}\s*[年./-]\s*\d{1,2}\s*(?:月(?:\s*\d{1,2}\s*日?)?)?\s*[-~—–至到]+\s*(?:20\d{2}\s*[年./-]\s*)?\d{1,2}\s*(?:月(?:\s*\d{1,2}\s*日?)?)?/,
  );
  if (rangeMatch) {
    return rangeMatch[0].replace(/\s+/g, '');
  }
  const ymMatch = raw.match(/20\d{2}\s*年\s*\d{1,2}\s*月(?:\s*\d{1,2}\s*日)?/);
  if (ymMatch) {
    return ymMatch[0].replace(/\s+/g, '');
  }
  const lines = raw
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);
  const dateLine = lines.find((l) => /\d/.test(l));
  return dateLine ?? `${report.yearHint}年${report.month}月`;
}

function getNormalizedDisplayName(
  report: MonthlyReportParsed | undefined,
  fallbackEmployeeName: string,
  month: number,
): string {
  if (report?.displayName && !/\.xlsx?$/i.test(report.displayName)) {
    return report.displayName;
  }
  return formatNormalizedReportDisplayName(report?.employeeName || fallbackEmployeeName, month);
}

export interface EmptyImportLandingProps {
  isProcessing: boolean;
  selectedYear?: number;
  bundle?: IngestionBundle | null;
  ledger?: CanonicalAnnualLedger | null;
  onUploadMonthly: (files: MonthlyFileInput[], guardToken?: string) => void;
  onRemoveMonth?: (month: number) => void;
  onEnterWorkbench?: () => void;
  onUploadError?: (message: string) => void;
  onBatchFilenameRejected?: (filenames: string[]) => void;
  onCaptureGuardToken?: () => string;
  onIsGuardTokenValid?: (token?: string) => boolean;
}

export function EmptyImportLanding(props: EmptyImportLandingProps): JSX.Element {
  const {
    isProcessing,
    selectedYear,
    bundle,
    ledger,
    onUploadMonthly,
    onRemoveMonth,
    onEnterWorkbench,
    onUploadError,
    onBatchFilenameRejected,
    onCaptureGuardToken,
    onIsGuardTokenValid,
  } = props;

  const [isDragActive, setIsDragActive] = useState(false);
  const [dragOverMonth, setDragOverMonth] = useState<number | null>(null);
  const [hoveredMonth, setHoveredMonth] = useState<number | null>(null);
  const [isBatchGuideOpen, setIsBatchGuideOpen] = useState(false);
  const [invalidBatchFilenames, setInvalidBatchFilenames] = useState<string[]>([]);
  const [confirmStage, setConfirmStage] = useState<ConfirmStage>(null);

  const singleSlotInputRef = useRef<HTMLInputElement | null>(null);
  const batchInputRef = useRef<HTMLInputElement | null>(null);
  const targetMonthRef = useRef<number | null>(null);
  const closeTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);

  const cancelCloseTimer = useCallback(() => {
    if (closeTimerRef.current !== null) {
      clearTimeout(closeTimerRef.current);
      closeTimerRef.current = null;
    }
  }, []);

  const openPreview = useCallback(
    (month: number) => {
      cancelCloseTimer();
      setHoveredMonth(month);
    },
    [cancelCloseTimer],
  );

  const scheduleClosePreview = useCallback(() => {
    cancelCloseTimer();
    closeTimerRef.current = setTimeout(() => {
      closeTimerRef.current = null;
      setHoveredMonth(null);
    }, POPOVER_CLOSE_DELAY_MS);
  }, [cancelCloseTimer]);

  const closePreviewImmediately = useCallback(() => {
    cancelCloseTimer();
    setHoveredMonth(null);
  }, [cancelCloseTimer]);

  useEffect(() => {
    return () => {
      cancelCloseTimer();
    };
  }, [cancelCloseTimer]);

  const hasOpenModal =
    confirmStage !== null || isBatchGuideOpen || invalidBatchFilenames.length > 0;

  useEffect(() => {
    if (!hasOpenModal) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        if (invalidBatchFilenames.length > 0) {
          setInvalidBatchFilenames([]);
        } else if (isBatchGuideOpen) {
          setIsBatchGuideOpen(false);
        } else if (confirmStage !== null) {
          setConfirmStage(null);
        }
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [hasOpenModal, invalidBatchFilenames.length, isBatchGuideOpen, confirmStage]);

  const coveredMonths = useMemo(
    () => bundle?.coveredMonths ?? ledger?.coveredMonths ?? [],
    [bundle, ledger],
  );
  const missingMonths = useMemo(() => {
    if (bundle) return bundle.missingMonths;
    if (ledger) return ledger.missingMonths;
    return [...ALL_MONTHS];
  }, [bundle, ledger]);

  const coveredSet = useMemo(() => new Set(coveredMonths), [coveredMonths]);
  const reports = bundle?.reports ?? [];
  const reportByMonth = useMemo(() => {
    const map = new Map<number, MonthlyReportParsed>();
    for (const r of reports) {
      map.set(r.month, r);
    }
    return map;
  }, [reports]);

  const uploadedCount = reports.length > 0 ? reports.length : coveredMonths.length;
  const hasUploadedReports = uploadedCount > 0;
  const isComplete = hasUploadedReports && missingMonths.length === 0;

  const totalUploadedDays = useMemo(() => {
    if (reports.length > 0) {
      return (
        Math.round(
          reports.reduce((acc, r) => acc + (r.computedCategorySumDays || 0), 0) * 100,
        ) / 100
      );
    }
    return ledger?.totalAnnualDays ?? 0;
  }, [reports, ledger]);

  const rawEmployeeName = ledger?.meta.employeeName || bundle?.employeeName || '';
  const displayEmployeeName = !isPlaceholderEmployeeName(rawEmployeeName)
    ? rawEmployeeName.trim()
    : '';
  const displayYear = selectedYear ?? ledger?.meta.year ?? bundle?.year ?? 2026;
  const calendarWhoTitle = displayEmployeeName
    ? `${displayEmployeeName} · ${displayYear} 年度`
    : `${displayYear} 年度`;

  const [prevDisplayYear, setPrevDisplayYear] = useState<number>(displayYear);
  if (prevDisplayYear !== displayYear) {
    setPrevDisplayYear(displayYear);
    setConfirmStage(null);
    setIsBatchGuideOpen(false);
    setHoveredMonth(null);
    setInvalidBatchFilenames([]);
  }

  const missingSummaryShort =
    missingMonths.length <= 4
      ? `缺 ${missingMonths.map((m) => `${m} 月`).join('、')}`
      : `尚缺 ${missingMonths.length} 个月`;

  const statusText = !hasUploadedReports
    ? '已上传 0 / 12 个月'
    : isComplete
      ? '全年 12 个月已收齐'
      : `已上传 ${coveredMonths.length} / 12 个月（${missingSummaryShort}）`;

  const openSingleSlotPicker = useCallback(
    (month: number) => {
      closePreviewImmediately();
      targetMonthRef.current = month;
      singleSlotInputRef.current?.click();
    },
    [closePreviewImmediately],
  );

  const handleSingleSlotFileList = async (
    fileList: FileList | null,
    targetMonth: number | null,
  ): Promise<void> => {
    if (!fileList || fileList.length === 0) return;
    const selected = Array.from(fileList).filter((f) => /\.xlsx$/i.test(f.name));
    if (selected.length === 0) {
      onUploadError?.('未检测到 Excel 月工作考评表文件，请重新选择。');
      return;
    }
    if (selected.length > 1) {
      onUploadError?.('单月槽位仅支持上传 1 份月工作考评表，多份文件请使用「一次性批量上传」。');
      return;
    }
    const file = selected[0];
    if (file.size > MAX_OFFICE_FILE_BYTES) {
      onUploadError?.(`文件「${file.name}」超过 20 MB 大小上限，请检查后重新选择。`);
      return;
    }

    const guardToken = onCaptureGuardToken?.();
    const buffer = await readFileBytes(file);
    if (onIsGuardTokenValid && !onIsGuardTokenValid(guardToken)) return;

    const item: MonthlyFileInput = {
      filename: file.name,
      buffer,
      ...(targetMonth !== null && Number.isInteger(targetMonth) && targetMonth >= 1 && targetMonth <= 12
        ? { targetMonth }
        : {}),
      ...(typeof file.lastModified === 'number' && file.lastModified > 0
        ? { lastModified: file.lastModified }
        : {}),
    };
    if (guardToken !== undefined) {
      onUploadMonthly([item], guardToken);
    } else {
      onUploadMonthly([item]);
    }
  };

  const handleBatchFileList = async (fileList: FileList | null): Promise<void> => {
    if (!fileList || fileList.length === 0) return;
    const selected = Array.from(fileList).filter((f) => /\.xlsx$/i.test(f.name));
    if (selected.length === 0) {
      onUploadError?.('未检测到 Excel 月工作考评表文件，请重新选择。');
      return;
    }
    const oversized = selected.find((f) => f.size > MAX_OFFICE_FILE_BYTES);
    if (oversized) {
      onUploadError?.(`文件「${oversized.name}」超过 20 MB 大小上限，请检查后重新选择。`);
      return;
    }

    const validPairs: Array<{ file: File; match: StrictBatchFilenameMatch }> = [];
    const rejected: string[] = [];

    for (const file of selected) {
      const strictMatch = parseStrictBatchFilename(file.name);
      if (strictMatch) {
        validPairs.push({ file, match: strictMatch });
      } else {
        rejected.push(file.name);
      }
    }

    if (rejected.length > 0) {
      if (onBatchFilenameRejected) {
        onBatchFilenameRejected(rejected);
      } else {
        setInvalidBatchFilenames(rejected);
      }
    }
    if (validPairs.length === 0) {
      return;
    }

    const guardToken = onCaptureGuardToken?.();
    const loaded: MonthlyFileInput[] = await Promise.all(
      validPairs.map(async ({ file, match }) => ({
        filename: file.name,
        buffer: await readFileBytes(file),
        targetMonth: match.month,
        ...(typeof file.lastModified === 'number' && file.lastModified > 0
          ? { lastModified: file.lastModified }
          : {}),
      })),
    );
    if (onIsGuardTokenValid && !onIsGuardTokenValid(guardToken)) return;
    if (guardToken !== undefined) {
      onUploadMonthly(loaded, guardToken);
    } else {
      onUploadMonthly(loaded);
    }
  };

  return (
    <main className="itei-landing" aria-label="上传月度工作总结">
      <h2 className="itei-sec-h1">一、上传月度工作总结</h2>

      <input
        ref={singleSlotInputRef}
        id="itei-single-month-xlsx-input"
        type="file"
        className="itei-sr-only"
        accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        aria-label="选择单月考评表 .xlsx 文件"
        onChange={(e) => {
          const targetMonth = targetMonthRef.current;
          targetMonthRef.current = null;
          void handleSingleSlotFileList(e.target.files, targetMonth);
          e.target.value = '';
        }}
      />

      <input
        ref={batchInputRef}
        id="itei-batch-monthly-xlsx-input"
        type="file"
        className="itei-sr-only"
        accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        multiple
        aria-label="批量选择月度考评表 .xlsx 文件"
        onChange={(e) => {
          void handleBatchFileList(e.target.files);
          e.target.value = '';
        }}
      />

      <section
        className={`itei-calendar-panel ${isDragActive ? 'is-dragover' : ''}`.trim()}
        aria-label="月度工作总结上传进度"
        onDragOver={(e) => {
          e.preventDefault();
          setIsDragActive(true);
        }}
        onDragLeave={(e) => {
          e.preventDefault();
          setIsDragActive(false);
        }}
        onDrop={(e) => {
          e.preventDefault();
          setIsDragActive(false);
          setDragOverMonth(null);
          if (isProcessing) return;
          void handleBatchFileList(e.dataTransfer.files);
        }}
      >
        <div className="itei-calendar-head">
          <div className="itei-calendar-head-left">
            <span className="itei-calendar-who">{calendarWhoTitle}</span>
            <span
              className={`itei-calendar-status ${
                isComplete ? 'is-complete' : hasUploadedReports ? 'is-incomplete' : 'is-empty'
              }`}
              role="status"
            >
              {statusText}
            </span>
          </div>

          <div className="itei-calendar-head-actions">
            <button
              type="button"
              className="itei-btn-secondary itei-btn-sm"
              disabled={isProcessing}
              onClick={() => setIsBatchGuideOpen(true)}
            >
              <IconUpload size={15} stroke={2} aria-hidden="true" />
              <span>{isProcessing ? '正在读取文件...' : '一次性批量上传'}</span>
            </button>
          </div>
        </div>

        <div className="itei-calendar-grid" aria-label="全年 1 至 12 月上传日历">
          {ALL_MONTHS.map((m) => {
            const covered = coveredSet.has(m);
            const report = reportByMonth.get(m);
            const isPreviewOpen = hoveredMonth === m && Boolean(report);
            const isSlotDragOver = dragOverMonth === m;
            const normalizedName = getNormalizedDisplayName(report, rawEmployeeName, m);

            if (covered) {
              return (
                <div
                  key={m}
                  className={`itei-cal-slot ${isPreviewOpen ? 'is-hovered' : ''}`.trim()}
                  onMouseEnter={() => openPreview(m)}
                  onMouseLeave={scheduleClosePreview}
                  onDragOver={(e) => {
                    e.preventDefault();
                    e.stopPropagation();
                    setDragOverMonth(m);
                    setIsDragActive(false);
                  }}
                  onDragLeave={(e) => {
                    e.preventDefault();
                    e.stopPropagation();
                    setDragOverMonth((prev) => (prev === m ? null : prev));
                  }}
                  onDrop={(e) => {
                    e.preventDefault();
                    e.stopPropagation();
                    setDragOverMonth(null);
                    setIsDragActive(false);
                    if (isProcessing) return;
                    void handleSingleSlotFileList(e.dataTransfer.files, m);
                  }}
                >
                  <div
                    className={`itei-cal-cell is-filled ${isSlotDragOver ? 'is-dragover' : ''}`.trim()}
                    tabIndex={0}
                    aria-label={
                      report
                        ? `${m} 月已上传，${normalizedName}，工作量 ${formatDaysValue(report.computedCategorySumDays)} 天`
                        : `${m} 月已上传，${normalizedName}`
                    }
                    onFocus={() => openPreview(m)}
                    onBlur={(e) => {
                      if (!e.currentTarget.parentElement?.contains(e.relatedTarget as Node | null)) {
                        scheduleClosePreview();
                      }
                    }}
                    onKeyDown={(e) => {
                      if (e.key === 'Escape') {
                        closePreviewImmediately();
                      }
                    }}
                  >
                    <span className="itei-cal-month">{`${m} 月`}</span>
                    <span className="itei-cal-name" title={normalizedName}>
                      {normalizedName}
                    </span>
                    <span className="itei-cal-days">
                      {report
                        ? `${formatDaysValue(report.computedCategorySumDays)} 天`
                        : '已上传'}
                    </span>
                  </div>

                  {isPreviewOpen && report ? (
                    <div
                      className="itei-cal-popover"
                      role="tooltip"
                      aria-label={`${m} 月文件信息`}
                      onMouseEnter={() => openPreview(m)}
                      onMouseLeave={scheduleClosePreview}
                    >
                      <div className="itei-cal-pop-file" title={normalizedName}>
                        {normalizedName}
                      </div>
                      <div className="itei-cal-pop-meta">
                        <span>{formatCleanPeriodText(report)}</span>
                        <span className="itei-cal-pop-days">
                          {`工作量 ${formatDaysValue(report.computedCategorySumDays)} 天`}
                        </span>
                      </div>
                      <div className="itei-cal-pop-actions">
                        <button
                          type="button"
                          className="itei-cal-pop-btn"
                          disabled={isProcessing}
                          aria-label={`替换 ${m} 月月报`}
                          onClick={() => openSingleSlotPicker(m)}
                        >
                          替换
                        </button>
                        <button
                          type="button"
                          className="itei-cal-pop-btn itei-cal-pop-btn-danger"
                          disabled={isProcessing}
                          aria-label={`移除 ${m} 月月报`}
                          onClick={() => {
                            closePreviewImmediately();
                            onRemoveMonth?.(m);
                          }}
                        >
                          移除
                        </button>
                      </div>
                    </div>
                  ) : null}
                </div>
              );
            }

            return (
              <div
                key={m}
                className="itei-cal-slot"
                onDragOver={(e) => {
                  e.preventDefault();
                  e.stopPropagation();
                  setDragOverMonth(m);
                  setIsDragActive(false);
                }}
                onDragLeave={(e) => {
                  e.preventDefault();
                  e.stopPropagation();
                  setDragOverMonth((prev) => (prev === m ? null : prev));
                }}
                onDrop={(e) => {
                  e.preventDefault();
                  e.stopPropagation();
                  setDragOverMonth(null);
                  setIsDragActive(false);
                  if (isProcessing) return;
                  void handleSingleSlotFileList(e.dataTransfer.files, m);
                }}
              >
                <button
                  type="button"
                  className={`itei-cal-cell is-empty ${isSlotDragOver ? 'is-dragover' : ''}`.trim()}
                  disabled={isProcessing}
                  aria-label={`${m} 月未上传，点击添加文件`}
                  onClick={() => openSingleSlotPicker(m)}
                >
                  <span className="itei-cal-month">{`${m} 月`}</span>
                  <span className="itei-cal-empty-text">未上传</span>
                </button>
              </div>
            );
          })}
        </div>
      </section>

      <div className="itei-landing-actions">
        <button
          type="button"
          className="itei-btn-primary"
          disabled={!hasUploadedReports || isProcessing}
          onClick={() => setConfirmStage(1)}
        >
          <span>汇总生成年度考核表</span>
        </button>
      </div>

      {/* 批量上传文件名不合规拦截 / 命名规范提示 / 三阶段汇总冻结确认弹窗（单层互斥展示） */}
      {invalidBatchFilenames.length > 0 ? (
        <div
          className="itei-modal-backdrop"
          onClick={() => setInvalidBatchFilenames([])}
        >
          <div
            className="itei-modal"
            role="dialog"
            aria-modal="true"
            aria-labelledby="itei-invalid-batch-title"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="itei-modal-head">
              <h3 id="itei-invalid-batch-title" className="itei-modal-title">
                批量上传文件名不符合规范
              </h3>
            </div>
            <div className="itei-modal-body">
              <p className="itei-modal-text">
                以下文件不符合「姓名-月份」命名格式（例如：张明-1月、张明-04），已被自动拦截。请修改文件名后重新批量上传，或直接点击下方对应月份槽位逐个上传：
              </p>
              <ul className="itei-modal-alert-list">
                {invalidBatchFilenames.map((name, idx) => (
                  <li key={`${name}-${idx}`}>{name}</li>
                ))}
              </ul>
            </div>
            <div className="itei-modal-actions">
              <button
                type="button"
                className="itei-btn-primary itei-btn-sm"
                onClick={() => setInvalidBatchFilenames([])}
              >
                <span>我知道了</span>
              </button>
            </div>
          </div>
        </div>
      ) : isBatchGuideOpen ? (
        <div
          className="itei-modal-backdrop"
          onClick={() => setIsBatchGuideOpen(false)}
        >
          <div
            className="itei-modal"
            role="dialog"
            aria-modal="true"
            aria-labelledby="itei-batch-guide-title"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="itei-modal-head">
              <h3 id="itei-batch-guide-title" className="itei-modal-title">
                批量上传命名要求
              </h3>
            </div>
            <div className="itei-modal-body">
              <p className="itei-modal-text">
                一次性批量上传时，请先将文件名修改为「姓名-月份」格式（例如：张明-1月、张明-04），否则将被拦截；如果不方便改名，可直接点击下方 1–12 月对应月份槽位逐个上传。
              </p>
            </div>
            <div className="itei-modal-actions">
              <button
                type="button"
                className="itei-btn itei-btn-sm"
                onClick={() => setIsBatchGuideOpen(false)}
              >
                <span>取消</span>
              </button>
              <button
                type="button"
                className="itei-btn-primary itei-btn-sm"
                onClick={() => {
                  setIsBatchGuideOpen(false);
                  batchInputRef.current?.click();
                }}
              >
                <span>已按规范命名，选择文件</span>
              </button>
            </div>
          </div>
        </div>
      ) : confirmStage !== null ? (
        <div
          className="itei-modal-backdrop"
          onClick={() => setConfirmStage(null)}
        >
          <div
            className={`itei-modal ${confirmStage === 1 ? 'itei-modal-wide' : ''}`.trim()}
            role="dialog"
            aria-modal="true"
            aria-labelledby="itei-confirm-generate-title"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="itei-modal-head">
              <div className="itei-stage-steps" aria-hidden="true">
                <span
                  className={`itei-stage-pill ${
                    confirmStage === 1 ? 'is-active' : 'is-done'
                  }`}
                >
                  1. 核对清单
                </span>
                <span
                  className={`itei-stage-pill ${
                    confirmStage === 2 ? 'is-active' : confirmStage > 2 ? 'is-done' : ''
                  }`.trim()}
                >
                  2. 完整度告知
                </span>
                <span
                  className={`itei-stage-pill ${confirmStage === 3 ? 'is-active' : ''}`.trim()}
                >
                  3. 最终冻结
                </span>
              </div>
              <h3 id="itei-confirm-generate-title" className="itei-modal-title">
                {confirmStage === 1
                  ? '第 1 / 3 步：核对各月文件清单'
                  : confirmStage === 2
                    ? '第 2 / 3 步：完整度与风险告知'
                    : '第 3 / 3 步：最终冻结确认'}
              </h3>
            </div>

            <div className="itei-modal-body itei-modal-body-scroll">
              {confirmStage === 1 ? (
                <ul className="itei-stage-checklist" aria-label="1 至 12 月文件清单">
                  {ALL_MONTHS.map((m) => {
                    const report = reportByMonth.get(m);
                    const covered = coveredSet.has(m);
                    const displayName = getNormalizedDisplayName(report, rawEmployeeName, m);
                    return (
                      <li
                        key={m}
                        className={`itei-stage-check-row ${
                          covered ? 'is-filled' : 'is-missing'
                        }`}
                      >
                        <span className="itei-stage-check-month">{`${m} 月`}</span>
                        {covered ? (
                          <>
                            <span className="itei-stage-check-name">{displayName}</span>
                            <span className="itei-stage-check-days">
                              {report
                                ? `${formatDaysValue(report.computedCategorySumDays)} 天`
                                : '已上传'}
                            </span>
                          </>
                        ) : (
                          <span className="itei-stage-check-missing">未上传</span>
                        )}
                      </li>
                    );
                  })}
                </ul>
              ) : confirmStage === 2 ? (
                missingMonths.length > 0 ? (
                  <div className="itei-modal-warn-box">
                    <p className="itei-modal-text">
                      {`目前共上传 ${coveredMonths.length} / 12 个月，尚缺 ${missingMonths.map((m) => `${m} 月`).join('、')}。如非年中入职或调岗等特殊情况请返回补传；若继续生成，缺失月份将不计入年度总工时与述职内容。`}
                    </p>
                  </div>
                ) : (
                  <p className="itei-modal-text">
                    {`已收齐 ${displayYear} 年全年 12 个月工作总结（${displayEmployeeName ? `${displayEmployeeName}，` : ''}累计工作量 ${formatDaysValue(totalUploadedDays)} 天），请再次确认各月内容均已核对无遗漏。`}
                  </p>
                )
              ) : (
                <div className="itei-modal-danger-box">
                  <p className="itei-modal-text">
                    点击确认后，本次上传的月报源文件将立即冻结且不可再修改、补传或移除；后续生成的年度考核表、Excel 台账与述职 PPT 将严格以此为准。
                  </p>
                </div>
              )}
            </div>

            <div className="itei-modal-actions">
              {confirmStage === 1 ? (
                <>
                  <button
                    type="button"
                    className="itei-btn itei-btn-sm"
                    onClick={() => setConfirmStage(null)}
                  >
                    <span>返回修改</span>
                  </button>
                  <button
                    type="button"
                    className="itei-btn-primary itei-btn-sm"
                    onClick={() => setConfirmStage(2)}
                  >
                    <span>清单无误，下一步</span>
                  </button>
                </>
              ) : confirmStage === 2 ? (
                <>
                  <button
                    type="button"
                    className="itei-btn itei-btn-sm"
                    onClick={() => setConfirmStage(1)}
                  >
                    <span>上一步</span>
                  </button>
                  <button
                    type="button"
                    className="itei-btn-primary itei-btn-sm"
                    onClick={() => setConfirmStage(3)}
                  >
                    <span>我已知晓，下一步</span>
                  </button>
                </>
              ) : (
                <>
                  <button
                    type="button"
                    className="itei-btn itei-btn-sm"
                    onClick={() => setConfirmStage(2)}
                  >
                    <span>上一步</span>
                  </button>
                  <button
                    type="button"
                    className="itei-btn-danger itei-btn-sm"
                    onClick={() => {
                      setConfirmStage(null);
                      onEnterWorkbench?.();
                    }}
                  >
                    <span>确认冻结并生成</span>
                  </button>
                </>
              )}
            </div>
          </div>
        </div>
      ) : null}
    </main>
  );
}
