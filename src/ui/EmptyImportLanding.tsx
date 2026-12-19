import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { IconUpload } from '@tabler/icons-react';
import type {
  CanonicalAnnualLedger,
  IngestionBundle,
  MonthlyFileInput,
  MonthlyReportParsed,
} from '../core/contract';
import { isPlaceholderEmployeeName } from '../core/ingest';
import { formatDaysValue, readFileBytes } from './labels';

const MAX_OFFICE_FILE_BYTES = 20 * 1024 * 1024;
const ALL_MONTHS = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12] as const;
const POPOVER_CLOSE_DELAY_MS = 240;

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

export interface EmptyImportLandingProps {
  isProcessing: boolean;
  bundle?: IngestionBundle | null;
  ledger?: CanonicalAnnualLedger | null;
  isReturningFromWorkbench?: boolean;
  onUploadMonthly: (files: MonthlyFileInput[], guardToken?: string) => void;
  onEnterWorkbench?: () => void;
  onUploadError?: (message: string) => void;
  onCaptureGuardToken?: () => string;
  onIsGuardTokenValid?: (token?: string) => boolean;
}

export function EmptyImportLanding(props: EmptyImportLandingProps): JSX.Element {
  const {
    isProcessing,
    bundle,
    ledger,
    isReturningFromWorkbench = false,
    onUploadMonthly,
    onEnterWorkbench,
    onUploadError,
    onCaptureGuardToken,
    onIsGuardTokenValid,
  } = props;

  const [isDragActive, setIsDragActive] = useState(false);
  const [hoveredMonth, setHoveredMonth] = useState<number | null>(null);
  const [isConfirmOpen, setIsConfirmOpen] = useState(false);

  const monthlyInputRef = useRef<HTMLInputElement | null>(null);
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

  useEffect(() => {
    return () => {
      cancelCloseTimer();
    };
  }, [cancelCloseTimer]);

  useEffect(() => {
    if (!isConfirmOpen) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setIsConfirmOpen(false);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [isConfirmOpen]);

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
  const displayYear = ledger?.meta.year || bundle?.year || 2026;
  const calendarWhoTitle = displayEmployeeName
    ? `${displayEmployeeName} · ${displayYear} 年度`
    : `${displayYear} 年度`;

  const missingSummaryShort =
    missingMonths.length <= 4
      ? `缺 ${missingMonths.map((m) => `${m} 月`).join('、')}`
      : `尚缺 ${missingMonths.length} 个月`;

  const handleMonthlyFileList = async (fileList: FileList | null): Promise<void> => {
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
    const guardToken = onCaptureGuardToken?.();
    const loaded: MonthlyFileInput[] = await Promise.all(
      selected.map(async (file) => ({
        filename: file.name,
        buffer: await readFileBytes(file),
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
        ref={monthlyInputRef}
        id="itei-monthly-xlsx-input"
        type="file"
        className="itei-sr-only"
        accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        multiple
        aria-label="选择月度考评表 .xlsx 文件"
        onChange={(e) => {
          void handleMonthlyFileList(e.target.files);
          e.target.value = '';
        }}
      />

      {!hasUploadedReports ? (
        <div
          className={`itei-dropzone ${isDragActive ? 'is-dragover' : ''}`.trim()}
          onClick={() => monthlyInputRef.current?.click()}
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
            void handleMonthlyFileList(e.dataTransfer.files);
          }}
        >
          <div className="itei-dropzone-icon">
            <IconUpload size={30} stroke={1.8} aria-hidden="true" />
          </div>
          <p className="itei-dropzone-title">上传个人月工作考评表</p>
          <div className="itei-dropzone-actions">
            <button
              type="button"
              className="itei-btn-primary"
              disabled={isProcessing}
              onClick={(e) => {
                e.stopPropagation();
                monthlyInputRef.current?.click();
              }}
            >
              <span>{isProcessing ? '正在读取文件...' : '从电脑选择文件'}</span>
            </button>
          </div>
        </div>
      ) : (
        <>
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
              void handleMonthlyFileList(e.dataTransfer.files);
            }}
          >
            <div className="itei-calendar-head">
              <span className="itei-calendar-who">{calendarWhoTitle}</span>
              <span
                className={`itei-calendar-status ${isComplete ? 'is-complete' : 'is-incomplete'}`}
                role="status"
              >
                {isComplete
                  ? '全年 12 个月已收齐'
                  : `已上传 ${coveredMonths.length} / 12 个月（${missingSummaryShort}）`}
              </span>
            </div>

            <div className="itei-calendar-grid" aria-label="全年 1 至 12 月上传日历">
              {ALL_MONTHS.map((m) => {
                const covered = coveredSet.has(m);
                const report = reportByMonth.get(m);
                const isPreviewOpen = hoveredMonth === m && Boolean(report);

                if (covered) {
                  return (
                    <div
                      key={m}
                      className={`itei-cal-slot ${isPreviewOpen ? 'is-hovered' : ''}`.trim()}
                      onMouseEnter={() => openPreview(m)}
                      onMouseLeave={scheduleClosePreview}
                    >
                      <div
                        className="itei-cal-cell is-filled"
                        tabIndex={0}
                        aria-label={
                          report
                            ? `${m} 月已上传，工作量 ${formatDaysValue(report.computedCategorySumDays)} 天`
                            : `${m} 月已上传`
                        }
                        onFocus={() => openPreview(m)}
                        onBlur={scheduleClosePreview}
                        onKeyDown={(e) => {
                          if (e.key === 'Escape') {
                            cancelCloseTimer();
                            setHoveredMonth(null);
                          }
                        }}
                      >
                        <span className="itei-cal-month">{`${m} 月`}</span>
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
                          <div className="itei-cal-pop-file" title={report.filename}>
                            {report.filename}
                          </div>
                          <div className="itei-cal-pop-meta">
                            <span>{formatCleanPeriodText(report)}</span>
                            <span className="itei-cal-pop-days">
                              {`工作量 ${formatDaysValue(report.computedCategorySumDays)} 天`}
                            </span>
                          </div>
                        </div>
                      ) : null}
                    </div>
                  );
                }

                return (
                  <div key={m} className="itei-cal-slot">
                    <button
                      type="button"
                      className="itei-cal-cell is-empty"
                      disabled={isProcessing}
                      aria-label={`${m} 月未上传，点击添加文件`}
                      onClick={() => monthlyInputRef.current?.click()}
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
            {!isComplete ? (
              <button
                type="button"
                className="itei-btn-secondary"
                disabled={isProcessing}
                onClick={() => monthlyInputRef.current?.click()}
              >
                <span>{isProcessing ? '正在读取文件...' : '继续添加文件'}</span>
              </button>
            ) : null}

            <button
              type="button"
              className="itei-btn-primary"
              disabled={isProcessing}
              onClick={() => {
                if (isReturningFromWorkbench) {
                  onEnterWorkbench?.();
                } else {
                  setIsConfirmOpen(true);
                }
              }}
            >
              <span>{isReturningFromWorkbench ? '返回工作台' : '汇总生成年度考核表'}</span>
            </button>
          </div>
        </>
      )}

      {isConfirmOpen ? (
        <div
          className="itei-modal-backdrop"
          onClick={() => setIsConfirmOpen(false)}
        >
          <div
            className="itei-modal"
            role="dialog"
            aria-modal="true"
            aria-labelledby="itei-confirm-generate-title"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="itei-modal-head">
              <h3 id="itei-confirm-generate-title" className="itei-modal-title">
                确认汇总生成
              </h3>
            </div>
            <div className="itei-modal-body">
              {isComplete ? (
                <p className="itei-modal-text">
                  {`已收齐 ${displayYear} 年全年 12 个月工作总结（${displayEmployeeName ? `${displayEmployeeName}，` : ''}累计工作量 ${formatDaysValue(totalUploadedDays)} 天），确认生成？`}
                </p>
              ) : (
                <p className="itei-modal-text">
                  {`目前共上传 ${coveredMonths.length} 个月工作总结，尚缺 ${missingMonths.map((m) => `${m} 月`).join('、')}，是否按现有月份直接生成年度总结？`}
                </p>
              )}
            </div>
            <div className="itei-modal-actions">
              <button
                type="button"
                className="itei-btn"
                onClick={() => setIsConfirmOpen(false)}
              >
                <span>{isComplete ? '取消' : '返回补传'}</span>
              </button>
              <button
                type="button"
                className="itei-btn-primary"
                onClick={() => {
                  setIsConfirmOpen(false);
                  onEnterWorkbench?.();
                }}
              >
                <span>确认生成</span>
              </button>
            </div>
          </div>
        </div>
      ) : null}
    </main>
  );
}
