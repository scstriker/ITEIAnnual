import React, { useEffect, useMemo, useRef, useState } from 'react';
import { IconCheck, IconPlus, IconScale, IconX } from '@tabler/icons-react';
import {
  ITEI_CATEGORIES,
  ITEI_CATEGORY_MAP,
  type CanonicalAnnualLedger,
  type IngestionBundle,
  type MonthlyFileInput,
  type MonthlyReportParsed,
} from '../core/contract';
import { formatNormalizedReportDisplayName } from '../core/ingest';
export type CanvasView = 'word' | 'excel' | 'pptx';
import {
  formatDaysValue,
  getArbitrationKindLabel,
  inferMonthFromFilename,
  isWarningArbitrationKind,
  readFileBytes,
} from './labels';

const MAX_OFFICE_FILE_BYTES = 20 * 1024 * 1024;

export interface WordSectionAnchor {
  id: string;
  label: string;
  isSub?: boolean;
}

export const WORD_SECTION_ANCHORS: readonly WordSectionAnchor[] = [
  { id: 'itei-sec-cover', label: '封面（姓名 / 部门 / 职务）' },
  { id: 'itei-sec-duty', label: '一、本人述职' },
  { id: 'itei-sec-flagship', label: '标志性工作成果', isSub: true },
  { id: 'itei-sec-exec', label: '工作执行情况（八大类）', isSub: true },
  { id: 'itei-sec-eval', label: '自我评价与努力方向', isSub: true },
  { id: 'itei-sec-result', label: '二、考核结果' },
];

export interface WorkbenchSidebarProps {
  canvasView: CanvasView;
  ledger: CanonicalAnnualLedger;
  bundle: IngestionBundle | null;
  monthlyFiles: MonthlyFileInput[];
  isFrozen?: boolean;
  isProcessing?: boolean;
  activeAnchorId?: string;
  onJumpToSection?: (anchorId: string) => void;
  onUploadMonthly?: (files: MonthlyFileInput[], guardToken?: string) => void;
  onRemoveMonthlyFile?: (index: number) => void;
  onUploadError?: (message: string) => void;
  onCaptureGuardToken?: () => string;
  onIsGuardTokenValid?: (token?: string) => boolean;
}

interface SidebarFileRow {
  idx: number;
  displayName: string;
  month: number | null;
  days: number | null;
  report: MonthlyReportParsed | null;
}

function resolveSidebarDisplayName(
  report: MonthlyReportParsed | null,
  fallbackEmployeeName: string,
  month: number | null,
  rawFilename: string,
): string {
  if (report?.displayName && !/\.xlsx?$/i.test(report.displayName)) {
    return report.displayName;
  }
  if (month !== null && Number.isInteger(month) && month >= 1 && month <= 12) {
    return formatNormalizedReportDisplayName(report?.employeeName || fallbackEmployeeName, month);
  }
  return rawFilename.replace(/\.xlsx?$/i, '');
}

export function WorkbenchSidebar(props: WorkbenchSidebarProps): JSX.Element {
  const {
    canvasView,
    ledger,
    bundle,
    monthlyFiles,
    isFrozen = true,
    isProcessing = false,
    activeAnchorId = 'itei-sec-duty',
    onJumpToSection,
    onUploadMonthly,
    onRemoveMonthlyFile,
    onUploadError,
    onCaptureGuardToken,
    onIsGuardTokenValid,
  } = props;

  const addXlsxRef = useRef<HTMLInputElement | null>(null);
  const [previewRow, setPreviewRow] = useState<SidebarFileRow | null>(null);
  const [confirmRemoveRow, setConfirmRemoveRow] = useState<SidebarFileRow | null>(null);

  useEffect(() => {
    if (!previewRow && !confirmRemoveRow) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setPreviewRow(null);
        setConfirmRemoveRow(null);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [previewRow, confirmRemoveRow]);

  const fallbackEmployeeName = ledger.meta.employeeName || bundle?.employeeName || '未填姓名';

  const fileRows = useMemo<SidebarFileRow[]>(() => {
    if (bundle && bundle.reports.length > 0) {
      return bundle.reports.map((report, idx) => ({
        idx,
        displayName: resolveSidebarDisplayName(
          report,
          fallbackEmployeeName,
          report.month,
          report.filename,
        ),
        month: report.month,
        days: report.computedCategorySumDays,
        report,
      }));
    }
    return monthlyFiles.map((file, idx) => {
      const m = file.targetMonth ?? inferMonthFromFilename(file.filename);
      const report = bundle?.reports.find((r) => r.filename === file.filename) ?? null;
      const resolvedMonth = report?.month ?? m;
      return {
        idx,
        displayName: resolveSidebarDisplayName(
          report,
          fallbackEmployeeName,
          resolvedMonth,
          file.filename,
        ),
        month: resolvedMonth,
        days: report ? report.computedCategorySumDays : null,
        report,
      };
    });
  }, [bundle, monthlyFiles, fallbackEmployeeName]);

  const missingSummary = useMemo(() => {
    const missing = ledger.missingMonths ?? [];
    if (missing.length === 0) return '全年 12 个月已收齐';
    if (missing.length <= 4) {
      return `共 ${fileRows.length} 份月报（缺 ${missing.map((m) => `${m}月`).join('、')}）`;
    }
    return `共 ${fileRows.length} 份月报（尚缺 ${missing.length} 个月）`;
  }, [ledger.missingMonths, fileRows.length]);

  const handleUploadXlsxFiles = async (fileList: FileList | null): Promise<void> => {
    if (isFrozen || !onUploadMonthly) return;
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
      selected.map(async (f) => ({
        filename: f.name,
        buffer: await readFileBytes(f),
        ...(typeof f.lastModified === 'number' && f.lastModified > 0
          ? { lastModified: f.lastModified }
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
    <aside className="itei-sidebar" aria-label="考核表定位与已传月报栏">
      <div className="itei-sidebar-scroll">
        {canvasView === 'word' ? (
          <section className="itei-side-section" aria-label="考核表快速定位">
            <div className="itei-side-head">
              <h2 className="itei-side-title">考核表定位</h2>
            </div>
            <nav className="itei-toc-list" aria-label="考核表章节目录">
              {WORD_SECTION_ANCHORS.map((anchor) => (
                <button
                  key={anchor.id}
                  type="button"
                  className={`itei-toc-nav-btn ${anchor.isSub ? 'is-sub' : ''} ${
                    activeAnchorId === anchor.id ? 'is-active' : ''
                  }`.trim()}
                  onClick={() => onJumpToSection?.(anchor.id)}
                >
                  {anchor.label}
                </button>
              ))}
            </nav>
          </section>
        ) : null}

        <section className="itei-side-section" aria-label="已传月报清单">
          <div className="itei-side-head">
            <h2 className="itei-side-title">已传月报（{fileRows.length} 份）</h2>
            {isFrozen ? (
              <span className="itei-frozen-badge" aria-label="月报源文件已冻结">
                已冻结
              </span>
            ) : onUploadMonthly ? (
              <>
                <button
                  type="button"
                  className="itei-rail-add-btn"
                  disabled={isProcessing}
                  onClick={() => addXlsxRef.current?.click()}
                >
                  <IconPlus size={14} stroke={2} aria-hidden="true" />
                  <span>补传月报</span>
                </button>
                <input
                  ref={addXlsxRef}
                  type="file"
                  className="itei-sr-only"
                  accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                  multiple
                  aria-label="追加导入月度考评表 .xlsx 文件"
                  onChange={(e) => {
                    void handleUploadXlsxFiles(e.target.files);
                    e.target.value = '';
                  }}
                />
              </>
            ) : null}
          </div>

          <div className="itei-source-summary">{missingSummary}</div>

          {fileRows.length === 0 ? (
            <p className="itei-muted">
              {isFrozen
                ? '当前无已冻结的月报源文件。'
                : '暂未导入月报文件，点击右上角「补传月报」添加。'}
            </p>
          ) : (
            <ul className="itei-file-list">
              {fileRows.map((row) => (
                <li
                  key={`${row.month ?? 'x'}-${row.displayName}-${row.idx}`}
                  className="itei-file-row"
                >
                  <button
                    type="button"
                    className="itei-file-open-btn"
                    title={`点击查看 ${row.displayName} 内容摘录`}
                    onClick={() => setPreviewRow(row)}
                  >
                    {row.displayName}
                  </button>
                  <span className="itei-file-meta">
                    {row.days !== null ? `${formatDaysValue(row.days)}天` : '已传'}
                  </span>
                  {!isFrozen && onRemoveMonthlyFile ? (
                    <button
                      type="button"
                      className="itei-file-remove-btn"
                      aria-label={`移除文件 ${row.displayName}`}
                      onClick={() => setConfirmRemoveRow(row)}
                    >
                      移除
                    </button>
                  ) : null}
                </li>
              ))}
            </ul>
          )}
        </section>
      </div>

      {/* 月报原始摘录只读预览弹窗 */}
      {previewRow ? (
        <div
          className="itei-modal-backdrop"
          onClick={() => setPreviewRow(null)}
        >
          <div
            className="itei-modal itei-modal-wide"
            role="dialog"
            aria-modal="true"
            aria-labelledby="itei-file-preview-title"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="itei-modal-head itei-modal-head-row">
              <h3 id="itei-file-preview-title" className="itei-modal-title">
                {previewRow.month ? `${previewRow.month} 月原始月报摘录` : '月报摘录'} —{' '}
                {previewRow.displayName}
              </h3>
              <button
                type="button"
                className="itei-icon-btn"
                aria-label="关闭月报预览"
                onClick={() => setPreviewRow(null)}
              >
                <IconX size={16} stroke={2} aria-hidden="true" />
              </button>
            </div>
            <div className="itei-modal-body itei-modal-body-scroll">
              {previewRow.report ? (
                <>
                  <p className="itei-preview-summary">
                    本月填报工作量：<strong>{formatDaysValue(previewRow.report.computedCategorySumDays)} 天</strong>
                  </p>
                  <div className="itei-preview-cat-list">
                    {ITEI_CATEGORIES.map((cat) => {
                      const items = previewRow.report!.actualItems.filter(
                        (it) => it.categoryId === cat.id,
                      );
                      const days = previewRow.report!.categoryActualDays[cat.id] ?? 0;
                      if (items.length === 0 && days <= 0) return null;
                      return (
                        <div key={cat.id} className="itei-preview-cat-block">
                          <div className="itei-preview-cat-head">
                            <strong>{cat.fullLabel}</strong>
                            <span>{formatDaysValue(days)} 天</span>
                          </div>
                          {items.length > 0 ? (
                            <ul className="itei-preview-item-list">
                              {items.map((it) => (
                                <li key={it.spanId}>{it.rawText || it.cleanedText}</li>
                              ))}
                            </ul>
                          ) : (
                            <p className="itei-caption">本月仅填写了天数，无详细文字记录。</p>
                          )}
                        </div>
                      );
                    })}
                  </div>
                </>
              ) : (
                <p className="itei-modal-text">当前文件已载入，可点击考核表正文段落查看汇总结果。</p>
              )}
            </div>
            <div className="itei-modal-actions">
              <button
                type="button"
                className="itei-btn-primary itei-btn-sm"
                onClick={() => setPreviewRow(null)}
              >
                关闭
              </button>
            </div>
          </div>
        </div>
      ) : null}

      {/* 移除月报二次确认弹窗（仅未冻结态可用） */}
      {!isFrozen && confirmRemoveRow && onRemoveMonthlyFile ? (
        <div
          className="itei-modal-backdrop"
          onClick={() => setConfirmRemoveRow(null)}
        >
          <div
            className="itei-modal"
            role="dialog"
            aria-modal="true"
            aria-labelledby="itei-remove-file-title"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="itei-modal-head">
              <h3 id="itei-remove-file-title" className="itei-modal-title">
                确认移除月报文件
              </h3>
            </div>
            <div className="itei-modal-body">
              <p className="itei-modal-text">
                确定要移除「{confirmRemoveRow.displayName}」吗？移除后年度汇总将重新计算，之后可随时补传。
              </p>
            </div>
            <div className="itei-modal-actions">
              <button
                type="button"
                className="itei-btn itei-btn-sm"
                onClick={() => setConfirmRemoveRow(null)}
              >
                取消
              </button>
              <button
                type="button"
                className="itei-btn-danger itei-btn-sm"
                onClick={() => {
                  const targetIdx = confirmRemoveRow.idx;
                  setConfirmRemoveRow(null);
                  onRemoveMonthlyFile(targetIdx);
                }}
              >
                确认移除
              </button>
            </div>
          </div>
        </div>
      ) : null}
    </aside>
  );
}

export interface DataCheckPanelProps {
  ledger: CanonicalAnnualLedger;
  canMutateDisambiguation: boolean;
  confirmedIds: ReadonlySet<string>;
  onSelectArbitration: (arbitrationId: string, optionId: string) => void;
  onConfirmArbitration: (arbitrationId: string) => void;
  onAcceptAllRecommended: () => void;
  onClose: () => void;
}

export function DataCheckPanel(props: DataCheckPanelProps): JSX.Element {
  const {
    ledger,
    canMutateDisambiguation,
    confirmedIds,
    onSelectArbitration,
    onConfirmArbitration,
    onAcceptAllRecommended,
    onClose,
  } = props;

  const totalCount = ledger.arbitrations.length;
  const pendingCount = ledger.arbitrations.filter((a) => !confirmedIds.has(a.id)).length;

  return (
    <aside className="itei-right-rail" aria-label="数据核对栏">
      <div className="itei-right-head">
        <h2 className="itei-right-title">
          <span>数据核对</span>
          {pendingCount > 0 ? (
            <span className="itei-badge-red">{pendingCount}</span>
          ) : (
            <span className="itei-badge-ok">已对齐</span>
          )}
        </h2>
        <button
          type="button"
          className="itei-right-close-btn"
          aria-label="收起数据核对栏"
          onClick={onClose}
        >
          收起
        </button>
      </div>

      {totalCount > 0 && pendingCount > 0 ? (
        <div className="itei-right-toolbar">
          <span className="itei-caption">以下 {pendingCount} 处需要您确认口径，选好后自动同步成稿</span>
          <button
            type="button"
            className="itei-btn-secondary itei-btn-xs"
            disabled={!canMutateDisambiguation}
            onClick={onAcceptAllRecommended}
          >
            <IconScale size={13} stroke={2} aria-hidden="true" />
            <span>全部采用推荐</span>
          </button>
        </div>
      ) : null}

      <div className="itei-right-scroll">
        {totalCount === 0 ? (
          <div className="itei-check-empty">
            <strong>各项数据均已对齐</strong>
            <p>各月天数合计与项目名称均无冲突，无需额外核对。</p>
          </div>
        ) : (
          <div className="itei-arb-list">
            {ledger.arbitrations.map((item) => {
              const isConfirmed = confirmedIds.has(item.id);
              const isWarn = isWarningArbitrationKind(item.kind);
              return (
                <article
                  key={item.id}
                  data-testid={`arb-item-${item.id}`}
                  className={`itei-arb-row ${isConfirmed ? 'is-confirmed' : ''}`.trim()}
                >
                  <div className="itei-arb-meta">
                    <span
                      className={
                        isConfirmed
                          ? 'itei-arb-badge is-done'
                          : isWarn
                            ? 'itei-arb-badge is-warn'
                            : 'itei-arb-badge is-info'
                      }
                    >
                      {isConfirmed ? '已确认' : getArbitrationKindLabel(item.kind)}
                    </span>
                    <span>
                      {item.month ? `${item.month} 月` : '跨月份'}
                      {item.categoryId ? ` · ${ITEI_CATEGORY_MAP[item.categoryId].name}` : ''}
                    </span>
                  </div>

                  <h3 className="itei-arb-title">{item.title}</h3>
                  <p className="itei-arb-summary">{item.summary}</p>

                  {item.evidenceQuotes.length > 0 ? (
                    <div className="itei-arb-quote">{item.evidenceQuotes[0]}</div>
                  ) : null}

                  <div className="itei-arb-options" role="radiogroup" aria-label={item.title}>
                    {item.options.map((opt) => {
                      const isSelected = item.selectedOptionId === opt.optionId;
                      const isRecommended = item.recommendedOptionId === opt.optionId;
                      return (
                        <label
                          key={opt.optionId}
                          className={`itei-arb-opt ${isSelected ? 'is-selected' : ''}`.trim()}
                        >
                          <input
                            type="radio"
                            name={`arb-${item.id}`}
                            value={opt.optionId}
                            checked={isSelected}
                            disabled={!canMutateDisambiguation}
                            onChange={() => onSelectArbitration(item.id, opt.optionId)}
                          />
                          <div>
                            <span className="itei-arb-opt-label">
                              {opt.label}
                              {isRecommended && !opt.label.includes('推荐') ? '（推荐）' : ''}
                            </span>
                            <span className="itei-arb-opt-desc">{opt.description}</span>
                          </div>
                        </label>
                      );
                    })}
                  </div>

                  {!isConfirmed ? (
                    <div className="itei-arb-actions">
                      <button
                        type="button"
                        className="itei-btn-primary itei-btn-xs"
                        onClick={() => onConfirmArbitration(item.id)}
                      >
                        <IconCheck size={13} stroke={2} aria-hidden="true" />
                        <span>确认采用</span>
                      </button>
                    </div>
                  ) : null}
                </article>
              );
            })}
          </div>
        )}
      </div>
    </aside>
  );
}
