import React, { useEffect, useMemo, useRef, useState } from 'react';
import { IconAlertTriangle, IconInfoCircle, IconX } from '@tabler/icons-react';
import {
  ITEI_CATEGORY_MAP,
  type CentiDays,
  type ClauseProvenance,
  type FinalizedSegmentSnapshot,
  type ITEICategoryId,
  type SourceMonthManifestEntry,
  type SourceSpanId,
  type SourceSpanIndex,
  type SourceSpanRecord,
} from '../../core/contract';
import { formatCentiDays } from '../../core/workdays';
import '../../styles/wordSplitInspector.css';

export interface ResolvedSliceAnchorItem {
  key: string;
  spanId: SourceSpanId;
  record: SourceSpanRecord;
  rawStart: number;
  rawEnd: number;
  month: number;
  cellRef: string;
  itemNumber: number;
  rangeOrdinal: number;
  totalRangesForSpan: number;
}

export interface MonthlyXlsxSliceInspectorProps {
  /** 当前激活的分句溯源记录（null 表示未选中具体分句） */
  clause: ClauseProvenance | null;
  /** 当前选中段落（无分句锚点时回退展示段落级来源集合） */
  segment?: FinalizedSegmentSnapshot | null;
  /** 不可变来源索引 */
  sourceSpanIndex?: SourceSpanIndex | null;
  /** 按月份（1..12）索引的锁定月报元数据与原格原文 */
  manifestEntriesByMonth?: Partial<Record<number, SourceMonthManifestEntry>>;
  /** 历史兼容参数 */
  allocatedCentiDaysBySpanId?: Record<SourceSpanId, CentiDays>;
  /** 当前选中的来源条目 ID（受控可选） */
  selectedSpanId?: SourceSpanId | null;
  /** 切换来源条目回调（受控可选） */
  onSelectSpanId?: (spanId: SourceSpanId) => void;
  /** 原表不可用时的错误说明 */
  sourceUnavailableMessage?: string | null;
  /** 关闭/取消当前批注选中 */
  onClose?: () => void;
  /** 顶部无障碍标签 */
  title?: string;
  /** 额外容器类名 */
  className?: string;
}

function parseRowNumberFromCellRef(cellRef: string, fallbackCategoryId: ITEICategoryId): number {
  const m = (cellRef ?? '').match(/(\d+)$/);
  if (m) {
    const parsed = Number(m[1]);
    if (Number.isInteger(parsed) && parsed > 0) {
      return parsed;
    }
  }
  return 2 + fallbackCategoryId;
}

function normalizeErrorPrefix(message: string): string {
  const trimmed = message.trim();
  if (!trimmed) return '错误：原表不可用。';
  return trimmed.startsWith('错误：') ? trimmed : `错误：${trimmed}`;
}

/**
 * 使用纯 React 节点安全高亮 [rawStart, rawEnd) 字符区间，禁止 dangerouslySetInnerHTML。
 */
export function renderHighlightedSliceNodes(
  rawText: string,
  rawStart: number,
  rawEnd: number,
  markRef?: React.Ref<HTMLElement>,
): React.ReactNode {
  const text = rawText ?? '';
  if (text.length === 0) {
    return <span>—</span>;
  }
  const safeStart = Math.max(
    0,
    Math.min(text.length, Number.isFinite(rawStart) ? Math.trunc(rawStart) : 0),
  );
  const safeEnd = Math.max(
    safeStart,
    Math.min(text.length, Number.isFinite(rawEnd) ? Math.trunc(rawEnd) : safeStart),
  );
  if (safeEnd <= safeStart) {
    return <span>{text}</span>;
  }
  const before = text.slice(0, safeStart);
  const target = text.slice(safeStart, safeEnd);
  const after = text.slice(safeEnd);
  return (
    <>
      {before}
      <mark ref={markRef} className="itei-slice-mark">
        {target}
      </mark>
      {after}
    </>
  );
}

function resolveAnchorItems(params: {
  clause: ClauseProvenance | null;
  segment?: FinalizedSegmentSnapshot | null;
  sourceSpanIndex?: SourceSpanIndex | null;
}): {
  items: ResolvedSliceAnchorItem[];
  missingSpanIds: SourceSpanId[];
  isManualNoSource: boolean;
  isSegmentFallback: boolean;
} {
  const { clause, segment, sourceSpanIndex } = params;
  const spansById = sourceSpanIndex?.spansById ?? {};

  if (clause && clause.originKind === 'manual') {
    return {
      items: [],
      missingSpanIds: [],
      isManualNoSource: true,
      isSegmentFallback: false,
    };
  }

  const isCustomRewriteWithoutClauseAnchors = Boolean(
    clause &&
      segment?.isCustomOverridden &&
      clause.anchors.length === 0 &&
      clause.sourceSpanIds.length === 0,
  );

  let rawTargets: Array<{ spanId: SourceSpanId; rawStart?: number; rawEnd?: number }> = [];
  let isSegmentFallback = false;

  if (clause && !isCustomRewriteWithoutClauseAnchors) {
    if (clause.anchors.length > 0) {
      rawTargets = clause.anchors.map((a) => ({
        spanId: a.spanId,
        rawStart: a.rawStart,
        rawEnd: a.rawEnd,
      }));
    } else if (clause.sourceSpanIds.length > 0) {
      rawTargets = clause.sourceSpanIds.map((sid) => ({ spanId: sid }));
    }
  } else if (segment && segment.sourceSpanIds.length > 0) {
    rawTargets = segment.sourceSpanIds.map((sid) => ({ spanId: sid }));
    isSegmentFallback = true;
  }

  if (rawTargets.length === 0) {
    const isManual =
      Boolean(clause && clause.sourceSpanIds.length === 0) ||
      Boolean(segment && segment.isCustomOverridden && segment.sourceSpanIds.length === 0);
    return {
      items: [],
      missingSpanIds: [],
      isManualNoSource: isManual,
      isSegmentFallback: false,
    };
  }

  const dedupedTargets: Array<{ spanId: SourceSpanId; rawStart: number; rawEnd: number }> = [];
  const seenKeys = new Set<string>();
  const missingSpanIds: SourceSpanId[] = [];
  const seenMissing = new Set<string>();

  for (const t of rawTargets) {
    const rec = spansById[t.spanId];
    if (!rec) {
      if (!seenMissing.has(t.spanId)) {
        seenMissing.add(t.spanId);
        missingSpanIds.push(t.spanId);
      }
      continue;
    }
    const start = t.rawStart ?? rec.rawStart;
    const end = t.rawEnd ?? rec.rawEnd;
    const key = `${t.spanId}::${start}::${end}`;
    if (seenKeys.has(key)) continue;
    seenKeys.add(key);
    dedupedTargets.push({ spanId: t.spanId, rawStart: start, rawEnd: end });
  }

  dedupedTargets.sort((a, b) => {
    const ra = spansById[a.spanId];
    const rb = spansById[b.spanId];
    if (ra.confirmedMonth !== rb.confirmedMonth) {
      return ra.confirmedMonth - rb.confirmedMonth;
    }
    const rowA = parseRowNumberFromCellRef(ra.cellRef, ra.originalCategoryId);
    const rowB = parseRowNumberFromCellRef(rb.cellRef, rb.originalCategoryId);
    if (rowA !== rowB) return rowA - rowB;
    if (ra.itemIndex !== rb.itemIndex) return ra.itemIndex - rb.itemIndex;
    if (a.rawStart !== b.rawStart) return a.rawStart - b.rawStart;
    return a.rawEnd - b.rawEnd;
  });

  const totalBySpan = new Map<SourceSpanId, number>();
  for (const t of dedupedTargets) {
    totalBySpan.set(t.spanId, (totalBySpan.get(t.spanId) ?? 0) + 1);
  }
  const seenCountBySpan = new Map<SourceSpanId, number>();

  const items: ResolvedSliceAnchorItem[] = dedupedTargets.map((t) => {
    const rec = spansById[t.spanId];
    const ord = (seenCountBySpan.get(t.spanId) ?? 0) + 1;
    seenCountBySpan.set(t.spanId, ord);
    return {
      key: `${t.spanId}::${t.rawStart}::${t.rawEnd}`,
      spanId: t.spanId,
      record: rec,
      rawStart: t.rawStart,
      rawEnd: t.rawEnd,
      month: rec.confirmedMonth,
      cellRef: rec.cellRef,
      itemNumber: rec.itemIndex + 1,
      rangeOrdinal: ord,
      totalRangesForSpan: totalBySpan.get(t.spanId) ?? 1,
    };
  });

  return {
    items,
    missingSpanIds,
    isManualNoSource: false,
    isSegmentFallback,
  };
}

export function MonthlyXlsxSliceInspector(props: MonthlyXlsxSliceInspectorProps): JSX.Element {
  const {
    clause,
    segment = null,
    sourceSpanIndex = null,
    manifestEntriesByMonth,
    selectedSpanId,
    onSelectSpanId,
    sourceUnavailableMessage = null,
    onClose,
    title = '月报原文批注',
    className,
  } = props;

  const resolved = useMemo(
    () => resolveAnchorItems({ clause, segment, sourceSpanIndex }),
    [clause, segment, sourceSpanIndex],
  );

  const [internalAnchorKey, setInternalAnchorKey] = useState<string | null>(null);
  const markRef = useRef<HTMLElement | null>(null);

  useEffect(() => {
    setInternalAnchorKey(null);
  }, [clause?.clauseId, segment?.segmentId]);

  const activeItem = useMemo((): ResolvedSliceAnchorItem | null => {
    if (resolved.items.length === 0) return null;
    if (selectedSpanId) {
      const byControlledSpan = resolved.items.find((it) => it.spanId === selectedSpanId);
      if (byControlledSpan) return byControlledSpan;
    }
    if (internalAnchorKey) {
      const byInternalKey = resolved.items.find((it) => it.key === internalAnchorKey);
      if (byInternalKey) return byInternalKey;
    }
    return resolved.items[0];
  }, [resolved.items, selectedSpanId, internalAnchorKey]);

  useEffect(() => {
    if (!activeItem) return;
    const el = markRef.current;
    if (el && typeof el.scrollIntoView === 'function') {
      el.scrollIntoView({ block: 'nearest' });
    }
  }, [activeItem]);

  const activeRecord = activeItem?.record ?? null;
  const activeMonth = activeRecord?.confirmedMonth ?? 0;
  const manifestEntry = activeMonth > 0 ? manifestEntriesByMonth?.[activeMonth] : undefined;
  const rawCells = manifestEntry?.rawCellsByRef;

  const activeRowNumber = activeRecord
    ? parseRowNumberFromCellRef(activeRecord.cellRef, activeRecord.originalCategoryId)
    : 0;
  const aCellRef = activeRowNumber > 0 ? `A${activeRowNumber}` : '';
  const bCellRef = activeRecord?.cellRef ?? '';
  const cCellRef = activeRecord?.cColCellRef ?? (activeRowNumber > 0 ? `C${activeRowNumber}` : '');

  const aCellText = activeRecord
    ? (activeRecord.rawAValue?.trim() ||
        rawCells?.[aCellRef]?.trim() ||
        ITEI_CATEGORY_MAP[activeRecord.originalCategoryId].monthlyLabel)
    : '';
  const bCellText = activeRecord
    ? (activeRecord.rawCellText || rawCells?.[bCellRef] || activeRecord.rawText)
    : '';
  const cCellText = activeRecord
    ? (activeRecord.rawBookCellText ||
        rawCells?.[cCellRef] ||
        formatCentiDays(activeRecord.bookCellCentiDays))
    : '';

  const monthOccurrenceCounts = useMemo(() => {
    const counts = new Map<number, number>();
    for (const item of resolved.items) {
      counts.set(item.month, (counts.get(item.month) ?? 0) + 1);
    }
    return counts;
  }, [resolved.items]);

  const handleSelectAnchor = (item: ResolvedSliceAnchorItem): void => {
    setInternalAnchorKey(item.key);
    if (onSelectSpanId) {
      onSelectSpanId(item.spanId);
    }
  };

  const hasSelection = Boolean(clause || segment);

  if (!sourceUnavailableMessage && !hasSelection) {
    return (
      <aside className={`itei-comment-rail is-idle ${className ?? ''}`.trim()} aria-label={title}>
        <p className="itei-comment-idle-hint">点击左侧正文语句，查看对应月报 Excel 原文</p>
      </aside>
    );
  }

  let sameMonthSeq = 0;
  let lastSeenMonth = -1;

  return (
    <aside className={`itei-comment-rail ${className ?? ''}`.trim()} aria-label={title}>
      {sourceUnavailableMessage ? (
        <div className="itei-inspector-notice is-error" role="alert">
          <IconAlertTriangle size={15} stroke={2} aria-hidden="true" />
          <span>{normalizeErrorPrefix(sourceUnavailableMessage)}</span>
        </div>
      ) : null}

      {!sourceUnavailableMessage && resolved.isManualNoSource ? (
        <div className="itei-inspector-notice is-manual" role="status">
          <IconInfoCircle size={15} stroke={2} aria-hidden="true" />
          <span>该句无对应月报原文记录</span>
        </div>
      ) : null}

      {!sourceUnavailableMessage &&
      !resolved.isManualNoSource &&
      hasSelection &&
      resolved.items.length === 0 &&
      resolved.missingSpanIds.length > 0 ? (
        <div className="itei-inspector-notice is-error" role="alert">
          <IconAlertTriangle size={15} stroke={2} aria-hidden="true" />
          <span>错误：未找到对应月报原文条目。</span>
        </div>
      ) : null}

      {!sourceUnavailableMessage && activeItem && activeRecord ? (
        <section
          className="itei-xlsx-card"
          role="region"
          aria-label="月报 Excel 原文切片"
          data-source-filename={activeRecord.filename}
          data-source-month={activeMonth}
          data-hit-cell={bCellRef}
        >
          {/* 顶部类 Excel 工作表月份标签栏 */}
          <div className="itei-xlsx-tabbar">
            <div className="itei-xlsx-tabs" role="tablist" aria-label="来源月份">
              {resolved.items.map((item) => {
                if (item.month === lastSeenMonth) {
                  sameMonthSeq += 1;
                } else {
                  lastSeenMonth = item.month;
                  sameMonthSeq = 1;
                }
                const isActive = activeItem.key === item.key;
                const baseMonth = item.month > 0 ? `${item.month}月` : '待定';
                const tabLabel =
                  (monthOccurrenceCounts.get(item.month) ?? 0) > 1
                    ? `${baseMonth} (${sameMonthSeq})`
                    : baseMonth;
                return (
                  <button
                    key={item.key}
                    type="button"
                    role="tab"
                    aria-selected={isActive}
                    className={`itei-xlsx-tab${isActive ? ' is-active' : ''}`}
                    onClick={() => handleSelectAnchor(item)}
                  >
                    {tabLabel}
                  </button>
                );
              })}
            </div>

            {onClose ? (
              <button
                type="button"
                className="itei-xlsx-close-btn"
                aria-label="关闭批注"
                onClick={onClose}
              >
                <IconX size={14} stroke={2} aria-hidden="true" />
              </button>
            ) : null}
          </div>

          {/* 纯粹类 .xlsx 行列标切片网格 */}
          <div className="itei-xlsx-grid-wrap">
            <table className="itei-xlsx-table" aria-label="命中行原始单元格切片">
              <thead>
                <tr>
                  <th className="itei-xlsx-corner" aria-hidden="true" />
                  <th className="itei-xlsx-col-a" scope="col">
                    A
                  </th>
                  <th className="itei-xlsx-col-b" scope="col">
                    B
                  </th>
                  <th className="itei-xlsx-col-c" scope="col">
                    C
                  </th>
                </tr>
              </thead>
              <tbody>
                <tr className="itei-xlsx-data-row">
                  <th scope="row" className="itei-xlsx-rownum">
                    {activeRowNumber}
                  </th>
                  <td className="itei-xlsx-cell-a">{aCellText}</td>
                  <td className="itei-xlsx-cell-b">
                    {renderHighlightedSliceNodes(
                      bCellText,
                      activeItem.rawStart,
                      activeItem.rawEnd,
                      markRef,
                    )}
                  </td>
                  <td className="itei-xlsx-cell-c">{cCellText}</td>
                </tr>
              </tbody>
            </table>
          </div>
        </section>
      ) : null}
    </aside>
  );
}
