import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  IconAlertTriangle,
  IconChevronDown,
  IconChevronUp,
  IconFileSpreadsheet,
  IconInfoCircle,
  IconX,
} from '@tabler/icons-react';
import {
  ITEI_CATEGORIES,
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

export interface MonthlySliceCategorySummary {
  categoryId: ITEICategoryId;
  monthlyLabel: string;
  bCellRef: string;
  cCellRef: string;
  bTextPreview: string;
  bookValueText: string;
  itemCount: number;
}

export interface MonthlyXlsxSliceInspectorProps {
  /** 当前激活的分句溯源记录（null 表示未选中具体分句） */
  clause: ClauseProvenance | null;
  /** 当前选中段落（用于在自由改写或无分句时回退展示段落级来源集合） */
  segment?: FinalizedSegmentSnapshot | null;
  /** 不可变来源索引 */
  sourceSpanIndex?: SourceSpanIndex | null;
  /** 按月份（1..12）索引的锁定月报元数据与原格原文 */
  manifestEntriesByMonth?: Partial<Record<number, SourceMonthManifestEntry>>;
  /** 按 spanId 索引的当前核定分摊工时（CentiDays） */
  allocatedCentiDaysBySpanId?: Record<SourceSpanId, CentiDays>;
  /** 当前选中的来源条目 ID（受控可选） */
  selectedSpanId?: SourceSpanId | null;
  /** 切换来源条目回调（受控可选） */
  onSelectSpanId?: (spanId: SourceSpanId) => void;
  /** 原表不可用时的错误说明（例如迁移缺原始文件） */
  sourceUnavailableMessage?: string | null;
  /** 顶部标题文案 */
  title?: string;
  /** 下半区嵌入的编辑插槽（维持“上切片、下编辑器”固定结构） */
  children?: React.ReactNode;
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
): React.ReactNode {
  const text = rawText ?? '';
  if (text.length === 0) {
    return <span>（空）</span>;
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
      <mark className="itei-slice-mark">{target}</mark>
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

  // 人工新增句或明确标记为 manual：严禁伪造单格高亮
  if (clause && clause.originKind === 'manual') {
    return {
      items: [],
      missingSpanIds: [],
      isManualNoSource: true,
      isSegmentFallback: false,
    };
  }

  // 自由整段改写且分句无直接锚点时：若原段有关联来源，仅作为段落级来源集合展示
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

  // 按确认月份升序 → 原始行号升序 → 条目序号升序 → 字符起点升序稳定排列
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

function buildOtherCategoriesForMonth(params: {
  month: number;
  excludeCategoryId: ITEICategoryId;
  manifestEntry?: SourceMonthManifestEntry;
  sourceSpanIndex?: SourceSpanIndex | null;
}): MonthlySliceCategorySummary[] {
  const { month, excludeCategoryId, manifestEntry, sourceSpanIndex } = params;
  const rawCells = manifestEntry?.rawCellsByRef;
  const spansByCat = new Map<ITEICategoryId, SourceSpanRecord[]>();

  if (sourceSpanIndex && month > 0) {
    for (const sid of sourceSpanIndex.orderedActualSpanIds) {
      const rec = sourceSpanIndex.spansById[sid];
      if (!rec || rec.confirmedMonth !== month) continue;
      const list = spansByCat.get(rec.originalCategoryId) ?? [];
      list.push(rec);
      spansByCat.set(rec.originalCategoryId, list);
    }
  }

  return ITEI_CATEGORIES.filter((cat) => cat.id !== excludeCategoryId).map((cat) => {
    const rowNum = 2 + cat.id;
    const bCellRef = `B${rowNum}`;
    const cCellRef = `C${rowNum}`;
    const catSpans = spansByCat.get(cat.id) ?? [];

    const rawB = rawCells?.[bCellRef]?.trim() ?? '';
    const fallbackB =
      catSpans.length > 0
        ? catSpans.map((s) => s.cleanedText || s.rawText).join('；')
        : '无填报记录';
    const bTextPreview = rawB || fallbackB;

    const rawC = rawCells?.[cCellRef]?.trim() ?? '';
    let bookValueText = '0 天';
    if (catSpans.length > 0) {
      bookValueText = `${formatCentiDays(catSpans[0].bookCellCentiDays)} 天`;
    } else if (rawC) {
      bookValueText = rawC.endsWith('天') ? rawC : `${rawC} 天`;
    }

    return {
      categoryId: cat.id,
      monthlyLabel: cat.monthlyLabel,
      bCellRef,
      cCellRef,
      bTextPreview,
      bookValueText,
      itemCount: catSpans.length,
    };
  });
}

function getOriginKindLabel(clause: ClauseProvenance | null, isSegmentFallback: boolean): string {
  if (!clause) {
    return isSegmentFallback ? '原段来源集合' : '待选中分句';
  }
  if (clause.originKind === 'manual') return '人工补充';
  if (clause.originKind === 'synthesized') {
    return isSegmentFallback ? '自由改写 · 原段来源' : '跨月合成';
  }
  return '月报原文';
}

export function MonthlyXlsxSliceInspector(props: MonthlyXlsxSliceInspectorProps): JSX.Element {
  const {
    clause,
    segment = null,
    sourceSpanIndex = null,
    manifestEntriesByMonth,
    allocatedCentiDaysBySpanId,
    selectedSpanId,
    onSelectSpanId,
    sourceUnavailableMessage = null,
    title = '月报原表切片溯源',
    children,
    className,
  } = props;

  const resolved = useMemo(
    () => resolveAnchorItems({ clause, segment, sourceSpanIndex }),
    [clause, segment, sourceSpanIndex],
  );

  const [internalAnchorKey, setInternalAnchorKey] = useState<string | null>(null);
  const [showOtherCategories, setShowOtherCategories] = useState<boolean>(false);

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
    ? (activeRecord.rawBookCellText || rawCells?.[cCellRef] || formatCentiDays(activeRecord.bookCellCentiDays))
    : '';

  // 对应计划行（仅供对照，不计工时）
  const planCellRef = activeRecord?.relatedPlanCellRef ?? '';
  const planRowNumber = activeRecord && planCellRef
    ? parseRowNumberFromCellRef(planCellRef, activeRecord.originalCategoryId)
    : 0;
  const planARef = planRowNumber > 0 ? `A${planRowNumber}` : '';
  const planCRef = planRowNumber > 0 ? `C${planRowNumber}` : '';
  const hasPlanRow = Boolean(planCellRef && rawCells && (rawCells[planCellRef] !== undefined || rawCells[planARef] !== undefined));
  const planAText = hasPlanRow && rawCells ? (rawCells[planARef]?.trim() || aCellText) : '';
  const planBText = hasPlanRow && rawCells ? (rawCells[planCellRef] ?? '') : '';
  const planCText = hasPlanRow && rawCells ? (rawCells[planCRef] ?? '') : '';

  const allocatedCenti =
    activeRecord && allocatedCentiDaysBySpanId && activeRecord.spanId in allocatedCentiDaysBySpanId
      ? allocatedCentiDaysBySpanId[activeRecord.spanId]
      : undefined;

  const otherCategories = useMemo(() => {
    if (!activeRecord || activeMonth <= 0) return [];
    return buildOtherCategoriesForMonth({
      month: activeMonth,
      excludeCategoryId: activeRecord.originalCategoryId,
      manifestEntry,
      sourceSpanIndex,
    });
  }, [activeRecord, activeMonth, manifestEntry, sourceSpanIndex]);

  const periodDisplay = activeRecord
    ? manifestEntry?.rawPeriodText?.trim() ||
      (manifestEntry?.sourceYear
        ? `${manifestEntry.sourceYear}年${activeMonth > 0 ? `${activeMonth}月` : '待指派'}`
        : activeMonth > 0
          ? `${activeMonth}月`
          : '待指派')
    : '';

  const originTagLabel = getOriginKindLabel(clause, resolved.isSegmentFallback);

  const handleSelectAnchor = (item: ResolvedSliceAnchorItem): void => {
    setInternalAnchorKey(item.key);
    if (onSelectSpanId) {
      onSelectSpanId(item.spanId);
    }
  };

  return (
    <aside
      className={`itei-inspector ${className ?? ''}`.trim()}
      aria-label={title}
    >
      {/* 上半区：真实月报切片 */}
      <div className="itei-inspector-slice-pane">
        <div className="itei-inspector-head">
          <h3 className="itei-inspector-title">
            <IconFileSpreadsheet size={16} stroke={2} aria-hidden="true" />
            <span>{title}</span>
          </h3>
          <span className="itei-inspector-origin-tag">{originTagLabel}</span>
        </div>

        <div className="itei-inspector-body">
          {sourceUnavailableMessage ? (
            <div className="itei-inspector-notice is-error" role="alert">
              <IconAlertTriangle size={16} stroke={2} aria-hidden="true" />
              <div>
                <p className="itei-inspector-notice-title">原表不可用</p>
                <p className="itei-inspector-notice-desc">
                  {normalizeErrorPrefix(sourceUnavailableMessage)}
                </p>
              </div>
            </div>
          ) : null}

          {!sourceUnavailableMessage && !clause && !segment ? (
            <div className="itei-inspector-notice">
              <IconInfoCircle size={16} stroke={2} aria-hidden="true" />
              <div>
                <p className="itei-inspector-notice-title">点击左侧正文分句查看出处</p>
                <p className="itei-inspector-notice-desc">
                  选中任意分句后，此处将按真实月报行高亮命中原文区间与工时分摊。
                </p>
              </div>
            </div>
          ) : null}

          {!sourceUnavailableMessage && resolved.isManualNoSource ? (
            <div className="itei-inspector-notice is-manual" role="status">
              <IconInfoCircle size={16} stroke={2} aria-hidden="true" />
              <div>
                <p className="itei-inspector-notice-title">人工补充，无直接来源</p>
                <p className="itei-inspector-notice-desc">
                  该句属于人工新增或自由改写内容，不映射或伪造单格 Excel 高亮。
                </p>
              </div>
            </div>
          ) : null}

          {!sourceUnavailableMessage &&
          !resolved.isManualNoSource &&
          (clause || segment) &&
          resolved.items.length === 0 &&
          resolved.missingSpanIds.length > 0 ? (
            <div className="itei-inspector-notice is-error" role="alert">
              <IconAlertTriangle size={16} stroke={2} aria-hidden="true" />
              <div>
                <p className="itei-inspector-notice-title">原表不可用</p>
                <p className="itei-inspector-notice-desc">
                  错误：当前索引中未找到对应来源条目（{resolved.missingSpanIds.length} 条缺失）。
                </p>
              </div>
            </div>
          ) : null}

          {!sourceUnavailableMessage && resolved.isSegmentFallback && activeRecord ? (
            <div className="itei-inspector-notice is-manual" role="status">
              <IconInfoCircle size={16} stroke={2} aria-hidden="true" />
              <div>
                <p className="itei-inspector-notice-title">自由改写段落 · 仅显示原段来源集合</p>
                <p className="itei-inspector-notice-desc">
                  整段改写不从标点反向猜配单句锚点，下方可切换查看该段落原始关联来源。
                </p>
              </div>
            </div>
          ) : null}

          {!sourceUnavailableMessage && resolved.items.length > 1 ? (
            <div className="itei-slice-switcher" role="group" aria-label="切换多来源条目">
              <span className="itei-slice-switcher-label">
                关联来源（共 {resolved.items.length} 处，按月份与条目排序）
              </span>
              <div className="itei-slice-switcher-list">
                {resolved.items.map((item) => {
                  const isActive = activeItem?.key === item.key;
                  const rangeSuffix =
                    item.totalRangesForSpan > 1 ? `·片段${item.rangeOrdinal}` : '';
                  const monthLabel = item.month > 0 ? `${item.month}月` : '待指派';
                  return (
                    <button
                      key={item.key}
                      type="button"
                      className={`itei-slice-switch-btn ${isActive ? 'is-active' : ''}`.trim()}
                      aria-pressed={isActive}
                      onClick={() => handleSelectAnchor(item)}
                    >
                      {monthLabel} {item.cellRef} 第{item.itemNumber}条{rangeSuffix}
                    </button>
                  );
                })}
              </div>
            </div>
          ) : null}

          {!sourceUnavailableMessage && activeItem && activeRecord ? (
            <>
              {/* 元数据栏 */}
              <div className="itei-slice-meta-grid" aria-label="月报来源元信息">
                <div className="itei-slice-meta-item">
                  <span className="itei-slice-meta-key">源员工</span>
                  <span className="itei-slice-meta-val">
                    {manifestEntry?.sourceEmployeeName?.trim() || '未记录'}
                  </span>
                </div>
                <div className="itei-slice-meta-item">
                  <span className="itei-slice-meta-key">考评周期</span>
                  <span className="itei-slice-meta-val">{periodDisplay}</span>
                </div>
                <div className="itei-slice-meta-item is-wide">
                  <span className="itei-slice-meta-key">文件名</span>
                  <span className="itei-slice-meta-val">{activeRecord.filename}</span>
                </div>
                <div className="itei-slice-meta-item">
                  <span className="itei-slice-meta-key">工作表</span>
                  <span className="itei-slice-meta-val">{activeRecord.sheetName}</span>
                </div>
                <div className="itei-slice-meta-item">
                  <span className="itei-slice-meta-key">单元格坐标</span>
                  <span className="itei-slice-meta-val">
                    {bCellRef} / {cCellRef}
                  </span>
                </div>
              </div>

              {/* 账面 / 分项 / 分摊工时 */}
              <div className="itei-slice-hours-bar" aria-label="单元格工时对照">
                <div className="itei-slice-hour-cell">
                  <span className="itei-slice-hour-label">账面值（{cCellRef}）</span>
                  <span className="itei-slice-hour-val">
                    {formatCentiDays(activeRecord.bookCellCentiDays)} 天
                  </span>
                </div>
                <div className="itei-slice-hour-cell">
                  <span className="itei-slice-hour-label">分项标注</span>
                  <span className="itei-slice-hour-val">
                    {activeRecord.itemizedCentiDays !== null
                      ? `${formatCentiDays(activeRecord.itemizedCentiDays)} 天`
                      : '未标分项'}
                  </span>
                </div>
                <div className="itei-slice-hour-cell">
                  <span className="itei-slice-hour-label">当前分摊工时</span>
                  <span className="itei-slice-hour-val">
                    {allocatedCenti !== undefined
                      ? `${formatCentiDays(allocatedCenti)} 天`
                      : '未计算'}
                  </span>
                </div>
              </div>

              {/* 命中行 A/B/C 三列原文与黄色精确高亮 */}
              <div className="itei-slice-table-wrap">
                <table className="itei-slice-table" aria-label="命中行原始单元格切片">
                  <colgroup>
                    <col className="itei-slice-col-a" />
                    <col className="itei-slice-col-b" />
                    <col className="itei-slice-col-c" />
                  </colgroup>
                  <thead>
                    <tr>
                      <th scope="col">A 列（类别）</th>
                      <th scope="col">B 列（工作内容原文）</th>
                      <th scope="col">C 列（账面）</th>
                    </tr>
                  </thead>
                  <tbody>
                    <tr className="is-hit-row" data-hit-cell={bCellRef}>
                      <td>
                        <div className="itei-slice-coord-tag">{aCellRef}</div>
                        <div className="itei-slice-cell-pre">{aCellText}</div>
                      </td>
                      <td>
                        <div className="itei-slice-coord-tag">
                          {bCellRef} · 第{activeItem.itemNumber}条 [{activeItem.rawStart}, {activeItem.rawEnd})
                        </div>
                        <div className="itei-slice-cell-pre">
                          {renderHighlightedSliceNodes(
                            bCellText,
                            activeItem.rawStart,
                            activeItem.rawEnd,
                          )}
                        </div>
                      </td>
                      <td className="itei-slice-cell-num">
                        <div className="itei-slice-coord-tag">{cCellRef}</div>
                        <div>{cCellText}</div>
                      </td>
                    </tr>
                  </tbody>
                </table>
              </div>

              {/* 对应计划行（若存在） */}
              {planCellRef ? (
                <div className="itei-slice-plan-box" aria-label="关联计划行对照">
                  <div className="itei-slice-plan-head">
                    <span>关联计划行（{planCellRef}）</span>
                    <span>计划仅供对照</span>
                  </div>
                  {hasPlanRow ? (
                    <table className="itei-slice-table itei-slice-plan-table">
                      <colgroup>
                        <col className="itei-slice-col-a" />
                        <col className="itei-slice-col-b" />
                        <col className="itei-slice-col-c" />
                      </colgroup>
                      <tbody>
                        <tr>
                          <td>
                            <div className="itei-slice-coord-tag">{planARef}</div>
                            <div className="itei-slice-cell-pre">{planAText}</div>
                          </td>
                          <td>
                            <div className="itei-slice-coord-tag">{planCellRef}</div>
                            <div className="itei-slice-cell-pre">
                              {planBText.trim() ? planBText : '（无计划内容）'}
                            </div>
                          </td>
                          <td className="itei-slice-cell-num">
                            <div className="itei-slice-coord-tag">{planCRef}</div>
                            <div>{planCText.trim() || '—'}</div>
                          </td>
                        </tr>
                      </tbody>
                    </table>
                  ) : (
                    <div className="itei-inspector-body">
                      <span className="itei-slice-meta-key">
                        计划格 {planCellRef} 暂无原文快照（计划仅供对照，不计入完成工时）。
                      </span>
                    </div>
                  )}
                </div>
              ) : null}

              {/* 可就地展开的当月其他分类汇总列表 */}
              {otherCategories.length > 0 ? (
                <div className="itei-slice-other-wrap">
                  <button
                    type="button"
                    className="itei-slice-other-toggle"
                    aria-expanded={showOtherCategories}
                    onClick={() => setShowOtherCategories((v) => !v)}
                  >
                    <span>
                      当月其他分类（{activeMonth} 月 · 共 {otherCategories.length} 类）
                    </span>
                    {showOtherCategories ? (
                      <IconChevronUp size={15} stroke={2} aria-hidden="true" />
                    ) : (
                      <IconChevronDown size={15} stroke={2} aria-hidden="true" />
                    )}
                  </button>
                  {showOtherCategories ? (
                    <ul className="itei-slice-other-list">
                      {otherCategories.map((cat) => (
                        <li key={cat.categoryId} className="itei-slice-other-row">
                          <div className="itei-slice-other-row-head">
                            <span>
                              {cat.monthlyLabel}（{cat.bCellRef} / {cat.cCellRef}）
                            </span>
                            <span>{cat.bookValueText}</span>
                          </div>
                          <div className="itei-slice-other-row-text">{cat.bTextPreview}</div>
                        </li>
                      ))}
                    </ul>
                  ) : null}
                </div>
              ) : null}
            </>
          ) : null}
        </div>
      </div>

      {/* 下半区：固定编辑器插槽（只读弹窗模式下不渲染） */}
      {children ? <div className="itei-inspector-editor-slot">{children}</div> : null}
    </aside>
  );
}

export interface MonthlyXlsxSliceModalProps {
  open: boolean;
  clause: ClauseProvenance | null;
  segment: FinalizedSegmentSnapshot | null;
  sourceSpanIndex?: SourceSpanIndex | null;
  manifestEntriesByMonth?: Partial<Record<number, SourceMonthManifestEntry>>;
  allocatedCentiDaysBySpanId?: Record<SourceSpanId, CentiDays>;
  sourceUnavailableMessage?: string | null;
  onClose: () => void;
}

/**
 * T09: 只读模态 Excel 溯源弹窗。点击或按 Enter/Space 打开，Escape 或关闭按钮关闭。
 */
export function MonthlyXlsxSliceModal(props: MonthlyXlsxSliceModalProps): JSX.Element | null {
  const {
    open,
    clause,
    segment,
    sourceSpanIndex = null,
    manifestEntriesByMonth,
    allocatedCentiDaysBySpanId,
    sourceUnavailableMessage = null,
    onClose,
  } = props;
  const closeBtnRef = useRef<HTMLButtonElement | null>(null);

  useEffect(() => {
    if (!open) return;
    closeBtnRef.current?.focus();
    const onKeyDown = (e: KeyboardEvent): void => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        onClose();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [open, onClose]);

  if (!open) return null;

  return (
    <div
      className="itei-slice-modal-backdrop"
      onClick={(e) => {
        if (e.target === e.currentTarget) {
          onClose();
        }
      }}
    >
      <div
        className="itei-slice-modal-dialog"
        role="dialog"
        aria-modal="true"
        aria-labelledby="itei-slice-modal-title"
        onKeyDown={(e) => {
          if (e.key === 'Escape') {
            e.preventDefault();
            e.stopPropagation();
            onClose();
          }
        }}
      >
        <div className="itei-slice-modal-head">
          <h2 id="itei-slice-modal-title" className="itei-slice-modal-title">
            <IconFileSpreadsheet size={16} stroke={2} aria-hidden="true" />
            <span>原始月报溯源（只读）</span>
          </h2>
          <button
            ref={closeBtnRef}
            type="button"
            className="itei-ws-btn itei-ws-btn-sm"
            aria-label="关闭溯源弹窗"
            onClick={onClose}
          >
            <IconX size={14} stroke={2} aria-hidden="true" />
            <span>关闭</span>
          </button>
        </div>
        <div className="itei-slice-modal-body">
          <MonthlyXlsxSliceInspector
            clause={clause}
            segment={segment}
            sourceSpanIndex={sourceSpanIndex}
            manifestEntriesByMonth={manifestEntriesByMonth}
            allocatedCentiDaysBySpanId={allocatedCentiDaysBySpanId}
            sourceUnavailableMessage={sourceUnavailableMessage}
          />
        </div>
      </div>
    </div>
  );
}
