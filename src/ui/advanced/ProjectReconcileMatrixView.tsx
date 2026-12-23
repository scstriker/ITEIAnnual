import React, { useId, useMemo, useState } from 'react';
import { IconArrowRight, IconGitMerge, IconSearch } from '@tabler/icons-react';
import {
  ITEI_CATEGORIES,
  ITEI_CATEGORY_MAP,
  type ArbitrationItem,
  type CanonicalAnnualLedger,
  type EntityPartitionState,
  type ITEICategoryId,
  type ProperNameMergeCandidate,
} from '../../core/contract';
import { stripExactMergeTitlePrefix } from '../../core/entityPartition';
import { formatCentiDays, toCentiDays } from '../../core/workdays';

export interface ManualMergeRequest {
  entityIds: string[];
  targetCanonicalName: string;
  targetShortCode?: string;
  targetCategoryId: ITEICategoryId;
}

export interface ProjectReconcileMatrixViewProps {
  ledger: CanonicalAnnualLedger;
  partitionState: EntityPartitionState;
  // 旧可选 props 保持签名兼容，但 2026 B3 界面不再渲染推荐/仲裁/拆散/改名/改类入口
  mergeCandidates?: ProperNameMergeCandidate[];
  arbitrations?: ArbitrationItem[];
  onAdoptCandidate?: (candidateId: string) => void;
  onRejectCandidate?: (candidateId: string) => void;
  onUnapplyCandidate?: (candidateId: string) => void;
  onAdoptAllCandidates?: () => void;
  onSelectArbitrationOption?: (arbitrationId: string, optionId: string) => void;
  onMergeEntities: (request: ManualMergeRequest) => boolean | void;
  onUnmergeEntity?: (entityId: string) => void;
  onRenameEntity?: (entityId: string, canonicalName: string, shortCode?: string) => void;
  onChangeEntityCategory?: (entityId: string, categoryId: ITEICategoryId) => void;
  onProceedToWord: () => void;
  isBusy?: boolean;
  errorMessage?: string | null;
}

function getEntitySourceText(
  spanIds: string[],
  ledger: CanonicalAnnualLedger,
): { months: number[]; text: string; cellRefs: string[] } {
  const spanMap = ledger.sourceSpanIndex?.spansById ?? {};
  const months: number[] = [];
  const cellRefs: string[] = [];
  const parts: string[] = [];
  for (const sid of spanIds) {
    const rec = spanMap[sid];
    if (rec) {
      if (rec.confirmedMonth > 0 && !months.includes(rec.confirmedMonth)) {
        months.push(rec.confirmedMonth);
      }
      if (!cellRefs.includes(rec.cellRef)) {
        cellRefs.push(rec.cellRef);
      }
      parts.push((rec.cleanedText || rec.rawText || '').trim());
    }
  }
  months.sort((a, b) => a - b);
  return {
    months,
    cellRefs,
    text: parts.filter(Boolean).join('；'),
  };
}

function formatMergedPreviewLine(
  memberTexts: string[],
  mergeTitle: string,
): string {
  const trimmedTitle = mergeTitle.trim();
  const bodies = memberTexts
    .map((raw) => {
      const stripped = stripExactMergeTitlePrefix(raw.trim(), trimmedTitle);
      return stripped.replace(/[;；。.]+$/g, '').trim();
    })
    .filter(Boolean);
  if (bodies.length === 0) return '';
  const joined = `${bodies.join('；')}。`;
  return trimmedTitle ? `【${trimmedTitle}】${joined}` : joined;
}

export function ProjectReconcileMatrixView(props: ProjectReconcileMatrixViewProps): JSX.Element {
  const {
    ledger,
    partitionState,
    onMergeEntities,
    onProceedToWord,
    isBusy = false,
    errorMessage,
  } = props;

  const searchInputId = useId();
  const mergeTitleInputId = useId();

  const [searchQuery, setSearchQuery] = useState('');
  const [selectedEntityIds, setSelectedEntityIds] = useState<string[]>([]);
  // T13: 合并标题选填，初始为空；勾选/取消勾选绝不自动填充或覆盖
  const [mergeTitle, setMergeTitle] = useState('');
  const [localError, setLocalError] = useState<string | null>(null);

  const entityRows = useMemo(() => {
    const spanMap = ledger.sourceSpanIndex?.spansById ?? {};
    return partitionState.orderedEntityIds
      .map((eid) => partitionState.entitiesById[eid])
      .filter((ent): ent is NonNullable<typeof ent> => Boolean(ent))
      .map((ent) => {
        const isMerged = ent.origin === 'manual_merge' || ent.memberSpanIds.length > 1;
        const memberTexts = ent.memberSpanIds
          .map((sid) => {
            const rec = spanMap[sid];
            return rec ? (rec.cleanedText || rec.rawText || '').trim() : '';
          })
          .filter(Boolean);
        const info = getEntitySourceText(ent.memberSpanIds, ledger);
        const displayText = isMerged
          ? formatMergedPreviewLine(memberTexts, ent.mergeTitle ?? '')
          : (memberTexts[0] || ent.canonicalName || '');
        const catDef = ITEI_CATEGORY_MAP[ent.categoryId];
        return {
          entity: ent,
          isMerged,
          months: info.months,
          cellRefs: info.cellRefs,
          memberTexts,
          displayText,
          categoryName: catDef?.name ?? `栏目${ent.categoryId}`,
        };
      });
  }, [ledger, partitionState]);

  const filteredRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return entityRows;
    return entityRows.filter((row) => {
      if (row.displayText.toLowerCase().includes(q)) return true;
      if (row.categoryName.toLowerCase().includes(q)) return true;
      if (row.months.some((m) => `${m}月`.includes(q))) return true;
      return row.memberTexts.some((t) => t.toLowerCase().includes(q));
    });
  }, [entityRows, searchQuery]);

  const selectedRows = useMemo(() => {
    const selectedSet = new Set(selectedEntityIds);
    // T14: 按原始顺序排列（orderedEntityIds 已按 month, rowNumber, itemIndex 排序）
    return entityRows.filter((row) => selectedSet.has(row.entity.entityId) && !row.isMerged);
  }, [entityRows, selectedEntityIds]);

  const involvedCategoryIds = useMemo<ITEICategoryId[]>(() => {
    const ids = new Set<ITEICategoryId>();
    for (const row of selectedRows) {
      ids.add(row.entity.categoryId);
    }
    return Array.from(ids).sort((a, b) => a - b);
  }, [selectedRows]);

  const mergedPreviewText = useMemo(() => {
    if (selectedRows.length < 2) return '';
    return formatMergedPreviewLine(
      selectedRows.flatMap((r) => r.memberTexts),
      mergeTitle,
    );
  }, [mergeTitle, selectedRows]);

  const handleToggleSelect = (entityId: string): void => {
    if (isBusy) return;
    setSelectedEntityIds((prev) =>
      prev.includes(entityId) ? prev.filter((id) => id !== entityId) : [...prev, entityId],
    );
  };

  const handleExecuteMerge = (targetCategoryId: ITEICategoryId): void => {
    if (isBusy || selectedRows.length < 2) return;
    setLocalError(null);
    const ok = onMergeEntities({
      entityIds: selectedRows.map((r) => r.entity.entityId),
      targetCanonicalName: mergeTitle.trim(),
      targetCategoryId,
    });
    if (ok !== false) {
      setSelectedEntityIds([]);
      setMergeTitle('');
    }
  };

  const activeError = localError || errorMessage;

  return (
    <div className="itei-adv-matrix-view">
      <section className="itei-adv-panel" aria-label="手动合并原始工作条目">
        <div className="itei-adv-panel-header">
          <div className="itei-adv-panel-title-wrap">
            <h2 className="itei-adv-panel-title">整理工作（可选）</h2>
            <span className="itei-adv-count-pill">
              共 {entityRows.length} 条记录 · 原始栏目合计 {formatCentiDays(ledger.totalAnnualCentiDays ?? toCentiDays(ledger.totalAnnualDays))} 天
            </span>
          </div>
          <div className="itei-adv-panel-header-actions">
            <button
              type="button"
              className="itei-adv-btn itei-adv-btn-sm itei-adv-btn-primary"
              disabled={isBusy}
              onClick={onProceedToWord}
            >
              <span>下一步：预览并下载 Word</span>
              <IconArrowRight size={14} stroke={2} aria-hidden="true" />
            </button>
          </div>
        </div>

        <p className="itei-adv-muted-note">
          默认按原始顺序独立保留全部条目，可跳过此步直接预览下载。如需将多条记录合为一段，请勾选两条及以上未合并的原始工作（标题选填，跨栏合并不会移动工时）。
        </p>

        {activeError ? (
          <div className="itei-adv-inline-error" role="alert">
            {activeError}
          </div>
        ) : null}

        <div className="itei-adv-toolbar-row">
          <label htmlFor={searchInputId} className="itei-adv-inline-label">
            <IconSearch size={14} stroke={2} aria-hidden="true" />
            <span>搜索原文</span>
          </label>
          <input
            id={searchInputId}
            type="search"
            className="itei-signature-input"
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            placeholder="输入关键词、月份或栏目名"
          />
          {searchQuery ? (
            <button
              type="button"
              className="itei-adv-btn itei-adv-btn-sm"
              onClick={() => setSearchQuery('')}
            >
              清除筛选
            </button>
          ) : null}
        </div>

        <div className="itei-adv-merge-bar" role="region" aria-label="合并操作栏">
          <div className="itei-adv-merge-bar-info">
            <IconGitMerge size={15} stroke={2} aria-hidden="true" />
            <span>
              已勾选 {selectedRows.length} 条原始工作
              {selectedRows.length < 2 ? '（再勾选至少 1 条即可合并）' : ''}
            </span>
          </div>

          <div className="itei-adv-merge-bar-controls">
            <label htmlFor={mergeTitleInputId} className="itei-adv-inline-label">
              合并标题（选填）
            </label>
            <input
              id={mergeTitleInputId}
              type="text"
              className="itei-signature-input"
              value={mergeTitle}
              disabled={isBusy}
              onChange={(e) => setMergeTitle(e.target.value)}
              placeholder="留空则不加【】标题"
            />

            {selectedRows.length >= 2 && involvedCategoryIds.length === 1 ? (
              <button
                type="button"
                className="itei-adv-btn itei-adv-btn-sm itei-adv-btn-primary"
                disabled={isBusy}
                onClick={() => handleExecuteMerge(involvedCategoryIds[0])}
              >
                合并
              </button>
            ) : null}

            {selectedRows.length >= 2 && involvedCategoryIds.length >= 2
              ? involvedCategoryIds.map((catId) => {
                  const catName = ITEI_CATEGORY_MAP[catId]?.name ?? `栏目${catId}`;
                  return (
                    <button
                      key={catId}
                      type="button"
                      className="itei-adv-btn itei-adv-btn-sm itei-adv-btn-primary"
                      disabled={isBusy}
                      onClick={() => handleExecuteMerge(catId)}
                    >
                      {`合并到${catName}`}
                    </button>
                  );
                })
              : null}

            {selectedRows.length > 0 ? (
              <button
                type="button"
                className="itei-adv-btn itei-adv-btn-sm"
                disabled={isBusy}
                onClick={() => setSelectedEntityIds([])}
              >
                清空勾选
              </button>
            ) : null}
          </div>

          {mergedPreviewText ? (
            <p className="itei-adv-muted-note" aria-label="合并结果预览">
              合并预览：{mergedPreviewText}
            </p>
          ) : null}
        </div>

        <div className="itei-adv-table-wrap">
          <table className="itei-adv-table" aria-label="原始工作条目清单">
            <thead>
              <tr>
                <th>选择</th>
                <th>月份与出处</th>
                <th>所属栏目</th>
                <th>工作内容</th>
              </tr>
            </thead>
            <tbody>
              {filteredRows.length === 0 ? (
                <tr>
                  <td colSpan={4} className="itei-adv-empty-cell">
                    未找到匹配的原始工作记录。
                  </td>
                </tr>
              ) : (
                filteredRows.map((row) => {
                  const isChecked = selectedEntityIds.includes(row.entity.entityId);
                  return (
                    <tr key={row.entity.entityId}>
                      <td>
                        {row.isMerged ? (
                          <span className="itei-adv-count-pill">已合并</span>
                        ) : (
                          <input
                            type="checkbox"
                            checked={isChecked}
                            disabled={isBusy}
                            aria-label={`勾选第${row.months.join('、')}月${row.cellRefs.join('、')}：${row.displayText.slice(0, 20)}`}
                            onChange={() => handleToggleSelect(row.entity.entityId)}
                          />
                        )}
                      </td>
                      <td>
                        {row.months.map((m) => `${m}月`).join('、')} {row.cellRefs.join('、')}
                      </td>
                      <td>{row.categoryName}</td>
                      <td>{row.displayText}</td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>

        <div className="itei-adv-panel-footer">
          <span className="itei-adv-muted-note">
            八栏原始工时（来自 C3:C10，不随跨栏合并变化）：
            {ITEI_CATEGORIES.map((c) => `${c.name} ${formatCentiDays(ledger.categories[c.id].reconciledCentiDays ?? toCentiDays(ledger.categories[c.id].reconciledDays))}天`).join(' · ')}
          </span>
        </div>
      </section>
    </div>
  );
}
