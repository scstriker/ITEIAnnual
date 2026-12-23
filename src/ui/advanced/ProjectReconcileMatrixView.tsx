import React, { useId, useMemo, useState } from 'react';
import { IconArrowRight } from '@tabler/icons-react';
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
import { ConfirmActionModal } from '../ConfirmActionModal';

type OrganizeConfirmDialogState =
  | {
      kind: 'merge';
      targetCategoryId: ITEICategoryId;
      isCrossCategory: boolean;
    }
  | {
      kind: 'clear_selection';
    }
  | {
      kind: 'split';
      entityId: string;
      memberCount: number;
      hasTitle: boolean;
      displayText: string;
    }
  | {
      kind: 'proceed_word';
    };

export interface ManualMergeRequest {
  entityIds: string[];
  targetCanonicalName: string;
  targetShortCode?: string;
  targetCategoryId: ITEICategoryId;
}

export interface ProjectReconcileMatrixViewProps {
  ledger: CanonicalAnnualLedger;
  partitionState: EntityPartitionState;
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

function getEntityMonths(
  spanIds: string[],
  ledger: CanonicalAnnualLedger,
): number[] {
  const spanMap = ledger.sourceSpanIndex?.spansById ?? {};
  const months: number[] = [];
  for (const sid of spanIds) {
    const rec = spanMap[sid];
    if (rec && rec.confirmedMonth > 0 && !months.includes(rec.confirmedMonth)) {
      months.push(rec.confirmedMonth);
    }
  }
  months.sort((a, b) => a - b);
  return months;
}

function formatMergedPreviewBody(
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
  return `${bodies.join('；')}。`;
}

function formatMergedPreviewLine(
  memberTexts: string[],
  mergeTitle: string,
): string {
  const trimmedTitle = mergeTitle.trim();
  const joined = formatMergedPreviewBody(memberTexts, trimmedTitle);
  if (!joined) return '';
  return trimmedTitle ? `【${trimmedTitle}】${joined}` : joined;
}

function buildEmployeeWorkSummarySentence(params: {
  employeeName: string;
  totalDaysFormatted: string;
  activeCategoryNamesByHours: string[];
  rawItemCount: number;
}): string {
  const { employeeName, totalDaysFormatted, activeCategoryNamesByHours, rawItemCount } = params;
  const subject = employeeName.trim() || '本年度';
  if (activeCategoryNamesByHours.length === 0) {
    return `${subject}全年共登记 ${rawItemCount} 项工作内容，累计 ${totalDaysFormatted} 天。`;
  }
  const topNames = activeCategoryNamesByHours.slice(0, 2).join('、');
  const scopeText =
    activeCategoryNamesByHours.length > 2
      ? `${topNames}等 ${activeCategoryNamesByHours.length} 类工作`
      : `${topNames}工作`;
  return `${subject}全年共工作 ${totalDaysFormatted} 天，开展${scopeText}，合计 ${rawItemCount} 项记录。`;
}

export function ProjectReconcileMatrixView(props: ProjectReconcileMatrixViewProps): JSX.Element {
  const {
    ledger,
    partitionState,
    onMergeEntities,
    onUnmergeEntity,
    onProceedToWord,
    isBusy = false,
    errorMessage,
  } = props;

  const mergeTitleInputId = useId();

  const [selectedEntityIds, setSelectedEntityIds] = useState<string[]>([]);
  // T13: 合并后标题选填，初始为空；勾选/取消勾选绝不自动填充或覆盖
  const [mergeTitle, setMergeTitle] = useState('');
  const [localError, setLocalError] = useState<string | null>(null);
  const [confirmDialog, setConfirmDialog] = useState<OrganizeConfirmDialogState | null>(null);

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
        const months = getEntityMonths(ent.memberSpanIds, ledger);
        const resolvedMergeTitle = isMerged ? (ent.mergeTitle ?? '').trim() : '';
        const mergedBody = isMerged ? formatMergedPreviewBody(memberTexts, resolvedMergeTitle) : '';
        const displayText = isMerged
          ? formatMergedPreviewLine(memberTexts, resolvedMergeTitle)
          : (memberTexts[0] || ent.canonicalName || '');
        const catDef = ITEI_CATEGORY_MAP[ent.categoryId];
        return {
          entity: ent,
          isMerged,
          mergedTitle: resolvedMergeTitle,
          mergedBody,
          months,
          memberTexts,
          displayText,
          categoryName: catDef?.name ?? `栏目${ent.categoryId}`,
        };
      });
  }, [ledger, partitionState]);

  const rawItemCount = useMemo(
    () => entityRows.reduce((acc, r) => acc + r.entity.memberSpanIds.length, 0),
    [entityRows],
  );

  const categoryHourEntries = useMemo(() => {
    return ITEI_CATEGORIES.map((c) => {
      const centi =
        ledger.categories[c.id].reconciledCentiDays ??
        toCentiDays(ledger.categories[c.id].reconciledDays);
      return {
        id: c.id,
        name: c.name,
        centi,
        daysStr: formatCentiDays(centi),
      };
    });
  }, [ledger]);

  const activeCategoryNamesByHours = useMemo(() => {
    return [...categoryHourEntries]
      .filter((c) => c.centi > 0)
      .sort((a, b) => b.centi - a.centi || a.id - b.id)
      .map((c) => c.name);
  }, [categoryHourEntries]);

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

  const handleRowClick = (
    event: React.MouseEvent<HTMLTableRowElement>,
    entityId: string,
    isMerged: boolean,
  ): void => {
    if (isBusy || isMerged) return;
    const target = event.target as HTMLElement | null;
    if (target?.closest('input, button, a, label')) return;
    handleToggleSelect(entityId);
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

  const handleSplitMergedRow = (entityId: string): void => {
    if (isBusy || !onUnmergeEntity) return;
    setLocalError(null);
    onUnmergeEntity(entityId);
  };

  const totalDaysFormatted = formatCentiDays(
    ledger.totalAnnualCentiDays ?? toCentiDays(ledger.totalAnnualDays),
  );
  const mergedGroupCount = useMemo(
    () => entityRows.filter((r) => r.isMerged).length,
    [entityRows],
  );
  const summarySentence = buildEmployeeWorkSummarySentence({
    employeeName: ledger.meta.employeeName ?? '',
    totalDaysFormatted,
    activeCategoryNamesByHours,
    rawItemCount,
  });
  const activeError = localError || errorMessage;
  const mergeBarStateClass =
    selectedRows.length >= 2
      ? 'is-ready'
      : selectedRows.length === 1
        ? 'is-selecting'
        : '';

  return (
    <div className="itei-organize-viewport">
      <div className="itei-organize-root">
        <section className="itei-organize-panel" aria-label="手动合并原始工作条目">
          <div className="itei-organize-fixed-top">
            <div className="itei-organize-hours-bar" aria-label="八栏原始工时汇总">
              <span className="itei-organize-hours-title">各栏原始工时</span>
              <div className="itei-organize-hours-grid">
                {categoryHourEntries.map((item) => (
                  <span
                    key={item.id}
                    className={`itei-organize-hour-item ${item.centi === 0 ? 'is-zero' : ''}`}
                  >
                    <span className="itei-organize-hour-name">{item.name}</span>
                    <span className="itei-organize-hour-val">{item.daysStr}天</span>
                  </span>
                ))}
              </div>
            </div>

            <div className="itei-organize-toolbar">
              <div className="itei-organize-title-block">
                <h2 className="itei-organize-title">整理工作</h2>
                <p className="itei-organize-summary-sentence">{summarySentence}</p>
                <p className="itei-organize-page-intro">
                  本页面汇总了从各月月报中提取的全部工作记录。对于跨月份持续开展的同一项目或同类工作，您可勾选相关记录后点击“合并”，在年度考核表中将其整合为同一段落。合并操作仅对文字内容进行整合，各栏目原有的统计天数保持不变；如需调整，点击“一键拆分”即可恢复原始记录。若无需合并，可直接点击右侧“生成年度总结”。
                </p>
              </div>

              <div className="itei-organize-header-actions">
                <button
                  type="button"
                  className="itei-entry-btn is-quick itei-organize-proceed-btn"
                  disabled={isBusy}
                  onClick={() => setConfirmDialog({ kind: 'proceed_word' })}
                >
                  <span>生成年度总结</span>
                  <IconArrowRight size={16} stroke={2} aria-hidden="true" />
                </button>
              </div>
            </div>

            {activeError ? (
              <div className="itei-organize-error-wrap">
                <div className="itei-q-banner itei-q-banner-danger" role="alert">
                  <span>{activeError}</span>
                </div>
              </div>
            ) : null}

            <div
              className={`itei-organize-merge-bar ${mergeBarStateClass}`}
              role="region"
              aria-label="合并操作栏"
            >
              <div className="itei-organize-merge-main">
                <div className="itei-organize-merge-status">
                  <span className="itei-organize-merge-count">
                    已勾选 <strong>{selectedRows.length}</strong> 条原始工作
                  </span>
                  {selectedRows.length === 1 ? (
                    <span className="itei-organize-merge-sub">再勾选至少 1 条即可合并</span>
                  ) : selectedRows.length >= 2 && involvedCategoryIds.length >= 2 ? (
                    <span className="itei-organize-merge-sub">跨栏条目，请选择归属栏目</span>
                  ) : null}
                </div>

                <div className="itei-organize-merge-controls">
                  <div className="itei-organize-title-field">
                    <label htmlFor={mergeTitleInputId} className="itei-organize-field-label">
                      合并后标题
                    </label>
                    <input
                      id={mergeTitleInputId}
                      type="text"
                      className="itei-organize-title-input"
                      value={mergeTitle}
                      disabled={isBusy}
                      onChange={(e) => setMergeTitle(e.target.value)}
                      placeholder="选填"
                    />
                  </div>

                  <div className="itei-organize-merge-btns">
                    {selectedRows.length >= 2 && involvedCategoryIds.length === 1 ? (
                      <button
                        type="button"
                        className="itei-q-btn itei-q-btn-sm itei-q-btn-primary itei-organize-merge-submit"
                        disabled={isBusy}
                        onClick={() =>
                          setConfirmDialog({
                            kind: 'merge',
                            targetCategoryId: involvedCategoryIds[0],
                            isCrossCategory: false,
                          })
                        }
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
                              className="itei-q-btn itei-q-btn-sm itei-q-btn-primary itei-organize-merge-submit"
                              disabled={isBusy}
                              onClick={() =>
                                setConfirmDialog({
                                  kind: 'merge',
                                  targetCategoryId: catId,
                                  isCrossCategory: true,
                                })
                              }
                            >
                              {`合并到${catName}`}
                            </button>
                          );
                        })
                      : null}

                    {selectedRows.length > 0 ? (
                      <button
                        type="button"
                        className="itei-q-btn itei-q-btn-sm"
                        disabled={isBusy}
                        onClick={() => setConfirmDialog({ kind: 'clear_selection' })}
                      >
                        清空勾选
                      </button>
                    ) : null}
                  </div>
                </div>
              </div>

              {mergedPreviewText ? (
                <div className="itei-organize-preview-box" aria-label="合并结果预览">
                  <span className="itei-organize-preview-label">合并后段落：</span>
                  <p className="itei-organize-preview-text">{mergedPreviewText}</p>
                </div>
              ) : null}
            </div>
          </div>

          <div className="itei-organize-table-wrap">
            <table className="itei-organize-table" aria-label="原始工作条目清单">
              <thead>
                <tr>
                  <th className="col-check">选择</th>
                  <th className="col-source">月份</th>
                  <th className="col-category">所属栏目</th>
                  <th className="col-content">工作内容</th>
                </tr>
              </thead>
              <tbody>
                {entityRows.length === 0 ? (
                  <tr>
                    <td colSpan={4} className="itei-organize-empty-cell">
                      暂无原始工作记录。
                    </td>
                  </tr>
                ) : (
                  entityRows.map((row) => {
                    const isChecked = selectedEntityIds.includes(row.entity.entityId);
                    const rowClass = row.isMerged
                      ? 'is-merged'
                      : isChecked
                        ? 'is-selected'
                        : 'is-selectable';
                    return (
                      <tr
                        key={row.entity.entityId}
                        className={rowClass}
                        onClick={(ev) => handleRowClick(ev, row.entity.entityId, row.isMerged)}
                      >
                        <td className="col-check">
                          {row.isMerged ? (
                            <button
                              type="button"
                              className="itei-organize-split-btn"
                              disabled={isBusy || !onUnmergeEntity}
                              onClick={() =>
                                setConfirmDialog({
                                  kind: 'split',
                                  entityId: row.entity.entityId,
                                  memberCount: row.entity.memberSpanIds.length,
                                  hasTitle: Boolean(row.mergedTitle),
                                  displayText: row.displayText,
                                })
                              }
                            >
                              一键拆分
                            </button>
                          ) : (
                            <input
                              type="checkbox"
                              className="itei-organize-checkbox"
                              checked={isChecked}
                              disabled={isBusy}
                              aria-label={`勾选第${row.months.join('、')}月：${row.displayText.slice(0, 20)}`}
                              onChange={() => handleToggleSelect(row.entity.entityId)}
                            />
                          )}
                        </td>
                        <td className="col-source">
                          <span className="itei-organize-months">
                            {row.months.map((m) => `${m}月`).join('、')}
                          </span>
                        </td>
                        <td className="col-category">
                          <span className="itei-organize-cat-text">{row.categoryName}</span>
                        </td>
                        <td className="col-content">
                          {row.isMerged ? (
                            <div className="itei-organize-content-merged">
                              {row.mergedTitle ? (
                                <strong className="itei-organize-merged-heading">
                                  【{row.mergedTitle}】
                                </strong>
                              ) : null}
                              <span>{row.mergedBody || row.displayText}</span>
                            </div>
                          ) : (
                            <span className="itei-organize-content-text">{row.displayText}</span>
                          )}
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>
        </section>
      </div>

      {confirmDialog?.kind === 'merge' ? (
        <ConfirmActionModal
          isOpen={true}
          title={
            confirmDialog.isCrossCategory
              ? `确认合并并归入「${ITEI_CATEGORY_MAP[confirmDialog.targetCategoryId]?.name ?? `栏目${confirmDialog.targetCategoryId}`}」`
              : '确认合并工作内容'
          }
          tone="primary"
          paragraphs={
            confirmDialog.isCrossCategory
              ? [
                  `您勾选的 ${selectedRows.length} 条工作来自不同栏目，合并后这段文字将统一归到「${ITEI_CATEGORY_MAP[confirmDialog.targetCategoryId]?.name ?? `栏目${confirmDialog.targetCategoryId}`}」下面，但原来各个栏目的工作天数保持不变。`,
                  '确定归到这一栏吗？',
                ]
              : [
                  `您勾选了 ${selectedRows.length} 条工作（合并后标题：${mergeTitle.trim() ? `【${mergeTitle.trim()}】` : '未填标题'}），各栏的工作天数不会改变。`,
                  '确定合并为下面这段话吗？',
                ]
          }
          highlightBox={
            mergedPreviewText
              ? {
                  label: '合并后在总结里将显示为',
                  lines: [mergedPreviewText],
                }
              : null
          }
          confirmLabel={confirmDialog.isCrossCategory ? '确定归入该栏' : '确定合并'}
          cancelLabel={confirmDialog.isCrossCategory ? '重新选' : '再改一下'}
          isBusy={isBusy}
          onConfirm={() => {
            const targetCat = confirmDialog.targetCategoryId;
            setConfirmDialog(null);
            handleExecuteMerge(targetCat);
          }}
          onCancel={() => setConfirmDialog(null)}
        />
      ) : null}

      {confirmDialog?.kind === 'clear_selection' ? (
        <ConfirmActionModal
          isOpen={true}
          title="确认取消勾选"
          tone="primary"
          paragraphs={[`要把刚才勾选好的 ${selectedRows.length} 条工作全部取消勾选吗？`]}
          confirmLabel="确定取消勾选"
          cancelLabel="保留勾选"
          isBusy={isBusy}
          onConfirm={() => {
            setConfirmDialog(null);
            setSelectedEntityIds([]);
          }}
          onCancel={() => setConfirmDialog(null)}
        />
      ) : null}

      {confirmDialog?.kind === 'split' ? (
        <ConfirmActionModal
          isOpen={true}
          title="确认拆开已合并的工作"
          tone="primary"
          paragraphs={
            confirmDialog.hasTitle
              ? [
                  `要把下面这段已合并的工作重新拆回原来的 ${confirmDialog.memberCount} 条独立月报记录吗？`,
                  '拆开后刚才填写的合并后标题也会一并清除。',
                ]
              : [
                  `要把下面这段已合并的工作重新拆回原来的 ${confirmDialog.memberCount} 条独立月报记录吗？`,
                ]
          }
          highlightBox={{
            label: '即将拆开的合并内容',
            lines: [confirmDialog.displayText],
          }}
          confirmLabel="确定拆开"
          cancelLabel="不拆了"
          isBusy={isBusy}
          onConfirm={() => {
            const targetId = confirmDialog.entityId;
            setConfirmDialog(null);
            handleSplitMergedRow(targetId);
          }}
          onCancel={() => setConfirmDialog(null)}
        />
      ) : null}

      {confirmDialog?.kind === 'proceed_word' ? (
        <ConfirmActionModal
          isOpen={true}
          title={selectedRows.length > 0 ? '还有勾选的工作未点“合并”' : '确认生成年度总结'}
          tone="primary"
          paragraphs={
            selectedRows.length > 0
              ? [
                  `提醒：您底下还勾选着 ${selectedRows.length} 条工作没有点“合并”按钮，现在直接生成总结的话，这几条不会合并在一起。`,
                  '另外，进入总结预览页后不能再返回本页修改。确定不合并这几条、直接生成总结吗？',
                ]
              : [
                  `您目前已合并 ${mergedGroupCount} 组工作（共整理为 ${entityRows.length} 条记录，全年合计 ${totalDaysFormatted} 天）。`,
                  '进入总结预览页后将不能再返回本页调整合并，确定现在生成年度总结吗？',
                ]
          }
          highlightBox={
            selectedRows.length > 0
              ? {
                  tone: 'warning',
                  label: '当前已勾选但尚未合并的工作',
                  lines: selectedRows.map(
                    (r) => `${r.months.map((m) => `${m}月`).join('、')}：${r.displayText}`,
                  ),
                }
              : null
          }
          confirmLabel="确定生成总结"
          cancelLabel="留在本页继续整理"
          isBusy={isBusy}
          onConfirm={() => {
            setConfirmDialog(null);
            onProceedToWord();
          }}
          onCancel={() => setConfirmDialog(null)}
        />
      ) : null}
    </div>
  );
}
