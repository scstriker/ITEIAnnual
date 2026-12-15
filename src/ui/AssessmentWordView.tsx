import React, { useEffect, useMemo, useRef, useState } from 'react';
import { IconCheck, IconX } from '@tabler/icons-react';
import {
  ITEI_CATEGORIES,
  ITEI_CATEGORY_MAP,
  resolveActiveSegmentText,
  type CanonicalAnnualLedger,
  type RevisionSegment,
} from '../core/contract';
import { formatDaysValue, getSegmentModeLabel } from './labels';

export type EditableDocField =
  | 'goalsOverview'
  | 'reportOverviewIntro'
  | 'reportOverviewPillars'
  | 'flagshipSupportAchievements'
  | 'flagshipTechAchievements'
  | 'selfEvaluation'
  | 'effortDirections'
  | 'suggestions';

export interface AssessmentWordViewProps {
  ledger: CanonicalAnnualLedger;
  inspectorOpen: boolean;
  onUpdateSegment: (
    segmentId: string,
    patch: Partial<Pick<RevisionSegment, 'mode' | 'customText'>>,
  ) => void;
  onUpdateDocField: (field: EditableDocField, value: string) => void;
}

function ensureFlagshipPrefix(text: string, prefix: '（1）支撑类：' | '（2）技术类：'): string {
  const trimmed = (text ?? '').trim();
  if (!trimmed) return prefix;
  if (trimmed.replace(/^\((\d)\)/, '（$1）').startsWith(prefix.slice(0, 5))) {
    return trimmed;
  }
  return `${prefix}${trimmed}`;
}

function splitParagraphLines(raw: string | undefined | null): string[] {
  if (!raw) return [];
  return raw
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter((line) => line.length > 0);
}

function normalizeDisplayPrefixAndBody(seg: RevisionSegment): {
  prefixText: string;
  prefixBold: boolean;
  bodyText: string;
} {
  const rawPrefix = (seg.titlePrefix ?? '').trim();
  const isWrappedBold = /^\*\*(.+)\*\*$/s.test(rawPrefix);
  const prefixText = isWrappedBold ? rawPrefix.slice(2, -2).trim() : rawPrefix;
  const prefixBold = isWrappedBold || prefixText.startsWith('[') || prefixText.startsWith('【');

  let bodyText = resolveActiveSegmentText(seg);
  if (rawPrefix.length > 0 && bodyText.startsWith(rawPrefix)) {
    bodyText = bodyText.slice(rawPrefix.length).trim();
  } else if (prefixText.length > 0 && bodyText.startsWith(prefixText)) {
    bodyText = bodyText.slice(prefixText.length).trim();
  }
  return { prefixText, prefixBold, bodyText };
}

export function AssessmentWordView(props: AssessmentWordViewProps): JSX.Element {
  const { ledger, inspectorOpen, onUpdateSegment, onUpdateDocField } = props;
  const { document: doc } = ledger;

  const allSegments = useMemo(() => {
    const list: RevisionSegment[] = [];
    for (const cat of ITEI_CATEGORIES) {
      for (const seg of doc.categorySegments[cat.id] ?? []) {
        list.push(seg);
      }
    }
    return list;
  }, [doc.categorySegments]);

  const [focusedSegmentId, setFocusedSegmentId] = useState<string | null>(
    allSegments[0]?.segmentId ?? null,
  );
  const [inspectorTab, setInspectorTab] = useState<'detail' | 'toc'>('detail');
  const [editingField, setEditingField] = useState<EditableDocField | null>(null);
  const [fieldDraft, setFieldDraft] = useState<string>('');

  const segRefs = useRef<Record<string, HTMLDivElement | null>>({});

  const activeSegment = useMemo(
    () => allSegments.find((s) => s.segmentId === focusedSegmentId) ?? allSegments[0] ?? null,
    [allSegments, focusedSegmentId],
  );

  // Build object URLs for embedded attachments so preview matches DOCX
  const attachments = ledger.meta.attachments ?? [];
  const attachmentUrls = useMemo(() => {
    if (typeof URL === 'undefined' || typeof URL.createObjectURL !== 'function') {
      return attachments.map(() => '');
    }
    return attachments.map((att) =>
      URL.createObjectURL(new Blob([new Uint8Array(att.data)], { type: att.mimeType })),
    );
  }, [attachments]);

  useEffect(() => {
    return () => {
      if (typeof URL !== 'undefined' && typeof URL.revokeObjectURL === 'function') {
        attachmentUrls.forEach((u) => {
          if (u) URL.revokeObjectURL(u);
        });
      }
    };
  }, [attachmentUrls]);

  const beginEditField = (field: EditableDocField, currentValue: string): void => {
    setEditingField(field);
    setFieldDraft(currentValue);
  };

  const commitEditField = (): void => {
    if (editingField) {
      onUpdateDocField(editingField, fieldDraft);
      setEditingField(null);
    }
  };

  const cancelEditField = (): void => {
    setEditingField(null);
  };

  const renderEditableBlock = (
    field: EditableDocField,
    rawValue: string,
    label: string,
    displayTransform?: (val: string) => string,
  ): JSX.Element => {
    if (editingField === field) {
      return (
        <div className="itei-word-inline-editor">
          <label className="itei-label" htmlFor={`edit-${field}`}>
            编辑：{label}（保存后同步更新 Word、Excel、PPT）
          </label>
          <textarea
            id={`edit-${field}`}
            className="itei-textarea"
            value={fieldDraft}
            onChange={(e) => setFieldDraft(e.target.value)}
          />
          <div className="itei-btn-row">
            <button
              type="button"
              className="itei-btn-primary itei-btn-xs"
              onClick={commitEditField}
            >
              <IconCheck size={13} stroke={2} aria-hidden="true" />
              <span>完成</span>
            </button>
            <button
              type="button"
              className="itei-btn itei-btn-xs"
              onClick={cancelEditField}
            >
              <IconX size={13} stroke={2} aria-hidden="true" />
              <span>取消</span>
            </button>
          </div>
        </div>
      );
    }

    const shown = displayTransform ? displayTransform(rawValue) : rawValue;
    const lines = splitParagraphLines(shown);

    return (
      <div
        className="itei-word-editable"
        role="button"
        tabIndex={0}
        title={`点击编辑「${label}」`}
        onClick={() => beginEditField(field, rawValue)}
        onKeyDown={(e) => {
          if (e.key === 'Enter' || e.key === ' ') {
            e.preventDefault();
            beginEditField(field, rawValue);
          }
        }}
      >
        {lines.length > 0 ? (
          lines.map((line, i) => (
            <p key={`${field}-${i}`} className="itei-word-para">
              {line}
            </p>
          ))
        ) : (
          <p className="itei-word-para">{shown || '点击补充内容'}</p>
        )}
      </div>
    );
  };

  const renderAttachmentsBlock = (): JSX.Element | null => {
    if (attachments.length === 0) return null;
    return (
      <div>
        {attachments.map((att, idx) => (
          <figure key={`${att.filename}-${idx}`} className="itei-word-attach">
            {attachmentUrls[idx] ? (
              <img
                src={attachmentUrls[idx]}
                alt={att.caption || att.filename}
                className="itei-word-attach-img"
              />
            ) : null}
            {att.caption ? (
              <figcaption className="itei-word-attach-cap">{att.caption}</figcaption>
            ) : null}
          </figure>
        ))}
      </div>
    );
  };

  const handleJumpToSegment = (segmentId: string): void => {
    setFocusedSegmentId(segmentId);
    setInspectorTab('detail');
    const el = segRefs.current[segmentId];
    if (el && typeof el.scrollIntoView === 'function') {
      el.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }
  };

  const cat6Days = Number(ledger.categories[6]?.reconciledDays ?? 0);
  const attachAfterCat6 = attachments.length > 0 && cat6Days > 0;

  return (
    <div
      className={`itei-word-workspace ${inspectorOpen ? '' : 'is-inspector-closed'}`.trim()}
    >
      <div className="itei-paper-desk">
        {/* 第 1 页：严格对齐 Word 封面页 */}
        <article className="itei-a4-page itei-a4-cover" aria-label="仪综所年度考核表封面">
          <p className="itei-a4-cover-org">仪综所{doc.coverYear}年度</p>
          <h2 className="itei-a4-cover-title">考核表</h2>
          <div className="itei-a4-cover-meta">
            <div className="itei-a4-cover-row">
              <span className="itei-a4-cover-label">姓名</span>
              <span className="itei-a4-cover-colon">：</span>
              <span className="itei-a4-cover-val">{doc.employeeName}</span>
            </div>
            <div className="itei-a4-cover-row">
              <span className="itei-a4-cover-label">部门</span>
              <span className="itei-a4-cover-colon">：</span>
              <span className="itei-a4-cover-val">{doc.department}</span>
            </div>
            <div className="itei-a4-cover-row">
              <span className="itei-a4-cover-label">技术职务</span>
              <span className="itei-a4-cover-colon">：</span>
              <span className="itei-a4-cover-val">{doc.jobTitle}</span>
            </div>
          </div>
        </article>

        {/* 第 2 页起：严格对齐 Word 32 行 × 10 列（8666 dxa）考核主表 */}
        <article className="itei-a4-page" aria-label="仪综所年度考核表正文">
          <table className="itei-word-table">
            <colgroup>
              <col className="itei-wcol-1" />
              <col className="itei-wcol-2" />
              <col className="itei-wcol-3" />
              <col className="itei-wcol-4" />
              <col className="itei-wcol-5" />
              <col className="itei-wcol-6" />
              <col className="itei-wcol-7" />
              <col className="itei-wcol-8" />
              <col className="itei-wcol-9" />
              <col className="itei-wcol-10" />
            </colgroup>
            <tbody>
              {/* TR 00 */}
              <tr>
                <td colSpan={10} className="itei-word-row-head">
                  一、本人述职
                </td>
              </tr>

              {/* TR 01 */}
              <tr>
                <td colSpan={10} className="itei-word-row-head">
                  （一）{doc.coverYear}年初确立的工作目标
                </td>
              </tr>

              {/* TR 02..06 */}
              <tr>
                <td colSpan={10}>
                  <div className="itei-word-subhead">1.全所和部门重点工作目标</div>
                  {renderEditableBlock(
                    'goalsOverview',
                    doc.goalsOverview,
                    '全所和部门重点工作目标',
                  )}

                  <div className="itei-word-subhead">2.部门各项工作目标</div>
                  {ITEI_CATEGORIES.filter((c) => c.includedInAnnualGoals).map((cat) => {
                    const goalText = doc.categoryGoals[cat.id]?.trim() ?? '';
                    return (
                      <div key={`goal-${cat.id}`}>
                        <div className="itei-word-cat-title">{cat.fullLabel}</div>
                        {goalText ? <p className="itei-word-para">{goalText}</p> : null}
                      </div>
                    );
                  })}
                </td>
              </tr>

              {/* TR 07 */}
              <tr>
                <td colSpan={10} className="itei-word-row-head">
                  （二）述职报告
                </td>
              </tr>

              {/* TR 08..15 */}
              <tr>
                <td colSpan={10}>
                  <div className="itei-word-subhead">1.总体概述</div>
                  {renderEditableBlock(
                    'reportOverviewIntro',
                    doc.reportOverviewIntro,
                    '总体概述（首段）',
                  )}
                  {renderEditableBlock(
                    'reportOverviewPillars',
                    doc.reportOverviewPillars,
                    '总体概述（重点主线）',
                  )}

                  <div className="itei-word-subhead">2.标志性工作成果说明</div>
                  {renderEditableBlock(
                    'flagshipSupportAchievements',
                    doc.flagshipSupportAchievements,
                    '支撑类标志性成果',
                    (val) => ensureFlagshipPrefix(val, '（1）支撑类：'),
                  )}
                  {renderEditableBlock(
                    'flagshipTechAchievements',
                    doc.flagshipTechAchievements,
                    '技术类标志性成果',
                    (val) => ensureFlagshipPrefix(val, '（2）技术类：'),
                  )}

                  <div className="itei-word-subhead">3.工作执行情况</div>
                  {ITEI_CATEGORIES.map((cat) => {
                    const catDays = Number(ledger.categories[cat.id]?.reconciledDays ?? 0);
                    const segments = doc.categorySegments[cat.id] ?? [];
                    const intro = doc.categoryExecutionIntro[cat.id];

                    if (catDays <= 0 && segments.length === 0) {
                      return (
                        <div key={`exec-${cat.id}`}>
                          <div className="itei-word-cat-title">{cat.fullLabel}</div>
                        </div>
                      );
                    }

                    return (
                      <div key={`exec-${cat.id}`}>
                        <div className="itei-word-cat-title">
                          {cat.fullLabel}（{formatDaysValue(catDays)}天）
                        </div>
                        {intro ? <p className="itei-word-para">{intro}</p> : null}
                        {segments.map((seg) => {
                          const { prefixText, prefixBold, bodyText } =
                            normalizeDisplayPrefixAndBody(seg);
                          const isFocused = activeSegment?.segmentId === seg.segmentId;
                          return (
                            <div
                              key={seg.segmentId}
                              ref={(node) => {
                                segRefs.current[seg.segmentId] = node;
                              }}
                              data-segment-id={seg.segmentId}
                              className={`itei-word-seg ${isFocused ? 'is-focused' : ''}`.trim()}
                              onClick={() => {
                                setFocusedSegmentId(seg.segmentId);
                                setInspectorTab('detail');
                              }}
                            >
                              {prefixText ? (
                                prefixBold ? (
                                  <strong>{prefixText}</strong>
                                ) : (
                                  <span>{prefixText}</span>
                                )
                              ) : null}
                              <span>{bodyText}</span>
                            </div>
                          );
                        })}
                        {cat.id === 6 && attachAfterCat6 ? renderAttachmentsBlock() : null}
                      </div>
                    );
                  })}
                  {!attachAfterCat6 && attachments.length > 0 ? renderAttachmentsBlock() : null}
                </td>
              </tr>

              {/* TR 16 */}
              <tr>
                <td colSpan={10} className="itei-word-row-head is-middle">
                  （三）自我评价及努力方向
                </td>
              </tr>

              {/* TR 17 */}
              <tr>
                <td colSpan={10} className="is-middle">
                  <div className="itei-word-eval-sub">1.自我评价</div>
                  {renderEditableBlock('selfEvaluation', doc.selfEvaluation, '自我评价')}
                  <div className="itei-word-eval-sub">2.努力方向</div>
                  {renderEditableBlock('effortDirections', doc.effortDirections, '努力方向')}
                </td>
              </tr>

              {/* TR 18 */}
              <tr>
                <td colSpan={10} className="is-middle">
                  <div>（四）对本部门及全所工作的意见建议</div>
                  {renderEditableBlock('suggestions', doc.suggestions, '意见建议')}
                </td>
              </tr>

              {/* TR 19: 本人签字栏 */}
              <tr>
                <td colSpan={10} className="is-middle">
                  <div className="itei-word-sign">
                    <div>本人签字：　　　　　</div>
                    <div>年　　月　　日</div>
                  </div>
                </td>
              </tr>

              {/* TR 20: 二、考核结果 */}
              <tr>
                <td colSpan={10} className="itei-word-row-bold is-middle">
                  二、考核结果
                </td>
              </tr>

              {/* TR 21: （一）年度考核评价得分 */}
              <tr>
                <td colSpan={10} className="itei-word-row-bold is-middle">
                  （一）年度考核评价得分
                </td>
              </tr>

              {/* TR 22: 3 + 3 + 3 + 1(rowSpan=2) */}
              <tr>
                <td colSpan={3} className="itei-word-row-bold is-center">
                  <div>本部门职工对干部评价</div>
                  <div>（占比30%）</div>
                </td>
                <td colSpan={3} className="itei-word-row-bold is-center">
                  <div>干部年度自评、互评及所领导评价</div>
                  <div>（占比40%）</div>
                </td>
                <td colSpan={3} className="itei-word-row-bold is-center">
                  <div>当年中层干部月考核</div>
                  <div>（占比30%）</div>
                </td>
                <td colSpan={1} rowSpan={2} className="itei-word-row-bold is-center">
                  <div>加权汇</div>
                  <div>总得分</div>
                </td>
              </tr>

              {/* TR 23: 2 + 1 + 1 + 2 + 1 + 2 (+ rowSpan col 10) */}
              <tr>
                <td colSpan={2} className="itei-word-row-bold is-center">
                  评价人数
                </td>
                <td colSpan={1} className="itei-word-row-bold is-center">
                  得分
                </td>
                <td colSpan={1} className="itei-word-row-bold is-center">
                  评价人数
                </td>
                <td colSpan={2} className="itei-word-row-bold is-center">
                  得分
                </td>
                <td colSpan={1} className="itei-word-row-bold is-center">
                  评价月数
                </td>
                <td colSpan={2} className="itei-word-row-bold is-center">
                  得分
                </td>
              </tr>

              {/* TR 24: 评分填写空白行 */}
              <tr>
                <td colSpan={2} className="itei-word-score-blank" />
                <td colSpan={1} className="itei-word-score-blank" />
                <td colSpan={1} className="itei-word-score-blank" />
                <td colSpan={2} className="itei-word-score-blank" />
                <td colSpan={1} className="itei-word-score-blank" />
                <td colSpan={2} className="itei-word-score-blank" />
                <td colSpan={1} className="itei-word-score-blank" />
              </tr>

              {/* TR 25 */}
              <tr>
                <td colSpan={10} className="itei-word-row-bold is-middle">
                  （二）考核领导小组建议考核档次
                </td>
              </tr>

              {/* TR 26: 3 + 2 + 3 + 2 */}
              <tr>
                <td colSpan={3} className="is-center">
                  优秀
                </td>
                <td colSpan={2} className="is-center">
                  合格
                </td>
                <td colSpan={3} className="is-center">
                  基本合格
                </td>
                <td colSpan={2} className="is-center">
                  不合格
                </td>
              </tr>

              {/* TR 27 */}
              <tr>
                <td colSpan={10} className="is-middle">
                  <div className="itei-word-seal">年　　月　　日</div>
                </td>
              </tr>

              {/* TR 28 */}
              <tr>
                <td colSpan={10} className="itei-word-row-bold is-middle">
                  （三）批准年度考核档次
                </td>
              </tr>

              {/* TR 29: 3 + 2 + 3 + 2 */}
              <tr>
                <td colSpan={3} className="is-center">
                  优秀
                </td>
                <td colSpan={2} className="is-center">
                  合格
                </td>
                <td colSpan={3} className="is-center">
                  基本合格
                </td>
                <td colSpan={2} className="is-center">
                  不合格
                </td>
              </tr>

              {/* TR 30: 单位公章与日期 */}
              <tr>
                <td colSpan={10} className="is-middle">
                  <div className="itei-word-seal">
                    <div>单位公章　　　</div>
                    <div>年　　月　　日</div>
                  </div>
                </td>
              </tr>

              {/* TR 31: 备注 (1 + 9) */}
              <tr>
                <td colSpan={1} className="is-middle">
                  备注
                </td>
                <td colSpan={9} className="itei-word-remark-cell" />
              </tr>
            </tbody>
          </table>
        </article>
      </div>

      {/* 右侧贴边审阅与出处窗格（1px 左边线分隔，无卡片套娃） */}
      {inspectorOpen ? (
        <aside className="itei-inspector" aria-label="段落出处与微调窗格">
          <div className="itei-inspector-tabs" role="tablist" aria-label="审阅窗格切换">
            <button
              type="button"
              role="tab"
              aria-selected={inspectorTab === 'detail'}
              className={`itei-inspector-tab ${inspectorTab === 'detail' ? 'is-active' : ''}`.trim()}
              onClick={() => setInspectorTab('detail')}
            >
              当前段落
            </button>
            <button
              type="button"
              role="tab"
              aria-selected={inspectorTab === 'toc'}
              className={`itei-inspector-tab ${inspectorTab === 'toc' ? 'is-active' : ''}`.trim()}
              onClick={() => setInspectorTab('toc')}
            >
              全部条目（{allSegments.length}）
            </button>
          </div>

          {inspectorTab === 'detail' ? (
            activeSegment ? (
              <div>
                <div className="itei-inspector-sec">
                  <div className="itei-side-head">
                    <span className="itei-side-title">
                      {activeSegment.titlePrefix || ITEI_CATEGORY_MAP[activeSegment.categoryId].name}
                    </span>
                    <span
                      className={
                        activeSegment.mode === 'accepted'
                          ? 'itei-tag itei-tag-ok'
                          : 'itei-tag itei-tag-info'
                      }
                    >
                      {getSegmentModeLabel(activeSegment.mode)}
                    </span>
                  </div>
                  <div className="itei-caption">{activeSegment.phaseBadge}</div>
                  {activeSegment.rationale ? (
                    <p className="itei-muted">{activeSegment.rationale}</p>
                  ) : null}
                </div>

                <div className="itei-inspector-sec">
                  <div className="itei-label">段落表述版本</div>
                  <div className="itei-seg-version-group" role="group" aria-label="切换段落版本">
                    <button
                      type="button"
                      className={`itei-seg-ver-btn ${
                        activeSegment.mode === 'accepted' || activeSegment.mode === 'pending'
                          ? 'is-active'
                          : ''
                      }`.trim()}
                      onClick={() =>
                        onUpdateSegment(activeSegment.segmentId, { mode: 'accepted' })
                      }
                    >
                      年度完整版
                    </button>
                    <button
                      type="button"
                      className={`itei-seg-ver-btn ${
                        activeSegment.mode === 'concise' ? 'is-active' : ''
                      }`.trim()}
                      onClick={() =>
                        onUpdateSegment(activeSegment.segmentId, { mode: 'concise' })
                      }
                    >
                      精简版
                    </button>
                    <button
                      type="button"
                      className={`itei-seg-ver-btn ${
                        activeSegment.mode === 'reverted' ? 'is-active' : ''
                      }`.trim()}
                      onClick={() =>
                        onUpdateSegment(activeSegment.segmentId, { mode: 'reverted' })
                      }
                    >
                      月报原句
                    </button>
                  </div>

                  <div className="itei-field">
                    <label className="itei-label" htmlFor="seg-custom-override">
                      直接修改文字（同步写入三端导出）
                    </label>
                    <textarea
                      id="seg-custom-override"
                      className="itei-textarea"
                      value={(
                        activeSegment.mode === 'custom'
                          ? activeSegment.customText ?? activeSegment.insertedFinalText
                          : resolveActiveSegmentText(activeSegment)
                      ).replace(/^[，,]/, '')}
                      onChange={(e) => {
                        const rawVal = e.target.value;
                        const needsLeadingComma =
                          activeSegment.titlePrefix.startsWith('【') &&
                          rawVal.trim().length > 0 &&
                          !/^[，,：:]/.test(rawVal);
                        onUpdateSegment(activeSegment.segmentId, {
                          mode: 'custom',
                          customText: needsLeadingComma ? `，${rawVal}` : rawVal,
                        });
                      }}
                    />
                  </div>
                </div>

                {activeSegment.deletedEarlyText ? (
                  <div className="itei-inspector-sec">
                    <details>
                      <summary className="itei-side-title">查看已覆盖的早期月报表述</summary>
                      <p className="itei-early-diff">{activeSegment.deletedEarlyText}</p>
                    </details>
                  </div>
                ) : null}

                <div className="itei-inspector-sec">
                  <div className="itei-label">
                    月报原始出处（{activeSegment.provenance.length} 条）
                  </div>
                  <ul className="itei-prov-list">
                    {activeSegment.provenance.map((p) => (
                      <li key={p.spanId} className="itei-prov-row">
                        <span className="itei-prov-ref">
                          {p.month} 月 {p.cellRef}
                        </span>
                        <span className="itei-caption">
                          {ITEI_CATEGORY_MAP[p.originalCategoryId].name}
                        </span>
                        <div>{p.quote}</div>
                      </li>
                    ))}
                  </ul>
                  {activeSegment.aliasesMerged.length > 1 ? (
                    <p className="itei-caption">
                      已归并曾用名：{activeSegment.aliasesMerged.join(' / ')}
                    </p>
                  ) : null}
                </div>
              </div>
            ) : (
              <div className="itei-inspector-sec">
                <p className="itei-muted">点击左侧考核表中的任意项目段落，查看对应月报出处并微调表述。</p>
              </div>
            )
          ) : (
            <div>
              {allSegments.map((seg) => {
                const isFocused = activeSegment?.segmentId === seg.segmentId;
                return (
                  <button
                    key={`toc-${seg.segmentId}`}
                    type="button"
                    className={`itei-toc-item ${isFocused ? 'is-active' : ''}`.trim()}
                    onClick={() => handleJumpToSegment(seg.segmentId)}
                  >
                    <span className="itei-toc-title">
                      {seg.titlePrefix || ITEI_CATEGORY_MAP[seg.categoryId].name}
                    </span>
                    <span className="itei-toc-sub">
                      {seg.phaseBadge} · {getSegmentModeLabel(seg.mode)}
                    </span>
                  </button>
                );
              })}
            </div>
          )}
        </aside>
      ) : null}
    </div>
  );
}
