import React, { useMemo, useState } from 'react';
import {
  IconArrowLeft,
  IconCheck,
  IconChecks,
  IconEdit,
  IconEye,
  IconGitMerge,
  IconHistory,
  IconTable,
} from '@tabler/icons-react';
import {
  ITEI_CATEGORIES,
  ITEI_CATEGORY_MAP,
  resolveActiveSegmentText,
  type CanonicalAnnualLedger,
  type RevisionSegment,
} from '../core/contract';

export type EditableDocField =
  | 'goalsOverview'
  | 'reportOverviewIntro'
  | 'reportOverviewPillars'
  | 'flagshipSupportAchievements'
  | 'flagshipTechAchievements'
  | 'selfEvaluation'
  | 'effortDirections'
  | 'suggestions';

export interface StepRevisionPreviewProps {
  ledger: CanonicalAnnualLedger;
  onUpdateSegment: (
    segmentId: string,
    patch: Partial<Pick<RevisionSegment, 'mode' | 'customText'>>
  ) => void;
  onUpdateDocField: (field: EditableDocField, value: string) => void;
  onAcceptAllRevisions: () => void;
  onBack: () => void;
  toolbarSlot: React.ReactNode;
}

type PreviewMode = 'track-changes' | 'clean-final' | 'matrix';

export function StepRevisionPreview(props: StepRevisionPreviewProps): JSX.Element {
  const {
    ledger,
    onUpdateSegment,
    onUpdateDocField,
    onAcceptAllRevisions,
    onBack,
    toolbarSlot,
  } = props;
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

  const [viewMode, setViewMode] = useState<PreviewMode>('track-changes');
  const [focusedSegmentId, setFocusedSegmentId] = useState<string | null>(
    allSegments[0]?.segmentId ?? null
  );
  const [editingField, setEditingField] = useState<EditableDocField | null>(null);

  const activeSegment = useMemo(
    () => allSegments.find((s) => s.segmentId === focusedSegmentId) ?? allSegments[0] ?? null,
    [allSegments, focusedSegmentId]
  );

  const renderEditableSummaryBlock = (
    field: EditableDocField,
    value: string,
    label: string
  ): JSX.Element => {
    if (editingField === field) {
      return (
        <div className="itei-field">
          <label className="itei-label">{label}（纯文本微调，同步作用于三端导出）</label>
          <textarea
            className="itei-textarea"
            value={value}
            onChange={(e) => onUpdateDocField(field, e.target.value)}
          />
          <button
            type="button"
            className="itei-btn-secondary"
            onClick={() => setEditingField(null)}
          >
            <IconCheck size={14} stroke={2} />
            <span>完成段落微调</span>
          </button>
        </div>
      );
    }

    return (
      <p
        className="itei-doc-para"
        title="点击可对该汇总段进行纯文本微调"
        onClick={() => setEditingField(field)}
      >
        {value}
      </p>
    );
  };

  return (
    <div>
      {toolbarSlot}

      <div className="itei-toolbar-row">
        <div className="itei-toolbar-actions">
          <button type="button" className="itei-btn" onClick={onBack}>
            <IconArrowLeft size={15} stroke={2} />
            <span>返回消歧与工时仲裁</span>
          </button>

          <button
            type="button"
            className={viewMode === 'track-changes' ? 'itei-btn-primary' : 'itei-btn'}
            onClick={() => setViewMode('track-changes')}
          >
            <IconGitMerge size={15} stroke={2} />
            <span>修订溯源视图（类Word红线批注）</span>
          </button>

          <button
            type="button"
            className={viewMode === 'clean-final' ? 'itei-btn-primary' : 'itei-btn'}
            onClick={() => setViewMode('clean-final')}
          >
            <IconEye size={15} stroke={2} />
            <span>正式清稿视图</span>
          </button>

          <button
            type="button"
            className={viewMode === 'matrix' ? 'itei-btn-primary' : 'itei-btn'}
            onClick={() => setViewMode('matrix')}
          >
            <IconTable size={15} stroke={2} />
            <span>跨月演进矩阵视图</span>
          </button>
        </div>

        <div className="itei-toolbar-actions">
          {doc.lintFixesApplied.length > 0 && (
            <span className="itei-tag itei-badge-info">
              公文规范自动纠偏 {doc.lintFixesApplied.length} 处
            </span>
          )}
          <button type="button" className="itei-btn-secondary" onClick={onAcceptAllRevisions}>
            <IconChecks size={15} stroke={2} />
            <span>全部标记为已审阅接受</span>
          </button>
        </div>
      </div>

      {viewMode === 'matrix' ? (
        <div className="itei-card">
          <h2 className="itei-section-title">项目全周期跨月演进矩阵（与 年度总结.xlsx Sheet2 同源）</h2>
          <table className="itei-table">
            <thead>
              <tr>
                <th>所属类别</th>
                <th>规范项目名称</th>
                <th>曾用名 / 裂变来源</th>
                <th>阶段演进</th>
                <th>活跃月份</th>
                <th>累计天数</th>
                <th>年度终态摘要</th>
              </tr>
            </thead>
            <tbody>
              {ledger.projects.map((proj) => (
                <tr key={proj.projectId}>
                  <td>{ITEI_CATEGORY_MAP[proj.categoryId].name}</td>
                  <td>
                    <strong>{proj.canonicalName}</strong>
                  </td>
                  <td>{proj.aliases.join(' / ')}</td>
                  <td>
                    {proj.startPhase} → {proj.currentPhase}
                  </td>
                  <td>{proj.activeMonths.map((m) => `${m}月`).join(', ')}</td>
                  <td>{proj.totalDays}</td>
                  <td>{proj.finalMilestoneSummary}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      ) : (
        <div className="itei-preview-layout">
          {/* 左侧：1:1 还原《仪综所年度考核表》封面 + 32×10 网格仿真 A4 纸张 */}
          <article className="itei-a4-sheet" aria-label="仪综所年度考核表仿真纸张预览">
            <header className="itei-cover-preview">
              <p className="itei-cover-org">仪综所{doc.coverYear}年度</p>
              <h1 className="itei-cover-main">考核表</h1>
              <div className="itei-cover-meta">
                <div>姓&nbsp;&nbsp;&nbsp;&nbsp;名：{doc.employeeName}</div>
                <div>部&nbsp;&nbsp;&nbsp;&nbsp;门：{doc.department}</div>
                <div>技术职务：{doc.jobTitle}</div>
              </div>
            </header>

            <table className="itei-assessment-table">
              <tbody>
                <tr>
                  <td colSpan={4} className="itei-doc-sec-h1">
                    一、本人述职
                  </td>
                </tr>
                <tr>
                  <td colSpan={4} className="itei-doc-sec-h2">
                    （一）{doc.coverYear}年初确立的工作目标
                  </td>
                </tr>
                <tr>
                  <td colSpan={4}>
                    <div className="itei-doc-sec-h3">1.全所和部门重点工作目标</div>
                    {renderEditableSummaryBlock(
                      'goalsOverview',
                      doc.goalsOverview,
                      '全所和部门重点工作目标'
                    )}

                    <div className="itei-doc-sec-h3">2.部门各项工作目标</div>
                    {ITEI_CATEGORIES.filter((c) => c.includedInAnnualGoals).map((cat) => {
                      const goalText = doc.categoryGoals[cat.id]?.trim() ?? '';
                      return (
                        <div key={`goal-${cat.id}`}>
                          <div className="itei-doc-cat-title">{cat.fullLabel}</div>
                          {goalText ? <p className="itei-doc-para">{goalText}</p> : null}
                        </div>
                      );
                    })}
                  </td>
                </tr>

                <tr>
                  <td colSpan={4} className="itei-doc-sec-h2">
                    （二）述职报告
                  </td>
                </tr>
                <tr>
                  <td colSpan={4}>
                    <div className="itei-doc-sec-h3">1.总体概述</div>
                    {renderEditableSummaryBlock(
                      'reportOverviewIntro',
                      doc.reportOverviewIntro,
                      '总体概述（首段）'
                    )}
                    {renderEditableSummaryBlock(
                      'reportOverviewPillars',
                      doc.reportOverviewPillars,
                      '总体概述（重点完成主线）'
                    )}

                    <div className="itei-doc-sec-h3">2.标志性工作成果说明</div>
                    {renderEditableSummaryBlock(
                      'flagshipSupportAchievements',
                      doc.flagshipSupportAchievements,
                      '支撑类标志性工作成果'
                    )}
                    {renderEditableSummaryBlock(
                      'flagshipTechAchievements',
                      doc.flagshipTechAchievements,
                      '技术类标志性工作成果'
                    )}

                    <div className="itei-doc-sec-h3">3.工作执行情况</div>
                    {ITEI_CATEGORIES.map((cat) => {
                      const catLedger = ledger.categories[cat.id];
                      const days = catLedger?.reconciledDays ?? 0;
                      const segments = doc.categorySegments[cat.id] ?? [];
                      const intro = doc.categoryExecutionIntro[cat.id];

                      // 严格遵循《陈实2025年度年终总结.docx》版式：0天类别仅保留加粗空标题行，不标（0天），不写“无”
                      if (days <= 0 && segments.length === 0) {
                        return (
                          <div key={`exec-${cat.id}`}>
                            <div className="itei-doc-cat-title">{cat.fullLabel}</div>
                          </div>
                        );
                      }

                      return (
                        <div key={`exec-${cat.id}`}>
                          <div className="itei-doc-cat-title">
                            {cat.fullLabel}（{days}天）
                          </div>
                          {intro ? <p className="itei-doc-para">{intro}</p> : null}
                          {segments.map((seg) => {
                            const finalText = resolveActiveSegmentText(seg);
                            const isFocused = activeSegment?.segmentId === seg.segmentId;
                            return (
                              <div
                                key={seg.segmentId}
                                className={`itei-rev-segment${isFocused ? ' is-focused' : ''}`}
                                onClick={() => setFocusedSegmentId(seg.segmentId)}
                              >
                                {seg.titlePrefix ? <strong>{seg.titlePrefix}</strong> : null}
                                {viewMode === 'track-changes' ? (
                                  <>
                                    {seg.deletedEarlyText && seg.mode !== 'reverted' ? (
                                      <del className="itei-rev-del">{seg.deletedEarlyText}</del>
                                    ) : null}
                                    <ins className="itei-rev-ins">{finalText}</ins>
                                  </>
                                ) : (
                                  <span>{finalText}</span>
                                )}
                              </div>
                            );
                          })}
                        </div>
                      );
                    })}
                  </td>
                </tr>

                <tr>
                  <td colSpan={4} className="itei-doc-sec-h2">
                    （三）自我评价及努力方向
                  </td>
                </tr>
                <tr>
                  <td colSpan={4}>
                    <div className="itei-doc-sec-h3">1.自我评价</div>
                    {renderEditableSummaryBlock('selfEvaluation', doc.selfEvaluation, '自我评价')}
                    <div className="itei-doc-sec-h3">2.努力方向</div>
                    {renderEditableSummaryBlock(
                      'effortDirections',
                      doc.effortDirections,
                      '努力方向'
                    )}
                  </td>
                </tr>

                <tr>
                  <td colSpan={4} className="itei-doc-sec-h2">
                    （四）对本部门及全所工作的意见建议
                  </td>
                </tr>
                <tr>
                  <td colSpan={4}>
                    {renderEditableSummaryBlock('suggestions', doc.suggestions, '意见建议')}
                  </td>
                </tr>

                <tr>
                  <td colSpan={4} className="itei-doc-sec-h1">
                    二、考核结果（人事考核评定留白区，导出 DOCX 时生成完整 10 列加权评分网格）
                  </td>
                </tr>
                <tr>
                  <td>职工评价（30%）</td>
                  <td>自评、互评及所领导评价（40%）</td>
                  <td>月考核（30%）</td>
                  <td>加权汇总得分 / 考核档次</td>
                </tr>
              </tbody>
            </table>
          </article>

          {/* 右侧：类 Word 批注与跨月溯源审阅轨（无需富文本编辑器即可一键裁决或单框微调） */}
          <aside className="itei-rev-rail" aria-label="修订与跨月溯源批注栏">
            <h2 className="itei-section-title">修订与跨月溯源批注栏</h2>

            {activeSegment ? (
              <div className="itei-rev-card is-active">
                <div>
                  <span className="itei-tag itei-badge-info">{activeSegment.phaseBadge}</span>
                  <span className="itei-tag">
                    当前状态：{activeSegment.mode === 'accepted' ? '已接受修订' : activeSegment.mode}
                  </span>
                </div>

                <h3>{activeSegment.titlePrefix || '归并项目段落'}</h3>
                <p>{activeSegment.rationale}</p>

                {activeSegment.aliasesMerged.length > 1 && (
                  <div className="itei-field">
                    <span className="itei-label">跨月消歧合并的曾用名：</span>
                    <div>
                      {activeSegment.aliasesMerged.map((alias) => (
                        <span key={alias} className="itei-prov-chip">
                          {alias}
                        </span>
                      ))}
                    </div>
                  </div>
                )}

                <div className="itei-field">
                  <span className="itei-label">月报原始单元格出处（Provenance）：</span>
                  <div>
                    {activeSegment.provenance.map((p) => (
                      <div key={p.spanId} className="itei-prov-chip">
                        <strong>
                          {p.month}月 {p.cellRef}
                        </strong>
                        <span>（{ITEI_CATEGORY_MAP[p.originalCategoryId].name}）：{p.quote}</span>
                      </div>
                    ))}
                  </div>
                </div>

                <div className="itei-toolbar-actions">
                  <button
                    type="button"
                    className="itei-btn-primary"
                    onClick={() =>
                      onUpdateSegment(activeSegment.segmentId, { mode: 'accepted' })
                    }
                  >
                    <IconCheck size={14} stroke={2} />
                    <span>接受年度修订</span>
                  </button>

                  <button
                    type="button"
                    className="itei-btn-secondary"
                    onClick={() =>
                      onUpdateSegment(activeSegment.segmentId, { mode: 'concise' })
                    }
                  >
                    <IconEdit size={14} stroke={2} />
                    <span>采用精简表述</span>
                  </button>

                  <button
                    type="button"
                    className="itei-btn"
                    onClick={() =>
                      onUpdateSegment(activeSegment.segmentId, { mode: 'reverted' })
                    }
                  >
                    <IconHistory size={14} stroke={2} />
                    <span>回退月报拼接</span>
                  </button>
                </div>

                <div className="itei-field">
                  <label className="itei-label" htmlFor="seg-custom-override">
                    单段纯文本微调（无需在浏览器排版，修改同步写入 XLSX/DOCX/PPTX）：
                  </label>
                  <textarea
                    id="seg-custom-override"
                    className="itei-textarea"
                    value={
                      activeSegment.mode === 'custom'
                        ? activeSegment.customText ?? activeSegment.insertedFinalText
                        : resolveActiveSegmentText(activeSegment)
                    }
                    onChange={(e) =>
                      onUpdateSegment(activeSegment.segmentId, {
                        mode: 'custom',
                        customText: e.target.value,
                      })
                    }
                  />
                </div>
              </div>
            ) : (
              <p>点击左侧考核表中的任意项目段落查看跨月溯源出处与修订裁决选项。</p>
            )}

            <div className="itei-field">
              <span className="itei-label">全部归并条目快速跳转（{allSegments.length} 项）：</span>
              {allSegments.map((seg) => (
                <div
                  key={`nav-${seg.segmentId}`}
                  className={`itei-rev-card${
                    activeSegment?.segmentId === seg.segmentId ? ' is-active' : ''
                  }`}
                  onClick={() => setFocusedSegmentId(seg.segmentId)}
                >
                  <strong>{seg.titlePrefix || ITEI_CATEGORY_MAP[seg.categoryId].name}</strong>
                  <div>{seg.phaseBadge}</div>
                </div>
              ))}
            </div>
          </aside>
        </div>
      )}
    </div>
  );
}
