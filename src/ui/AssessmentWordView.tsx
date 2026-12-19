import React, { useEffect, useState } from 'react';
import { IconArrowDown, IconCheck, IconChevronDown, IconChevronUp, IconX } from '@tabler/icons-react';
import {
  ITEI_CATEGORIES,
  ITEI_CATEGORY_MAP,
  resolveActiveSegmentText,
  type CanonicalAnnualLedger,
  type RevisionSegment,
  type UserMetaSupplement,
} from '../core/contract';
import { formatDaysValue } from './labels';

export type EditableDocField =
  | 'goalsOverview'
  | 'reportOverviewIntro'
  | 'reportOverviewPillars'
  | 'flagshipSupportAchievements'
  | 'flagshipTechAchievements'
  | 'selfEvaluation'
  | 'effortDirections'
  | 'suggestions';

type CoverEditableField = 'employeeName' | 'department' | 'jobTitle';
type SegmentDraftMode = 'accepted' | 'concise' | 'reverted' | 'custom';

export interface AssessmentWordViewProps {
  ledger: CanonicalAnnualLedger;
  partitionKey?: string;
  onUpdateSegment: (
    segmentId: string,
    patch: Partial<Pick<RevisionSegment, 'mode' | 'customText'>>,
  ) => void;
  onUpdateDocField: (field: EditableDocField, value: string) => void;
  onChangeMeta?: (next: UserMetaSupplement) => void;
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

function getEditableSegmentText(seg: RevisionSegment): string {
  const raw =
    seg.mode === 'custom'
      ? seg.customText ?? seg.insertedFinalText
      : resolveActiveSegmentText(seg);
  return raw.replace(/^[，,]/, '');
}

export function AssessmentWordView(props: AssessmentWordViewProps): JSX.Element {
  const { ledger, partitionKey, onUpdateSegment, onUpdateDocField, onChangeMeta } = props;
  const { document: doc } = ledger;
  const workspaceIdentityKey =
    partitionKey ?? `${ledger.meta.employeeName}::${ledger.meta.year}`;

  // 封面字段原地编辑
  const [editingCoverField, setEditingCoverField] = useState<CoverEditableField | null>(null);
  const [coverDraft, setCoverDraft] = useState<string>('');

  // 正文自由段落原地编辑卡
  const [editingField, setEditingField] = useState<EditableDocField | null>(null);
  const [fieldDraft, setFieldDraft] = useState<string>('');

  // 八大类项目段落原地编辑与出处卡
  const [activeSegmentId, setActiveSegmentId] = useState<string | null>(null);
  const [segDraft, setSegDraft] = useState<string>('');
  const [segDraftMode, setSegDraftMode] = useState<SegmentDraftMode | null>(null);
  const [showProvenance, setShowProvenance] = useState<boolean>(false);

  // 切换人员/年度工作区时立即清空所有未提交草稿，防止跨工作区串写
  const [prevWorkspaceKey, setPrevWorkspaceKey] = useState<string>(workspaceIdentityKey);
  if (prevWorkspaceKey !== workspaceIdentityKey) {
    setPrevWorkspaceKey(workspaceIdentityKey);
    setEditingCoverField(null);
    setCoverDraft('');
    setEditingField(null);
    setFieldDraft('');
    setActiveSegmentId(null);
    setSegDraft('');
    setSegDraftMode(null);
    setShowProvenance(false);
  }

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setEditingCoverField(null);
        setCoverDraft('');
        setEditingField(null);
        setFieldDraft('');
        setActiveSegmentId(null);
        setSegDraft('');
        setSegDraftMode(null);
        setShowProvenance(false);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, []);

  const beginCoverEdit = (field: CoverEditableField, currentValue: string): void => {
    if (!onChangeMeta) return;
    setEditingCoverField(field);
    setCoverDraft(currentValue);
  };

  const commitCoverEdit = (): void => {
    if (!editingCoverField || !onChangeMeta) {
      setEditingCoverField(null);
      setCoverDraft('');
      return;
    }
    const trimmed = coverDraft.trim();
    const nextMeta: UserMetaSupplement = {
      ...ledger.meta,
      [editingCoverField]: trimmed || ledger.meta[editingCoverField],
    };
    setEditingCoverField(null);
    setCoverDraft('');
    onChangeMeta(nextMeta);
  };

  const beginEditField = (field: EditableDocField, currentValue: string): void => {
    if (editingField === field) {
      setEditingField(null);
      setFieldDraft('');
      return;
    }
    setActiveSegmentId(null);
    setSegDraft('');
    setSegDraftMode(null);
    setShowProvenance(false);
    setEditingField(field);
    setFieldDraft(currentValue);
  };

  const commitEditField = (): void => {
    if (editingField) {
      onUpdateDocField(editingField, fieldDraft);
      setEditingField(null);
      setFieldDraft('');
    }
  };

  const beginEditSegment = (seg: RevisionSegment): void => {
    if (activeSegmentId === seg.segmentId) {
      setActiveSegmentId(null);
      setSegDraft('');
      setSegDraftMode(null);
      setShowProvenance(false);
      return;
    }
    setEditingField(null);
    setFieldDraft('');
    setActiveSegmentId(seg.segmentId);
    setSegDraft(getEditableSegmentText(seg));
    setSegDraftMode(seg.mode === 'pending' ? 'accepted' : seg.mode);
    setShowProvenance(false);
  };

  const commitEditSegment = (seg: RevisionSegment): void => {
    if (
      segDraftMode === 'accepted' ||
      segDraftMode === 'concise' ||
      segDraftMode === 'reverted'
    ) {
      onUpdateSegment(seg.segmentId, { mode: segDraftMode });
    } else {
      const rawVal = segDraft;
      const needsLeadingComma =
        seg.titlePrefix.startsWith('【') &&
        rawVal.trim().length > 0 &&
        !/^[，,：:]/.test(rawVal);
      onUpdateSegment(seg.segmentId, {
        mode: 'custom',
        customText: needsLeadingComma ? `，${rawVal}` : rawVal,
      });
    }
    setActiveSegmentId(null);
    setSegDraft('');
    setSegDraftMode(null);
    setShowProvenance(false);
  };

  const switchSegmentVersion = (
    seg: RevisionSegment,
    mode: 'accepted' | 'concise' | 'reverted',
  ): void => {
    const nextText =
      mode === 'concise'
        ? seg.conciseFinalText
        : mode === 'reverted'
          ? seg.rawConcatFallbackText
          : seg.insertedFinalText;
    setSegDraftMode(mode);
    setSegDraft(nextText.replace(/^[，,]/, ''));
  };

  const handleScrollToDuty = (): void => {
    const target = document.getElementById('itei-sec-duty');
    if (target && typeof target.scrollIntoView === 'function') {
      target.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }
  };

  const renderCoverRow = (
    field: CoverEditableField,
    label: string,
    displayVal: string,
  ): JSX.Element => {
    const isEditing = editingCoverField === field;
    return (
      <div className="itei-a4-cover-row">
        <span className="itei-a4-cover-label">{label}</span>
        <span className="itei-a4-cover-colon">：</span>
        {isEditing ? (
          <input
            type="text"
            className="itei-cover-inline-input"
            aria-label={`修改封面${label}`}
            autoFocus
            value={coverDraft}
            onChange={(e) => setCoverDraft(e.target.value)}
            onBlur={commitCoverEdit}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                e.preventDefault();
                commitCoverEdit();
              } else if (e.key === 'Escape') {
                setEditingCoverField(null);
                setCoverDraft('');
              }
            }}
          />
        ) : (
          <span
            className={`itei-a4-cover-val ${onChangeMeta ? 'is-editable' : ''}`.trim()}
            role={onChangeMeta ? 'button' : undefined}
            tabIndex={onChangeMeta ? 0 : undefined}
            title={onChangeMeta ? `点击修改${label}` : undefined}
            onClick={() => beginCoverEdit(field, displayVal)}
            onKeyDown={(e) => {
              if (onChangeMeta && (e.key === 'Enter' || e.key === ' ')) {
                e.preventDefault();
                beginCoverEdit(field, displayVal);
              }
            }}
          >
            {displayVal || `点击填写${label}`}
          </span>
        )}
      </div>
    );
  };

  const renderEditableBlock = (
    field: EditableDocField,
    rawValue: string,
    label: string,
    displayTransform?: (val: string) => string,
  ): JSX.Element => {
    const isEditing = editingField === field;
    const shown = displayTransform ? displayTransform(rawValue) : rawValue;
    const lines = splitParagraphLines(shown);

    return (
      <div>
        <div
          className={`itei-word-editable ${isEditing ? 'is-focused' : ''}`.trim()}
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
          <span className="itei-word-seg-hint" aria-hidden="true">
            点击原地修改
          </span>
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

        {isEditing ? (
          <div className="itei-inline-edit-card" role="region" aria-label={`原地修改${label}`}>
            <div className="itei-iec-head">
              <label className="itei-iec-title" htmlFor={`edit-${field}`}>
                修改：{label}
              </label>
            </div>
            <textarea
              id={`edit-${field}`}
              aria-label={`编辑：${label}`}
              className="itei-iec-textarea"
              value={fieldDraft}
              onChange={(e) => setFieldDraft(e.target.value)}
            />
            <div className="itei-iec-footer">
              <span className="itei-caption">修改后自动同步 Word、Excel 台账与述职 PPT</span>
              <div className="itei-btn-row">
                <button
                  type="button"
                  className="itei-btn itei-btn-sm"
                  onClick={() => {
                    setEditingField(null);
                    setFieldDraft('');
                  }}
                >
                  <IconX size={14} stroke={2} aria-hidden="true" />
                  <span>取消</span>
                </button>
                <button
                  type="button"
                  className="itei-btn-primary itei-btn-sm"
                  onClick={commitEditField}
                >
                  <IconCheck size={14} stroke={2} aria-hidden="true" />
                  <span>完成修改</span>
                </button>
              </div>
            </div>
          </div>
        ) : null}
      </div>
    );
  };

  return (
    <div className="itei-word-stage" aria-label="考核表仿真纸面阅读与编辑区">
      <div className="itei-paper-desk">
        {/* 第 1 页：严格对齐 Word 封面页，支持姓名/部门/职务原地直改 */}
        <article
          id="itei-sec-cover"
          className="itei-a4-page itei-a4-cover"
          aria-label="仪综所年度考核表封面"
        >
          <p className="itei-a4-cover-org">仪综所{doc.coverYear}年度</p>
          <h2 className="itei-a4-cover-title">考核表</h2>
          <div className="itei-a4-cover-meta">
            {renderCoverRow('employeeName', '姓名', doc.employeeName)}
            {renderCoverRow('department', '部门', doc.department)}
            {renderCoverRow('jobTitle', '技术职务', doc.jobTitle)}
          </div>
          <button
            type="button"
            className="itei-cover-jump-btn"
            onClick={handleScrollToDuty}
          >
            <span>直达「一、本人述职」正文</span>
            <IconArrowDown size={14} stroke={2} aria-hidden="true" />
          </button>
        </article>

        {/* 第 2 页起：严格对齐 Word 32 行 × 10 列（8666 dxa）考核主表 */}
        <article
          id="itei-sec-duty"
          className="itei-a4-page"
          aria-label="仪综所年度考核表正文"
        >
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

                  <div id="itei-sec-flagship" className="itei-word-subhead">
                    2.标志性工作成果说明
                  </div>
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

                  <div id="itei-sec-exec" className="itei-word-subhead">
                    3.工作执行情况
                  </div>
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
                          const isFocused = activeSegmentId === seg.segmentId;
                          const segTitle =
                            seg.titlePrefix || ITEI_CATEGORY_MAP[seg.categoryId].name;
                          return (
                            <div key={seg.segmentId}>
                              <div
                                data-segment-id={seg.segmentId}
                                role="button"
                                tabIndex={0}
                                className={`itei-word-seg ${isFocused ? 'is-focused' : ''}`.trim()}
                                onClick={() => beginEditSegment(seg)}
                                onKeyDown={(e) => {
                                  if (e.key === 'Enter' || e.key === ' ') {
                                    e.preventDefault();
                                    beginEditSegment(seg);
                                  }
                                }}
                              >
                                <span className="itei-word-seg-hint" aria-hidden="true">
                                  点击修改 / 看月报出处
                                </span>
                                {prefixText ? (
                                  prefixBold ? (
                                    <strong>{prefixText}</strong>
                                  ) : (
                                    <span>{prefixText}</span>
                                  )
                                ) : null}
                                <span>{bodyText}</span>
                              </div>

                              {isFocused ? (
                                <div
                                  className="itei-inline-edit-card"
                                  role="region"
                                  aria-label={`原地修改${segTitle}`}
                                >
                                  <div className="itei-iec-head">
                                    <span className="itei-iec-title">修改：{segTitle}</span>
                                    <div
                                      className="itei-seg-version-group"
                                      role="group"
                                      aria-label="切换段落版本"
                                    >
                                      <button
                                        type="button"
                                        className={`itei-seg-ver-btn ${
                                          segDraftMode === 'accepted' ? 'is-active' : ''
                                        }`.trim()}
                                        onClick={() => switchSegmentVersion(seg, 'accepted')}
                                      >
                                        完整版
                                      </button>
                                      <button
                                        type="button"
                                        className={`itei-seg-ver-btn ${
                                          segDraftMode === 'concise' ? 'is-active' : ''
                                        }`.trim()}
                                        onClick={() => switchSegmentVersion(seg, 'concise')}
                                      >
                                        精简版
                                      </button>
                                      <button
                                        type="button"
                                        className={`itei-seg-ver-btn ${
                                          segDraftMode === 'reverted' ? 'is-active' : ''
                                        }`.trim()}
                                        onClick={() => switchSegmentVersion(seg, 'reverted')}
                                      >
                                        月报原句
                                      </button>
                                    </div>
                                  </div>

                                  <textarea
                                    id={`seg-editor-${seg.segmentId}`}
                                    aria-label="直接修改文字"
                                    className="itei-iec-textarea"
                                    value={segDraft}
                                    onChange={(e) => {
                                      setSegDraft(e.target.value);
                                      setSegDraftMode('custom');
                                    }}
                                  />

                                  <div className="itei-iec-footer">
                                    <div>
                                      {seg.provenance.length > 0 ? (
                                        <button
                                          type="button"
                                          className="itei-iec-prov-toggle"
                                          aria-expanded={showProvenance}
                                          onClick={() => setShowProvenance((v) => !v)}
                                        >
                                          {showProvenance ? (
                                            <IconChevronUp size={15} stroke={2} aria-hidden="true" />
                                          ) : (
                                            <IconChevronDown size={15} stroke={2} aria-hidden="true" />
                                          )}
                                          <span>
                                            {showProvenance
                                              ? '收起月报原始出处'
                                              : `查看月报原始出处（${seg.provenance.length} 条）`}
                                          </span>
                                        </button>
                                      ) : (
                                        <span className="itei-caption">
                                          修改后自动同步 Word、Excel 台账与述职 PPT
                                        </span>
                                      )}
                                    </div>

                                    <div className="itei-btn-row">
                                      <button
                                        type="button"
                                        className="itei-btn itei-btn-sm"
                                        onClick={() => {
                                          setActiveSegmentId(null);
                                          setSegDraft('');
                                          setSegDraftMode(null);
                                          setShowProvenance(false);
                                        }}
                                      >
                                        <IconX size={14} stroke={2} aria-hidden="true" />
                                        <span>取消</span>
                                      </button>
                                      <button
                                        type="button"
                                        className="itei-btn-primary itei-btn-sm"
                                        onClick={() => commitEditSegment(seg)}
                                      >
                                        <IconCheck size={14} stroke={2} aria-hidden="true" />
                                        <span>完成修改</span>
                                      </button>
                                    </div>
                                  </div>

                                  {showProvenance && seg.provenance.length > 0 ? (
                                    <div className="itei-iec-prov-box">
                                      <ul className="itei-prov-list">
                                        {seg.provenance.map((p) => (
                                          <li key={p.spanId} className="itei-prov-row">
                                            <span className="itei-prov-ref">
                                              {p.month} 月 {p.cellRef}
                                            </span>
                                            <span className="itei-caption">
                                              {ITEI_CATEGORY_MAP[p.originalCategoryId].name}
                                            </span>
                                            <div className="itei-prov-quote">{p.quote}</div>
                                          </li>
                                        ))}
                                      </ul>
                                      {seg.aliasesMerged.length > 1 ? (
                                        <p className="itei-caption">
                                          原月报曾写作：{seg.aliasesMerged.join(' / ')}
                                        </p>
                                      ) : null}
                                    </div>
                                  ) : null}
                                </div>
                              ) : null}
                            </div>
                          );
                        })}
                      </div>
                    );
                  })}
                </td>
              </tr>

              {/* TR 16 */}
              <tr id="itei-sec-eval">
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
              <tr id="itei-sec-result">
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

              {/* TR 23 */}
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

              {/* TR 26 */}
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

              {/* TR 29 */}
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
    </div>
  );
}
