import React, { useEffect, useMemo } from 'react';
import {
  IconAlertCircle,
  IconAlertTriangle,
  IconArrowLeft,
  IconArrowRight,
  IconAward,
  IconCheck,
  IconCircleCheck,
  IconGitMerge,
  IconInfoCircle,
  IconLoader2,
  IconLock,
  IconX,
} from '@tabler/icons-react';
import {
  NEXT_YEAR_MOTTOS,
  type ArbitrationItem,
  type CentiDays,
  type ITEICategoryId,
  type PptDensityOption,
  type ProperNameMergeCandidate,
  type ProseVerbosityOption,
  type QuickPresetSelections,
  type QuickWizardStep,
  type RoleFocusOption,
  type SelfEvalTagOption,
  type SourceMonthManifestEntry,
  type SummaryYear,
} from '../../core/contract';
import { formatCentiDays, formatSignedCentiDays } from '../../core/workdays';
import { getArbitrationKindLabel } from '../labels';
import '../../styles/quickMode.css';

export const QUICK_JOB_TITLE_OPTIONS = [
  '正高级工程师',
  '高级工程师',
  '工程师',
  '助理工程师',
  '管理支撑岗',
] as const;

export const ROLE_FOCUS_OPTIONS: ReadonlyArray<{
  value: RoleFocusOption;
  label: string;
  description: string;
}> = [
  { value: 'balanced', label: '均衡呈现', description: '统筹展示科研、支撑与日常管理工作' },
  { value: 'research', label: '科研攻坚', description: '前置纵向与横向课题攻关及技术产出' },
  { value: 'support_std', label: '支撑与标准', description: '突出政府支撑、报告编制与标准化贡献' },
  { value: 'platform_mgmt', label: '平台与管理', description: '强调实验室平台运维与组织支撑效能' },
];

export const PROSE_VERBOSITY_OPTIONS: ReadonlyArray<{
  value: ProseVerbosityOption;
  label: string;
  description: string;
}> = [
  { value: 'full_preserve', label: '完整保留各月', description: '按月保留有效表述，细节最完整' },
  { value: 'phase_summary', label: '按阶段归纳', description: '依研发与执行阶段整合脉络，保留关键事实' },
  { value: 'concise_exec', label: '精简核心结论', description: '提炼完整结论句，适合高层速览' },
];

export const PPT_DENSITY_OPTIONS: ReadonlyArray<{
  value: PptDensityOption;
  label: string;
  description: string;
}> = [
  { value: 'comprehensive', label: '详述版', description: '完整覆盖全部入选业务正文，必要时自动续页' },
  { value: 'briefing', label: '简报版', description: '按定稿顺序选取核心要点与核定数字' },
];

export const SELF_EVAL_TAG_OPTIONS: ReadonlyArray<{
  value: SelfEvalTagOption;
  label: string;
  description: string;
}> = [
  { value: 'duty_owner', label: '履职担当', description: '主动扛起主责任务，按期推进节点交付' },
  { value: 'quality_secrecy', label: '质量保密', description: '严守质量标准、数据合规与保密底线' },
  { value: 'cross_team', label: '跨团队协同', description: '强化跨部门联动配合，保障整体闭环' },
  { value: 'deep_innovation', label: '科研创新', description: '持续深耕技术方法改进与前沿能力沉淀' },
];

const WIZARD_STEPS: ReadonlyArray<{ step: QuickWizardStep; title: string }> = [
  { step: 1, title: '清点与职称' },
  { step: 2, title: '工时账实核定' },
  { step: 3, title: '专名异写归拢' },
  { step: 4, title: '标志性成果' },
  { step: 5, title: '汇报风格与方针' },
];

export interface QuickCategoryReconcileSummary {
  categoryId: ITEICategoryId;
  categoryName: string;
  fullLabel: string;
  reportedCentiDays: CentiDays;
  itemizedCentiDays: CentiDays | null;
  deltaCentiDays: number;
  reconciledCentiDays: CentiDays;
}

export interface QuickFlagshipCandidate {
  projectId: string;
  canonicalName: string;
  shortCode?: string;
  categoryId: ITEICategoryId;
  categoryName?: string;
  reconciledCentiDays: CentiDays;
  activeMonths: number[];
  phaseSummary?: string;
  highlightSummary?: string;
}

export interface QuickModeWizardModalProps {
  isOpen: boolean;
  year: SummaryYear;
  sourceEmployeeName: string;
  step: QuickWizardStep;
  onChangeStep: (nextStep: QuickWizardStep) => void;
  onCollapse: () => void;
  lockedFiles: SourceMonthManifestEntry[];
  missingMonths: number[];
  selections: QuickPresetSelections;
  onChangeSelections: (next: QuickPresetSelections) => void;
  categorySummaries: QuickCategoryReconcileSummary[];
  totalReportedCentiDays: CentiDays;
  totalReconciledCentiDays: CentiDays;
  hoursArbitrations: ArbitrationItem[];
  onSelectArbitrationOption: (arbitrationId: string, optionId: string) => void;
  mergeCandidates: ProperNameMergeCandidate[];
  adoptedCandidateIds: string[];
  onToggleMergeCandidate: (candidateId: string, adopted: boolean) => void;
  flagshipCandidates: QuickFlagshipCandidate[];
  invalidatedFlagshipWarnings?: string[];
  onFinalize: (selections: QuickPresetSelections) => void | Promise<void>;
  isFinalizing?: boolean;
  errorMessage?: string | null;
}

function ensureErrorPrefix(message: string): string {
  const trimmed = message.trim();
  if (!trimmed) return '';
  return trimmed.startsWith('错误：') ? trimmed : `错误：${trimmed}`;
}

function extractMonthsFromCandidate(candidate: ProperNameMergeCandidate): number[] {
  const set = new Set<number>();
  for (const sid of candidate.memberSpanIds) {
    const match = sid.match(/^M(0?[1-9]|1[0-2])#/i);
    if (match) set.add(Number(match[1]));
  }
  for (const quote of candidate.evidenceQuotes) {
    const match = quote.match(/\[(\d{1,2})\s*月/);
    if (match) {
      const m = Number(match[1]);
      if (m >= 1 && m <= 12) set.add(m);
    }
  }
  return [...set].sort((a, b) => a - b);
}

function formatMonthSourceLabel(source: SourceMonthManifestEntry['monthSource']): string {
  switch (source) {
    case 'slot':
      return '人工指定';
    case 'sheet_period':
      return '表内周期';
    case 'sheet_aux':
      return '附表识别';
    case 'filename':
      return '文件名识别';
    case 'unassigned':
      return '待指派';
    case 'fallback':
      return '默认回退';
  }
}

export function QuickModeWizardModal(props: QuickModeWizardModalProps): JSX.Element | null {
  const {
    isOpen,
    year,
    sourceEmployeeName,
    step,
    onChangeStep,
    onCollapse,
    lockedFiles,
    missingMonths,
    selections,
    onChangeSelections,
    categorySummaries,
    totalReportedCentiDays,
    totalReconciledCentiDays,
    hoursArbitrations,
    onSelectArbitrationOption,
    mergeCandidates,
    adoptedCandidateIds,
    onToggleMergeCandidate,
    flagshipCandidates,
    invalidatedFlagshipWarnings = [],
    onFinalize,
    isFinalizing = false,
    errorMessage,
  } = props;

  useEffect(() => {
    if (!isOpen) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !isFinalizing) {
        onCollapse();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [isOpen, isFinalizing, onCollapse]);

  const sortedLockedFiles = useMemo(
    () => [...lockedFiles].sort((a, b) => a.confirmedMonth - b.confirmedMonth),
    [lockedFiles],
  );

  const adoptedSet = useMemo(() => new Set(adoptedCandidateIds), [adoptedCandidateIds]);

  const blockedCandidateIds = useMemo(() => {
    const blocked = new Set<string>();
    for (const candidate of mergeCandidates) {
      if (adoptedSet.has(candidate.candidateId)) {
        for (const compId of candidate.competingCandidateIds) {
          if (compId !== candidate.candidateId) {
            blocked.add(compId);
          }
        }
      } else if (
        candidate.competingCandidateIds.some(
          (compId) => compId !== candidate.candidateId && adoptedSet.has(compId),
        )
      ) {
        blocked.add(candidate.candidateId);
      }
    }
    return blocked;
  }, [mergeCandidates, adoptedSet]);

  const displayedFlagships = useMemo(() => flagshipCandidates.slice(0, 8), [flagshipCandidates]);
  const flagshipCount = displayedFlagships.length;
  const minFlagships = Math.min(2, flagshipCount);
  const maxFlagships = Math.min(4, flagshipCount);

  const displayedFlagshipIdSet = useMemo(
    () => new Set(displayedFlagships.map((item) => item.projectId)),
    [displayedFlagships],
  );

  const validSelectedFlagshipIds = useMemo(
    () => selections.flagshipProjectIds.filter((id) => displayedFlagshipIdSet.has(id)),
    [selections.flagshipProjectIds, displayedFlagshipIdSet],
  );

  const isFlagshipRequirementMet =
    flagshipCount === 0 ||
    (validSelectedFlagshipIds.length >= minFlagships &&
      validSelectedFlagshipIds.length <= maxFlagships);

  if (!isOpen) return null;

  const canGoNext =
    step === 4 ? isFlagshipRequirementMet && !isFinalizing : step < 5 && !isFinalizing;

  const handleToggleFlagship = (projectId: string): void => {
    const exists = selections.flagshipProjectIds.includes(projectId);
    if (exists) {
      onChangeSelections({
        ...selections,
        flagshipProjectIds: selections.flagshipProjectIds.filter((id) => id !== projectId),
      });
      return;
    }
    if (validSelectedFlagshipIds.length >= maxFlagships) return;
    onChangeSelections({
      ...selections,
      flagshipProjectIds: [...validSelectedFlagshipIds, projectId],
    });
  };

  const handleToggleSelfEvalTag = (tag: SelfEvalTagOption): void => {
    const exists = selections.selfEvalTags.includes(tag);
    onChangeSelections({
      ...selections,
      selfEvalTags: exists
        ? selections.selfEvalTags.filter((item) => item !== tag)
        : [...selections.selfEvalTags, tag],
    });
  };

  const handlePrevStep = (): void => {
    if (step > 1 && !isFinalizing) {
      onChangeStep((step - 1) as QuickWizardStep);
    }
  };

  const handleNextStep = (): void => {
    if (step < 5 && canGoNext) {
      onChangeStep((step + 1) as QuickWizardStep);
    }
  };

  const handleFinalizeClick = (): void => {
    if (isFinalizing) return;
    void onFinalize(selections);
  };

  const formattedError = errorMessage ? ensureErrorPrefix(errorMessage) : null;

  return (
    <div
      className="itei-q-backdrop"
      role="dialog"
      aria-modal="true"
      aria-labelledby="itei-wizard-title"
    >
      <div className="itei-wizard-dialog">
        {/* 顶栏 */}
        <div className="itei-wizard-head">
          <div className="itei-wizard-title-group">
            <h2 id="itei-wizard-title" className="itei-wizard-title">
              快速模式向导（{year} 年）
            </h2>
            <span className="itei-wizard-subtitle">
              源人员：{sourceEmployeeName} · 已锁定 {sortedLockedFiles.length} 个月 · 全程纯点选
            </span>
          </div>

          <button
            type="button"
            className="itei-q-btn itei-q-btn-sm"
            disabled={isFinalizing}
            onClick={onCollapse}
            aria-label="收起向导（不丢失已选内容，不解锁源文件）"
          >
            <IconX size={15} stroke={1.75} aria-hidden="true" />
            收起向导
          </button>
        </div>

        {/* 1..5 步进度条 */}
        <nav className="itei-wizard-progress" aria-label="快速模式步骤进度">
          {WIZARD_STEPS.map((item) => {
            const isActive = item.step === step;
            const isDone = item.step < step;
            const canJump = item.step < step && !isFinalizing;
            const cls = [
              'itei-wizard-step-tab',
              isActive && 'is-active',
              isDone && 'is-done',
            ]
              .filter(Boolean)
              .join(' ');

            return (
              <button
                key={item.step}
                type="button"
                className={cls}
                disabled={!canJump && !isActive}
                aria-current={isActive ? 'step' : undefined}
                onClick={() => {
                  if (canJump) onChangeStep(item.step);
                }}
              >
                <span className="itei-wizard-step-num">
                  {isDone ? <IconCheck size={13} stroke={2} aria-hidden="true" /> : item.step}
                </span>
                <span className="itei-wizard-step-label">{item.title}</span>
              </button>
            );
          })}
        </nav>

        {/* 主体内容区 */}
        <div className="itei-wizard-body">
          {/* 错误横幅（向导内唯一允许使用 --brand-red 的位置） */}
          {formattedError && (
            <div className="itei-q-banner itei-q-banner-danger" role="alert">
              <div className="itei-q-banner-main">
                <IconAlertCircle size={16} stroke={1.75} className="itei-q-banner-icon" aria-hidden="true" />
                <div className="itei-q-banner-content">
                  <p className="itei-q-banner-title">{formattedError}</p>
                </div>
              </div>
            </div>
          )}

          {/* 第 1 步：清点与职称 */}
          {step === 1 && (
            <>
              <div className="itei-wizard-section-head">
                <h3 className="itei-wizard-section-title">01 核对已锁定月报清单</h3>
                <span className="itei-q-badge itei-q-badge-navy">
                  <IconLock size={12} stroke={1.75} aria-hidden="true" />
                  源文件只读
                </span>
              </div>

              <div className="itei-q-banner itei-q-banner-info" role="note">
                <div className="itei-q-banner-main">
                  <IconInfoCircle size={16} stroke={1.75} className="itei-q-banner-icon" aria-hidden="true" />
                  <div className="itei-q-banner-content">
                    当前年度源文件已锁定，不可补传、替换或删除；如需更改源文件只能收起向导并点击顶栏“重新开始”。
                    {missingMonths.length > 0 ? ` 当前缺月：${missingMonths.join('、')} 月。` : ' 全年 12 个月已齐备。'}
                  </div>
                </div>
              </div>

              <div className="itei-q-table-wrap">
                <table className="itei-q-table">
                  <thead>
                    <tr>
                      <th>月份</th>
                      <th>源文件名称</th>
                      <th>月份依据</th>
                      <th>源人员</th>
                    </tr>
                  </thead>
                  <tbody>
                    {sortedLockedFiles.map((file) => (
                      <tr key={`${file.confirmedMonth}-${file.fileHash}`}>
                        <td className="itei-q-tabular">{String(file.confirmedMonth).padStart(2, '0')} 月</td>
                        <td>{file.filename}</td>
                        <td>{formatMonthSourceLabel(file.monthSource)}</td>
                        <td>{file.sourceEmployeeName}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

              <div className="itei-wizard-section-head">
                <h3 className="itei-wizard-section-title">02 点选封面技术职务（职称）</h3>
                <span className="itei-wizard-section-hint">仅用于考核表与述职封面展示，不改动源表内容</span>
              </div>

              <div className="itei-choice-grid cols-5" role="radiogroup" aria-label="技术职务选择">
                {QUICK_JOB_TITLE_OPTIONS.map((title) => {
                  const selected = selections.jobTitleOverride === title;
                  return (
                    <button
                      key={title}
                      type="button"
                      role="radio"
                      aria-checked={selected}
                      className={`itei-choice-card${selected ? ' is-selected' : ''}`}
                      onClick={() =>
                        onChangeSelections({
                          ...selections,
                          jobTitleOverride: title,
                        })
                      }
                    >
                      <span className="itei-choice-card-top">
                        <span className="itei-choice-card-title">{title}</span>
                        {selected && <IconCircleCheck size={16} stroke={1.75} aria-hidden="true" />}
                      </span>
                    </button>
                  );
                })}
              </div>
            </>
          )}

          {/* 第 2 步：工时账实核定 */}
          {step === 2 && (
            <>
              <div className="itei-wizard-section-head">
                <h3 className="itei-wizard-section-title">01 八类工时账实汇总</h3>
                <span className="itei-wizard-section-hint">按百分之一天整数精确核算，零舍入漂移</span>
              </div>

              <div className="itei-q-table-wrap">
                <table className="itei-q-table">
                  <thead>
                    <tr>
                      <th>业务类别</th>
                      <th className="is-num">账面值（天）</th>
                      <th className="is-num">分项值（天）</th>
                      <th className="is-num">账实差额（天）</th>
                      <th className="is-num">当前核定值（天）</th>
                    </tr>
                  </thead>
                  <tbody>
                    {categorySummaries.map((cat) => (
                      <tr key={cat.categoryId}>
                        <td>{cat.fullLabel}</td>
                        <td className="is-num">{formatCentiDays(cat.reportedCentiDays)}</td>
                        <td className="is-num">
                          {cat.itemizedCentiDays === null
                            ? '未标分项'
                            : formatCentiDays(cat.itemizedCentiDays)}
                        </td>
                        <td className="is-num">
                          {cat.itemizedCentiDays === null
                            ? '—'
                            : formatSignedCentiDays(cat.deltaCentiDays)}
                        </td>
                        <td className="is-num">{formatCentiDays(cat.reconciledCentiDays)}</td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot>
                    <tr>
                      <td>全年合计</td>
                      <td className="is-num">{formatCentiDays(totalReportedCentiDays)}</td>
                      <td className="is-num">—</td>
                      <td className="is-num">
                        {formatSignedCentiDays(totalReconciledCentiDays - totalReportedCentiDays)}
                      </td>
                      <td className="is-num">{formatCentiDays(totalReconciledCentiDays)}</td>
                    </tr>
                  </tfoot>
                </table>
              </div>

              <div className="itei-wizard-section-head">
                <h3 className="itei-wizard-section-title">
                  02 工时异常与残片核定（{hoursArbitrations.length} 项）
                </h3>
                <span className="itei-wizard-section-hint">
                  冲突默认保高，空文工时默认计入；点选后即时重算
                </span>
              </div>

              {hoursArbitrations.length === 0 ? (
                <div className="itei-q-banner itei-q-banner-success" role="status">
                  <div className="itei-q-banner-main">
                    <IconCircleCheck size={16} stroke={1.75} className="itei-q-banner-icon" aria-hidden="true" />
                    <div className="itei-q-banner-content">
                      当前年度未检测到工时冲突、空文工时或疑似残片，可直接点击“下一步”。
                    </div>
                  </div>
                </div>
              ) : (
                <div className="itei-arb-list">
                  {hoursArbitrations.map((arb) => (
                    <article key={arb.id} className="itei-arb-card">
                      <div className="itei-arb-head">
                        <h4 className="itei-arb-title">{arb.title}</h4>
                        <span className="itei-q-badge itei-q-badge-warning">
                          {getArbitrationKindLabel(arb.kind)}
                        </span>
                      </div>
                      <p className="itei-arb-summary">{arb.summary}</p>
                      {arb.evidenceQuotes.length > 0 && (
                        <ul className="itei-arb-quotes">
                          {arb.evidenceQuotes.map((quote, idx) => (
                            <li key={idx}>{quote}</li>
                          ))}
                        </ul>
                      )}
                      <div className="itei-arb-options" role="radiogroup" aria-label={arb.title}>
                        {arb.options.map((opt) => {
                          const isSelected = arb.selectedOptionId === opt.optionId;
                          const isRec = arb.recommendedOptionId === opt.optionId;
                          return (
                            <button
                              key={opt.optionId}
                              type="button"
                              role="radio"
                              aria-checked={isSelected}
                              className={`itei-q-btn itei-q-btn-sm${
                                isSelected ? ' itei-q-btn-primary' : ''
                              }`}
                              title={opt.description}
                              onClick={() => onSelectArbitrationOption(arb.id, opt.optionId)}
                            >
                              {isSelected && <IconCheck size={13} stroke={2} aria-hidden="true" />}
                              {opt.label}
                              {isRec ? '（推荐）' : ''}
                            </button>
                          );
                        })}
                      </div>
                    </article>
                  ))}
                </div>
              )}
            </>
          )}

          {/* 第 3 步：专名异写归拢 */}
          {step === 3 && (
            <>
              <div className="itei-wizard-section-head">
                <h3 className="itei-wizard-section-title">
                  专名异写候选归拢（{mergeCandidates.length} 项）
                </h3>
                <span className="itei-wizard-section-hint">
                  已预选无歧义高置信项；竞争锚点仅可单选其一，硬冲突项禁选
                </span>
              </div>

              <div className="itei-q-banner itei-q-banner-info" role="note">
                <div className="itei-q-banner-main">
                  <IconInfoCircle size={16} stroke={1.75} className="itei-q-banner-icon" aria-hidden="true" />
                  <div className="itei-q-banner-content">
                    仅展示具有明确专名证据的候选合并项；无明确专名的日常散活不列入归拢，每条独立保留。
                  </div>
                </div>
              </div>

              {mergeCandidates.length === 0 ? (
                <div className="itei-q-banner itei-q-banner-success" role="status">
                  <div className="itei-q-banner-main">
                    <IconCircleCheck size={16} stroke={1.75} className="itei-q-banner-icon" aria-hidden="true" />
                    <div className="itei-q-banner-content">
                      未发现需要确认的专名异写候选，可直接点击“下一步”。
                    </div>
                  </div>
                </div>
              ) : (
                <div className="itei-arb-list">
                  {mergeCandidates.map((cand) => {
                    const isAdopted = adoptedSet.has(cand.candidateId);
                    const isAmbiguous = cand.isAmbiguousCompetingAnchor;
                    const hasHardConflict = !isAmbiguous && cand.conflictReasons.length > 0;
                    const isBlocked = !isAdopted && blockedCandidateIds.has(cand.candidateId);
                    const isDisabled = isBlocked || (!isAdopted && hasHardConflict);
                    const months = extractMonthsFromCandidate(cand);
                    const cls = [
                      'itei-arb-card',
                      isAdopted && 'is-selected',
                      (hasHardConflict || isAmbiguous) && !isAdopted && 'is-conflict',
                      isDisabled && 'is-disabled',
                    ]
                      .filter(Boolean)
                      .join(' ');

                    return (
                      <article key={cand.candidateId} className={cls}>
                        <div className="itei-arb-head">
                          <div className="itei-merge-pair">
                            <IconGitMerge size={16} stroke={1.75} aria-hidden="true" />
                            <span className="itei-merge-term">{cand.leftLabel}</span>
                            <span>→</span>
                            <span className="itei-merge-term">{cand.rightLabel}</span>
                            <span className="itei-wizard-section-hint">
                              规范名：{cand.recommendedCanonicalName}
                            </span>
                          </div>

                          <div className="itei-arb-options">
                            {cand.highConfidencePrecheck && !hasHardConflict && !isAmbiguous && (
                              <span className="itei-q-badge itei-q-badge-success">高置信推荐</span>
                            )}
                            {hasHardConflict && (
                              <span className="itei-q-badge itei-q-badge-warning">硬冲突禁选</span>
                            )}
                            {isAmbiguous && (
                              <span className="itei-q-badge itei-q-badge-warning">
                                竞争锚点（只选其一）
                              </span>
                            )}
                            {isBlocked && (
                              <span className="itei-q-badge itei-q-badge-warning">与已选建议互斥</span>
                            )}
                            <span className="itei-q-badge itei-q-tabular">
                              {months.length > 0 ? `涉及 ${months.join('、')} 月` : '跨月候选'}
                            </span>
                          </div>
                        </div>

                        <p className="itei-arb-summary">依据：{cand.rationale}</p>

                        {cand.conflictReasons.length > 0 && (
                          <p className="itei-month-note">
                            {hasHardConflict ? '冲突提示：' : '互斥提示：'}
                            {cand.conflictReasons.join('；')}
                          </p>
                        )}

                        {cand.evidenceQuotes.length > 0 && (
                          <ul className="itei-arb-quotes">
                            {cand.evidenceQuotes.map((quote, idx) => (
                              <li key={idx}>{quote}</li>
                            ))}
                          </ul>
                        )}

                        <div className="itei-arb-options">
                          <button
                            type="button"
                            role="checkbox"
                            aria-checked={isAdopted}
                            disabled={isDisabled}
                            className={`itei-q-btn itei-q-btn-sm${
                              isAdopted ? ' itei-q-btn-primary' : ''
                            }`}
                            onClick={() => onToggleMergeCandidate(cand.candidateId, !isAdopted)}
                          >
                            {isAdopted && <IconCheck size={13} stroke={2} aria-hidden="true" />}
                            {isAdopted
                              ? '已选定归拢'
                              : hasHardConflict
                                ? '硬冲突禁选'
                                : isBlocked
                                  ? '互斥禁选'
                                  : '采纳归拢'}
                          </button>
                        </div>
                      </article>
                    );
                  })}
                </div>
              )}
            </>
          )}

          {/* 第 4 步：标志性成果 */}
          {step === 4 && (
            <>
              <div className="itei-wizard-section-head">
                <h3 className="itei-wizard-section-title">点选标志性成果（代表作）</h3>
                <span className="itei-q-badge itei-q-badge-info itei-q-tabular">
                  <IconAward size={12} stroke={1.75} aria-hidden="true" />
                  {flagshipCount === 0
                    ? '暂无候选（可空选继续）'
                    : `已选 ${validSelectedFlagshipIds.length} 项（需选 ${minFlagships}–${maxFlagships} 项）`}
                </span>
              </div>

              {invalidatedFlagshipWarnings.length > 0 && (
                <div className="itei-q-banner itei-q-banner-warning" role="status">
                  <div className="itei-q-banner-main">
                    <IconAlertTriangle size={16} stroke={1.75} className="itei-q-banner-icon" aria-hidden="true" />
                    <div className="itei-q-banner-content">
                      <p className="itei-q-banner-title">部分原已选成果已因前序调整失效</p>
                      <p className="itei-q-banner-desc">
                        {invalidatedFlagshipWarnings.join('；')}
                      </p>
                    </div>
                  </div>
                </div>
              )}

              {flagshipCount === 0 ? (
                <div className="itei-q-banner itei-q-banner-info" role="status">
                  <div className="itei-q-banner-main">
                    <IconInfoCircle size={16} stroke={1.75} className="itei-q-banner-icon" aria-hidden="true" />
                    <div className="itei-q-banner-content">
                      当前暂无推荐标志性成果候选，允许空选直接进入下一步。
                    </div>
                  </div>
                </div>
              ) : (
                <div className="itei-choice-grid cols-2" role="group" aria-label="标志性成果候选">
                  {displayedFlagships.map((proj) => {
                    const selectedIndex = validSelectedFlagshipIds.indexOf(proj.projectId);
                    const isSelected = selectedIndex >= 0;
                    const isDisabled = !isSelected && validSelectedFlagshipIds.length >= maxFlagships;
                    return (
                      <button
                        key={proj.projectId}
                        type="button"
                        role="checkbox"
                        aria-checked={isSelected}
                        disabled={isDisabled}
                        className={`itei-choice-card${isSelected ? ' is-selected' : ''}`}
                        onClick={() => handleToggleFlagship(proj.projectId)}
                      >
                        <span className="itei-choice-card-top">
                          <span className="itei-choice-card-title">
                            {proj.shortCode ? `【${proj.shortCode}】` : ''}
                            {proj.canonicalName}
                          </span>
                          <span className="itei-q-badge itei-q-tabular">
                            {isSelected ? `第 ${selectedIndex + 1} 项` : `${formatCentiDays(proj.reconciledCentiDays)} 天`}
                          </span>
                        </span>
                        <span className="itei-choice-card-desc itei-q-tabular">
                          {proj.categoryName ? `${proj.categoryName} · ` : ''}
                          活跃月份：{proj.activeMonths.length > 0 ? `${proj.activeMonths.join('、')} 月` : '无'}
                          {proj.phaseSummary ? ` · ${proj.phaseSummary}` : ''}
                        </span>
                        {proj.highlightSummary && (
                          <span className="itei-choice-card-desc">{proj.highlightSummary}</span>
                        )}
                      </button>
                    );
                  })}
                </div>
              )}
            </>
          )}

          {/* 第 5 步：汇报风格与方针 */}
          {step === 5 && (
            <>
              <div className="itei-wizard-section-head">
                <h3 className="itei-wizard-section-title">01 岗位侧重</h3>
                <span className="itei-wizard-section-hint">调整总体概述的叙述顺序与重心</span>
              </div>
              <div className="itei-choice-grid cols-4" role="radiogroup" aria-label="岗位侧重">
                {ROLE_FOCUS_OPTIONS.map((opt) => {
                  const selected = selections.roleFocus === opt.value;
                  return (
                    <button
                      key={opt.value}
                      type="button"
                      role="radio"
                      aria-checked={selected}
                      className={`itei-choice-card${selected ? ' is-selected' : ''}`}
                      onClick={() => onChangeSelections({ ...selections, roleFocus: opt.value })}
                    >
                      <span className="itei-choice-card-top">
                        <span className="itei-choice-card-title">{opt.label}</span>
                        {selected && <IconCheck size={15} stroke={2} aria-hidden="true" />}
                      </span>
                      <span className="itei-choice-card-desc">{opt.description}</span>
                    </button>
                  );
                })}
              </div>

              <div className="itei-wizard-section-head">
                <h3 className="itei-wizard-section-title">02 正文详略</h3>
                <span className="itei-wizard-section-hint">三档均保留全部独立事项与精确核定工时</span>
              </div>
              <div className="itei-choice-grid" role="radiogroup" aria-label="正文详略">
                {PROSE_VERBOSITY_OPTIONS.map((opt) => {
                  const selected = selections.proseVerbosity === opt.value;
                  return (
                    <button
                      key={opt.value}
                      type="button"
                      role="radio"
                      aria-checked={selected}
                      className={`itei-choice-card${selected ? ' is-selected' : ''}`}
                      onClick={() =>
                        onChangeSelections({ ...selections, proseVerbosity: opt.value })
                      }
                    >
                      <span className="itei-choice-card-top">
                        <span className="itei-choice-card-title">{opt.label}</span>
                        {selected && <IconCheck size={15} stroke={2} aria-hidden="true" />}
                      </span>
                      <span className="itei-choice-card-desc">{opt.description}</span>
                    </button>
                  );
                })}
              </div>

              <div className="itei-wizard-section-head">
                <h3 className="itei-wizard-section-title">03 PPT 密度</h3>
                <span className="itei-wizard-section-hint">两档均严格按定稿顺序动态分页，不截尾</span>
              </div>
              <div className="itei-choice-grid cols-2" role="radiogroup" aria-label="PPT 密度">
                {PPT_DENSITY_OPTIONS.map((opt) => {
                  const selected = selections.pptDensity === opt.value;
                  return (
                    <button
                      key={opt.value}
                      type="button"
                      role="radio"
                      aria-checked={selected}
                      className={`itei-choice-card${selected ? ' is-selected' : ''}`}
                      onClick={() => onChangeSelections({ ...selections, pptDensity: opt.value })}
                    >
                      <span className="itei-choice-card-top">
                        <span className="itei-choice-card-title">{opt.label}</span>
                        {selected && <IconCheck size={15} stroke={2} aria-hidden="true" />}
                      </span>
                      <span className="itei-choice-card-desc">{opt.description}</span>
                    </button>
                  );
                })}
              </div>

              <div className="itei-wizard-section-head">
                <h3 className="itei-wizard-section-title">04 自我评价标签（可多选）</h3>
                <span className="itei-wizard-section-hint">仅影响自评与努力方向措辞</span>
              </div>
              <div className="itei-choice-grid cols-4" role="group" aria-label="自我评价标签">
                {SELF_EVAL_TAG_OPTIONS.map((opt) => {
                  const selected = selections.selfEvalTags.includes(opt.value);
                  return (
                    <button
                      key={opt.value}
                      type="button"
                      role="checkbox"
                      aria-checked={selected}
                      className={`itei-choice-card${selected ? ' is-selected' : ''}`}
                      onClick={() => handleToggleSelfEvalTag(opt.value)}
                    >
                      <span className="itei-choice-card-top">
                        <span className="itei-choice-card-title">{opt.label}</span>
                        {selected && <IconCheck size={15} stroke={2} aria-hidden="true" />}
                      </span>
                      <span className="itei-choice-card-desc">{opt.description}</span>
                    </button>
                  );
                })}
              </div>

              <div className="itei-wizard-section-head">
                <h3 className="itei-wizard-section-title">05 来年十六字方针（三选一）</h3>
                <span className="itei-wizard-section-hint">同步写入 Word 来年方向与 PPT 末页</span>
              </div>
              <div className="itei-wizard-motto-list" role="radiogroup" aria-label="来年十六字方针">
                {NEXT_YEAR_MOTTOS.map((motto) => {
                  const selected = selections.nextYearMotto === motto;
                  return (
                    <button
                      key={motto}
                      type="button"
                      role="radio"
                      aria-checked={selected}
                      className={`itei-wizard-motto-btn${selected ? ' is-selected' : ''}`}
                      onClick={() =>
                        onChangeSelections({ ...selections, nextYearMotto: motto })
                      }
                    >
                      <span>{motto}</span>
                      {selected && <IconCircleCheck size={18} stroke={1.75} aria-hidden="true" />}
                    </button>
                  );
                })}
              </div>
            </>
          )}
        </div>

        {/* 底部操作栏 */}
        <div className="itei-wizard-foot">
          <div className="itei-wizard-foot-group">
            <button
              type="button"
              className="itei-q-btn"
              disabled={step === 1 || isFinalizing}
              onClick={handlePrevStep}
            >
              <IconArrowLeft size={16} stroke={1.75} aria-hidden="true" />
              上一步
            </button>
            <span className="itei-wizard-section-hint itei-q-tabular">
              第 {step} / 5 步
            </span>
          </div>

          <div className="itei-wizard-foot-group">
            <button
              type="button"
              className="itei-q-btn"
              disabled={isFinalizing}
              onClick={onCollapse}
            >
              稍后继续
            </button>
            {step < 5 ? (
              <button
                type="button"
                className="itei-q-btn itei-q-btn-primary"
                disabled={!canGoNext}
                onClick={handleNextStep}
              >
                下一步
                <IconArrowRight size={16} stroke={1.75} aria-hidden="true" />
              </button>
            ) : (
              <button
                type="button"
                className="itei-q-btn itei-q-btn-primary"
                disabled={isFinalizing}
                onClick={handleFinalizeClick}
              >
                {isFinalizing ? (
                  <IconLoader2 size={16} stroke={1.75} aria-hidden="true" />
                ) : (
                  <IconCircleCheck size={16} stroke={1.75} aria-hidden="true" />
                )}
                {isFinalizing ? '正在正式生成...' : '正式生成'}
              </button>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}
