import React, { useState } from 'react';
import {
  IconAlertCircle,
  IconAlertTriangle,
  IconArrowLeft,
  IconArrowRight,
  IconArrowsExchange,
  IconCheck,
  IconClockExclamation,
  IconFilter,
  IconGitMerge,
  IconScale,
  IconScissors,
} from '@tabler/icons-react';
import {
  ITEI_CATEGORY_MAP,
  type ArbitrationItem,
  type ArbitrationKind,
  type ITEICategoryId,
} from '../core/contract';

export interface StepArbitrationDeskProps {
  arbitrations: ArbitrationItem[];
  categoriesSummary: Array<{
    categoryId: ITEICategoryId;
    name: string;
    reportedDays: number;
    reconciledDays: number;
  }>;
  totalAnnualDays: number;
  onSelectOption: (arbitrationId: string, optionId: string) => void;
  onAcceptAllRecommended: () => void;
  onBack: () => void;
  onProceedToPreview: () => void;
}

type FilterTabKey =
  | 'ALL'
  | 'HOURS_CONFLICT_GROUP'
  | 'ENTITY_MERGE'
  | 'CATEGORY_DRIFT'
  | 'FRAGMENT_DISCARD'
  | 'PHASE_REGRESSION';

interface FilterTabDef {
  key: FilterTabKey;
  label: string;
  matches: (kind: ArbitrationKind) => boolean;
}

const BASE_FILTER_TABS: readonly FilterTabDef[] = [
  {
    key: 'ALL',
    label: '全部',
    matches: () => true,
  },
  {
    key: 'HOURS_CONFLICT_GROUP',
    label: '工时账实冲突',
    matches: (kind) =>
      kind === 'HOURS_CONFLICT' || kind === 'PHANTOM_HOURS_CONFIRM',
  },
  {
    key: 'ENTITY_MERGE',
    label: '跨月更名归并',
    matches: (kind) => kind === 'ENTITY_MERGE',
  },
  {
    key: 'CATEGORY_DRIFT',
    label: '跨类别游移',
    matches: (kind) => kind === 'CATEGORY_DRIFT',
  },
  {
    key: 'FRAGMENT_DISCARD',
    label: '残缺废片',
    matches: (kind) => kind === 'FRAGMENT_DISCARD',
  },
];

const PHASE_REGRESSION_TAB: FilterTabDef = {
  key: 'PHASE_REGRESSION',
  label: '阶段回退确认',
  matches: (kind) => kind === 'PHASE_REGRESSION',
};

function roundDays(val: number): number {
  return Math.round(val * 100) / 100;
}

function formatDays(val: number): string {
  const rounded = roundDays(val);
  return Number.isInteger(rounded) ? String(rounded) : rounded.toFixed(1);
}

function formatSignedDays(val: number): string {
  const rounded = roundDays(val);
  if (Math.abs(rounded) < 1e-6) {
    return '0';
  }
  const prefix = rounded > 0 ? '+' : '';
  return `${prefix}${formatDays(rounded)}`;
}

function getKindMeta(kind: ArbitrationKind): {
  label: string;
  badgeClass: string;
  icon: JSX.Element;
} {
  switch (kind) {
    case 'HOURS_CONFLICT':
      return {
        label: '工时账实冲突',
        badgeClass: 'itei-badge itei-badge-warn',
        icon: <IconClockExclamation size={14} stroke={2} aria-hidden="true" />,
      };
    case 'PHANTOM_HOURS_CONFIRM':
      return {
        label: '无文本工时确认',
        badgeClass: 'itei-badge itei-badge-warn',
        icon: <IconClockExclamation size={14} stroke={2} aria-hidden="true" />,
      };
    case 'ENTITY_MERGE':
      return {
        label: '跨月更名归并',
        badgeClass: 'itei-badge itei-badge-info',
        icon: <IconGitMerge size={14} stroke={2} aria-hidden="true" />,
      };
    case 'CATEGORY_DRIFT':
      return {
        label: '跨类别游移',
        badgeClass: 'itei-badge itei-badge-info',
        icon: <IconArrowsExchange size={14} stroke={2} aria-hidden="true" />,
      };
    case 'FRAGMENT_DISCARD':
      return {
        label: '残缺废片',
        badgeClass: 'itei-badge itei-badge-warn',
        icon: <IconScissors size={14} stroke={2} aria-hidden="true" />,
      };
    case 'PHASE_REGRESSION':
      return {
        label: '阶段回退确认',
        badgeClass: 'itei-badge itei-badge-warn',
        icon: <IconAlertTriangle size={14} stroke={2} aria-hidden="true" />,
      };
  }
}

export function StepArbitrationDesk(
  props: StepArbitrationDeskProps,
): JSX.Element {
  const {
    arbitrations,
    categoriesSummary,
    totalAnnualDays,
    onSelectOption,
    onAcceptAllRecommended,
    onBack,
    onProceedToPreview,
  } = props;

  const [activeTab, setActiveTab] = useState<FilterTabKey>('ALL');

  const reportedSum = roundDays(
    categoriesSummary.reduce((acc, row) => acc + row.reportedDays, 0),
  );
  const reconciledSum = roundDays(
    categoriesSummary.reduce((acc, row) => acc + row.reconciledDays, 0),
  );
  const isConserved = Math.abs(reconciledSum - totalAnnualDays) < 1e-6;

  const recommendedCount = arbitrations.filter(
    (item) => item.selectedOptionId === item.recommendedOptionId,
  ).length;

  const hasPhaseRegression = arbitrations.some(
    (item) => item.kind === 'PHASE_REGRESSION',
  );
  const filterTabs: FilterTabDef[] = hasPhaseRegression
    ? [...BASE_FILTER_TABS, PHASE_REGRESSION_TAB]
    : [...BASE_FILTER_TABS];

  const currentTabDef =
    filterTabs.find((t) => t.key === activeTab) ?? filterTabs[0];
  const filteredArbitrations = arbitrations.filter((item) =>
    currentTabDef.matches(item.kind),
  );

  return (
    <section
      className="itei-step-panel itei-step-arbitration"
      aria-label="02 语义消歧与工时仲裁"
    >
      <div className="itei-toolbar-row">
        <div className="itei-toolbar-actions">
          <button
            type="button"
            className="itei-btn-secondary"
            onClick={onBack}
          >
            <IconArrowLeft size={15} stroke={2} aria-hidden="true" />
            <span>返回月报导入与元数据补录</span>
          </button>
        </div>
        <div className="itei-toolbar-actions">
          <button
            type="button"
            className="itei-btn-secondary"
            onClick={onAcceptAllRecommended}
            disabled={arbitrations.length === 0}
          >
            <IconScale size={15} stroke={2} aria-hidden="true" />
            <span>全部采用推荐裁决</span>
          </button>
          <button
            type="button"
            className="itei-btn-primary"
            onClick={onProceedToPreview}
          >
            <span>进入修订溯源预览与三端导出</span>
            <IconArrowRight size={15} stroke={2} aria-hidden="true" />
          </button>
        </div>
      </div>

      <div className="itei-kpi-row" role="region" aria-label="全年工作量核定指标">
        <div className="itei-kpi-tile">
          <div className="itei-kpi-label">核定全年总工作量</div>
          <div className="itei-kpi-value">{formatDays(totalAnnualDays)} 天</div>
          <div>
            {isConserved ? (
              <span className="itei-badge itei-badge-info">
                <IconCheck size={13} stroke={2} aria-hidden="true" />
                <span>
                  已核定：八大类核定加总 {formatDays(reconciledSum)} 天（100% 算术守恒）
                </span>
              </span>
            ) : (
              <span className="itei-badge itei-badge-warn">
                <IconAlertCircle size={13} stroke={2} aria-hidden="true" />
                <span>
                  错误：分类核定加总 {formatDays(reconciledSum)} 天与全年总计不一致
                </span>
              </span>
            )}
          </div>
        </div>

        <div className="itei-kpi-tile">
          <div className="itei-kpi-label">月报 C 列账面累计数</div>
          <div className="itei-kpi-value">{formatDays(reportedSum)} 天</div>
          <div className="itei-kpi-label">
            账实核定净差额：{formatSignedDays(totalAnnualDays - reportedSum)} 天
          </div>
        </div>

        <div className="itei-kpi-tile">
          <div className="itei-kpi-label">跨月消歧与工时仲裁事项</div>
          <div className="itei-kpi-value">{arbitrations.length} 项</div>
          <div className="itei-kpi-label">
            已采用系统推荐裁决：{recommendedCount} / {arbitrations.length} 项
          </div>
        </div>
      </div>

      <div className="itei-card">
        <h2 className="itei-section-title">
          一、八大业务分类核定工作量与算术守恒对照表
        </h2>
        <table className="itei-table" aria-label="八大业务分类核定工作量对照表">
          <thead>
            <tr>
              <th>业务分类</th>
              <th>月报账面小计（天）</th>
              <th>核定工作量（天）</th>
              <th>核定调整量（天）</th>
              <th>守恒状态</th>
            </tr>
          </thead>
          <tbody>
            {categoriesSummary.map((cat) => {
              const delta = roundDays(cat.reconciledDays - cat.reportedDays);
              const fullLabel =
                ITEI_CATEGORY_MAP[cat.categoryId]?.fullLabel ??
                `（${cat.categoryId}）${cat.name}`;
              return (
                <tr key={cat.categoryId}>
                  <td>{fullLabel}</td>
                  <td>{formatDays(cat.reportedDays)}</td>
                  <td>{formatDays(cat.reconciledDays)}</td>
                  <td>{formatSignedDays(delta)}</td>
                  <td>
                    {Math.abs(delta) < 1e-6 ? (
                      <span className="itei-badge">已核定（账实一致）</span>
                    ) : (
                      <span className="itei-badge itei-badge-info">
                        已核定（经仲裁归口）
                      </span>
                    )}
                  </td>
                </tr>
              );
            })}
          </tbody>
          <tfoot>
            <tr>
              <th>全年八大类合计</th>
              <th>{formatDays(reportedSum)}</th>
              <th>{formatDays(reconciledSum)}</th>
              <th>{formatSignedDays(reconciledSum - reportedSum)}</th>
              <th>
                {isConserved ? (
                  <span className="itei-badge itei-badge-info">
                    已核定：恒等于全年总工时 {formatDays(totalAnnualDays)} 天
                  </span>
                ) : (
                  <span className="itei-badge itei-badge-warn">
                    错误：总工时未闭合
                  </span>
                )}
              </th>
            </tr>
          </tfoot>
        </table>
      </div>

      <div className="itei-card">
        <div className="itei-section-header">
          <span>二、跨月语义消歧与账实工时仲裁列表</span>
        </div>

        <div
          className="itei-toolbar-actions"
          role="tablist"
          aria-label="按仲裁事项类型筛选"
        >
          {filterTabs.map((tab) => {
            const count = arbitrations.filter((a) => tab.matches(a.kind)).length;
            const isSelected = currentTabDef.key === tab.key;
            return (
              <button
                key={tab.key}
                type="button"
                role="tab"
                aria-selected={isSelected}
                className={isSelected ? 'itei-btn-primary' : 'itei-btn'}
                onClick={() => setActiveTab(tab.key)}
              >
                <IconFilter size={14} stroke={2} aria-hidden="true" />
                <span>
                  {tab.label}（{count}）
                </span>
              </button>
            );
          })}
        </div>

        {filteredArbitrations.length === 0 ? (
          <div className="itei-arb-item">
            <IconCheck size={16} stroke={2} aria-hidden="true" />{' '}
            <span>当前筛选类别下无待核定仲裁事项。</span>
          </div>
        ) : (
          <div className="itei-arb-list">
            {filteredArbitrations.map((item) => {
              const kindMeta = getKindMeta(item.kind);
              const isUsingRecommended =
                item.selectedOptionId === item.recommendedOptionId;
              const categoryLabel = item.categoryId
                ? ITEI_CATEGORY_MAP[item.categoryId]?.fullLabel
                : null;

              return (
                <article
                  key={item.id}
                  data-testid={`arb-item-${item.id}`}
                  className="itei-arb-item"
                >
                  <div className="itei-toolbar-actions">
                    <span className={kindMeta.badgeClass}>
                      {kindMeta.icon}
                      <span>{kindMeta.label}</span>
                    </span>
                    {item.month ? (
                      <span className="itei-prov-chip">{item.month}月</span>
                    ) : null}
                    {categoryLabel ? (
                      <span className="itei-prov-chip">{categoryLabel}</span>
                    ) : null}
                    <span className="itei-tag">
                      置信度 {Math.round(item.confidence * 100)}%
                    </span>
                    {isUsingRecommended ? (
                      <span className="itei-badge itei-badge-info">
                        <IconCheck size={13} stroke={2} aria-hidden="true" />
                        <span>已核定：采用推荐裁决</span>
                      </span>
                    ) : (
                      <span className="itei-badge itei-badge-warn">
                        <IconAlertTriangle size={13} stroke={2} aria-hidden="true" />
                        <span>已核定：人工指定裁决</span>
                      </span>
                    )}
                  </div>

                  <h3>{item.title}</h3>
                  <p>{item.summary}</p>

                  {item.evidenceQuotes.length > 0 ? (
                    <div className="itei-arb-evidence">
                      <div className="itei-label">
                        源月报证据摘录
                        {item.evidenceSpans.length > 0
                          ? `（溯源标识：${item.evidenceSpans.join('、')}）`
                          : ''}
                      </div>
                      <ul>
                        {item.evidenceQuotes.map((quote, qIdx) => (
                          <li key={`${item.id}-q-${qIdx}`}>{quote}</li>
                        ))}
                      </ul>
                    </div>
                  ) : null}

                  <div
                    className="itei-arb-options"
                    role="radiogroup"
                    aria-label={item.title}
                  >
                    {item.options.map((opt) => {
                      const isSelected = item.selectedOptionId === opt.optionId;
                      const isRecommended =
                        item.recommendedOptionId === opt.optionId;

                      return (
                        <label
                          key={opt.optionId}
                          className={`itei-arb-option ${isSelected ? 'is-selected' : ''}`.trim()}
                        >
                          <input
                            type="radio"
                            name={`arb-${item.id}`}
                            value={opt.optionId}
                            checked={isSelected}
                            onChange={() => onSelectOption(item.id, opt.optionId)}
                          />
                          <div>
                            <div>
                              <strong>{opt.label}</strong>{' '}
                              {isRecommended ? (
                                <span className="itei-badge itei-badge-info">
                                  推荐裁决
                                </span>
                              ) : null}
                            </div>
                            <div>{opt.description}</div>
                          </div>
                        </label>
                      );
                    })}
                  </div>
                </article>
              );
            })}
          </div>
        )}
      </div>
    </section>
  );
}
