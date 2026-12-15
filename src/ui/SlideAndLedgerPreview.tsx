import React, { useEffect, useMemo, useState } from 'react';
import { IconChevronLeft, IconChevronRight } from '@tabler/icons-react';
import iteiLogoUrl from '../../design/itei/assets/Logo/itei-logo.png';
import {
  ITEI_CATEGORIES,
  ITEI_CATEGORY_MAP,
  resolveActiveSegmentText,
  type CanonicalAnnualLedger,
} from '../core/contract';
import {
  formatDaysValue,
  getAnomalyTypeLabel,
  getArbitrationKindLabel,
} from './labels';

export function ExcelLedgerInlinePreview(props: { ledger: CanonicalAnnualLedger }): JSX.Element {
  const { ledger } = props;
  const [sheetTab, setSheetTab] = useState<1 | 2 | 3 | 4>(1);

  return (
    <div className="itei-subview-body" aria-label="年度总结工作簿在线预览">
      <div className="itei-subtabs" role="tablist" aria-label="Excel 工作表切换">
        <button
          type="button"
          role="tab"
          aria-selected={sheetTab === 1}
          className={`itei-subtab ${sheetTab === 1 ? 'is-active' : ''}`.trim()}
          onClick={() => setSheetTab(1)}
        >
          表 1 · 年度工作分类汇总
        </button>
        <button
          type="button"
          role="tab"
          aria-selected={sheetTab === 2}
          className={`itei-subtab ${sheetTab === 2 ? 'is-active' : ''}`.trim()}
          onClick={() => setSheetTab(2)}
        >
          表 2 · 项目全周期演进矩阵
        </button>
        <button
          type="button"
          role="tab"
          aria-selected={sheetTab === 3}
          className={`itei-subtab ${sheetTab === 3 ? 'is-active' : ''}`.trim()}
          onClick={() => setSheetTab(3)}
        >
          表 3 · 标志性成果与项目台账
        </button>
        <button
          type="button"
          role="tab"
          aria-selected={sheetTab === 4}
          className={`itei-subtab ${sheetTab === 4 ? 'is-active' : ''}`.trim()}
          onClick={() => setSheetTab(4)}
        >
          表 4 · 工时核对与异常记录
        </button>
      </div>

      {sheetTab === 1 ? (
        <div className="itei-scroll-x">
          <table className="itei-table">
            <thead>
              <tr>
                <th>业务分类</th>
                <th>归并后年度工作内容</th>
                <th className="is-num">账面累计（天）</th>
                <th className="is-num">分项累计（天）</th>
                <th className="is-num">核定工时（天）</th>
              </tr>
            </thead>
            <tbody>
              {ITEI_CATEGORIES.map((cat) => {
                const cl = ledger.categories[cat.id];
                const segs = ledger.document.categorySegments[cat.id] ?? [];
                return (
                  <tr key={cat.id}>
                    <td>
                      <strong>{cat.fullLabel}</strong>
                    </td>
                    <td>
                      {segs.length === 0
                        ? '—'
                        : segs
                            .map((s) => `${s.titlePrefix}${resolveActiveSegmentText(s)}`)
                            .join(' ')}
                    </td>
                    <td className="is-num">{formatDaysValue(cl.reportedDaysSum)}</td>
                    <td className="is-num">{formatDaysValue(cl.itemizedDaysSum)}</td>
                    <td className="is-num">
                      <strong>{formatDaysValue(cl.reconciledDays)}</strong>
                    </td>
                  </tr>
                );
              })}
            </tbody>
            <tfoot>
              <tr>
                <th>合计（导出后自动带求和公式）</th>
                <th>覆盖月份：{ledger.coveredMonths.map((m) => `${m} 月`).join('、')}</th>
                <th className="is-num">
                  {formatDaysValue(
                    ITEI_CATEGORIES.reduce((s, c) => s + ledger.categories[c.id].reportedDaysSum, 0),
                  )}
                </th>
                <th className="is-num">
                  {formatDaysValue(
                    ITEI_CATEGORIES.reduce((s, c) => s + ledger.categories[c.id].itemizedDaysSum, 0),
                  )}
                </th>
                <th className="is-num">{formatDaysValue(ledger.totalAnnualDays)}</th>
              </tr>
            </tfoot>
          </table>
        </div>
      ) : null}

      {sheetTab === 2 ? (
        <div className="itei-scroll-x">
          <table className="itei-table itei-table-dense">
            <thead>
              <tr>
                <th>类别</th>
                <th>规范项目名称</th>
                <th>阶段演进</th>
                {[1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12].map((m) => (
                  <th key={m}>{m} 月</th>
                ))}
                <th className="is-num">累计（天）</th>
              </tr>
            </thead>
            <tbody>
              {ledger.projects.map((p) => (
                <tr key={p.projectId}>
                  <td>{ITEI_CATEGORY_MAP[p.categoryId].name}</td>
                  <td>
                    <strong>{p.canonicalName}</strong>
                  </td>
                  <td>
                    {p.startPhase} → {p.currentPhase}
                  </td>
                  {[1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12].map((m) => {
                    const cell = p.monthlyMatrix[m];
                    return (
                      <td
                        key={m}
                        className={cell?.active ? 'itei-heat-active' : 'itei-heat-empty'}
                        title={cell?.active ? cell.summaryText : ''}
                      >
                        {cell?.active
                          ? `${cell.phase?.slice(0, 2) ?? '推进'} (${formatDaysValue(cell.allocatedDays)})`
                          : '—'}
                      </td>
                    );
                  })}
                  <td className="is-num">
                    <strong>{formatDaysValue(p.totalDays)}</strong>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      ) : null}

      {sheetTab === 3 ? (
        <div>
          <div className="itei-flagship-summary">
            <p>
              <strong>支撑类标志性成果：</strong>
              {ledger.document.flagshipSupportAchievements}
            </p>
            <p>
              <strong>技术类标志性成果：</strong>
              {ledger.document.flagshipTechAchievements}
            </p>
          </div>
          <div className="itei-scroll-x">
            <table className="itei-table">
              <thead>
                <tr>
                  <th>类别</th>
                  <th>项目名称</th>
                  <th>当前阶段</th>
                  <th className="is-num">投入天数</th>
                  <th>年度核心产出摘要</th>
                </tr>
              </thead>
              <tbody>
                {ledger.projects.map((p) => (
                  <tr key={p.projectId}>
                    <td>{ITEI_CATEGORY_MAP[p.categoryId].name}</td>
                    <td>
                      <strong>{p.canonicalName}</strong>
                    </td>
                    <td>{p.currentPhase}</td>
                    <td className="is-num">{formatDaysValue(p.totalDays)}</td>
                    <td>{p.finalMilestoneSummary.replace(/^[，,：:\s]+/, '')}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      ) : null}

      {sheetTab === 4 ? (
        <div className="itei-scroll-x">
          <table className="itei-table">
            <thead>
              <tr>
                <th>事项类型</th>
                <th>涉及月份</th>
                <th>事项标题 / 单元格</th>
                <th>核对详情与处理结果</th>
              </tr>
            </thead>
            <tbody>
              {ledger.arbitrations.map((arb) => {
                const chosen = arb.options.find((o) => o.optionId === arb.selectedOptionId);
                return (
                  <tr key={arb.id}>
                    <td>
                      <span className="itei-tag itei-tag-warn">
                        {getArbitrationKindLabel(arb.kind)}
                      </span>
                    </td>
                    <td>{arb.month ? `${arb.month} 月` : '跨月'}</td>
                    <td>{arb.title}</td>
                    <td>
                      {arb.summary} → <strong>已核定：{chosen?.label ?? '默认方案'}</strong>
                    </td>
                  </tr>
                );
              })}
              {ledger.anomalies.map((anom) => (
                <tr key={anom.id}>
                  <td>
                    <span className="itei-tag">{getAnomalyTypeLabel(anom.type)}</span>
                  </td>
                  <td>{anom.month ? `${anom.month} 月` : '全年'}</td>
                  <td>{anom.cellRef ?? '整表'}</td>
                  <td>{anom.message}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      ) : null}
    </div>
  );
}

interface VirtualSlide {
  id: string;
  kind: 'cover' | 'overview' | 'flagship' | 'category' | 'ending';
  title: string;
  shortLabel: string;
  subtitle?: string;
  bullets?: string[];
  tableRows?: Array<{ col1: string; col2: string; col3: string; col4: string }>;
  leftCard?: { heading: string; body: string };
  rightCard?: { heading: string; body: string };
}

export function PptxDeckInlinePreview(props: { ledger: CanonicalAnnualLedger }): JSX.Element {
  const { ledger } = props;
  const { document: doc } = ledger;

  const slides = useMemo<VirtualSlide[]>(() => {
    const list: VirtualSlide[] = [
      {
        id: 'cover',
        kind: 'cover',
        title: `${doc.coverYear} 年度工作总结述职报告`,
        shortLabel: '封面',
        subtitle: `机械工业仪器仪表综合技术经济研究所（ITEI） · ${doc.department} · ${doc.employeeName}（${doc.jobTitle}）`,
      },
      {
        id: 'overview',
        kind: 'overview',
        title: '一、年度总体概述与工作量分布',
        shortLabel: '总体概述',
        subtitle: doc.reportOverviewIntro,
        bullets: doc.reportOverviewPillars ? [doc.reportOverviewPillars] : [],
        tableRows: ITEI_CATEGORIES.map((c) => {
          const cl = ledger.categories[c.id];
          const pct =
            ledger.totalAnnualDays > 0
              ? `${((cl.reconciledDays / ledger.totalAnnualDays) * 100).toFixed(1)}%`
              : '0.0%';
          return {
            col1: c.fullLabel,
            col2: `${cl.projects.length} 项`,
            col3: `${formatDaysValue(cl.reconciledDays)} 天`,
            col4: pct,
          };
        }),
      },
      {
        id: 'flagship',
        kind: 'flagship',
        title: '二、年度标志性工作成果',
        shortLabel: '标志性成果',
        leftCard: { heading: '01 支撑类标志性成果', body: doc.flagshipSupportAchievements },
        rightCard: { heading: '02 技术类标志性成果', body: doc.flagshipTechAchievements },
      },
    ];

    for (const cat of ITEI_CATEGORIES) {
      const cl = ledger.categories[cat.id];
      if (cl.reconciledDays <= 0) continue;
      const segs = doc.categorySegments[cat.id] ?? [];
      const pageSize = 4;
      const totalPages = Math.max(1, Math.ceil(cl.projects.length / pageSize));
      for (let pIdx = 0; pIdx < totalPages; pIdx++) {
        const chunk = cl.projects.slice(pIdx * pageSize, (pIdx + 1) * pageSize);
        const pageSuffix = totalPages > 1 ? `（${pIdx + 1}/${totalPages}）` : '';
        list.push({
          id: `cat-${cat.id}-${pIdx}`,
          kind: 'category',
          title: `三、重点工作执行情况 — ${cat.fullLabel}${pageSuffix}`,
          shortLabel: `${cat.name}${pageSuffix}`,
          subtitle: `${doc.categoryExecutionIntro[cat.id] ?? ''}（类别核定工时：${formatDaysValue(cl.reconciledDays)} 天）`,
          tableRows: chunk.map((proj) => {
            const matchSeg = segs.find((s) => s.projectId === proj.projectId);
            const txt = matchSeg
              ? resolveActiveSegmentText(matchSeg).replace(/^[，,：:\s]+/, '')
              : proj.finalMilestoneSummary.replace(/^[，,：:\s]+/, '');
            return {
              col1: proj.shortCode || proj.canonicalName,
              col2: `${proj.startPhase} → ${proj.currentPhase}`,
              col3: `${formatDaysValue(proj.totalDays)} 天`,
              col4: txt,
            };
          }),
        });
      }
    }

    list.push({
      id: 'self-eval',
      kind: 'flagship',
      title: '四、自我评价与下一年工作规划',
      shortLabel: '自评与规划',
      leftCard: { heading: '01 自我评价', body: doc.selfEvaluation },
      rightCard: {
        heading: '02 下一年努力方向与工作建议',
        body: `${doc.effortDirections}\n\n建议：${doc.suggestions}`,
      },
    });

    list.push({
      id: 'ending',
      kind: 'ending',
      title: '敬请各位领导专家批评指正',
      shortLabel: '致谢',
      subtitle: `${doc.department} · ${doc.employeeName} · ${doc.coverYear} 年 12 月`,
    });

    return list;
  }, [ledger, doc]);

  const [idx, setIdx] = useState(0);
  const safeIdx = Math.min(idx, slides.length - 1);
  const current = slides[safeIdx];

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.target instanceof HTMLInputElement || e.target instanceof HTMLTextAreaElement) return;
      if (e.key === 'ArrowLeft') setIdx((i) => Math.max(0, i - 1));
      if (e.key === 'ArrowRight') setIdx((i) => Math.min(slides.length - 1, i + 1));
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [slides.length]);

  return (
    <div className="itei-subview-body" aria-label="仪综所 16:9 述职报告预览">
      <div className="itei-ppt-toolbar">
        <span className="itei-muted">
          述职报告.pptx（16:9 本所标准母版 · 第 {safeIdx + 1} / {slides.length} 页 · 支持键盘左右键翻页）
        </span>

        <div className="itei-btn-row">
          <button
            type="button"
            className="itei-btn itei-btn-sm"
            disabled={safeIdx === 0}
            onClick={() => setIdx((i) => Math.max(0, i - 1))}
          >
            <IconChevronLeft size={15} stroke={2} aria-hidden="true" />
            <span>上一页</span>
          </button>
          <button
            type="button"
            className="itei-btn itei-btn-sm"
            disabled={safeIdx >= slides.length - 1}
            onClick={() => setIdx((i) => Math.min(slides.length - 1, i + 1))}
          >
            <span>下一页</span>
            <IconChevronRight size={15} stroke={2} aria-hidden="true" />
          </button>
        </div>
      </div>

      <div
        className={`itei-ppt-stage ${
          current.kind === 'cover' || current.kind === 'ending' ? 'itei-ppt-stage-cover' : ''
        }`.trim()}
      >
        {current.kind === 'cover' || current.kind === 'ending' ? (
          <div className="itei-ppt-cover-center">
            {current.kind === 'cover' ? (
              <img src={iteiLogoUrl} alt="ITEI" className="itei-ppt-cover-logo" />
            ) : null}
            <div className="itei-ppt-red-bar" />
            <h2 className="itei-ppt-cover-title">{current.title}</h2>
            <p className="itei-ppt-cover-sub">{current.subtitle}</p>
          </div>
        ) : (
          <div className="itei-ppt-body">
            <div className="itei-ppt-topbar">
              <div className="itei-ppt-brand-box">
                <img src={iteiLogoUrl} alt="ITEI" className="itei-ppt-logo" />
              </div>
              <span className="itei-ppt-sec-heading">{current.title}</span>
            </div>

            <div className="itei-ppt-content">
              {current.subtitle ? <p className="itei-ppt-lead">{current.subtitle}</p> : null}

              {current.bullets && current.bullets.length > 0 ? (
                <ul className="itei-ppt-bullets">
                  {current.bullets.map((b, bi) => (
                    <li key={bi}>{b}</li>
                  ))}
                </ul>
              ) : null}

              {current.leftCard && current.rightCard ? (
                <div className="itei-ppt-2col">
                  <div className="itei-ppt-col">
                    <div className="itei-ppt-col-head">{current.leftCard.heading}</div>
                    <p className="itei-ppt-col-text">{current.leftCard.body}</p>
                  </div>
                  <div className="itei-ppt-col itei-ppt-col-accent">
                    <div className="itei-ppt-col-head">{current.rightCard.heading}</div>
                    <p className="itei-ppt-col-text">{current.rightCard.body}</p>
                  </div>
                </div>
              ) : null}

              {current.tableRows ? (
                <table className="itei-ppt-table">
                  <thead>
                    <tr>
                      <th>{current.kind === 'overview' ? '业务大类' : '项目名称 / 简称'}</th>
                      <th>{current.kind === 'overview' ? '项目数' : '阶段演进'}</th>
                      <th>核定工时</th>
                      <th>{current.kind === 'overview' ? '占比' : '年度核心产出'}</th>
                    </tr>
                  </thead>
                  <tbody>
                    {current.tableRows.map((r, rIdx) => (
                      <tr key={rIdx}>
                        <td>
                          <strong>{r.col1}</strong>
                        </td>
                        <td>{r.col2}</td>
                        <td>{r.col3}</td>
                        <td>{r.col4}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              ) : null}
            </div>

            <div className="itei-ppt-footer">
              <span>
                {doc.coverYear} 年度工作总结述职报告 · 机械工业仪器仪表综合技术经济研究所 ·{' '}
                {doc.department} · {doc.employeeName}
              </span>
              <span>
                {String(safeIdx + 1).padStart(2, '0')} / {String(slides.length).padStart(2, '0')}
              </span>
            </div>
          </div>
        )}
      </div>

      <div className="itei-ppt-thumbs" role="navigation" aria-label="幻灯片页码跳转">
        {slides.map((s, sIdx) => (
          <button
            key={s.id}
            type="button"
            className={`itei-ppt-thumb ${sIdx === safeIdx ? 'is-active' : ''}`.trim()}
            onClick={() => setIdx(sIdx)}
          >
            {String(sIdx + 1).padStart(2, '0')}. {s.shortLabel}
          </button>
        ))}
      </div>
    </div>
  );
}
