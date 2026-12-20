import React, { useEffect, useMemo, useState } from 'react';
import { IconChevronLeft, IconChevronRight } from '@tabler/icons-react';
import iteiLogoUrl from '../../design/itei/assets/Logo/itei-logo.png';
import {
  ITEI_CATEGORIES,
  resolveActiveSegmentText,
  type CanonicalAnnualLedger,
} from '../core/contract';
import { DETAIL_MONTHS, buildMonthlyDetailSheetData } from '../core/monthlyDetailRows';
import { formatDaysValue } from './labels';

function stripLeadingFlagshipPrefix(text: string): string {
  return (text ?? '')
    .trim()
    .replace(/^[（(][12][）)]\s*(?:支撑类|技术类)[：:]\s*/u, '');
}

export function ExcelLedgerInlinePreview(props: { ledger: CanonicalAnnualLedger }): JSX.Element {
  const { ledger } = props;
  const [sheetTab, setSheetTab] = useState<1 | 2>(1);

  const supportText = stripLeadingFlagshipPrefix(ledger.document.flagshipSupportAchievements);
  const techText = stripLeadingFlagshipPrefix(ledger.document.flagshipTechAchievements);

  const totalProjectCount = useMemo(
    () => ITEI_CATEGORIES.reduce((sum, cat) => sum + (ledger.categories[cat.id]?.projects.length ?? 0), 0),
    [ledger.categories],
  );

  const detailData = useMemo(() => buildMonthlyDetailSheetData(ledger), [ledger]);

  return (
    <div className="itei-excel-shell" aria-label="年度工作台账在线预览">
      {sheetTab === 1 ? (
        <div className="itei-excel-body">
          <div className="itei-flagship-summary" aria-label="本年度标志性成果">
            <h3 className="itei-flagship-heading">本年度标志性成果</h3>
            <p>
              <strong>（1）支撑类：</strong>
              {supportText || '暂无填写'}
            </p>
            <p>
              <strong>（2）技术类：</strong>
              {techText || '暂无填写'}
            </p>
          </div>

          <div className="itei-excel-table-wrap">
            <table className="itei-table">
              <thead>
                <tr>
                  <th className="itei-col-cat">业务分类</th>
                  <th>年度主要工作内容</th>
                  <th className="is-num itei-col-num">项目数</th>
                  <th className="is-num itei-col-days">累计天数</th>
                </tr>
              </thead>
              <tbody>
                {ITEI_CATEGORIES.map((cat) => {
                  const cl = ledger.categories[cat.id];
                  const segs = ledger.document.categorySegments[cat.id] ?? [];
                  const contentText =
                    cl.reconciledDays <= 0 || segs.length === 0
                      ? '—'
                      : segs
                          .map((s) => `${s.titlePrefix}${resolveActiveSegmentText(s)}`)
                          .join(' ');
                  return (
                    <tr key={cat.id}>
                      <td>
                        <strong>{cat.fullLabel}</strong>
                      </td>
                      <td>{contentText}</td>
                      <td className="is-num">
                        {cl.projects.length > 0 ? `${cl.projects.length} 项` : '—'}
                      </td>
                      <td className="is-num">
                        <strong>{formatDaysValue(cl.reconciledDays)} 天</strong>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
              <tfoot>
                <tr>
                  <th>全年合计</th>
                  <th>
                    已汇总月份：
                    {ledger.coveredMonths.length > 0
                      ? ledger.coveredMonths.map((m) => `${m} 月`).join('、')
                      : '暂无'}
                  </th>
                  <th className="is-num">{totalProjectCount} 项</th>
                  <th className="is-num">{formatDaysValue(ledger.totalAnnualDays)} 天</th>
                </tr>
              </tfoot>
            </table>
          </div>
        </div>
      ) : (
        <div className="itei-excel-body">
          <div className="itei-excel-table-wrap itei-excel-table-wrap-full">
            <table className="itei-table itei-table-dense">
              <thead>
                <tr>
                  <th className="itei-sticky-col">项目名称</th>
                  <th>所属分类</th>
                  <th>年度进展</th>
                  {DETAIL_MONTHS.map((m) => (
                    <th key={m} className="is-center">
                      {m} 月
                    </th>
                  ))}
                  <th className="is-num">合计天数</th>
                </tr>
              </thead>
              <tbody>
                {detailData.isEmpty ? (
                  <tr>
                    <td colSpan={16} className="itei-heat-empty">
                      暂无项目进度记录
                    </td>
                  </tr>
                ) : (
                  <>
                    {detailData.projectRows.map((row) => (
                      <tr key={row.projectId}>
                        <td className="itei-sticky-col">
                          <strong>{row.canonicalName}</strong>
                        </td>
                        <td className="itei-nowrap">{row.categoryName}</td>
                        <td className="itei-nowrap">{row.progressText}</td>
                        {DETAIL_MONTHS.map((m) => {
                          const cell = row.monthlyCells[m];
                          return (
                            <td
                              key={m}
                              className={cell?.active ? 'itei-heat-active' : 'itei-heat-empty'}
                              title={cell?.active ? cell.summaryText : ''}
                            >
                              {cell?.active
                                ? `${formatDaysValue(cell.allocatedDays)}天`
                                : '—'}
                            </td>
                          );
                        })}
                        <td className="is-num">
                          <strong>{formatDaysValue(row.totalDays)} 天</strong>
                        </td>
                      </tr>
                    ))}
                    {detailData.nonProjectAdjustmentRow ? (
                      <tr key={detailData.nonProjectAdjustmentRow.rowId}>
                        <td className="itei-sticky-col">
                          <strong>{detailData.nonProjectAdjustmentRow.label}</strong>
                        </td>
                        <td className="itei-nowrap">
                          {detailData.nonProjectAdjustmentRow.categoryName}
                        </td>
                        <td className="itei-nowrap">
                          {detailData.nonProjectAdjustmentRow.progressText}
                        </td>
                        {DETAIL_MONTHS.map((m) => (
                          <td key={m} className="itei-heat-empty">
                            —
                          </td>
                        ))}
                        <td className="is-num">
                          <strong>
                            {formatDaysValue(detailData.nonProjectAdjustmentRow.totalDays)} 天
                          </strong>
                        </td>
                      </tr>
                    ) : null}
                  </>
                )}
              </tbody>
              <tfoot>
                <tr>
                  <th className="itei-sticky-col">全年合计</th>
                  <th colSpan={14}>
                    {detailData.nonProjectAdjustmentRow
                      ? `共 ${detailData.projectCount} 项工作（含零散事项）`
                      : `共 ${detailData.projectCount} 项工作`}
                  </th>
                  <th className="is-num">{formatDaysValue(detailData.totalAnnualDays)} 天</th>
                </tr>
              </tfoot>
            </table>
          </div>
        </div>
      )}

      {/* 仿 Excel 底部工作表标签条 */}
      <div className="itei-excel-sheetbar" role="tablist" aria-label="Excel 工作表切换">
        <button
          type="button"
          role="tab"
          aria-selected={sheetTab === 1}
          className={`itei-sheet-tab ${sheetTab === 1 ? 'is-active' : ''}`.trim()}
          onClick={() => setSheetTab(1)}
        >
          表 1 · 年度工作汇总
        </button>
        <button
          type="button"
          role="tab"
          aria-selected={sheetTab === 2}
          className={`itei-sheet-tab ${sheetTab === 2 ? 'is-active' : ''}`.trim()}
          onClick={() => setSheetTab(2)}
        >
          表 2 · 各月进度明细
        </button>
      </div>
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
              ? typeof cl.sharePermille === 'number'
                ? `${(cl.sharePermille / 10).toFixed(1)}%`
                : `${((cl.reconciledDays / ledger.totalAnnualDays) * 100).toFixed(1)}%`
              : '—';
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
          subtitle: `${doc.categoryExecutionIntro[cat.id] ?? ''}（本类累计：${formatDaysValue(cl.reconciledDays)} 天）`,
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
    <div className="itei-ppt-workspace" aria-label="仪综所 16:9 述职报告预览">
      {/* 仿 PowerPoint / WPS 左侧竖排目录 */}
      <aside className="itei-ppt-sidebar" aria-label="幻灯片页码目录">
        <div className="itei-ppt-sidebar-head">幻灯片目录（共 {slides.length} 页）</div>
        <div className="itei-ppt-slide-list" role="navigation" aria-label="幻灯片页码跳转">
          {slides.map((s, sIdx) => (
            <button
              key={s.id}
              type="button"
              className={`itei-ppt-thumb-card ${sIdx === safeIdx ? 'is-active' : ''}`.trim()}
              onClick={() => setIdx(sIdx)}
            >
              <span className="itei-ppt-thumb-num">{String(sIdx + 1).padStart(2, '0')}</span>
              <span className="itei-ppt-thumb-title">{s.shortLabel}</span>
            </button>
          ))}
        </div>
      </aside>

      {/* 右侧居中 16:9 纯预览舞台 */}
      <section className="itei-ppt-stage-pane" aria-label="幻灯片预览画面">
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
                        <th>{current.kind === 'overview' ? '项目数' : '年度进展'}</th>
                        <th>累计天数</th>
                        <th>{current.kind === 'overview' ? '占比' : '年度主要成果'}</th>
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

        <div className="itei-ppt-pager">
          <button
            type="button"
            className="itei-btn itei-btn-sm"
            disabled={safeIdx === 0}
            onClick={() => setIdx((i) => Math.max(0, i - 1))}
          >
            <IconChevronLeft size={15} stroke={2} aria-hidden="true" />
            <span>上一页</span>
          </button>
          <span className="itei-ppt-page-num">
            第 {safeIdx + 1} / {slides.length} 页
          </span>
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
      </section>
    </div>
  );
}
