import React, { useMemo, useState } from 'react';
import {
  IconChevronLeft,
  IconChevronRight,
  IconFileSpreadsheet,
  IconPresentation,
} from '@tabler/icons-react';
import {
  ITEI_CATEGORIES,
  ITEI_CATEGORY_MAP,
  resolveActiveSegmentText,
  type CanonicalAnnualLedger,
} from '../core/contract';

export function ExcelLedgerInlinePreview(props: { ledger: CanonicalAnnualLedger }): JSX.Element {
  const { ledger } = props;
  const [sheetTab, setSheetTab] = useState<1 | 2 | 3 | 4>(1);

  return (
    <div className="itei-card" aria-label="年度总结.xlsx 四工作表在线预览">
      <div className="itei-toolbar-row">
        <div className="itei-toolbar-actions">
          <IconFileSpreadsheet size={18} stroke={2} />
          <strong>年度总结.xlsx 在线工作簿预览（4 张同源工作表）</strong>
        </div>
        <div className="itei-toolbar-actions">
          <button
            type="button"
            className={sheetTab === 1 ? 'itei-btn-primary' : 'itei-btn'}
            onClick={() => setSheetTab(1)}
          >
            Sheet1 年度工作分类汇总
          </button>
          <button
            type="button"
            className={sheetTab === 2 ? 'itei-btn-primary' : 'itei-btn'}
            onClick={() => setSheetTab(2)}
          >
            Sheet2 项目全周期演进矩阵
          </button>
          <button
            type="button"
            className={sheetTab === 3 ? 'itei-btn-primary' : 'itei-btn'}
            onClick={() => setSheetTab(3)}
          >
            Sheet3 标志性成果与项目台账
          </button>
          <button
            type="button"
            className={sheetTab === 4 ? 'itei-btn-primary' : 'itei-btn'}
            onClick={() => setSheetTab(4)}
          >
            Sheet4 工时审计与消歧日志
          </button>
        </div>
      </div>

      {sheetTab === 1 && (
        <table className="itei-table">
          <thead>
            <tr>
              <th>业务分类</th>
              <th>消歧归并后年度工作总结内容</th>
              <th>月报账面累计(天)</th>
              <th>分项提取累计(天)</th>
              <th>年度核定工作量(天)</th>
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
                  <td>{cl.reportedDaysSum}</td>
                  <td>{cl.itemizedDaysSum}</td>
                  <td>
                    <strong>{cl.reconciledDays}</strong>
                  </td>
                </tr>
              );
            })}
            <tr>
              <td>
                <strong>合计（=SUM公式自动重算）</strong>
              </td>
              <td>覆盖考评月份：{ledger.coveredMonths.map((m) => `${m}月`).join('、')}</td>
              <td>
                {ITEI_CATEGORIES.reduce((s, c) => s + ledger.categories[c.id].reportedDaysSum, 0)}
              </td>
              <td>
                {ITEI_CATEGORIES.reduce((s, c) => s + ledger.categories[c.id].itemizedDaysSum, 0)}
              </td>
              <td>
                <strong>{ledger.totalAnnualDays}</strong>
              </td>
            </tr>
          </tbody>
        </table>
      )}

      {sheetTab === 2 && (
        <div className="itei-scroll-x">
          <table className="itei-table">
            <thead>
              <tr>
                <th>类别</th>
                <th>规范项目名称</th>
                <th>阶段演进</th>
                {[1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12].map((m) => (
                  <th key={m}>{m}月</th>
                ))}
                <th>累计(天)</th>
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
                    {p.startPhase}→{p.currentPhase}
                  </td>
                  {[1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12].map((m) => {
                    const cell = p.monthlyMatrix[m];
                    return (
                      <td
                        key={m}
                        className={cell?.active ? 'itei-heat-active' : 'itei-heat-empty'}
                        title={cell?.active ? cell.summaryText : ''}
                      >
                        {cell?.active ? `${cell.phase?.slice(0, 2) ?? '推进'}(${cell.allocatedDays})` : '—'}
                      </td>
                    );
                  })}
                  <td>
                    <strong>{p.totalDays}</strong>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}

      {sheetTab === 3 && (
        <div>
          <h3 className="itei-section-title">标志性工作成果与科研项目提取台账</h3>
          <div className="itei-card">
            <p>
              <strong>支撑类标志性成果：</strong>
              {ledger.document.flagshipSupportAchievements}
            </p>
            <p>
              <strong>技术类标志性成果：</strong>
              {ledger.document.flagshipTechAchievements}
            </p>
          </div>
          <table className="itei-table">
            <thead>
              <tr>
                <th>类别</th>
                <th>项目名称</th>
                <th>当前阶段</th>
                <th>投入天数</th>
                <th>年度核心产出摘要</th>
              </tr>
            </thead>
            <tbody>
              {ledger.projects.slice(0, 20).map((p) => (
                <tr key={p.projectId}>
                  <td>{ITEI_CATEGORY_MAP[p.categoryId].name}</td>
                  <td>
                    <strong>{p.canonicalName}</strong>
                  </td>
                  <td>{p.currentPhase}</td>
                  <td>{p.totalDays}</td>
                  <td>{p.finalMilestoneSummary}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}

      {sheetTab === 4 && (
        <table className="itei-table">
          <thead>
            <tr>
              <th>类型</th>
              <th>涉及月份</th>
              <th>标题 / 单元格</th>
              <th>审计详情与裁决结果</th>
            </tr>
          </thead>
          <tbody>
            {ledger.arbitrations.map((arb) => {
              const chosen = arb.options.find((o) => o.optionId === arb.selectedOptionId);
              return (
                <tr key={arb.id}>
                  <td>
                    <span className="itei-tag itei-badge-warn">{arb.kind}</span>
                  </td>
                  <td>{arb.month ? `${arb.month}月` : '跨月'}</td>
                  <td>{arb.title}</td>
                  <td>
                    {arb.summary} → <strong>已裁决：{chosen?.label ?? arb.selectedOptionId}</strong>
                  </td>
                </tr>
              );
            })}
            {ledger.anomalies.map((anom) => (
              <tr key={anom.id}>
                <td>
                  <span className="itei-tag">{anom.type}</span>
                </td>
                <td>{anom.month ? `${anom.month}月` : '全局'}</td>
                <td>{anom.cellRef ?? '工作簿级'}</td>
                <td>{anom.message}</td>
              </tr>
            ))}
          </tbody>
        </table>
      )}
    </div>
  );
}

interface VirtualSlide {
  id: string;
  kind: 'cover' | 'overview' | 'flagship' | 'category' | 'ending';
  title: string;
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
        title: `${doc.coverYear}年度工作总结述职报告`,
        subtitle: `机械工业仪器仪表综合技术经济研究所 · ${doc.department} · ${doc.employeeName}（${doc.jobTitle}）`,
      },
      {
        id: 'overview',
        kind: 'overview',
        title: '一、年度总体概述与工作量分布',
        subtitle: doc.reportOverviewIntro,
        bullets: [doc.reportOverviewPillars],
        tableRows: ITEI_CATEGORIES.map((c) => {
          const cl = ledger.categories[c.id];
          const pct =
            ledger.totalAnnualDays > 0
              ? `${((cl.reconciledDays / ledger.totalAnnualDays) * 100).toFixed(1)}%`
              : '0.0%';
          return {
            col1: c.fullLabel,
            col2: `${cl.projects.length} 项`,
            col3: `${cl.reconciledDays} 天`,
            col4: pct,
          };
        }),
      },
      {
        id: 'flagship',
        kind: 'flagship',
        title: '二、年度标志性工作成果',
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
          subtitle: `${doc.categoryExecutionIntro[cat.id] ?? ''}（类别核定工时：${cl.reconciledDays} 天）`,
          tableRows: chunk.map((proj) => {
            const matchSeg = segs.find((s) => s.projectId === proj.projectId);
            const txt = matchSeg
              ? resolveActiveSegmentText(matchSeg).replace(/^[，,：:\s]+/, '')
              : proj.finalMilestoneSummary;
            return {
              col1: proj.shortCode || proj.canonicalName,
              col2: `${proj.startPhase} → ${proj.currentPhase}`,
              col3: `${proj.totalDays} 天`,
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
      subtitle: `${doc.department} · ${doc.employeeName} | ${doc.coverYear}年12月`,
    });

    return list;
  }, [ledger, doc]);

  const [idx, setIdx] = useState(0);
  const safeIdx = Math.min(idx, slides.length - 1);
  const current = slides[safeIdx];

  return (
    <div className="itei-card" aria-label="仪综所 16:9 述职报告 PPTX 画布预览">
      <div className="itei-toolbar-row">
        <div className="itei-toolbar-actions">
          <IconPresentation size={18} stroke={2} />
          <strong>
            述职报告.pptx 16:9 母版画布预览（第 {safeIdx + 1} / {slides.length} 页）
          </strong>
        </div>

        <div className="itei-toolbar-actions">
          <button
            type="button"
            className="itei-btn"
            disabled={safeIdx === 0}
            onClick={() => setIdx((i) => Math.max(0, i - 1))}
          >
            <IconChevronLeft size={16} stroke={2} />
            <span>上一页</span>
          </button>
          <button
            type="button"
            className="itei-btn"
            disabled={safeIdx >= slides.length - 1}
            onClick={() => setIdx((i) => Math.min(slides.length - 1, i + 1))}
          >
            <span>下一页</span>
            <IconChevronRight size={16} stroke={2} />
          </button>
        </div>
      </div>

      {/* 16:9 仪综所品牌仿真画布 */}
      <div
        className={`itei-ppt-stage ${
          current.kind === 'cover' || current.kind === 'ending'
            ? 'itei-ppt-stage-cover'
            : 'itei-ppt-stage-content'
        }`}
      >
        {current.kind === 'cover' || current.kind === 'ending' ? (
          <div className="itei-ppt-cover-center">
            <div className="itei-ppt-red-bar" />
            <h2 className="itei-ppt-cover-title">{current.title}</h2>
            <p className="itei-ppt-cover-sub">{current.subtitle}</p>
          </div>
        ) : (
          <div className="itei-ppt-body">
            <div className="itei-ppt-topbar">
              <span className="itei-ppt-logo-text">ITEI 仪综所</span>
              <span className="itei-ppt-sec-heading">{current.title}</span>
            </div>

            {current.subtitle && <p className="itei-ppt-lead">{current.subtitle}</p>}

            {current.leftCard && current.rightCard && (
              <div className="itei-ppt-2col">
                <div className="itei-ppt-panel">
                  <div className="itei-ppt-panel-head">{current.leftCard.heading}</div>
                  <p className="itei-ppt-panel-text">{current.leftCard.body}</p>
                </div>
                <div className="itei-ppt-panel itei-ppt-panel-accent">
                  <div className="itei-ppt-panel-head">{current.rightCard.heading}</div>
                  <p className="itei-ppt-panel-text">{current.rightCard.body}</p>
                </div>
              </div>
            )}

            {current.tableRows && (
              <table className="itei-table">
                <thead>
                  <tr>
                    <th>{current.kind === 'overview' ? '业务大类' : '项目名称 / 简称'}</th>
                    <th>{current.kind === 'overview' ? '归并项目数' : '阶段演进'}</th>
                    <th>核定工时</th>
                    <th>{current.kind === 'overview' ? '工时占比' : '年度核心交付成果'}</th>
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
            )}

            <div className="itei-ppt-footer">
              <span>
                {doc.coverYear}年度工作总结述职报告 | 机械工业仪器仪表综合技术经济研究所 ·{' '}
                {doc.department} · {doc.employeeName}
              </span>
              <span>
                {String(safeIdx + 1).padStart(2, '0')} / {String(slides.length).padStart(2, '0')}
              </span>
            </div>
          </div>
        )}
      </div>

      {/* 底部缩略页签导航条 */}
      <div className="itei-ppt-thumbs">
        {slides.map((s, sIdx) => (
          <button
            key={s.id}
            type="button"
            className={sIdx === safeIdx ? 'itei-btn-primary' : 'itei-btn'}
            onClick={() => setIdx(sIdx)}
          >
            {String(sIdx + 1).padStart(2, '0')}. {s.title.slice(0, 14)}
          </button>
        ))}
      </div>
    </div>
  );
}
