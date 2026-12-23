import React, { useCallback, useEffect, useRef, useState } from 'react';
import {
  IconAlertTriangle,
  IconCheck,
  IconLoader2,
  IconPackageExport,
} from '@tabler/icons-react';
import {
  ITEI_CATEGORIES,
  type CentiDays,
  type ClauseProvenance,
  type FinalizedDocument,
  type FinalizedSegmentSnapshot,
  type OrphanedDraftReference,
  type SourceMonthManifestEntry,
  type SourceSpanId,
  type SourceSpanIndex,
} from '../../core/contract';
import { formatCentiDays } from '../../core/workdays';
import { ConfirmActionModal } from '../ConfirmActionModal';
import { MonthlyXlsxSliceInspector } from './MonthlyXlsxSliceInspector';
import '../../styles/wordSplitInspector.css';

export type WordCoverEditableField = 'employeeName' | 'department' | 'jobTitle';

export type WordEditableDocField =
  | 'goalsOverview'
  | 'reportOverviewIntro'
  | 'reportOverviewPillars'
  | 'flagshipSupportAchievements'
  | 'flagshipTechAchievements'
  | 'selfEvaluation'
  | 'effortDirections'
  | 'suggestions';

export type WordExternalGuardAction =
  | { kind: 'back_to_step2' }
  | { kind: 'export_docx' }
  | { kind: 'confirm_finalize_ppt' };

export interface WordFinalizeSplitViewProps {
  /** 只读定稿快照（来源于 pipeline.buildFinalizedDocument） */
  finalized: FinalizedDocument;
  /** 来源索引（供右侧类 Word 批注栏展示真实 Excel 切片） */
  sourceSpanIndex?: SourceSpanIndex | null;
  /** 按月份（1..12）索引的锁定月报元数据与原格原文 */
  manifestEntriesByMonth?: Partial<Record<number, SourceMonthManifestEntry>>;
  /** 按 spanId 索引的核定分摊工时（CentiDays） */
  allocatedCentiDaysBySpanId?: Record<SourceSpanId, CentiDays>;
  /** 历史兼容参数 */
  orphanedDraftsBySegmentId?: Record<string, OrphanedDraftReference[]>;
  /** 原表不可用时的提示 */
  sourceUnavailableMessage?: string | null;
  /** 工作区隔离键（如 accountScope + yearKey + sessionEpoch），变化时重置选中态 */
  workspaceKey?: string;
  /** 历史兼容参数 */
  canUndo?: boolean;
  canRedo?: boolean;
  onCommitSegmentText: (segmentId: string, nextText: string) => void;
  onRestoreSegmentAuto: (segmentId: string) => void;
  onApplyOrphanDraft?: (segmentId: string, draft: OrphanedDraftReference) => void;
  onUpdateCoverField?: (field: WordCoverEditableField, value: string) => void;
  onUpdateDocField?: (field: WordEditableDocField, value: string) => void;
  onUndo?: () => void;
  onRedo?: () => void;
  onBackToStep2?: () => void;
  onExportDocx?: () => void;
  onConfirmFinalizePpt?: () => void;
  /** 浮动大按钮：一键导出包含 Word (.docx) 与述职 PPT (.pptx) 的 ZIP 压缩包 */
  onExportSummaryZip?: () => void;
  /** 是否正在打包导出 */
  isExporting?: boolean;
  /** 忙碌状态 */
  isBusy?: boolean;
  /** 外部错误消息（自动确保以“错误：”开头） */
  errorMessage?: string | null;
  /** 外部状态提示 */
  statusMessage?: string | null;
  /** 外部动作直通钩子 */
  externalGuardRef?: React.MutableRefObject<((action: WordExternalGuardAction) => void) | null>;
}

const COVER_FIELD_LABELS: Record<WordCoverEditableField, string> = {
  employeeName: '姓名',
  department: '部门',
  jobTitle: '技术职务',
};

interface ActiveTraceTarget {
  segment: FinalizedSegmentSnapshot;
  clause: ClauseProvenance | null;
}

function normalizeErrorText(msg: string): string {
  const trimmed = msg.trim();
  if (!trimmed) return '错误：操作失败，请重试。';
  return trimmed.startsWith('错误：') ? trimmed : `错误：${trimmed}`;
}

function splitLines(raw: string | undefined): string[] {
  if (!raw) return [];
  return raw
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter((line) => line.length > 0);
}

function parsePrefixDisplay(titlePrefix: string): { text: string; bold: boolean } {
  const raw = (titlePrefix ?? '').trim();
  const isWrappedBold = /^\*\*(.+)\*\*$/s.test(raw);
  const text = isWrappedBold ? raw.slice(2, -2).trim() : raw;
  const bold = isWrappedBold || text.startsWith('[') || text.startsWith('【');
  return { text, bold };
}

function hasValidBodyRanges(
  clauses: readonly ClauseProvenance[],
  bodyLength: number,
): boolean {
  if (clauses.length === 0) return false;
  let prevEnd = 0;
  for (const cl of clauses) {
    if (
      cl.bodyStart === undefined ||
      cl.bodyEnd === undefined ||
      cl.bodyStart < prevEnd ||
      cl.bodyEnd < cl.bodyStart ||
      cl.bodyEnd > bodyLength
    ) {
      return false;
    }
    prevEnd = cl.bodyEnd;
  }
  return true;
}

export function WordFinalizeSplitView(props: WordFinalizeSplitViewProps): JSX.Element {
  const {
    finalized,
    sourceSpanIndex = null,
    manifestEntriesByMonth,
    allocatedCentiDaysBySpanId,
    sourceUnavailableMessage = null,
    workspaceKey,
    onBackToStep2,
    onExportDocx,
    onConfirmFinalizePpt,
    onExportSummaryZip,
    isExporting = false,
    isBusy = false,
    errorMessage = null,
    statusMessage = null,
  } = props;

  const derivedWorkspaceKey =
    workspaceKey ?? `${finalized.accountScope}::${finalized.yearKey}::${finalized.sessionEpoch}`;

  const [activeTarget, setActiveTarget] = useState<ActiveTraceTarget | null>(null);
  const [confirmingExport, setConfirmingExport] = useState(false);
  const lastTriggerRef = useRef<HTMLElement | null>(null);
  const prevWorkspaceKeyRef = useRef<string>(derivedWorkspaceKey);

  useEffect(() => {
    if (prevWorkspaceKeyRef.current !== derivedWorkspaceKey) {
      prevWorkspaceKeyRef.current = derivedWorkspaceKey;
      setActiveTarget(null);
      lastTriggerRef.current = null;
    }
  }, [derivedWorkspaceKey]);

  useEffect(() => {
    const extRef = props.externalGuardRef;
    if (!extRef) return;
    extRef.current = (action: WordExternalGuardAction) => {
      if (action.kind === 'back_to_step2') {
        onBackToStep2?.();
      } else if (action.kind === 'export_docx') {
        onExportDocx?.();
      } else if (action.kind === 'confirm_finalize_ppt') {
        onConfirmFinalizePpt?.();
      }
    };
    return () => {
      extRef.current = null;
    };
  }, [props.externalGuardRef, onBackToStep2, onExportDocx, onConfirmFinalizePpt]);

  const selectClause = useCallback(
    (
      segment: FinalizedSegmentSnapshot,
      clause: ClauseProvenance | null,
      triggerEl: HTMLElement,
    ): void => {
      lastTriggerRef.current = triggerEl;
      setActiveTarget({ segment, clause });
    },
    [],
  );

  const clearClauseSelection = useCallback((restoreFocus = false): void => {
    setActiveTarget(null);
    if (restoreFocus) {
      const trigger = lastTriggerRef.current;
      if (trigger) {
        queueMicrotask(() => {
          if (document.body.contains(trigger)) {
            trigger.focus();
          }
        });
      }
    }
  }, []);

  useEffect(() => {
    if (!activeTarget) return;
    const onKeyDown = (e: KeyboardEvent): void => {
      if (e.key === 'Escape') {
        e.preventDefault();
        clearClauseSelection(true);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [activeTarget, clearClauseSelection]);

  const renderCoverRow = (field: WordCoverEditableField, value: string): JSX.Element => {
    const label = COVER_FIELD_LABELS[field];
    return (
      <div className="itei-ws-cover-row">
        <span className="itei-ws-cover-label">{label}</span>
        <span className="itei-ws-cover-colon">：</span>
        <span className="itei-ws-cover-val">{value}</span>
      </div>
    );
  };

  const renderDocFieldBlock = (field: WordEditableDocField): JSX.Element | null => {
    const lines = splitLines(finalized[field]);
    if (lines.length === 0) return null;
    return (
      <div>
        {lines.map((line, idx) => (
          <p key={`${field}-${idx}`} className="itei-ws-para">
            {line}
          </p>
        ))}
      </div>
    );
  };

  const renderInlineClauseSpan = (params: {
    key: string;
    clauseId?: string;
    text: string;
    isActive: boolean;
    segment: FinalizedSegmentSnapshot;
    clause: ClauseProvenance | null;
  }): JSX.Element => {
    const { key, clauseId, text, isActive, segment, clause } = params;
    return (
      <span
        key={key}
        role="button"
        tabIndex={0}
        aria-pressed={isActive}
        data-clause-id={clauseId}
        className={`itei-clause-anchor${isActive ? ' is-active' : ''}`}
        onClick={(e) => {
          e.stopPropagation();
          selectClause(segment, clause, e.currentTarget);
        }}
        onKeyDown={(e) => {
          if (e.key === 'Enter' || e.key === ' ') {
            e.preventDefault();
            e.stopPropagation();
            selectClause(segment, clause, e.currentTarget);
          }
        }}
      >
        {text}
      </span>
    );
  };

  const renderSegmentParagraph = (seg: FinalizedSegmentSnapshot): JSX.Element | null => {
    const effectiveBody = seg.resolvedBodyText;
    const { text: prefixText, bold: prefixBold } = parsePrefixDisplay(seg.titlePrefix);
    const bodyAlreadyStartsWithPrefix =
      prefixText.length > 0 && effectiveBody.startsWith(prefixText);

    const nodes: React.ReactNode[] = [];
    if (prefixText && !bodyAlreadyStartsWithPrefix) {
      nodes.push(
        prefixBold ? (
          <strong key="prefix" className="itei-ws-prefix-bold">
            {prefixText}
          </strong>
        ) : (
          <span key="prefix">{prefixText}</span>
        ),
      );
    }

    if (effectiveBody.length === 0) {
      return null;
    }

    if (hasValidBodyRanges(seg.clauses, effectiveBody.length)) {
      let cursor = 0;
      seg.clauses.forEach((clause, cIdx) => {
        const start = clause.bodyStart!;
        const end = clause.bodyEnd!;
        if (start > cursor) {
          nodes.push(
            <span key={`gap-${cIdx}`}>{effectiveBody.slice(cursor, start)}</span>,
          );
        }
        const sliceText = effectiveBody.slice(start, end);
        const isActive =
          activeTarget?.segment.segmentId === seg.segmentId &&
          activeTarget.clause?.clauseId === clause.clauseId;
        nodes.push(
          renderInlineClauseSpan({
            key: clause.clauseId,
            clauseId: clause.clauseId,
            text: sliceText,
            isActive,
            segment: seg,
            clause,
          }),
        );
        cursor = end;
      });
      if (cursor < effectiveBody.length) {
        nodes.push(<span key="tail">{effectiveBody.slice(cursor)}</span>);
      }
    } else {
      const firstClause = seg.clauses[0] ?? null;
      const isActive = activeTarget?.segment.segmentId === seg.segmentId;
      nodes.push(
        renderInlineClauseSpan({
          key: 'body-full',
          text: effectiveBody,
          isActive,
          segment: seg,
          clause: firstClause,
        }),
      );
    }

    return (
      <p
        key={seg.segmentId}
        className="itei-ws-para-seg"
        data-segment-id={seg.segmentId}
      >
        {nodes}
      </p>
    );
  };

  return (
    <section className="itei-ws-root" aria-label="年度考核表预览与月报溯源">
      {errorMessage ? (
        <div className="itei-ws-status-bar is-error" role="alert">
          <IconAlertTriangle size={15} stroke={2} aria-hidden="true" />
          <span>{normalizeErrorText(errorMessage)}</span>
        </div>
      ) : statusMessage ? (
        <div className="itei-ws-status-bar is-info" role="status">
          <IconCheck size={15} stroke={2} aria-hidden="true" />
          <span>{statusMessage}</span>
        </div>
      ) : null}

      {/* 左 A4 纸面 + 右侧类 Word 批注栏 */}
      <div className="itei-ws-split-body">
        <div
          className="itei-ws-paper-pane"
          aria-label="年度考核表 A4 纸面预览"
          onClick={() => {
            if (activeTarget) {
              clearClauseSelection(false);
            }
          }}
        >
          {/* 独立封面页 */}
          <article className="itei-ws-a4-page itei-ws-a4-cover" aria-label="考核表封面">
            <p className="itei-ws-cover-org">仪综所{finalized.coverYear}年度</p>
            <h2 className="itei-ws-cover-title">考核表</h2>
            <div className="itei-ws-cover-meta">
              {renderCoverRow('employeeName', finalized.employeeName)}
              {renderCoverRow('department', finalized.department)}
              {renderCoverRow('jobTitle', finalized.jobTitle)}
            </div>
          </article>

          {/* 固定 32 行 × 10 列考核主表（8666 dxa 网格比例） */}
          <article className="itei-ws-a4-page" aria-label="考核表正文">
            <table
              className="itei-ws-word-table"
              data-grid-dxa="8666"
              data-grid-rows="32"
              data-grid-cols="10"
            >
              <colgroup>
                <col className="itei-ws-col-1" />
                <col className="itei-ws-col-2" />
                <col className="itei-ws-col-3" />
                <col className="itei-ws-col-4" />
                <col className="itei-ws-col-5" />
                <col className="itei-ws-col-6" />
                <col className="itei-ws-col-7" />
                <col className="itei-ws-col-8" />
                <col className="itei-ws-col-9" />
                <col className="itei-ws-col-10" />
              </colgroup>
              <tbody>
                {/* TR 00 */}
                <tr>
                  <td colSpan={10} className="itei-ws-row-head">
                    一、本人述职
                  </td>
                </tr>

                {/* TR 01 */}
                <tr>
                  <td colSpan={10} className="itei-ws-row-head">
                    （一）{finalized.coverYear}年初确立的工作目标
                  </td>
                </tr>

                {/* TR 02（rowSpan 5 覆盖 TR 02..TR 06） */}
                <tr>
                  <td colSpan={10} rowSpan={5}>
                    <div className="itei-ws-subhead">1.全所和部门重点工作目标</div>
                    {renderDocFieldBlock('goalsOverview')}

                    <div className="itei-ws-subhead">2.部门各项工作目标</div>
                    {ITEI_CATEGORIES.filter((c) => c.includedInAnnualGoals).map((cat) => {
                      const goalText = finalized.categoryGoals[cat.id]?.trim() ?? '';
                      return (
                        <div key={`goal-${cat.id}`}>
                          <div className="itei-ws-cat-title">{cat.fullLabel}</div>
                          {goalText ? <p className="itei-ws-para">{goalText}</p> : null}
                        </div>
                      );
                    })}
                  </td>
                </tr>
                <tr className="itei-ws-tr-cont" />
                <tr className="itei-ws-tr-cont" />
                <tr className="itei-ws-tr-cont" />
                <tr className="itei-ws-tr-cont" />

                {/* TR 07 */}
                <tr>
                  <td colSpan={10} className="itei-ws-row-head">
                    （二）述职报告
                  </td>
                </tr>

                {/* TR 08（rowSpan 8 覆盖 TR 08..TR 15） */}
                <tr>
                  <td colSpan={10} rowSpan={8}>
                    <div className="itei-ws-subhead is-grid-snapped">1.总体概述</div>
                    {renderDocFieldBlock('reportOverviewIntro')}
                    {renderDocFieldBlock('reportOverviewPillars')}

                    <div className="itei-ws-subhead is-grid-snapped">2.标志性工作成果说明</div>
                    {renderDocFieldBlock('flagshipSupportAchievements')}
                    {renderDocFieldBlock('flagshipTechAchievements')}

                    <div className="itei-ws-subhead is-grid-snapped">3.工作执行情况</div>
                    {finalized.orderedCategoryBlocks.map((block) => {
                      const headingText =
                        block.reconciledCentiDays > 0
                          ? `${block.fullLabel}（${formatCentiDays(block.reconciledCentiDays)}天）`
                          : block.fullLabel;
                      return (
                        <div key={`cat-${block.categoryId}`}>
                          <div className="itei-ws-cat-title is-grid-snapped">{headingText}</div>
                          {block.introText ? (
                            <p className="itei-ws-para">{block.introText}</p>
                          ) : null}
                          {block.segments.map((seg) => renderSegmentParagraph(seg))}
                        </div>
                      );
                    })}
                  </td>
                </tr>
                <tr className="itei-ws-tr-cont" />
                <tr className="itei-ws-tr-cont" />
                <tr className="itei-ws-tr-cont" />
                <tr className="itei-ws-tr-cont" />
                <tr className="itei-ws-tr-cont" />
                <tr className="itei-ws-tr-cont" />
                <tr className="itei-ws-tr-cont" />

                {/* TR 16 */}
                <tr>
                  <td colSpan={10} className="itei-ws-row-head is-middle">
                    （三）自我评价及努力方向
                  </td>
                </tr>

                {/* TR 17 */}
                <tr>
                  <td colSpan={10} className="is-middle">
                    <div className="itei-ws-eval-sub">1.自我评价</div>
                    {renderDocFieldBlock('selfEvaluation')}
                    <div className="itei-ws-eval-sub">2.努力方向</div>
                    {renderDocFieldBlock('effortDirections')}
                  </td>
                </tr>

                {/* TR 18 */}
                <tr>
                  <td colSpan={10} className="is-middle">
                    <div>（四）对本部门及全所工作的意见建议</div>
                    {renderDocFieldBlock('suggestions')}
                  </td>
                </tr>

                {/* TR 19 */}
                <tr>
                  <td colSpan={10} className="is-middle">
                    <div className="itei-ws-sign">
                      <div>本人签字：　　　　　</div>
                      <div>年　　月　　日</div>
                    </div>
                  </td>
                </tr>

                {/* TR 20 */}
                <tr>
                  <td colSpan={10} className="itei-ws-row-bold is-middle">
                    二、考核结果
                  </td>
                </tr>

                {/* TR 21 */}
                <tr>
                  <td colSpan={10} className="itei-ws-row-bold is-middle">
                    （一）年度考核评价得分
                  </td>
                </tr>

                {/* TR 22 */}
                <tr>
                  <td colSpan={3} className="itei-ws-row-bold is-center itei-ws-sz-5">
                    <div>本部门职工对干部评价</div>
                    <div>（占比30%）</div>
                  </td>
                  <td colSpan={3} className="itei-ws-row-bold is-center itei-ws-sz-5">
                    <div>干部年度自评、互评及所领导评价</div>
                    <div>（占比40%）</div>
                  </td>
                  <td colSpan={3} className="itei-ws-row-bold is-center itei-ws-sz-5">
                    <div>当年中层干部月考核</div>
                    <div>（占比30%）</div>
                  </td>
                  <td colSpan={1} rowSpan={2} className="itei-ws-row-bold is-center itei-ws-sz-5">
                    <div>加权汇</div>
                    <div>总得分</div>
                  </td>
                </tr>

                {/* TR 23 */}
                <tr>
                  <td colSpan={2} className="itei-ws-row-bold is-center itei-ws-sz-5">
                    评价人数
                  </td>
                  <td colSpan={1} className="itei-ws-row-bold is-center itei-ws-sz-5">
                    得分
                  </td>
                  <td colSpan={1} className="itei-ws-row-bold is-center itei-ws-sz-5">
                    评价人数
                  </td>
                  <td colSpan={2} className="itei-ws-row-bold is-center itei-ws-sz-5">
                    得分
                  </td>
                  <td colSpan={1} className="itei-ws-row-bold is-center itei-ws-sz-5">
                    评价月数
                  </td>
                  <td colSpan={2} className="itei-ws-row-bold is-center itei-ws-sz-5">
                    得分
                  </td>
                </tr>

                {/* TR 24 */}
                <tr>
                  <td colSpan={2} className="itei-ws-score-blank" />
                  <td colSpan={1} className="itei-ws-score-blank" />
                  <td colSpan={1} className="itei-ws-score-blank" />
                  <td colSpan={2} className="itei-ws-score-blank" />
                  <td colSpan={1} className="itei-ws-score-blank" />
                  <td colSpan={2} className="itei-ws-score-blank" />
                  <td colSpan={1} className="itei-ws-score-blank" />
                </tr>

                {/* TR 25 */}
                <tr>
                  <td colSpan={10} className="itei-ws-row-bold is-middle">
                    （二）考核领导小组建议考核档次
                  </td>
                </tr>

                {/* TR 26 */}
                <tr>
                  <td colSpan={3} className="is-center">优秀</td>
                  <td colSpan={2} className="is-center">合格</td>
                  <td colSpan={3} className="is-center">基本合格</td>
                  <td colSpan={2} className="is-center">不合格</td>
                </tr>

                {/* TR 27 */}
                <tr>
                  <td colSpan={10} className="is-middle">
                    <div className="itei-ws-seal">年　　月　　日</div>
                  </td>
                </tr>

                {/* TR 28 */}
                <tr>
                  <td colSpan={10} className="itei-ws-row-bold is-middle">
                    （三）批准年度考核档次
                  </td>
                </tr>

                {/* TR 29 */}
                <tr>
                  <td colSpan={3} className="is-center">优秀</td>
                  <td colSpan={2} className="is-center">合格</td>
                  <td colSpan={3} className="is-center">基本合格</td>
                  <td colSpan={2} className="is-center">不合格</td>
                </tr>

                {/* TR 30 */}
                <tr>
                  <td colSpan={10} className="is-middle">
                    <div className="itei-ws-seal">
                      <div>单位公章　　　</div>
                      <div>年　　月　　日</div>
                    </div>
                  </td>
                </tr>

                {/* TR 31 */}
                <tr>
                  <td colSpan={1} className="is-middle itei-ws-sz-small">
                    备注
                  </td>
                  <td colSpan={9} className="itei-ws-remark-cell" />
                </tr>
              </tbody>
            </table>
          </article>
        </div>

        {/* 右侧类 Word 批注栏：极简 Excel 月报原文切片 */}
        <div className="itei-ws-comment-pane">
          <MonthlyXlsxSliceInspector
            clause={activeTarget?.clause ?? null}
            segment={activeTarget?.segment ?? null}
            sourceSpanIndex={sourceSpanIndex}
            manifestEntriesByMonth={manifestEntriesByMonth}
            allocatedCentiDaysBySpanId={allocatedCentiDaysBySpanId}
            sourceUnavailableMessage={sourceUnavailableMessage}
            onClose={() => clearClauseSelection(true)}
          />
        </div>
      </div>

      {/* 随页面下滑悬浮的打包导出大按钮（Word + PPT 压缩包） */}
      {onExportSummaryZip ? (
        <button
          type="button"
          className="itei-ws-fab-export"
          disabled={isBusy || isExporting}
          title="导出包含 Word 考核表 (.docx) 与述职 PPT (.pptx) 的压缩包"
          onClick={() => setConfirmingExport(true)}
        >
          {isExporting ? (
            <IconLoader2 size={20} stroke={2} aria-hidden="true" />
          ) : (
            <IconPackageExport size={20} stroke={2} aria-hidden="true" />
          )}
          <span>{isExporting ? '正在导出总结...' : '导出总结'}</span>
        </button>
      ) : null}

      <ConfirmActionModal
        isOpen={Boolean(confirmingExport && onExportSummaryZip)}
        title="确认下载年度总结压缩包"
        tone="primary"
        paragraphs={[
          '即将下载您的年度总结压缩包（.zip 文件）。',
          '下载完成后，请到电脑浏览器的“下载”文件夹右键解压打开；正式提交前可在 Word 和 PPT 里按需补充个人自评或签字。现在开始下载吗？',
        ]}
        highlightBox={{
          label: '解压后里面包含以下两份材料',
          lines: [
            '1. Word 年度考核表（.docx）',
            '2. 年度述职汇报 PPT（.pptx）',
          ],
        }}
        confirmLabel="开始下载"
        cancelLabel="返回再看看"
        isBusy={isBusy || isExporting}
        onConfirm={() => {
          setConfirmingExport(false);
          onExportSummaryZip?.();
        }}
        onCancel={() => setConfirmingExport(false)}
      />
    </section>
  );
}
