import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  IconAlertTriangle,
  IconArrowBackUp,
  IconArrowForwardUp,
  IconArrowLeft,
  IconCheck,
  IconCopy,
  IconEdit,
  IconFileWord,
  IconHistory,
  IconPresentation,
  IconRestore,
  IconX,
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

type ActiveEditTarget =
  | { kind: 'segment'; segmentId: string; clauseId: string | null }
  | { kind: 'docField'; field: WordEditableDocField };

export type WordExternalGuardAction =
  | { kind: 'back_to_step2' }
  | { kind: 'export_docx' }
  | { kind: 'confirm_finalize_ppt' };

type PendingGuardAction =
  | { kind: 'select_clause'; segmentId: string; clauseId: string | null }
  | { kind: 'select_doc_field'; field: WordEditableDocField }
  | { kind: 'back_to_step2' }
  | { kind: 'export_docx' }
  | { kind: 'confirm_finalize_ppt' }
  | { kind: 'restore_auto'; segmentId: string }
  | { kind: 'apply_orphan_draft'; segmentId: string; draft: OrphanedDraftReference };

export interface WordFinalizeSplitViewProps {
  /** 只读定稿快照（来源于 pipeline.buildFinalizedDocument） */
  finalized: FinalizedDocument;
  /** 来源索引（供右栏 MonthlyXlsxSliceInspector 展示真实切片） */
  sourceSpanIndex?: SourceSpanIndex | null;
  /** 按月份（1..12）索引的锁定月报元数据与原格原文 */
  manifestEntriesByMonth?: Partial<Record<number, SourceMonthManifestEntry>>;
  /** 按 spanId 索引的核定分摊工时（CentiDays） */
  allocatedCentiDaysBySpanId?: Record<SourceSpanId, CentiDays>;
  /** 按 segmentId 索引的原手改稿参考卡列表 */
  orphanedDraftsBySegmentId?: Record<string, OrphanedDraftReference[]>;
  /** 原表不可用时的提示 */
  sourceUnavailableMessage?: string | null;
  /** 工作区隔离键（如 accountScope + yearKey + sessionEpoch），变化时重置草稿与选中状态 */
  workspaceKey?: string;
  /** 撤销 / 重做可用状态 */
  canUndo?: boolean;
  canRedo?: boolean;
  /** 提交段落正文修改（仅用户显式确认时调用；空字符串表示主动清空） */
  onCommitSegmentText: (segmentId: string, nextText: string) => void;
  /** 恢复指定段落为自动生成稿 */
  onRestoreSegmentAuto: (segmentId: string) => void;
  /** 套用原手改稿参考卡至当前段（调用方应走可撤销事务） */
  onApplyOrphanDraft?: (segmentId: string, draft: OrphanedDraftReference) => void;
  /** 提交封面字段（姓名 / 部门 / 技术职务） */
  onUpdateCoverField?: (field: WordCoverEditableField, value: string) => void;
  /** 提交自由文本字段（总体概述、标志性成果、自评等） */
  onUpdateDocField?: (field: WordEditableDocField, value: string) => void;
  /** 撤销 / 重做 */
  onUndo?: () => void;
  onRedo?: () => void;
  /** 返回高级模式第 ② 步 */
  onBackToStep2?: () => void;
  /** 导出正式清稿 (.docx) */
  onExportDocx?: () => void;
  /** 确认定稿并生成 PPT */
  onConfirmFinalizePpt?: () => void;
  /** 忙碌状态 */
  isBusy?: boolean;
  /** 外部错误消息（自动确保以“错误：”开头） */
  errorMessage?: string | null;
  /** 外部状态提示 */
  statusMessage?: string | null;
  /** 供顶栏等外部操作复用内联未确认草稿拦截（P2-4） */
  externalGuardRef?: React.MutableRefObject<((action: WordExternalGuardAction) => void) | null>;
}

const DOC_FIELD_LABELS: Record<WordEditableDocField, string> = {
  goalsOverview: '全所和部门重点工作目标',
  reportOverviewIntro: '总体概述（首段）',
  reportOverviewPillars: '总体概述（重点主线）',
  flagshipSupportAchievements: '支撑类标志性成果',
  flagshipTechAchievements: '技术类标志性成果',
  selfEvaluation: '自我评价',
  effortDirections: '努力方向',
  suggestions: '意见建议',
};

const COVER_FIELD_LABELS: Record<WordCoverEditableField, string> = {
  employeeName: '姓名',
  department: '部门',
  jobTitle: '技术职务',
};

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

function ensureFlagshipPrefix(text: string, prefix: '（1）支撑类：' | '（2）技术类：'): string {
  const trimmed = (text ?? '').trim();
  if (!trimmed) return prefix;
  if (trimmed.replace(/^\((\d)\)/, '（$1）').startsWith(prefix.slice(0, 5))) {
    return trimmed;
  }
  return `${prefix}${trimmed}`;
}

function parsePrefixDisplay(titlePrefix: string): { text: string; bold: boolean } {
  const raw = (titlePrefix ?? '').trim();
  const isWrappedBold = /^\*\*(.+)\*\*$/s.test(raw);
  const text = isWrappedBold ? raw.slice(2, -2).trim() : raw;
  const bold = isWrappedBold || text.startsWith('[') || text.startsWith('【');
  return { text, bold };
}

function formatMonthsLabel(months: readonly number[]): string {
  if (!months || months.length === 0) return '月份未记录';
  const sorted = [...new Set(months)].sort((a, b) => a - b);
  return `${sorted.join('、')} 月`;
}

function isEditableDomTarget(target: EventTarget | null): boolean {
  if (!(target instanceof HTMLElement)) return false;
  const tag = target.tagName;
  if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return true;
  if (target.isContentEditable) return true;
  return false;
}

export function WordFinalizeSplitView(props: WordFinalizeSplitViewProps): JSX.Element {
  const {
    finalized,
    sourceSpanIndex = null,
    manifestEntriesByMonth,
    allocatedCentiDaysBySpanId,
    orphanedDraftsBySegmentId,
    sourceUnavailableMessage = null,
    workspaceKey,
    canUndo = false,
    canRedo = false,
    onCommitSegmentText,
    onRestoreSegmentAuto,
    onApplyOrphanDraft,
    onUpdateCoverField,
    onUpdateDocField,
    onUndo,
    onRedo,
    onBackToStep2,
    onExportDocx,
    onConfirmFinalizePpt,
    isBusy = false,
    errorMessage = null,
    statusMessage = null,
  } = props;

  const derivedWorkspaceKey =
    workspaceKey ?? `${finalized.accountScope}::${finalized.yearKey}::${finalized.sessionEpoch}`;

  const segmentsById = useMemo(() => {
    const map = new Map<string, FinalizedSegmentSnapshot>();
    for (const block of finalized.orderedCategoryBlocks) {
      for (const seg of block.segments) {
        map.set(seg.segmentId, seg);
      }
    }
    return map;
  }, [finalized.orderedCategoryBlocks]);

  // 初始默认选中第一个有效段落的首个分句
  const firstDefaultTarget = useMemo((): ActiveEditTarget | null => {
    for (const block of finalized.orderedCategoryBlocks) {
      if (block.segments.length > 0) {
        const seg = block.segments[0];
        return {
          kind: 'segment',
          segmentId: seg.segmentId,
          clauseId: seg.clauses[0]?.clauseId ?? null,
        };
      }
    }
    return null;
  }, [finalized.orderedCategoryBlocks]);

  const [activeTarget, setActiveTarget] = useState<ActiveEditTarget | null>(firstDefaultTarget);
  const [draftText, setDraftText] = useState<string>(() => {
    if (!firstDefaultTarget || firstDefaultTarget.kind !== 'segment') return '';
    return segmentsById.get(firstDefaultTarget.segmentId)?.resolvedBodyText ?? '';
  });
  const [baselineText, setBaselineText] = useState<string>(draftText);
  const [pendingGuard, setPendingGuard] = useState<PendingGuardAction | null>(null);
  const [selectedSpanId, setSelectedSpanId] = useState<SourceSpanId | null>(null);
  const [localNotice, setLocalNotice] = useState<string | null>(null);

  // 封面原位编辑
  const [editingCoverField, setEditingCoverField] = useState<WordCoverEditableField | null>(null);
  const [coverDraft, setCoverDraft] = useState<string>('');
  const coverCancellingRef = useRef<boolean>(false);

  const textareaRef = useRef<HTMLTextAreaElement | null>(null);
  const runGuardedActionRef = useRef<(action: PendingGuardAction) => void>(() => {});
  const prevWorkspaceKeyRef = useRef<string>(derivedWorkspaceKey);

  // 切换工作区时立即清理全部本地状态
  useEffect(() => {
    if (prevWorkspaceKeyRef.current !== derivedWorkspaceKey) {
      prevWorkspaceKeyRef.current = derivedWorkspaceKey;
      setEditingCoverField(null);
      setCoverDraft('');
      setPendingGuard(null);
      setSelectedSpanId(null);
      setLocalNotice(null);
      setActiveTarget(firstDefaultTarget);
      const nextText =
        firstDefaultTarget && firstDefaultTarget.kind === 'segment'
          ? (segmentsById.get(firstDefaultTarget.segmentId)?.resolvedBodyText ?? '')
          : '';
      setDraftText(nextText);
      setBaselineText(nextText);
    }
  }, [derivedWorkspaceKey, firstDefaultTarget, segmentsById]);

  const activeSegment =
    activeTarget?.kind === 'segment' ? (segmentsById.get(activeTarget.segmentId) ?? null) : null;
  const activeDocField = activeTarget?.kind === 'docField' ? activeTarget.field : null;

  const currentCommittedValue = useMemo((): string => {
    if (activeTarget?.kind === 'segment') {
      return segmentsById.get(activeTarget.segmentId)?.resolvedBodyText ?? '';
    }
    if (activeTarget?.kind === 'docField') {
      return finalized[activeTarget.field] ?? '';
    }
    return '';
  }, [activeTarget, segmentsById, finalized]);

  const isDirty = activeTarget !== null && draftText !== baselineText;

  // 若外部 Undo/Redo 或重算更新了已提交文本且当前无未确认草稿，则同步编辑器基线
  useEffect(() => {
    if (!activeTarget) return;
    if (activeTarget.kind === 'segment' && !segmentsById.has(activeTarget.segmentId)) {
      if (!isDirty) {
        setActiveTarget(firstDefaultTarget);
        const fallback =
          firstDefaultTarget?.kind === 'segment'
            ? (segmentsById.get(firstDefaultTarget.segmentId)?.resolvedBodyText ?? '')
            : '';
        setDraftText(fallback);
        setBaselineText(fallback);
        setSelectedSpanId(null);
      }
      return;
    }
    if (!isDirty && currentCommittedValue !== baselineText) {
      setBaselineText(currentCommittedValue);
      setDraftText(currentCommittedValue);
    }
  }, [activeTarget, segmentsById, currentCommittedValue, baselineText, isDirty, firstDefaultTarget]);

  // 全局撤销/重做快捷键（仅当焦点不在输入框/文本框内时触发，避免干扰原生文本撤销）
  useEffect(() => {
    const onWindowKeyDown = (e: KeyboardEvent): void => {
      if (isEditableDomTarget(e.target)) return;
      const mod = e.ctrlKey || e.metaKey;
      if (!mod) return;
      const key = e.key.toLowerCase();
      if (key === 'z' && !e.shiftKey) {
        if (canUndo && onUndo) {
          e.preventDefault();
          onUndo();
        }
      } else if ((key === 'z' && e.shiftKey) || key === 'y') {
        if (canRedo && onRedo) {
          e.preventDefault();
          onRedo();
        }
      }
    };
    window.addEventListener('keydown', onWindowKeyDown);
    return () => window.removeEventListener('keydown', onWindowKeyDown);
  }, [canUndo, canRedo, onUndo, onRedo]);

  const activeClause = useMemo((): ClauseProvenance | null => {
    if (!activeSegment || activeTarget?.kind !== 'segment') return null;
    if (activeTarget.clauseId) {
      const matched = activeSegment.clauses.find((c) => c.clauseId === activeTarget.clauseId);
      if (matched) return matched;
    }
    return activeSegment.clauses[0] ?? null;
  }, [activeSegment, activeTarget]);

  const activeOrphans = useMemo((): OrphanedDraftReference[] => {
    if (!activeSegment || !orphanedDraftsBySegmentId) return [];
    return orphanedDraftsBySegmentId[activeSegment.segmentId] ?? [];
  }, [activeSegment, orphanedDraftsBySegmentId]);

  const activateTargetDirect = (next: PendingGuardAction): void => {
    switch (next.kind) {
      case 'select_clause': {
        const seg = segmentsById.get(next.segmentId);
        const body = seg?.resolvedBodyText ?? '';
        setActiveTarget({ kind: 'segment', segmentId: next.segmentId, clauseId: next.clauseId });
        setDraftText(body);
        setBaselineText(body);
        setSelectedSpanId(null);
        setLocalNotice(null);
        break;
      }
      case 'select_doc_field': {
        const val = finalized[next.field] ?? '';
        setActiveTarget({ kind: 'docField', field: next.field });
        setDraftText(val);
        setBaselineText(val);
        setSelectedSpanId(null);
        setLocalNotice(null);
        break;
      }
      case 'back_to_step2':
        onBackToStep2?.();
        break;
      case 'export_docx':
        onExportDocx?.();
        break;
      case 'confirm_finalize_ppt':
        onConfirmFinalizePpt?.();
        break;
      case 'restore_auto': {
        onRestoreSegmentAuto(next.segmentId);
        setLocalNotice('已恢复为自动生成稿。');
        break;
      }
      case 'apply_orphan_draft': {
        if (onApplyOrphanDraft) {
          onApplyOrphanDraft(next.segmentId, next.draft);
        } else {
          onCommitSegmentText(next.segmentId, next.draft.customText);
        }
        setDraftText(next.draft.customText);
        setBaselineText(next.draft.customText);
        setLocalNotice('已套用原手改稿（可撤销）。');
        break;
      }
    }
  };

  const commitCurrentDraft = (): boolean => {
    if (!activeTarget) return false;
    if (activeTarget.kind === 'segment') {
      onCommitSegmentText(activeTarget.segmentId, draftText);
      setBaselineText(draftText);
      setLocalNotice(draftText.trim() === '' ? '已清空当前段落。' : '已确认段落修改。');
      return true;
    }
    if (activeTarget.kind === 'docField' && onUpdateDocField) {
      onUpdateDocField(activeTarget.field, draftText);
      setBaselineText(draftText);
      setLocalNotice('已确认内容修改。');
      return true;
    }
    return false;
  };

  const cancelCurrentDraft = (): void => {
    setDraftText(baselineText);
    setPendingGuard(null);
    setLocalNotice('已还原为上次确认内容。');
  };

  const runGuardedAction = (action: PendingGuardAction): void => {
    // 同一段落内切换分句高亮不丢弃正在编辑的草稿
    if (
      action.kind === 'select_clause' &&
      activeTarget?.kind === 'segment' &&
      activeTarget.segmentId === action.segmentId
    ) {
      setActiveTarget({
        kind: 'segment',
        segmentId: action.segmentId,
        clauseId: action.clauseId,
      });
      setSelectedSpanId(null);
      return;
    }

    if (isDirty) {
      setPendingGuard(action);
      return;
    }
    activateTargetDirect(action);
  };
  runGuardedActionRef.current = runGuardedAction;

  useEffect(() => {
    const extRef = props.externalGuardRef;
    if (!extRef) return;
    extRef.current = (action: WordExternalGuardAction) => {
      runGuardedActionRef.current(action);
    };
    return () => {
      extRef.current = null;
    };
  }, [props.externalGuardRef]);

  const handleGuardConfirm = (): void => {
    const action = pendingGuard;
    setPendingGuard(null);
    commitCurrentDraft();
    if (action) {
      activateTargetDirect(action);
    }
  };

  const handleGuardDiscard = (): void => {
    const action = pendingGuard;
    setPendingGuard(null);
    setDraftText(baselineText);
    if (action) {
      activateTargetDirect(action);
    }
  };

  const handleGuardContinue = (): void => {
    setPendingGuard(null);
    textareaRef.current?.focus();
  };

  const handleCopyOrphanText = (text: string): void => {
    if (typeof navigator !== 'undefined' && navigator.clipboard?.writeText) {
      void navigator.clipboard.writeText(text).then(
        () => setLocalNotice('已复制原手改稿文本。'),
        () => setLocalNotice('错误：复制失败，请手动选中复制。'),
      );
      return;
    }
    setLocalNotice('当前环境不支持自动复制，请手动选中原文复制。');
  };

  // 封面编辑
  const beginCoverEdit = (field: WordCoverEditableField, currentVal: string): void => {
    if (!onUpdateCoverField) return;
    coverCancellingRef.current = false;
    setEditingCoverField(field);
    setCoverDraft(currentVal);
  };

  const commitCoverEdit = (): void => {
    if (coverCancellingRef.current) {
      coverCancellingRef.current = false;
      return;
    }
    if (!editingCoverField || !onUpdateCoverField) {
      setEditingCoverField(null);
      setCoverDraft('');
      return;
    }
    const trimmed = coverDraft.trim();
    const field = editingCoverField;
    const original = finalized[field] ?? '';
    setEditingCoverField(null);
    setCoverDraft('');
    if (trimmed === original.trim()) {
      return;
    }
    onUpdateCoverField(field, trimmed);
  };

  const renderCoverRow = (field: WordCoverEditableField, value: string): JSX.Element => {
    const label = COVER_FIELD_LABELS[field];
    const isEditing = editingCoverField === field;
    return (
      <div className="itei-ws-cover-row">
        <span className="itei-ws-cover-label">{label}</span>
        <span className="itei-ws-cover-colon">：</span>
        {isEditing ? (
          <input
            type="text"
            className="itei-ws-cover-input"
            aria-label={`编辑封面${label}`}
            autoFocus
            value={coverDraft}
            onChange={(e) => setCoverDraft(e.target.value)}
            onBlur={commitCoverEdit}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                e.preventDefault();
                commitCoverEdit();
              } else if (e.key === 'Escape') {
                e.preventDefault();
                coverCancellingRef.current = true;
                setEditingCoverField(null);
                setCoverDraft('');
              }
            }}
          />
        ) : (
          <button
            type="button"
            className="itei-ws-cover-btn"
            aria-label={`修改封面${label}：${value || '未填写'}`}
            disabled={!onUpdateCoverField}
            onClick={() => beginCoverEdit(field, value)}
          >
            {value || `点击填写${label}`}
          </button>
        )}
      </div>
    );
  };

  const renderDocFieldBlock = (
    field: WordEditableDocField,
    displayTransform?: (raw: string) => string,
  ): JSX.Element => {
    const label = DOC_FIELD_LABELS[field];
    const isFieldActive = activeTarget?.kind === 'docField' && activeTarget.field === field;
    const rawVal = isFieldActive && isDirty ? draftText : (finalized[field] ?? '');
    const shown = displayTransform ? displayTransform(rawVal) : rawVal;
    const lines = splitLines(shown);

    if (!onUpdateDocField) {
      return (
        <div>
          {lines.length > 0 ? (
            lines.map((line, idx) => (
              <p key={`${field}-${idx}`} className="itei-ws-para">
                {line}
              </p>
            ))
          ) : (
            <p className="itei-ws-para">（未填写）</p>
          )}
        </div>
      );
    }

    return (
      <button
        type="button"
        className={`itei-ws-doc-field-btn ${isFieldActive ? 'is-active' : ''}`.trim()}
        aria-label={`编辑${label}`}
        aria-pressed={isFieldActive}
        onClick={() => runGuardedAction({ kind: 'select_doc_field', field })}
      >
        {lines.length > 0 ? (
          lines.map((line, idx) => (
            <p key={`${field}-${idx}`} className="itei-ws-para">
              {line}
            </p>
          ))
        ) : (
          <p className="itei-ws-para">（点击补充{label}）</p>
        )}
      </button>
    );
  };

  const renderSegmentParagraph = (seg: FinalizedSegmentSnapshot): JSX.Element => {
    const isSegActive = activeTarget?.kind === 'segment' && activeTarget.segmentId === seg.segmentId;
    const isSegPreviewingDirty = isSegActive && isDirty;
    const effectiveBody = isSegPreviewingDirty ? draftText : seg.resolvedBodyText;
    const { text: prefixText, bold: prefixBold } = parsePrefixDisplay(seg.titlePrefix);
    const indexLabel = seg.listIndexLabel ?? '';

    const hasEffectiveBody = effectiveBody.trim().length > 0;
    const bodyAlreadyStartsWithPrefix =
      prefixText.length > 0 && effectiveBody.startsWith(prefixText);

    return (
      <p
        key={seg.segmentId}
        className="itei-ws-para-seg"
        data-segment-id={seg.segmentId}
      >
        {indexLabel ? <span>{indexLabel}</span> : null}
        {prefixText && !bodyAlreadyStartsWithPrefix ? (
          prefixBold ? (
            <strong className="itei-ws-prefix-bold">{prefixText}</strong>
          ) : (
            <span>{prefixText}</span>
          )
        ) : null}

        {!hasEffectiveBody ? (
          <button
            type="button"
            className={`itei-clause-anchor itei-ws-cleared-anchor ${
              isSegActive ? 'is-active' : ''
            }`.trim()}
            aria-label="已清空段落，点击编辑或恢复自动稿"
            aria-pressed={isSegActive}
            onClick={() =>
              runGuardedAction({
                kind: 'select_clause',
                segmentId: seg.segmentId,
                clauseId: seg.clauses[0]?.clauseId ?? null,
              })
            }
          >
            （已清空，点击编辑或恢复自动稿）
          </button>
        ) : isSegPreviewingDirty ? (
          <button
            type="button"
            className="itei-clause-anchor is-active"
            aria-label="正在编辑的段落预览"
            aria-pressed={true}
            onClick={() => textareaRef.current?.focus()}
          >
            {effectiveBody}
          </button>
        ) : seg.clauses.length > 0 ? (
          seg.clauses.map((clause, cIdx) => {
            const isClauseActive =
              isSegActive &&
              (activeTarget?.clauseId
                ? activeTarget.clauseId === clause.clauseId
                : cIdx === 0);
            let clauseDisplay = clause.clauseText;
            if (
              cIdx === 0 &&
              prefixText &&
              !bodyAlreadyStartsWithPrefix &&
              clauseDisplay.startsWith(prefixText)
            ) {
              clauseDisplay = clauseDisplay.slice(prefixText.length);
            }
            return (
              <button
                key={clause.clauseId}
                type="button"
                className={`itei-clause-anchor ${isClauseActive ? 'is-active' : ''}`.trim()}
                data-clause-id={clause.clauseId}
                aria-pressed={isClauseActive}
                onClick={() =>
                  runGuardedAction({
                    kind: 'select_clause',
                    segmentId: seg.segmentId,
                    clauseId: clause.clauseId,
                  })
                }
              >
                {clauseDisplay}
              </button>
            );
          })
        ) : (
          <button
            type="button"
            className={`itei-clause-anchor ${isSegActive ? 'is-active' : ''}`.trim()}
            aria-pressed={isSegActive}
            onClick={() =>
              runGuardedAction({
                kind: 'select_clause',
                segmentId: seg.segmentId,
                clauseId: null,
              })
            }
          >
            {effectiveBody}
          </button>
        )}
      </p>
    );
  };

  const editorLabel = activeSegment
    ? `编辑段落：${activeSegment.titlePrefix || `${activeSegment.categoryId}类条目`}（${formatCentiDays(activeSegment.reconciledCentiDays)} 天）`
    : activeDocField
      ? `编辑内容：${DOC_FIELD_LABELS[activeDocField]}`
      : '段落编辑器';

  return (
    <section className="itei-ws-root" aria-label="高级模式第 ③ 步：Word 定稿与原表切片核对">
      {/* 顶部操作栏 */}
      <div className="itei-ws-toolbar">
        <div className="itei-ws-toolbar-group">
          {onBackToStep2 ? (
            <button
              type="button"
              className="itei-ws-btn"
              disabled={isBusy}
              onClick={() => runGuardedAction({ kind: 'back_to_step2' })}
            >
              <IconArrowLeft size={14} stroke={2} aria-hidden="true" />
              <span>返回第 ② 步</span>
            </button>
          ) : null}
          <span className="itei-ws-toolbar-title">
            <span>③ Word 定稿</span>
          </span>
          <span className="itei-ws-toolbar-meta">
            v{finalized.documentRevision} · 核定总计 {formatCentiDays(finalized.totalAnnualCentiDays)} 天
          </span>
        </div>

        <div className="itei-ws-toolbar-group">
          {onUndo ? (
            <button
              type="button"
              className="itei-ws-btn"
              disabled={!canUndo || isBusy}
              title="撤销（Ctrl+Z）"
              onClick={onUndo}
            >
              <IconArrowBackUp size={14} stroke={2} aria-hidden="true" />
              <span>撤销</span>
            </button>
          ) : null}
          {onRedo ? (
            <button
              type="button"
              className="itei-ws-btn"
              disabled={!canRedo || isBusy}
              title="重做（Ctrl+Shift+Z）"
              onClick={onRedo}
            >
              <IconArrowForwardUp size={14} stroke={2} aria-hidden="true" />
              <span>重做</span>
            </button>
          ) : null}
          {onExportDocx ? (
            <button
              type="button"
              className="itei-ws-btn"
              disabled={isBusy}
              onClick={() => runGuardedAction({ kind: 'export_docx' })}
            >
              <IconFileWord size={14} stroke={2} aria-hidden="true" />
              <span>导出正式清稿 (.docx)</span>
            </button>
          ) : null}
          {onConfirmFinalizePpt ? (
            <button
              type="button"
              className="itei-ws-btn-primary"
              disabled={isBusy}
              onClick={() => runGuardedAction({ kind: 'confirm_finalize_ppt' })}
            >
              <IconPresentation size={14} stroke={2} aria-hidden="true" />
              <span>确认定稿并生成 PPT</span>
            </button>
          ) : null}
        </div>
      </div>

      {/* 错误或状态提示条 */}
      {errorMessage ? (
        <div className="itei-ws-status-bar is-error" role="alert">
          <IconAlertTriangle size={15} stroke={2} aria-hidden="true" />
          <span>{normalizeErrorText(errorMessage)}</span>
        </div>
      ) : statusMessage || localNotice ? (
        <div className="itei-ws-status-bar is-info" role="status">
          <IconCheck size={15} stroke={2} aria-hidden="true" />
          <span>{statusMessage ?? localNotice}</span>
        </div>
      ) : null}

      {/* 双栏主体：左栏 A4 纸面（可缩放） + 右栏常驻切片溯源栏 */}
      <div className="itei-ws-split-body">
        <div className="itei-ws-paper-pane" aria-label="年度考核表 A4 纸面预览">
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
                {/* TR 03..TR 06 */}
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
                    <div className="itei-ws-subhead">1.总体概述</div>
                    {renderDocFieldBlock('reportOverviewIntro')}
                    {renderDocFieldBlock('reportOverviewPillars')}

                    <div className="itei-ws-subhead">2.标志性工作成果说明</div>
                    {renderDocFieldBlock('flagshipSupportAchievements', (v) =>
                      ensureFlagshipPrefix(v, '（1）支撑类：'),
                    )}
                    {renderDocFieldBlock('flagshipTechAchievements', (v) =>
                      ensureFlagshipPrefix(v, '（2）技术类：'),
                    )}

                    <div className="itei-ws-subhead">3.工作执行情况</div>
                    {finalized.orderedCategoryBlocks.map((block) => {
                      const isEmptyZero =
                        block.reconciledCentiDays <= 0 && block.segments.length === 0;
                      if (isEmptyZero) {
                        return (
                          <div key={`cat-${block.categoryId}`}>
                            <div className="itei-ws-cat-title">{block.fullLabel}</div>
                          </div>
                        );
                      }
                      return (
                        <div key={`cat-${block.categoryId}`}>
                          <div className="itei-ws-cat-title">
                            {block.fullLabel}（{formatCentiDays(block.reconciledCentiDays)}天）
                          </div>
                          {block.introText ? (
                            <p className="itei-ws-para">{block.introText}</p>
                          ) : null}
                          {block.segments.map((seg) => renderSegmentParagraph(seg))}
                        </div>
                      );
                    })}
                  </td>
                </tr>
                {/* TR 09..TR 15 */}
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
                  <td colSpan={3} className="itei-ws-row-bold is-center">
                    <div>本部门职工对干部评价</div>
                    <div>（占比30%）</div>
                  </td>
                  <td colSpan={3} className="itei-ws-row-bold is-center">
                    <div>干部年度自评、互评及所领导评价</div>
                    <div>（占比40%）</div>
                  </td>
                  <td colSpan={3} className="itei-ws-row-bold is-center">
                    <div>当年中层干部月考核</div>
                    <div>（占比30%）</div>
                  </td>
                  <td colSpan={1} rowSpan={2} className="itei-ws-row-bold is-center">
                    <div>加权汇</div>
                    <div>总得分</div>
                  </td>
                </tr>

                {/* TR 23 */}
                <tr>
                  <td colSpan={2} className="itei-ws-row-bold is-center">
                    评价人数
                  </td>
                  <td colSpan={1} className="itei-ws-row-bold is-center">
                    得分
                  </td>
                  <td colSpan={1} className="itei-ws-row-bold is-center">
                    评价人数
                  </td>
                  <td colSpan={2} className="itei-ws-row-bold is-center">
                    得分
                  </td>
                  <td colSpan={1} className="itei-ws-row-bold is-center">
                    评价月数
                  </td>
                  <td colSpan={2} className="itei-ws-row-bold is-center">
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
                  <td colSpan={1} className="is-middle">
                    备注
                  </td>
                  <td colSpan={9} className="itei-ws-remark-cell" />
                </tr>
              </tbody>
            </table>
          </article>
        </div>

        {/* 右栏：常驻 MonthlyXlsxSliceInspector（上切片，下编辑器） */}
        <div className="itei-ws-inspector-rail">
          <MonthlyXlsxSliceInspector
            clause={activeDocField ? null : activeClause}
            segment={activeDocField ? null : activeSegment}
            sourceSpanIndex={sourceSpanIndex}
            manifestEntriesByMonth={manifestEntriesByMonth}
            allocatedCentiDaysBySpanId={allocatedCentiDaysBySpanId}
            selectedSpanId={selectedSpanId}
            onSelectSpanId={setSelectedSpanId}
            sourceUnavailableMessage={sourceUnavailableMessage}
          >
            <div className="itei-ws-editor" role="region" aria-label="当前段落编辑器">
              {pendingGuard ? (
                <div className="itei-ws-dirty-guard" role="alert">
                  <span className="itei-ws-dirty-guard-text">
                    <IconAlertTriangle size={14} stroke={2} aria-hidden="true" />
                    <span>当前段落有未确认修改</span>
                  </span>
                  <div className="itei-ws-dirty-guard-actions">
                    <button
                      type="button"
                      className="itei-ws-btn-primary itei-ws-btn-sm"
                      onClick={handleGuardConfirm}
                    >
                      确认修改
                    </button>
                    <button
                      type="button"
                      className="itei-ws-btn-warn"
                      onClick={handleGuardDiscard}
                    >
                      放弃修改
                    </button>
                    <button
                      type="button"
                      className="itei-ws-btn itei-ws-btn-sm"
                      onClick={handleGuardContinue}
                    >
                      继续编辑
                    </button>
                  </div>
                </div>
              ) : null}

              {activeTarget ? (
                <>
                  <div className="itei-ws-editor-head">
                    <label
                      htmlFor="itei-ws-editor-textarea"
                      className="itei-ws-editor-label"
                    >
                      {editorLabel}
                    </label>
                    <span className="itei-ws-editor-hint">
                      Ctrl+Enter 确认 · Esc 取消
                    </span>
                  </div>

                  {activeSegment?.hoursConflictWarning ? (
                    <div className="itei-ws-conflict-note" role="status">
                      <IconAlertTriangle size={14} stroke={2} aria-hidden="true" />
                      <span>
                        {activeSegment.hoursConflictWarning}（当前核定：
                        {formatCentiDays(activeSegment.reconciledCentiDays)} 天）
                      </span>
                    </div>
                  ) : null}

                  <textarea
                    id="itei-ws-editor-textarea"
                    ref={textareaRef}
                    className="itei-ws-editor-textarea"
                    value={draftText}
                    disabled={isBusy}
                    onChange={(e) => {
                      setDraftText(e.target.value);
                      if (pendingGuard) setPendingGuard(null);
                    }}
                    onKeyDown={(e) => {
                      if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
                        e.preventDefault();
                        commitCurrentDraft();
                      } else if (e.key === 'Escape') {
                        e.preventDefault();
                        cancelCurrentDraft();
                      }
                    }}
                  />

                  <div className="itei-ws-editor-footer">
                    <div className="itei-ws-editor-actions">
                      {activeSegment?.isCustomOverridden ? (
                        <button
                          type="button"
                          className="itei-ws-btn itei-ws-btn-sm"
                          disabled={isBusy}
                          onClick={() =>
                            runGuardedAction({
                              kind: 'restore_auto',
                              segmentId: activeSegment.segmentId,
                            })
                          }
                        >
                          <IconRestore size={13} stroke={2} aria-hidden="true" />
                          <span>恢复自动生成稿</span>
                        </button>
                      ) : null}
                      {isDirty ? (
                        <span className="itei-ws-editor-hint">有未确认修改</span>
                      ) : null}
                    </div>

                    <div className="itei-ws-editor-actions">
                      <button
                        type="button"
                        className="itei-ws-btn itei-ws-btn-sm"
                        disabled={!isDirty || isBusy}
                        onClick={cancelCurrentDraft}
                      >
                        <IconX size={13} stroke={2} aria-hidden="true" />
                        <span>取消</span>
                      </button>
                      <button
                        type="button"
                        className="itei-ws-btn-primary itei-ws-btn-sm"
                        disabled={!isDirty || isBusy}
                        onClick={commitCurrentDraft}
                      >
                        <IconCheck size={13} stroke={2} aria-hidden="true" />
                        <span>确认修改</span>
                      </button>
                    </div>
                  </div>

                  {/* 原手改稿参考卡 */}
                  {activeOrphans.length > 0 && activeSegment ? (
                    <div className="itei-ws-orphan-section" aria-label="原手改稿参考卡">
                      <div className="itei-ws-orphan-heading">
                        <IconHistory size={14} stroke={2} aria-hidden="true" />
                        <span>原手改稿参考卡（{activeOrphans.length} 份）</span>
                      </div>
                      {activeOrphans.map((draft) => (
                        <div key={draft.id} className="itei-ws-orphan-card">
                          <div className="itei-ws-orphan-meta">
                            <span className="itei-ws-orphan-name">
                              {draft.originalProjectName}
                            </span>
                            <span className="itei-ws-orphan-months">
                              {formatMonthsLabel(draft.months)}
                            </span>
                          </div>
                          <p className="itei-ws-orphan-preview">
                            {draft.customText || '（原稿为空白）'}
                          </p>
                          <div className="itei-ws-orphan-actions">
                            <button
                              type="button"
                              className="itei-ws-btn itei-ws-btn-sm"
                              onClick={() => handleCopyOrphanText(draft.customText)}
                            >
                              <IconCopy size={13} stroke={2} aria-hidden="true" />
                              <span>复制文本</span>
                            </button>
                            <button
                              type="button"
                              className="itei-ws-btn itei-ws-btn-sm"
                              disabled={isBusy}
                              onClick={() =>
                                runGuardedAction({
                                  kind: 'apply_orphan_draft',
                                  segmentId: activeSegment.segmentId,
                                  draft,
                                })
                              }
                            >
                              <IconEdit size={13} stroke={2} aria-hidden="true" />
                              <span>套用为当前段</span>
                            </button>
                          </div>
                        </div>
                      ))}
                    </div>
                  ) : null}
                </>
              ) : (
                <div className="itei-ws-editor-empty">
                  <span>请在左侧考核表正文中点击任意分句或可编辑段落，开始实时预览与定稿修改。</span>
                </div>
              )}
            </div>
          </MonthlyXlsxSliceInspector>
        </div>
      </div>
    </section>
  );
}
