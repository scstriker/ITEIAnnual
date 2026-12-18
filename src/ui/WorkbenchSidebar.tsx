import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  IconArrowBackUp,
  IconEdit,
  IconGitMerge,
  IconPlus,
  IconRefresh,
  IconScale,
  IconTrash,
  IconUpload,
  IconX,
} from '@tabler/icons-react';
import {
  ITEI_CATEGORIES,
  ITEI_CATEGORY_MAP,
  type ArbitrationKind,
  type AttachmentImage,
  type CanonicalAnnualLedger,
  type CanonicalProject,
  type IngestionBundle,
  type ITEICategoryId,
  type MonthlyFileInput,
  type MonthlyReportParsed,
  type UserMetaSupplement,
} from '../core/contract';
import { buildMonthlyWorkbookFromOnlineDraft } from '../core/manualEntry';
import {
  formatDaysValue,
  formatSignedDaysValue,
  getArbitrationKindLabel,
  inferMonthFromFilename,
  isWarningArbitrationKind,
  readFileBytes,
} from './labels';

export type SidebarTab = 'data' | 'check' | 'projects';

export interface MonthInlineDraft {
  catId: ITEICategoryId;
  days: string;
  content: string;
  stagedEntries: Partial<Record<ITEICategoryId, { content: string; days: number }>>;
}

export interface WorkbenchSidebarProps {
  activeTab: SidebarTab;
  onTabChange: (tab: SidebarTab) => void;
  ledger: CanonicalAnnualLedger;
  bundle: IngestionBundle | null;
  seedReports?: MonthlyReportParsed[];
  monthlyFiles: MonthlyFileInput[];
  priorFileName: string | null;
  meta: UserMetaSupplement;
  isProcessing?: boolean;
  canMutateDisambiguation: boolean;
  canUndoProjectPatch: boolean;
  onUploadMonthly: (files: MonthlyFileInput[], guardToken?: string) => void;
  onRemoveMonthlyFile: (index: number) => void;
  onUploadPriorDocx: (name: string, buf: Uint8Array, guardToken?: string) => void;
  onChangeMeta: (next: UserMetaSupplement, guardToken?: string) => void;
  onSelectArbitration: (arbitrationId: string, optionId: string) => void;
  onAcceptAllRecommended: () => void;
  onManualMerge: (
    sourceProjectIds: string[],
    targetCanonicalName: string,
    primaryCategoryId: ITEICategoryId,
  ) => void;
  onManualRename: (projectId: string, canonicalName: string, shortCode?: string) => void;
  onManualRecategorize: (projectId: string, newCategoryId: ITEICategoryId) => void;
  onUndoProjectPatch: () => void;
  onImportWorkspaceJson: (jsonText: string, guardToken?: string) => void;
  onResetWorkspace: () => void;
  onUploadError?: (message: string) => void;
  workspaceKey?: string;
  draftsByMonth?: Record<number, MonthInlineDraft>;
  onChangeDraftsByMonth?: React.Dispatch<React.SetStateAction<Record<number, MonthInlineDraft>>>;
  onCaptureGuardToken?: () => string;
  onIsGuardTokenValid?: (token?: string) => boolean;
}

const ALL_MONTHS = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12] as const;
const MAX_OFFICE_FILE_BYTES = 20 * 1024 * 1024;
const MAX_SNAPSHOT_JSON_BYTES = 50 * 1024 * 1024;
const MAX_ATTACHMENT_IMAGE_BYTES = 10 * 1024 * 1024;

function createEmptyMonthDraft(): MonthInlineDraft {
  return {
    catId: 6,
    days: '10',
    content: '',
    stagedEntries: {},
  };
}

export function WorkbenchSidebar(props: WorkbenchSidebarProps): JSX.Element {
  const {
    activeTab,
    onTabChange,
    ledger,
    bundle,
    seedReports,
    monthlyFiles,
    priorFileName,
    meta,
    isProcessing = false,
    canMutateDisambiguation,
    canUndoProjectPatch,
    onUploadMonthly,
    onRemoveMonthlyFile,
    onUploadPriorDocx,
    onChangeMeta,
    onSelectArbitration,
    onAcceptAllRecommended,
    onManualMerge,
    onManualRename,
    onManualRecategorize,
    onUndoProjectPatch,
    onImportWorkspaceJson,
    onResetWorkspace,
    onUploadError,
    workspaceKey,
    onCaptureGuardToken,
    onIsGuardTokenValid,
  } = props;

  // Data tab: inline month entry state (strictly isolated per workspace partition & month)
  const [entryMonth, setEntryMonth] = useState<number | null>(null);
  const [internalDraftsByMonth, setInternalDraftsByMonth] = useState<
    Record<number, MonthInlineDraft>
  >({});
  const draftsByMonth = props.draftsByMonth ?? internalDraftsByMonth;
  const setDraftsByMonth = props.onChangeDraftsByMonth ?? setInternalDraftsByMonth;
  const [isBuildingMonth, setIsBuildingMonth] = useState(false);

  const metaRef = useRef<UserMetaSupplement>(meta);
  metaRef.current = meta;

  const getDraft = (m: number): MonthInlineDraft => draftsByMonth[m] ?? createEmptyMonthDraft();

  const updateDraft = (m: number, updater: (cur: MonthInlineDraft) => MonthInlineDraft): void => {
    setDraftsByMonth((prev) => {
      const cur = prev[m] ?? createEmptyMonthDraft();
      return { ...prev, [m]: updater(cur) };
    });
  };

  // Meta year local text to allow clearing while retyping
  const [yearDraft, setYearDraft] = useState<string | null>(null);

  // Check tab filter
  const [arbFilter, setArbFilter] = useState<'ALL' | ArbitrationKind>('ALL');

  // Projects tab state
  const [projQuery, setProjQuery] = useState('');
  const [projCatFilter, setProjCatFilter] = useState<number>(0);
  const [selectedProjIds, setSelectedProjIds] = useState<string[]>([]);
  const [mergeName, setMergeName] = useState('');
  const [mergeCat, setMergeCat] = useState<ITEICategoryId>(6);
  const [editingProjId, setEditingProjId] = useState<string | null>(null);
  const [editName, setEditName] = useState('');
  const [editCode, setEditCode] = useState('');

  useEffect(() => {
    setEntryMonth(null);
    setSelectedProjIds([]);
    setEditingProjId(null);
    setYearDraft(null);
  }, [workspaceKey]);

  const addXlsxRef = useRef<HTMLInputElement | null>(null);
  const priorRef = useRef<HTMLInputElement | null>(null);
  const attachRef = useRef<HTMLInputElement | null>(null);
  const snapshotRef = useRef<HTMLInputElement | null>(null);

  const coveredSet = useMemo(() => new Set(ledger.coveredMonths), [ledger.coveredMonths]);
  const missingSet = useMemo(() => new Set(ledger.missingMonths), [ledger.missingMonths]);

  const reportedSum = useMemo(
    () =>
      Math.round(
        ITEI_CATEGORIES.reduce((s, c) => s + ledger.categories[c.id].reportedDaysSum, 0) * 100,
      ) / 100,
    [ledger.categories],
  );
  const reconciledSum = useMemo(
    () =>
      Math.round(
        ITEI_CATEGORIES.reduce((s, c) => s + ledger.categories[c.id].reconciledDays, 0) * 100,
      ) / 100,
    [ledger.categories],
  );
  const isConserved = Math.abs(reconciledSum - ledger.totalAnnualDays) < 1e-6;

  const filteredArbitrations = useMemo(() => {
    if (arbFilter === 'ALL') return ledger.arbitrations;
    return ledger.arbitrations.filter((a) => a.kind === arbFilter);
  }, [ledger.arbitrations, arbFilter]);

  const filteredProjects = useMemo(() => {
    const q = projQuery.trim().toLowerCase();
    return ledger.projects.filter((p) => {
      if (projCatFilter !== 0 && p.categoryId !== projCatFilter) return false;
      if (!q) return true;
      return (
        p.canonicalName.toLowerCase().includes(q) ||
        (p.shortCode ?? '').toLowerCase().includes(q) ||
        p.aliases.some((a) => a.toLowerCase().includes(q))
      );
    });
  }, [ledger.projects, projQuery, projCatFilter]);

  const handleUploadXlsxFiles = async (fileList: FileList | null): Promise<void> => {
    if (!fileList || fileList.length === 0) return;
    const selected = Array.from(fileList).filter((f) => /\.xlsx$/i.test(f.name));
    if (selected.length === 0) return;
    const oversized = selected.find((f) => f.size > MAX_OFFICE_FILE_BYTES);
    if (oversized) {
      onUploadError?.(`文件「${oversized.name}」超过 20 MB 大小上限，请检查后重新选择。`);
      return;
    }
    const guardToken = onCaptureGuardToken?.();
    const loaded: MonthlyFileInput[] = await Promise.all(
      selected.map(async (f) => ({
        filename: f.name,
        buffer: await readFileBytes(f),
        ...(typeof f.lastModified === 'number' && f.lastModified > 0
          ? { lastModified: f.lastModified }
          : {}),
      })),
    );
    if (onIsGuardTokenValid && !onIsGuardTokenValid(guardToken)) return;
    if (guardToken !== undefined) {
      onUploadMonthly(loaded, guardToken);
    } else {
      onUploadMonthly(loaded);
    }
  };

  const handleStageCategory = (): void => {
    if (entryMonth === null) return;
    const cur = getDraft(entryMonth);
    const trimmed = cur.content.trim();
    const numDays = Number(cur.days) || 0;
    if (!trimmed) return;
    updateDraft(entryMonth, (draft) => {
      const existing = draft.stagedEntries[draft.catId];
      return {
        ...draft,
        content: '',
        stagedEntries: {
          ...draft.stagedEntries,
          [draft.catId]: {
            content: existing?.content ? `${existing.content}\n${trimmed}` : trimmed,
            days: (existing?.days ?? 0) + numDays,
          },
        },
      };
    });
  };

  const handleCommitInlineMonth = async (
    mergeMode: 'merge' | 'replace' = 'merge',
  ): Promise<void> => {
    if (entryMonth === null) return;
    const targetMonth = entryMonth;
    const cur = getDraft(targetMonth);
    const finalEntries: Partial<Record<ITEICategoryId, { content: string; days: number }>> = {
      ...cur.stagedEntries,
    };
    const trimmed = cur.content.trim();
    const numDays = Number(cur.days) || 0;
    if (trimmed) {
      const existing = finalEntries[cur.catId];
      finalEntries[cur.catId] = {
        content: existing?.content ? `${existing.content}\n${trimmed}` : trimmed,
        days: (existing?.days ?? 0) + numDays,
      };
    }
    if (Object.keys(finalEntries).length === 0) return;

    const existingReport =
      (bundle?.reports ?? seedReports ?? []).find((r) => r.month === targetMonth) ?? null;

    const guardToken = onCaptureGuardToken?.();
    setIsBuildingMonth(true);
    try {
      const file = await buildMonthlyWorkbookFromOnlineDraft({
        year: existingReport?.yearHint || meta.year || 2026,
        month: targetMonth,
        employeeName: meta.employeeName.trim() || existingReport?.employeeName || '未知姓名',
        entries: finalEntries,
        baseReport: existingReport,
        mergeMode: existingReport ? mergeMode : 'replace',
      });
      if (onIsGuardTokenValid && !onIsGuardTokenValid(guardToken)) return;
      setDraftsByMonth((prev) => {
        const next = { ...prev };
        delete next[targetMonth];
        return next;
      });
      setEntryMonth((prev) => (prev === targetMonth ? null : prev));
      if (guardToken !== undefined) {
        onUploadMonthly([file], guardToken);
      } else {
        onUploadMonthly([file]);
      }
    } finally {
      setIsBuildingMonth(false);
    }
  };

  const handleAttachmentFiles = async (e: React.ChangeEvent<HTMLInputElement>): Promise<void> => {
    const fileList = e.target.files;
    if (!fileList || fileList.length === 0) return;
    const imageFiles = Array.from(fileList).filter(
      (f) => f.type === 'image/png' || f.type === 'image/jpeg' || /\.(png|jpe?g)$/i.test(f.name),
    );
    if (imageFiles.length === 0) return;
    const oversized = imageFiles.find((f) => f.size > MAX_ATTACHMENT_IMAGE_BYTES);
    if (oversized) {
      onUploadError?.(`图片「${oversized.name}」超过 10 MB 大小上限，请压缩后重新上传。`);
      e.target.value = '';
      return;
    }
    const guardToken = onCaptureGuardToken?.();
    e.target.value = '';
    const added: AttachmentImage[] = await Promise.all(
      imageFiles.map(async (file) => {
        const isJpeg = file.type === 'image/jpeg' || /\.jpe?g$/i.test(file.name);
        return {
          filename: file.name,
          mimeType: isJpeg ? 'image/jpeg' : 'image/png',
          data: await readFileBytes(file),
          caption: file.name.replace(/\.[^.]+$/, ''),
        };
      }),
    );
    if (onIsGuardTokenValid && !onIsGuardTokenValid(guardToken)) return;
    const latestMeta = metaRef.current;
    const nextMeta: UserMetaSupplement = {
      ...latestMeta,
      attachments: [...(latestMeta.attachments ?? []), ...added],
    };
    if (guardToken !== undefined) {
      onChangeMeta(nextMeta, guardToken);
    } else {
      onChangeMeta(nextMeta);
    }
  };

  const toggleProjectSelect = (proj: CanonicalProject): void => {
    setSelectedProjIds((prev) => {
      const next = prev.includes(proj.projectId)
        ? prev.filter((id) => id !== proj.projectId)
        : [...prev, proj.projectId];
      if (next.length === 1) {
        const first = ledger.projects.find((p) => p.projectId === next[0]) ?? proj;
        setMergeName(first.canonicalName);
        setMergeCat(first.categoryId);
      }
      return next;
    });
  };

  const handleConfirmMerge = (): void => {
    if (selectedProjIds.length < 2) return;
    const first = ledger.projects.find((p) => p.projectId === selectedProjIds[0]);
    const finalName = mergeName.trim() || first?.canonicalName || '合并项目';
    onManualMerge(selectedProjIds, finalName, mergeCat);
    setSelectedProjIds([]);
    setMergeName('');
  };

  const startProjectEdit = (p: CanonicalProject): void => {
    setEditingProjId(p.projectId);
    setEditName(p.canonicalName);
    setEditCode(p.shortCode ?? '');
  };

  const saveProjectEdit = (projectId: string): void => {
    if (editName.trim()) {
      onManualRename(projectId, editName.trim(), editCode.trim() || undefined);
    }
    setEditingProjId(null);
  };

  const cancelProjectEdit = (): void => {
    setEditingProjId(null);
  };

  const attachments = meta.attachments ?? [];

  return (
    <aside className="itei-sidebar" aria-label="资料、核对与项目控制栏">
      <div className="itei-side-tabs" role="tablist" aria-label="工作台左侧功能切换">
        <button
          type="button"
          role="tab"
          aria-selected={activeTab === 'data'}
          className={`itei-side-tab ${activeTab === 'data' ? 'is-active' : ''}`.trim()}
          onClick={() => onTabChange('data')}
        >
          <span>资料</span>
          <span className="itei-count-muted">{ledger.coveredMonths.length}/12</span>
        </button>

        <button
          type="button"
          role="tab"
          aria-selected={activeTab === 'check'}
          className={`itei-side-tab ${activeTab === 'check' ? 'is-active' : ''}`.trim()}
          onClick={() => onTabChange('check')}
        >
          <span>待核对</span>
          {ledger.arbitrations.length > 0 ? (
            <span className="itei-count-dot">{ledger.arbitrations.length}</span>
          ) : (
            <span className="itei-count-muted">0</span>
          )}
        </button>

        <button
          type="button"
          role="tab"
          aria-selected={activeTab === 'projects'}
          className={`itei-side-tab ${activeTab === 'projects' ? 'is-active' : ''}`.trim()}
          onClick={() => onTabChange('projects')}
        >
          <span>项目</span>
          <span className="itei-count-muted">{ledger.projects.length}</span>
        </button>
      </div>

      {/* ====================================================================
          Tab 1: 资料管理、在线补录与考核人信息
         ==================================================================== */}
      {activeTab === 'data' ? (
        <div>
          <section className="itei-side-section" aria-label="全年月份覆盖与补录">
            <div className="itei-side-head">
              <h2 className="itei-side-title">月度考评表（1–12 月）</h2>
              <button
                type="button"
                className="itei-btn-ghost itei-btn-xs"
                disabled={isProcessing}
                onClick={() => addXlsxRef.current?.click()}
              >
                <IconPlus size={14} stroke={2} aria-hidden="true" />
                <span>追加导入</span>
              </button>
              <input
                ref={addXlsxRef}
                type="file"
                className="itei-sr-only"
                accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                multiple
                aria-label="追加导入月度考评表 .xlsx 文件"
                onChange={(e) => {
                  void handleUploadXlsxFiles(e.target.files);
                  e.target.value = '';
                }}
              />
            </div>

            <div className="itei-month-grid" role="list" aria-label="全年月份覆盖状态">
              {ALL_MONTHS.map((m) => {
                const isCovered = coveredSet.has(m);
                const isMissing = !isCovered && missingSet.has(m);
                const isSelected = entryMonth === m;
                const cls = isSelected
                  ? 'is-selected'
                  : isCovered
                    ? 'is-covered'
                    : isMissing
                      ? 'is-missing'
                      : '';
                return (
                  <button
                    key={m}
                    type="button"
                    role="listitem"
                    data-month={m}
                    className={`itei-month-btn ${cls}`.trim()}
                    title={isCovered ? `${m} 月已导入，点击可在线覆盖或补录` : `点击在线补录 ${m} 月`}
                    onClick={() => setEntryMonth((prev) => (prev === m ? null : m))}
                  >
                    {m} 月
                  </button>
                );
              })}
            </div>
            <p className="itei-caption">点击任意月份可直接在线补录或更新该月工作记录。</p>

            {entryMonth !== null ? (
              <div className="itei-inline-entry" aria-label={`补录 ${entryMonth} 月工作记录`}>
                <div className="itei-side-head">
                  <span className="itei-side-title">
                    {coveredSet.has(entryMonth) ? `更新 ${entryMonth} 月记录` : `补录 ${entryMonth} 月记录`}
                  </span>
                  <button
                    type="button"
                    className="itei-icon-btn"
                    aria-label="关闭月份补录"
                    onClick={() => {
                      setEntryMonth(null);
                    }}
                  >
                    <IconX size={15} stroke={2} aria-hidden="true" />
                  </button>
                </div>

                <div className="itei-inline-entry-row">
                  <select
                    aria-label="补录所属业务类别"
                    className="itei-select itei-select-sm"
                    value={getDraft(entryMonth).catId}
                    onChange={(e) =>
                      updateDraft(entryMonth, (cur) => ({
                        ...cur,
                        catId: Number(e.target.value) as ITEICategoryId,
                      }))
                    }
                  >
                    {ITEI_CATEGORIES.map((c) => (
                      <option key={c.id} value={c.id}>
                        {c.fullLabel}
                      </option>
                    ))}
                  </select>
                  <input
                    type="number"
                    step="0.5"
                    min="0"
                    aria-label="补录投入天数"
                    className="itei-input itei-input-sm"
                    placeholder="天数"
                    value={getDraft(entryMonth).days}
                    onChange={(e) =>
                      updateDraft(entryMonth, (cur) => ({
                        ...cur,
                        days: e.target.value,
                      }))
                    }
                  />
                </div>

                <div className="itei-field">
                  <textarea
                    className="itei-textarea"
                    aria-label="补录工作内容"
                    placeholder="输入或粘贴本月该类工作条目，支持多行"
                    value={getDraft(entryMonth).content}
                    onChange={(e) =>
                      updateDraft(entryMonth, (cur) => ({
                        ...cur,
                        content: e.target.value,
                      }))
                    }
                  />
                </div>

                {Object.keys(getDraft(entryMonth).stagedEntries).length > 0 ? (
                  <div className="itei-staged-list">
                    {Object.entries(getDraft(entryMonth).stagedEntries).map(([cid, val]) => (
                      <div key={cid} className="itei-staged-row">
                        <span>
                          {ITEI_CATEGORY_MAP[Number(cid) as ITEICategoryId].name} · {val?.days} 天
                        </span>
                        <button
                          type="button"
                          className="itei-icon-btn"
                          aria-label={`移除暂存类别 ${cid}`}
                          onClick={() =>
                            updateDraft(entryMonth, (cur) => {
                              const nextStaged = { ...cur.stagedEntries };
                              delete nextStaged[Number(cid) as ITEICategoryId];
                              return { ...cur, stagedEntries: nextStaged };
                            })
                          }
                        >
                          <IconX size={13} stroke={2} aria-hidden="true" />
                        </button>
                      </div>
                    ))}
                  </div>
                ) : null}

                {coveredSet.has(entryMonth) ? (
                  <p className="itei-caption">
                    当前月份已有记录，默认将新增条目合并至原月报；如需清空原记录重填，请点击「整月替换」。
                  </p>
                ) : null}

                <div className="itei-btn-row">
                  <button
                    type="button"
                    className="itei-btn itei-btn-xs"
                    disabled={isBuildingMonth || isProcessing}
                    onClick={handleStageCategory}
                  >
                    暂存并续添他类
                  </button>
                  {coveredSet.has(entryMonth) ? (
                    <button
                      type="button"
                      className="itei-btn itei-btn-xs"
                      disabled={isBuildingMonth || isProcessing}
                      onClick={() => void handleCommitInlineMonth('replace')}
                    >
                      {`整月替换 ${entryMonth} 月`}
                    </button>
                  ) : null}
                  <button
                    type="button"
                    className="itei-btn-primary itei-btn-xs"
                    disabled={isBuildingMonth || isProcessing}
                    onClick={() => void handleCommitInlineMonth('merge')}
                  >
                    {isBuildingMonth
                      ? '正在入库...'
                      : coveredSet.has(entryMonth)
                        ? `合并保存 ${entryMonth} 月`
                        : `保存 ${entryMonth} 月`}
                  </button>
                </div>
              </div>
            ) : null}
          </section>

          <section className="itei-side-section" aria-label="已载入文件清单">
            <div className="itei-side-head">
              <h2 className="itei-side-title">
                已载入文件（{bundle && bundle.reports.length > 0 ? bundle.reports.length : monthlyFiles.length} 份）
              </h2>
              <button
                type="button"
                className="itei-btn-ghost itei-btn-xs"
                onClick={() => priorRef.current?.click()}
              >
                {priorFileName ? '替换上年基线' : '+ 上年考核表'}
              </button>
              <input
                ref={priorRef}
                type="file"
                className="itei-sr-only"
                accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                aria-label="选择上年考核表 .docx 基线文件"
                onChange={(e) => {
                  const f = e.target.files?.[0];
                  if (!f) return;
                  if (f.size > MAX_OFFICE_FILE_BYTES) {
                    onUploadError?.(`文件「${f.name}」超过 20 MB 大小上限，请检查后重新选择。`);
                    e.target.value = '';
                    return;
                  }
                  const guardToken = onCaptureGuardToken?.();
                  e.target.value = '';
                  void readFileBytes(f).then((bytes) => {
                    if (onIsGuardTokenValid && !onIsGuardTokenValid(guardToken)) return;
                    if (guardToken !== undefined) {
                      onUploadPriorDocx(f.name, bytes, guardToken);
                    } else {
                      onUploadPriorDocx(f.name, bytes);
                    }
                  });
                }}
              />
            </div>

            {bundle && bundle.reports.length > 0 ? (
              <>
                <ul className="itei-file-list">
                  {bundle.reports.map((report, idx) => (
                    <li key={`${report.month}-${report.filename}-${idx}`} className="itei-file-row">
                      <span className="itei-file-name" title={report.filename}>
                        {report.filename}
                      </span>
                      <span className="itei-file-meta">
                        {`${report.month} 月 · ${formatDaysValue(report.computedCategorySumDays)} 天`}
                      </span>
                      <button
                        type="button"
                        className="itei-icon-btn"
                        aria-label={`移除文件 ${report.filename}`}
                        onClick={() => onRemoveMonthlyFile(idx)}
                      >
                        <IconTrash size={14} stroke={2} aria-hidden="true" />
                      </button>
                    </li>
                  ))}
                </ul>
                {monthlyFiles.length === 0 ? (
                  <p className="itei-caption">当前数据来自进度快照恢复，可点击上方追加导入月报。</p>
                ) : null}
              </>
            ) : monthlyFiles.length === 0 ? (
              <p className="itei-caption">当前数据来自进度快照恢复，可点击上方追加导入月报。</p>
            ) : (
              <ul className="itei-file-list">
                {monthlyFiles.map((file, idx) => {
                  const m = inferMonthFromFilename(file.filename);
                  const report = bundle?.reports.find((r) => r.filename === file.filename);
                  return (
                    <li key={`${file.filename}-${idx}`} className="itei-file-row">
                      <span className="itei-file-name" title={file.filename}>
                        {file.filename}
                      </span>
                      <span className="itei-file-meta">
                        {report
                          ? `${report.month} 月 · ${formatDaysValue(report.computedCategorySumDays)} 天`
                          : m
                            ? `${m} 月`
                            : '已载入'}
                      </span>
                      <button
                        type="button"
                        className="itei-icon-btn"
                        aria-label={`移除文件 ${file.filename}`}
                        onClick={() => onRemoveMonthlyFile(idx)}
                      >
                        <IconTrash size={14} stroke={2} aria-hidden="true" />
                      </button>
                    </li>
                  );
                })}
              </ul>
            )}

            {priorFileName ? (
              <p className="itei-caption">上年考核表基线：{priorFileName}</p>
            ) : null}
          </section>

          <section className="itei-side-section" aria-label="考核人基本信息">
            <div className="itei-side-head">
              <h2 className="itei-side-title">考核人信息</h2>
              <span className="itei-caption">实时同步考核表</span>
            </div>

            <div className="itei-meta-grid-2">
              <div className="itei-field">
                <label className="itei-label" htmlFor="itei-meta-year">
                  年度<span className="itei-req">*</span>
                </label>
                <input
                  id="itei-meta-year"
                  type="number"
                  className="itei-input itei-input-sm"
                  value={yearDraft !== null ? yearDraft : String(meta.year)}
                  onChange={(e) => {
                    const raw = e.target.value;
                    setYearDraft(raw);
                    const parsed = Number(raw);
                    if (Number.isFinite(parsed) && parsed >= 2000 && parsed <= 2100) {
                      onChangeMeta({ ...meta, year: parsed });
                    }
                  }}
                  onBlur={() => setYearDraft(null)}
                />
              </div>

              <div className="itei-field">
                <label className="itei-label" htmlFor="itei-meta-name">
                  姓名<span className="itei-req">*</span>
                </label>
                <input
                  id="itei-meta-name"
                  type="text"
                  className="itei-input itei-input-sm"
                  value={meta.employeeName}
                  placeholder="请输入姓名"
                  onChange={(e) => onChangeMeta({ ...meta, employeeName: e.target.value })}
                />
              </div>
            </div>

            <div className="itei-field">
              <label className="itei-label" htmlFor="itei-meta-dept">
                所属部门<span className="itei-req">*</span>
              </label>
              <input
                id="itei-meta-dept"
                type="text"
                className="itei-input itei-input-sm"
                value={meta.department}
                placeholder="例如：传感与仪器中心"
                onChange={(e) => onChangeMeta({ ...meta, department: e.target.value })}
              />
            </div>

            <div className="itei-field">
              <label className="itei-label" htmlFor="itei-meta-job-title">
                技术职务<span className="itei-req">*</span>
              </label>
              <input
                id="itei-meta-job-title"
                type="text"
                className="itei-input itei-input-sm"
                value={meta.jobTitle}
                placeholder="例如：工程师"
                onChange={(e) => onChangeMeta({ ...meta, jobTitle: e.target.value })}
              />
            </div>

            <details className="itei-details">
              <summary>补充项（横向合同、年初目标、附图）</summary>
              <div className="itei-details-body">
                <div className="itei-meta-grid-2">
                  <div className="itei-field">
                    <label className="itei-label" htmlFor="itei-meta-horiz-count">
                      横向项数
                    </label>
                    <input
                      id="itei-meta-horiz-count"
                      type="number"
                      min={0}
                      step={1}
                      className="itei-input itei-input-sm"
                      value={meta.horizontalContractCount ?? ''}
                      placeholder="选填"
                      onChange={(e) => {
                        const raw = e.target.value.trim();
                        onChangeMeta({
                          ...meta,
                          horizontalContractCount: raw === '' ? undefined : Number(raw),
                        });
                      }}
                    />
                  </div>
                  <div className="itei-field">
                    <label className="itei-label" htmlFor="itei-meta-horiz-rev">
                      到款额（万元）
                    </label>
                    <input
                      id="itei-meta-horiz-rev"
                      type="number"
                      min={0}
                      step="0.01"
                      className="itei-input itei-input-sm"
                      value={meta.horizontalRevenueWan ?? ''}
                      placeholder="选填"
                      onChange={(e) => {
                        const raw = e.target.value.trim();
                        onChangeMeta({
                          ...meta,
                          horizontalRevenueWan: raw === '' ? undefined : Number(raw),
                        });
                      }}
                    />
                  </div>
                </div>

                <div className="itei-field">
                  <label className="itei-label" htmlFor="itei-meta-goals-override">
                    年初重点目标覆写
                  </label>
                  <textarea
                    id="itei-meta-goals-override"
                    className="itei-textarea"
                    rows={3}
                    value={meta.annualGoalsOverviewOverride ?? ''}
                    placeholder="选填：覆写考核表第一部分工作目标概述"
                    onChange={(e) =>
                      onChangeMeta({ ...meta, annualGoalsOverviewOverride: e.target.value })
                    }
                  />
                </div>

                <div className="itei-field">
                  <div className="itei-side-head">
                    <span className="itei-label">考核表附图（PNG / JPG）</span>
                    <button
                      type="button"
                      className="itei-btn-ghost itei-btn-xs"
                      onClick={() => attachRef.current?.click()}
                    >
                      + 添加图片
                    </button>
                  </div>
                  <input
                    ref={attachRef}
                    id="itei-attachments-input"
                    type="file"
                    className="itei-sr-only"
                    accept="image/png,image/jpeg,.png,.jpg,.jpeg"
                    multiple
                    aria-label="上传考核表附图 PNG 或 JPG"
                    onChange={(e) => void handleAttachmentFiles(e)}
                  />
                  {attachments.length > 0 ? (
                    <div>
                      {attachments.map((att, idx) => (
                        <div key={`${att.filename}-${idx}`} className="itei-attach-row">
                          <div className="itei-attach-top">
                            <span className="itei-file-name">{att.filename}</span>
                            <button
                              type="button"
                              className="itei-icon-btn"
                              aria-label={`移除附件 ${att.filename}`}
                              onClick={() =>
                                onChangeMeta({
                                  ...meta,
                                  attachments: attachments.filter((_, i) => i !== idx),
                                })
                              }
                            >
                              <IconTrash size={13} stroke={2} aria-hidden="true" />
                            </button>
                          </div>
                          <input
                            type="text"
                            className="itei-input itei-input-sm"
                            aria-label={`附件图注 ${att.filename}`}
                            value={att.caption ?? ''}
                            placeholder="填写图注说明"
                            onChange={(e) =>
                              onChangeMeta({
                                ...meta,
                                attachments: attachments.map((item, i) =>
                                  i === idx ? { ...item, caption: e.target.value } : item,
                                ),
                              })
                            }
                          />
                        </div>
                      ))}
                    </div>
                  ) : (
                    <p className="itei-caption">未添加附图，导出时仅排版正文与表格。</p>
                  )}
                </div>
              </div>
            </details>
          </section>

          <section className="itei-side-section" aria-label="八大类核定工时汇总">
            <div className="itei-side-head">
              <h2 className="itei-side-title">八大类核定工时</h2>
              <span className={isConserved ? 'itei-tag itei-tag-ok' : 'itei-tag itei-tag-danger'}>
                {isConserved ? '工时守恒' : '错误：总工时不平'}
              </span>
            </div>

            <table className="itei-table itei-table-dense" aria-label="八大类核定工时对照表">
              <thead>
                <tr>
                  <th>业务类别</th>
                  <th className="is-num">账面</th>
                  <th className="is-num">核定</th>
                </tr>
              </thead>
              <tbody>
                {ITEI_CATEGORIES.map((cat) => {
                  const cl = ledger.categories[cat.id];
                  return (
                    <tr key={cat.id}>
                      <td>{cat.name}</td>
                      <td className="is-num">{formatDaysValue(cl.reportedDaysSum)}</td>
                      <td className="is-num">
                        <strong>{formatDaysValue(cl.reconciledDays)}</strong>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
              <tfoot>
                <tr>
                  <th>合计（净调 {formatSignedDaysValue(reconciledSum - reportedSum)}）</th>
                  <th className="is-num">{formatDaysValue(reportedSum)}</th>
                  <th className="is-num">{formatDaysValue(ledger.totalAnnualDays)}</th>
                </tr>
              </tfoot>
            </table>
          </section>

          <section className="itei-side-section">
            <div className="itei-btn-row">
              <button
                type="button"
                className="itei-btn itei-btn-xs"
                onClick={() => snapshotRef.current?.click()}
              >
                <IconUpload size={13} stroke={2} aria-hidden="true" />
                <span>恢复快照</span>
              </button>
              <input
                ref={snapshotRef}
                type="file"
                className="itei-sr-only"
                accept=".json,application/json"
                aria-label="恢复工作区快照 .json"
                onChange={(e) => {
                  const f = e.target.files?.[0];
                  if (!f) return;
                  if (f.size > MAX_SNAPSHOT_JSON_BYTES) {
                    onUploadError?.(`快照文件「${f.name}」超过 50 MB 大小上限，请检查后重新选择。`);
                    e.target.value = '';
                    return;
                  }
                  const guardToken = onCaptureGuardToken?.();
                  e.target.value = '';
                  void f.text().then((txt) => {
                    if (onIsGuardTokenValid && !onIsGuardTokenValid(guardToken)) return;
                    if (guardToken !== undefined) {
                      onImportWorkspaceJson(txt, guardToken);
                    } else {
                      onImportWorkspaceJson(txt);
                    }
                  });
                }}
              />
              <button
                type="button"
                className="itei-btn-ghost itei-btn-xs"
                title="清空当前账号工作台及本机缓存"
                onClick={onResetWorkspace}
              >
                <IconRefresh size={13} stroke={2} aria-hidden="true" />
                <span>清空重来</span>
              </button>
            </div>
          </section>
        </div>
      ) : null}

      {/* ====================================================================
          Tab 2: 待核对事项（无卡片套娃，1px 分隔列表，即时同步右稿）
         ==================================================================== */}
      {activeTab === 'check' ? (
        <div>
          <div className="itei-proj-toolbar">
            <div className="itei-side-head">
              <h2 className="itei-side-title">异常与归口核对（{ledger.arbitrations.length} 项）</h2>
              <button
                type="button"
                className="itei-btn-secondary itei-btn-xs"
                disabled={ledger.arbitrations.length === 0 || !canMutateDisambiguation}
                onClick={onAcceptAllRecommended}
              >
                <IconScale size={13} stroke={2} aria-hidden="true" />
                <span>全部采用推荐</span>
              </button>
            </div>

            {!canMutateDisambiguation ? (
              <p className="itei-caption">
                当前数据来自旧版快照，仅支持审阅与导出；重新导入月报后可修改核对选项。
              </p>
            ) : null}

            <select
              className="itei-select itei-select-sm"
              aria-label="按核对类型筛选"
              value={arbFilter}
              onChange={(e) => setArbFilter(e.target.value as 'ALL' | ArbitrationKind)}
            >
              <option value="ALL">全部类型（{ledger.arbitrations.length}）</option>
              <option value="HOURS_CONFLICT">工时差异</option>
              <option value="PHANTOM_HOURS_CONFIRM">无正文工时</option>
              <option value="ENTITY_MERGE">跨月更名</option>
              <option value="CATEGORY_DRIFT">跨类归口</option>
              <option value="FRAGMENT_DISCARD">残缺片段</option>
              <option value="PHASE_REGRESSION">阶段回退</option>
            </select>
          </div>

          {filteredArbitrations.length === 0 ? (
            <div className="itei-side-section">
              <p className="itei-muted">当前筛选下无待核对事项，成稿已自动按规则生成。</p>
            </div>
          ) : (
            <div className="itei-arb-list">
              {filteredArbitrations.map((item) => {
                const isWarn = isWarningArbitrationKind(item.kind);
                return (
                  <article
                    key={item.id}
                    data-testid={`arb-item-${item.id}`}
                    className="itei-arb-row"
                  >
                    <div className="itei-arb-meta">
                      <span className={isWarn ? 'itei-arb-kind' : 'itei-arb-kind itei-arb-kind-info'}>
                        {getArbitrationKindLabel(item.kind)}
                      </span>
                      <span>
                        {item.month ? `${item.month} 月` : '跨月'}
                        {item.categoryId ? ` · ${ITEI_CATEGORY_MAP[item.categoryId].name}` : ''}
                      </span>
                    </div>

                    <h3 className="itei-arb-title">{item.title}</h3>
                    <p className="itei-arb-summary">{item.summary}</p>

                    {item.evidenceQuotes.length > 0 ? (
                      <div className="itei-arb-quote">{item.evidenceQuotes[0]}</div>
                    ) : null}

                    <div className="itei-arb-options" role="radiogroup" aria-label={item.title}>
                      {item.options.map((opt) => {
                        const isSelected = item.selectedOptionId === opt.optionId;
                        const isRecommended = item.recommendedOptionId === opt.optionId;
                        return (
                          <label
                            key={opt.optionId}
                            className={`itei-arb-opt ${isSelected ? 'is-selected' : ''}`.trim()}
                          >
                            <input
                              type="radio"
                              name={`arb-${item.id}`}
                              value={opt.optionId}
                              checked={isSelected}
                              disabled={!canMutateDisambiguation}
                              onChange={() => onSelectArbitration(item.id, opt.optionId)}
                            />
                            <div>
                              <span className="itei-arb-opt-label">
                                {opt.label}
                                {isRecommended && !opt.label.includes('推荐') ? '（推荐）' : ''}
                              </span>
                              <span className="itei-arb-opt-desc">{opt.description}</span>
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
      ) : null}

      {/* ====================================================================
          Tab 3: 项目台账（搜索、勾选合并、就地改名含取消、改类别、撤销）
         ==================================================================== */}
      {activeTab === 'projects' ? (
        <div>
          <div className="itei-proj-toolbar">
            <div className="itei-side-head">
              <h2 className="itei-side-title">项目归并台账（{ledger.projects.length} 项）</h2>
              {canUndoProjectPatch ? (
                <button
                  type="button"
                  className="itei-btn-ghost itei-btn-xs"
                  onClick={onUndoProjectPatch}
                >
                  <IconArrowBackUp size={13} stroke={2} aria-hidden="true" />
                  <span>撤销上次调整</span>
                </button>
              ) : null}
            </div>

            <input
              type="search"
              className="itei-input itei-input-sm"
              placeholder="搜索项目名称、简称或曾用名"
              aria-label="搜索项目名称"
              value={projQuery}
              onChange={(e) => setProjQuery(e.target.value)}
            />

            <select
              className="itei-select itei-select-sm"
              aria-label="按业务大类筛选项目"
              value={projCatFilter}
              onChange={(e) => setProjCatFilter(Number(e.target.value))}
            >
              <option value={0}>全部八大业务类别</option>
              {ITEI_CATEGORIES.map((c) => (
                <option key={c.id} value={c.id}>
                  {c.fullLabel}
                </option>
              ))}
            </select>
          </div>

          {selectedProjIds.length >= 2 && canMutateDisambiguation ? (
            <div className="itei-merge-bar" role="region" aria-label="合并选中项目控制栏">
              <span className="itei-side-title">已勾选 {selectedProjIds.length} 项待合并</span>
              <input
                type="text"
                className="itei-input itei-input-sm"
                placeholder="合并后的项目规范名称"
                value={mergeName}
                onChange={(e) => setMergeName(e.target.value)}
              />
              <select
                className="itei-select itei-select-sm"
                aria-label="合并后归属业务类别"
                value={mergeCat}
                onChange={(e) => setMergeCat(Number(e.target.value) as ITEICategoryId)}
              >
                {ITEI_CATEGORIES.map((c) => (
                  <option key={c.id} value={c.id}>
                    归入：{c.name}
                  </option>
                ))}
              </select>
              <div className="itei-btn-row">
                <button
                  type="button"
                  className="itei-btn-primary itei-btn-xs"
                  onClick={handleConfirmMerge}
                >
                  <IconGitMerge size={13} stroke={2} aria-hidden="true" />
                  <span>合并选中项目</span>
                </button>
                <button
                  type="button"
                  className="itei-btn itei-btn-xs"
                  onClick={() => setSelectedProjIds([])}
                >
                  取消勾选
                </button>
              </div>
            </div>
          ) : null}

          <div>
            {filteredProjects.map((p) => {
              const isChecked = selectedProjIds.includes(p.projectId);
              const isEditing = editingProjId === p.projectId;
              const extraAliases = p.aliases.filter((a) => a !== p.canonicalName);

              return (
                <div
                  key={p.projectId}
                  className={`itei-proj-row ${isChecked ? 'is-checked' : ''}`.trim()}
                >
                  <div className="itei-proj-top">
                    <label className="itei-proj-check-label">
                      <input
                        type="checkbox"
                        aria-label={`选择项目 ${p.canonicalName}`}
                        checked={isChecked}
                        disabled={!canMutateDisambiguation}
                        onChange={() => toggleProjectSelect(p)}
                      />
                      <span className="itei-proj-name">
                        {p.canonicalName}
                        {p.shortCode && p.shortCode !== p.canonicalName ? `（${p.shortCode}）` : ''}
                      </span>
                    </label>
                    <span className="itei-proj-days">{formatDaysValue(p.totalDays)} 天</span>
                  </div>

                  <div className="itei-proj-sub">
                    {p.startPhase} → {p.currentPhase} · {p.activeMonths.map((m) => `${m} 月`).join('、')}
                    {extraAliases.length > 0 ? ` · 曾用名：${extraAliases.join(' / ')}` : ''}
                  </div>

                  {isEditing ? (
                    <div className="itei-proj-edit">
                      <input
                        type="text"
                        className="itei-input itei-input-sm"
                        aria-label="修改项目规范名称"
                        value={editName}
                        placeholder="项目规范名称"
                        onChange={(e) => setEditName(e.target.value)}
                        onKeyDown={(e) => {
                          if (e.key === 'Enter') saveProjectEdit(p.projectId);
                          if (e.key === 'Escape') cancelProjectEdit();
                        }}
                      />
                      <input
                        type="text"
                        className="itei-input itei-input-sm"
                        aria-label="修改项目简称"
                        value={editCode}
                        placeholder="简称或代号（选填）"
                        onChange={(e) => setEditCode(e.target.value)}
                        onKeyDown={(e) => {
                          if (e.key === 'Enter') saveProjectEdit(p.projectId);
                          if (e.key === 'Escape') cancelProjectEdit();
                        }}
                      />
                      <div className="itei-btn-row">
                        <button
                          type="button"
                          className="itei-btn-primary itei-btn-xs"
                          onClick={() => saveProjectEdit(p.projectId)}
                        >
                          保存
                        </button>
                        <button
                          type="button"
                          className="itei-btn itei-btn-xs"
                          onClick={cancelProjectEdit}
                        >
                          取消
                        </button>
                      </div>
                    </div>
                  ) : (
                    <div className="itei-proj-controls">
                      <select
                        className="itei-select itei-select-sm"
                        aria-label={`调整 ${p.canonicalName} 业务类别`}
                        value={p.categoryId}
                        disabled={!canMutateDisambiguation}
                        onChange={(e) =>
                          onManualRecategorize(
                            p.projectId,
                            Number(e.target.value) as ITEICategoryId,
                          )
                        }
                      >
                        {ITEI_CATEGORIES.map((c) => (
                          <option key={c.id} value={c.id}>
                            {c.fullLabel}
                          </option>
                        ))}
                      </select>
                      <button
                        type="button"
                        className="itei-btn itei-btn-xs"
                        disabled={!canMutateDisambiguation}
                        onClick={() => startProjectEdit(p)}
                      >
                        <IconEdit size={13} stroke={2} aria-hidden="true" />
                        <span>改名</span>
                      </button>
                    </div>
                  )}
                </div>
              );
            })}
          </div>
        </div>
      ) : null}
    </aside>
  );
}
