import React, { useRef, useState } from 'react';
import {
  IconCalendarPlus,
  IconDatabaseImport,
  IconFileText,
  IconUpload,
  IconX,
} from '@tabler/icons-react';
import {
  ITEI_CATEGORIES,
  ITEI_CATEGORY_MAP,
  type ITEICategoryId,
  type MonthlyFileInput,
} from '../core/contract';
import { buildMonthlyWorkbookFromOnlineDraft } from '../core/manualEntry';
import { readFileBytes } from './labels';

const MAX_OFFICE_FILE_BYTES = 20 * 1024 * 1024;
const MAX_SNAPSHOT_JSON_BYTES = 50 * 1024 * 1024;

export interface LandingMonthDraft {
  catId: ITEICategoryId;
  days: string;
  content: string;
  stagedEntries: Partial<Record<ITEICategoryId, { content: string; days: number }>>;
}

function createEmptyLandingDraft(): LandingMonthDraft {
  return {
    catId: 6,
    days: '10',
    content: '',
    stagedEntries: {},
  };
}

export interface EmptyImportLandingProps {
  defaultYear: number;
  priorFileName: string | null;
  isProcessing: boolean;
  onUploadMonthly: (files: MonthlyFileInput[], guardToken?: string) => void;
  onUploadPriorDocx: (name: string, buf: Uint8Array, guardToken?: string) => void;
  onLoadDemoSample: () => void;
  onImportWorkspaceJson: (jsonText: string, guardToken?: string) => void;
  onUploadError?: (message: string) => void;
  draftsByMonth?: Record<number, LandingMonthDraft>;
  onChangeDraftsByMonth?: React.Dispatch<
    React.SetStateAction<Record<number, LandingMonthDraft>>
  >;
  onCaptureGuardToken?: () => string;
  onIsGuardTokenValid?: (token?: string) => boolean;
}

export function EmptyImportLanding(props: EmptyImportLandingProps): JSX.Element {
  const {
    defaultYear,
    priorFileName,
    isProcessing,
    onUploadMonthly,
    onUploadPriorDocx,
    onLoadDemoSample,
    onImportWorkspaceJson,
    onUploadError,
    onCaptureGuardToken,
    onIsGuardTokenValid,
  } = props;

  const [isDragActive, setIsDragActive] = useState(false);
  const [showOnlineEntry, setShowOnlineEntry] = useState(false);
  const [month, setMonth] = useState<number>(11);
  const [empName, setEmpName] = useState<string>('');
  const [internalDraftsByMonth, setInternalDraftsByMonth] = useState<
    Record<number, LandingMonthDraft>
  >({});
  const draftsByMonth = props.draftsByMonth ?? internalDraftsByMonth;
  const setDraftsByMonth = props.onChangeDraftsByMonth ?? setInternalDraftsByMonth;
  const [isBuilding, setIsBuilding] = useState(false);

  const monthlyInputRef = useRef<HTMLInputElement | null>(null);
  const priorInputRef = useRef<HTMLInputElement | null>(null);
  const snapshotInputRef = useRef<HTMLInputElement | null>(null);

  const getDraft = (m: number): LandingMonthDraft => draftsByMonth[m] ?? createEmptyLandingDraft();

  const updateDraft = (
    m: number,
    updater: (cur: LandingMonthDraft) => LandingMonthDraft,
  ): void => {
    setDraftsByMonth((prev) => {
      const cur = prev[m] ?? createEmptyLandingDraft();
      return { ...prev, [m]: updater(cur) };
    });
  };

  const activeDraft = getDraft(month);

  const handleMonthlyFileList = async (fileList: FileList | null): Promise<void> => {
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
      selected.map(async (file) => ({
        filename: file.name,
        buffer: await readFileBytes(file),
      })),
    );
    if (onIsGuardTokenValid && !onIsGuardTokenValid(guardToken)) return;
    if (guardToken !== undefined) {
      onUploadMonthly(loaded, guardToken);
    } else {
      onUploadMonthly(loaded);
    }
  };

  const handlePriorChange = async (e: React.ChangeEvent<HTMLInputElement>): Promise<void> => {
    const file = e.target.files?.[0];
    if (!file) return;
    if (file.size > MAX_OFFICE_FILE_BYTES) {
      onUploadError?.(`文件「${file.name}」超过 20 MB 大小上限，请检查后重新选择。`);
      e.target.value = '';
      return;
    }
    const guardToken = onCaptureGuardToken?.();
    e.target.value = '';
    const bytes = await readFileBytes(file);
    if (onIsGuardTokenValid && !onIsGuardTokenValid(guardToken)) return;
    if (guardToken !== undefined) {
      onUploadPriorDocx(file.name, bytes, guardToken);
    } else {
      onUploadPriorDocx(file.name, bytes);
    }
  };

  const handleSnapshotChange = async (e: React.ChangeEvent<HTMLInputElement>): Promise<void> => {
    const file = e.target.files?.[0];
    if (!file) return;
    if (file.size > MAX_SNAPSHOT_JSON_BYTES) {
      onUploadError?.(`快照文件「${file.name}」超过 50 MB 大小上限，请检查后重新选择。`);
      e.target.value = '';
      return;
    }
    const guardToken = onCaptureGuardToken?.();
    e.target.value = '';
    const txt = await file.text();
    if (onIsGuardTokenValid && !onIsGuardTokenValid(guardToken)) return;
    if (guardToken !== undefined) {
      onImportWorkspaceJson(txt, guardToken);
    } else {
      onImportWorkspaceJson(txt);
    }
  };

  const handleStageCategory = (): void => {
    const cur = getDraft(month);
    const trimmed = cur.content.trim();
    const numDays = Number(cur.days) || 0;
    if (!trimmed) return;
    updateDraft(month, (draft) => {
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

  const handleCommitOnline = async (): Promise<void> => {
    const targetMonth = month;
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

    const guardToken = onCaptureGuardToken?.();
    setIsBuilding(true);
    try {
      const file = await buildMonthlyWorkbookFromOnlineDraft({
        year: defaultYear || 2026,
        month: targetMonth,
        employeeName: empName.trim() || '未知姓名',
        entries: finalEntries,
      });
      if (onIsGuardTokenValid && !onIsGuardTokenValid(guardToken)) return;
      setDraftsByMonth((prev) => {
        const next = { ...prev };
        delete next[targetMonth];
        return next;
      });
      setShowOnlineEntry(false);
      if (guardToken !== undefined) {
        onUploadMonthly([file], guardToken);
      } else {
        onUploadMonthly([file]);
      }
    } finally {
      setIsBuilding(false);
    }
  };

  return (
    <main className="itei-landing" aria-label="导入月度工作总结">
      <h2 className="itei-sec-h1">一、导入月度工作总结</h2>
      <p className="itei-landing-lead">
        机械工业仪器仪表综合技术经济研究所（ITEI）年度考核表、工作台账与述职报告整理工具。文件仅在本地浏览器处理，导入后直接进入工作台审阅与导出。
      </p>

      <div
        className={`itei-dropzone ${isDragActive ? 'is-dragover' : ''}`.trim()}
        role="button"
        tabIndex={0}
        aria-label="拖入或点击选择月度考评表 .xlsx 文件"
        onClick={() => monthlyInputRef.current?.click()}
        onKeyDown={(e) => {
          if (e.key === 'Enter' || e.key === ' ') {
            e.preventDefault();
            monthlyInputRef.current?.click();
          }
        }}
        onDragOver={(e) => {
          e.preventDefault();
          setIsDragActive(true);
        }}
        onDragLeave={(e) => {
          e.preventDefault();
          setIsDragActive(false);
        }}
        onDrop={(e) => {
          e.preventDefault();
          setIsDragActive(false);
          void handleMonthlyFileList(e.dataTransfer.files);
        }}
      >
        <div className="itei-dropzone-icon">
          <IconUpload size={28} stroke={2} aria-hidden="true" />
        </div>
        <p className="itei-dropzone-title">
          将 1 至 12 月个人月报 .xlsx 拖入此处，或点击选择文件
        </p>
        <p className="itei-dropzone-hint">
          支持乱序批量导入、缺月自动标示与同月份重传覆盖，载入后自动完成跨月归并。
        </p>
        <div className="itei-dropzone-actions">
          <button
            type="button"
            className="itei-btn-primary"
            disabled={isProcessing}
            onClick={(e) => {
              e.stopPropagation();
              monthlyInputRef.current?.click();
            }}
          >
            <span>{isProcessing ? '正在解析月报...' : '选择月报文件（.xlsx）'}</span>
          </button>

          <button
            type="button"
            className="itei-btn-secondary"
            disabled={isProcessing}
            onClick={(e) => {
              e.stopPropagation();
              onLoadDemoSample();
            }}
          >
            <IconDatabaseImport size={16} stroke={2} aria-hidden="true" />
            <span>载入示例数据（1–10 月）</span>
          </button>
        </div>

        <input
          ref={monthlyInputRef}
          id="itei-monthly-xlsx-input"
          type="file"
          className="itei-sr-only"
          accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
          multiple
          aria-label="选择月度考评表 .xlsx 文件"
          onChange={(e) => {
            void handleMonthlyFileList(e.target.files);
            e.target.value = '';
          }}
        />
      </div>

      <div className="itei-landing-aux">
        <div className="itei-landing-aux-group">
          <button
            type="button"
            className="itei-btn itei-btn-sm"
            onClick={() => setShowOnlineEntry((v) => !v)}
          >
            <IconCalendarPlus size={15} stroke={2} aria-hidden="true" />
            <span>{showOnlineEntry ? '收起在线录入' : '在线录入单月工作'}</span>
          </button>

          <button
            type="button"
            className="itei-btn itei-btn-sm"
            onClick={() => priorInputRef.current?.click()}
          >
            <IconFileText size={15} stroke={2} aria-hidden="true" />
            <span>
              {priorFileName ? `上年基线：${priorFileName}` : '附带上年考核表（可选 .docx）'}
            </span>
          </button>
          <input
            ref={priorInputRef}
            id="itei-prior-docx-input"
            type="file"
            className="itei-sr-only"
            accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            aria-label="选择上年考核表 .docx 文件"
            onChange={(e) => void handlePriorChange(e)}
          />
        </div>

        <button
          type="button"
          className="itei-btn-ghost itei-btn-sm"
          onClick={() => snapshotInputRef.current?.click()}
        >
          <span>恢复进度快照（.json）</span>
        </button>
        <input
          ref={snapshotInputRef}
          type="file"
          className="itei-sr-only"
          accept=".json,application/json"
          aria-label="选择进度快照 .json 文件"
          onChange={(e) => void handleSnapshotChange(e)}
        />
      </div>

      {showOnlineEntry ? (
        <div className="itei-landing-entry" aria-label="在线录入单月工作表单">
          <h3 className="itei-sec-h3">在线录入单月工作记录</h3>
          <div className="itei-landing-entry-grid">
            <div className="itei-field">
              <label className="itei-label" htmlFor="landing-month">
                考评月份
              </label>
              <select
                id="landing-month"
                className="itei-select itei-select-sm"
                value={month}
                onChange={(e) => setMonth(Number(e.target.value))}
              >
                {[1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12].map((m) => (
                  <option key={m} value={m}>
                    {m} 月
                  </option>
                ))}
              </select>
            </div>
            <div className="itei-field">
              <label className="itei-label" htmlFor="landing-emp">
                姓名
              </label>
              <input
                id="landing-emp"
                type="text"
                className="itei-input itei-input-sm"
                placeholder="考核人姓名"
                value={empName}
                onChange={(e) => setEmpName(e.target.value)}
              />
            </div>
            <div className="itei-field">
              <label className="itei-label" htmlFor="landing-cat">
                业务类别
              </label>
              <select
                id="landing-cat"
                className="itei-select itei-select-sm"
                value={activeDraft.catId}
                onChange={(e) =>
                  updateDraft(month, (cur) => ({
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
            </div>
            <div className="itei-field">
              <label className="itei-label" htmlFor="landing-days">
                投入天数
              </label>
              <input
                id="landing-days"
                type="number"
                step="0.5"
                min="0"
                className="itei-input itei-input-sm"
                value={activeDraft.days}
                onChange={(e) =>
                  updateDraft(month, (cur) => ({
                    ...cur,
                    days: e.target.value,
                  }))
                }
              />
            </div>
          </div>

          <div className="itei-field">
            <label className="itei-label" htmlFor="landing-content">
              本月工作内容（支持多行粘贴，每条可带「- 天数」）
            </label>
            <textarea
              id="landing-content"
              className="itei-textarea"
              placeholder="例如：(1) 医疗器械产业数据系统 v2 验收上线 - 6"
              value={activeDraft.content}
              onChange={(e) =>
                updateDraft(month, (cur) => ({
                  ...cur,
                  content: e.target.value,
                }))
              }
            />
          </div>

          {Object.keys(activeDraft.stagedEntries).length > 0 ? (
            <div className="itei-staged-list" aria-label="已暂存业务类别清单">
              {Object.entries(activeDraft.stagedEntries).map(([cid, val]) => (
                <div key={cid} className="itei-staged-row">
                  <span>
                    {ITEI_CATEGORY_MAP[Number(cid) as ITEICategoryId].name} · {val?.days} 天
                  </span>
                  <button
                    type="button"
                    className="itei-icon-btn"
                    aria-label={`移除暂存类别 ${cid}`}
                    onClick={() =>
                      updateDraft(month, (cur) => {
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

          <div className="itei-btn-row">
            <button
              type="button"
              className="itei-btn itei-btn-sm"
              onClick={handleStageCategory}
            >
              <span>暂存并续添他类</span>
            </button>
            <button
              type="button"
              className="itei-btn-primary itei-btn-sm"
              disabled={isBuilding}
              onClick={() => void handleCommitOnline()}
            >
              <span>{isBuilding ? '正在生成...' : `纳入 ${month} 月记录并进入工作台`}</span>
            </button>
            <button
              type="button"
              className="itei-btn itei-btn-sm"
              onClick={() => setShowOnlineEntry(false)}
            >
              <span>取消</span>
            </button>
          </div>
        </div>
      ) : null}

      <section className="itei-landing-section" aria-label="自动生成的交付文件清单">
        <h3 className="itei-sec-h2">
          <span className="itei-sec-h2-num">1.1</span>同步生成的交付文件
        </h3>
        <table className="itei-table itei-table-dense">
          <thead>
            <tr>
              <th>交付文件</th>
              <th>说明</th>
              <th>格式</th>
            </tr>
          </thead>
          <tbody>
            <tr>
              <td>
                <strong>年度考核表（正式清稿 / 含修订批注）</strong>
              </td>
              <td>严格套用本所 10 列考核表版式，全文仿宋四号纯黑，修订版附跨月出处批注</td>
              <td>DOCX</td>
            </tr>
            <tr>
              <td>
                <strong>年度工作台账</strong>
              </td>
              <td>含八大类汇总、12 个月项目演进矩阵、标志性成果台账与工时核对记录</td>
              <td>XLSX</td>
            </tr>
            <tr>
              <td>
                <strong>年度述职报告</strong>
              </td>
              <td>套用本所 16:9 标准母版，按业务大类自动分页排版</td>
              <td>PPTX</td>
            </tr>
          </tbody>
        </table>
      </section>
    </main>
  );
}
