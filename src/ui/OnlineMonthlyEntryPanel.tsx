import React, { useState } from 'react';
import { IconCalendarPlus, IconDeviceFloppy, IconRefresh, IconUpload } from '@tabler/icons-react';
import { ITEI_CATEGORIES, type ITEICategoryId, type MonthlyFileInput } from '../core/contract';
import { buildMonthlyWorkbookFromOnlineDraft } from '../core/manualEntry';

export interface OnlineMonthlyEntryPanelProps {
  defaultYear: number;
  defaultEmployeeName: string;
  hasActiveData: boolean;
  onAddGeneratedMonthly: (file: MonthlyFileInput) => void;
  onExportWorkspaceJson: () => void;
  onImportWorkspaceJson: (jsonText: string) => void;
  onResetWorkspace: () => void;
}

export function OnlineMonthlyEntryPanel(props: OnlineMonthlyEntryPanelProps): JSX.Element {
  const {
    defaultYear,
    defaultEmployeeName,
    hasActiveData,
    onAddGeneratedMonthly,
    onExportWorkspaceJson,
    onImportWorkspaceJson,
    onResetWorkspace,
  } = props;

  const [isOpen, setIsOpen] = useState(false);
  const [month, setMonth] = useState<number>(11);
  const [empName, setEmpName] = useState<string>(defaultEmployeeName || '');
  const [catId, setCatId] = useState<ITEICategoryId>(6);
  const [days, setDays] = useState<string>('10');
  const [content, setContent] = useState<string>('');
  const [draftItems, setDraftItems] = useState<
    Partial<Record<ITEICategoryId, { content: string; days: number }>>
  >({});
  const [isBuilding, setIsBuilding] = useState(false);

  const handleStageCategory = () => {
    if (!content.trim() && Number(days) <= 0) return;
    setDraftItems((prev) => {
      const existing = prev[catId];
      const mergedContent = existing?.content
        ? `${existing.content}\n${content.trim()}`
        : content.trim();
      const mergedDays = (existing?.days ?? 0) + (Number(days) || 0);
      return {
        ...prev,
        [catId]: { content: mergedContent, days: mergedDays },
      };
    });
    setContent('');
  };

  const handleCommitMonth = async () => {
    const finalEntries = { ...draftItems };
    if (content.trim() || (Object.keys(finalEntries).length === 0 && Number(days) > 0)) {
      const existing = finalEntries[catId];
      finalEntries[catId] = {
        content: existing?.content ? `${existing.content}\n${content.trim()}` : content.trim(),
        days: (existing?.days ?? 0) + (Number(days) || 0),
      };
    }
    if (Object.keys(finalEntries).length === 0) return;

    setIsBuilding(true);
    try {
      const file = await buildMonthlyWorkbookFromOnlineDraft({
        year: defaultYear || 2026,
        month,
        employeeName: (empName || defaultEmployeeName || '考核人').trim(),
        entries: finalEntries,
      });
      onAddGeneratedMonthly(file);
      setDraftItems({});
      setContent('');
      setIsOpen(false);
    } finally {
      setIsBuilding(false);
    }
  };

  const handleSnapshotUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const f = e.target.files?.[0];
    if (!f) return;
    const txt = await f.text();
    onImportWorkspaceJson(txt);
    e.target.value = '';
  };

  return (
    <div className="itei-card" aria-label="在线月报补录与工程快照管理栏">
      <div className="itei-toolbar-row">
        <div className="itei-toolbar-actions">
          <button
            type="button"
            className="itei-btn-secondary"
            onClick={() => setIsOpen((v) => !v)}
          >
            <IconCalendarPlus size={16} stroke={2} />
            <span>{isOpen ? '收起在线月报补录台' : '在线录入 / 粘贴单月总结（如补录11-12月）'}</span>
          </button>
        </div>

        <div className="itei-toolbar-actions">
          {hasActiveData && (
            <button
              type="button"
              className="itei-btn"
              onClick={onExportWorkspaceJson}
            >
              <IconDeviceFloppy size={15} stroke={2} />
              <span>保存工作区快照 (.json)</span>
            </button>
          )}

          <label className="itei-btn">
            <IconUpload size={15} stroke={2} />
            <span>恢复快照 (.json)</span>
            <input
              type="file"
              accept=".json,application/json"
              className="itei-sr-only"
              onChange={(e) => void handleSnapshotUpload(e)}
            />
          </label>

          {hasActiveData && (
            <button type="button" className="itei-btn" onClick={onResetWorkspace}>
              <IconRefresh size={15} stroke={2} />
              <span>清空工作台</span>
            </button>
          )}
        </div>
      </div>

      {isOpen && (
        <div className="itei-online-drawer">
          <div className="itei-grid-form-4">
            <div className="itei-field">
              <label className="itei-label" htmlFor="online-month-select">
                补录考评月份
              </label>
              <select
                id="online-month-select"
                className="itei-select"
                value={month}
                onChange={(e) => setMonth(Number(e.target.value))}
              >
                {[1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12].map((m) => (
                  <option key={m} value={m}>
                    {m}月工作总结
                  </option>
                ))}
              </select>
            </div>

            <div className="itei-field">
              <label className="itei-label" htmlFor="online-emp-input">
                员工姓名
              </label>
              <input
                id="online-emp-input"
                type="text"
                className="itei-input"
                placeholder={defaultEmployeeName || '请输入姓名'}
                value={empName || defaultEmployeeName}
                onChange={(e) => setEmpName(e.target.value)}
              />
            </div>

            <div className="itei-field">
              <label className="itei-label" htmlFor="online-cat-select">
                所属业务类别
              </label>
              <select
                id="online-cat-select"
                className="itei-select"
                value={catId}
                onChange={(e) => setCatId(Number(e.target.value) as ITEICategoryId)}
              >
                {ITEI_CATEGORIES.map((c) => (
                  <option key={c.id} value={c.id}>
                    {c.fullLabel}
                  </option>
                ))}
              </select>
            </div>

            <div className="itei-field">
              <label className="itei-label" htmlFor="online-days-input">
                该类投入天数
              </label>
              <input
                id="online-days-input"
                type="number"
                step="0.5"
                min="0"
                className="itei-input"
                value={days}
                onChange={(e) => setDays(e.target.value)}
              />
            </div>
          </div>

          <div className="itei-field">
            <label className="itei-label" htmlFor="online-content-area">
              月度工作条目文本（支持多行粘贴，例如：(1) 医疗器械产业数据系统 v2 验收上线 - 6）
            </label>
            <textarea
              id="online-content-area"
              className="itei-textarea"
              placeholder="在此粘贴或输入本月该业务类别的工作进展..."
              value={content}
              onChange={(e) => setContent(e.target.value)}
            />
          </div>

          {Object.keys(draftItems).length > 0 && (
            <div className="itei-field">
              <span className="itei-label">本月已暂存分类条目：</span>
              <div>
                {Object.entries(draftItems).map(([cid, val]) => (
                  <span key={cid} className="itei-prov-chip">
                    类别 {cid}：{val?.days}天（{val?.content.slice(0, 24)}...）
                  </span>
                ))}
              </div>
            </div>
          )}

          <div className="itei-toolbar-actions">
            <button type="button" className="itei-btn" onClick={handleStageCategory}>
              暂存当前类别并继续添加其他类
            </button>
            <button
              type="button"
              className="itei-btn-primary"
              disabled={isBuilding}
              onClick={() => void handleCommitMonth()}
            >
              {isBuilding ? '正在合成标准月报并入库...' : `生成并导入 ${month} 月考评数据`}
            </button>
          </div>
        </div>
      )}
    </div>
  );
}
