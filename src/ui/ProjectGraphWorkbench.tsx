import React, { useMemo, useState } from 'react';
import { IconEdit, IconGitMerge, IconSearch, IconTag } from '@tabler/icons-react';
import {
  ITEI_CATEGORIES,
  ITEI_CATEGORY_MAP,
  type CanonicalProject,
  type ITEICategoryId,
} from '../core/contract';

export interface ProjectGraphWorkbenchProps {
  projects: CanonicalProject[];
  onManualMerge: (sourceProjectIds: string[], targetCanonicalName: string, primaryCategoryId: ITEICategoryId) => void;
  onManualRename: (projectId: string, canonicalName: string, shortCode?: string) => void;
  onManualRecategorize: (projectId: string, newCategoryId: ITEICategoryId) => void;
}

export function ProjectGraphWorkbench(props: ProjectGraphWorkbenchProps): JSX.Element {
  const { projects, onManualMerge, onManualRename, onManualRecategorize } = props;
  const [query, setQuery] = useState('');
  const [catFilter, setCatFilter] = useState<number>(0);
  const [selectedIds, setSelectedIds] = useState<string[]>([]);
  const [mergeNameInput, setMergeNameInput] = useState('');
  const [mergeCategory, setMergeCategory] = useState<ITEICategoryId>(6);
  const [editingId, setEditingId] = useState<string | null>(null);
  const [editName, setEditName] = useState('');
  const [editCode, setEditCode] = useState('');

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    return projects.filter((p) => {
      if (catFilter !== 0 && p.categoryId !== catFilter) return false;
      if (!q) return true;
      return (
        p.canonicalName.toLowerCase().includes(q) ||
        (p.shortCode ?? '').toLowerCase().includes(q) ||
        p.aliases.some((a) => a.toLowerCase().includes(q))
      );
    });
  }, [projects, query, catFilter]);

  const toggleSelect = (id: string, proj: CanonicalProject) => {
    setSelectedIds((prev) => {
      const next = prev.includes(id) ? prev.filter((x) => x !== id) : [...prev, id];
      if (next.length === 1) {
        setMergeNameInput(proj.canonicalName);
        setMergeCategory(proj.categoryId);
      }
      return next;
    });
  };

  const handleConfirmMerge = () => {
    if (selectedIds.length < 2) return;
    const firstProj = projects.find((p) => p.projectId === selectedIds[0]);
    const finalName = mergeNameInput.trim() || firstProj?.canonicalName || '归并项目';
    onManualMerge(selectedIds, finalName, mergeCategory);
    setSelectedIds([]);
    setMergeNameInput('');
  };

  const startEdit = (p: CanonicalProject) => {
    setEditingId(p.projectId);
    setEditName(p.canonicalName);
    setEditCode(p.shortCode ?? '');
  };

  const saveEdit = (projectId: string) => {
    if (editName.trim()) {
      onManualRename(projectId, editName.trim(), editCode.trim() || undefined);
    }
    setEditingId(null);
  };

  return (
    <div className="itei-card" aria-label="项目实体图谱与交互归并台">
      <div className="itei-section-title">
        <span>项目实体图谱与手工合拆工作台（共 {projects.length} 项规范实体）</span>
      </div>

      <div className="itei-toolbar-row">
        <div className="itei-toolbar-actions">
          <IconSearch size={16} stroke={2} />
          <input
            type="search"
            className="itei-input itei-w-search"
            placeholder="搜索项目名称、简称或曾用名..."
            value={query}
            onChange={(e) => setQuery(e.target.value)}
          />
          <select
            className="itei-select itei-w-cat"
            aria-label="按业务大类筛选实体"
            value={catFilter}
            onChange={(e) => setCatFilter(Number(e.target.value))}
          >
            <option value={0}>全部八大业务类别</option>
            {ITEI_CATEGORIES.map((c) => (
              <option key={c.id} value={c.id}>
                {c.fullLabel}
              </option>
            ))}
          </select>
        </div>

        {selectedIds.length >= 2 && (
          <div className="itei-toolbar-actions" role="region" aria-label="批量合并项目控制栏">
            <span className="itei-tag itei-badge-info">已勾选 {selectedIds.length} 项待合并</span>
            <input
              type="text"
              className="itei-input itei-w-merge"
              placeholder="合并后的规范项目名称"
              value={mergeNameInput}
              onChange={(e) => setMergeNameInput(e.target.value)}
            />
            <select
              className="itei-select itei-w-cat"
              value={mergeCategory}
              onChange={(e) => setMergeCategory(Number(e.target.value) as ITEICategoryId)}
            >
              {ITEI_CATEGORIES.map((c) => (
                <option key={c.id} value={c.id}>
                  归入：{c.name}
                </option>
              ))}
            </select>
            <button type="button" className="itei-btn-accent" onClick={handleConfirmMerge}>
              <IconGitMerge size={15} stroke={2} />
              <span>合并选中项目</span>
            </button>
          </div>
        )}
      </div>

      <table className="itei-table">
        <thead>
          <tr>
            <th>勾选合并</th>
            <th>规范项目名称 / 简称</th>
            <th>跨月曾用名与裂变溯源</th>
            <th>所属业务大类（可直改）</th>
            <th>阶段轨迹</th>
            <th>活跃月份</th>
            <th>核定工时</th>
            <th>操作</th>
          </tr>
        </thead>
        <tbody>
          {filtered.map((p) => {
            const isChecked = selectedIds.includes(p.projectId);
            const isEditing = editingId === p.projectId;
            return (
              <tr key={p.projectId}>
                <td>
                  <input
                    type="checkbox"
                    aria-label={`选择项目 ${p.canonicalName}`}
                    checked={isChecked}
                    onChange={() => toggleSelect(p.projectId, p)}
                  />
                </td>
                <td>
                  {isEditing ? (
                    <div className="itei-inline-edit">
                      <input
                        type="text"
                        className="itei-input"
                        value={editName}
                        placeholder="规范项目名称"
                        onChange={(e) => setEditName(e.target.value)}
                      />
                      <input
                        type="text"
                        className="itei-input"
                        value={editCode}
                        placeholder="简称/代号(可选)"
                        onChange={(e) => setEditCode(e.target.value)}
                      />
                      <button
                        type="button"
                        className="itei-btn-primary"
                        onClick={() => saveEdit(p.projectId)}
                      >
                        保存
                      </button>
                    </div>
                  ) : (
                    <div>
                      <strong>{p.canonicalName}</strong>
                      {p.shortCode && p.shortCode !== p.canonicalName ? (
                        <span className="itei-tag">简称：{p.shortCode}</span>
                      ) : null}
                    </div>
                  )}
                </td>
                <td>
                  {p.aliases.map((a) => (
                    <span key={a} className="itei-prov-chip">
                      {a}
                    </span>
                  ))}
                  {p.parentProjectId ? (
                    <span className="itei-tag itei-badge-info">原型裂变子项</span>
                  ) : null}
                  {p.childProjectIds.length > 0 ? (
                    <span className="itei-tag itei-badge-info">
                      裂变派生 {p.childProjectIds.length} 项
                    </span>
                  ) : null}
                </td>
                <td>
                  <select
                    className="itei-select"
                    aria-label={`调整 ${p.canonicalName} 业务类别`}
                    value={p.categoryId}
                    onChange={(e) =>
                      onManualRecategorize(p.projectId, Number(e.target.value) as ITEICategoryId)
                    }
                  >
                    {ITEI_CATEGORIES.map((c) => (
                      <option key={c.id} value={c.id}>
                        {c.fullLabel}
                      </option>
                    ))}
                  </select>
                </td>
                <td>
                  <span className="itei-tag">
                    {p.startPhase} → {p.currentPhase}
                  </span>
                </td>
                <td>{p.activeMonths.map((m) => `${m}月`).join(', ')}</td>
                <td>
                  <strong>{p.totalDays}</strong> 天
                </td>
                <td>
                  <button
                    type="button"
                    className="itei-btn"
                    onClick={() => startEdit(p)}
                  >
                    <IconEdit size={14} stroke={2} />
                    <span>改名</span>
                  </button>
                </td>
              </tr>
            );
          })}
        </tbody>
      </table>
    </div>
  );
}
