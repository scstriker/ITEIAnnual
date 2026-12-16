import React from 'react';
import {
  IconChevronDown,
  IconChevronUp,
  IconDeviceFloppy,
  IconFileDiff,
  IconFileSpreadsheet,
  IconFileWord,
  IconLoader2,
  IconMoon,
  IconPackageExport,
  IconPresentation,
  IconSparkles,
  IconSun,
} from '@tabler/icons-react';
import iteiLogoUrl from '../../design/itei/assets/Logo/itei-logo.png';
import type { CanonicalAnnualLedger } from '../core/contract';
import { formatDaysValue } from './labels';

export interface PartitionOptionItem {
  key: string;
  label: string;
}

export interface AppHeaderViewer {
  authenticated?: boolean;
  subject?: string;
  name?: string;
  email?: string;
}

export interface AppHeaderProps {
  ledger: CanonicalAnnualLedger | null;
  theme: 'light' | 'dark';
  onToggleTheme: () => void;
  llmStatus: 'offline' | 'ready' | 'running';
  onTriggerLlmEnhance?: () => void;
  onExportWorkspaceJson?: () => void;
  isExportOpen: boolean;
  onToggleExport: () => void;
  onExportXlsx: () => Promise<void>;
  onExportCleanDocx: () => Promise<void>;
  onExportTrackChangesDocx: () => Promise<void>;
  onExportPptx: () => Promise<void>;
  onExportAllZip: () => Promise<void>;
  busyExport: string | null;
  partitions?: PartitionOptionItem[];
  activePartitionKey?: string | null;
  onSelectPartition?: (key: string) => void;
  viewer?: AppHeaderViewer | null;
}

export function AppHeader(props: AppHeaderProps): JSX.Element {
  const {
    ledger,
    theme,
    onToggleTheme,
    llmStatus,
    onTriggerLlmEnhance,
    onExportWorkspaceJson,
    isExportOpen,
    onToggleExport,
    onExportXlsx,
    onExportCleanDocx,
    onExportTrackChangesDocx,
    onExportPptx,
    onExportAllZip,
    busyExport,
    partitions,
    activePartitionKey,
    onSelectPartition,
    viewer,
  } = props;

  const isBusy = busyExport !== null;
  const viewerDisplayName =
    viewer?.authenticated && (viewer.name || viewer.email || viewer.subject)
      ? viewer.name || viewer.email || viewer.subject
      : null;

  return (
    <div className="itei-header-shell">
      <header className="itei-header" role="banner">
        <div className="itei-header-brand">
          <img
            src={iteiLogoUrl}
            alt="机械工业仪器仪表综合技术经济研究所（ITEI）"
            className="itei-header-logo"
          />
        </div>

        <div className="itei-header-title-wrap">
          <h1 className="itei-header-title">年度总结工作台</h1>
        </div>

        <div className="itei-header-spacer" />

        <div className="itei-header-actions">
          {viewerDisplayName ? (
            <span
              className="itei-header-viewer"
              aria-label="当前已登录账号"
              title={viewer?.email || viewer?.subject || viewerDisplayName}
            >
              {viewerDisplayName}
            </span>
          ) : null}

          {partitions && partitions.length > 1 && onSelectPartition ? (
            <select
              aria-label="切换人员与年度工作区"
              className="itei-header-select"
              value={activePartitionKey ?? partitions[0].key}
              onChange={(e) => onSelectPartition(e.target.value)}
            >
              {partitions.map((p) => (
                <option key={p.key} value={p.key}>
                  {p.label}
                </option>
              ))}
            </select>
          ) : null}

          {ledger ? (
            <span className="itei-header-summary">
              {ledger.meta.employeeName || '未填姓名'} · {ledger.meta.year} 年度 ·{' '}
              {ledger.coveredMonths.length} 个月 · 核定 {formatDaysValue(ledger.totalAnnualDays)} 天
            </span>
          ) : null}

          {ledger && onTriggerLlmEnhance && llmStatus !== 'offline' ? (
            <button
              type="button"
              className="itei-header-btn"
              onClick={onTriggerLlmEnhance}
              disabled={llmStatus === 'running'}
            >
              {llmStatus === 'running' ? (
                <IconLoader2 size={15} stroke={2} aria-hidden="true" />
              ) : (
                <IconSparkles size={15} stroke={2} aria-hidden="true" />
              )}
              <span>{llmStatus === 'running' ? '正在智能润色' : '智能润色'}</span>
            </button>
          ) : null}

          {ledger && onExportWorkspaceJson ? (
            <button
              type="button"
              className="itei-header-btn"
              onClick={onExportWorkspaceJson}
            >
              <IconDeviceFloppy size={15} stroke={2} aria-hidden="true" />
              <span>保存快照</span>
            </button>
          ) : null}

          <button
            type="button"
            className="itei-header-btn"
            aria-label={theme === 'dark' ? '切换浅色主题' : '切换深色主题'}
            onClick={onToggleTheme}
          >
            {theme === 'dark' ? (
              <IconSun size={15} stroke={2} aria-hidden="true" />
            ) : (
              <IconMoon size={15} stroke={2} aria-hidden="true" />
            )}
            <span>{theme === 'dark' ? '浅色' : '深色'}</span>
          </button>

          {ledger ? (
            <button
              type="button"
              className="itei-header-btn itei-header-btn-solid"
              aria-expanded={isExportOpen}
              onClick={onToggleExport}
            >
              <span>导出文件</span>
              {isExportOpen ? (
                <IconChevronUp size={15} stroke={2} aria-hidden="true" />
              ) : (
                <IconChevronDown size={15} stroke={2} aria-hidden="true" />
              )}
            </button>
          ) : null}
        </div>
      </header>
      <div className="itei-header-rule" />

      {ledger && isExportOpen ? (
        <div className="itei-export-strip" role="region" aria-label="导出文件选择栏">
          <div className="itei-export-strip-meta">
            全部文件由当前核定台账同步生成（{ledger.meta.year} 年度 · {ledger.projects.length} 项项目 ·{' '}
            {formatDaysValue(ledger.totalAnnualDays)} 天）
          </div>
          <div className="itei-export-strip-actions">
            <button
              type="button"
              className="itei-btn-primary itei-btn-sm"
              disabled={isBusy}
              onClick={() => void onExportCleanDocx()}
            >
              <IconFileWord size={15} stroke={2} aria-hidden="true" />
              <span>{busyExport === 'docx-clean' ? '正在生成...' : '考核表（正式清稿 .docx）'}</span>
            </button>

            <button
              type="button"
              className="itei-btn-secondary itei-btn-sm"
              disabled={isBusy}
              onClick={() => void onExportTrackChangesDocx()}
            >
              <IconFileDiff size={15} stroke={2} aria-hidden="true" />
              <span>{busyExport === 'docx-track' ? '正在生成...' : '考核表（含修订批注 .docx）'}</span>
            </button>

            <button
              type="button"
              className="itei-btn-secondary itei-btn-sm"
              disabled={isBusy}
              onClick={() => void onExportXlsx()}
            >
              <IconFileSpreadsheet size={15} stroke={2} aria-hidden="true" />
              <span>{busyExport === 'xlsx' ? '正在生成...' : '年度台账（.xlsx）'}</span>
            </button>

            <button
              type="button"
              className="itei-btn-secondary itei-btn-sm"
              disabled={isBusy}
              onClick={() => void onExportPptx()}
            >
              <IconPresentation size={15} stroke={2} aria-hidden="true" />
              <span>{busyExport === 'pptx' ? '正在生成...' : '述职报告（.pptx）'}</span>
            </button>

            <button
              type="button"
              className="itei-btn itei-btn-sm"
              disabled={isBusy}
              onClick={() => void onExportAllZip()}
            >
              <IconPackageExport size={15} stroke={2} aria-hidden="true" />
              <span>{busyExport === 'zip' ? '正在打包...' : '打包四件套（.zip）'}</span>
            </button>
          </div>
        </div>
      ) : null}
    </div>
  );
}
