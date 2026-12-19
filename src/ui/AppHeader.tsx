import React from 'react';
import {
  IconArrowLeft,
  IconChecklist,
  IconFileSpreadsheet,
  IconFileWord,
  IconLoader2,
  IconPackageExport,
  IconPresentation,
  IconSparkles,
} from '@tabler/icons-react';
import iteiLogoUrl from '../../design/itei/assets/Logo/itei-logo.png';
import type { CanonicalAnnualLedger } from '../core/contract';
import { AVAILABLE_SUMMARY_YEARS } from '../core/accountStore';
import { formatDaysValue } from './labels';

export { AVAILABLE_SUMMARY_YEARS };

export type CanvasView = 'word' | 'excel' | 'pptx';

export type WorkspaceSaveStatus = 'idle' | 'saving' | 'saved' | 'failed';

export interface AppHeaderViewer {
  authenticated?: boolean;
  subject?: string;
  username?: string;
  name?: string;
  email?: string;
  role?: string;
}

export interface AppHeaderProps {
  ledger: CanonicalAnnualLedger | null;
  canvasView?: CanvasView;
  onChangeCanvasView?: (view: CanvasView) => void;
  onBackToCalendar?: () => void;
  dataCheckOpen?: boolean;
  pendingCheckCount?: number;
  onToggleDataCheck?: () => void;
  llmStatus: 'offline' | 'ready' | 'running';
  onTriggerLlmEnhance?: () => void;
  onExportXlsx: () => Promise<void>;
  onExportCleanDocx: () => Promise<void>;
  onExportPptx: () => Promise<void>;
  onExportAllZip: () => Promise<void>;
  busyExport: string | null;
  availableYears?: readonly number[];
  selectedYear?: number;
  onSelectYear?: (year: number) => void;
  viewer?: AppHeaderViewer | null;
  onLogout?: () => void;
  isLoggingOut?: boolean;
  saveStatus?: WorkspaceSaveStatus;
  onRetrySave?: () => void;
}

export function AppHeader(props: AppHeaderProps): JSX.Element {
  const {
    ledger,
    canvasView = 'word',
    onChangeCanvasView,
    onBackToCalendar,
    dataCheckOpen = false,
    pendingCheckCount = 0,
    onToggleDataCheck,
    llmStatus,
    onTriggerLlmEnhance,
    onExportXlsx,
    onExportCleanDocx,
    onExportPptx,
    onExportAllZip,
    busyExport,
    availableYears = AVAILABLE_SUMMARY_YEARS,
    selectedYear,
    onSelectYear,
    viewer,
    onLogout,
    isLoggingOut = false,
    saveStatus = 'idle',
    onRetrySave,
  } = props;

  const isBusy = busyExport !== null;
  const viewerDisplayName =
    viewer?.authenticated && (viewer.name || viewer.username || viewer.email || viewer.subject)
      ? viewer.name || viewer.username || viewer.email || viewer.subject
      : null;

  const yearOptions =
    selectedYear !== undefined && !availableYears.includes(selectedYear)
      ? [...availableYears, selectedYear].sort((a, b) => a - b)
      : availableYears;

  const currentExportLabel =
    canvasView === 'word'
      ? busyExport === 'docx-clean'
        ? '正在生成...'
        : '导出 Word'
      : canvasView === 'excel'
        ? busyExport === 'xlsx'
          ? '正在生成...'
          : '导出 Excel'
        : busyExport === 'pptx'
          ? '正在生成...'
          : '导出 PPT';

  const handleExportCurrent = (): void => {
    if (canvasView === 'word') {
      void onExportCleanDocx();
    } else if (canvasView === 'excel') {
      void onExportXlsx();
    } else {
      void onExportPptx();
    }
  };

  return (
    <div className="itei-header-shell">
      {/* 第一行：56px ITEI 渐变身份栏（极简干净，去除了快照、深色切换、旧导出下拉等工程项） */}
      <header className="itei-header" role="banner">
        <div className="itei-header-brand">
          <img
            src={iteiLogoUrl}
            alt="机械工业仪器仪表综合技术经济研究所（ITEI）"
            className="itei-header-logo"
          />
        </div>

        <div className="itei-header-title-wrap">
          <h1 className="itei-header-title">年度工作总结</h1>
        </div>

        <div className="itei-header-spacer" />

        <div className="itei-header-actions">
          {viewerDisplayName ? (
            <span
              className="itei-header-viewer"
              aria-label="当前已登录账号"
              title={viewer?.email || viewer?.username || viewer?.subject || viewerDisplayName}
            >
              {viewerDisplayName}
            </span>
          ) : null}

          {viewer?.authenticated && onLogout ? (
            <button
              type="button"
              className="itei-header-logout-btn"
              disabled={isLoggingOut}
              onClick={onLogout}
            >
              {isLoggingOut ? '正在退出...' : '退出登录'}
            </button>
          ) : null}

          {selectedYear !== undefined && onSelectYear ? (
            <select
              aria-label="切换汇总年度"
              className="itei-header-select"
              value={selectedYear}
              onChange={(e) => {
                const nextYear = Number(e.target.value);
                if (Number.isInteger(nextYear)) {
                  onSelectYear(nextYear);
                }
              }}
            >
              {yearOptions.map((yr) => (
                <option key={yr} value={yr}>
                  {`${yr} 年度`}
                </option>
              ))}
            </select>
          ) : null}

          {ledger ? (
            <span className="itei-header-summary">
              {ledger.meta.employeeName || '未填姓名'} · {ledger.meta.year} 年度（已传{' '}
              {ledger.coveredMonths.length} 个月，共 {formatDaysValue(ledger.totalAnnualDays)} 天）
            </span>
          ) : null}
        </div>
      </header>
      <div className="itei-header-rule" />

      {/* 第二行：46px 全宽白底命令行（仅在工作台视图展示） */}
      {ledger ? (
        <div className="itei-cmdbar" role="toolbar" aria-label="工作台操作栏">
          <div className="itei-cmdbar-left">
            {onBackToCalendar ? (
              <>
                <button
                  type="button"
                  className="itei-cmd-back-btn"
                  onClick={onBackToCalendar}
                >
                  <IconArrowLeft size={15} stroke={2} aria-hidden="true" />
                  <span>返回月历</span>
                </button>
                <span className="itei-cmd-sep" aria-hidden="true" />
              </>
            ) : null}

            <div className="itei-canvas-tabs" role="tablist" aria-label="成稿视图切换">
              <button
                type="button"
                role="tab"
                aria-selected={canvasView === 'word'}
                className={`itei-canvas-tab ${canvasView === 'word' ? 'is-active' : ''}`.trim()}
                onClick={() => onChangeCanvasView?.('word')}
              >
                <IconFileWord size={16} stroke={2} aria-hidden="true" />
                <span>考核表</span>
              </button>

              <button
                type="button"
                role="tab"
                aria-selected={canvasView === 'excel'}
                className={`itei-canvas-tab ${canvasView === 'excel' ? 'is-active' : ''}`.trim()}
                onClick={() => onChangeCanvasView?.('excel')}
              >
                <IconFileSpreadsheet size={16} stroke={2} aria-hidden="true" />
                <span>Excel 台账</span>
              </button>

              <button
                type="button"
                role="tab"
                aria-selected={canvasView === 'pptx'}
                className={`itei-canvas-tab ${canvasView === 'pptx' ? 'is-active' : ''}`.trim()}
                onClick={() => onChangeCanvasView?.('pptx')}
              >
                <IconPresentation size={16} stroke={2} aria-hidden="true" />
                <span>述职 PPT</span>
              </button>
            </div>
          </div>

          <div className="itei-cmdbar-right">
            {saveStatus === 'saved' ? (
              <span className="itei-save-pill is-saved" role="status">
                已自动保存
              </span>
            ) : saveStatus === 'saving' ? (
              <span className="itei-save-pill is-saving" role="status">
                正在保存...
              </span>
            ) : saveStatus === 'failed' ? (
              onRetrySave ? (
                <button
                  type="button"
                  className="itei-save-pill is-failed"
                  role="status"
                  title="本机缓存写入失败，请及时导出文件备份，点击重试保存"
                  onClick={onRetrySave}
                >
                  本地保存失败
                </button>
              ) : (
                <span
                  className="itei-save-pill is-failed"
                  role="status"
                  title="本机缓存写入失败，请及时导出文件备份"
                >
                  本地保存失败
                </span>
              )
            ) : (
              <span className="itei-save-pill is-idle" role="status">
                尚未保存
              </span>
            )}

            {onTriggerLlmEnhance && llmStatus !== 'offline' ? (
              <button
                type="button"
                className="itei-btn itei-btn-sm"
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

            {canvasView !== 'pptx' && onToggleDataCheck ? (
              <button
                type="button"
                className={`itei-btn itei-btn-sm itei-check-toggle ${dataCheckOpen ? 'is-open' : ''}`.trim()}
                aria-pressed={dataCheckOpen}
                onClick={onToggleDataCheck}
              >
                <IconChecklist size={15} stroke={2} aria-hidden="true" />
                <span>{dataCheckOpen ? '收起数据核对' : '数据核对'}</span>
                {pendingCheckCount > 0 ? (
                  <span className="itei-badge-red">{pendingCheckCount}</span>
                ) : (
                  <span className="itei-badge-ok">已对齐</span>
                )}
              </button>
            ) : null}

            <button
              type="button"
              className="itei-btn-primary itei-btn-sm"
              disabled={isBusy}
              onClick={handleExportCurrent}
            >
              {canvasView === 'word' ? (
                <IconFileWord size={15} stroke={2} aria-hidden="true" />
              ) : canvasView === 'excel' ? (
                <IconFileSpreadsheet size={15} stroke={2} aria-hidden="true" />
              ) : (
                <IconPresentation size={15} stroke={2} aria-hidden="true" />
              )}
              <span>{currentExportLabel}</span>
            </button>

            <button
              type="button"
              className="itei-btn-secondary itei-btn-sm"
              disabled={isBusy}
              onClick={() => void onExportAllZip()}
            >
              <IconPackageExport size={15} stroke={2} aria-hidden="true" />
              <span>{busyExport === 'zip' ? '正在打包...' : '打包全部'}</span>
            </button>
          </div>
        </div>
      ) : null}
    </div>
  );
}
