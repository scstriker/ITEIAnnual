import React, { useState } from 'react';
import { IconAlertCircle, IconLogout, IconRefresh } from '@tabler/icons-react';
import iteiLogoUrl from '../../design/itei/assets/Logo/itei-logo.png';
import { AVAILABLE_SUMMARY_YEARS } from '../core/accountStore';

export { AVAILABLE_SUMMARY_YEARS };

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
  availableYears?: readonly number[];
  selectedYear?: number;
  onSelectYear?: (year: number) => void;
  viewer?: AppHeaderViewer | null;
  onLogout?: () => void;
  isLoggingOut?: boolean;
  saveStatus?: WorkspaceSaveStatus;
  onRetrySave?: () => void;
  sessionSummary?: string | null;
  trackLabel?: string | null;
  canResetYear?: boolean;
  onResetCurrentYear?: () => Promise<void> | void;
  isResetting?: boolean;
  /** 仅用于隐藏或禁用顶栏年度切换等操作（例如正在处理关键事务时） */
  disableYearSwitch?: boolean;
}

export function AppHeader(props: AppHeaderProps): JSX.Element {
  const {
    availableYears = AVAILABLE_SUMMARY_YEARS,
    selectedYear,
    onSelectYear,
    viewer,
    onLogout,
    isLoggingOut = false,
    saveStatus = 'idle',
    onRetrySave,
    sessionSummary = null,
    trackLabel = null,
    canResetYear = false,
    onResetCurrentYear,
    isResetting = false,
    disableYearSwitch = false,
  } = props;

  const [confirmingReset, setConfirmingReset] = useState(false);

  const viewerDisplayName =
    viewer?.authenticated && (viewer.name || viewer.username || viewer.email || viewer.subject)
      ? viewer.name || viewer.username || viewer.email || viewer.subject
      : null;

  const yearOptions =
    selectedYear !== undefined && !availableYears.includes(selectedYear)
      ? [...availableYears, selectedYear].sort((a, b) => a - b)
      : availableYears;

  const handleConfirmReset = (): void => {
    setConfirmingReset(false);
    void onResetCurrentYear?.();
  };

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
          <h1 className="itei-header-title">年度工作总结</h1>
          {trackLabel ? <span className="itei-header-track-pill">{trackLabel}</span> : null}
        </div>

        <div className="itei-header-spacer" />

        <div className="itei-header-actions">
          {sessionSummary ? <span className="itei-header-summary">{sessionSummary}</span> : null}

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
                <IconAlertCircle size={14} stroke={2} aria-hidden="true" />
                <span>错误：本地保存失败</span>
              </button>
            ) : (
              <span
                className="itei-save-pill is-failed"
                role="status"
                title="本机缓存写入失败，请及时导出文件备份"
              >
                <IconAlertCircle size={14} stroke={2} aria-hidden="true" />
                <span>错误：本地保存失败</span>
              </span>
            )
          ) : (
            <span className="itei-save-pill is-idle" role="status">
              尚未保存
            </span>
          )}

          {selectedYear !== undefined && onSelectYear ? (
            <select
              aria-label="切换汇总年度"
              className="itei-header-select"
              value={selectedYear}
              disabled={disableYearSwitch || isLoggingOut}
              onChange={(e) => {
                const nextYear = Number(e.target.value);
                if (Number.isInteger(nextYear)) {
                  setConfirmingReset(false);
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

          {canResetYear && onResetCurrentYear ? (
            <button
              type="button"
              className="itei-header-reset-btn"
              disabled={isResetting || isLoggingOut}
              aria-expanded={confirmingReset}
              onClick={() => setConfirmingReset((prev) => !prev)}
            >
              <IconRefresh size={14} stroke={2} aria-hidden="true" />
              <span>{isResetting ? '正在重置...' : '重新开始'}</span>
            </button>
          ) : null}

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
              <IconLogout size={14} stroke={2} aria-hidden="true" />
              <span>{isLoggingOut ? '正在退出...' : '退出登录'}</span>
            </button>
          ) : null}
        </div>
      </header>
      <div className="itei-header-rule" />

      {confirmingReset && canResetYear && onResetCurrentYear ? (
        <div
          className="itei-header-reset-confirm"
          role="region"
          aria-label="重新开始确认"
        >
          <span className="itei-header-reset-confirm-text">
            {selectedYear !== undefined
              ? `确定清空 ${selectedYear} 年度的已锁源文件、核对决策与编辑内容吗？其他年度数据不受影响。`
              : '确定清空当前年度的已锁源文件、核对决策与编辑内容吗？其他年度数据不受影响。'}
          </span>
          <div className="itei-header-reset-confirm-actions">
            <button
              type="button"
              className="itei-btn-danger-outline itei-btn-sm"
              disabled={isResetting}
              onClick={handleConfirmReset}
            >
              确认清空当前年度
            </button>
            <button
              type="button"
              className="itei-btn-secondary itei-btn-sm"
              onClick={() => setConfirmingReset(false)}
            >
              取消
            </button>
          </div>
        </div>
      ) : null}
    </div>
  );
}
