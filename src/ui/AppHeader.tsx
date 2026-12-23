import React, { useState } from 'react';
import { IconLogout, IconRefresh } from '@tabler/icons-react';
import iteiLogoUrl from '../../design/itei/assets/Logo/itei-logo.png';

export const FIXED_SUMMARY_YEAR = 2026;

export interface AppHeaderViewer {
  authenticated?: boolean;
  subject?: string;
  username?: string;
  name?: string;
  email?: string;
  role?: string;
}

export interface AppHeaderProps {
  viewer?: AppHeaderViewer | null;
  onLogout?: () => void;
  isLoggingOut?: boolean;
  sessionSummary?: string | null;
  canReset?: boolean;
  onResetSession?: () => Promise<void> | void;
  isBusy?: boolean;
}

export function AppHeader(props: AppHeaderProps): JSX.Element {
  const {
    viewer,
    onLogout,
    isLoggingOut = false,
    sessionSummary = null,
    canReset = false,
    onResetSession,
    isBusy = false,
  } = props;

  const [confirmingReset, setConfirmingReset] = useState(false);

  const viewerDisplayName =
    viewer?.authenticated && (viewer.name || viewer.username || viewer.email || viewer.subject)
      ? viewer.name || viewer.username || viewer.email || viewer.subject
      : null;

  const handleConfirmReset = (): void => {
    setConfirmingReset(false);
    void onResetSession?.();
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
          <span className="itei-header-track-pill">{FIXED_SUMMARY_YEAR} 年度</span>
        </div>

        <div className="itei-header-spacer" />

        <div className="itei-header-actions">
          {sessionSummary ? <span className="itei-header-summary">{sessionSummary}</span> : null}

          {canReset && onResetSession ? (
            <button
              type="button"
              className="itei-header-reset-btn"
              disabled={isBusy || isLoggingOut}
              aria-expanded={confirmingReset}
              onClick={() => setConfirmingReset((prev) => !prev)}
            >
              <IconRefresh size={14} stroke={2} aria-hidden="true" />
              <span>重新开始</span>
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

      {confirmingReset && canReset && onResetSession ? (
        <div
          className="itei-header-reset-confirm"
          role="region"
          aria-label="重新开始确认"
        >
          <span className="itei-header-reset-confirm-text">
            确定清空当前 2026 年度的姓名、部门、已上传月报、合并记录和预览结果吗？
          </span>
          <div className="itei-header-reset-confirm-actions">
            <button
              type="button"
              className="itei-btn-danger-outline itei-btn-sm"
              disabled={isBusy}
              onClick={handleConfirmReset}
            >
              确认清空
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
