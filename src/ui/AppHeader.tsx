import React, { useState } from 'react';
import { IconLogout, IconRefresh } from '@tabler/icons-react';
import iteiLogoUrl from '../../design/itei/assets/Logo/itei-logo.png';
import { ConfirmActionModal } from './ConfirmActionModal';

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
  const [confirmingLogout, setConfirmingLogout] = useState(false);

  const viewerDisplayName =
    viewer?.authenticated && (viewer.name || viewer.username || viewer.email || viewer.subject)
      ? viewer.name || viewer.username || viewer.email || viewer.subject
      : null;

  const handleConfirmReset = (): void => {
    setConfirmingReset(false);
    void onResetSession?.();
  };

  const handleConfirmLogout = (): void => {
    setConfirmingLogout(false);
    onLogout?.();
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
              onClick={() => setConfirmingReset(true)}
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
              onClick={() => setConfirmingLogout(true)}
            >
              <IconLogout size={14} stroke={2} aria-hidden="true" />
              <span>{isLoggingOut ? '正在退出...' : '退出登录'}</span>
            </button>
          ) : null}
        </div>
      </header>
      <div className="itei-header-rule" />

      <ConfirmActionModal
        isOpen={Boolean(confirmingReset && canReset && onResetSession)}
        title="确认重新开始"
        tone="danger"
        paragraphs={[
          '重新开始会清空您填好的姓名、上传的全部月报以及整理好的内容，需要从头再来。',
          '确定要全部清空吗？',
        ]}
        confirmLabel="确认清空"
        cancelLabel="点错了，返回"
        isBusy={isBusy}
        onConfirm={handleConfirmReset}
        onCancel={() => setConfirmingReset(false)}
      />

      <ConfirmActionModal
        isOpen={Boolean(confirmingLogout && viewer?.authenticated && onLogout)}
        title="确认退出登录"
        tone="danger"
        paragraphs={[
          '退出登录后，刚才上传的月报和还没下载的年度总结都会清空。',
          '请确认总结压缩包已经下载到电脑里了，确定现在退出吗？',
        ]}
        confirmLabel="确定退出"
        cancelLabel="先不退出"
        isBusy={isLoggingOut}
        onConfirm={handleConfirmLogout}
        onCancel={() => setConfirmingLogout(false)}
      />
    </div>
  );
}
