import React, { useEffect, useRef, useState } from 'react';
import {
  IconAlertTriangle,
  IconArrowBackUp,
  IconArrowForwardUp,
  IconArrowLeft,
  IconArrowRight,
  IconCheck,
  IconFileWord,
  IconLoader2,
  IconLock,
  IconPackageExport,
  IconPresentation,
  IconRotate,
  IconX,
} from '@tabler/icons-react';
import type { AdvancedPipelineStep, CentiDays } from '../../core/contract';
import { formatCentiDays } from '../../core/workdays';

export interface AdvancedPipelineHeaderProps {
  currentStep: AdvancedPipelineStep;
  coveredMonthCount: number;
  coveredMonths?: readonly number[];
  missingMonths?: readonly number[];
  totalAnnualCentiDays?: CentiDays;
  year?: number;
  employeeName?: string;
  canNavigateStep4?: boolean;
  canProceedNext?: boolean;
  nextButtonLabel?: string;
  prevButtonLabel?: string;
  nextDisabledReason?: string;
  canUndo: boolean;
  canRedo: boolean;
  undoLabel?: string;
  redoLabel?: string;
  onSelectStep: (step: AdvancedPipelineStep) => void;
  onPrevStep?: () => void;
  onNextStep?: () => void;
  onUndo: () => void;
  onRedo: () => void;
  onRestartYear: () => void | Promise<void>;
  isRestarting?: boolean;
  onExportCleanDocx?: () => void | Promise<void>;
  onExportPptx?: () => void | Promise<void>;
  onExportAllZip?: () => void | Promise<void>;
  busyExport?: string | null;
  exportDisabled?: boolean;
  exportDisabledReason?: string;
  errorMessage?: string | null;
  className?: string;
}

const STEP_LABELS: ReadonlyArray<{ step: AdvancedPipelineStep; numeral: string; label: string }> = [
  { step: 2, numeral: '②', label: '合拆核对' },
  { step: 3, numeral: '③', label: 'Word 定稿' },
  { step: 4, numeral: '④', label: 'PPT 生成' },
];

function ensureErrorPrefix(msg: string): string {
  const trimmed = msg.trim();
  if (!trimmed) return '';
  return trimmed.startsWith('错误：') ? trimmed : `错误：${trimmed}`;
}

export function AdvancedPipelineHeader(props: AdvancedPipelineHeaderProps): JSX.Element {
  const {
    currentStep,
    coveredMonthCount,
    coveredMonths,
    missingMonths,
    totalAnnualCentiDays,
    year,
    employeeName,
    canNavigateStep4 = true,
    canProceedNext = true,
    nextButtonLabel,
    prevButtonLabel,
    nextDisabledReason,
    canUndo,
    canRedo,
    undoLabel = '撤销',
    redoLabel = '重做',
    onSelectStep,
    onPrevStep,
    onNextStep,
    onUndo,
    onRedo,
    onRestartYear,
    isRestarting = false,
    onExportCleanDocx,
    onExportPptx,
    onExportAllZip,
    busyExport = null,
    exportDisabled = false,
    exportDisabledReason,
    errorMessage,
    className,
  } = props;

  const [restartConfirmOpen, setRestartConfirmOpen] = useState(false);
  const [restartError, setRestartError] = useState<string | null>(null);
  const restartTriggerRef = useRef<HTMLButtonElement | null>(null);
  const cancelConfirmRef = useRef<HTMLButtonElement | null>(null);

  useEffect(() => {
    if (restartConfirmOpen) {
      cancelConfirmRef.current?.focus();
    }
  }, [restartConfirmOpen]);

  useEffect(() => {
    setRestartConfirmOpen(false);
    setRestartError(null);
  }, [year]);

  const isBusyExport = busyExport !== null;
  const formattedTotalDays =
    typeof totalAnnualCentiDays === 'number' && Number.isSafeInteger(totalAnnualCentiDays) && totalAnnualCentiDays >= 0
      ? `${formatCentiDays(totalAnnualCentiDays)} 天`
      : null;

  const lockedTitle = [
    '数据源已锁定（只读）',
    coveredMonths && coveredMonths.length > 0
      ? `已传月份：${coveredMonths.map((m) => `${m}月`).join('、')}`
      : `已传 ${coveredMonthCount} 个月`,
    missingMonths && missingMonths.length > 0
      ? `缺月：${missingMonths.map((m) => `${m}月`).join('、')}`
      : null,
    '如需更换月报文件，请点击右侧“重新开始”清空当前年度。',
  ]
    .filter(Boolean)
    .join('；');

  const resolvedPrevLabel =
    prevButtonLabel ??
    (currentStep === 3 ? '返回合拆核对' : currentStep === 4 ? '返回修改 Word' : undefined);

  const resolvedNextLabel =
    nextButtonLabel ??
    (currentStep === 2 ? '生成 Word 初稿' : currentStep === 3 ? '确认定稿并生成 PPT' : undefined);

  const handleConfirmRestart = async (): Promise<void> => {
    setRestartError(null);
    try {
      await onRestartYear();
      setRestartConfirmOpen(false);
    } catch (err) {
      const detail = err instanceof Error ? err.message : '清空当前年度失败，请重试。';
      setRestartError(ensureErrorPrefix(detail));
    }
  };

  const handleCancelRestart = (): void => {
    setRestartConfirmOpen(false);
    setRestartError(null);
    restartTriggerRef.current?.focus();
  };

  const handleConfirmBarKeyDown = (event: React.KeyboardEvent<HTMLDivElement>): void => {
    if (event.key === 'Escape') {
      event.preventDefault();
      handleCancelRestart();
    }
  };

  const handleStepClick = (target: AdvancedPipelineStep): void => {
    if (target === currentStep) return;
    if (target === 4 && !canNavigateStep4) return;
    onSelectStep(target);
  };

  const rootClassName = ['itei-adv-pipeline-shell', className].filter(Boolean).join(' ');
  const activeError = restartError || (errorMessage ? ensureErrorPrefix(errorMessage) : null);

  return (
    <div className={rootClassName} data-advanced-step={currentStep}>
      <nav className="itei-adv-pipeline-bar" aria-label="高级模式工作流导航">
        <ol className="itei-adv-step-list">
          <li className="itei-adv-step-entry">
            <span
              className="itei-adv-step-locked"
              aria-label={`第一步 传表锁定，已锁定 ${coveredMonthCount} 个月`}
              title={lockedTitle}
            >
              <IconLock size={14} stroke={2} aria-hidden="true" />
              <span className="itei-adv-step-numeral">①</span>
              <span className="itei-adv-step-text">传表锁定</span>
              <span className="itei-adv-step-meta">已锁定 {coveredMonthCount} 月</span>
            </span>
          </li>

          {STEP_LABELS.map((item) => {
            const isCurrent = currentStep === item.step;
            const isCompleted = currentStep > item.step;
            const isDisabled = item.step === 4 && !canNavigateStep4 && !isCurrent;
            const stepClasses = [
              'itei-adv-step-btn',
              isCurrent ? 'is-current' : '',
              isCompleted ? 'is-completed' : '',
            ]
              .filter(Boolean)
              .join(' ');

            return (
              <li key={item.step} className="itei-adv-step-entry">
                <span className="itei-adv-step-arrow" aria-hidden="true">
                  <IconArrowRight size={13} stroke={1.75} />
                </span>
                <button
                  type="button"
                  className={stepClasses}
                  aria-current={isCurrent ? 'step' : undefined}
                  disabled={isDisabled}
                  title={
                    isDisabled
                      ? '请先在③ Word 定稿步骤确认定稿后再进入④ PPT 生成'
                      : `切换至${item.numeral} ${item.label}`
                  }
                  onClick={() => handleStepClick(item.step)}
                >
                  {isCompleted ? (
                    <IconCheck size={14} stroke={2.2} aria-hidden="true" />
                  ) : null}
                  <span className="itei-adv-step-numeral">{item.numeral}</span>
                  <span className="itei-adv-step-text">{item.label}</span>
                </button>
              </li>
            );
          })}
        </ol>

        <div className="itei-adv-pipeline-summary">
          {year !== undefined ? (
            <span className="itei-adv-pipeline-chip">{year} 年度</span>
          ) : null}
          {employeeName ? (
            <span className="itei-adv-pipeline-chip">{employeeName}</span>
          ) : null}
          {formattedTotalDays ? (
            <span className="itei-adv-pipeline-chip is-numeric">核定 {formattedTotalDays}</span>
          ) : null}
        </div>

        <div className="itei-adv-pipeline-actions" role="toolbar" aria-label="步骤与导出操作">
          <div className="itei-adv-btn-group" role="group" aria-label="撤销与重做">
            <button
              type="button"
              className="itei-adv-btn itei-adv-btn-sm"
              disabled={!canUndo}
              onClick={onUndo}
              title={undoLabel}
              aria-label={undoLabel}
            >
              <IconArrowBackUp size={15} stroke={1.9} aria-hidden="true" />
              <span>撤销</span>
            </button>
            <button
              type="button"
              className="itei-adv-btn itei-adv-btn-sm"
              disabled={!canRedo}
              onClick={onRedo}
              title={redoLabel}
              aria-label={redoLabel}
            >
              <IconArrowForwardUp size={15} stroke={1.9} aria-hidden="true" />
              <span>重做</span>
            </button>
          </div>

          <span className="itei-adv-divider" aria-hidden="true" />

          {onPrevStep && resolvedPrevLabel ? (
            <button
              type="button"
              className="itei-adv-btn itei-adv-btn-sm"
              onClick={onPrevStep}
            >
              <IconArrowLeft size={15} stroke={1.9} aria-hidden="true" />
              <span>{resolvedPrevLabel}</span>
            </button>
          ) : null}

          {currentStep === 3 && onExportCleanDocx ? (
            <button
              type="button"
              className="itei-adv-btn itei-adv-btn-sm"
              disabled={exportDisabled || isBusyExport}
              title={exportDisabled ? exportDisabledReason : '导出当前已确认内容的正式清稿 DOCX'}
              onClick={() => void onExportCleanDocx()}
            >
              {busyExport === 'docx-clean' ? (
                <IconLoader2 size={15} stroke={1.9} aria-hidden="true" />
              ) : (
                <IconFileWord size={15} stroke={1.9} aria-hidden="true" />
              )}
              <span>{busyExport === 'docx-clean' ? '正在导出...' : '导出正式清稿'}</span>
            </button>
          ) : null}

          {currentStep === 4 && onExportPptx ? (
            <button
              type="button"
              className="itei-adv-btn itei-adv-btn-sm"
              disabled={exportDisabled || isBusyExport}
              title={exportDisabled ? exportDisabledReason : '导出当前编译版本的 PPTX 文件'}
              onClick={() => void onExportPptx()}
            >
              {busyExport === 'pptx' ? (
                <IconLoader2 size={15} stroke={1.9} aria-hidden="true" />
              ) : (
                <IconPresentation size={15} stroke={1.9} aria-hidden="true" />
              )}
              <span>{busyExport === 'pptx' ? '正在导出...' : '导出 PPT'}</span>
            </button>
          ) : null}

          {currentStep === 4 && onExportAllZip ? (
            <button
              type="button"
              className="itei-adv-btn itei-adv-btn-sm itei-adv-btn-primary"
              disabled={exportDisabled || isBusyExport}
              title={exportDisabled ? exportDisabledReason : '打包下载正式清稿 DOCX 与 PPTX 双件套'}
              onClick={() => void onExportAllZip()}
            >
              {busyExport === 'zip' ? (
                <IconLoader2 size={15} stroke={1.9} aria-hidden="true" />
              ) : (
                <IconPackageExport size={15} stroke={1.9} aria-hidden="true" />
              )}
              <span>{busyExport === 'zip' ? '正在打包...' : '双件套 ZIP'}</span>
            </button>
          ) : null}

          {onNextStep && resolvedNextLabel ? (
            <button
              type="button"
              className="itei-adv-btn itei-adv-btn-sm itei-adv-btn-primary"
              disabled={!canProceedNext}
              title={!canProceedNext ? nextDisabledReason : resolvedNextLabel}
              onClick={onNextStep}
            >
              <span>{resolvedNextLabel}</span>
              <IconArrowRight size={15} stroke={1.9} aria-hidden="true" />
            </button>
          ) : null}

          <span className="itei-adv-divider" aria-hidden="true" />

          <button
            ref={restartTriggerRef}
            type="button"
            className={`itei-adv-btn itei-adv-btn-sm itei-adv-btn-restart ${restartConfirmOpen ? 'is-open' : ''}`.trim()}
            aria-expanded={restartConfirmOpen}
            disabled={isRestarting}
            onClick={() => {
              setRestartError(null);
              setRestartConfirmOpen((prev) => !prev);
            }}
          >
            <IconRotate size={15} stroke={1.9} aria-hidden="true" />
            <span>重新开始</span>
          </button>
        </div>
      </nav>

      {restartConfirmOpen ? (
        <div
          className="itei-adv-inline-confirm"
          role="region"
          aria-label="重新开始确认"
          onKeyDown={handleConfirmBarKeyDown}
        >
          <div className="itei-adv-inline-confirm-text">
            <IconAlertTriangle size={16} stroke={2} aria-hidden="true" />
            <span>
              确认清空{year !== undefined ? ` ${year} 年度` : '当前年度'}已锁定的月报文件、合拆核对、手改稿与定稿记录，并返回首屏重新上传？其他年度不受影响。
            </span>
          </div>
          <div className="itei-adv-inline-confirm-actions">
            <button
              type="button"
              className="itei-adv-btn itei-adv-btn-sm itei-adv-btn-danger"
              disabled={isRestarting}
              onClick={() => void handleConfirmRestart()}
            >
              {isRestarting ? (
                <IconLoader2 size={14} stroke={2} aria-hidden="true" />
              ) : (
                <IconCheck size={14} stroke={2} aria-hidden="true" />
              )}
              <span>{isRestarting ? '正在清空...' : '确认清空当前年度'}</span>
            </button>
            <button
              ref={cancelConfirmRef}
              type="button"
              className="itei-adv-btn itei-adv-btn-sm"
              disabled={isRestarting}
              onClick={handleCancelRestart}
            >
              <IconX size={14} stroke={2} aria-hidden="true" />
              <span>取消</span>
            </button>
          </div>
        </div>
      ) : null}

      {activeError ? (
        <div className="itei-adv-error-banner" role="alert">
          <IconAlertTriangle size={16} stroke={2} aria-hidden="true" />
          <span>{activeError}</span>
        </div>
      ) : null}
    </div>
  );
}
