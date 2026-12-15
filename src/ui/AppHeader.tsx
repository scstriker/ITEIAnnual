import React from 'react';
import { IconCpu, IconLoader2, IconSparkles } from '@tabler/icons-react';

export interface AppHeaderProps {
  activeStep: 1 | 2 | 3;
  onStepChange: (step: 1 | 2 | 3) => void;
  canEnterStep2: boolean;
  canEnterStep3: boolean;
  llmStatus: 'offline' | 'ready' | 'running';
  onTriggerLlmEnhance?: () => void;
}

interface StepItemConfig {
  step: 1 | 2 | 3;
  num: string;
  label: string;
  enabled: boolean;
}

export function AppHeader(props: AppHeaderProps): JSX.Element {
  const {
    activeStep,
    onStepChange,
    canEnterStep2,
    canEnterStep3,
    llmStatus,
    onTriggerLlmEnhance,
  } = props;

  const steps: StepItemConfig[] = [
    {
      step: 1,
      num: '01',
      label: '月报导入与元数据补录',
      enabled: true,
    },
    {
      step: 2,
      num: '02',
      label: '语义消歧与工时仲裁',
      enabled: canEnterStep2,
    },
    {
      step: 3,
      num: '03',
      label: '修订溯源预览与三端导出',
      enabled: canEnterStep3,
    },
  ];

  const renderLlmBadge = (): JSX.Element => {
    if (llmStatus === 'running') {
      return (
        <span className="itei-badge itei-badge-warn" role="status">
          <IconLoader2 size={15} stroke={2} aria-hidden="true" />
          <span>状态：语义增强执行中</span>
        </span>
      );
    }
    if (llmStatus === 'ready') {
      return (
        <span className="itei-badge itei-badge-info" role="status">
          <IconSparkles size={15} stroke={2} aria-hidden="true" />
          <span>状态：语义增强服务就绪</span>
        </span>
      );
    }
    return (
      <span className="itei-badge" role="status">
        <IconCpu size={15} stroke={2} aria-hidden="true" />
        <span>状态：离线确定性引擎</span>
      </span>
    );
  };

  return (
    <div className="itei-header-shell">
      <header className="itei-header" role="banner">
        <div className="itei-header-inner">
          <div className="itei-slash-banner itei-brand-block">
            <span className="itei-brand-code">ITEI</span>
            <div>
              <h1 className="itei-brand-title">
                机械工业仪器仪表综合技术经济研究所（ITEI）年度总结同源编译系统
              </h1>
              <div className="itei-brand-subtitle">
                本系统基于统一年度台账执行核定工作量守恒校验与公文同源合成
              </div>
            </div>
          </div>

          <div className="itei-toolbar-actions">
            {renderLlmBadge()}
            {onTriggerLlmEnhance ? (
              <button
                type="button"
                className="itei-btn-secondary"
                onClick={onTriggerLlmEnhance}
                disabled={llmStatus === 'running'}
              >
                <IconSparkles size={15} stroke={2} aria-hidden="true" />
                <span>
                  {llmStatus === 'running' ? '正在执行语义增强' : '执行大模型语义增强'}
                </span>
              </button>
            ) : null}
          </div>
        </div>
      </header>

      <nav className="itei-step-nav" aria-label="系统主流程步骤导航">
        <div className="itei-step-nav-inner">
          {steps.map((item) => {
            const isActive = activeStep === item.step;
            const isDone = item.step < activeStep && item.enabled;
            const stateClass = isActive
              ? 'is-active'
              : isDone
                ? 'is-done'
                : '';

            return (
              <button
                key={item.step}
                type="button"
                className={`itei-step-tab itei-step-item ${stateClass}`.trim()}
                disabled={!item.enabled}
                aria-current={isActive ? 'step' : undefined}
                onClick={() => {
                  if (item.enabled) {
                    onStepChange(item.step);
                  }
                }}
              >
                <span className="itei-step-num">{item.num}</span>
                <span className="itei-step-label">{item.label}</span>
              </button>
            );
          })}
        </div>
      </nav>
    </div>
  );
}
