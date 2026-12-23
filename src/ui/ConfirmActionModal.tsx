import React, { useEffect, useId, useRef } from 'react';

export interface ConfirmModalHighlightBox {
  label?: string;
  lines: string[];
  tone?: 'normal' | 'warning';
}

export interface ConfirmActionModalProps {
  isOpen: boolean;
  title: string;
  paragraphs: string[];
  highlightBox?: ConfirmModalHighlightBox | null;
  confirmLabel: string;
  cancelLabel: string;
  tone?: 'primary' | 'danger';
  isBusy?: boolean;
  onConfirm: () => void;
  onCancel: () => void;
}

export function ConfirmActionModal(props: ConfirmActionModalProps): JSX.Element | null {
  const {
    isOpen,
    title,
    paragraphs,
    highlightBox = null,
    confirmLabel,
    cancelLabel,
    tone = 'primary',
    isBusy = false,
    onConfirm,
    onCancel,
  } = props;

  const titleId = useId();
  const cancelBtnRef = useRef<HTMLButtonElement | null>(null);
  const confirmBtnRef = useRef<HTMLButtonElement | null>(null);

  useEffect(() => {
    if (!isOpen) return;
    const targetBtn = tone === 'danger' ? cancelBtnRef.current : confirmBtnRef.current;
    targetBtn?.focus();

    const handleKeyDown = (event: KeyboardEvent): void => {
      if (event.key === 'Escape' && !isBusy) {
        event.preventDefault();
        event.stopPropagation();
        onCancel();
      }
    };
    window.addEventListener('keydown', handleKeyDown, true);
    return () => window.removeEventListener('keydown', handleKeyDown, true);
  }, [isBusy, isOpen, onCancel, tone]);

  if (!isOpen) return null;

  const handleBackdropClick = (event: React.MouseEvent<HTMLDivElement>): void => {
    if (event.target === event.currentTarget && !isBusy) {
      onCancel();
    }
  };

  return (
    <div
      className="itei-confirm-backdrop"
      role="presentation"
      onClick={handleBackdropClick}
    >
      <div
        className={`itei-confirm-dialog ${tone === 'danger' ? 'is-danger' : 'is-primary'}`}
        role="dialog"
        aria-modal="true"
        aria-labelledby={titleId}
      >
        <div className="itei-confirm-header">
          <h3 id={titleId} className="itei-confirm-title">
            {title}
          </h3>
        </div>

        <div className="itei-confirm-body">
          {paragraphs.map((text, idx) => (
            <p key={idx} className="itei-confirm-para">
              {text}
            </p>
          ))}

          {highlightBox && highlightBox.lines.length > 0 ? (
            <div
              className={`itei-confirm-box ${highlightBox.tone === 'warning' ? 'is-warning' : ''}`}
            >
              {highlightBox.label ? (
                <div className="itei-confirm-box-label">{highlightBox.label}</div>
              ) : null}
              {highlightBox.lines.map((line, idx) => (
                <p key={idx} className="itei-confirm-box-line">
                  {line}
                </p>
              ))}
            </div>
          ) : null}
        </div>

        <div className="itei-confirm-footer">
          <button
            ref={cancelBtnRef}
            type="button"
            className="itei-confirm-btn is-cancel"
            disabled={isBusy}
            onClick={onCancel}
          >
            {cancelLabel}
          </button>
          <button
            ref={confirmBtnRef}
            type="button"
            className={`itei-confirm-btn ${tone === 'danger' ? 'is-danger' : 'is-confirm'}`}
            disabled={isBusy}
            onClick={onConfirm}
          >
            {confirmLabel}
          </button>
        </div>
      </div>
    </div>
  );
}
