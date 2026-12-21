import React, { useEffect, useId, useRef, useState } from 'react';
import {
  IconAlertTriangle,
  IconArrowLeft,
  IconChevronLeft,
  IconChevronRight,
  IconFileWord,
  IconLoader2,
  IconPackageExport,
  IconPresentation,
} from '@tabler/icons-react';
import {
  NEXT_YEAR_MOTTOS,
  type NextYearMotto,
  type PptDensityOption,
  type SlideDeckCompiled,
  type SlidePageType,
} from '../../core/contract';
import { SlideDeckCanvas } from '../SlideDeckCanvas';

export interface PptDeliverableViewProps {
  deck: SlideDeckCompiled | null;
  density: PptDensityOption;
  nextYearMotto: NextYearMotto;
  isCompiling?: boolean;
  isStale?: boolean;
  staleReason?: string;
  busyExport?: string | null;
  errorMessage?: string | null;
  coverBackgroundUrl?: string;
  contentBackgroundUrl?: string;
  onChangeDensity: (density: PptDensityOption) => void;
  onChangeMotto: (motto: NextYearMotto) => void;
  onBackToWord: () => void;
  onExportPptx: () => void | Promise<void>;
  onExportCleanDocx: () => void | Promise<void>;
  onExportAllZip: () => void | Promise<void>;
  className?: string;
}

const SLIDE_TYPE_LABELS: Record<SlidePageType, string> = {
  cover: '封面',
  toc: '目录',
  overview: '总览',
  section_divider: '章节过渡',
  business_detail: '重点业务',
  summary: '总结',
};

function ensureErrorPrefix(msg: string): string {
  const trimmed = msg.trim();
  if (!trimmed) return '';
  return trimmed.startsWith('错误：') ? trimmed : `错误：${trimmed}`;
}

export function PptDeliverableView(props: PptDeliverableViewProps): JSX.Element {
  const {
    deck,
    density,
    nextYearMotto,
    isCompiling = false,
    isStale = false,
    staleReason,
    busyExport = null,
    errorMessage,
    coverBackgroundUrl,
    contentBackgroundUrl,
    onChangeDensity,
    onChangeMotto,
    onBackToWord,
    onExportPptx,
    onExportCleanDocx,
    onExportAllZip,
    className,
  } = props;

  const mottoSelectId = useId();
  const [activeIndex, setActiveIndex] = useState(0);
  const thumbRefs = useRef<Array<HTMLButtonElement | null>>([]);

  const slides = deck?.slides ?? [];
  const totalSlides = slides.length;

  useEffect(() => {
    if (totalSlides === 0) {
      setActiveIndex(0);
    } else if (activeIndex >= totalSlides) {
      setActiveIndex(totalSlides - 1);
    }
  }, [totalSlides, activeIndex]);

  const safeIndex = totalSlides > 0 ? Math.min(activeIndex, totalSlides - 1) : 0;
  const currentSlide = slides[safeIndex] ?? null;
  const isBusyExport = busyExport !== null;
  const downloadsDisabled = isCompiling || isStale || isBusyExport || !deck || totalSlides === 0;

  const selectSlide = (nextIdx: number, shouldFocus = false): void => {
    if (totalSlides === 0) return;
    const clamped = Math.max(0, Math.min(totalSlides - 1, nextIdx));
    setActiveIndex(clamped);
    if (shouldFocus) {
      const btn = thumbRefs.current[clamped];
      if (btn) {
        btn.focus();
        btn.scrollIntoView({ block: 'nearest' });
      }
    }
  };

  const handleThumbKeyDown = (event: React.KeyboardEvent<HTMLDivElement>): void => {
    if (totalSlides === 0) return;
    switch (event.key) {
      case 'ArrowDown':
      case 'ArrowRight':
        event.preventDefault();
        selectSlide(safeIndex + 1, true);
        break;
      case 'ArrowUp':
      case 'ArrowLeft':
        event.preventDefault();
        selectSlide(safeIndex - 1, true);
        break;
      case 'Home':
        event.preventDefault();
        selectSlide(0, true);
        break;
      case 'End':
        event.preventDefault();
        selectSlide(totalSlides - 1, true);
        break;
      default:
        break;
    }
  };

  const disabledHint = isCompiling
    ? '正在重新编译幻灯片，请稍候完成后再下载'
    : isStale
      ? staleReason || 'Word 定稿内容已变更，当前幻灯片已过期，请重新确认定稿后再下载'
      : !deck || totalSlides === 0
        ? '暂无可导出的幻灯片内容'
        : undefined;

  const rootClassName = ['itei-adv-ppt-view', className].filter(Boolean).join(' ');

  return (
    <div className={rootClassName}>
      {/* 控制条：详略密度、末页方针、返回修改与下载 */}
      <div className="itei-adv-ppt-toolbar" role="toolbar" aria-label="PPT 生成与导出控制">
        <div className="itei-adv-ppt-controls">
          <div className="itei-adv-control-group" role="radiogroup" aria-label="PPT 详略密度">
            <span className="itei-adv-filter-label">详略密度</span>
            <button
              type="button"
              role="radio"
              aria-checked={density === 'comprehensive'}
              className={`itei-adv-seg-btn ${density === 'comprehensive' ? 'is-active' : ''}`.trim()}
              disabled={isCompiling}
              onClick={() => onChangeDensity('comprehensive')}
            >
              详述版
            </button>
            <button
              type="button"
              role="radio"
              aria-checked={density === 'briefing'}
              className={`itei-adv-seg-btn ${density === 'briefing' ? 'is-active' : ''}`.trim()}
              disabled={isCompiling}
              onClick={() => onChangeDensity('briefing')}
            >
              简报版
            </button>
          </div>

          <div className="itei-adv-control-group">
            <label htmlFor={mottoSelectId} className="itei-adv-filter-label">
              末页方针
            </label>
            <select
              id={mottoSelectId}
              className="itei-adv-select itei-adv-motto-select"
              aria-label="选择 PPT 末页十六字方针"
              value={nextYearMotto}
              disabled={isCompiling}
              onChange={(e) => onChangeMotto(e.target.value as NextYearMotto)}
            >
              {NEXT_YEAR_MOTTOS.map((m) => (
                <option key={m} value={m}>
                  {m}
                </option>
              ))}
            </select>
          </div>
        </div>

        <div className="itei-adv-ppt-actions">
          <button
            type="button"
            className="itei-adv-btn itei-adv-btn-sm"
            onClick={onBackToWord}
          >
            <IconArrowLeft size={14} stroke={2} aria-hidden="true" />
            <span>返回修改 Word</span>
          </button>

          <button
            type="button"
            className="itei-adv-btn itei-adv-btn-sm"
            disabled={downloadsDisabled}
            title={disabledHint}
            onClick={() => void onExportPptx()}
          >
            {busyExport === 'pptx' ? (
              <IconLoader2 size={14} stroke={2} aria-hidden="true" />
            ) : (
              <IconPresentation size={14} stroke={2} aria-hidden="true" />
            )}
            <span>{busyExport === 'pptx' ? '正在导出...' : '下载 .pptx'}</span>
          </button>

          <button
            type="button"
            className="itei-adv-btn itei-adv-btn-sm"
            disabled={downloadsDisabled}
            title={disabledHint}
            onClick={() => void onExportCleanDocx()}
          >
            {busyExport === 'docx-clean' ? (
              <IconLoader2 size={14} stroke={2} aria-hidden="true" />
            ) : (
              <IconFileWord size={14} stroke={2} aria-hidden="true" />
            )}
            <span>{busyExport === 'docx-clean' ? '正在导出...' : '下载清稿 .docx'}</span>
          </button>

          <button
            type="button"
            className="itei-adv-btn itei-adv-btn-sm itei-adv-btn-primary"
            disabled={downloadsDisabled}
            title={disabledHint}
            onClick={() => void onExportAllZip()}
          >
            {busyExport === 'zip' ? (
              <IconLoader2 size={14} stroke={2} aria-hidden="true" />
            ) : (
              <IconPackageExport size={14} stroke={2} aria-hidden="true" />
            )}
            <span>{busyExport === 'zip' ? '正在打包...' : '打包双件套 .zip'}</span>
          </button>
        </div>
      </div>

      {/* 编译中、过期或错误提示条 */}
      {errorMessage ? (
        <div className="itei-adv-error-banner" role="alert">
          <IconAlertTriangle size={16} stroke={2} aria-hidden="true" />
          <span>{ensureErrorPrefix(errorMessage)}</span>
        </div>
      ) : null}

      {isCompiling ? (
        <div className="itei-adv-status-banner is-info" role="status">
          <IconLoader2 size={15} stroke={2} aria-hidden="true" />
          <span>正在按最新定稿与选项重新编译幻灯片，编译完成前已暂停下载，避免导出过期成品。</span>
        </div>
      ) : isStale ? (
        <div className="itei-adv-status-banner is-warning" role="status">
          <IconAlertTriangle size={15} stroke={2} aria-hidden="true" />
          <span>
            {staleReason ||
              '错误：当前 PPT 编译结果已过期，请返回 Word 定稿确认最新内容后再重新生成并下载。'}
          </span>
        </div>
      ) : null}

      {/* 编译范围与容量预警摘要 */}
      {deck ? (
        <div className="itei-adv-scope-bar" aria-label="PPT 编译范围摘要">
          <span className="itei-adv-scope-summary">{deck.scope.summaryNote}</span>
          <span className="itei-adv-scope-meta">
            共 {deck.totalSlides} 页 · 含 {deck.scope.includedCategoryIds.length} 个业务类别
            {deck.scope.skippedZeroCategoryIds.length > 0
              ? ` · 已跳过 ${deck.scope.skippedZeroCategoryIds.length} 个零天类别`
              : ''}
          </span>
          {deck.capacityWarnings.length > 0 ? (
            <div className="itei-adv-capacity-warnings" role="note">
              <IconAlertTriangle size={14} stroke={2} aria-hidden="true" />
              <span>容量提示：{deck.capacityWarnings.join('；')}</span>
            </div>
          ) : null}
        </div>
      ) : null}

      {/* 主体：左 220px 缩略栏 + 右 16:9 舞台 */}
      <div className="itei-adv-ppt-body">
        <aside
          className="itei-adv-ppt-rail"
          aria-label="幻灯片缩略页码导航"
          onKeyDown={handleThumbKeyDown}
        >
          <div className="itei-adv-ppt-rail-head">
            <span>页码目录</span>
            <span className="itei-adv-muted-note">{totalSlides} 页</span>
          </div>

          <div className="itei-adv-ppt-thumb-list" role="listbox" aria-label="幻灯片页列表">
            {slides.map((slide, idx) => {
              const isSelected = idx === safeIndex;
              const typeLabel = SLIDE_TYPE_LABELS[slide.pageType];
              const pageLabel = `${String(slide.slideNumber).padStart(2, '0')} · ${typeLabel}${slide.isContinuationPage ? '（续）' : ''}`;
              return (
                <button
                  key={slide.slideId}
                  ref={(el) => {
                    thumbRefs.current[idx] = el;
                  }}
                  type="button"
                  role="option"
                  aria-selected={isSelected}
                  tabIndex={isSelected ? 0 : -1}
                  className={`itei-adv-ppt-thumb-btn ${isSelected ? 'is-selected' : ''}`.trim()}
                  onClick={() => selectSlide(idx, false)}
                >
                  <div className="itei-adv-ppt-thumb-canvas">
                    <SlideDeckCanvas
                      slide={slide}
                      mode="thumbnail"
                      coverBackgroundUrl={coverBackgroundUrl}
                      contentBackgroundUrl={contentBackgroundUrl}
                    />
                  </div>
                  <div className="itei-adv-ppt-thumb-meta">
                    <span className="itei-adv-ppt-thumb-label">{pageLabel}</span>
                  </div>
                </button>
              );
            })}
          </div>
        </aside>

        <main className="itei-adv-ppt-stage-pane" aria-label="16:9 幻灯片主预览区">
          <div className="itei-adv-ppt-stage-viewport">
            {currentSlide ? (
              <div className="itei-adv-ppt-stage-frame">
                <SlideDeckCanvas
                  slide={currentSlide}
                  mode="stage"
                  coverBackgroundUrl={coverBackgroundUrl}
                  contentBackgroundUrl={contentBackgroundUrl}
                />
              </div>
            ) : (
              <div className="itei-adv-ppt-empty">
                {isCompiling ? '正在编译幻灯片预览...' : '暂无可预览的幻灯片，请先完成 Word 定稿。'}
              </div>
            )}
          </div>

          <div className="itei-adv-ppt-pager">
            <button
              type="button"
              className="itei-adv-btn itei-adv-btn-sm"
              disabled={totalSlides === 0 || safeIndex <= 0}
              onClick={() => selectSlide(safeIndex - 1, false)}
            >
              <IconChevronLeft size={14} stroke={2} aria-hidden="true" />
              <span>上一页</span>
            </button>
            <span className="itei-adv-ppt-pager-info" role="status">
              {currentSlide
                ? `第 ${currentSlide.slideNumber} / ${totalSlides} 页 · ${SLIDE_TYPE_LABELS[currentSlide.pageType]}${currentSlide.isContinuationPage ? '（续）' : ''} · ${currentSlide.sectionTitle}`
                : '0 / 0 页'}
            </span>
            <button
              type="button"
              className="itei-adv-btn itei-adv-btn-sm"
              disabled={totalSlides === 0 || safeIndex >= totalSlides - 1}
              onClick={() => selectSlide(safeIndex + 1, false)}
            >
              <span>下一页</span>
              <IconChevronRight size={14} stroke={2} aria-hidden="true" />
            </button>
          </div>
        </main>
      </div>
    </div>
  );
}
