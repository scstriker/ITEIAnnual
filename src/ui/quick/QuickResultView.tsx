import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  IconAlertCircle,
  IconChevronLeft,
  IconChevronRight,
  IconFileText,
  IconFileWord,
  IconLoader2,
  IconLock,
  IconPackageExport,
  IconPresentation,
} from '@tabler/icons-react';
import type {
  FinalizedDocument,
  FinalizedSegmentSnapshot,
  ITEICategoryId,
  SlideDeckCompiled,
} from '../../core/contract';
import { formatCentiDays } from '../../core/workdays';
import { SlideDeckCanvas } from '../SlideDeckCanvas';
import '../../styles/slideDeck.css';
import '../../styles/quickMode.css';

export type QuickResultPreviewTab = 'word' | 'ppt';

export interface QuickResultViewProps {
  finalized: FinalizedDocument;
  slideDeck: SlideDeckCompiled;
  onDownloadDocx: () => void | Promise<void>;
  onDownloadPptx: () => void | Promise<void>;
  onDownloadAllZip: () => void | Promise<void>;
  busyExport?: string | null;
  exportError?: string | null;
  coverBackgroundUrl?: string;
  contentBackgroundUrl?: string;
  defaultTab?: QuickResultPreviewTab;
}

function ensureErrorPrefix(message: string): string {
  const trimmed = message.trim();
  if (!trimmed) return '';
  return trimmed.startsWith('错误：') ? trimmed : `错误：${trimmed}`;
}

function splitParagraphs(raw: string | undefined): string[] {
  if (!raw) return [];
  return raw
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter((line) => line.length > 0);
}

function formatReadOnlySegmentParts(seg: FinalizedSegmentSnapshot): {
  indexLabel: string;
  prefix: string;
  body: string;
} {
  const indexLabel = (seg.listIndexLabel ?? '').trim();
  const rawPrefix = (seg.titlePrefix ?? '').replace(/^\*\*|\*\*$/g, '').trim();
  let body = (seg.resolvedBodyText || seg.renderedFullText || '').trim();

  if (rawPrefix && body.startsWith(rawPrefix)) {
    body = body.slice(rawPrefix.length).trim();
  }
  if (indexLabel && body.startsWith(indexLabel)) {
    body = body.slice(indexLabel.length).trim();
  }
  return { indexLabel, prefix: rawPrefix, body };
}

export function QuickResultView(props: QuickResultViewProps): JSX.Element {
  const {
    finalized,
    slideDeck,
    onDownloadDocx,
    onDownloadPptx,
    onDownloadAllZip,
    busyExport = null,
    exportError,
    coverBackgroundUrl,
    contentBackgroundUrl,
    defaultTab = 'word',
  } = props;

  const [activeTab, setActiveTab] = useState<QuickResultPreviewTab>(defaultTab);
  const [selectedSlideIndex, setSelectedSlideIndex] = useState<number>(0);
  const activeThumbRef = useRef<HTMLButtonElement | null>(null);

  const slides = slideDeck.slides;
  const safeSlideIndex = useMemo(() => {
    if (slides.length === 0) return 0;
    return Math.min(Math.max(0, selectedSlideIndex), slides.length - 1);
  }, [slides.length, selectedSlideIndex]);

  const activeSlide = slides[safeSlideIndex] ?? null;
  const isBusy = busyExport !== null;

  useEffect(() => {
    if (activeTab !== 'ppt' || slides.length === 0) return;
    const onKeyDown = (e: KeyboardEvent) => {
      const target = e.target as HTMLElement | null;
      const tag = target?.tagName;
      if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return;
      if (e.key === 'ArrowLeft' || e.key === 'ArrowUp') {
        e.preventDefault();
        setSelectedSlideIndex((prev) => Math.max(0, prev - 1));
      } else if (e.key === 'ArrowRight' || e.key === 'ArrowDown') {
        e.preventDefault();
        setSelectedSlideIndex((prev) => Math.min(slides.length - 1, prev + 1));
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [activeTab, slides.length]);

  useEffect(() => {
    if (activeTab !== 'ppt') return;
    activeThumbRef.current?.scrollIntoView({ block: 'nearest' });
  }, [activeTab, safeSlideIndex]);

  const formattedError = exportError ? ensureErrorPrefix(exportError) : null;

  const goalCategoryIds = ([1, 2, 3, 4, 5, 6, 7] as ITEICategoryId[]).filter(
    (id) => (finalized.categoryGoals[id] ?? '').trim().length > 0,
  );

  return (
    <main className="itei-qresult-root" aria-label="快速模式只读成果预览">
      {/* 顶部只读工具栏：仅提供 Word / PPT 切换与两件套下载 */}
      <div className="itei-qresult-toolbar">
        <div className="itei-qresult-meta">
          <span className="itei-q-badge itei-q-badge-navy">
            <IconLock size={12} stroke={1.75} aria-hidden="true" />
            只读定稿
          </span>
          <span className="itei-qresult-meta-text">
            {finalized.coverYear} 年 · {finalized.employeeName} · 覆盖 {finalized.coveredMonths.length} 个月 · 核定总工时 {formatCentiDays(finalized.totalAnnualCentiDays)} 天
          </span>
        </div>

        <div className="itei-qresult-tabs" role="tablist" aria-label="成果预览视图切换">
          <button
            type="button"
            role="tab"
            aria-selected={activeTab === 'word'}
            className={`itei-qresult-tab${activeTab === 'word' ? ' is-active' : ''}`}
            onClick={() => setActiveTab('word')}
          >
            <IconFileText size={15} stroke={1.75} aria-hidden="true" />
            Word 定稿
          </button>
          <button
            type="button"
            role="tab"
            aria-selected={activeTab === 'ppt'}
            className={`itei-qresult-tab${activeTab === 'ppt' ? ' is-active' : ''}`}
            onClick={() => setActiveTab('ppt')}
          >
            <IconPresentation size={15} stroke={1.75} aria-hidden="true" />
            PPT 预览（{slideDeck.totalSlides} 页）
          </button>
        </div>

        <div className="itei-qresult-downloads" aria-label="成品下载">
          <button
            type="button"
            className="itei-q-btn itei-q-btn-sm"
            disabled={isBusy}
            onClick={() => void onDownloadDocx()}
          >
            {busyExport === 'docx' || busyExport === 'docx-clean' ? (
              <IconLoader2 size={14} stroke={1.75} aria-hidden="true" />
            ) : (
              <IconFileWord size={14} stroke={1.75} aria-hidden="true" />
            )}
            正式清稿 (.docx)
          </button>

          <button
            type="button"
            className="itei-q-btn itei-q-btn-sm"
            disabled={isBusy}
            onClick={() => void onDownloadPptx()}
          >
            {busyExport === 'pptx' ? (
              <IconLoader2 size={14} stroke={1.75} aria-hidden="true" />
            ) : (
              <IconPresentation size={14} stroke={1.75} aria-hidden="true" />
            )}
            述职报告 (.pptx)
          </button>

          <button
            type="button"
            className="itei-q-btn itei-q-btn-sm itei-q-btn-primary"
            disabled={isBusy}
            title="原子打包下载正式清稿 (.docx) 与述职报告 (.pptx) 两件套"
            onClick={() => void onDownloadAllZip()}
          >
            {busyExport === 'zip' ? (
              <IconLoader2 size={14} stroke={1.75} aria-hidden="true" />
            ) : (
              <IconPackageExport size={14} stroke={1.75} aria-hidden="true" />
            )}
            打包下载 (.zip)
          </button>
        </div>
      </div>

      {/* 错误提示（本页唯一允许使用 --brand-red 的位置） */}
      {formattedError && (
        <div className="itei-qresult-error-wrap">
          <div className="itei-q-banner itei-q-banner-danger" role="alert">
            <div className="itei-q-banner-main">
              <IconAlertCircle size={16} stroke={1.75} className="itei-q-banner-icon" aria-hidden="true" />
              <div className="itei-q-banner-content">
                <p className="itei-q-banner-title">{formattedError}</p>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Word 只读定稿视图 */}
      {activeTab === 'word' && (
        <div className="itei-qresult-word-scroll" role="tabpanel" aria-label="Word 定稿只读视图">
          <article className="itei-qresult-paper">
            <header className="itei-qresult-cover">
              <h1 className="itei-qresult-cover-title">
                {finalized.coverYear} 年度工作人员考核表
              </h1>
              <div className="itei-qresult-cover-grid">
                <div className="itei-qresult-cover-cell">
                  <span className="itei-qresult-cover-label">姓名</span>
                  <span className="itei-qresult-cover-val">{finalized.employeeName}</span>
                </div>
                <div className="itei-qresult-cover-cell">
                  <span className="itei-qresult-cover-label">所属部门</span>
                  <span className="itei-qresult-cover-val">{finalized.department || '—'}</span>
                </div>
                <div className="itei-qresult-cover-cell">
                  <span className="itei-qresult-cover-label">技术职务</span>
                  <span className="itei-qresult-cover-val">{finalized.jobTitle || '—'}</span>
                </div>
                <div className="itei-qresult-cover-cell">
                  <span className="itei-qresult-cover-label">覆盖月份</span>
                  <span className="itei-qresult-cover-val">
                    {finalized.coveredMonths.length > 0
                      ? `${finalized.coveredMonths.join('、')} 月`
                      : '无'}
                  </span>
                </div>
                <div className="itei-qresult-cover-cell">
                  <span className="itei-qresult-cover-label">缺月</span>
                  <span className="itei-qresult-cover-val">
                    {finalized.missingMonths.length > 0
                      ? `${finalized.missingMonths.join('、')} 月`
                      : '无'}
                  </span>
                </div>
                <div className="itei-qresult-cover-cell">
                  <span className="itei-qresult-cover-label">核定总工时</span>
                  <span className="itei-qresult-cover-val">
                    {formatCentiDays(finalized.totalAnnualCentiDays)} 天
                  </span>
                </div>
              </div>
            </header>

            <section className="itei-qresult-doc-section">
              <h2 className="itei-qresult-doc-h2">（一）年初确立的工作目标</h2>
              <h3 className="itei-qresult-doc-h3">1. 全所和部门重点工作目标</h3>
              {splitParagraphs(finalized.goalsOverview).map((p, idx) => (
                <p key={idx} className="itei-qresult-doc-p">
                  {p}
                </p>
              ))}
              {goalCategoryIds.length > 0 && (
                <>
                  <h3 className="itei-qresult-doc-h3">2. 部门各项工作目标</h3>
                  {goalCategoryIds.map((catId) => {
                    const block = finalized.categories[catId];
                    return (
                      <p key={catId} className="itei-qresult-doc-p">
                        <span className="itei-qresult-seg-prefix">{block.fullLabel}：</span>
                        {finalized.categoryGoals[catId]}
                      </p>
                    );
                  })}
                </>
              )}
            </section>

            <section className="itei-qresult-doc-section">
              <h2 className="itei-qresult-doc-h2">（二）述职报告</h2>

              <h3 className="itei-qresult-doc-h3">1. 总体概述</h3>
              {splitParagraphs(finalized.reportOverviewIntro).map((p, idx) => (
                <p key={`intro-${idx}`} className="itei-qresult-doc-p">
                  {p}
                </p>
              ))}
              {splitParagraphs(finalized.reportOverviewPillars).map((p, idx) => (
                <p key={`pillars-${idx}`} className="itei-qresult-doc-p">
                  {p}
                </p>
              ))}

              <h3 className="itei-qresult-doc-h3">2. 标志性工作成果说明</h3>
              {finalized.flagshipSupportAchievements && (
                <p className="itei-qresult-doc-p">{finalized.flagshipSupportAchievements}</p>
              )}
              {finalized.flagshipTechAchievements && (
                <p className="itei-qresult-doc-p">{finalized.flagshipTechAchievements}</p>
              )}

              <h3 className="itei-qresult-doc-h3">3. 工作执行情况</h3>
              {finalized.orderedCategoryBlocks.map((block) => (
                <div key={block.categoryId} className="itei-qresult-cat-block">
                  <div className="itei-qresult-cat-head">
                    <h4 className="itei-qresult-cat-title">{block.fullLabel}</h4>
                    <span className="itei-qresult-cat-days">
                      {formatCentiDays(block.reconciledCentiDays)} 天 · {block.validItemCount} 项
                    </span>
                  </div>

                  {block.introText && (
                    <p className="itei-qresult-doc-p">{block.introText}</p>
                  )}

                  {block.segments.length === 0 ? (
                    <p className="itei-qresult-empty-cat">
                      {block.reconciledCentiDays > 0
                        ? `本类核定 ${formatCentiDays(block.reconciledCentiDays)} 天（未列明具体项目明细）。`
                        : '本年度无相关工作记录（0 天）。'}
                    </p>
                  ) : (
                    block.segments.map((seg) => {
                      const parts = formatReadOnlySegmentParts(seg);
                      return (
                        <p key={seg.segmentId} className="itei-qresult-seg-item">
                          {parts.indexLabel ? `${parts.indexLabel}` : ''}
                          {parts.prefix ? (
                            <span className="itei-qresult-seg-prefix">{parts.prefix}</span>
                          ) : null}
                          {parts.body}
                        </p>
                      );
                    })
                  )}
                </div>
              ))}
            </section>

            <section className="itei-qresult-doc-section">
              <h2 className="itei-qresult-doc-h2">（三）自我评价及努力方向</h2>
              {splitParagraphs(finalized.selfEvaluation).map((p, idx) => (
                <p key={`eval-${idx}`} className="itei-qresult-doc-p">
                  {p}
                </p>
              ))}
              {splitParagraphs(finalized.effortDirections).map((p, idx) => (
                <p key={`dir-${idx}`} className="itei-qresult-doc-p">
                  {p}
                </p>
              ))}
              <div className="itei-qresult-motto-box">{finalized.nextYearMotto}</div>
            </section>

            <section className="itei-qresult-doc-section">
              <h2 className="itei-qresult-doc-h2">（四）意见建议</h2>
              {splitParagraphs(finalized.suggestions).length > 0 ? (
                splitParagraphs(finalized.suggestions).map((p, idx) => (
                  <p key={`sug-${idx}`} className="itei-qresult-doc-p">
                    {p}
                  </p>
                ))
              ) : (
                <p className="itei-qresult-empty-cat">暂无意见建议。</p>
              )}
            </section>
          </article>
        </div>
      )}

      {/* 16:9 PPT 只读预览视图（复用 SlideDeckCanvas） */}
      {activeTab === 'ppt' && (
        <div
          className="itei-qresult-ppt-layout"
          role="tabpanel"
          aria-label="16比9述职PPT只读预览"
        >
          <aside className="itei-qresult-thumb-rail" aria-label="幻灯片缩略图导航">
            {slides.map((slide, idx) => {
              const isActive = idx === safeSlideIndex;
              return (
                <button
                  key={slide.slideId}
                  ref={isActive ? activeThumbRef : null}
                  type="button"
                  aria-current={isActive ? 'true' : undefined}
                  aria-label={`第 ${slide.slideNumber} 页：${slide.sectionTitle}`}
                  className={`itei-qresult-thumb-btn${isActive ? ' is-active' : ''}`}
                  onClick={() => setSelectedSlideIndex(idx)}
                >
                  <SlideDeckCanvas
                    slide={slide}
                    mode="thumbnail"
                    coverBackgroundUrl={coverBackgroundUrl}
                    contentBackgroundUrl={contentBackgroundUrl}
                  />
                  <div className="itei-qresult-thumb-meta">
                    <span>{String(slide.slideNumber).padStart(2, '0')}</span>
                    <span className="itei-qresult-thumb-title">{slide.sectionTitle}</span>
                  </div>
                </button>
              );
            })}
          </aside>

          <section className="itei-qresult-stage-pane" aria-label="当前幻灯片预览舞台">
            <div className="itei-qresult-stage-wrap">
              {activeSlide ? (
                <div className="itei-qresult-stage-frame">
                  <SlideDeckCanvas
                    slide={activeSlide}
                    mode="stage"
                    coverBackgroundUrl={coverBackgroundUrl}
                    contentBackgroundUrl={contentBackgroundUrl}
                  />
                </div>
              ) : (
                <div className="itei-q-banner itei-q-banner-info" role="status">
                  当前暂无可预览的幻灯片页面。
                </div>
              )}
            </div>

            <div className="itei-qresult-stage-controls">
              <div className="itei-qresult-stage-nav">
                <button
                  type="button"
                  className="itei-q-btn itei-q-btn-sm"
                  disabled={safeSlideIndex <= 0}
                  onClick={() => setSelectedSlideIndex((prev) => Math.max(0, prev - 1))}
                >
                  <IconChevronLeft size={14} stroke={1.75} aria-hidden="true" />
                  上一页
                </button>
                <span className="itei-qresult-page-indicator">
                  第 {slides.length > 0 ? safeSlideIndex + 1 : 0} / {slides.length} 页
                </span>
                <button
                  type="button"
                  className="itei-q-btn itei-q-btn-sm"
                  disabled={safeSlideIndex >= slides.length - 1}
                  onClick={() =>
                    setSelectedSlideIndex((prev) => Math.min(slides.length - 1, prev + 1))
                  }
                >
                  下一页
                  <IconChevronRight size={14} stroke={1.75} aria-hidden="true" />
                </button>
              </div>

              <span className="itei-qresult-scope-note">
                可用键盘方向键翻页 · 打包下载含正式清稿 (.docx) 与述职报告 (.pptx) 两件套
              </span>
            </div>
          </section>
        </div>
      )}
    </main>
  );
}
