import React from 'react';
import type {
  SlideBoxRectIn,
  SlidePageType,
  SlideSpec,
  SlideTableCellSpec,
  SlideTableRowSpec,
  SlideTableSpec,
  SlideTextBlockSpec,
} from '../core/contract';

export interface SlideDeckCanvasProps {
  slide: SlideSpec;
  mode?: 'stage' | 'thumbnail';
  className?: string;
  /** 可选：母版封面背景图片 Data URL（通过 <img> 渲染，不使用内联 style） */
  coverBackgroundUrl?: string;
  /** 可选：母版内页背景图片 Data URL（通过 <img> 渲染，不使用内联 style） */
  contentBackgroundUrl?: string;
}

function buildRange(start: number, end: number, step: number): number[] {
  const out: number[] = [];
  for (let v = start; v <= end; v += step) out.push(v);
  return out;
}

function uniqSorted(values: number[]): number[] {
  return [...new Set(values)].sort((a, b) => a - b);
}

/** 与 src/styles/slideDeck.css 严格一致的离散坐标与尺寸档位（单位：0.01 in） */
export const SLIDE_X_STEPS_IN100 = uniqSorted([
  ...buildRange(0, 1330, 10),
  48, 52, 66, 95, 115, 220, 425, 455, 520, 614, 650, 666, 690, 740, 825, 920,
  1050, 1160, 1228, 1230, 1233, 1235, 1237, 1280,
]);

export const SLIDE_Y_STEPS_IN100 = uniqSorted([
  ...buildRange(0, 750, 10),
  ...buildRange(115, 220, 1),
  25, 28, 30, 32, 35, 45, 55, 65, 85, 95, 225, 230, 235, 255, 275, 315, 355,
  395, 436, 446, 466, 486, 516, 546, 576, 606, 626, 646, 666, 676, 686, 690,
  695, 705, 715,
]);

export const SLIDE_W_STEPS_IN100 = uniqSorted([
  ...buildRange(0, 1340, 10),
  2, 3, 4, 5, 6, 8, 15, 25, 35, 45, 52, 115, 145, 155, 175, 185, 195, 215,
  225, 245, 585, 590, 614, 615, 625, 645, 655, 666, 675, 678, 690, 1128, 1215, 1225,
  1228, 1230, 1233, 1235, 1237, 1245, 1280, 1333,
]);

export const SLIDE_H_STEPS_IN100 = uniqSorted([
  ...buildRange(0, 750, 10),
  1, 2, 3, 4, 5, 6, 8, 15, 22, 24, 25, 28, 32, 35, 36, 42, 45, 48, 52, 55,
  56, 64, 65, 72, 75, 85, 95, 115, 125, 135, 145, 155, 165, 175, 185, 195,
  215, 225, 230, 235, 245, 255, 265, 275, 285, 295, 315, 325, 355, 375, 436,
  666,
]);

export const SLIDE_ROW_H_STEPS_IN100 = uniqSorted([
  ...buildRange(18, 280, 1),
  290, 300, 320, 360, 400,
]);

export const SLIDE_PAD_X_STEPS_IN100 = [0, 2, 4, 5, 6, 8, 10, 12, 15, 20, 25];
export const SLIDE_PAD_Y_STEPS_IN100 = [0, 1, 2, 3, 4, 5, 6, 8, 10, 12, 15, 20];

/** 离散字号与行高档位（单位：pt） */
export const SLIDE_FONT_STEPS_PT = uniqSorted([
  ...buildRange(8, 32, 1),
  34, 36, 38, 40, 44, 48, 52, 54, 56, 60, 64, 66,
]);

export const SLIDE_LINE_H_STEPS_PT = uniqSorted([
  ...buildRange(10, 36, 1),
  38, 40, 42, 44, 46, 48, 52, 56, 60, 64, 68, 72, 76, 80,
]);

export const SLIDE_BORDER_W_STEPS_PT = [0, 1, 2, 3];

const KNOWN_COLOR_HEX = new Set([
  '044470',
  '004d7b',
  '1557ae',
  '0186d1',
  'c00000',
  'c55a11',
  'ed7d31',
  '1d2939',
  '475467',
  '667085',
  'd0d7de',
  'ffffff',
  'f4f7fa',
  'f2f4f7',
  '000000',
]);

const PAGE_TYPE_CLASS_MAP: Record<SlidePageType, string> = {
  cover: 'itei-ppt-cover',
  toc: 'itei-ppt-toc',
  overview: 'itei-ppt-overview',
  section_divider: 'itei-ppt-section-divider',
  business_detail: 'itei-ppt-biz',
  summary: 'itei-ppt-summary',
};

const PAGE_TYPE_LABEL_MAP: Record<SlidePageType, string> = {
  cover: '封面',
  toc: '目录',
  overview: '总览',
  section_divider: '章节过渡',
  business_detail: '重点业务',
  summary: '总结',
};

/**
 * 将英寸或磅值向上取整到已定义的外部 CSS 离散档位类，零内联样式。
 * @param value 原始数值（例如英寸或磅值）
 * @param steps 升序排列的可用档位数组（单位为 value * scale）
 * @param prefix CSS 类前缀（例如 'p-x'、'p-row-h'、'p-fs'）
 * @param scale 数值缩放倍率（英寸转 0.01in 档位默认 100；磅值档位传 1）
 */
export function pickDiscreteClass(
  value: number,
  steps: readonly number[],
  prefix: string,
  scale = 100,
): string {
  if (steps.length === 0) return `${prefix}-0`;
  if (!Number.isFinite(value) || value <= 0) {
    return `${prefix}-${steps[0]}`;
  }
  const scaled = value * scale - 1e-9;
  for (let i = 0; i < steps.length; i++) {
    if (scaled <= steps[i]) {
      return `${prefix}-${steps[i]}`;
    }
  }
  return `${prefix}-${steps[steps.length - 1]}`;
}

function normalizeColorKey(hex?: string): string | null {
  if (!hex) return null;
  const cleaned = hex.replace(/^#/, '').trim().toLowerCase();
  if (!KNOWN_COLOR_HEX.has(cleaned)) return null;
  return cleaned;
}

function getRectClasses(rect: SlideBoxRectIn): string[] {
  return [
    pickDiscreteClass(rect.xIn, SLIDE_X_STEPS_IN100, 'p-x', 100),
    pickDiscreteClass(rect.yIn, SLIDE_Y_STEPS_IN100, 'p-y', 100),
    pickDiscreteClass(rect.wIn, SLIDE_W_STEPS_IN100, 'p-w', 100),
    pickDiscreteClass(rect.hIn, SLIDE_H_STEPS_IN100, 'p-h', 100),
  ];
}

function joinClasses(parts: Array<string | false | null | undefined>): string {
  return parts.filter(Boolean).join(' ');
}

function renderLines(lines: string[], fallbackText: string): React.ReactNode {
  const effectiveLines = lines.length > 0 ? lines : fallbackText.split(/\r?\n/);
  return effectiveLines.map((lineText, idx) => (
    <div key={idx} className="itei-ppt-text-line">
      {lineText.length > 0 ? lineText : '\u00A0'}
    </div>
  ));
}

function renderTextBlock(block: SlideTextBlockSpec, pageType: SlidePageType): JSX.Element {
  const colorKey = normalizeColorKey(block.colorHex) ?? '1d2939';
  const fillKey = normalizeColorKey(block.fillHex);
  const borderKey = normalizeColorKey(block.borderHex);
  const hasBorder = Boolean(borderKey && (block.borderPt ?? 0) > 0);

  const isBizHighlight = pageType === 'business_detail' && block.role === 'highlight';
  const isBizConclusion = pageType === 'business_detail' && block.role === 'conclusion';
  const isBizFooter =
    pageType === 'business_detail' && (block.role === 'footer' || block.role === 'page_number');

  const className = joinClasses([
    'itei-ppt-block',
    ...getRectClasses(block.rect),
    isBizHighlight && 'itei-ppt-highlight-frame',
    isBizConclusion && 'itei-ppt-biz-conclusion',
    isBizFooter && 'itei-ppt-biz-footer',
    pickDiscreteClass(block.fontPt, SLIDE_FONT_STEPS_PT, 'p-fs', 1),
    pickDiscreteClass(block.lineHeightPt, SLIDE_LINE_H_STEPS_PT, 'p-lh', 1),
    block.bold ? 'p-bold' : 'p-normal',
    `p-color-${colorKey}`,
    fillKey ? `p-bg-${fillKey}` : 'p-bg-transparent',
    hasBorder && 'is-framed',
    hasBorder && `p-bd-${borderKey}`,
    hasBorder && pickDiscreteClass(block.borderPt ?? 1, SLIDE_BORDER_W_STEPS_PT, 'p-bdw', 1),
    `p-align-${block.align ?? 'left'}`,
    `p-valign-${block.valign ?? 'top'}`,
  ]);

  return (
    <div
      key={block.blockId}
      className={className}
      data-slide-block-id={block.blockId}
      data-block-role={block.role}
      data-source-segment-id={block.sourceSegmentId || undefined}
      data-source-range={
        block.sourceRange ? `${block.sourceRange.start}:${block.sourceRange.end}` : undefined
      }
    >
      {renderLines(block.lines, block.text)}
    </div>
  );
}

function renderTableCell(
  cell: SlideTableCellSpec,
  colIndex: number,
  isHeader: boolean,
  table: SlideTableSpec,
): JSX.Element {
  const colorKey = normalizeColorKey(cell.colorHex) ?? (isHeader ? 'ffffff' : '1d2939');
  const fillKey = normalizeColorKey(cell.fillHex);
  const borderKey = normalizeColorKey(table.borderHex) ?? 'd0d7de';

  const className = joinClasses([
    pickDiscreteClass(cell.fontPt, SLIDE_FONT_STEPS_PT, 'p-fs', 1),
    pickDiscreteClass(cell.lineHeightPt, SLIDE_LINE_H_STEPS_PT, 'p-lh', 1),
    pickDiscreteClass(table.paddingXIn, SLIDE_PAD_X_STEPS_IN100, 'itei-ppt-cell-pad-x', 100),
    pickDiscreteClass(table.paddingYIn, SLIDE_PAD_Y_STEPS_IN100, 'itei-ppt-cell-pad-y', 100),
    pickDiscreteClass(table.borderPt, SLIDE_BORDER_W_STEPS_PT, 'p-bdw', 1),
    `p-bd-${borderKey}`,
    `p-color-${colorKey}`,
    fillKey ? `p-bg-${fillKey}` : undefined,
    cell.bold ? 'p-bold' : isHeader ? 'p-bold' : 'p-normal',
    `p-align-${cell.align}`,
    `p-valign-${cell.valign ?? 'top'}`,
  ]);

  const commonProps = {
    className,
    'data-source-segment-id': cell.sourceSegmentId || undefined,
    'data-source-clause-ids': cell.sourceClauseIds?.length ? cell.sourceClauseIds.join(',') : undefined,
    'data-source-range': cell.sourceRange
      ? `${cell.sourceRange.start}:${cell.sourceRange.end}`
      : undefined,
    'data-is-continuation': cell.isContinuation ? 'true' : undefined,
  };

  if (isHeader) {
    return (
      <th key={colIndex} scope="col" {...commonProps}>
        {renderLines(cell.lines, cell.text)}
      </th>
    );
  }
  return (
    <td key={colIndex} {...commonProps}>
      {renderLines(cell.lines, cell.text)}
    </td>
  );
}

function renderTableRow(row: SlideTableRowSpec, table: SlideTableSpec): JSX.Element {
  const rowHeightClass = pickDiscreteClass(row.rowHeightIn, SLIDE_ROW_H_STEPS_IN100, 'p-row-h', 100);
  const isHeader = Boolean(row.isHeader);

  return (
    <tr
      key={row.rowId}
      className={rowHeightClass}
      data-slide-row-id={row.rowId}
      data-source-segment-id={row.sourceSegmentId || undefined}
      data-is-continuation={row.isContinuation ? 'true' : undefined}
    >
      {row.cells.map((cell, colIndex) => renderTableCell(cell, colIndex, isHeader, table))}
    </tr>
  );
}

function renderTable(table: SlideTableSpec, pageType: SlidePageType): JSX.Element {
  const headerRows = table.rows.filter((r) => r.isHeader);
  const bodyRows = table.rows.filter((r) => !r.isHeader);
  const isBizTable = pageType === 'business_detail';

  const wrapClass = joinClasses([
    'itei-ppt-table-wrap',
    ...getRectClasses(table.rect),
    isBizTable && 'itei-ppt-biz-table',
  ]);

  return (
    <div key={table.tableId} className={wrapClass} data-slide-table-id={table.tableId}>
      <table className="itei-ppt-table">
        <colgroup>
          {table.colWidthsIn.map((widthIn, idx) => (
            <col key={idx} className={pickDiscreteClass(widthIn, SLIDE_W_STEPS_IN100, 'p-w', 100)} />
          ))}
        </colgroup>
        {headerRows.length > 0 && (
          <thead>{headerRows.map((row) => renderTableRow(row, table))}</thead>
        )}
        {bodyRows.length > 0 && <tbody>{bodyRows.map((row) => renderTableRow(row, table))}</tbody>}
      </table>
    </div>
  );
}

export function SlideDeckCanvas(props: SlideDeckCanvasProps): JSX.Element {
  const { slide, mode = 'stage', className, coverBackgroundUrl, contentBackgroundUrl } = props;
  const pageTypeClass = PAGE_TYPE_CLASS_MAP[slide.pageType];
  const pageTypeLabel = PAGE_TYPE_LABEL_MAP[slide.pageType];
  const ariaLabel = `第 ${slide.slideNumber} 页：${pageTypeLabel}`;
  const bgUrl = slide.useCoverBackground ? coverBackgroundUrl : contentBackgroundUrl;

  const containerClass = joinClasses([
    'itei-ppt-stage',
    mode === 'thumbnail' && 'itei-ppt-thumb is-thumbnail',
    pageTypeClass,
    className,
  ]);

  return (
    <div
      className={containerClass}
      role="region"
      aria-label={ariaLabel}
      data-slide-id={slide.slideId}
      data-slide-number={slide.slideNumber}
      data-page-type={slide.pageType}
      data-is-continuation={slide.isContinuationPage ? 'true' : undefined}
    >
      {bgUrl ? (
        <img className="itei-ppt-bg-img" src={bgUrl} alt="" aria-hidden="true" />
      ) : !slide.useCoverBackground ? (
        <div className="itei-ppt-master-chrome" aria-hidden="true">
          <div className="itei-ppt-master-topbar" />
          <div className="itei-ppt-master-accent" />
        </div>
      ) : null}

      {slide.lines.map((line) => {
        const bgKey = normalizeColorKey(line.colorHex) ?? '0186d1';
        return (
          <div
            key={line.lineId}
            className={joinClasses(['itei-ppt-line', ...getRectClasses(line.rect), `p-bg-${bgKey}`])}
            data-slide-line-id={line.lineId}
            aria-hidden="true"
          />
        );
      })}

      {slide.pageType === 'business_detail' && (
        <div
          className="itei-ppt-reserved-white"
          data-reserved-white-zone="true"
          aria-hidden="true"
        />
      )}

      {slide.tables.map((table) => renderTable(table, slide.pageType))}

      {slide.textBlocks.map((block) => renderTextBlock(block, slide.pageType))}
    </div>
  );
}
