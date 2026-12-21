import PptxGenJSImport from 'pptxgenjs';
import {
  PPT_BRAND_COLORS,
  SLIDE_WIDTH_IN,
  type CanonicalAnnualLedger,
  type FinalizedDocument,
  type NextYearMotto,
  type PptDensityOption,
  type SlideDeckCompiled,
  type SlideSpec,
  type SlideTableSpec,
  type SlideTextBlockSpec,
} from '../core/contract';
import { buildSlideDeckFromDocument } from '../core/slideDeckModel';
import { buildFinalizedDocument } from '../core/synthesize';
import { loadIteiPptBackgrounds } from '../template/pptAssets';

type PptxGenJSCtor = typeof PptxGenJSImport;
const PptxGenJS: PptxGenJSCtor =
  (PptxGenJSImport as unknown as { default?: PptxGenJSCtor }).default ?? PptxGenJSImport;

type PptxInstance = InstanceType<PptxGenJSCtor>;
type PptxSlide = ReturnType<PptxInstance['addSlide']>;
type PptxTableCell = Parameters<PptxSlide['addTable']>[0][number][number];
type PptxTableRow = Parameters<PptxSlide['addTable']>[0][number];

const FONT_SANS = 'Microsoft YaHei';

export interface PptxExportOptions {
  pptDensity?: PptDensityOption;
  nextYearMotto?: NextYearMotto;
  optionsRevision?: number;
}

function normalizeHex(raw: string | undefined, fallback: string = PPT_BRAND_COLORS.ink): string {
  if (!raw) return fallback;
  const cleaned = raw.trim().replace(/^#/, '').toUpperCase();
  if (/^[0-9A-F]{6}$/.test(cleaned)) {
    return cleaned;
  }
  return fallback;
}

function isLightHex(raw: string | undefined): boolean {
  const hex = normalizeHex(raw, PPT_BRAND_COLORS.ink);
  const r = parseInt(hex.slice(0, 2), 16) / 255;
  const g = parseInt(hex.slice(2, 4), 16) / 255;
  const b = parseInt(hex.slice(4, 6), 16) / 255;
  const lum = 0.2126 * r + 0.7152 * g + 0.0722 * b;
  return lum >= 0.65;
}

/**
 * 仅清理 XML 1.0 非法控制字符，严禁截断、删字或改动内容范围
 */
function stripIllegalXmlChars(raw: string): string {
  // eslint-disable-next-line no-control-regex
  return raw.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '');
}

function isFinalizedDocument(
  input: CanonicalAnnualLedger | FinalizedDocument,
): input is FinalizedDocument {
  return (
    'orderedCategoryBlocks' in input &&
    Array.isArray(input.orderedCategoryBlocks) &&
    'documentRevision' in input
  );
}

/**
 * 判断两条矩形是否相交（用于自检确认不向纯白禁入区绘制任何背景条）
 */
function rectsOverlap(
  a: { x: number; y: number; w: number; h: number },
  b: { xIn: number; yIn: number; wIn: number; hIn: number },
): boolean {
  const eps = 1e-6;
  return (
    a.x < b.xIn + b.wIn - eps &&
    a.x + a.w > b.xIn + eps &&
    a.y < b.yIn + b.hIn - eps &&
    a.y + a.h > b.yIn + eps
  );
}

/**
 * 按母版规范绘制轻量化顶栏 / 底栏色带：
 * - 内容页底色始终为纯白 #FFFFFF，绝不往右下禁入区 (6.90, 4.36, 5.90, 2.30) 放置任何对象或非白底色。
 * - 仅当 SlideSpec 中存在亮色 header_title / footer 且无自带 fillHex 时，补齐对应的深蓝横条。
 */
function renderContentSlideChromeBars(slide: PptxSlide, slideSpec: SlideSpec): void {
  const reserved = slideSpec.reservedWhiteZone;

  const headerBlock = slideSpec.textBlocks.find((b) => b.role === 'header_title');
  if (headerBlock && !headerBlock.fillHex && isLightHex(headerBlock.colorHex)) {
    const headerBar = { x: 0, y: 0, w: SLIDE_WIDTH_IN, h: 0.9 };
    const skyLine = { x: 0, y: 0.9, w: SLIDE_WIDTH_IN, h: 0.04 };
    if (!reserved || !rectsOverlap(headerBar, reserved)) {
      slide.addShape('rect', {
        ...headerBar,
        fill: { color: PPT_BRAND_COLORS.navy },
        line: { color: PPT_BRAND_COLORS.navy, pt: 0 },
      });
    }
    if (!reserved || !rectsOverlap(skyLine, reserved)) {
      slide.addShape('rect', {
        ...skyLine,
        fill: { color: PPT_BRAND_COLORS.skyLine },
        line: { color: PPT_BRAND_COLORS.skyLine, pt: 0 },
      });
    }
  }

  const footerBlock = slideSpec.textBlocks.find(
    (b) => b.role === 'footer' || b.role === 'page_number',
  );
  if (footerBlock && !footerBlock.fillHex && isLightHex(footerBlock.colorHex)) {
    const footerBar = { x: 0, y: 6.96, w: SLIDE_WIDTH_IN, h: 0.54 };
    if (!reserved || !rectsOverlap(footerBar, reserved)) {
      slide.addShape('rect', {
        ...footerBar,
        fill: { color: PPT_BRAND_COLORS.navy },
        line: { color: PPT_BRAND_COLORS.navy, pt: 0 },
      });
    }
  }
}

function renderLines(slide: PptxSlide, slideSpec: SlideSpec): void {
  for (const line of slideSpec.lines) {
    const color = normalizeHex(line.colorHex, PPT_BRAND_COLORS.skyLine);
    slide.addShape('rect', {
      x: line.rect.xIn,
      y: line.rect.yIn,
      w: line.rect.wIn,
      h: line.rect.hIn,
      fill: { color },
      line: { color, pt: 0 },
    });
  }
}

function renderTextBlock(slide: PptxSlide, block: SlideTextBlockSpec): void {
  const joinedText = stripIllegalXmlChars(
    block.lines.length > 0 ? block.lines.join('\n') : block.text,
  );
  const color = normalizeHex(block.colorHex, PPT_BRAND_COLORS.ink);
  const hasBoxSurface = Boolean(block.fillHex || block.borderHex);
  const padXPt = hasBoxSurface ? 8 : 0;
  const padYPt = hasBoxSurface ? 4 : 0;

  const opts: Parameters<PptxSlide['addText']>[1] = {
    x: block.rect.xIn,
    y: block.rect.yIn,
    w: block.rect.wIn,
    h: block.rect.hIn,
    fontFace: FONT_SANS,
    fontSize: block.fontPt,
    bold: Boolean(block.bold),
    color,
    align: block.align ?? 'left',
    valign: block.valign ?? 'top',
    margin: [padYPt, padXPt, padYPt, padXPt],
    lineSpacing: Math.max(1, Number(block.lineHeightPt.toFixed(2))),
    wrap: true,
    fit: 'none',
  };

  if (block.fillHex) {
    opts.fill = { color: normalizeHex(block.fillHex, PPT_BRAND_COLORS.surface) };
  }
  if (block.borderHex) {
    opts.line = {
      color: normalizeHex(block.borderHex, PPT_BRAND_COLORS.border),
      width: block.borderPt ?? 1,
    };
  }

  slide.addText(joinedText, opts);
}

function renderTable(slide: PptxSlide, table: SlideTableSpec): void {
  if (table.rows.length === 0) return;

  const borderColor = normalizeHex(table.borderHex, PPT_BRAND_COLORS.border);
  const borderSpec = {
    type: 'solid' as const,
    pt: table.borderPt,
    color: borderColor,
  };
  const padXPt = Math.max(0, Number((table.paddingXIn * 72).toFixed(2)));
  const padYPt = Math.max(0, Number((table.paddingYIn * 72).toFixed(2)));

  const tableRows: PptxTableRow[] = table.rows.map((row) => {
    const cells: PptxTableCell[] = row.cells.map((cell) => {
      const cellText = stripIllegalXmlChars(
        cell.lines.length > 0 ? cell.lines.join('\n') : cell.text,
      );
      const cellOptions: NonNullable<PptxTableCell['options']> = {
        fontFace: FONT_SANS,
        fontSize: cell.fontPt,
        bold: Boolean(cell.bold),
        color: normalizeHex(cell.colorHex, PPT_BRAND_COLORS.ink),
        align: cell.align,
        valign: cell.valign ?? 'top',
        margin: [padYPt, padXPt, padYPt, padXPt],
        border: [borderSpec, borderSpec, borderSpec, borderSpec],
      };
      if (cell.fillHex) {
        cellOptions.fill = { color: normalizeHex(cell.fillHex, PPT_BRAND_COLORS.surface) };
      }
      return {
        text: cellText,
        options: cellOptions,
      };
    });
    return cells;
  });

  const totalColW = table.colWidthsIn.reduce((sum, w) => sum + w, 0);

  slide.addTable(tableRows, {
    x: table.rect.xIn,
    y: table.rect.yIn,
    w: totalColW > 0 ? totalColW : table.rect.wIn,
    colW: table.colWidthsIn,
    rowH: table.rows.map((r) => r.rowHeightIn),
    autoPage: false,
    border: borderSpec,
    margin: [padYPt, padXPt, padYPt, padXPt],
  });
}

function renderSlideSpec(
  slide: PptxSlide,
  slideSpec: SlideSpec,
  coverDataUrl: string | null,
): void {
  if (slideSpec.useCoverBackground && coverDataUrl) {
    slide.background = { data: coverDataUrl };
  } else {
    // 内容页统一纯白背景，确保重点业务页右下 (6.90, 4.36, 5.90, 2.30) 100% 纯白无侵入
    slide.background = { color: PPT_BRAND_COLORS.surface };
    renderContentSlideChromeBars(slide, slideSpec);
  }

  renderLines(slide, slideSpec);

  for (const block of slideSpec.textBlocks) {
    renderTextBlock(slide, block);
  }

  for (const table of slideSpec.tables) {
    renderTable(slide, table);
  }
}

function coerceUint8Array(output: unknown): Uint8Array {
  if (output instanceof Uint8Array) {
    return new Uint8Array(output);
  }
  if (output instanceof ArrayBuffer) {
    return new Uint8Array(output);
  }
  if (ArrayBuffer.isView(output)) {
    return new Uint8Array(output.buffer.slice(output.byteOffset, output.byteOffset + output.byteLength));
  }
  throw new Error('PptxGenJS write did not return binary Uint8Array or ArrayBuffer.');
}

/**
 * 严格按同源编译结果 SlideDeckCompiled 逐页渲染 OOXML .pptx（零图表、零装饰图、零二次分页、零截断）
 * 100% 浏览器 / Node.js 同构实现（零平台专属依赖）。
 */
export async function exportPptxFromSlideDeck(deck: SlideDeckCompiled): Promise<Uint8Array> {
  const needsCoverBg = deck.slides.some((s) => s.useCoverBackground);
  const coverDataUrl = needsCoverBg ? (await loadIteiPptBackgrounds()).coverDataUrl : null;

  const coverSlide = deck.slides.find((s) => s.pageType === 'cover');
  const titleBlock = coverSlide?.textBlocks.find((b) => b.role === 'title');
  const metaBlock = coverSlide?.textBlocks.find((b) => b.role === 'meta');
  const titleText = titleBlock?.text?.trim() || '年度工作总结述职报告';
  const authorText = metaBlock?.text?.trim() || 'ITEIAnnual';

  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_WIDE'; // 12192000 x 6858000 EMU (13.333333 x 7.5 in)
  pptx.author = authorText;
  pptx.company = '机械工业仪器仪表综合技术经济研究所';
  pptx.subject = titleText;
  pptx.title = titleText;

  for (const slideSpec of deck.slides) {
    renderSlideSpec(pptx.addSlide(), slideSpec, coverDataUrl);
  }

  const output = await pptx.write({ outputType: 'uint8array' });
  return coerceUint8Array(output);
}

/**
 * 统一入口：支持 FinalizedDocument 或 CanonicalAnnualLedger，
 * 均先编译为同源 SlideDeckCompiled 再渲染 PPTX，保证预览与导出 100% 复用同一份 SlideSpec[]。
 */
export async function exportAnnualPptx(
  input: CanonicalAnnualLedger | FinalizedDocument,
  options?: PptxExportOptions,
): Promise<Uint8Array> {
  const finalized = isFinalizedDocument(input) ? input : buildFinalizedDocument(input);
  const deck = buildSlideDeckFromDocument(finalized, options);
  return exportPptxFromSlideDeck(deck);
}
