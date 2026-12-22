/**
 * 同源幻灯片编译模型（src/core/slideDeckModel.ts）
 *
 * 严格遵循 WORKBENCH_OPTIMIZATION_PLAN.md §4.6 / §4.7 / §8.4（P01–P04）：
 * - 唯一输入：FinalizedDocument（禁止按固定字数截尾）
 * - 保守字体宽度测量（区分 CJK、数字、窄/常规/宽拉丁 W/M/w/m 与粗体系数）
 * - Intl.Segmenter 字素簇安全换行 + 中文行首/行尾禁则 + 永不死循环
 * - 动态表行高与跨页续排（重复表头、工时仅首行记一次、续行显示 '—'）
 * - 重点业务页上表底边严格 <= 4.36 in，右下纯白禁入区零侵入
 * - 零图表、零配图、零装饰图形、零内联样式
 */

import {
  BUSINESS_HIGHLIGHT_BOX,
  BUSINESS_RESERVED_WHITE_ZONE,
  DEFAULT_NEXT_YEAR_MOTTO,
  ITEI_CATEGORIES,
  PPT_BRAND_COLORS,
  SLIDE_HEIGHT_EMU,
  SLIDE_HEIGHT_IN,
  SLIDE_HEIGHT_PT,
  SLIDE_WIDTH_EMU,
  SLIDE_WIDTH_IN,
  SLIDE_WIDTH_PT,
  type ClauseProvenance,
  type FinalizedCategoryBlock,
  type FinalizedDocument,
  type FinalizedSegmentSnapshot,
  type ITEICategoryId,
  type NextYearMotto,
  type PptDensityOption,
  type SlideBoxRectIn,
  type SlideContentRangeRecord,
  type SlideDeckCompiled,
  type SlideSpec,
  type SlideTableCellSpec,
  type SlideTableRowSpec,
  type SlideTableSpec,
  type SlideTextBlockSpec,
} from './contract';
import { formatCentiDays } from './workdays';

// ============================================================================
// 常量定义
// ============================================================================

const PT_PER_IN = 72;
const MARGIN_X_IN = 0.52;
const CONTENT_WIDTH_IN = 12.28; // 0.52 + 12.28 = 12.80 (与右下禁入区右缘严格对齐)
const FOOTER_Y_IN = 6.9; // 严格位于右下禁入区底边 6.66 in 之下，且 6.9 + 0.34 = 7.24 < 7.5 in
const FOOTER_H_IN = 0.34;
const BUSINESS_CONCLUSION_Y_IN = 1.15;
const BUSINESS_TABLE_BOTTOM_LIMIT_IN = BUSINESS_RESERVED_WHITE_ZONE.yIn - 0.04; // 4.32 in <= 4.36 in
const BUSINESS_TABLE_COL_WIDTHS_IN = [2.45, 7.23, 1.45, 1.15] as const; // sum = 12.28
const BUSINESS_TABLE_PAD_X_IN = 0.08;
const BUSINESS_TABLE_PAD_Y_IN = 0.045;
const BUSINESS_TABLE_BORDER_PT = 0.75;
const BUSINESS_TABLE_LINE_HEIGHT_FACTOR = 1.3;
const BOLD_WIDTH_FACTOR = 1.06;
const INSTITUTE_FULL_NAME = '机械工业仪器仪表综合技术经济研究所';
const HIGHLIGHT_PAD_X_IN = 0.16;
const HIGHLIGHT_PAD_Y_IN = 0.12;

// 中文行首禁则（使用 \uFF01 转义避免源码出现全角叹号字面量）
const NO_START_CHARS = new Set([
  '\uFF0C', // ，
  '\u3002', // 。
  '\uFF1B', // ；
  '\uFF1A', // ：
  '\uFF01', // 全角叹号
  '\uFF1F', // ？
  '\u3001', // 、
  '\uFF09', // ）
  '\u300B', // 》
  '\u3011', // 】
  '\u300D', // 」
  '\u300F', // 』
  '\u201D', // ”
  '\u2019', // ’
  '%',
  '\uFF05', // ％
  '.',
  ',',
  ';',
  ':',
  '!',
  '?',
  ')',
  '}',
  ']',
]);

// 中文行尾禁则
const NO_END_CHARS = new Set([
  '\uFF08', // （
  '\u300A', // 《
  '\u3010', // 【
  '\u300C', // 「
  '\u300E', // 『
  '\u201C', // “
  '\u2018', // ‘
  '(',
  '{',
  '[',
]);

const FULLWIDTH_PUNCT_SET = new Set([
  '\uFF0C', '\u3002', '\uFF1B', '\uFF1A', '\uFF01', '\uFF1F', '\u3001',
  '\uFF08', '\uFF09', '\u300A', '\u300B', '\u3010', '\u3011', '\u300C',
  '\u300D', '\u300E', '\u300F', '\u201C', '\u201D', '\u2018', '\u2019',
  '\u2014', '\u2026', '\u3000',
]);

const BRIEFING_KEYWORD_RE = /(?:\d|报告|标准|专利|论文|软件|平台|上线|验收|完成|交付|通过|评审|发布|立项)/;
const ASCII_TOKEN_CHAR_RE = /^[A-Za-z0-9./_-]$/;
const COMBINING_MARK_RE = /\p{M}+/gu;
const EMOJI_PICTO_RE = /\p{Extended_Pictographic}/u;
const CJK_FULLWIDTH_RE =
  /[\u2E80-\u2EFF\u3000-\u303F\u3040-\u30FF\u3100-\u312F\u3130-\u318F\u3200-\u4DBF\u4E00-\u9FFF\uAC00-\uD7AF\uF900-\uFAFF\uFE30-\uFE4F\uFF00-\uFF60\uFFE0-\uFFE6\u{20000}-\u{2EBEF}]/u;

// ============================================================================
// 字素簇切分与保守宽度测量
// ============================================================================

const graphemeSegmenter: Intl.Segmenter | null =
  typeof Intl !== 'undefined' && typeof Intl.Segmenter === 'function'
    ? new Intl.Segmenter('zh-CN', { granularity: 'grapheme' })
    : null;

function splitGraphemes(text: string): string[] {
  if (!text) return [];
  if (graphemeSegmenter) {
    return Array.from(graphemeSegmenter.segment(text), (part) => part.segment);
  }
  return Array.from(text);
}

/**
 * 估算单个字素簇在微软雅黑字体下的保守宽度（单位：em）。
 * 明确区分宽拉丁（W/M/w/m）、窄拉丁（i/l/j/I/f/t/r）、数字、常规拉丁、标点与 CJK 全角，
 * 并对粗体施加保守加宽系数。
 */
export function measureCharWidthEm(grapheme: string, bold = false): number {
  if (!grapheme) return 0;
  if (grapheme === '\n' || grapheme === '\r' || grapheme === '\u200B' || grapheme === '\uFEFF') {
    return 0;
  }

  // 若为扩展象形符号序列，按宽符号保守估宽
  if (EMOJI_PICTO_RE.test(grapheme)) {
    return 1.08 * (bold ? BOLD_WIDTH_FACTOR : 1);
  }

  // 剥离组合重音标记，以基字符估宽（避免 e + U+0301 双倍计宽）
  const base = grapheme.replace(COMBINING_MARK_RE, '');
  if (!base) return 0;

  let baseEm: number;
  if (base === ' ') {
    baseEm = 0.3;
  } else if (base === '\t') {
    baseEm = 1.2;
  } else if (base === '\u00B7') {
    baseEm = 0.5;
  } else if (base === 'W') {
    baseEm = 1.0;
  } else if (base === 'M') {
    baseEm = 0.98;
  } else if (base === 'm') {
    baseEm = 0.9;
  } else if (base === 'w') {
    baseEm = 0.86;
  } else if ('ilIj|\''.includes(base)) {
    baseEm = 0.32;
  } else if ('ftr!.,'.includes(base)) {
    baseEm = 0.36;
  } else if (':;'.includes(base)) {
    baseEm = 0.38;
  } else if (base >= '0' && base <= '9') {
    baseEm = 0.58;
  } else if ('GOQDHNU'.includes(base)) {
    baseEm = 0.76;
  } else if (base >= 'A' && base <= 'Z') {
    baseEm = 0.68;
  } else if (base >= 'a' && base <= 'z') {
    baseEm = 0.56;
  } else if ('()[]{}-/~'.includes(base)) {
    baseEm = 0.42;
  } else if (base === '_') {
    baseEm = 0.52;
  } else if (base === '"') {
    baseEm = 0.44;
  } else if (FULLWIDTH_PUNCT_SET.has(base)) {
    baseEm = 1.02;
  } else if (CJK_FULLWIDTH_RE.test(base)) {
    baseEm = 1.02;
  } else {
    // 含高位代理对的特殊数学/符号字符按 0.82em 保守处理
    const cp = base.codePointAt(0) ?? 0;
    baseEm = cp > 0xffff ? 0.82 : 0.62;
  }

  return baseEm * (bold ? BOLD_WIDTH_FACTOR : 1);
}

/**
 * 估算文本在指定字号与字重下的保守渲染宽度（单位：pt）。
 */
export function measureTextWidthPt(text: string, fontPt: number, bold = false): number {
  if (!text || fontPt <= 0) return 0;
  let totalEm = 0;
  for (const g of splitGraphemes(text)) {
    totalEm += measureCharWidthEm(g, bold);
  }
  return totalEm * fontPt;
}

interface WrappedSpanLine {
  text: string;
  start: number; // 在输入段落中的 UTF-16 起点
  end: number; // 在输入段落中的 UTF-16 终点
}

function wrapSingleParagraphWithOffsets(
  paragraph: string,
  baseOffset: number,
  maxWidthPt: number,
  fontPt: number,
  bold: boolean,
): WrappedSpanLine[] {
  if (paragraph.length === 0) {
    return [{ text: '', start: baseOffset, end: baseOffset }];
  }
  if (fontPt <= 0) {
    return [{ text: paragraph, start: baseOffset, end: baseOffset + paragraph.length }];
  }

  const graphemes = splitGraphemes(paragraph);
  const widths = graphemes.map((g) => measureCharWidthEm(g, bold) * fontPt);
  const out: WrappedSpanLine[] = [];

  let lineStartOffset = baseOffset;
  let lineGraphemes: string[] = [];
  let lineWidths: number[] = [];
  let lineWidthPt = 0;
  let cursor = baseOffset;

  const flushLine = () => {
    const lineText = lineGraphemes.join('');
    out.push({
      text: lineText,
      start: lineStartOffset,
      end: lineStartOffset + lineText.length,
    });
    lineStartOffset += lineText.length;
    lineGraphemes = [];
    lineWidths = [];
    lineWidthPt = 0;
  };

  for (let i = 0; i < graphemes.length; i++) {
    const g = graphemes[i];
    const gw = widths[i];

    // 每行至少推进 1 个字素簇，永不死循环
    if (lineGraphemes.length === 0) {
      lineGraphemes.push(g);
      lineWidths.push(gw);
      lineWidthPt = gw;
      cursor += g.length;
      continue;
    }

    if (lineWidthPt + gw <= maxWidthPt + 1e-6) {
      lineGraphemes.push(g);
      lineWidths.push(gw);
      lineWidthPt += gw;
      cursor += g.length;
      continue;
    }

    // 超出可用宽度：先处理中文禁则与 ASCII 词边界
    const carriedGraphemes: string[] = [];
    const carriedWidths: number[] = [];
    let carriedWidthPt = 0;

    if (NO_START_CHARS.has(g)) {
      // 行首禁则：将上一字素簇（及紧邻的行尾禁则符）拉至下一行与标点同行
      const lastIdx = lineGraphemes.length - 1;
      const lastG = lineGraphemes[lastIdx];
      const lastW = lineWidths[lastIdx];
      if (
        lineGraphemes.length >= 2 &&
        !NO_START_CHARS.has(lastG) &&
        !NO_END_CHARS.has(lastG) &&
        lastW + gw <= maxWidthPt + 1e-6
      ) {
        carriedGraphemes.unshift(lastG);
        carriedWidths.unshift(lastW);
        carriedWidthPt += lastW;
        lineGraphemes.pop();
        lineWidths.pop();
        lineWidthPt -= lastW;

        while (
          lineGraphemes.length >= 2 &&
          NO_END_CHARS.has(lineGraphemes[lineGraphemes.length - 1]) &&
          carriedWidthPt + lineWidths[lineWidths.length - 1] + gw <= maxWidthPt + 1e-6
        ) {
          const prevG = lineGraphemes.pop()!;
          const prevW = lineWidths.pop()!;
          lineWidthPt -= prevW;
          carriedGraphemes.unshift(prevG);
          carriedWidths.unshift(prevW);
          carriedWidthPt += prevW;
        }
      }
    } else if (NO_END_CHARS.has(lineGraphemes[lineGraphemes.length - 1])) {
      // 行尾禁则：将末尾连续开括号拉至下一行
      let k = lineGraphemes.length - 1;
      let pullWidth = 0;
      while (k >= 1 && NO_END_CHARS.has(lineGraphemes[k])) {
        pullWidth += lineWidths[k];
        k--;
      }
      if (k >= 0 && lineGraphemes.length - (k + 1) > 0 && pullWidth + gw <= maxWidthPt + 1e-6) {
        const pullCount = lineGraphemes.length - (k + 1);
        for (let p = 0; p < pullCount; p++) {
          const prevG = lineGraphemes.pop()!;
          const prevW = lineWidths.pop()!;
          lineWidthPt -= prevW;
          carriedGraphemes.unshift(prevG);
          carriedWidths.unshift(prevW);
          carriedWidthPt += prevW;
        }
      }
    } else if (
      ASCII_TOKEN_CHAR_RE.test(lineGraphemes[lineGraphemes.length - 1]) &&
      ASCII_TOKEN_CHAR_RE.test(g)
    ) {
      // ASCII 单词/标准号尽量保持完整，在行尾最近 45% 的空格处断行
      const minKeepIdx = Math.max(1, Math.floor(lineGraphemes.length * 0.55));
      let spaceIdx = -1;
      for (let k = lineGraphemes.length - 1; k >= minKeepIdx; k--) {
        if (lineGraphemes[k] === ' ') {
          spaceIdx = k;
          break;
        }
      }
      if (spaceIdx >= minKeepIdx) {
        let tokenW = 0;
        for (let k = spaceIdx + 1; k < lineGraphemes.length; k++) {
          tokenW += lineWidths[k];
        }
        if (tokenW + gw <= maxWidthPt + 1e-6) {
          const pullCount = lineGraphemes.length - (spaceIdx + 1);
          for (let p = 0; p < pullCount; p++) {
            const prevG = lineGraphemes.pop()!;
            const prevW = lineWidths.pop()!;
            lineWidthPt -= prevW;
            carriedGraphemes.unshift(prevG);
            carriedWidths.unshift(prevW);
            carriedWidthPt += prevW;
          }
        }
      }
    }

    flushLine();

    for (let c = 0; c < carriedGraphemes.length; c++) {
      lineGraphemes.push(carriedGraphemes[c]);
      lineWidths.push(carriedWidths[c]);
      lineWidthPt += carriedWidths[c];
    }
    lineGraphemes.push(g);
    lineWidths.push(gw);
    lineWidthPt += gw;
    cursor += g.length;
  }

  if (lineGraphemes.length > 0 || cursor === baseOffset) {
    flushLine();
  }

  return out;
}

function wrapTextWithOffsets(
  text: string,
  maxWidthPt: number,
  fontPt: number,
  bold: boolean,
): WrappedSpanLine[] {
  if (text.length === 0) {
    return [{ text: '', start: 0, end: 0 }];
  }

  const results: WrappedSpanLine[] = [];
  let paraStart = 0;
  let i = 0;

  while (i < text.length) {
    const ch = text[i];
    if (ch === '\n' || ch === '\r') {
      const para = text.slice(paraStart, i);
      results.push(...wrapSingleParagraphWithOffsets(para, paraStart, maxWidthPt, fontPt, bold));
      const sepLen = ch === '\r' && i + 1 < text.length && text[i + 1] === '\n' ? 2 : 1;
      i += sepLen;
      // 将换行符归入前一行源范围末尾，确保跨页恰好落在强制换行处时区间仍无缝连续
      if (results.length > 0) {
        results[results.length - 1].end = i;
      }
      paraStart = i;
      if (paraStart === text.length) {
        results.push({ text: '', start: paraStart, end: paraStart });
      }
      continue;
    }
    i++;
  }

  if (paraStart < text.length) {
    const para = text.slice(paraStart);
    results.push(...wrapSingleParagraphWithOffsets(para, paraStart, maxWidthPt, fontPt, bold));
  }

  return results;
}

/**
 * 字素簇安全折行，支持中文行首行尾禁则与显式换行符，保证零死循环与零字符丢失。
 */
export function wrapTextToLines(
  text: string,
  maxWidthPt: number,
  fontPt: number,
  bold = false,
): string[] {
  return wrapTextWithOffsets(text, maxWidthPt, fontPt, bold).map((item) => item.text);
}

// ============================================================================
// 内部排版辅助函数
// ============================================================================

interface DisplaySourceLine {
  text: string;
  sourceStart: number | null;
  sourceEnd: number | null;
  clauseIds: string[];
}

function makeTextBlock(params: {
  blockId: string;
  role: SlideTextBlockSpec['role'];
  text: string;
  rect: SlideBoxRectIn;
  fontPt: number;
  lineHeightFactor?: number;
  bold?: boolean;
  colorHex: string;
  align?: SlideTextBlockSpec['align'];
  valign?: SlideTextBlockSpec['valign'];
  fillHex?: string;
  borderHex?: string;
  borderPt?: number;
  padXIn?: number;
  lines?: string[];
  sourceSegmentId?: string;
  sourceRange?: { start: number; end: number };
}): SlideTextBlockSpec {
  const padXPt = (params.padXIn ?? 0) * PT_PER_IN;
  const maxWidthPt = Math.max(1, params.rect.wIn * PT_PER_IN - 2 * padXPt);
  const lineHeightPt = params.fontPt * (params.lineHeightFactor ?? 1.25);
  const lines = params.lines ?? wrapTextToLines(params.text, maxWidthPt, params.fontPt, Boolean(params.bold));
  return {
    blockId: params.blockId,
    role: params.role,
    text: params.text,
    lines,
    rect: params.rect,
    fontPt: params.fontPt,
    lineHeightPt,
    bold: params.bold,
    colorHex: params.colorHex,
    align: params.align ?? 'left',
    valign: params.valign ?? 'top',
    fillHex: params.fillHex,
    borderHex: params.borderHex,
    borderPt: params.borderPt,
    sourceSegmentId: params.sourceSegmentId,
    sourceRange: params.sourceRange,
  };
}

function makeCell(params: {
  text: string;
  colWidthIn: number;
  padXIn: number;
  borderPt: number;
  fontPt: number;
  lineHeightFactor: number;
  bold?: boolean;
  colorHex: string;
  fillHex?: string;
  align: SlideTableCellSpec['align'];
  valign?: SlideTableCellSpec['valign'];
  lines?: string[];
  sourceSegmentId?: string;
  sourceClauseIds?: string[];
  sourceRange?: { start: number; end: number };
  isContinuation?: boolean;
}): SlideTableCellSpec {
  const maxWidthPt = Math.max(1, params.colWidthIn * PT_PER_IN - 2 * params.padXIn * PT_PER_IN - params.borderPt);
  const lineHeightPt = params.fontPt * params.lineHeightFactor;
  const lines = params.lines ?? wrapTextToLines(params.text, maxWidthPt, params.fontPt, Boolean(params.bold));
  return {
    text: params.text,
    lines,
    fontPt: params.fontPt,
    lineHeightPt,
    bold: params.bold,
    colorHex: params.colorHex,
    fillHex: params.fillHex,
    align: params.align,
    valign: params.valign ?? 'middle',
    sourceSegmentId: params.sourceSegmentId,
    sourceClauseIds: params.sourceClauseIds,
    sourceRange: params.sourceRange,
    isContinuation: params.isContinuation,
  };
}

function computeRowHeightIn(
  cells: SlideTableCellSpec[],
  padYIn: number,
  borderPt: number,
): number {
  let maxContentPt = 0;
  for (const cell of cells) {
    const h = Math.max(1, cell.lines.length) * cell.lineHeightPt;
    if (h > maxContentPt) maxContentPt = h;
  }
  return (maxContentPt + 2 * padYIn * PT_PER_IN + borderPt) / PT_PER_IN;
}

function getSegmentTitle(seg: FinalizedSegmentSnapshot): string {
  const raw = seg.titlePrefix.trim();
  if (raw.length > 0) return raw;
  if (seg.listIndexLabel && seg.listIndexLabel.trim().length > 0) {
    return seg.listIndexLabel.trim();
  }
  if (seg.role === 'category_adjustment') {
    return '未列项工时说明';
  }
  return '业务事项';
}

function getSegmentPhaseText(seg: FinalizedSegmentSnapshot): string {
  if (seg.role === 'category_adjustment') {
    return '工时核定';
  }
  if (seg.startPhase && seg.currentPhase) {
    if (seg.startPhase === seg.currentPhase) {
      return seg.currentPhase;
    }
    return `${seg.startPhase}\u2192${seg.currentPhase}`;
  }
  if (seg.currentPhase) return seg.currentPhase;
  if (seg.startPhase) return seg.startPhase;
  return '已推进';
}

function getCategoryActiveSegments(cat: FinalizedCategoryBlock): FinalizedSegmentSnapshot[] {
  return cat.segments.filter(
    (seg) => seg.resolvedBodyText.length > 0 || seg.reconciledCentiDays > 0,
  );
}

function isCategoryActive(cat: FinalizedCategoryBlock): boolean {
  if (cat.reconciledCentiDays > 0) return true;
  if (cat.segments.length === 0) return false;
  return cat.segments.some((seg) => seg.resolvedBodyText.length > 0);
}

function selectBriefingClauses(
  seg: FinalizedSegmentSnapshot,
  flagshipIds: Set<string>,
): ClauseProvenance[] {
  if (seg.clauses.length === 0) return [];
  if (
    seg.isCustomOverridden ||
    (seg.entityId && flagshipIds.has(seg.entityId)) ||
    seg.role === 'category_adjustment' ||
    seg.clauses.length <= 2
  ) {
    return [...seg.clauses];
  }

  const pickedIndices = new Set<number>([0, seg.clauses.length - 1]);
  for (let i = 1; i < seg.clauses.length - 1; i++) {
    if (BRIEFING_KEYWORD_RE.test(seg.clauses[i].clauseText)) {
      pickedIndices.add(i);
    }
  }
  return Array.from(pickedIndices)
    .sort((a, b) => a - b)
    .map((idx) => seg.clauses[idx]);
}

/**
 * 尝试将 segments.clauses 顺序映射到 resolvedBodyText 的无间隙区间。
 * 只有全部条款按序命中时才返回分区；否则回退为原始全文连续区间。
 */
function mapClausesToBodyPartition(
  bodyText: string,
  clauses: ClauseProvenance[],
): Array<{ clause: ClauseProvenance; start: number; end: number }> | null {
  if (clauses.length < 2 || bodyText.length === 0) return null;
  const rawMatches: Array<{ clause: ClauseProvenance; start: number; end: number }> = [];
  let cursor = 0;

  for (const clause of clauses) {
    const t = clause.clauseText;
    if (!t) return null;
    const idx = bodyText.indexOf(t, cursor);
    if (idx < 0) return null;
    rawMatches.push({ clause, start: idx, end: idx + t.length });
    cursor = idx + t.length;
  }

  // 将条款间分隔符与首尾空白归入相邻区间，确保严格覆盖 [0, bodyText.length)
  const partitioned: Array<{ clause: ClauseProvenance; start: number; end: number }> = [];
  for (let i = 0; i < rawMatches.length; i++) {
    const start = i === 0 ? 0 : rawMatches[i].start;
    const end = i === rawMatches.length - 1 ? bodyText.length : rawMatches[i + 1].start;
    partitioned.push({ clause: rawMatches[i].clause, start, end });
  }
  return partitioned;
}

function buildDisplayLinesForComprehensive(
  seg: FinalizedSegmentSnapshot,
  workColMaxWidthPt: number,
  fontPt: number,
): DisplaySourceLine[] {
  const body = seg.resolvedBodyText;
  if (body.length === 0) {
    const fallbackText =
      seg.reconciledCentiDays > 0 ? '（已核定工时，无附加文字明细）' : '';
    if (!fallbackText) return [{ text: '', sourceStart: null, sourceEnd: null, clauseIds: [] }];
    return wrapTextToLines(fallbackText, workColMaxWidthPt, fontPt, false).map((text) => ({
      text,
      sourceStart: null,
      sourceEnd: null,
      clauseIds: [],
    }));
  }

  const partition = mapClausesToBodyPartition(body, seg.clauses);
  if (partition) {
    const lines: DisplaySourceLine[] = [];
    for (let i = 0; i < partition.length; i++) {
      const part = partition[i];
      const prefix = `${i + 1}\uFF09`;
      const rawSlice = body.slice(part.start, part.end);
      const displaySlice = `${prefix}${rawSlice}`;
      const wrapped = wrapTextWithOffsets(displaySlice, workColMaxWidthPt, fontPt, false);
      const prefixLen = prefix.length;

      for (const wl of wrapped) {
        const mappedStart = Math.max(part.start, part.start + Math.max(0, wl.start - prefixLen));
        const mappedEnd = Math.max(mappedStart, Math.min(part.end, part.start + Math.max(0, wl.end - prefixLen)));
        lines.push({
          text: wl.text,
          sourceStart: mappedStart,
          sourceEnd: mappedEnd,
          clauseIds: [part.clause.clauseId],
        });
      }
    }
    return lines;
  }

  const singleClauseIds = seg.clauses.map((c) => c.clauseId);
  return wrapTextWithOffsets(body, workColMaxWidthPt, fontPt, false).map((wl) => ({
    text: wl.text,
    sourceStart: wl.start,
    sourceEnd: wl.end,
    clauseIds: singleClauseIds,
  }));
}

function buildDisplayLinesForBriefing(
  seg: FinalizedSegmentSnapshot,
  selectedClauses: ClauseProvenance[],
  workColMaxWidthPt: number,
  fontPt: number,
): DisplaySourceLine[] {
  const body = seg.resolvedBodyText;
  if (selectedClauses.length === 0 || selectedClauses.length === seg.clauses.length) {
    return buildDisplayLinesForComprehensive(seg, workColMaxWidthPt, fontPt);
  }

  const lines: DisplaySourceLine[] = [];
  let cursor = 0;
  for (let i = 0; i < selectedClauses.length; i++) {
    const clause = selectedClauses[i];
    const prefix = selectedClauses.length >= 2 ? `${i + 1}\uFF09` : '';
    const displayText = `${prefix}${clause.clauseText}`;
    const idx = body.indexOf(clause.clauseText, cursor);
    const clauseStart = idx >= 0 ? idx : null;
    const clauseEnd = idx >= 0 ? idx + clause.clauseText.length : null;
    if (idx >= 0) {
      cursor = idx + clause.clauseText.length;
    }

    const wrapped = wrapTextWithOffsets(displayText, workColMaxWidthPt, fontPt, false);
    const prefixLen = prefix.length;
    for (const wl of wrapped) {
      if (clauseStart !== null && clauseEnd !== null) {
        const mappedStart = Math.max(clauseStart, clauseStart + Math.max(0, wl.start - prefixLen));
        const mappedEnd = Math.max(mappedStart, Math.min(clauseEnd, clauseStart + Math.max(0, wl.end - prefixLen)));
        lines.push({
          text: wl.text,
          sourceStart: mappedStart,
          sourceEnd: mappedEnd,
          clauseIds: [clause.clauseId],
        });
      } else {
        lines.push({
          text: wl.text,
          sourceStart: null,
          sourceEnd: null,
          clauseIds: [clause.clauseId],
        });
      }
    }
  }
  return lines;
}

function splitGroundableDirections(effortDirections: string, suggestions: string): string[] {
  const normalizeItems = (raw: string): string[] => {
    if (!raw.trim()) return [];
    const parts = raw
      .split(/(?:\r?\n|[；;]|(?=\d+[)）]))/g)
      .map((s) => s.replace(/^\s*(?:\d+[)）.、]|[（(]\d+[）)])\s*/, '').trim())
      .filter((s) => s.length > 0);
    return parts;
  };

  const items = normalizeItems(effortDirections);
  if (items.length < 3 && suggestions.trim()) {
    const sugItems = normalizeItems(suggestions);
    for (const s of sugItems) {
      if (items.length >= 3) break;
      if (!items.includes(s)) items.push(s);
    }
  }
  if (items.length === 0) {
    return ['持续围绕年度重点任务提升技术深度与交付质量。'];
  }
  return items.slice(0, 3);
}

function appendFooterAndPageNumber(
  slide: SlideSpec,
  footerText: string,
  isCover: boolean,
): void {
  const colorHex = PPT_BRAND_COLORS.subtle;
  if (!isCover) {
    slide.textBlocks.push(
      makeTextBlock({
        blockId: `${slide.slideId}:footer`,
        role: 'footer',
        text: footerText,
        rect: { xIn: MARGIN_X_IN, yIn: FOOTER_Y_IN, wIn: 8.8, hIn: FOOTER_H_IN },
        fontPt: 10,
        lineHeightFactor: 1.2,
        colorHex,
        align: 'left',
        valign: 'middle',
      }),
    );
  }
  slide.textBlocks.push(
    makeTextBlock({
      blockId: `${slide.slideId}:page_number`,
      role: 'page_number',
      text: String(slide.slideNumber),
      lines: [String(slide.slideNumber)],
      rect: { xIn: 11.4, yIn: FOOTER_Y_IN, wIn: 1.4, hIn: FOOTER_H_IN },
      fontPt: 10,
      lineHeightFactor: 1.2,
      colorHex,
      align: 'right',
      valign: 'middle',
    }),
  );
}

function addTopHeader(
  slide: SlideSpec,
  title: string,
  sectionBadge?: string,
): void {
  const headerFontPt = title.length > 20 ? 22 : 26;
  const xStart = sectionBadge ? MARGIN_X_IN + 0.86 : MARGIN_X_IN;
  if (sectionBadge) {
    slide.textBlocks.push(
      makeTextBlock({
        blockId: `${slide.slideId}:badge`,
        role: 'badge',
        text: sectionBadge,
        lines: [sectionBadge],
        rect: { xIn: MARGIN_X_IN, yIn: 0.32, wIn: 0.72, hIn: 0.44 },
        fontPt: 14,
        bold: true,
        colorHex: PPT_BRAND_COLORS.surface,
        fillHex: PPT_BRAND_COLORS.navy,
        align: 'center',
        valign: 'middle',
      }),
    );
  }
  slide.textBlocks.push(
    makeTextBlock({
      blockId: `${slide.slideId}:header_title`,
      role: 'header_title',
      text: title,
      rect: { xIn: xStart, yIn: 0.28, wIn: CONTENT_WIDTH_IN - (xStart - MARGIN_X_IN), hIn: 0.54 },
      fontPt: headerFontPt,
      lineHeightFactor: 1.15,
      bold: true,
      colorHex: PPT_BRAND_COLORS.navy,
      align: 'left',
      valign: 'middle',
    }),
  );
  slide.lines.push({
    lineId: `${slide.slideId}:header_line`,
    rect: { xIn: MARGIN_X_IN, yIn: 0.88, wIn: CONTENT_WIDTH_IN, hIn: 0.025 },
    colorHex: PPT_BRAND_COLORS.skyLine,
  });
}

// ============================================================================
// 分页编译器：各页型构建
// ============================================================================

function buildCoverSlide(doc: FinalizedDocument): SlideSpec {
  const slide: SlideSpec = {
    slideId: 'slide-cover',
    slideNumber: 1,
    pageType: 'cover',
    sectionTitle: '封面',
    useCoverBackground: true,
    textBlocks: [],
    tables: [],
    lines: [],
    contentRanges: [],
  };

  slide.textBlocks.push(
    makeTextBlock({
      blockId: 'cover:title',
      role: 'title',
      text: '年度工作总结报告',
      rect: { xIn: 0.9, yIn: 1.65, wIn: 11.5, hIn: 1.15 },
      fontPt: 58,
      lineHeightFactor: 1.15,
      bold: true,
      colorHex: PPT_BRAND_COLORS.navy,
      align: 'left',
      valign: 'middle',
    }),
  );

  slide.textBlocks.push(
    makeTextBlock({
      blockId: 'cover:subtitle',
      role: 'subtitle',
      text: `${doc.coverYear}年度`,
      rect: { xIn: 0.9, yIn: 2.82, wIn: 6.5, hIn: 0.65 },
      fontPt: 34,
      lineHeightFactor: 1.15,
      bold: true,
      colorHex: PPT_BRAND_COLORS.focalRed,
      align: 'left',
      valign: 'middle',
    }),
  );

  slide.lines.push({
    lineId: 'cover:accent_line',
    rect: { xIn: 0.9, yIn: 3.62, wIn: 5.2, hIn: 0.04 },
    colorHex: PPT_BRAND_COLORS.skyLine,
  });

  const nameLine = doc.jobTitle ? `${doc.employeeName}　${doc.jobTitle}` : doc.employeeName;
  const metaText = [doc.department.trim(), nameLine.trim(), `${doc.coverYear}年12月`]
    .filter(Boolean)
    .join('\n');
  slide.textBlocks.push(
    makeTextBlock({
      blockId: 'cover:meta',
      role: 'meta',
      text: metaText,
      rect: { xIn: 0.9, yIn: 3.9, wIn: 8.8, hIn: 1.45 },
      fontPt: 20,
      lineHeightFactor: 1.45,
      colorHex: PPT_BRAND_COLORS.ink,
      align: 'left',
      valign: 'top',
    }),
  );

  slide.textBlocks.push(
    makeTextBlock({
      blockId: 'cover:institute',
      role: 'meta',
      text: INSTITUTE_FULL_NAME,
      rect: { xIn: 0.9, yIn: 6.1, wIn: 10.2, hIn: 0.48 },
      fontPt: 16,
      lineHeightFactor: 1.2,
      bold: true,
      colorHex: PPT_BRAND_COLORS.navy,
      align: 'left',
      valign: 'middle',
    }),
  );

  return slide;
}

function buildOverviewSlides(
  doc: FinalizedDocument,
  capacityWarnings: string[],
): SlideSpec[] {
  const slides: SlideSpec[] = [];
  const totalDaysStr = formatCentiDays(doc.totalAnnualCentiDays);
  const coveredCount = doc.coveredMonths.length;
  const totalValidItems = doc.orderedCategoryBlocks.reduce((sum, c) => sum + c.validItemCount, 0);

  const conclusionText = `全年核定工时 ${totalDaysStr} 天，覆盖 ${coveredCount} 个月，共 ${totalValidItems} 项有效工作。`;

  const slide: SlideSpec = {
    slideId: 'slide-overview-1',
    slideNumber: 0,
    pageType: 'overview',
    sectionCode: '一',
    sectionTitle: '年度工作总览',
    useCoverBackground: false,
    textBlocks: [],
    tables: [],
    lines: [],
    contentRanges: [],
  };
  addTopHeader(slide, '年度工作总览', '一');

  let conclusionFontPt = 24;
  let conclusionLines = wrapTextToLines(conclusionText, CONTENT_WIDTH_IN * PT_PER_IN, conclusionFontPt, true);
  if (conclusionLines.length > 2) {
    conclusionFontPt = 20;
    conclusionLines = wrapTextToLines(conclusionText, CONTENT_WIDTH_IN * PT_PER_IN, conclusionFontPt, true);
  }
  const conclusionHIn = (conclusionLines.length * conclusionFontPt * 1.22) / PT_PER_IN;
  slide.textBlocks.push(
    makeTextBlock({
      blockId: 'overview:conclusion',
      role: 'conclusion',
      text: conclusionText,
      lines: conclusionLines,
      rect: { xIn: MARGIN_X_IN, yIn: 1.04, wIn: CONTENT_WIDTH_IN, hIn: Math.max(0.4, conclusionHIn) },
      fontPt: conclusionFontPt,
      lineHeightFactor: 1.22,
      bold: true,
      colorHex: PPT_BRAND_COLORS.navy,
      align: 'left',
      valign: 'middle',
    }),
  );

  // 八类汇总表
  const tableYIn = 1.04 + Math.max(0.4, conclusionHIn) + 0.14;
  const colWidths = [4.98, 2.5, 2.4, 2.4] as const; // sum = 12.28
  const padX = 0.08;
  const padY = 0.04;
  const borderPt = 0.75;
  const lineFactor = 1.25;

  const headerCells: SlideTableCellSpec[] = [
    makeCell({
      text: '工作类别',
      colWidthIn: colWidths[0],
      padXIn: padX,
      borderPt,
      fontPt: 13,
      lineHeightFactor: lineFactor,
      bold: true,
      colorHex: PPT_BRAND_COLORS.surface,
      fillHex: PPT_BRAND_COLORS.tableHeader,
      align: 'left',
    }),
    makeCell({
      text: '核定工时',
      colWidthIn: colWidths[1],
      padXIn: padX,
      borderPt,
      fontPt: 13,
      lineHeightFactor: lineFactor,
      bold: true,
      colorHex: PPT_BRAND_COLORS.surface,
      fillHex: PPT_BRAND_COLORS.tableHeader,
      align: 'center',
    }),
    makeCell({
      text: '占比',
      colWidthIn: colWidths[2],
      padXIn: padX,
      borderPt,
      fontPt: 13,
      lineHeightFactor: lineFactor,
      bold: true,
      colorHex: PPT_BRAND_COLORS.surface,
      fillHex: PPT_BRAND_COLORS.tableHeader,
      align: 'center',
    }),
    makeCell({
      text: '有效事项数',
      colWidthIn: colWidths[3],
      padXIn: padX,
      borderPt,
      fontPt: 13,
      lineHeightFactor: lineFactor,
      bold: true,
      colorHex: PPT_BRAND_COLORS.surface,
      fillHex: PPT_BRAND_COLORS.tableHeader,
      align: 'center',
    }),
  ];

  const rows: SlideTableRowSpec[] = [
    {
      rowId: 'overview:row:header',
      rowHeightIn: computeRowHeightIn(headerCells, padY, borderPt),
      isHeader: true,
      cells: headerCells,
    },
  ];

  for (let i = 0; i < ITEI_CATEGORIES.length; i++) {
    const def = ITEI_CATEGORIES[i];
    const block = doc.categories[def.id];
    const fillHex = i % 2 === 1 ? PPT_BRAND_COLORS.surfaceAlt : PPT_BRAND_COLORS.surface;
    const shareText =
      doc.totalAnnualCentiDays > 0 && block.sharePermille !== undefined
        ? `${(block.sharePermille / 10).toFixed(1)}%`
        : '—';
    const cells: SlideTableCellSpec[] = [
      makeCell({
        text: block.fullLabel,
        colWidthIn: colWidths[0],
        padXIn: padX,
        borderPt,
        fontPt: 12,
        lineHeightFactor: lineFactor,
        colorHex: block.reconciledCentiDays > 0 ? PPT_BRAND_COLORS.ink : PPT_BRAND_COLORS.subtle,
        fillHex,
        align: 'left',
      }),
      makeCell({
        text: `${formatCentiDays(block.reconciledCentiDays)}天`,
        colWidthIn: colWidths[1],
        padXIn: padX,
        borderPt,
        fontPt: 12,
        lineHeightFactor: lineFactor,
        bold: block.reconciledCentiDays > 0,
        colorHex: block.reconciledCentiDays > 0 ? PPT_BRAND_COLORS.navy : PPT_BRAND_COLORS.subtle,
        fillHex,
        align: 'center',
      }),
      makeCell({
        text: shareText,
        colWidthIn: colWidths[2],
        padXIn: padX,
        borderPt,
        fontPt: 12,
        lineHeightFactor: lineFactor,
        colorHex: PPT_BRAND_COLORS.muted,
        fillHex,
        align: 'center',
      }),
      makeCell({
        text: `${block.validItemCount}`,
        colWidthIn: colWidths[3],
        padXIn: padX,
        borderPt,
        fontPt: 12,
        lineHeightFactor: lineFactor,
        colorHex: PPT_BRAND_COLORS.muted,
        fillHex,
        align: 'center',
      }),
    ];
    rows.push({
      rowId: `overview:row:cat${def.id}`,
      rowHeightIn: computeRowHeightIn(cells, padY, borderPt),
      cells,
    });
  }

  const tableHeightIn = rows.reduce((sum, r) => sum + r.rowHeightIn, 0);
  const overviewTable: SlideTableSpec = {
    tableId: 'overview:table',
    rect: { xIn: MARGIN_X_IN, yIn: tableYIn, wIn: CONTENT_WIDTH_IN, hIn: tableHeightIn },
    colWidthsIn: [...colWidths],
    borderHex: PPT_BRAND_COLORS.border,
    borderPt,
    paddingXIn: padX,
    paddingYIn: padY,
    rows,
  };
  slide.tables.push(overviewTable);

  // 下方 1pt 蓝色细框列出标志性成果（自动容量评估与续页）
  const flagshipParts: string[] = [];
  if (doc.flagshipSupportAchievements.trim()) {
    flagshipParts.push(`支撑类成果：${doc.flagshipSupportAchievements.trim()}`);
  }
  if (doc.flagshipTechAchievements.trim()) {
    flagshipParts.push(`技术类成果：${doc.flagshipTechAchievements.trim()}`);
  }
  if (flagshipParts.length === 0) {
    flagshipParts.push('标志性成果：待补充核定支撑类与技术类代表成果。');
  }
  const flagshipText = flagshipParts.join('\n');

  const boxYIn = tableYIn + tableHeightIn + 0.2;
  const maxBoxBottomIn = 6.7;
  const availBoxHIn = Math.max(0.8, maxBoxBottomIn - boxYIn);
  const boxPadXIn = 0.16;
  const boxPadYIn = 0.1;
  const boxInnerWidthPt = (CONTENT_WIDTH_IN - 2 * boxPadXIn) * PT_PER_IN;

  let flagFontPt = 14;
  let flagLines = wrapTextToLines(flagshipText, boxInnerWidthPt, flagFontPt, false);
  const lineHFactor = 1.28;
  const fitCountAt = (fontPt: number, availHIn: number) =>
    Math.max(1, Math.floor((availHIn * PT_PER_IN - 2 * boxPadYIn * PT_PER_IN) / (fontPt * lineHFactor)));

  if (flagLines.length > fitCountAt(14, availBoxHIn)) {
    flagFontPt = 13;
    flagLines = wrapTextToLines(flagshipText, boxInnerWidthPt, flagFontPt, false);
  }

  const firstPageCap = fitCountAt(flagFontPt, availBoxHIn);
  const firstSlice = flagLines.slice(0, firstPageCap);
  const remainingSlice = flagLines.slice(firstPageCap);

  slide.textBlocks.push(
    makeTextBlock({
      blockId: 'overview:flagship',
      role: 'body',
      text: firstSlice.join('\n'),
      lines: firstSlice,
      rect: { xIn: MARGIN_X_IN, yIn: boxYIn, wIn: CONTENT_WIDTH_IN, hIn: availBoxHIn },
      fontPt: flagFontPt,
      lineHeightFactor: lineHFactor,
      colorHex: PPT_BRAND_COLORS.ink,
      fillHex: PPT_BRAND_COLORS.surfaceAlt,
      borderHex: PPT_BRAND_COLORS.skyLine,
      borderPt: 1,
      padXIn: boxPadXIn,
      align: 'left',
      valign: 'top',
    }),
  );
  slides.push(slide);

  // 若标志性成果超出首张总览页容量，自动续页呈现，绝不裁切
  let rem = remainingSlice;
  let contIdx = 1;
  while (rem.length > 0) {
    const contSlide: SlideSpec = {
      slideId: `slide-overview-${contIdx + 1}`,
      slideNumber: 0,
      pageType: 'overview',
      sectionCode: '一',
      sectionTitle: '年度工作总览（续）',
      isContinuationPage: true,
      continuationIndex: contIdx,
      useCoverBackground: false,
      textBlocks: [],
      tables: [],
      lines: [],
      contentRanges: [],
    };
    addTopHeader(contSlide, '年度工作总览（续）', '一');
    const contY = 1.15;
    const contH = 5.45;
    const cap = fitCountAt(14, contH);
    const slice = rem.slice(0, cap);
    rem = rem.slice(cap);
    contSlide.textBlocks.push(
      makeTextBlock({
        blockId: `overview:flagship:cont${contIdx}`,
        role: 'body',
        text: slice.join('\n'),
        lines: slice,
        rect: { xIn: MARGIN_X_IN, yIn: contY, wIn: CONTENT_WIDTH_IN, hIn: contH },
        fontPt: 14,
        lineHeightFactor: lineHFactor,
        colorHex: PPT_BRAND_COLORS.ink,
        fillHex: PPT_BRAND_COLORS.surfaceAlt,
        borderHex: PPT_BRAND_COLORS.skyLine,
        borderPt: 1,
        padXIn: boxPadXIn,
        align: 'left',
        valign: 'top',
      }),
    );
    slides.push(contSlide);
    capacityWarnings.push(`总览页标志性成果超出单页容量，已自动增设续页（第 ${contIdx} 续页）。`);
    contIdx++;
  }

  return slides;
}

function buildCategoryHighlightText(
  cat: FinalizedCategoryBlock,
  activeSegs: FinalizedSegmentSnapshot[],
  flagshipIds: Set<string>,
): string {
  const highlights: string[] = [];
  if (cat.introText && cat.introText.trim().length > 0) {
    highlights.push(cat.introText.trim());
  } else {
    highlights.push(
      `核定工时 ${formatCentiDays(cat.reconciledCentiDays)} 天，有效事项 ${cat.validItemCount} 项。`,
    );
  }

  const flagshipSegs = activeSegs.filter((s) => s.entityId && flagshipIds.has(s.entityId));
  const picked = flagshipSegs.length > 0 ? flagshipSegs.slice(0, 2) : activeSegs.slice(0, 2);
  for (const s of picked) {
    const title = getSegmentTitle(s);
    const phase = getSegmentPhaseText(s);
    highlights.push(`${title}：${phase}（${formatCentiDays(s.reconciledCentiDays)}天）`);
  }

  return highlights.join('\n');
}

function buildBusinessSlidesForCategory(params: {
  cat: FinalizedCategoryBlock;
  sectionCode: string;
  density: PptDensityOption;
  flagshipIds: Set<string>;
  selectedClauseIdsBySegment: Record<string, string[]>;
  includedSegmentIds: string[];
  capacityWarnings: string[];
}): SlideSpec[] {
  const {
    cat,
    sectionCode,
    density,
    flagshipIds,
    selectedClauseIdsBySegment,
    includedSegmentIds,
    capacityWarnings,
  } = params;

  const activeSegs = getCategoryActiveSegments(cat);
  const effectiveSegs: FinalizedSegmentSnapshot[] =
    activeSegs.length > 0
      ? activeSegs
      : [
          {
            segmentId: `cat${cat.categoryId}:adjustment-fallback`,
            categoryId: cat.categoryId,
            role: 'category_adjustment',
            spanSignature: `cat${cat.categoryId}:adj`,
            titlePrefix: '未列项调整工时',
            resolvedBodyText: '',
            renderedFullText: '未列项调整工时',
            isCustomOverridden: false,
            reconciledCentiDays: cat.nonProjectAdjustmentCentiDays || cat.reconciledCentiDays,
            activeMonths: [],
            clauses: [],
            sourceSpanIds: [],
          },
        ];

  const conclusionText = `${cat.categoryName}：核定工时 ${formatCentiDays(cat.reconciledCentiDays)} 天，有效事项 ${cat.validItemCount} 项${
    cat.nonProjectAdjustmentCentiDays > 0
      ? `（含调整 ${formatCentiDays(cat.nonProjectAdjustmentCentiDays)} 天）`
      : ''
  }。`;

  let conclusionFontPt = 22;
  let conclusionLines = wrapTextToLines(conclusionText, CONTENT_WIDTH_IN * PT_PER_IN, conclusionFontPt, true);
  if (conclusionLines.length > 2) {
    conclusionFontPt = 19;
    conclusionLines = wrapTextToLines(conclusionText, CONTENT_WIDTH_IN * PT_PER_IN, conclusionFontPt, true);
  }
  const conclusionHIn = Math.max(0.38, (conclusionLines.length * conclusionFontPt * 1.2) / PT_PER_IN);
  const tableYIn = BUSINESS_CONCLUSION_Y_IN + conclusionHIn + 0.08;
  const maxTableHeightIn = BUSINESS_TABLE_BOTTOM_LIMIT_IN - tableYIn;

  const bodyFontPt = 14;
  const headerFontPt = 13.5;
  const colWidths = BUSINESS_TABLE_COL_WIDTHS_IN;
  const padX = BUSINESS_TABLE_PAD_X_IN;
  const padY = BUSINESS_TABLE_PAD_Y_IN;
  const borderPt = BUSINESS_TABLE_BORDER_PT;

  const makeHeaderRow = (slideId: string): SlideTableRowSpec => {
    const headerTexts = ['项目', '主要推进工作', '阶段状态', '核定工时'];
    const headerAligns: Array<'left' | 'center'> = ['left', 'left', 'center', 'center'];
    const cells = headerTexts.map((txt, idx) =>
      makeCell({
        text: txt,
        colWidthIn: colWidths[idx],
        padXIn: padX,
        borderPt,
        fontPt: headerFontPt,
        lineHeightFactor: BUSINESS_TABLE_LINE_HEIGHT_FACTOR,
        bold: true,
        colorHex: PPT_BRAND_COLORS.surface,
        fillHex: PPT_BRAND_COLORS.tableHeader,
        align: headerAligns[idx],
      }),
    );
    return {
      rowId: `${slideId}:header`,
      rowHeightIn: computeRowHeightIn(cells, padY, borderPt),
      isHeader: true,
      cells,
    };
  };

  const titleMaxWidthPt = colWidths[0] * PT_PER_IN - 2 * padX * PT_PER_IN - borderPt;
  const workMaxWidthPt = colWidths[1] * PT_PER_IN - 2 * padX * PT_PER_IN - borderPt;
  const bodyLineHeightPt = bodyFontPt * BUSINESS_TABLE_LINE_HEIGHT_FACTOR;
  const rowChromePt = 2 * padY * PT_PER_IN + borderPt;

  // 左下亮点框文本（自动在 18 -> 16 -> 14pt 之间调整以防溢出）
  const highlightRaw = buildCategoryHighlightText(cat, effectiveSegs, flagshipIds);
  const hlInnerWidthPt = (BUSINESS_HIGHLIGHT_BOX.wIn - 2 * HIGHLIGHT_PAD_X_IN) * PT_PER_IN;
  const hlMaxLinesFor = (fontPt: number) =>
    Math.max(1, Math.floor((BUSINESS_HIGHLIGHT_BOX.hIn * PT_PER_IN - 2 * HIGHLIGHT_PAD_Y_IN * PT_PER_IN) / (fontPt * 1.25)));

  let hlFontPt = 18;
  let hlLines = wrapTextToLines(highlightRaw, hlInnerWidthPt, hlFontPt, false);
  if (hlLines.length > hlMaxLinesFor(18)) {
    hlFontPt = 16;
    hlLines = wrapTextToLines(highlightRaw, hlInnerWidthPt, hlFontPt, false);
  }
  if (hlLines.length > hlMaxLinesFor(16)) {
    hlFontPt = 14;
    hlLines = wrapTextToLines(highlightRaw, hlInnerWidthPt, hlFontPt, false);
  }
  const hlCap = hlMaxLinesFor(hlFontPt);
  if (hlLines.length > hlCap) {
    hlLines = hlLines.slice(0, hlCap);
    capacityWarnings.push(
      `分类“${cat.fullLabel}”左下亮点框摘要超出 14pt 容量上限，已保留前 ${hlCap} 行（完整正文均在表格中无损呈现）。`,
    );
  }

  const categorySlides: SlideSpec[] = [];
  let currentSlide: SlideSpec | null = null;
  let currentHeaderRow: SlideTableRowSpec | null = null;
  let currentDataRows: SlideTableRowSpec[] = [];
  let currentTableHeightIn = 0;

  const openNewSlide = () => {
    const idx = categorySlides.length + 1;
    const slideId = `slide-cat${cat.categoryId}-p${idx}`;
    const headerRow = makeHeaderRow(slideId);
    const slide: SlideSpec = {
      slideId,
      slideNumber: 0,
      pageType: 'business_detail',
      sectionCode,
      sectionTitle: cat.fullLabel,
      categoryId: cat.categoryId,
      isContinuationPage: idx > 1,
      continuationIndex: idx > 1 ? idx - 1 : undefined,
      useCoverBackground: false,
      reservedWhiteZone: { ...BUSINESS_RESERVED_WHITE_ZONE },
      textBlocks: [],
      tables: [],
      lines: [],
      contentRanges: [],
    };
    addTopHeader(slide, idx > 1 ? `${cat.fullLabel}（续）` : cat.fullLabel, sectionCode);

    slide.textBlocks.push(
      makeTextBlock({
        blockId: `${slideId}:conclusion`,
        role: 'conclusion',
        text: conclusionText,
        lines: conclusionLines,
        rect: { xIn: MARGIN_X_IN, yIn: BUSINESS_CONCLUSION_Y_IN, wIn: CONTENT_WIDTH_IN, hIn: conclusionHIn },
        fontPt: conclusionFontPt,
        lineHeightFactor: 1.2,
        bold: true,
        colorHex: PPT_BRAND_COLORS.navy,
        align: 'left',
        valign: 'top',
      }),
    );

    slide.textBlocks.push(
      makeTextBlock({
        blockId: `${slideId}:highlight`,
        role: 'highlight',
        text: hlLines.join('\n'),
        lines: hlLines,
        rect: { ...BUSINESS_HIGHLIGHT_BOX },
        fontPt: hlFontPt,
        lineHeightFactor: 1.25,
        colorHex: PPT_BRAND_COLORS.navy,
        fillHex: PPT_BRAND_COLORS.surfaceAlt,
        borderHex: PPT_BRAND_COLORS.skyLine,
        borderPt: 1,
        padXIn: HIGHLIGHT_PAD_X_IN,
        align: 'left',
        valign: 'middle',
      }),
    );

    currentSlide = slide;
    currentHeaderRow = headerRow;
    currentDataRows = [];
    currentTableHeightIn = headerRow.rowHeightIn;
  };

  const finalizeCurrentSlide = () => {
    if (!currentSlide || !currentHeaderRow || currentDataRows.length === 0) return;
    const allRows = [currentHeaderRow, ...currentDataRows];
    const totalHIn = allRows.reduce((sum, r) => sum + r.rowHeightIn, 0);
    currentSlide.tables.push({
      tableId: `${currentSlide.slideId}:table`,
      rect: { xIn: MARGIN_X_IN, yIn: tableYIn, wIn: CONTENT_WIDTH_IN, hIn: totalHIn },
      colWidthsIn: [...colWidths],
      borderHex: PPT_BRAND_COLORS.border,
      borderPt,
      paddingXIn: padX,
      paddingYIn: padY,
      rows: allRows,
    });
    categorySlides.push(currentSlide);
    currentSlide = null;
    currentHeaderRow = null;
    currentDataRows = [];
    currentTableHeightIn = 0;
  };

  openNewSlide();

  for (const seg of effectiveSegs) {
    if (!seg.segmentId.endsWith(':adjustment-fallback')) {
      includedSegmentIds.push(seg.segmentId);
    }

    const rawTitle = getSegmentTitle(seg);
    const phaseText = getSegmentPhaseText(seg);
    const hoursText = `${formatCentiDays(seg.reconciledCentiDays)}天`;

    // 根据详述版/简报版选择分句与工作行
    let workLines: DisplaySourceLine[];
    if (density === 'briefing') {
      const selected = selectBriefingClauses(seg, flagshipIds);
      if (!seg.segmentId.endsWith(':adjustment-fallback')) {
        selectedClauseIdsBySegment[seg.segmentId] = selected.map((c) => c.clauseId);
      }
      workLines = buildDisplayLinesForBriefing(seg, selected, workMaxWidthPt, bodyFontPt);
    } else {
      if (!seg.segmentId.endsWith(':adjustment-fallback')) {
        selectedClauseIdsBySegment[seg.segmentId] = seg.clauses.map((c) => c.clauseId);
      }
      workLines = buildDisplayLinesForComprehensive(seg, workMaxWidthPt, bodyFontPt);
    }

    const titleFullLines = wrapTextToLines(rawTitle, titleMaxWidthPt, bodyFontPt, true);
    const contTag = '（续）';
    const contTitleFullLines = wrapTextToLines(`${rawTitle}${contTag}`, titleMaxWidthPt, bodyFontPt, true);

    let titleCursor = 0;
    let workCursor = 0;
    let isFirstRowOfSeg = true;
    const totalBodyLen = seg.resolvedBodyText.length;

    while (titleCursor < titleFullLines.length || workCursor < workLines.length) {
      if (!currentSlide) openNewSlide();

      const availHIn = maxTableHeightIn - currentTableHeightIn;
      const availLines = Math.floor((availHIn * PT_PER_IN - rowChromePt) / bodyLineHeightPt);
      const remTitleCount = titleFullLines.length - titleCursor;
      const remWorkCount = workLines.length - workCursor;
      const neededLines = Math.max(1, remTitleCount, remWorkCount);

      // 若整行可放下，直接排入当前页
      if (neededLines <= availLines) {
        const titleSlice = isFirstRowOfSeg
          ? titleFullLines.slice(titleCursor)
          : contTitleFullLines;
        const workSlice = workLines.slice(workCursor);

        const rowSourceRange = computeRangeFromDisplayLines(workSlice);
        const rowClauseIds = Array.from(new Set(workSlice.flatMap((l) => l.clauseIds)));
        const rowFill =
          currentDataRows.length % 2 === 1 ? PPT_BRAND_COLORS.surfaceAlt : PPT_BRAND_COLORS.surface;

        const cells: SlideTableCellSpec[] = [
          makeCell({
            text: titleSlice.join('\n'),
            lines: titleSlice,
            colWidthIn: colWidths[0],
            padXIn: padX,
            borderPt,
            fontPt: bodyFontPt,
            lineHeightFactor: BUSINESS_TABLE_LINE_HEIGHT_FACTOR,
            bold: true,
            colorHex: PPT_BRAND_COLORS.navy,
            fillHex: rowFill,
            align: 'left',
            valign: 'top',
            sourceSegmentId: seg.segmentId,
            isContinuation: !isFirstRowOfSeg,
          }),
          makeCell({
            text: workSlice.map((l) => l.text).join('\n'),
            lines: workSlice.map((l) => l.text),
            colWidthIn: colWidths[1],
            padXIn: padX,
            borderPt,
            fontPt: bodyFontPt,
            lineHeightFactor: BUSINESS_TABLE_LINE_HEIGHT_FACTOR,
            colorHex: PPT_BRAND_COLORS.ink,
            fillHex: rowFill,
            align: 'left',
            valign: 'top',
            sourceSegmentId: seg.segmentId,
            sourceClauseIds: rowClauseIds,
            sourceRange: rowSourceRange ?? undefined,
            isContinuation: !isFirstRowOfSeg,
          }),
          makeCell({
            text: phaseText,
            colWidthIn: colWidths[2],
            padXIn: padX,
            borderPt,
            fontPt: 13,
            lineHeightFactor: BUSINESS_TABLE_LINE_HEIGHT_FACTOR,
            colorHex: PPT_BRAND_COLORS.muted,
            fillHex: rowFill,
            align: 'center',
            valign: 'middle',
            sourceSegmentId: seg.segmentId,
            isContinuation: !isFirstRowOfSeg,
          }),
          makeCell({
            text: isFirstRowOfSeg ? hoursText : '—',
            lines: [isFirstRowOfSeg ? hoursText : '—'],
            colWidthIn: colWidths[3],
            padXIn: padX,
            borderPt,
            fontPt: 13,
            lineHeightFactor: BUSINESS_TABLE_LINE_HEIGHT_FACTOR,
            bold: isFirstRowOfSeg,
            colorHex: isFirstRowOfSeg ? PPT_BRAND_COLORS.navy : PPT_BRAND_COLORS.subtle,
            fillHex: rowFill,
            align: 'center',
            valign: 'middle',
            sourceSegmentId: seg.segmentId,
            isContinuation: !isFirstRowOfSeg,
          }),
        ];

        const rowHIn = computeRowHeightIn(cells, padY, borderPt);
        if (currentTableHeightIn + rowHIn <= maxTableHeightIn + 1e-6) {
          currentDataRows.push({
            rowId: `${currentSlide!.slideId}:row:${seg.segmentId}:${isFirstRowOfSeg ? 'head' : `cont${workCursor}`}`,
            rowHeightIn: rowHIn,
            isContinuation: !isFirstRowOfSeg,
            sourceSegmentId: seg.segmentId,
            cells,
          });
          currentTableHeightIn += rowHIn;
          if (rowSourceRange && totalBodyLen > 0) {
            currentSlide!.contentRanges.push({
              segmentId: seg.segmentId,
              categoryId: cat.categoryId,
              start: rowSourceRange.start,
              end: rowSourceRange.end,
              totalLength: totalBodyLen,
              isContinuation: !isFirstRowOfSeg,
            });
          }
          titleCursor = titleFullLines.length;
          workCursor = workLines.length;
          break;
        }
      }

      // 若当前页已有数据行，先换页到新空页重试，避免不必要拆行
      if (currentDataRows.length > 0) {
        finalizeCurrentSlide();
        openNewSlide();
        continue;
      }

      // 空页仍放不下单项：按可用最大行数拆成带“（续）”的续行
      const fitLines = Math.max(1, availLines);
      let takeWork = Math.min(remWorkCount, fitLines);
      let takeTitle = Math.min(remTitleCount, fitLines);
      if (takeWork === 0 && takeTitle === 0) {
        capacityWarnings.push(`分类“${cat.fullLabel}”条目 ${seg.segmentId} 在最小行高下仍无法继续排布。`);
        break;
      }

      let titleSlice: string[];
      if (isFirstRowOfSeg) {
        if (remTitleCount <= fitLines) {
          titleSlice = titleFullLines.slice(titleCursor);
          titleCursor = titleFullLines.length;
        } else {
          titleSlice = titleFullLines.slice(titleCursor, titleCursor + takeTitle);
          titleCursor += takeTitle;
        }
      } else {
        if (contTitleFullLines.length <= fitLines) {
          titleSlice = contTitleFullLines;
        } else if (remTitleCount > 0) {
          const baseSlice = titleFullLines.slice(titleCursor, titleCursor + takeTitle);
          titleSlice = [...baseSlice];
          const lastLine = titleSlice[titleSlice.length - 1];
          const withTag = `${lastLine}${contTag}`;
          if (measureTextWidthPt(withTag, bodyFontPt, true) <= titleMaxWidthPt) {
            titleSlice[titleSlice.length - 1] = withTag;
            titleCursor += takeTitle;
          } else if (fitLines > 1) {
            // 绝不覆写原文行：保留最多 fitLines - 1 行原标题，将“（续）”独立追加为末行
            const safeTake = Math.min(remTitleCount, fitLines - 1);
            titleSlice = [...titleFullLines.slice(titleCursor, titleCursor + safeTake), contTag];
            titleCursor += safeTake;
          } else {
            // 仅剩 1 行容量且无法同行附加“（续）”：无损保留该行原标题，由行级 isContinuation 标识续行
            titleCursor += takeTitle;
          }
        } else {
          const shortBase = wrapTextToLines(rawTitle, titleMaxWidthPt, bodyFontPt, true)[0] ?? '';
          const combined = `${shortBase}${contTag}`;
          titleSlice = [
            measureTextWidthPt(combined, bodyFontPt, true) <= titleMaxWidthPt ? combined : contTag,
          ];
        }
      }

      const workSlice = workLines.slice(workCursor, workCursor + takeWork);
      workCursor += takeWork;

      const rowSourceRange = computeRangeFromDisplayLines(workSlice);
      const rowClauseIds = Array.from(new Set(workSlice.flatMap((l) => l.clauseIds)));
      const cells: SlideTableCellSpec[] = [
        makeCell({
          text: titleSlice.join('\n'),
          lines: titleSlice,
          colWidthIn: colWidths[0],
          padXIn: padX,
          borderPt,
          fontPt: bodyFontPt,
          lineHeightFactor: BUSINESS_TABLE_LINE_HEIGHT_FACTOR,
          bold: true,
          colorHex: PPT_BRAND_COLORS.navy,
          fillHex: PPT_BRAND_COLORS.surface,
          align: 'left',
          valign: 'top',
          sourceSegmentId: seg.segmentId,
          isContinuation: !isFirstRowOfSeg,
        }),
        makeCell({
          text: workSlice.length > 0 ? workSlice.map((l) => l.text).join('\n') : '',
          lines: workSlice.length > 0 ? workSlice.map((l) => l.text) : [''],
          colWidthIn: colWidths[1],
          padXIn: padX,
          borderPt,
          fontPt: bodyFontPt,
          lineHeightFactor: BUSINESS_TABLE_LINE_HEIGHT_FACTOR,
          colorHex: PPT_BRAND_COLORS.ink,
          fillHex: PPT_BRAND_COLORS.surface,
          align: 'left',
          valign: 'top',
          sourceSegmentId: seg.segmentId,
          sourceClauseIds: rowClauseIds,
          sourceRange: rowSourceRange ?? undefined,
          isContinuation: !isFirstRowOfSeg,
        }),
        makeCell({
          text: phaseText,
          colWidthIn: colWidths[2],
          padXIn: padX,
          borderPt,
          fontPt: 13,
          lineHeightFactor: BUSINESS_TABLE_LINE_HEIGHT_FACTOR,
          colorHex: PPT_BRAND_COLORS.muted,
          fillHex: PPT_BRAND_COLORS.surface,
          align: 'center',
          valign: 'middle',
          sourceSegmentId: seg.segmentId,
          isContinuation: !isFirstRowOfSeg,
        }),
        makeCell({
          text: isFirstRowOfSeg ? hoursText : '—',
          lines: [isFirstRowOfSeg ? hoursText : '—'],
          colWidthIn: colWidths[3],
          padXIn: padX,
          borderPt,
          fontPt: 13,
          lineHeightFactor: BUSINESS_TABLE_LINE_HEIGHT_FACTOR,
          bold: isFirstRowOfSeg,
          colorHex: isFirstRowOfSeg ? PPT_BRAND_COLORS.navy : PPT_BRAND_COLORS.subtle,
          fillHex: PPT_BRAND_COLORS.surface,
          align: 'center',
          valign: 'middle',
          sourceSegmentId: seg.segmentId,
          isContinuation: !isFirstRowOfSeg,
        }),
      ];

      const rowHIn = computeRowHeightIn(cells, padY, borderPt);
      currentDataRows.push({
        rowId: `${currentSlide!.slideId}:row:${seg.segmentId}:${isFirstRowOfSeg ? 'head' : `cont${workCursor}`}`,
        rowHeightIn: rowHIn,
        isContinuation: !isFirstRowOfSeg,
        sourceSegmentId: seg.segmentId,
        cells,
      });
      currentTableHeightIn += rowHIn;

      if (rowSourceRange && totalBodyLen > 0) {
        currentSlide!.contentRanges.push({
          segmentId: seg.segmentId,
          categoryId: cat.categoryId,
          start: rowSourceRange.start,
          end: rowSourceRange.end,
          totalLength: totalBodyLen,
          isContinuation: !isFirstRowOfSeg,
        });
      }

      isFirstRowOfSeg = false;
      // 本页已放满单条长项，立即封口并换页继续
      if (titleCursor < titleFullLines.length || workCursor < workLines.length) {
        finalizeCurrentSlide();
        openNewSlide();
      }
    }
  }

  finalizeCurrentSlide();

  // 回填 continuationTotal
  const totalPages = categorySlides.length;
  for (let i = 0; i < totalPages; i++) {
    if (totalPages > 1) {
      categorySlides[i].continuationTotal = totalPages;
    }
  }

  return categorySlides;
}

function computeRangeFromDisplayLines(
  lines: DisplaySourceLine[],
): { start: number; end: number } | null {
  let start: number | null = null;
  let end: number | null = null;
  for (const l of lines) {
    if (l.sourceStart === null || l.sourceEnd === null) continue;
    if (start === null || l.sourceStart < start) start = l.sourceStart;
    if (end === null || l.sourceEnd > end) end = l.sourceEnd;
  }
  if (start === null || end === null || end <= start) return null;
  return { start, end };
}

function buildSummarySlides(
  doc: FinalizedDocument,
  motto: NextYearMotto,
  capacityWarnings: string[],
): SlideSpec[] {
  const evalText = doc.selfEvaluation.trim() || '全年按计划稳步推进各项工作，保质保量完成阶段目标。';
  const directions = splitGroundableDirections(doc.effortDirections, doc.suggestions);
  const dirText = directions.map((d, i) => `${i + 1}）${d}`).join('\n');

  const slide: SlideSpec = {
    slideId: 'slide-summary-1',
    slideNumber: 0,
    pageType: 'summary',
    sectionCode: '末',
    sectionTitle: '总结评价与来年展望',
    useCoverBackground: false,
    textBlocks: [],
    tables: [],
    lines: [],
    contentRanges: [],
  };
  addTopHeader(slide, '总结评价与来年展望', '末');

  // 24pt 总评区域（容量不足时温和降至 20/18/16pt）
  const evalMaxHIn = 1.95;
  let evalFontPt = 24;
  let evalLines = wrapTextToLines(evalText, CONTENT_WIDTH_IN * PT_PER_IN, evalFontPt, false);
  const evalFits = (fontPt: number, lines: string[]) =>
    (lines.length * fontPt * 1.25) / PT_PER_IN <= evalMaxHIn;
  for (const candidatePt of [22, 20, 18, 16]) {
    if (evalFits(evalFontPt, evalLines)) break;
    evalFontPt = candidatePt;
    evalLines = wrapTextToLines(evalText, CONTENT_WIDTH_IN * PT_PER_IN, evalFontPt, false);
  }
  const evalActualHIn = Math.min(evalMaxHIn, Math.max(0.65, (evalLines.length * evalFontPt * 1.25) / PT_PER_IN));
  const evalOverflow = !evalFits(evalFontPt, evalLines);
  const firstEvalLines = evalOverflow
    ? evalLines.slice(0, Math.max(1, Math.floor((evalMaxHIn * PT_PER_IN) / (evalFontPt * 1.25))))
    : evalLines;

  slide.textBlocks.push(
    makeTextBlock({
      blockId: 'summary:eval',
      role: 'summary_eval',
      text: firstEvalLines.join('\n'),
      lines: firstEvalLines,
      rect: { xIn: MARGIN_X_IN, yIn: 1.08, wIn: CONTENT_WIDTH_IN, hIn: evalActualHIn },
      fontPt: evalFontPt,
      lineHeightFactor: 1.25,
      colorHex: PPT_BRAND_COLORS.ink,
      align: 'left',
      valign: 'top',
    }),
  );

  // 浅灰底框内最多 3 条有依据的收获与努力方向（22–26pt，密集时适度调小）
  const cardYIn = 1.08 + evalActualHIn + 0.22;
  const mottoYIn = 6.08;
  const cardMaxHIn = Math.max(1.2, mottoYIn - 0.24 - cardYIn);
  const cardPadXIn = 0.28;
  const cardPadYIn = 0.16;
  const cardInnerWPt = (CONTENT_WIDTH_IN - 2 * cardPadXIn) * PT_PER_IN;

  let dirFontPt = 22;
  let dirLines = wrapTextToLines(dirText, cardInnerWPt, dirFontPt, false);
  const dirFits = (fontPt: number, lines: string[]) =>
    (lines.length * fontPt * 1.32 + 2 * cardPadYIn * PT_PER_IN) / PT_PER_IN <= cardMaxHIn;
  for (const candidatePt of [20, 18, 16, 14]) {
    if (dirFits(dirFontPt, dirLines)) break;
    dirFontPt = candidatePt;
    dirLines = wrapTextToLines(dirText, cardInnerWPt, dirFontPt, false);
  }
  const dirCap = Math.max(1, Math.floor((cardMaxHIn * PT_PER_IN - 2 * cardPadYIn * PT_PER_IN) / (dirFontPt * 1.32)));
  const firstDirLines = dirLines.slice(0, dirCap);
  const remDirLines = dirLines.slice(dirCap);

  slide.textBlocks.push(
    makeTextBlock({
      blockId: 'summary:directions',
      role: 'summary_direction',
      text: firstDirLines.join('\n'),
      lines: firstDirLines,
      rect: { xIn: MARGIN_X_IN, yIn: cardYIn, wIn: CONTENT_WIDTH_IN, hIn: cardMaxHIn },
      fontPt: dirFontPt,
      lineHeightFactor: 1.32,
      colorHex: PPT_BRAND_COLORS.navy,
      fillHex: PPT_BRAND_COLORS.summaryCardBg,
      borderHex: PPT_BRAND_COLORS.border,
      borderPt: 1,
      padXIn: cardPadXIn,
      align: 'left',
      valign: 'middle',
    }),
  );

  const slides: SlideSpec[] = [slide];

  // 若总评或努力方向超出首页容量，增设续页并将十六字方针置底于最终页
  const extraLines: string[] = [];
  if (evalOverflow) {
    extraLines.push(...evalLines.slice(firstEvalLines.length));
  }
  if (remDirLines.length > 0) {
    extraLines.push(...remDirLines);
  }
  let contIdx = 1;
  let remExtra = extraLines;
  while (remExtra.length > 0) {
    const contSlide: SlideSpec = {
      slideId: `slide-summary-${contIdx + 1}`,
      slideNumber: 0,
      pageType: 'summary',
      sectionCode: '末',
      sectionTitle: '总结评价与来年展望（续）',
      isContinuationPage: true,
      continuationIndex: contIdx,
      useCoverBackground: false,
      textBlocks: [],
      tables: [],
      lines: [],
      contentRanges: [],
    };
    addTopHeader(contSlide, '总结评价与来年展望（续）', '末');
    const bodyHIn = 4.6;
    const cap = Math.max(1, Math.floor((bodyHIn * PT_PER_IN) / (16 * 1.32)));
    const slice = remExtra.slice(0, cap);
    remExtra = remExtra.slice(cap);
    contSlide.textBlocks.push(
      makeTextBlock({
        blockId: `summary:cont${contIdx}`,
        role: 'summary_direction',
        text: slice.join('\n'),
        lines: slice,
        rect: { xIn: MARGIN_X_IN, yIn: 1.15, wIn: CONTENT_WIDTH_IN, hIn: bodyHIn },
        fontPt: 16,
        lineHeightFactor: 1.32,
        colorHex: PPT_BRAND_COLORS.ink,
        fillHex: PPT_BRAND_COLORS.summaryCardBg,
        borderHex: PPT_BRAND_COLORS.border,
        borderPt: 1,
        padXIn: cardPadXIn,
        align: 'left',
        valign: 'top',
      }),
    );
    slides.push(contSlide);
    capacityWarnings.push(`总结页内容超出单页容量，已自动增设续页（第 ${contIdx} 续页）。`);
    contIdx++;
  }

  const lastSlide = slides[slides.length - 1];
  lastSlide.textBlocks.push(
    makeTextBlock({
      blockId: 'summary:motto',
      role: 'motto',
      text: motto,
      lines: wrapTextToLines(motto, CONTENT_WIDTH_IN * PT_PER_IN, 26, true),
      rect: { xIn: MARGIN_X_IN, yIn: mottoYIn, wIn: CONTENT_WIDTH_IN, hIn: 0.62 },
      fontPt: 26,
      lineHeightFactor: 1.2,
      bold: true,
      colorHex: PPT_BRAND_COLORS.focalRed,
      align: 'center',
      valign: 'middle',
    }),
  );

  return slides;
}

interface TocEntry {
  code: string;
  label: string;
  targetSlideNumber: number;
}

function buildTocSlides(entries: TocEntry[]): SlideSpec[] {
  const MAX_ITEMS_PER_TOC = 10;
  const pages: SlideSpec[] = [];
  const totalPages = Math.max(1, Math.ceil(entries.length / MAX_ITEMS_PER_TOC));

  for (let p = 0; p < totalPages; p++) {
    const slice = entries.slice(p * MAX_ITEMS_PER_TOC, (p + 1) * MAX_ITEMS_PER_TOC);
    const slideId = totalPages > 1 ? `slide-toc-${p + 1}` : 'slide-toc';
    const slide: SlideSpec = {
      slideId,
      slideNumber: 2 + p,
      pageType: 'toc',
      sectionTitle: totalPages > 1 && p > 0 ? '目录（续）' : '目录',
      isContinuationPage: p > 0,
      continuationIndex: p > 0 ? p : undefined,
      useCoverBackground: false,
      textBlocks: [],
      tables: [],
      lines: [],
      contentRanges: [],
    };

    slide.textBlocks.push(
      makeTextBlock({
        blockId: `${slideId}:header_title`,
        role: 'header_title',
        text: slide.sectionTitle,
        lines: [slide.sectionTitle],
        rect: { xIn: MARGIN_X_IN, yIn: 0.34, wIn: CONTENT_WIDTH_IN, hIn: 0.58 },
        fontPt: 34,
        lineHeightFactor: 1.15,
        bold: true,
        colorHex: PPT_BRAND_COLORS.navy,
        align: 'left',
        valign: 'middle',
      }),
    );
    slide.lines.push({
      lineId: `${slideId}:accent_line`,
      rect: { xIn: MARGIN_X_IN, yIn: 1.02, wIn: CONTENT_WIDTH_IN, hIn: 0.03 },
      colorHex: PPT_BRAND_COLORS.skyLine,
    });

    const startYIn = 1.28;
    const itemHIn = 0.42;
    const itemGapIn = 0.1;

    for (let i = 0; i < slice.length; i++) {
      const entry = slice[i];
      const y = startYIn + i * (itemHIn + itemGapIn);
      // 深蓝编号块
      slide.textBlocks.push(
        makeTextBlock({
          blockId: `${slideId}:code:${i}`,
          role: 'badge',
          text: entry.code,
          lines: [entry.code],
          rect: { xIn: 0.92, yIn: y, wIn: 0.92, hIn: itemHIn },
          fontPt: 16,
          lineHeightFactor: 1.15,
          bold: true,
          colorHex: PPT_BRAND_COLORS.surface,
          fillHex: PPT_BRAND_COLORS.navy,
          align: 'center',
          valign: 'middle',
        }),
      );
      // 天蓝横条白字目录项（含准确页码引用 P{n}）
      const itemLabel = `${entry.label}　P${entry.targetSlideNumber}`;
      slide.textBlocks.push(
        makeTextBlock({
          blockId: `${slideId}:item:${i}`,
          role: 'toc_item',
          text: itemLabel,
          lines: [itemLabel],
          rect: { xIn: 1.96, yIn: y, wIn: 10.42, hIn: itemHIn },
          fontPt: 16,
          lineHeightFactor: 1.15,
          bold: true,
          colorHex: PPT_BRAND_COLORS.surface,
          fillHex: PPT_BRAND_COLORS.skyLine,
          padXIn: 0.2,
          align: 'left',
          valign: 'middle',
        }),
      );
    }

    pages.push(slide);
  }

  return pages;
}

// ============================================================================
// 主入口：从 FinalizedDocument 编译同源 SlideDeckCompiled
// ============================================================================

export function buildSlideDeckFromDocument(
  finalized: FinalizedDocument,
  options?: {
    pptDensity?: PptDensityOption;
    nextYearMotto?: NextYearMotto;
    optionsRevision?: number;
  },
): SlideDeckCompiled {
  const density: PptDensityOption = options?.pptDensity ?? 'comprehensive';
  const nextYearMotto: NextYearMotto =
    options?.nextYearMotto ?? (finalized.nextYearMotto || DEFAULT_NEXT_YEAR_MOTTO);
  const optionsRevision = options?.optionsRevision ?? 0;

  const capacityWarnings: string[] = [];
  const includedCategoryIds: ITEICategoryId[] = [];
  const skippedZeroCategoryIds: ITEICategoryId[] = [];
  const includedSegmentIds: string[] = [];
  const selectedClauseIdsBySegment: Record<string, string[]> = {};
  const flagshipIds = new Set<string>(finalized.flagshipProjectIds ?? []);

  const coverSlide = buildCoverSlide(finalized);
  const overviewSlides = buildOverviewSlides(finalized, capacityWarnings);

  const businessSlidesByCategory: Array<{
    categoryId: ITEICategoryId;
    label: string;
    sectionCode: string;
    slides: SlideSpec[];
  }> = [];

  for (const cat of finalized.orderedCategoryBlocks) {
    if (!isCategoryActive(cat)) {
      skippedZeroCategoryIds.push(cat.categoryId);
      continue;
    }
    includedCategoryIds.push(cat.categoryId);
    const sectionCode = String(includedCategoryIds.length).padStart(2, '0');
    const slides = buildBusinessSlidesForCategory({
      cat,
      sectionCode,
      density,
      flagshipIds,
      selectedClauseIdsBySegment,
      includedSegmentIds,
      capacityWarnings,
    });
    businessSlidesByCategory.push({
      categoryId: cat.categoryId,
      label: cat.fullLabel,
      sectionCode,
      slides,
    });
  }

  const summarySlides = buildSummarySlides(finalized, nextYearMotto, capacityWarnings);

  // 先确定目录页数，再回填全部页码与目录跳转引用
  const totalTocEntries = 1 + businessSlidesByCategory.length + 1;
  const tocPageCount = Math.max(1, Math.ceil(totalTocEntries / 10));

  let cursor = 1 + tocPageCount + 1; // cover (1) + toc (tocPageCount)
  const overviewStartPage = cursor;
  cursor += overviewSlides.length;

  const tocEntries: TocEntry[] = [
    { code: '一', label: '年度工作总览', targetSlideNumber: overviewStartPage },
  ];

  const allBusinessSlides: SlideSpec[] = [];
  for (const group of businessSlidesByCategory) {
    const startPage = cursor;
    tocEntries.push({
      code: group.sectionCode,
      label: group.label,
      targetSlideNumber: startPage,
    });
    allBusinessSlides.push(...group.slides);
    cursor += group.slides.length;
  }

  const summaryStartPage = cursor;
  tocEntries.push({
    code: '末',
    label: '总结评价与来年展望',
    targetSlideNumber: summaryStartPage,
  });

  const tocSlides = buildTocSlides(tocEntries);
  const allSlides: SlideSpec[] = [
    coverSlide,
    ...tocSlides,
    ...overviewSlides,
    ...allBusinessSlides,
    ...summarySlides,
  ];

  const totalSlides = allSlides.length;
  const footerText = `${finalized.coverYear}年度工作总结 · ${finalized.employeeName} · ${INSTITUTE_FULL_NAME}`;

  for (let i = 0; i < allSlides.length; i++) {
    const slide = allSlides[i];
    slide.slideNumber = i + 1;
    appendFooterAndPageNumber(slide, footerText, slide.pageType === 'cover');
  }

  const summaryNote =
    density === 'briefing'
      ? `简报版：按定稿顺序选取完整分句要点，完整保留手改段落、标志性成果与核定数字（共涵盖 ${includedCategoryIds.length} 类、${includedSegmentIds.length} 项记录）。`
      : `详述版：按定稿顺序完整纳入全部非空业务正文，不按固定字数截尾（共涵盖 ${includedCategoryIds.length} 类、${includedSegmentIds.length} 项记录）。`;

  return {
    documentRevision: finalized.documentRevision,
    optionsRevision,
    density,
    nextYearMotto,
    widthEmu: SLIDE_WIDTH_EMU,
    heightEmu: SLIDE_HEIGHT_EMU,
    widthPt: SLIDE_WIDTH_PT,
    heightPt: SLIDE_HEIGHT_PT,
    widthIn: SLIDE_WIDTH_IN,
    heightIn: SLIDE_HEIGHT_IN,
    totalSlides,
    slides: allSlides,
    scope: {
      density,
      nextYearMotto,
      includedCategoryIds,
      skippedZeroCategoryIds,
      includedSegmentIds,
      selectedClauseIdsBySegment,
      summaryNote,
    },
    capacityWarnings,
  };
}
