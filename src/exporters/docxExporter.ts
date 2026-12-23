import JSZip from 'jszip';
import {
  ITEI_CATEGORIES,
  resolveActiveSegmentText,
  type AttachmentImage,
  type CanonicalAnnualLedger,
  type CentiDays,
  type FinalizedCategoryBlock,
  type FinalizedDocument,
  type FinalizedSegmentSnapshot,
  type ITEICategoryId,
  type RevisionSegment,
} from '../core/contract';
import { formatCentiDays, resolveCentiDaysFromNumberOrCenti, toCentiDays } from '../core/workdays';

export interface DocxExportOptions {
  trackChangesMode?: boolean;
  authorName?: string;
  exportedAtIso?: string;
}

export interface FinalizedDocxExportOptions {
  exportedAtIso?: string;
}

/**
 * 《仪综所年度考核表》32×10 精确列宽网格（单位：dxa / twips，总和严格 = 8666 dxa）
 */
const TABLE_GRID_COLS: readonly number[] = [
  824, 534, 1114, 1236, 775, 357, 1366, 231, 997, 1232,
] as const;

const ATTACHMENT_TARGET_WIDTH_EMU = 5_365_750; // 14.90 cm，与所内标准年度考核表母版宽度对齐
const ATTACHMENT_DEFAULT_HEIGHT_EMU = 3_018_234; // 默认 16:9 高度回退
const ATTACHMENT_MAX_HEIGHT_EMU = 7_500_000; // 单页最大安全高度上限

/**
 * 清洗 XML 1.0 非法控制字符（保留 \t \n \r）并严格转义 5 个 XML 实体
 */
function escapeXml(raw: string | null | undefined): string {
  if (!raw) return '';
  // eslint-disable-next-line no-control-regex
  const stripped = raw.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '');
  return stripped
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function normalizeIsoTimestamp(iso?: string): string {
  const candidate = iso?.trim();
  if (candidate && /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|[+-]\d{2}:\d{2})$/.test(candidate)) {
    return candidate;
  }
  return new Date().toISOString().replace(/\.\d{3}Z$/, 'Z');
}

function formatDays(days: number, centiDays?: number): string {
  if (typeof centiDays === 'number' && Number.isSafeInteger(centiDays) && centiDays >= 0) {
    return formatCentiDays(centiDays);
  }
  if (!Number.isFinite(days) || days <= 0) return '0';
  return formatCentiDays(toCentiDays(days));
}

function splitNonEmptyLines(text: string | undefined | null): string[] {
  if (!text) return [];
  return text
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter((line) => line.length > 0);
}

function sumGridCols(startCol: number, span: number): number {
  let sum = 0;
  for (let i = startCol; i < startCol + span; i++) {
    sum += TABLE_GRID_COLS[i] ?? 0;
  }
  return sum;
}

/**
 * 纯 TypeScript 零依赖提取 PNG (IHDR) / JPEG (SOFn) 像素宽高，用于按比例计算 EMU 高度
 */
function parseImageDimensions(
  data: Uint8Array,
  mimeType: 'image/png' | 'image/jpeg'
): { width: number; height: number } | null {
  if (!data || data.byteLength < 24) return null;

  // PNG: 89 50 4E 47 0D 0A 1A 0A + length(4) + 'IHDR'(4) + width(4) + height(4)
  if (
    mimeType === 'image/png' ||
    (data[0] === 0x89 && data[1] === 0x50 && data[2] === 0x4e && data[3] === 0x47)
  ) {
    const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
    const width = view.getUint32(16, false);
    const height = view.getUint32(20, false);
    if (width > 0 && height > 0) {
      return { width, height };
    }
    return null;
  }

  // JPEG: scan markers FF C0..CF (excluding C4, C8, CC)
  if (data[0] === 0xff && data[1] === 0xd8) {
    let offset = 2;
    while (offset + 9 < data.byteLength) {
      if (data[offset] !== 0xff) {
        offset++;
        continue;
      }
      while (offset < data.byteLength && data[offset] === 0xff) {
        offset++;
      }
      if (offset >= data.byteLength) break;
      const marker = data[offset];
      offset++;

      // Standalone markers without length
      if (marker === 0xd8 || marker === 0xd9 || (marker >= 0xd0 && marker <= 0xd7) || marker === 0x01) {
        continue;
      }
      if (offset + 2 > data.byteLength) break;
      const segLen = (data[offset] << 8) | data[offset + 1];
      if (segLen < 2 || offset + segLen > data.byteLength) break;

      const isSof =
        marker >= 0xc0 &&
        marker <= 0xcf &&
        marker !== 0xc4 &&
        marker !== 0xc8 &&
        marker !== 0xcc;
      if (isSof && segLen >= 7) {
        const height = (data[offset + 3] << 8) | data[offset + 4];
        const width = (data[offset + 5] << 8) | data[offset + 6];
        if (width > 0 && height > 0) {
          return { width, height };
        }
      }
      offset += segLen;
    }
  }

  return null;
}

function computeAttachmentHeightEmu(att: AttachmentImage): number {
  const dims = parseImageDimensions(att.data, att.mimeType);
  if (!dims || dims.width <= 0 || dims.height <= 0) {
    return ATTACHMENT_DEFAULT_HEIGHT_EMU;
  }
  const proportional = Math.max(1, Math.round((ATTACHMENT_TARGET_WIDTH_EMU * dims.height) / dims.width));
  return Math.min(ATTACHMENT_MAX_HEIGHT_EMU, proportional);
}

/**
 * 公文字体与字号属性（支持四槽纯仿宋或西文/复杂脚本 Times New Roman 槽位，以及独立 sz / szCs）
 */
function buildRunProperties(opts?: {
  szHalfPt?: number;
  szCsHalfPt?: number;
  bold?: boolean;
  rStyle?: string;
  csFont?: '仿宋' | 'Times New Roman';
}): string {
  const sz = opts?.szHalfPt ?? 28;
  const szCs = opts?.szCsHalfPt ?? sz;
  const csFont = opts?.csFont ?? 'Times New Roman';
  const styleXml = opts?.rStyle ? `<w:rStyle w:val="${escapeXml(opts.rStyle)}"/>` : '';
  const boldXml = opts?.bold ? '<w:b/><w:bCs/>' : '';
  return (
    `<w:rPr>` +
    styleXml +
    `<w:rFonts w:hint="eastAsia" w:ascii="仿宋" w:hAnsi="仿宋" w:eastAsia="仿宋" w:cs="${csFont}"/>` +
    boldXml +
    `<w:kern w:val="0"/>` +
    `<w:color w:val="000000"/>` +
    `<w:sz w:val="${sz}"/>` +
    `<w:szCs w:val="${szCs}"/>` +
    `</w:rPr>`
  );
}

function buildTextRun(
  text: string,
  opts?: {
    szHalfPt?: number;
    szCsHalfPt?: number;
    bold?: boolean;
    csFont?: '仿宋' | 'Times New Roman';
  },
): string {
  const rPr = buildRunProperties(opts);
  if (!text.includes('\n')) {
    return `<w:r>${rPr}<w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r>`;
  }
  const lines = text.split('\n');
  const inner = lines
    .map(
      (line, idx) =>
        `${idx > 0 ? '<w:br/>' : ''}<w:t xml:space="preserve">${escapeXml(line)}</w:t>`,
    )
    .join('');
  return `<w:r>${rPr}${inner}</w:r>`;
}

/**
 * 解析文本中可选的 `**加粗片段**` 并拆分为标准 `<w:r>` 序列
 */
function buildRunsParsingMarkdownBold(
  text: string,
  defaultBold = false,
  runOpts?: {
    szHalfPt?: number;
    szCsHalfPt?: number;
    csFont?: '仿宋' | 'Times New Roman';
  },
): string {
  const szHalfPt = runOpts?.szHalfPt ?? 28;
  const szCsHalfPt = runOpts?.szCsHalfPt ?? szHalfPt;
  const csFont = runOpts?.csFont ?? 'Times New Roman';
  if (!text.includes('**')) {
    return buildTextRun(text, { szHalfPt, szCsHalfPt, bold: defaultBold, csFont });
  }
  const parts = text.split(/(\*\*[^*]+\*\*)/g).filter((p) => p.length > 0);
  return parts
    .map((part) => {
      if (part.startsWith('**') && part.endsWith('**') && part.length > 4) {
        return buildTextRun(part.slice(2, -2), { szHalfPt, szCsHalfPt, bold: true, csFont });
      }
      return buildTextRun(part, { szHalfPt, szCsHalfPt, bold: defaultBold, csFont });
    })
    .join('');
}

interface TableParaOptions {
  align?: 'left' | 'center' | 'right' | 'both';
  indentFirstLineDxa?: number;
  indentFirstLineChars?: number;
  indentLeftDxa?: number;
  exactLineHeightDxa?: number;
  bold?: boolean;
  /** 是否贴合 312 dxa 文档行网格（标题与表单结构行开启，紧凑正文段关闭） */
  snapToGrid?: boolean;
  widowControl?: boolean;
  szHalfPt?: number;
  szCsHalfPt?: number;
  csFont?: '仿宋' | 'Times New Roman';
}

function buildTableParagraphFromRuns(runsXml: string, opts?: TableParaOptions): string {
  const widowXml = opts?.widowControl === false ? '' : '<w:widowControl/>';
  const snapXml = opts?.snapToGrid ? '' : '<w:snapToGrid w:val="0"/>';
  const spacingXml = opts?.exactLineHeightDxa
    ? `<w:spacing w:line="${opts.exactLineHeightDxa}" w:lineRule="exact"/>`
    : '';

  let indXml = '';
  if (opts?.indentFirstLineDxa !== undefined) {
    const charsAttr =
      opts.indentFirstLineChars !== undefined ? ` w:firstLineChars="${opts.indentFirstLineChars}"` : '';
    indXml = `<w:ind${charsAttr} w:firstLine="${opts.indentFirstLineDxa}"/>`;
  } else if (opts?.indentLeftDxa !== undefined) {
    indXml = `<w:ind w:left="${opts.indentLeftDxa}"/>`;
  }

  const jcXml = opts?.align ? `<w:jc w:val="${opts.align}"/>` : '';
  const szHalfPt = opts?.szHalfPt ?? 28;
  const szCsHalfPt = opts?.szCsHalfPt ?? (opts?.snapToGrid ? szHalfPt : 24);
  const csFont = opts?.csFont ?? 'Times New Roman';
  const pRPr = buildRunProperties({
    szHalfPt,
    szCsHalfPt,
    bold: opts?.bold,
    csFont,
  });

  return (
    `<w:p>` +
    `<w:pPr>${widowXml}${snapXml}${spacingXml}${indXml}${jcXml}${pRPr}</w:pPr>` +
    runsXml +
    `</w:p>`
  );
}

function buildTableTextParagraph(text: string, opts?: TableParaOptions): string {
  if (text.length === 0) {
    return buildTableParagraphFromRuns('', opts);
  }
  const szHalfPt = opts?.szHalfPt ?? 28;
  const szCsHalfPt = opts?.szCsHalfPt ?? (opts?.snapToGrid ? szHalfPt : 24);
  const csFont = opts?.csFont ?? 'Times New Roman';
  return buildTableParagraphFromRuns(
    buildRunsParsingMarkdownBold(text, Boolean(opts?.bold), {
      szHalfPt,
      szCsHalfPt,
      csFont,
    }),
    opts,
  );
}

function buildIndentedBodyParagraphs(rawText: string | undefined | null): string[] {
  return splitNonEmptyLines(rawText).map((line) =>
    buildTableTextParagraph(line, {
      indentFirstLineChars: 200,
      indentFirstLineDxa: 560,
    })
  );
}

function ensurePrefixedFlagshipText(text: string, prefixLabel: '（1）支撑类：' | '（2）技术类：'): string {
  const trimmed = (text ?? '').trim();
  // T10/T12-Word: 标志性成果留空时不输出悬空前缀
  if (!trimmed) return '';
  const normalizedCheck = trimmed.replace(/^\((\d)\)/, '（$1）');
  if (normalizedCheck.startsWith(prefixLabel.slice(0, 5))) {
    return trimmed;
  }
  return `${prefixLabel}${trimmed}`;
}

/**
 * 构建封面 27 个自然段（无硬分页符，保留文档网格行距以自然撑满第 1 页，与所内考核表母版一致）
 */
function buildCoverParagraphsXml(params: {
  year: number;
  employeeName: string;
  department: string;
  jobTitle: string;
}): string {
  const paras: string[] = [];

  // P[00]: 顶部空段 (20pt / sz=40, center，四槽纯仿宋)
  paras.push(
    `<w:p><w:pPr><w:jc w:val="center"/>${buildRunProperties({ szHalfPt: 40, csFont: '仿宋' })}</w:pPr></w:p>`
  );

  // P[01]: 仪综所{YEAR}年度 (居中，仿宋 20pt / w:sz="40")
  paras.push(
    `<w:p><w:pPr><w:jc w:val="center"/>${buildRunProperties({ szHalfPt: 40, csFont: '仿宋' })}</w:pPr>` +
      buildTextRun(`仪综所${params.year}年度`, { szHalfPt: 40, csFont: '仿宋' }) +
      `</w:p>`
  );

  // P[02]: 考核表 (居中，仿宋 28pt / w:sz="56")
  paras.push(
    `<w:p><w:pPr><w:jc w:val="center"/>${buildRunProperties({ szHalfPt: 56, csFont: '仿宋' })}</w:pPr>` +
      buildTextRun('考核表', { szHalfPt: 56, csFont: '仿宋' }) +
      `</w:p>`
  );

  // P[03]..P[11]: 9 个 16pt (w:sz="32") 居中空段
  for (let i = 0; i < 9; i++) {
    paras.push(
      `<w:p><w:pPr><w:jc w:val="center"/>${buildRunProperties({ szHalfPt: 32, csFont: '仿宋' })}</w:pPr>` +
        buildTextRun(' ', { szHalfPt: 32, csFont: '仿宋' }) +
        `</w:p>`
    );
  }

  // P[12]..P[14]: 姓    名： / 部    门： / 技术职务： (仿宋 16pt / w:sz="32", firstLine="1920")
  const coverFields: Array<[string, string]> = [
    ['姓    名：', params.employeeName],
    ['部    门：', params.department],
    ['技术职务：', params.jobTitle],
  ];
  for (const [label, value] of coverFields) {
    paras.push(
      `<w:p><w:pPr><w:ind w:firstLineChars="600" w:firstLine="1920"/>${buildRunProperties({ szHalfPt: 32, csFont: '仿宋' })}</w:pPr>` +
        buildTextRun(label, { szHalfPt: 32, csFont: '仿宋' }) +
        buildTextRun(value, { szHalfPt: 32, csFont: '仿宋' }) +
        `</w:p>`
    );
  }

  // P[15]..P[26]: 12 个固定行距 320 dxa 空段，将主考核表自然推至第 2 页起始处
  for (let i = 0; i < 12; i++) {
    const isLast = i === 11;
    const firstLine = isLast ? 1260 : 1920;
    const sz = isLast ? 21 : 32;
    const trailingRun = isLast ? buildTextRun(' ', { szHalfPt: 21, csFont: '仿宋' }) : '';
    paras.push(
      `<w:p><w:pPr><w:spacing w:line="320" w:lineRule="exact"/><w:ind w:firstLineChars="600" w:firstLine="${firstLine}"/>${buildRunProperties({ szHalfPt: sz, csFont: '仿宋' })}</w:pPr>${trailingRun}</w:p>`
    );
  }

  return paras.join('');
}

interface AttachmentMediaEntry {
  relId: string;
  mediaFilename: string;
  mimeType: 'image/png' | 'image/jpeg';
  data: Uint8Array;
  cx: number;
  cy: number;
  originalFilename: string;
  caption?: string;
}

function buildAttachmentParagraphsXml(entries: AttachmentMediaEntry[]): string[] {
  const out: string[] = [];
  entries.forEach((entry, idx) => {
    const docPrId = idx + 1;
    const safeName = escapeXml(entry.originalFilename || `Picture ${docPrId}`);
    const drawingRun =
      `<w:r>` +
      buildRunProperties({ szHalfPt: 28 }) +
      `<w:drawing>` +
      `<wp:inline distT="0" distB="0" distL="0" distR="0">` +
      `<wp:extent cx="${entry.cx}" cy="${entry.cy}"/>` +
      `<wp:effectExtent l="0" t="0" r="0" b="0"/>` +
      `<wp:docPr id="${docPrId}" name="${safeName}"/>` +
      `<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
      `<a:graphic>` +
      `<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
      `<pic:pic>` +
      `<pic:nvPicPr>` +
      `<pic:cNvPr id="${docPrId}" name="${safeName}"/>` +
      `<pic:cNvPicPr><a:picLocks noChangeAspect="1" noChangeArrowheads="1"/></pic:cNvPicPr>` +
      `</pic:nvPicPr>` +
      `<pic:blipFill>` +
      `<a:blip r:embed="${entry.relId}"/>` +
      `<a:stretch><a:fillRect/></a:stretch>` +
      `</pic:blipFill>` +
      `<pic:spPr bwMode="auto">` +
      `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${entry.cx}" cy="${entry.cy}"/></a:xfrm>` +
      `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
      `<a:noFill/>` +
      `<a:ln><a:noFill/></a:ln>` +
      `</pic:spPr>` +
      `</pic:pic>` +
      `</a:graphicData>` +
      `</a:graphic>` +
      `</wp:inline>` +
      `</w:drawing>` +
      `</w:r>`;

    out.push(buildTableParagraphFromRuns(drawingRun, { align: 'center' }));
    if (entry.caption && entry.caption.trim().length > 0) {
      out.push(buildTableTextParagraph(entry.caption.trim(), { align: 'center' }));
    }
  });
  return out;
}

interface CommentEntry {
  id: number;
  lines: string[];
}

function buildCommentLinesForSegment(seg: RevisionSegment): string[] {
  const lines: string[] = [];
  if (seg.provenance && seg.provenance.length > 0) {
    const chain = seg.provenance.map((p) => `[${p.month}月 ${p.cellRef}]`).join(' → ');
    lines.push(`【月报出处】${chain}`);
  }
  if (seg.phaseBadge && seg.phaseBadge.trim().length > 0) {
    lines.push(`【阶段演进】${seg.phaseBadge.trim()}`);
  }
  if (seg.aliasesMerged && seg.aliasesMerged.length > 0) {
    lines.push(`【归并曾用名】${seg.aliasesMerged.join(' / ')}`);
  }
  if (seg.rationale && seg.rationale.trim().length > 0) {
    lines.push(`【归并说明】${seg.rationale.trim()}`);
  }
  if (seg.provenance && seg.provenance.length > 0) {
    for (const p of seg.provenance) {
      lines.push(`· [${p.month}月 ${p.cellRef}] ${p.quote}`);
    }
  }
  if (lines.length === 0) {
    lines.push(`【年度归并条目】${seg.segmentId}`);
  }
  return lines;
}

function renderFinalizedSegmentParagraph(seg: FinalizedSegmentSnapshot): string | null {
  const rawBody = seg.resolvedBodyText ?? '';
  if (rawBody.trim().length === 0) {
    // 主动清空 "" 时绝不回退任何历史或自动文本，也不遗留悬空前缀
    return null;
  }

  const indexLabel = seg.listIndexLabel ?? '';
  const rawPrefix = (seg.titlePrefix ?? '').trim();
  const isWrappedBold = /^\*\*(.+)\*\*$/s.test(rawPrefix);
  const prefixText = isWrappedBold ? rawPrefix.slice(2, -2).trim() : rawPrefix;
  const prefixBold =
    isWrappedBold || prefixText.startsWith('[') || prefixText.startsWith('【');

  let bodyText = rawBody.trim();
  if (indexLabel.length > 0 && bodyText.startsWith(indexLabel)) {
    bodyText = bodyText.slice(indexLabel.length).trim();
  }
  if (rawPrefix.length > 0 && bodyText.startsWith(rawPrefix)) {
    bodyText = bodyText.slice(rawPrefix.length).trim();
  } else if (prefixText.length > 0 && bodyText.startsWith(prefixText)) {
    bodyText = bodyText.slice(prefixText.length).trim();
  }

  const indexRun = indexLabel
    ? buildTextRun(indexLabel, { szHalfPt: 28, szCsHalfPt: 24, bold: false })
    : '';
  const prefixRun = prefixText
    ? buildTextRun(prefixText, { szHalfPt: 28, szCsHalfPt: 24, bold: prefixBold })
    : '';
  const bodyRuns = bodyText
    ? buildRunsParsingMarkdownBold(bodyText, false, { szHalfPt: 28, szCsHalfPt: 24 })
    : '';

  return buildTableParagraphFromRuns(indexRun + prefixRun + bodyRuns, {
    indentFirstLineChars: 200,
    indentFirstLineDxa: 560,
  });
}

function normalizeSegmentPrefixAndBody(seg: RevisionSegment): {
  indexLabel: string;
  prefixText: string;
  prefixBold: boolean;
  bodyText: string;
} {
  const indexLabel = seg.listIndexLabel ?? '';
  const rawPrefix = (seg.titlePrefix ?? '').trim();
  const isWrappedBold = /^\*\*(.+)\*\*$/s.test(rawPrefix);
  const prefixText = isWrappedBold ? rawPrefix.slice(2, -2).trim() : rawPrefix;
  const prefixBold =
    isWrappedBold || prefixText.startsWith('[') || prefixText.startsWith('【');

  let bodyText = resolveActiveSegmentText(seg);
  if (indexLabel.length > 0 && bodyText.startsWith(indexLabel)) {
    bodyText = bodyText.slice(indexLabel.length).trim();
  }
  if (rawPrefix.length > 0 && bodyText.startsWith(rawPrefix)) {
    bodyText = bodyText.slice(rawPrefix.length).trim();
  } else if (prefixText.length > 0 && bodyText.startsWith(prefixText)) {
    bodyText = bodyText.slice(prefixText.length).trim();
  }

  return { indexLabel, prefixText, prefixBold, bodyText };
}

function renderRevisionSegmentParagraph(params: {
  seg: RevisionSegment;
  trackChangesMode: boolean;
  authorName: string;
  exportedAtIso: string;
  allocateId: () => number;
  commentsOut: CommentEntry[];
}): string {
  const { seg, trackChangesMode, authorName, exportedAtIso, allocateId, commentsOut } = params;
  const { indexLabel, prefixText, prefixBold, bodyText } = normalizeSegmentPrefixAndBody(seg);

  if (!trackChangesMode) {
    const indexRun = indexLabel
      ? buildTextRun(indexLabel, { szHalfPt: 28, szCsHalfPt: 24, bold: false })
      : '';
    const prefixRun = prefixText
      ? buildTextRun(prefixText, { szHalfPt: 28, szCsHalfPt: 24, bold: prefixBold })
      : '';
    const bodyRuns = bodyText
      ? buildRunsParsingMarkdownBold(bodyText, false, { szHalfPt: 28, szCsHalfPt: 24 })
      : '';
    return buildTableParagraphFromRuns(indexRun + prefixRun + bodyRuns, {
      indentFirstLineChars: 200,
      indentFirstLineDxa: 560,
    });
  }

  // Track-changes mode:
  // 1. Allocate unique integer comment w:id and anchor via commentRangeStart / commentRangeEnd / commentReference
  const commentId = allocateId();
  commentsOut.push({
    id: commentId,
    lines: buildCommentLinesForSegment(seg),
  });

  const authorAttr = escapeXml(authorName);
  const dateAttr = escapeXml(exportedAtIso);

  const chunks: string[] = [];
  chunks.push(`<w:commentRangeStart w:id="${commentId}"/>`);

  if (indexLabel.length > 0) {
    chunks.push(buildTextRun(indexLabel, { szHalfPt: 28, bold: false }));
  }

  if (prefixText.length > 0) {
    chunks.push(buildTextRun(prefixText, { szHalfPt: 28, bold: prefixBold }));
  }

  const deletedEarly = (seg.deletedEarlyText ?? '').trim();
  if (deletedEarly.length > 0 && seg.mode !== 'reverted' && deletedEarly !== bodyText) {
    const delId = allocateId();
    // E-11 红线：<w:del> 内严格只放 <w:delText xml:space="preserve">，绝不放 <w:t>，且不硬编码红色/删除线
    chunks.push(
      `<w:del w:id="${delId}" w:author="${authorAttr}" w:date="${dateAttr}">` +
        `<w:r>${buildRunProperties({ szHalfPt: 28, bold: false })}` +
        `<w:delText xml:space="preserve">${escapeXml(deletedEarly)}</w:delText>` +
        `</w:r>` +
        `</w:del>`
    );
  }

  if (bodyText.length > 0) {
    const insId = allocateId();
    chunks.push(
      `<w:ins w:id="${insId}" w:author="${authorAttr}" w:date="${dateAttr}">` +
        buildRunsParsingMarkdownBold(bodyText, false) +
        `</w:ins>`
    );
  }

  chunks.push(`<w:commentRangeEnd w:id="${commentId}"/>`);
  chunks.push(
    `<w:r>${buildRunProperties({ szHalfPt: 28, rStyle: 'CommentReference' })}` +
      `<w:commentReference w:id="${commentId}"/>` +
      `</w:r>`
  );

  return buildTableParagraphFromRuns(chunks.join(''), {
    indentFirstLineChars: 200,
    indentFirstLineDxa: 560,
  });
}

interface CellSpec {
  span: number;
  vMerge?: 'restart' | 'continue';
  vAlign?: 'top' | 'center' | 'bottom';
  paragraphsXml: string[];
}

function buildTableRowXml(trHeightDxa: number, cells: CellSpec[]): string {
  let colCursor = 0;
  const cellsXml = cells
    .map((cell) => {
      const widthDxa = sumGridCols(colCursor, cell.span);
      colCursor += cell.span;

      const gridSpanXml = cell.span > 1 ? `<w:gridSpan w:val="${cell.span}"/>` : '';
      let vMergeXml = '';
      if (cell.vMerge === 'restart') {
        vMergeXml = '<w:vMerge w:val="restart"/>';
      } else if (cell.vMerge === 'continue') {
        vMergeXml = '<w:vMerge/>';
      }
      const vAlignXml = cell.vAlign ? `<w:vAlign w:val="${cell.vAlign}"/>` : '';
      const bodyParas =
        cell.paragraphsXml.length > 0 ? cell.paragraphsXml.join('') : buildTableTextParagraph('');

      return (
        `<w:tc>` +
        `<w:tcPr>` +
        `<w:tcW w:w="${widthDxa}" w:type="dxa"/>` +
        gridSpanXml +
        vMergeXml +
        vAlignXml +
        `</w:tcPr>` +
        bodyParas +
        `</w:tc>`
      );
    })
    .join('');

  return `<w:tr><w:trPr><w:trHeight w:val="${trHeightDxa}"/></w:trPr>${cellsXml}</w:tr>`;
}

interface DocxAssessmentRenderInput {
  year: number;
  goalsOverview: string;
  categoryGoals: Partial<Record<ITEICategoryId, string>>;
  reportOverviewIntro: string;
  reportOverviewPillars: string;
  flagshipSupportAchievements: string;
  flagshipTechAchievements: string;
  reportExecutionParagraphs: string[];
  selfEvaluation: string;
  effortDirections: string;
  suggestions: string;
}

/**
 * 构建完整 32 行 × 10 列《仪综所年度考核表》主表格（TR 00 .. TR 31）
 */
function buildAssessmentTableXml(input: DocxAssessmentRenderInput): string {
  const { year } = input;
  const rows: string[] = [];

  // TR 00: 一、本人述职（开启文档网格对齐）
  rows.push(
    buildTableRowXml(600, [
      {
        span: 10,
        vAlign: 'bottom',
        paragraphsXml: [
          buildTableTextParagraph('一、本人述职', {
            align: 'left',
            exactLineHeightDxa: 320,
            snapToGrid: true,
            widowControl: false,
            csFont: '仿宋',
          }),
        ],
      },
    ])
  );

  // TR 01: （一）{YEAR}年初确立的工作目标（开启文档网格对齐）
  rows.push(
    buildTableRowXml(600, [
      {
        span: 10,
        vAlign: 'bottom',
        paragraphsXml: [
          buildTableTextParagraph(`（一）${year}年初确立的工作目标`, {
            align: 'left',
            snapToGrid: true,
            csFont: '仿宋',
          }),
        ],
      },
    ])
  );

  // TR 02: 年初工作目标主内容区（vMerge="restart"，覆盖 TR 02..TR 06）
  const goalsParas: string[] = [];
  goalsParas.push(buildTableTextParagraph('1.全所和部门重点工作目标', { align: 'left', bold: true }));
  goalsParas.push(...buildIndentedBodyParagraphs(input.goalsOverview));
  goalsParas.push(buildTableTextParagraph('2.部门各项工作目标', { align: 'left', bold: true }));

  for (const cat of ITEI_CATEGORIES) {
    if (!cat.includedInAnnualGoals) continue; // 年初工作目标仅列 (1)~(7)，不含 (8)其他
    goalsParas.push(buildTableTextParagraph(cat.fullLabel, { align: 'left', bold: true }));
    const catGoal = input.categoryGoals?.[cat.id];
    if (catGoal && catGoal.trim().length > 0) {
      goalsParas.push(...buildIndentedBodyParagraphs(catGoal));
    }
  }

  rows.push(
    buildTableRowXml(600, [
      {
        span: 10,
        vMerge: 'restart',
        paragraphsXml: goalsParas,
      },
    ])
  );

  // TR 03 .. TR 06: 4 个纵向合并延续行
  for (let r = 3; r <= 6; r++) {
    rows.push(
      buildTableRowXml(600, [
        {
          span: 10,
          vMerge: 'continue',
          paragraphsXml: [buildTableTextParagraph('', { snapToGrid: true, csFont: '仿宋' })],
        },
      ])
    );
  }

  // TR 07: （二）述职报告（开启文档网格对齐）
  rows.push(
    buildTableRowXml(600, [
      {
        span: 10,
        vAlign: 'bottom',
        paragraphsXml: [
          buildTableTextParagraph('（二）述职报告', {
            align: 'left',
            snapToGrid: true,
            csFont: '仿宋',
          }),
        ],
      },
    ])
  );

  // TR 08: 述职报告主内容区（小标题开启文档网格对齐获 31.2pt 呼吸行高，正文关闭网格吸附）
  const reportParas: string[] = [];
  reportParas.push(
    buildTableTextParagraph('1.总体概述', {
      bold: true,
      snapToGrid: true,
      widowControl: false,
      szCsHalfPt: 28,
    })
  );
  reportParas.push(...buildIndentedBodyParagraphs(input.reportOverviewIntro));
  reportParas.push(...buildIndentedBodyParagraphs(input.reportOverviewPillars));

  reportParas.push(
    buildTableTextParagraph('2.标志性工作成果说明', {
      bold: true,
      snapToGrid: true,
      widowControl: false,
      szCsHalfPt: 28,
    })
  );
  reportParas.push(
    ...buildIndentedBodyParagraphs(
      ensurePrefixedFlagshipText(input.flagshipSupportAchievements, '（1）支撑类：')
    )
  );
  reportParas.push(
    ...buildIndentedBodyParagraphs(
      ensurePrefixedFlagshipText(input.flagshipTechAchievements, '（2）技术类：')
    )
  );

  reportParas.push(
    buildTableTextParagraph('3.工作执行情况', {
      bold: true,
      snapToGrid: true,
      widowControl: false,
      szCsHalfPt: 28,
    })
  );
  reportParas.push(...input.reportExecutionParagraphs);

  rows.push(
    buildTableRowXml(600, [
      {
        span: 10,
        vMerge: 'restart',
        paragraphsXml: reportParas,
      },
    ])
  );

  // TR 09 .. TR 14: 6 个 trHeight=600 纵向合并延续行
  for (let r = 9; r <= 14; r++) {
    rows.push(
      buildTableRowXml(600, [
        {
          span: 10,
          vMerge: 'continue',
          paragraphsXml: [buildTableTextParagraph('', { snapToGrid: true, csFont: '仿宋' })],
        },
      ])
    );
  }

  // TR 15: 纵向合并末尾延续行 (trHeight=1170)
  rows.push(
    buildTableRowXml(1170, [
      {
        span: 10,
        vMerge: 'continue',
        paragraphsXml: [buildTableTextParagraph('', { snapToGrid: true, csFont: '仿宋' })],
      },
    ])
  );

  // TR 16: （三）自我评价及努力方向
  rows.push(
    buildTableRowXml(781, [
      {
        span: 10,
        vAlign: 'center',
        paragraphsXml: [
          buildTableTextParagraph('（三）自我评价及努力方向', {
            snapToGrid: true,
            widowControl: false,
            csFont: '仿宋',
          }),
        ],
      },
    ])
  );

  // TR 17: 1.自我评价 + 2.努力方向
  const selfEvalParas: string[] = [
    buildTableTextParagraph('1.自我评价', { indentLeftDxa: 540 }),
    ...buildIndentedBodyParagraphs(input.selfEvaluation),
    buildTableTextParagraph('2.努力方向', { indentLeftDxa: 540 }),
    ...buildIndentedBodyParagraphs(input.effortDirections),
  ];
  rows.push(
    buildTableRowXml(1170, [
      {
        span: 10,
        vAlign: 'center',
        paragraphsXml: selfEvalParas,
      },
    ])
  );

  // TR 18: （四）对本部门及全所工作的意见建议
  const suggestionParas: string[] = [
    buildTableTextParagraph('（四）对本部门及全所工作的意见建议', {
      snapToGrid: true,
      widowControl: false,
      csFont: '仿宋',
    }),
    ...buildIndentedBodyParagraphs(input.suggestions),
  ];
  rows.push(
    buildTableRowXml(818, [
      {
        span: 10,
        vAlign: 'center',
        paragraphsXml: suggestionParas,
      },
    ])
  );

  // TR 19: 本人签字栏（对齐 2025 参考母版：五号 10.5pt w:sz="21"，49 空格精准右偏，开启文档网格）
  const signParaOpts: TableParaOptions = {
    snapToGrid: true,
    widowControl: false,
    szHalfPt: 21,
    szCsHalfPt: 22,
    csFont: '仿宋',
  };
  rows.push(
    buildTableRowXml(1170, [
      {
        span: 10,
        vAlign: 'center',
        paragraphsXml: [
          buildTableTextParagraph('', signParaOpts),
          buildTableTextParagraph('                                                 本人签字：', signParaOpts),
          buildTableTextParagraph('                                               年   月   日', signParaOpts),
        ],
      },
    ])
  );

  // TR 20: 二、考核结果
  rows.push(
    buildTableRowXml(772, [
      {
        span: 10,
        vAlign: 'center',
        paragraphsXml: [
          buildTableTextParagraph('二、考核结果', {
            align: 'left',
            bold: true,
            snapToGrid: true,
            csFont: '仿宋',
          }),
        ],
      },
    ])
  );

  // TR 21: （一）年度考核评价得分
  rows.push(
    buildTableRowXml(837, [
      {
        span: 10,
        vAlign: 'center',
        paragraphsXml: [
          buildTableTextParagraph('（一）年度考核评价得分', {
            align: 'left',
            bold: true,
            snapToGrid: true,
            csFont: '仿宋',
          }),
        ],
      },
    ])
  );

  // TR 22: 评价权重表头（对齐 2025 参考母版：仿宋五号 10.5pt w:sz="21" 加粗居中）
  const scoreHeadOpts: TableParaOptions = {
    align: 'center',
    bold: true,
    snapToGrid: true,
    widowControl: false,
    szHalfPt: 21,
    szCsHalfPt: 22,
    csFont: '仿宋',
  };
  const scoreBlankOpts: TableParaOptions = {
    align: 'center',
    snapToGrid: true,
    widowControl: false,
    szHalfPt: 21,
    szCsHalfPt: 22,
    csFont: '仿宋',
  };
  rows.push(
    buildTableRowXml(1170, [
      {
        span: 3,
        vAlign: 'center',
        paragraphsXml: [
          buildTableTextParagraph('本部门职工对干部评价', scoreHeadOpts),
          buildTableTextParagraph('（占比30%）', scoreHeadOpts),
        ],
      },
      {
        span: 3,
        vAlign: 'center',
        paragraphsXml: [
          buildTableTextParagraph('干部年度自评、互评及所领导评价', scoreHeadOpts),
          buildTableTextParagraph('（占比40%）', scoreHeadOpts),
        ],
      },
      {
        span: 3,
        vAlign: 'center',
        paragraphsXml: [
          buildTableTextParagraph('当年中层干部月考核', scoreHeadOpts),
          buildTableTextParagraph('（占比30%）', scoreHeadOpts),
        ],
      },
      {
        span: 1,
        vMerge: 'restart',
        vAlign: 'center',
        paragraphsXml: [
          buildTableTextParagraph('加权汇', scoreHeadOpts),
          buildTableTextParagraph('总得分', scoreHeadOpts),
        ],
      },
    ])
  );

  // TR 23: 评价人数 / 得分 二级表头（仿宋五号 10.5pt w:sz="21" 加粗居中）
  rows.push(
    buildTableRowXml(707, [
      {
        span: 2,
        vAlign: 'center',
        paragraphsXml: [buildTableTextParagraph('评价人数', scoreHeadOpts)],
      },
      {
        span: 1,
        vAlign: 'center',
        paragraphsXml: [buildTableTextParagraph('得分', scoreHeadOpts)],
      },
      {
        span: 1,
        vAlign: 'center',
        paragraphsXml: [buildTableTextParagraph('评价人数', scoreHeadOpts)],
      },
      {
        span: 2,
        vAlign: 'center',
        paragraphsXml: [buildTableTextParagraph('得分', scoreHeadOpts)],
      },
      {
        span: 1,
        vAlign: 'center',
        paragraphsXml: [buildTableTextParagraph('评价月数', scoreHeadOpts)],
      },
      {
        span: 2,
        vAlign: 'center',
        paragraphsXml: [buildTableTextParagraph('得分', scoreHeadOpts)],
      },
      {
        span: 1,
        vMerge: 'continue',
        vAlign: 'center',
        paragraphsXml: [buildTableTextParagraph('', scoreBlankOpts)],
      },
    ])
  );

  // TR 24: 评分填写空白行（仿宋五号 10.5pt w:sz="21"）
  rows.push(
    buildTableRowXml(615, [
      { span: 2, vAlign: 'center', paragraphsXml: [buildTableTextParagraph('', scoreBlankOpts)] },
      { span: 1, vAlign: 'center', paragraphsXml: [buildTableTextParagraph('', scoreBlankOpts)] },
      { span: 1, vAlign: 'center', paragraphsXml: [buildTableTextParagraph('', scoreBlankOpts)] },
      { span: 2, vAlign: 'center', paragraphsXml: [buildTableTextParagraph('', scoreBlankOpts)] },
      { span: 1, vAlign: 'center', paragraphsXml: [buildTableTextParagraph('', scoreBlankOpts)] },
      { span: 2, vAlign: 'center', paragraphsXml: [buildTableTextParagraph('', scoreBlankOpts)] },
      { span: 1, vAlign: 'center', paragraphsXml: [buildTableTextParagraph('', scoreBlankOpts)] },
    ])
  );

  // TR 25: （二）考核领导小组建议考核档次
  rows.push(
    buildTableRowXml(744, [
      {
        span: 10,
        vAlign: 'center',
        paragraphsXml: [
          buildTableTextParagraph('（二）考核领导小组建议考核档次', {
            align: 'left',
            bold: true,
            snapToGrid: true,
            csFont: '仿宋',
          }),
        ],
      },
    ])
  );

  // TR 26: 优秀 | 合格 | 基本合格 | 不合格（仿宋四号 14pt w:sz="28" 居中）
  const gradeParaOpts: TableParaOptions = {
    align: 'center',
    snapToGrid: true,
    csFont: '仿宋',
  };
  const gradeCells = (): CellSpec[] => [
    { span: 3, vAlign: 'center', paragraphsXml: [buildTableTextParagraph('优秀', gradeParaOpts)] },
    { span: 2, vAlign: 'center', paragraphsXml: [buildTableTextParagraph('合格', gradeParaOpts)] },
    { span: 3, vAlign: 'center', paragraphsXml: [buildTableTextParagraph('基本合格', gradeParaOpts)] },
    { span: 2, vAlign: 'center', paragraphsXml: [buildTableTextParagraph('不合格', gradeParaOpts)] },
  ];
  rows.push(buildTableRowXml(763, gradeCells()));

  // TR 27: 考核领导小组签字日期栏（空行 11pt w:sz="22"，日期小四 12pt w:sz="24" 防止右端换行）
  const groupBlankOpts: TableParaOptions = {
    align: 'left',
    exactLineHeightDxa: 500,
    snapToGrid: true,
    szHalfPt: 22,
    szCsHalfPt: 22,
    csFont: '仿宋',
  };
  rows.push(
    buildTableRowXml(1170, [
      {
        span: 10,
        vAlign: 'center',
        paragraphsXml: [
          buildTableTextParagraph('', groupBlankOpts),
          buildTableTextParagraph('', groupBlankOpts),
          buildTableTextParagraph('       ', groupBlankOpts),
          buildTableTextParagraph(
            '                                                            ',
            groupBlankOpts
          ),
          buildTableTextParagraph(' 年   月   日', {
            align: 'left',
            exactLineHeightDxa: 500,
            indentFirstLineChars: 2700,
            indentFirstLineDxa: 6480,
            snapToGrid: true,
            szHalfPt: 24,
            szCsHalfPt: 24,
            csFont: '仿宋',
          }),
        ],
      },
    ])
  );

  // TR 28: （三）批准年度考核档次
  rows.push(
    buildTableRowXml(800, [
      {
        span: 10,
        vAlign: 'center',
        paragraphsXml: [
          buildTableTextParagraph('（三）批准年度考核档次', {
            align: 'left',
            bold: true,
            snapToGrid: true,
            csFont: '仿宋',
          }),
        ],
      },
    ])
  );

  // TR 29: 优秀 | 合格 | 基本合格 | 不合格（3 + 2 + 3 + 2 = 10）
  rows.push(buildTableRowXml(688, gradeCells()));

  // TR 30: 单位公章与日期栏（对齐 2025 参考母版：仿宋 11pt w:sz="22"）
  const sealParaOpts: TableParaOptions = {
    align: 'left',
    exactLineHeightDxa: 500,
    indentFirstLineChars: 2450,
    indentFirstLineDxa: 5390,
    snapToGrid: true,
    szHalfPt: 22,
    szCsHalfPt: 22,
    csFont: '仿宋',
  };
  rows.push(
    buildTableRowXml(1170, [
      {
        span: 10,
        vAlign: 'center',
        paragraphsXml: [
          buildTableTextParagraph('', sealParaOpts),
          buildTableTextParagraph('', sealParaOpts),
          buildTableTextParagraph('      ', sealParaOpts),
          buildTableTextParagraph('    单位公章', sealParaOpts),
          buildTableTextParagraph('   年     月      日', sealParaOpts),
        ],
      },
    ])
  );

  // TR 31: 备注（对齐 2025 参考母版：仿宋 11pt w:sz="22"）
  const remarkParaOpts: TableParaOptions = {
    align: 'left',
    exactLineHeightDxa: 500,
    snapToGrid: true,
    szHalfPt: 22,
    szCsHalfPt: 22,
    csFont: '仿宋',
  };
  rows.push(
    buildTableRowXml(921, [
      {
        span: 1,
        vAlign: 'center',
        paragraphsXml: [buildTableTextParagraph('备注', remarkParaOpts)],
      },
      {
        span: 9,
        vAlign: 'center',
        paragraphsXml: [
          buildTableTextParagraph('', remarkParaOpts),
          buildTableTextParagraph('', remarkParaOpts),
        ],
      },
    ])
  );

  const tblPrXml =
    `<w:tblPr>` +
    `<w:tblW w:w="8666" w:type="dxa"/>` +
    `<w:tblBorders>` +
    `<w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/>` +
    `<w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/>` +
    `<w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/>` +
    `<w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/>` +
    `<w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/>` +
    `<w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/>` +
    `</w:tblBorders>` +
    `<w:tblLayout w:type="fixed"/>` +
    `<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>` +
    `</w:tblPr>`;

  const tblGridXml =
    `<w:tblGrid>` +
    TABLE_GRID_COLS.map((w) => `<w:gridCol w:w="${w}"/>`).join('') +
    `</w:tblGrid>`;

  return `<w:tbl>${tblPrXml}${tblGridXml}${rows.join('')}</w:tbl>`;
}

function buildDocumentXml(coverXml: string, tableXml: string): string {
  // 页面版心：A4 纵向 11906 x 16838 dxa，上下边距 1440 dxa (2.54cm)，左右边距 1800 dxa (3.18cm)
  const sectPrXml =
    `<w:sectPr>` +
    `<w:pgSz w:w="11906" w:h="16838"/>` +
    `<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="851" w:footer="992" w:gutter="0"/>` +
    `<w:cols w:space="425"/>` +
    `<w:docGrid w:type="lines" w:linePitch="312"/>` +
    `</w:sectPr>`;

  const trailingParaXml = `<w:p><w:pPr><w:snapToGrid w:val="0"/>${buildRunProperties({ szHalfPt: 28 })}</w:pPr></w:p>`;

  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:document ` +
    `xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ` +
    `xmlns:o="urn:schemas-microsoft-com:office:office" ` +
    `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ` +
    `xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" ` +
    `xmlns:v="urn:schemas-microsoft-com:vml" ` +
    `xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ` +
    `xmlns:w10="urn:schemas-microsoft-com:office:word" ` +
    `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ` +
    `xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" ` +
    `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ` +
    `xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" ` +
    `mc:Ignorable="w14">` +
    `<w:body>${coverXml}${tableXml}${trailingParaXml}${sectPrXml}</w:body>` +
    `</w:document>`
  );
}

function buildStylesXml(): string {
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:styles xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ` +
    `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ` +
    `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ` +
    `xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" mc:Ignorable="w14">` +
    `<w:docDefaults>` +
    `<w:rPrDefault>` +
    `<w:rPr>` +
    `<w:rFonts w:hint="eastAsia" w:ascii="仿宋" w:hAnsi="仿宋" w:eastAsia="仿宋" w:cs="Times New Roman"/>` +
    `<w:color w:val="000000"/>` +
    `<w:sz w:val="21"/>` +
    `<w:szCs w:val="22"/>` +
    `<w:lang w:val="en-US" w:eastAsia="zh-CN" w:bidi="ar-SA"/>` +
    `</w:rPr>` +
    `</w:rPrDefault>` +
    `<w:pPrDefault/>` +
    `</w:docDefaults>` +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal">` +
    `<w:name w:val="Normal"/>` +
    `<w:qFormat/>` +
    `<w:pPr><w:widowControl w:val="0"/><w:jc w:val="both"/></w:pPr>` +
    `<w:rPr>` +
    `<w:rFonts w:hint="eastAsia" w:ascii="仿宋" w:hAnsi="仿宋" w:eastAsia="仿宋" w:cs="Times New Roman"/>` +
    `<w:kern w:val="2"/>` +
    `<w:color w:val="000000"/>` +
    `<w:sz w:val="21"/>` +
    `<w:szCs w:val="22"/>` +
    `</w:rPr>` +
    `</w:style>` +
    `<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont">` +
    `<w:name w:val="Default Paragraph Font"/>` +
    `<w:uiPriority w:val="1"/>` +
    `<w:semiHidden/>` +
    `<w:unhideWhenUsed/>` +
    `</w:style>` +
    `<w:style w:type="table" w:default="1" w:styleId="TableNormal">` +
    `<w:name w:val="Normal Table"/>` +
    `<w:uiPriority w:val="99"/>` +
    `<w:semiHidden/>` +
    `<w:unhideWhenUsed/>` +
    `<w:tblPr>` +
    `<w:tblInd w:w="0" w:type="dxa"/>` +
    `<w:tblCellMar>` +
    `<w:top w:w="0" w:type="dxa"/>` +
    `<w:left w:w="108" w:type="dxa"/>` +
    `<w:bottom w:w="0" w:type="dxa"/>` +
    `<w:right w:w="108" w:type="dxa"/>` +
    `</w:tblCellMar>` +
    `</w:tblPr>` +
    `</w:style>` +
    `<w:style w:type="paragraph" w:styleId="CommentText">` +
    `<w:name w:val="annotation text"/>` +
    `<w:basedOn w:val="Normal"/>` +
    `<w:uiPriority w:val="99"/>` +
    `<w:semiHidden/>` +
    `<w:unhideWhenUsed/>` +
    `<w:pPr><w:jc w:val="left"/><w:snapToGrid w:val="0"/></w:pPr>` +
    `<w:rPr><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr>` +
    `</w:style>` +
    `<w:style w:type="character" w:styleId="CommentReference">` +
    `<w:name w:val="annotation reference"/>` +
    `<w:basedOn w:val="DefaultParagraphFont"/>` +
    `<w:uiPriority w:val="99"/>` +
    `<w:semiHidden/>` +
    `<w:unhideWhenUsed/>` +
    `<w:rPr><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>` +
    `</w:style>` +
    `</w:styles>`
  );
}

function buildSettingsXml(trackChangesMode: boolean): string {
  const trackXml = trackChangesMode
    ? `<w:trackRevisions/>` +
      `<mc:AlternateContent>` +
      `<mc:Choice Requires="iteiCompat"><w:trackChanges/></mc:Choice>` +
      `<mc:Fallback/>` +
      `</mc:AlternateContent>`
    : '';

  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:settings ` +
    `xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ` +
    `xmlns:o="urn:schemas-microsoft-com:office:office" ` +
    `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ` +
    `xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" ` +
    `xmlns:v="urn:schemas-microsoft-com:vml" ` +
    `xmlns:w10="urn:schemas-microsoft-com:office:word" ` +
    `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ` +
    `xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" ` +
    `xmlns:iteiCompat="urn:itei:ooxml:compat" ` +
    `mc:Ignorable="w14">` +
    `<w:zoom w:percent="100"/>` +
    `<w:bordersDoNotSurroundHeader/>` +
    `<w:bordersDoNotSurroundFooter/>` +
    trackXml +
    `<w:defaultTabStop w:val="420"/>` +
    `<w:drawingGridVerticalSpacing w:val="156"/>` +
    `<w:displayHorizontalDrawingGridEvery w:val="0"/>` +
    `<w:displayVerticalDrawingGridEvery w:val="2"/>` +
    `<w:characterSpacingControl w:val="compressPunctuation"/>` +
    `<w:compat>` +
    `<w:spaceForUL/>` +
    `<w:balanceSingleByteDoubleByteWidth/>` +
    `<w:doNotLeaveBackslashAlone/>` +
    `<w:ulTrailSpace/>` +
    `<w:doNotExpandShiftReturn/>` +
    `<w:adjustLineHeightInTable/>` +
    `<w:useFELayout/>` +
    `<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="14"/>` +
    `<w:compatSetting w:name="overrideTableStyleFontSizeAndJustification" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>` +
    `<w:compatSetting w:name="enableOpenTypeFeatures" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>` +
    `<w:compatSetting w:name="doNotFlipMirrorIndents" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>` +
    `<w:compatSetting w:name="useWord2013TrackBottomHyphenation" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>` +
    `</w:compat>` +
    `<w:themeFontLang w:val="en-US" w:eastAsia="zh-CN"/>` +
    `</w:settings>`
  );
}

function buildFontTableXml(): string {
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:fonts xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ` +
    `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
    `<w:font w:name="仿宋">` +
    `<w:panose1 w:val="02010609060101010101"/>` +
    `<w:charset w:val="86"/>` +
    `<w:family w:val="modern"/>` +
    `<w:pitch w:val="fixed"/>` +
    `</w:font>` +
    `<w:font w:name="Times New Roman">` +
    `<w:panose1 w:val="02020603050405020304"/>` +
    `<w:charset w:val="00"/>` +
    `<w:family w:val="roman"/>` +
    `<w:pitch w:val="variable"/>` +
    `</w:font>` +
    `<w:font w:name="宋体">` +
    `<w:altName w:val="SimSun"/>` +
    `<w:charset w:val="86"/>` +
    `<w:family w:val="auto"/>` +
    `<w:pitch w:val="variable"/>` +
    `</w:font>` +
    `</w:fonts>`
  );
}

function buildWebSettingsXml(): string {
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:webSettings xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ` +
    `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
    `<w:allowPNG/>` +
    `</w:webSettings>`
  );
}

function buildCommentsXml(params: {
  comments: CommentEntry[];
  authorName: string;
  exportedAtIso: string;
}): string {
  const authorAttr = escapeXml(params.authorName);
  const dateAttr = escapeXml(params.exportedAtIso);

  const itemsXml = params.comments
    .map((comment) => {
      const parasXml = comment.lines
        .map((line, lineIdx) => {
          const refRun =
            lineIdx === 0
              ? `<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:annotationRef/></w:r>`
              : '';
          return (
            `<w:p>` +
            `<w:pPr><w:pStyle w:val="CommentText"/><w:snapToGrid w:val="0"/></w:pPr>` +
            refRun +
            `<w:r>` +
            `<w:rPr>` +
            `<w:rFonts w:hint="eastAsia" w:ascii="仿宋" w:hAnsi="仿宋" w:eastAsia="仿宋" w:cs="Times New Roman"/>` +
            `<w:color w:val="000000"/>` +
            `<w:sz w:val="21"/>` +
            `<w:szCs w:val="21"/>` +
            `</w:rPr>` +
            `<w:t xml:space="preserve">${escapeXml(line)}</w:t>` +
            `</w:r>` +
            `</w:p>`
          );
        })
        .join('');

      return (
        `<w:comment w:id="${comment.id}" w:author="${authorAttr}" w:date="${dateAttr}" w:initials="ITEI">` +
        parasXml +
        `</w:comment>`
      );
    })
    .join('');

  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:comments xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ` +
    `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ` +
    `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ` +
    `xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" mc:Ignorable="w14">` +
    itemsXml +
    `</w:comments>`
  );
}

function buildContentTypesXml(params: {
  trackChangesMode: boolean;
  hasPng: boolean;
  hasJpeg: boolean;
}): string {
  const defaults: string[] = [
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`,
    `<Default Extension="xml" ContentType="application/xml"/>`,
  ];
  if (params.hasPng) {
    defaults.push(`<Default Extension="png" ContentType="image/png"/>`);
  }
  if (params.hasJpeg) {
    defaults.push(`<Default Extension="jpg" ContentType="image/jpeg"/>`);
    defaults.push(`<Default Extension="jpeg" ContentType="image/jpeg"/>`);
  }

  const overrides: string[] = [
    `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>`,
    `<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>`,
    `<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>`,
    `<Override PartName="/word/webSettings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.webSettings+xml"/>`,
    `<Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>`,
    `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>`,
    `<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>`,
  ];

  if (params.trackChangesMode) {
    overrides.push(
      `<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>`
    );
  }

  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    defaults.join('') +
    overrides.join('') +
    `</Types>`
  );
}

function buildRootRelsXml(): string {
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
    `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>` +
    `<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>` +
    `</Relationships>`
  );
}

function buildDocumentRelsXml(params: {
  trackChangesMode: boolean;
  attachments: AttachmentMediaEntry[];
}): string {
  const rels: string[] = [
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`,
    `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>`,
    `<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/webSettings" Target="webSettings.xml"/>`,
    `<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>`,
  ];

  if (params.trackChangesMode) {
    rels.push(
      `<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>`
    );
  }

  for (const att of params.attachments) {
    rels.push(
      `<Relationship Id="${att.relId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${att.mediaFilename}"/>`
    );
  }

  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    rels.join('') +
    `</Relationships>`
  );
}

function buildCorePropsXml(params: {
  title: string;
  authorName: string;
  exportedAtIso: string;
}): string {
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<cp:coreProperties ` +
    `xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ` +
    `xmlns:dc="http://purl.org/dc/elements/1.1/" ` +
    `xmlns:dcterms="http://purl.org/dc/terms/" ` +
    `xmlns:dcmitype="http://purl.org/dc/dcmitype/" ` +
    `xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">` +
    `<dc:title>${escapeXml(params.title)}</dc:title>` +
    `<dc:creator>${escapeXml(params.authorName)}</dc:creator>` +
    `<cp:lastModifiedBy>${escapeXml(params.authorName)}</cp:lastModifiedBy>` +
    `<cp:revision>1</cp:revision>` +
    `<dcterms:created xsi:type="dcterms:W3CDTF">${escapeXml(params.exportedAtIso)}</dcterms:created>` +
    `<dcterms:modified xsi:type="dcterms:W3CDTF">${escapeXml(params.exportedAtIso)}</dcterms:modified>` +
    `</cp:coreProperties>`
  );
}

function buildAppPropsXml(): string {
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" ` +
    `xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">` +
    `<Template>Normal.dotm</Template>` +
    `<Application>ITEIAnnual OOXML Compiler</Application>` +
    `<DocSecurity>0</DocSecurity>` +
    `<ScaleCrop>false</ScaleCrop>` +
    `<Company>机械工业仪器仪表综合技术经济研究所</Company>` +
    `<LinksUpToDate>false</LinksUpToDate>` +
    `<SharedDoc>false</SharedDoc>` +
    `<HyperlinksChanged>false</HyperlinksChanged>` +
    `<AppVersion>16.0000</AppVersion>` +
    `</Properties>`
  );
}

function buildLedgerExecutionParagraphs(params: {
  ledger: CanonicalAnnualLedger;
  trackChangesMode: boolean;
  authorName: string;
  exportedAtIso: string;
  attachments: AttachmentMediaEntry[];
  allocateId: () => number;
  commentsOut: CommentEntry[];
}): string[] {
  const { ledger, trackChangesMode, authorName, exportedAtIso, attachments, allocateId, commentsOut } = params;
  const doc = ledger.document;
  const reportParas: string[] = [];
  let attachmentsEmbedded = false;
  const cat6Days = Number(ledger.categories[6]?.reconciledDays ?? 0);

  for (const cat of ITEI_CATEGORIES) {
    const catId: ITEICategoryId = cat.id;
    const catDays = Number(ledger.categories[catId]?.reconciledDays ?? 0);
    const catCenti = ledger.categories[catId]?.reconciledCentiDays;
    const segments = doc.categorySegments?.[catId] ?? [];
    const positiveHours = (catCenti !== undefined ? catCenti : catDays) > 0;

    // T12-Word/T14: 0 天类别不输出“（0天）”，标题开启文档网格对齐（31.2pt 呼吸行距）
    reportParas.push(
      buildTableTextParagraph(
        positiveHours ? `${cat.fullLabel}（${formatDays(catDays, catCenti)}天）` : cat.fullLabel,
        { bold: true, snapToGrid: true, widowControl: false, szCsHalfPt: 28 },
      ),
    );

    if (!positiveHours && segments.length === 0) {
      continue;
    }

    const intro = doc.categoryExecutionIntro?.[catId];
    if (intro && intro.trim().length > 0) {
      reportParas.push(...buildIndentedBodyParagraphs(intro));
    }

    for (const seg of segments) {
      reportParas.push(
        renderRevisionSegmentParagraph({
          seg,
          trackChangesMode,
          authorName,
          exportedAtIso,
          allocateId,
          commentsOut,
        })
      );
    }

    // 对齐所内考核表母版：软件截图附件优先紧随（6）实验室和平台运维之后嵌入
    if (catId === 6 && attachments.length > 0 && cat6Days > 0) {
      reportParas.push(...buildAttachmentParagraphsXml(attachments));
      attachmentsEmbedded = true;
    }
  }

  if (!attachmentsEmbedded && attachments.length > 0) {
    reportParas.push(...buildAttachmentParagraphsXml(attachments));
  }

  return reportParas;
}

function buildFinalizedExecutionParagraphs(finalized: FinalizedDocument): string[] {
  const orderedBlocks: ReadonlyArray<FinalizedCategoryBlock> =
    finalized.orderedCategoryBlocks && finalized.orderedCategoryBlocks.length > 0
      ? finalized.orderedCategoryBlocks
      : ITEI_CATEGORIES.map((def) => finalized.categories[def.id]).filter(
          (b): b is FinalizedCategoryBlock => Boolean(b),
        );

  const reportParas: string[] = [];

  for (const block of orderedBlocks) {
    const centi: CentiDays =
      resolveCentiDaysFromNumberOrCenti(block.reconciledCentiDays, 0) ?? 0;

    // T12-Word/T14: 0 天类别不输出“（0天）”，标题开启文档网格对齐（31.2pt 呼吸行距）
    reportParas.push(
      buildTableTextParagraph(
        centi > 0 ? `${block.fullLabel}（${formatCentiDays(centi)}天）` : block.fullLabel,
        { bold: true, snapToGrid: true, widowControl: false, szCsHalfPt: 28 },
      ),
    );

    if (centi <= 0 && block.segments.length === 0) {
      continue;
    }

    const intro =
      block.introText !== undefined
        ? block.introText
        : finalized.categoryExecutionIntro?.[block.categoryId];
    if (intro && intro.trim().length > 0) {
      reportParas.push(...buildIndentedBodyParagraphs(intro));
    }

    for (const seg of block.segments) {
      const rendered = renderFinalizedSegmentParagraph(seg);
      if (rendered !== null) {
        reportParas.push(rendered);
      }
    }
  }

  return reportParas;
}

async function generateDocxZip(params: {
  year: number;
  employeeName: string;
  department: string;
  jobTitle: string;
  authorName: string;
  exportedAtIso: string;
  trackChangesMode: boolean;
  attachments: AttachmentMediaEntry[];
  commentsOut: CommentEntry[];
  assessmentInput: DocxAssessmentRenderInput;
}): Promise<Uint8Array> {
  const {
    year,
    employeeName,
    department,
    jobTitle,
    authorName,
    exportedAtIso,
    trackChangesMode,
    attachments,
    commentsOut,
    assessmentInput,
  } = params;

  const coverXml = buildCoverParagraphsXml({
    year,
    employeeName,
    department,
    jobTitle,
  });

  const tableXml = buildAssessmentTableXml(assessmentInput);
  const documentXml = buildDocumentXml(coverXml, tableXml);
  const stylesXml = buildStylesXml();
  const settingsXml = buildSettingsXml(trackChangesMode);
  const fontTableXml = buildFontTableXml();
  const webSettingsXml = buildWebSettingsXml();

  const hasPng = attachments.some((a) => a.mimeType === 'image/png');
  const hasJpeg = attachments.some((a) => a.mimeType === 'image/jpeg');

  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    buildContentTypesXml({ trackChangesMode, hasPng, hasJpeg })
  );
  zip.file('_rels/.rels', buildRootRelsXml());
  zip.file('word/document.xml', documentXml);
  zip.file('word/styles.xml', stylesXml);
  zip.file('word/settings.xml', settingsXml);
  zip.file('word/fontTable.xml', fontTableXml);
  zip.file('word/webSettings.xml', webSettingsXml);
  zip.file(
    'word/_rels/document.xml.rels',
    buildDocumentRelsXml({ trackChangesMode, attachments })
  );
  zip.file(
    'docProps/core.xml',
    buildCorePropsXml({
      title: `仪综所${year}年度考核表 - ${employeeName}`,
      authorName,
      exportedAtIso,
    })
  );
  zip.file('docProps/app.xml', buildAppPropsXml());

  if (trackChangesMode) {
    zip.file(
      'word/comments.xml',
      buildCommentsXml({
        comments: commentsOut,
        authorName,
        exportedAtIso,
      })
    );
  }

  for (const att of attachments) {
    zip.file(`word/media/${att.mediaFilename}`, att.data, { binary: true });
  }

  return zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
}

/**
 * 正式清稿导出：严格消费只读 FinalizedDocument 快照，输出纯正式清稿《仪综所XXXX年度考核表》(.docx)
 * - 严禁生成 word/comments.xml、<w:del>、<w:ins>、<w:trackChanges/>、<w:commentRangeStart> 或附件图片
 * - 严格保留主动清空 "" 覆盖（绝不回退自动稿或 finalMilestoneSummary）
 * - 100% 纯 TypeScript + JSZip 浏览器/Node 同构实现（零平台专属依赖）
 */
export async function exportFinalizedDocx(
  finalized: FinalizedDocument,
  options?: FinalizedDocxExportOptions
): Promise<Uint8Array> {
  const year = finalized.coverYear;
  const employeeName = finalized.employeeName ?? '';
  const department = finalized.department ?? '';
  const jobTitle = finalized.jobTitle ?? '';
  const authorName = '';
  const exportedAtIso = normalizeIsoTimestamp(options?.exportedAtIso);

  const reportExecutionParagraphs = buildFinalizedExecutionParagraphs(finalized);

  return generateDocxZip({
    year,
    employeeName,
    department,
    jobTitle,
    authorName,
    exportedAtIso,
    trackChangesMode: false,
    attachments: [],
    commentsOut: [],
    assessmentInput: {
      year,
      goalsOverview: finalized.goalsOverview,
      categoryGoals: finalized.categoryGoals,
      reportOverviewIntro: finalized.reportOverviewIntro,
      reportOverviewPillars: finalized.reportOverviewPillars,
      flagshipSupportAchievements: finalized.flagshipSupportAchievements,
      flagshipTechAchievements: finalized.flagshipTechAchievements,
      reportExecutionParagraphs,
      selfEvaluation: finalized.selfEvaluation,
      effortDirections: finalized.effortDirections,
      suggestions: finalized.suggestions,
    },
  });
}

/**
 * 同源编译导出《仪综所XXXX年度考核表》清稿版或原生 Word 修订溯源版 (.docx)
 * 100% 纯 TypeScript + JSZip 实现，零 Node 专属依赖，浏览器与 Node.js 双端完全同构运行。
 */
export async function exportAnnualDocx(
  ledger: CanonicalAnnualLedger,
  options?: DocxExportOptions
): Promise<Uint8Array> {
  const trackChangesMode = Boolean(options?.trackChangesMode);
  const year = ledger.document.coverYear || ledger.meta.year;
  const employeeName = ledger.document.employeeName || ledger.meta.employeeName || '';
  const department = ledger.document.department || ledger.meta.department || '';
  const jobTitle = ledger.document.jobTitle || ledger.meta.jobTitle || '';

  const authorName = (options?.authorName ?? '').trim();
  const exportedAtIso = normalizeIsoTimestamp(options?.exportedAtIso);

  const rawAttachments = ledger.meta.attachments ?? [];
  const attachments: AttachmentMediaEntry[] = rawAttachments.map((att, idx) => {
    const ext = att.mimeType === 'image/jpeg' ? 'jpg' : 'png';
    return {
      relId: `rIdImg${idx + 1}`,
      mediaFilename: `image${idx + 1}.${ext}`,
      mimeType: att.mimeType,
      data: att.data,
      cx: ATTACHMENT_TARGET_WIDTH_EMU,
      cy: computeAttachmentHeightEmu(att),
      originalFilename: att.filename,
      caption: att.caption,
    };
  });

  // 全文档唯一递增整数 w:id 分配器（覆盖 <w:comment>, <w:del>, <w:ins> 共享 CT_Markup ID 空间）
  let nextMarkupId = 1;
  const allocateId = (): number => nextMarkupId++;
  const commentsOut: CommentEntry[] = [];

  const reportExecutionParagraphs = buildLedgerExecutionParagraphs({
    ledger,
    trackChangesMode,
    authorName,
    exportedAtIso,
    attachments,
    allocateId,
    commentsOut,
  });

  return generateDocxZip({
    year,
    employeeName,
    department,
    jobTitle,
    authorName,
    exportedAtIso,
    trackChangesMode,
    attachments,
    commentsOut,
    assessmentInput: {
      year,
      goalsOverview: ledger.document.goalsOverview,
      categoryGoals: ledger.document.categoryGoals,
      reportOverviewIntro: ledger.document.reportOverviewIntro,
      reportOverviewPillars: ledger.document.reportOverviewPillars,
      flagshipSupportAchievements: ledger.document.flagshipSupportAchievements,
      flagshipTechAchievements: ledger.document.flagshipTechAchievements,
      reportExecutionParagraphs,
      selfEvaluation: ledger.document.selfEvaluation,
      effortDirections: ledger.document.effortDirections,
      suggestions: ledger.document.suggestions,
    },
  });
}
