import JSZip from 'jszip';
import type {
  FinalizedDocument,
  NextYearMotto,
  PptDensityOption,
  SlideDeckCompiled,
} from '../core/contract';
import { buildSlideDeckFromDocument } from '../core/slideDeckModel';
import { exportFinalizedDocx } from './docxExporter';
import { exportPptxFromSlideDeck } from './pptxExporter';

export interface ExportDeliverableBundleZipParams {
  finalized: FinalizedDocument;
  slideDeck?: SlideDeckCompiled;
  pptOptions?: {
    pptDensity?: PptDensityOption;
    nextYearMotto?: NextYearMotto;
    optionsRevision?: number;
  };
  docxFilename?: string;
  pptxFilename?: string;
  exportedAtIso?: string;
  generateDocx?: (doc: FinalizedDocument) => Promise<Uint8Array>;
  generatePptx?: (deck: SlideDeckCompiled) => Promise<Uint8Array>;
}

export interface ExportDeliverableBundleZipResult {
  zipBytes: Uint8Array;
  docxBytes: Uint8Array;
  pptxBytes: Uint8Array;
  filenames: [string, string];
}

function sanitizeFilenameSegment(raw: string | undefined, fallback: string): string {
  const cleaned = (raw ?? '')
    // eslint-disable-next-line no-control-regex
    .replace(/[<>:"/\\|?*\x00-\x1F]/g, '_')
    .replace(/\s+/g, '_')
    .replace(/\.+$/g, '')
    .trim();
  return cleaned.length > 0 ? cleaned : fallback;
}

function validateBundleEntryFilename(
  raw: string | undefined,
  defaultName: string,
  expectedExt: '.docx' | '.pptx',
): string {
  if (!raw || raw.trim().length === 0) {
    return defaultName;
  }
  const trimmed = raw.trim();
  if (trimmed.includes('/') || trimmed.includes('\\') || trimmed.includes('..')) {
    throw new Error(`错误：导出文件名不得包含路径分隔符或上级目录引用（${trimmed}）`);
  }
  if (!trimmed.toLowerCase().endsWith(expectedExt)) {
    throw new Error(`错误：导出文件扩展名必须为 ${expectedExt}（实际为 ${trimmed}）`);
  }
  return sanitizeFilenameSegment(trimmed.slice(0, -expectedExt.length), defaultName.slice(0, -expectedExt.length)) + expectedExt;
}

function assertNonEmptyBytes(bytes: unknown, label: string): Uint8Array {
  if (!(bytes instanceof Uint8Array) || bytes.byteLength === 0) {
    throw new Error(`错误：${label}生成失败或结果为空，已取消打包。`);
  }
  return bytes;
}

/**
 * 严格双件套原子打包导出：
 * - ZIP 内恰含 2 个文件：正式清稿 .docx 与述职 .pptx，禁止含 .xlsx、.json、修订红线版或批注文件。
 * - 任一成品生成抛错或返回空字节，整体 reject，绝不返回半包。
 * - 100% 浏览器 / Node.js 同构实现（零平台专属依赖）。
 */
export async function exportDeliverableBundleZip(
  params: ExportDeliverableBundleZipParams,
): Promise<ExportDeliverableBundleZipResult> {
  const { finalized } = params;
  if (!finalized) {
    throw new Error('错误：缺少定稿快照，无法生成双件套打包文件。');
  }

  if (params.slideDeck && params.slideDeck.documentRevision !== finalized.documentRevision) {
    throw new Error(
      `错误：PPT 编译快照版本（v${params.slideDeck.documentRevision}）与定稿版本（v${finalized.documentRevision}）不一致，请重新生成 PPT 后再打包。`,
    );
  }
  if (params.slideDeck && params.pptOptions) {
    if (
      params.pptOptions.pptDensity !== undefined &&
      params.pptOptions.pptDensity !== params.slideDeck.density
    ) {
      throw new Error(
        `错误：传入的 PPT 密度选项（${params.pptOptions.pptDensity}）与已编译快照（${params.slideDeck.density}）不一致，已取消打包。`,
      );
    }
    if (
      params.pptOptions.nextYearMotto !== undefined &&
      params.pptOptions.nextYearMotto !== params.slideDeck.nextYearMotto
    ) {
      throw new Error(
        '错误：传入的末页方针与已编译 PPT 快照不一致，已取消打包。',
      );
    }
    if (
      params.pptOptions.optionsRevision !== undefined &&
      params.pptOptions.optionsRevision !== params.slideDeck.optionsRevision
    ) {
      throw new Error(
        `错误：传入的 PPT 选项版本（v${params.pptOptions.optionsRevision}）与已编译快照（v${params.slideDeck.optionsRevision}）不一致，已取消打包。`,
      );
    }
  }

  const safeYear = String(finalized.coverYear);
  const safeEmployee = sanitizeFilenameSegment(finalized.employeeName, '员工');
  const defaultDocxName = `仪综所${safeYear}年度考核表_${safeEmployee}.docx`;
  const defaultPptxName = `${safeYear}年度工作总结述职报告_${safeEmployee}.pptx`;

  const docxFilename = validateBundleEntryFilename(params.docxFilename, defaultDocxName, '.docx');
  const pptxFilename = validateBundleEntryFilename(params.pptxFilename, defaultPptxName, '.pptx');

  const compiledDeck =
    params.slideDeck ?? buildSlideDeckFromDocument(finalized, params.pptOptions);

  const runDocx =
    params.generateDocx ??
    ((doc: FinalizedDocument) =>
      exportFinalizedDocx(doc, { exportedAtIso: params.exportedAtIso }));
  const runPptx = params.generatePptx ?? exportPptxFromSlideDeck;

  // 原子并行生成：任一失败立即 reject，绝不返回半包
  const [rawDocxBytes, rawPptxBytes] = await Promise.all([
    runDocx(finalized),
    runPptx(compiledDeck),
  ]);

  const docxBytes = assertNonEmptyBytes(rawDocxBytes, '正式清稿 DOCX ');
  const pptxBytes = assertNonEmptyBytes(rawPptxBytes, '述职报告 PPTX ');

  const zip = new JSZip();
  zip.file(docxFilename, docxBytes, { binary: true });
  zip.file(pptxFilename, pptxBytes, { binary: true });

  const zipBytes = await zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });

  return {
    zipBytes,
    docxBytes,
    pptxBytes,
    filenames: [docxFilename, pptxFilename],
  };
}
