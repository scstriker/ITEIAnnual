// @vitest-environment happy-dom
import React from 'react';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { cleanup, render, screen } from '@testing-library/react';
import { ITEI_CATEGORIES, type ITEICategoryId } from '../src/core/contract';
import { ingestMonthlyFiles } from '../src/core/ingest';
import { computePartitionWorkbenchBundle } from '../src/state/workbenchHelpers';
import { buildSlideDeckFromDocument } from '../src/core/slideDeckModel';
import { exportFinalizedDocx } from '../src/exporters/docxExporter';
import { exportPptxFromSlideDeck } from '../src/exporters/pptxExporter';
import { exportDeliverableBundleZip } from '../src/exporters/zipExporter';
import { PptDeliverableView } from '../src/ui/advanced/PptDeliverableView';

async function buildMonthlyXlsx(params: {
  month: number;
  rows: Partial<Record<ITEICategoryId, { text: string; days?: number }>>;
}): Promise<{ filename: string; buffer: Uint8Array }> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Sheet1');
  ws.getCell('A1').value = `员工月工作考评表\n2026年${params.month}月工作考评表`;
  ws.getCell('A2').value = '姓名：';
  let sum = 0;
  for (const cat of ITEI_CATEGORIES) {
    const r = 2 + cat.id;
    const entry = params.rows[cat.id];
    ws.getCell(`A${r}`).value = `栏目${cat.id}A列`;
    ws.getCell(`B${r}`).value = entry ? `${cat.monthlyLabel}\n${entry.text}` : `${cat.monthlyLabel}\n`;
    ws.getCell(`C${r}`).value = entry?.days ?? null;
    sum += entry?.days ?? 0;
  }
  ws.getCell('C11').value = sum;
  return {
    filename: `m${params.month}.xlsx`,
    buffer: new Uint8Array((await wb.xlsx.writeBuffer()) as ArrayBuffer),
  };
}

async function extractAllSlideXmlTexts(pptxBytes: Uint8Array): Promise<string[]> {
  const zip = await JSZip.loadAsync(pptxBytes);
  const slidePaths = Object.keys(zip.files)
    .filter((k) => /^ppt\/slides\/slide\d+\.xml$/.test(k))
    .sort((a, b) => Number(a.match(/(\d+)/)![1]) - Number(b.match(/(\d+)/)![1]));
  const texts: string[] = [];
  for (const sp of slidePaths) {
    const xml = await zip.file(sp)!.async('string');
    const nodes = xml.match(/<a:t(?:\s[^>]*)?>[\s\S]*?<\/a:t>/g) ?? [];
    const joined = nodes
      .map((n) =>
        n
          .replace(/<a:t(?:\s[^>]*)?>/, '')
          .replace(/<\/a:t>$/, '')
          .replace(/&lt;/g, '<')
          .replace(/&gt;/g, '>')
          .replace(/&quot;/g, '"')
          .replace(/&apos;/g, "'")
          .replace(/&amp;/g, '&'),
      )
      .join('');
    texts.push(joined);
  }
  return texts;
}

afterEach(() => {
  cleanup();
});

describe('B5 TDD: 完整 PPT 分页、去简报/去空页、2列表格与 ZIP 隔离 (T11, T12-Bundle)', () => {
  it('T11: 保留「起草会议方案」「会议取消，已通知各单位」「整理归档」全部三条，无简报选项与无预设总结页', async () => {
    const f1 = await buildMonthlyXlsx({
      month: 1,
      rows: {
        8: {
          text: '(1) 起草会议方案\n(2) 会议取消，已通知各单位\n(3) 整理归档',
          days: 1,
        },
      },
    });
    const bundle = await ingestMonthlyFiles([f1], 2026);
    const wb = computePartitionWorkbenchBundle({
      accountScope: 'local',
      yearKey: 'year:2026',
      year: 2026,
      sessionEpoch: 0,
      bundle,
      meta: { year: 2026, employeeName: '周测', department: '', jobTitle: '' },
    });

    const deck = buildSlideDeckFromDocument(wb.finalizedDocument);
    // 禁止出现空白 summary 页、空 flagship 页和 0 天栏目页
    expect(deck.slides.some((s) => s.pageType === 'summary')).toBe(false);
    expect(deck.slides.some((s) => s.slideId === 'overview:flagship')).toBe(false);
    expect(deck.slides.filter((s) => s.pageType === 'business_detail' && s.categoryId === 1)).toHaveLength(0);

    // TOC 中不能包含指向不存在页面的「末」条目，且页码连续
    expect(deck.slides.map((s) => s.slideNumber)).toEqual(deck.slides.map((_, i) => i + 1));
    const tocSlides = deck.slides.filter((s) => s.pageType === 'toc');
    const tocBadges = tocSlides.flatMap((s) =>
      s.textBlocks.filter((b) => b.role === 'badge').map((b) => b.text),
    );
    expect(tocBadges).not.toContain('末');
    const tocItemTexts = tocSlides.flatMap((s) =>
      s.textBlocks.filter((b) => b.role === 'toc_item').map((b) => b.text),
    );
    for (const label of tocItemTexts) {
      const m = label.match(/P(\d+)$/);
      expect(m).not.toBeNull();
      const targetPage = Number(m![1]);
      expect(targetPage).toBeGreaterThanOrEqual(1);
      expect(targetPage).toBeLessThanOrEqual(deck.totalSlides);
    }

    // 业务表严格 2 列 ['序号', '工作内容']，总宽 12.28 in，无底部左侧阶段/工时汇总框，bottom <= 4.32 in
    const bizSlides = deck.slides.filter((s) => s.pageType === 'business_detail');
    expect(bizSlides.length).toBeGreaterThanOrEqual(1);
    for (const slide of bizSlides) {
      expect(slide.tables).toHaveLength(1);
      const tbl = slide.tables[0];
      expect(tbl.colWidthsIn).toEqual([1.0, 11.28]);
      expect(tbl.rows[0].cells.map((c) => c.text)).toEqual(['序号', '工作内容']);
      expect(slide.textBlocks.some((b) => b.role === 'highlight')).toBe(false);
      const tableH = tbl.rows.reduce((sum, r) => sum + r.rowHeightIn, 0);
      expect(tbl.rect.yIn + tableH).toBeLessThanOrEqual(4.32 + 1e-6);
    }

    // PPTX 解包后必须完整包含中间一条「会议取消，已通知各单位」，且无预设总结/作者兜底
    const pptxBytes = await exportPptxFromSlideDeck(deck);
    const slideTexts = await extractAllSlideXmlTexts(pptxBytes);
    const allText = slideTexts.join('\n');
    expect(allText).toContain('起草会议方案');
    expect(allText).toContain('会议取消，已通知各单位');
    expect(allText).toContain('整理归档');
    expect(allText).not.toContain('待补充核定支撑类与技术类代表成果');
    expect(allText).not.toContain('全年按计划稳步推进各项工作');
    expect(allText).not.toContain('阶段状态');

    const zip = await JSZip.loadAsync(pptxBytes);
    const coreXml = await zip.file('docProps/core.xml')!.async('string');
    expect(coreXml).not.toContain('ITEIAnnual');

    // UI 移除详略密度切换与末页方针下拉框
    render(
      <PptDeliverableView
        deck={deck}
        isCompiling={false}
        busyExport={null}
        errorMessage={null}
        onBackToWord={vi.fn()}
        onExportPptx={vi.fn()}
        onExportCleanDocx={vi.fn()}
        onExportAllZip={vi.fn()}
      />,
    );
    expect(screen.queryByRole('radiogroup', { name: /详略密度/ })).toBeNull();
    expect(screen.queryByText('简报版')).toBeNull();
    expect(screen.queryByLabelText(/十六字方针/)).toBeNull();
  });

  it('T11 续页完整性: 超长文本自动跨页（续），重复表头，首尾文字 100% 可还原', async () => {
    const markerStart = 'START_LONG_MARKER_2026';
    const markerEnd = 'END_LONG_MARKER_2026';
    const middleChunks = Array.from({ length: 18 }, (_, i) => `第${i + 1}段工作明细用于触发自动续页与表头重复校验。`).join('\n');
    const fullText = `${markerStart}\n${middleChunks}\n${markerEnd}`;
    const f1 = await buildMonthlyXlsx({
      month: 1,
      rows: { 6: { text: `(1) ${fullText}`, days: 10 } },
    });
    const bundle = await ingestMonthlyFiles([f1], 2026);
    const wb = computePartitionWorkbenchBundle({
      accountScope: 'local',
      yearKey: 'year:2026',
      year: 2026,
      sessionEpoch: 0,
      bundle,
      meta: { year: 2026, employeeName: '续页测试', department: '', jobTitle: '' },
    });
    const deck = buildSlideDeckFromDocument(wb.finalizedDocument);
    const bizSlides = deck.slides.filter((s) => s.pageType === 'business_detail' && s.categoryId === 6);
    expect(bizSlides.length).toBeGreaterThanOrEqual(2);
    expect(bizSlides[1].isContinuationPage).toBe(true);
    expect(bizSlides[1].tables[0].rows[0].cells.map((c) => c.text)).toEqual(['序号', '工作内容']);

    const pptxBytes = await exportPptxFromSlideDeck(deck);
    const slideTexts = await extractAllSlideXmlTexts(pptxBytes);
    const joined = slideTexts.join('\n');
    expect(joined).toContain(markerStart);
    expect(joined).toContain(markerEnd);
    for (let i = 1; i <= 18; i += 1) {
      expect(joined).toContain(`第${i}段工作明细用于触发自动续页与表头重复校验。`);
    }
  });

  it('T12-Bundle: ZIP 恰含同次 DOCX 与 PPTX，PPT 失败时 ZIP 原子拒绝不返回半包且 Word 独立可用', async () => {
    const f1 = await buildMonthlyXlsx({
      month: 1,
      rows: { 1: { text: '(1) 验证双件套打包一致性', days: 3 } },
    });
    const bundle = await ingestMonthlyFiles([f1], 2026);
    const wb = computePartitionWorkbenchBundle({
      accountScope: 'local',
      yearKey: 'year:2026',
      year: 2026,
      sessionEpoch: 0,
      bundle,
      meta: { year: 2026, employeeName: '打包测试', department: '', jobTitle: '' },
    });
    const deck = buildSlideDeckFromDocument(wb.finalizedDocument);
    const standaloneDocx = await exportFinalizedDocx(wb.finalizedDocument);
    const standalonePptx = await exportPptxFromSlideDeck(deck);

    const zipRes = await exportDeliverableBundleZip({
      finalized: wb.finalizedDocument,
      slideDeck: deck,
      docxFilename: 'a.docx',
      pptxFilename: 'a.pptx',
    });
    expect(zipRes.filenames).toEqual(['a.docx', 'a.pptx']);
    const loadedZip = await JSZip.loadAsync(zipRes.zipBytes);
    expect(Object.keys(loadedZip.files).sort()).toEqual(['a.docx', 'a.pptx']);
    const zipDocx = await loadedZip.file('a.docx')!.async('uint8array');
    const zipPptx = await loadedZip.file('a.pptx')!.async('uint8array');
    expect(zipDocx.length).toBeGreaterThan(0);
    expect(zipPptx.length).toBeGreaterThan(0);
    expect(standaloneDocx.length).toBeGreaterThan(0);
    expect(standalonePptx.length).toBeGreaterThan(0);

    // 故障注入: PPT 导出失败时 ZIP 必须拒绝且不得产出半包
    await expect(
      exportDeliverableBundleZip({
        finalized: wb.finalizedDocument,
        slideDeck: deck,
        docxFilename: 'a.docx',
        pptxFilename: 'a.pptx',
        generatePptx: async () => {
          throw new Error('simulated ppt failure');
        },
      }),
    ).rejects.toThrow('simulated ppt failure');

    // Word 独立导出仍完全可用
    const isolatedDocx = await exportFinalizedDocx(wb.finalizedDocument);
    expect(isolatedDocx.length).toBeGreaterThan(0);
  });

  it('T12-Isolation: PPT 编译异常时页面显示错误且「下载清稿 .docx」仍可点击，独立 Word 导出不依赖 PPT', async () => {
    const onExportWord = vi.fn();
    render(
      <PptDeliverableView
        deck={null}
        isCompiling={false}
        busyExport={null}
        errorMessage="错误：模拟 PPT 编译失败"
        onBackToWord={vi.fn()}
        onExportPptx={vi.fn()}
        onExportCleanDocx={onExportWord}
        onExportAllZip={vi.fn()}
      />,
    );
    expect(screen.getByRole('alert').textContent).toContain('模拟 PPT 编译失败');
    expect((screen.getByRole('button', { name: /下载 \.pptx/ }) as HTMLButtonElement).disabled).toBe(true);
    expect((screen.getByRole('button', { name: /打包双件套/ }) as HTMLButtonElement).disabled).toBe(true);
    const wordBtn = screen.getByRole('button', { name: /下载清稿 \.docx/ }) as HTMLButtonElement;
    expect(wordBtn.disabled).toBe(false);
    wordBtn.click();
    expect(onExportWord).toHaveBeenCalledTimes(1);
  });
});
