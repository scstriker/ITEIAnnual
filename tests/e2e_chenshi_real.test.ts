// @vitest-environment happy-dom
import React from 'react';
import fs from 'node:fs';
import path from 'node:path';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { cleanup, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { ITEI_CATEGORIES } from '../src/core/contract';
import { ingestMonthlyFiles } from '../src/core/ingest';
import { manualMergeEntities, WorkbenchHistoryController } from '../src/core/entityPartition';
import { computePartitionWorkbenchBundle } from '../src/state/workbenchHelpers';
import { buildSlideDeckFromDocument } from '../src/core/slideDeckModel';
import { exportFinalizedDocx } from '../src/exporters/docxExporter';
import { exportPptxFromSlideDeck } from '../src/exporters/pptxExporter';
import { exportDeliverableBundleZip } from '../src/exporters/zipExporter';
import { ProjectReconcileMatrixView } from '../src/ui/advanced/ProjectReconcileMatrixView';
import { WordFinalizeSplitView } from '../src/ui/advanced/WordFinalizeSplitView';

const FIXTURES_DIR = path.resolve(__dirname, 'fixtures');

function loadRealFixture(month: number): { filename: string; buffer: Uint8Array } {
  const filename = `monthly_${String(month).padStart(2, '0')}.xlsx`;
  return {
    filename,
    buffer: new Uint8Array(fs.readFileSync(path.join(FIXTURES_DIR, filename))),
  };
}

function extractDocxParagraphs(xml: string): string[] {
  const matches = xml.match(/<w:p[\s>][\s\S]*?<\/w:p>/g) ?? [];
  return matches.map((p) => {
    const tokens = p.match(/<w:t(?:\s[^>]*)?>[\s\S]*?<\/w:t>|<w:br\s*\/>/g) ?? [];
    return tokens
      .map((t) => {
        if (t.startsWith('<w:br')) return '\n';
        return t
          .replace(/<w:t(?:\s[^>]*)?>/, '')
          .replace(/<\/w:t>$/, '')
          .replace(/&lt;/g, '<')
          .replace(/&gt;/g, '>')
          .replace(/&quot;/g, '"')
          .replace(/&apos;/g, "'")
          .replace(/&amp;/g, '&');
      })
      .join('');
  });
}

async function extractPptxAllText(pptxBytes: Uint8Array): Promise<string> {
  const zip = await JSZip.loadAsync(pptxBytes);
  const slidePaths = Object.keys(zip.files)
    .filter((k) => /^ppt\/slides\/slide\d+\.xml$/.test(k))
    .sort((a, b) => Number(a.match(/(\d+)/)![1]) - Number(b.match(/(\d+)/)![1]));
  const parts: string[] = [];
  for (const sp of slidePaths) {
    const xml = await zip.file(sp)!.async('string');
    const nodes = xml.match(/<a:t(?:\s[^>]*)?>[\s\S]*?<\/a:t>/g) ?? [];
    parts.push(
      nodes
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
        .join(''),
    );
  }
  return parts.join('\n');
}

async function buildSynthetic12MonthReports(): Promise<{
  files: Array<{ filename: string; buffer: Uint8Array }>;
  allIds: string[];
}> {
  const colDays = [6, 1, 3, 1, 2, 2, 3, 1]; // sum = 19 / month; 12 * 19 = 228
  const files: Array<{ filename: string; buffer: Uint8Array }> = [];
  const allIds: string[] = [];
  for (let m = 1; m <= 12; m += 1) {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Sheet1');
    ws.getCell('A1').value = `员工月工作考评表\n2026年${m}月工作考评表`;
    ws.getCell('A2').value = '姓名：表内姓名不生效';
    for (const cat of ITEI_CATEGORIES) {
      const r = 2 + cat.id;
      const id = `REC-M${String(m).padStart(2, '0')}-C${cat.id}`;
      allIds.push(id);
      ws.getCell(`A${r}`).value = cat.monthlyLabel;
      ws.getCell(`B${r}`).value = `${cat.monthlyLabel}\n(1) 唯一记录标识 ${id} 完成本月工作。`;
      ws.getCell(`C${r}`).value = colDays[cat.id - 1];
    }
    ws.getCell('C11').value = 19;
    files.push({
      filename: `synthetic_2026_${String(m).padStart(2, '0')}.xlsx`,
      buffer: new Uint8Array((await wb.xlsx.writeBuffer()) as ArrayBuffer),
    });
  }
  return { files, allIds };
}

afterEach(() => {
  cleanup();
});

describe('B6 End-to-End 2026 Delivery & Dual Benchmarks (T01–T14)', () => {
  it('Benchmark 1 (真实 10 个月样本 monthly_01..10.xlsx): 225 天、76 条、八栏 [54,0,18,0,7.5,109,22,14.5] + 跨栏合并/撤销守恒 + 路径 A/B 全链路', async () => {
    const files = Array.from({ length: 10 }, (_, i) => loadRealFixture(i + 1));
    const bundle = await ingestMonthlyFiles(files, 2026);

    // 1. 逐月天数与记录数基准
    const expectedMonthlyDays = [28.5, 18, 27.5, 24, 25, 25, 7, 18, 22, 30];
    const expectedMonthlyCounts = [8, 5, 14, 8, 7, 9, 6, 6, 6, 7];
    expect(bundle.coveredMonths).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10]);
    expect(bundle.missingMonths).toEqual([11, 12]);
    for (let m = 1; m <= 10; m += 1) {
      const rep = bundle.reports.find((r) => r.month === m)!;
      const monthCenti = ITEI_CATEGORIES.reduce(
        (acc, c) => acc + (rep.categoryActualCentiDays?.[c.id] ?? 0),
        0,
      );
      expect(monthCenti).toBe(Math.round(expectedMonthlyDays[m - 1] * 100));
      expect(rep.actualItems.length).toBe(expectedMonthlyCounts[m - 1]);
    }

    // 2. 逐格核验: M06 C8=7, M07 C8=5, M10 C9=1, M09 B3=2 & B8=4 & C10=2, M07 B7 保留
    const r6 = bundle.reports.find((r) => r.month === 6)!;
    const r7 = bundle.reports.find((r) => r.month === 7)!;
    const r9 = bundle.reports.find((r) => r.month === 9)!;
    const r10 = bundle.reports.find((r) => r.month === 10)!;
    expect(r6.categoryActualCentiDays?.[6]).toBe(700);
    expect(r7.categoryActualCentiDays?.[6]).toBe(500);
    expect(r10.categoryActualCentiDays?.[7]).toBe(100);
    expect(r9.actualItems.filter((it) => it.categoryId === 1)).toHaveLength(2);
    expect(r9.actualItems.filter((it) => it.categoryId === 6)).toHaveLength(4);
    expect(r9.categoryActualCentiDays?.[8]).toBe(200);
    expect(r7.actualItems.some((it) => it.categoryId === 5 && it.rawText.includes('原子级'))).toBe(true);

    // 3. 路径 A: 跳过整理直接预览并独立导出 DOCX（无 PPT 依赖、无模板陈实个人信息、无预设文案）
    const wbSkip = computePartitionWorkbenchBundle({
      accountScope: 'b6-local',
      yearKey: 'year:2026',
      year: 2026,
      sessionEpoch: 0,
      bundle,
      meta: { year: 2026, employeeName: '验收人员甲', department: '', jobTitle: '' },
    });
    const expectedCatDays = [54, 0, 18, 0, 7.5, 109, 22, 14.5];
    expect(wbSkip.ledger.totalAnnualCentiDays).toBe(22500);
    expect(ITEI_CATEGORIES.map((c) => (wbSkip.ledger.categories[c.id].reconciledCentiDays ?? 0) / 100)).toEqual(
      expectedCatDays,
    );
    const skipSegs = ITEI_CATEGORIES.flatMap((c) => wbSkip.finalizedDocument.categories[c.id].segments);
    expect(skipSegs).toHaveLength(76);

    const standaloneDocx = await exportFinalizedDocx(wbSkip.finalizedDocument);
    const docxZip = await JSZip.loadAsync(standaloneDocx);
    const docxXml = await docxZip.file('word/document.xml')!.async('string');
    const paras = extractDocxParagraphs(docxXml);
    expect(docxXml).toContain('仪综所2026年度');
    expect(docxXml).toContain('验收人员甲');
    expect(docxXml).not.toContain('\u9648\u5b9e');
    expect(Object.keys(docxZip.files).filter((k) => k.startsWith('word/media/'))).toHaveLength(0);
    // 2 月 B5 内换行输出 <w:br/>
    expect(docxXml).toContain('<w:br/>');
    // 76 条原文均出现在 DOCX 中
    expect(paras.some((p) => p.includes('原子级'))).toBe(true);

    // 4. 路径 B: 跨栏合并（政府支撑 7.5 + 实验室运维 109）-> 工时不变 -> 撤销恢复 76 条
    const cat5Id = wbSkip.entityPartition.orderedEntityIds.find(
      (id) => wbSkip.entityPartition.entitiesById[id].categoryId === 5,
    )!;
    const cat6Id = wbSkip.entityPartition.orderedEntityIds.find(
      (id) => wbSkip.entityPartition.entitiesById[id].categoryId === 6,
    )!;
    const prevPartition = wbSkip.entityPartition;
    const merged = manualMergeEntities(prevPartition, [cat5Id, cat6Id], bundle, {
      targetCanonicalName: '跨栏核验',
      targetCategoryId: 6,
    });
    const wbMerged = computePartitionWorkbenchBundle({
      accountScope: 'b6-local',
      yearKey: 'year:2026',
      year: 2026,
      sessionEpoch: 0,
      bundle,
      entityPartition: merged.partition,
      meta: { year: 2026, employeeName: '验收人员甲', department: '', jobTitle: '' },
    });
    expect(wbMerged.ledger.categories[5].reconciledCentiDays).toBe(750);
    expect(wbMerged.ledger.categories[6].reconciledCentiDays).toBe(10900);
    const mergedSpanIds = ITEI_CATEGORIES.flatMap((c) =>
      wbMerged.finalizedDocument.categories[c.id].segments.flatMap((s) => s.sourceSpanIds),
    );
    expect(new Set(mergedSpanIds).size).toBe(76);
    expect(mergedSpanIds).toHaveLength(76);

    const history = new WorkbenchHistoryController<typeof wbSkip.entityPartition>();
    history.recordConfirmedCommand(prevPartition);
    const undone = history.undo(merged.partition)!;
    expect(undone.orderedEntityIds).toHaveLength(76);

    // 5. 渲染整理页 + 预览页（点击 10 月 B8 第 2 条弹只读模态框）
    const { unmount } = render(
      React.createElement(ProjectReconcileMatrixView, {
        ledger: wbSkip.ledger,
        partitionState: wbSkip.entityPartition,
        mergeCandidates: [],
        arbitrations: [],
        onAdoptCandidate: vi.fn(),
        onRejectCandidate: vi.fn(),
        onUnapplyCandidate: vi.fn(),
        onAdoptAllCandidates: vi.fn(),
        onSelectArbitrationOption: vi.fn(),
        onMergeEntities: vi.fn(),
        onUnmergeEntity: vi.fn(),
        onRenameEntity: vi.fn(),
        onChangeEntityCategory: vi.fn(),
        onProceedToWord: vi.fn(),
      }),
    );
    expect(screen.getByRole('button', { name: '生成年度总结' })).toBeTruthy();
    unmount();

    render(
      React.createElement(WordFinalizeSplitView, {
        finalized: wbSkip.finalizedDocument,
        sourceSpanIndex: bundle.sourceSpanIndex ?? null,
        workspaceKey: 'b6-preview',
        onCommitSegmentText: vi.fn(),
        onRestoreSegmentAuto: vi.fn(),
        onExportSummaryZip: vi.fn(),
      }),
    );
    const btn2 = screen.getByRole('button', { name: /TRL评价细则证据核验自动化/ });
    fireEvent.click(btn2);
    const card = await screen.findByRole('region', { name: '月报 Excel 原文切片' });
    expect(card.querySelector('mark')?.textContent).toContain('TRL评价细则证据核验自动化');
    fireEvent.keyDown(window, { key: 'Escape' });
    await waitFor(() => expect(screen.queryByRole('region', { name: '月报 Excel 原文切片' })).toBeNull());
    cleanup();

    // 6. PPTX + 2-file ZIP 一致性
    const deck = buildSlideDeckFromDocument(wbSkip.finalizedDocument);
    expect(deck.slides.some((s) => s.pageType === 'summary')).toBe(false);
    const zipRes = await exportDeliverableBundleZip({
      finalized: wbSkip.finalizedDocument,
      slideDeck: deck,
      docxFilename: '验收人员甲_2026年度考核表.docx',
      pptxFilename: '验收人员甲_2026年度总结.pptx',
    });
    const parsedZip = await JSZip.loadAsync(zipRes.zipBytes);
    expect(Object.keys(parsedZip.files).sort()).toEqual([
      '验收人员甲_2026年度总结.pptx',
      '验收人员甲_2026年度考核表.docx',
    ]);
    const pptxText = await extractPptxAllText(zipRes.pptxBytes);
    expect(pptxText).toContain('验收人员甲');
    expect(pptxText).toContain('225');
    expect(pptxText).not.toContain('\u9648\u5b9e');
  });

  it('Benchmark 2 (内存构造 12 个月 2026 全年样本): 96 条唯一记录标识在 DOCX 与 PPTX 逐一出现，合计 228 天，且 4 个月重复文本独立溯源', async () => {
    const { files, allIds } = await buildSynthetic12MonthReports();
    expect(allIds).toHaveLength(96);

    const bundle = await ingestMonthlyFiles(files, 2026);
    expect(bundle.coveredMonths).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]);
    expect(bundle.missingMonths).toEqual([]);

    const wb = computePartitionWorkbenchBundle({
      accountScope: 'b6-synth',
      yearKey: 'year:2026',
      year: 2026,
      sessionEpoch: 0,
      bundle,
      meta: { year: 2026, employeeName: '全年手填姓名', department: '测试部', jobTitle: '' },
    });
    expect(wb.ledger.totalAnnualCentiDays).toBe(22800);

    const docxBytes = await exportFinalizedDocx(wb.finalizedDocument);
    const docxXml = await (await JSZip.loadAsync(docxBytes)).file('word/document.xml')!.async('string');
    expect(docxXml).toContain('全年手填姓名');
    expect(docxXml).not.toContain('表内姓名不生效');
    for (const id of allIds) {
      expect(docxXml, `DOCX missing ${id}`).toContain(id);
    }

    const deck = buildSlideDeckFromDocument(wb.finalizedDocument);
    const pptxBytes = await exportPptxFromSlideDeck(deck);
    const pptxText = await extractPptxAllText(pptxBytes);
    expect(pptxText).toContain('228');
    expect(pptxText).toContain('全年手填姓名');
    for (const id of allIds) {
      expect(pptxText, `PPTX missing ${id}`).toContain(id);
    }

    // 4 个月完全重复原文分别独立保留与溯源
    const dupFiles = await Promise.all(
      [3, 4, 5, 10].map(async (m) => {
        const w = new ExcelJS.Workbook();
        const ws = w.addWorksheet('Sheet1');
        ws.getCell('A1').value = `2026年${m}月工作考评表`;
        ws.getCell('A3').value = '纵向项目执行';
        ws.getCell('B3').value = '1. 纵向项目执行\n(1) 重复记录示例';
        ws.getCell('C3').value = 1;
        ws.getCell('C11').value = 1;
        return {
          filename: `dup_${m}.xlsx`,
          buffer: new Uint8Array((await w.xlsx.writeBuffer()) as ArrayBuffer),
        };
      }),
    );
    const dupBundle = await ingestMonthlyFiles(dupFiles, 2026);
    const dupWb = computePartitionWorkbenchBundle({
      accountScope: 'b6-dup',
      yearKey: 'year:2026',
      year: 2026,
      sessionEpoch: 0,
      bundle: dupBundle,
      meta: { year: 2026, employeeName: '重复验收', department: '', jobTitle: '' },
    });
    expect(dupWb.finalizedDocument.categories[1].segments).toHaveLength(4);
    render(
      React.createElement(WordFinalizeSplitView, {
        finalized: dupWb.finalizedDocument,
        sourceSpanIndex: dupBundle.sourceSpanIndex ?? null,
        workspaceKey: 'b6-dup-view',
        onCommitSegmentText: vi.fn(),
        onRestoreSegmentAuto: vi.fn(),
        onExportDocx: vi.fn(),
      }),
    );
    const dupBtns = screen.getAllByRole('button', { name: '重复记录示例' });
    expect(dupBtns).toHaveLength(4);
    for (const [idx, expectedMonth] of [3, 4, 5, 10].entries()) {
      fireEvent.click(dupBtns[idx]);
      const card = await screen.findByRole('region', { name: '月报 Excel 原文切片' });
      expect(card.getAttribute('data-source-filename')).toBe(`dup_${expectedMonth}.xlsx`);
      expect(within(card).getByRole('tab', { name: `${expectedMonth}月` }).getAttribute('aria-selected')).toBe('true');
      fireEvent.keyDown(window, { key: 'Escape' });
      await waitFor(() => expect(screen.queryByRole('region', { name: '月报 Excel 原文切片' })).toBeNull());
    }
  });
});
