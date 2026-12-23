// @vitest-environment happy-dom
import React from 'react';
import fs from 'node:fs';
import path from 'node:path';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { cleanup, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { ITEI_CATEGORIES, type ITEICategoryId } from '../src/core/contract';
import { ingestMonthlyFiles } from '../src/core/ingest';
import { manualMergeEntities } from '../src/core/entityPartition';
import { computePartitionWorkbenchBundle } from '../src/state/workbenchHelpers';
import { exportFinalizedDocx } from '../src/exporters/docxExporter';
import { WordFinalizeSplitView } from '../src/ui/advanced/WordFinalizeSplitView';

const FIXTURES_DIR = path.resolve(__dirname, 'fixtures');

function loadRealFixture(month: number): { filename: string; buffer: Uint8Array } {
  const name = `monthly_${String(month).padStart(2, '0')}.xlsx`;
  return { filename: name, buffer: new Uint8Array(fs.readFileSync(path.join(FIXTURES_DIR, name))) };
}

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

function extractXmlParagraphTexts(xml: string): string[] {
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

afterEach(() => {
  cleanup();
});

describe('B4 TDD: 只读模态溯源与独立 Word 下载 (T09, T10, T12-Word)', () => {
  it('T09: 合并标题为「设备管理」输出「【设备管理】整理清单；完成盘点。」，留空输出「设备管理：整理清单；设备管理：完成盘点。」，且预览 DOM 与 DOCX 完全一致', async () => {
    const f1 = await buildMonthlyXlsx({
      month: 1,
      rows: {
        1: {
          text: '(1) 设备管理：整理清单。\n(2) 设备管理：完成盘点。',
          days: 4,
        },
      },
    });
    const bundle = await ingestMonthlyFiles([f1], 2026);
    const baseWb = computePartitionWorkbenchBundle({
      accountScope: 'local',
      yearKey: 'year:2026',
      year: 2026,
      sessionEpoch: 0,
      bundle,
      meta: { year: 2026, employeeName: '周测', department: '', jobTitle: '' },
    });
    const [e1, e2] = baseWb.entityPartition.orderedEntityIds;

    // 1. 有标题合并
    const mergedTitled = manualMergeEntities(baseWb.entityPartition, [e1, e2], bundle, {
      targetCanonicalName: '设备管理',
      targetCategoryId: 1,
    });
    const wbTitled = computePartitionWorkbenchBundle({
      accountScope: 'local',
      yearKey: 'year:2026',
      year: 2026,
      sessionEpoch: 0,
      bundle,
      entityPartition: mergedTitled.partition,
      meta: { year: 2026, employeeName: '周测', department: '', jobTitle: '' },
    });
    expect(wbTitled.finalizedDocument.categories[1].segments[0].renderedFullText).toBe(
      '【设备管理】整理清单；完成盘点。',
    );
    const docxTitledBytes = await exportFinalizedDocx(wbTitled.finalizedDocument);
    const docxTitledXml = await (await JSZip.loadAsync(docxTitledBytes)).file('word/document.xml')!.async('string');
    expect(extractXmlParagraphTexts(docxTitledXml)).toContain('【设备管理】整理清单；完成盘点。');

    // 2. 空标题合并
    const mergedEmpty = manualMergeEntities(baseWb.entityPartition, [e1, e2], bundle, {
      targetCanonicalName: '',
      targetCategoryId: 1,
    });
    const wbEmpty = computePartitionWorkbenchBundle({
      accountScope: 'local',
      yearKey: 'year:2026',
      year: 2026,
      sessionEpoch: 0,
      bundle,
      entityPartition: mergedEmpty.partition,
      meta: { year: 2026, employeeName: '周测', department: '', jobTitle: '' },
    });
    expect(wbEmpty.finalizedDocument.categories[1].segments[0].renderedFullText).toBe(
      '设备管理：整理清单；设备管理：完成盘点。',
    );

    // 3. 预览 DOM 必须完整呈现【】、；、。
    render(
      <WordFinalizeSplitView
        finalized={wbTitled.finalizedDocument}
        sourceSpanIndex={bundle.sourceSpanIndex ?? null}
        workspaceKey="b4-t09"
        canUndo={false}
        canRedo={false}
        onCommitSegmentText={vi.fn()}
        onRestoreSegmentAuto={vi.fn()}
        onApplyOrphanDraft={vi.fn()}
        onUndo={vi.fn()}
        onBackToStep2={vi.fn()}
        onExportDocx={vi.fn()}
        onConfirmFinalizePpt={vi.fn()}
      />,
    );
    expect(screen.getByText((_c, el) => el?.textContent === '【设备管理】整理清单；完成盘点。')).toBeTruthy();
    // 禁止网页编辑文本框与模态弹窗，采用右侧常驻类 Word 批注栏
    expect(document.querySelector('textarea')).toBeNull();
    expect(screen.queryByRole('dialog')).toBeNull();
    expect(document.querySelector('.itei-comment-rail')).not.toBeNull();
  });

  it('T10: 仅填会议通知不产生预设目标/概述/标志性成果前缀/导语/自评/建议，不改写「卡脖子」或「尚未验收」，无调整工时占位段', async () => {
    const f1 = await buildMonthlyXlsx({
      month: 1,
      rows: {
        8: { text: '(1) 转发会议通知，尚未验收，攻克卡脖子问题，', days: 1 },
        6: { text: '', days: 2 },
      },
    });
    const bundle = await ingestMonthlyFiles([f1], 2026);
    const wb = computePartitionWorkbenchBundle({
      accountScope: 'local',
      yearKey: 'year:2026',
      year: 2026,
      sessionEpoch: 0,
      bundle,
      meta: { year: 2026, employeeName: '测试空', department: '', jobTitle: '' },
    });
    const doc = wb.finalizedDocument;
    expect(doc.jobTitle).toBe('');
    expect(doc.goalsOverview).toBe('');
    for (const cat of ITEI_CATEGORIES) {
      expect(doc.categoryGoals[cat.id]).toBe('');
    }
    expect(doc.reportOverviewIntro).toBe('');
    expect(doc.reportOverviewPillars).toBe('');
    expect(doc.flagshipSupportAchievements).toBe('');
    expect(doc.flagshipTechAchievements).toBe('');
    expect(doc.selfEvaluation).toBe('');
    expect(doc.effortDirections).toBe('');
    expect(doc.suggestions).toBe('');
    expect(doc.categories[6].segments).toHaveLength(0);
    expect(doc.categories[8].segments[0].renderedFullText).toBe('转发会议通知，尚未验收，攻克卡脖子问题，');

    const docxBytes = await exportFinalizedDocx(doc);
    const zip = await JSZip.loadAsync(docxBytes);
    const xml = await zip.file('word/document.xml')!.async('string');
    const coreXml = await zip.file('docProps/core.xml')!.async('string');
    expect(xml).not.toContain('（1）支撑类：');
    expect(xml).not.toContain('（2）技术类：');
    expect(xml).not.toContain('验收交付');
    expect(xml).not.toContain('关键核心技术');
    expect(xml).toContain('攻克卡脖子问题');
    expect(xml).not.toContain('未列明具体项目的核定调整工时');
    // 无作者兜底字符串、无图片
    expect(coreXml).not.toContain('ITEIAnnual');
    expect(Object.keys(zip.files).filter((k) => k.startsWith('word/media/'))).toHaveLength(0);
  });

  it('T12-Word/T14: 0 天目标栏含跨栏合并段时，预览和 DOCX 均省略「（0天）」但完整保留合并正文', async () => {
    const files = Array.from({ length: 10 }, (_, i) => loadRealFixture(i + 1));
    const bundle = await ingestMonthlyFiles(files, 2026);
    const wb0 = computePartitionWorkbenchBundle({
      accountScope: 'local',
      yearKey: 'year:2026',
      year: 2026,
      sessionEpoch: 0,
      bundle,
      meta: { year: 2026, employeeName: '跨栏测试', department: '', jobTitle: '' },
    });
    const cat5 = wb0.entityPartition.orderedEntityIds.find(
      (id) => wb0.entityPartition.entitiesById[id].categoryId === 5,
    )!;
    const cat6 = wb0.entityPartition.orderedEntityIds.find(
      (id) => wb0.entityPartition.entitiesById[id].categoryId === 6,
    )!;
    const merged = manualMergeEntities(wb0.entityPartition, [cat5, cat6], bundle, {
      targetCanonicalName: '跨栏合集',
      targetCategoryId: 2, // 纵向项目申报 = 0 天
    });
    const wb = computePartitionWorkbenchBundle({
      accountScope: 'local',
      yearKey: 'year:2026',
      year: 2026,
      sessionEpoch: 0,
      bundle,
      entityPartition: merged.partition,
      meta: { year: 2026, employeeName: '跨栏测试', department: '', jobTitle: '' },
    });
    const docxBytes = await exportFinalizedDocx(wb.finalizedDocument);
    const xml = await (await JSZip.loadAsync(docxBytes)).file('word/document.xml')!.async('string');
    const paras = extractXmlParagraphTexts(xml);
    expect(paras.some((p) => p.includes('纵向项目申报（0天）'))).toBe(false);
    expect(paras.some((p) => p.startsWith('【跨栏合集】'))).toBe(true);
  });

  it('T09 右侧批注栏溯源: 点击 10 月 B8 第 2 条在右侧类 Word 批注栏展示极简 Excel 切片并仅高亮第 2 条，按 Escape 取消后焦点返回原句', async () => {
    const m10 = loadRealFixture(10);
    const bundle = await ingestMonthlyFiles([m10], 2026);
    const wb = computePartitionWorkbenchBundle({
      accountScope: 'local',
      yearKey: 'year:2026',
      year: 2026,
      sessionEpoch: 0,
      bundle,
      meta: { year: 2026, employeeName: '溯源测试', department: '', jobTitle: '' },
    });

    render(
      <WordFinalizeSplitView
        finalized={wb.finalizedDocument}
        sourceSpanIndex={bundle.sourceSpanIndex ?? null}
        workspaceKey="b4-rail"
        onCommitSegmentText={vi.fn()}
        onRestoreSegmentAuto={vi.fn()}
      />,
    );

    const clause2Span = screen.getByRole('button', { name: /TRL评价细则证据核验自动化/ });
    // Tiptap 风格纯内联 <span> 保证窄列自然折行不越界，同时具备完整键盘无障碍语义
    expect(clause2Span.tagName).toBe('SPAN');
    expect(clause2Span.getAttribute('tabindex')).toBe('0');

    clause2Span.focus();
    fireEvent.keyDown(clause2Span, { key: 'Enter', code: 'Enter' });

    expect(screen.queryByRole('dialog')).toBeNull();
    const card = await screen.findByRole('region', { name: '月报 Excel 原文切片' });
    expect(within(card).getByRole('tab', { name: '10月' }).getAttribute('aria-selected')).toBe('true');
    const mark = card.querySelector('mark');
    expect(mark?.textContent).toContain('TRL评价细则证据核验自动化');
    expect(mark?.textContent).not.toContain('TRL/MRL评价系统');

    fireEvent.keyDown(window, { key: 'Escape' });
    await waitFor(() => expect(screen.queryByRole('region', { name: '月报 Excel 原文切片' })).toBeNull());
    expect(document.activeElement).toBe(clause2Span);
  });

  it('T09 重复文本独立溯源: 4 个月完全相同文本在合并后点击各分句均精准定位各自月份与单元格', async () => {
    const files = await Promise.all(
      [1, 2, 3, 4].map((m) =>
        buildMonthlyXlsx({
          month: m,
          rows: { 6: { text: '(1) 例行巡检记录', days: 1 } },
        }),
      ),
    );
    const bundle = await ingestMonthlyFiles(files, 2026);
    const wb0 = computePartitionWorkbenchBundle({
      accountScope: 'local',
      yearKey: 'year:2026',
      year: 2026,
      sessionEpoch: 0,
      bundle,
      meta: { year: 2026, employeeName: '重复测试', department: '', jobTitle: '' },
    });
    const merged = manualMergeEntities(
      wb0.entityPartition,
      wb0.entityPartition.orderedEntityIds,
      bundle,
      { targetCanonicalName: '巡检合集', targetCategoryId: 6 },
    );
    const wb = computePartitionWorkbenchBundle({
      accountScope: 'local',
      yearKey: 'year:2026',
      year: 2026,
      sessionEpoch: 0,
      bundle,
      entityPartition: merged.partition,
      meta: { year: 2026, employeeName: '重复测试', department: '', jobTitle: '' },
    });

    const seg = wb.finalizedDocument.categories[6].segments[0];
    expect(seg.renderedFullText).toBe('【巡检合集】例行巡检记录；例行巡检记录；例行巡检记录；例行巡检记录。');
    expect(seg.clauses).toHaveLength(4);

    render(
      <WordFinalizeSplitView
        finalized={wb.finalizedDocument}
        sourceSpanIndex={bundle.sourceSpanIndex ?? null}
        workspaceKey="b4-dup4"
        canUndo={false}
        canRedo={false}
        onCommitSegmentText={vi.fn()}
        onRestoreSegmentAuto={vi.fn()}
        onApplyOrphanDraft={vi.fn()}
        onUndo={vi.fn()}
        onBackToStep2={vi.fn()}
        onExportDocx={vi.fn()}
        onConfirmFinalizePpt={vi.fn()}
      />,
    );

    const buttons = screen.getAllByRole('button', { name: '例行巡检记录' });
    expect(buttons).toHaveLength(4);
    for (let i = 0; i < 4; i += 1) {
      fireEvent.click(buttons[i]);
      const card = await screen.findByRole('region', { name: '月报 Excel 原文切片' });
      expect(card.getAttribute('data-source-filename')).toBe(`m${i + 1}.xlsx`);
      expect(within(card).getByRole('tab', { name: `${i + 1}月` }).getAttribute('aria-selected')).toBe('true');
      fireEvent.keyDown(window, { key: 'Escape' });
      await waitFor(() => expect(screen.queryByRole('region', { name: '月报 Excel 原文切片' })).toBeNull());
    }
  });

  it('T09/T10 换行与模板保真: 2 月 B5 内换行输出 w:br，且 DOCX 保持 11906x16838/32x10/8666/27段封面/仿宋四号/2字缩进', async () => {
    const m02 = loadRealFixture(2);
    const bundle = await ingestMonthlyFiles([m02], 2026);
    const wb = computePartitionWorkbenchBundle({
      accountScope: 'local',
      yearKey: 'year:2026',
      year: 2026,
      sessionEpoch: 0,
      bundle,
      meta: { year: 2026, employeeName: '模板核验', department: '', jobTitle: '' },
    });
    const docxBytes = await exportFinalizedDocx(wb.finalizedDocument);
    const zip = await JSZip.loadAsync(docxBytes);
    const xml = await zip.file('word/document.xml')!.async('string');

    // 内换行保留为 <w:br/>
    expect(xml).toContain('<w:br/>');
    // A4 与网格尺寸
    expect(xml).toMatch(/w:pgSz[^>]*w:w="11906"[^>]*w:h="16838"/);
    const gridCols = xml.match(/<w:gridCol\s[^>]*\/>/g) ?? [];
    expect(gridCols).toHaveLength(10);
    const gridSum = gridCols.reduce((acc, g) => acc + Number(g.match(/w:w="(\d+)"/)?.[1] ?? 0), 0);
    expect(gridSum).toBe(8666);
    // 主表 32 行
    const tblStart = xml.indexOf('<w:tbl>');
    const tblEnd = xml.lastIndexOf('</w:tbl>');
    const tblXml = xml.slice(tblStart, tblEnd);
    const topRows = tblXml.match(/<w:tr[\s>]/g) ?? [];
    expect(topRows).toHaveLength(32);
    // 封面段落数 = 27（tbl 之前的顶层 w:p）
    const coverParas = xml.slice(0, tblStart).match(/<w:p[\s>]/g) ?? [];
    expect(coverParas).toHaveLength(27);
    // 仿宋四号 (sz=28) 与首行缩进
    expect(xml).toContain('w:val="28"');
    expect(xml).toContain('w:firstLineChars="200"');
    // 零模板个人信息与零图片
    expect(xml).not.toContain('\u9648\u5b9e');
    expect(Object.keys(zip.files).filter((k) => k.startsWith('word/media/'))).toHaveLength(0);
  });
});
