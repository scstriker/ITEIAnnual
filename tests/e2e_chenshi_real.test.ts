import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import { ITEI_CATEGORIES } from '../src/core/contract';
import { generateChenshiRealSample } from '../scripts/generate-chenshi-2026-bundle';

describe('End-to-End Real Chen Shi 2026 (M01..M10) Triple-Format Parity Gate', () => {
  it('reconciles 10 real monthly workbooks + 2025 baseline DOCX into 100% arithmetically & semantically synchronized XLSX, clean DOCX, track-changes DOCX and PPTX', async () => {
    const outDir = fs.mkdtempSync(path.join(os.tmpdir(), 'itei-e2e-real-'));
    const { state, paths, sizes } = await generateChenshiRealSample(outDir);
    const { ledger } = state;

    // 1. 基线与元数据验证
    expect(ledger.meta.employeeName).toBe('陈实');
    expect(ledger.meta.department).toBe('传感与仪器中心');
    expect(ledger.meta.jobTitle).toBe('工程师');
    expect(ledger.coveredMonths).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10]);
    expect(ledger.missingMonths).toEqual([11, 12]);

    // 2. 严格工时守恒不变量：全年总工时 === 8大类核定工时之和
    const sumCatDays = ITEI_CATEGORIES.reduce(
      (acc, c) => acc + ledger.categories[c.id].reconciledDays,
      0
    );
    expect(Math.abs(ledger.totalAnnualDays - sumCatDays)).toBeLessThan(1e-6);
    expect(ledger.totalAnnualDays).toBeGreaterThan(225); // 修正7月漏计7天与10月漏计1天后高于原始账面225天

    // 3. 四个物理文件均成功写出且体积合理
    expect(sizes.xlsx).toBeGreaterThan(10_000);
    expect(sizes.cleanDocx).toBeGreaterThan(8_000);
    expect(sizes.trackDocx).toBeGreaterThan(sizes.cleanDocx);
    expect(sizes.pptx).toBeGreaterThan(50_000);

    // 4. 校验 XLSX 与 Ledger 数值 100% 同步
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(paths.xlsx);
    expect(wb.worksheets.map((w) => w.name)).toEqual([
      '年度工作分类汇总',
      '项目全周期演进矩阵',
      '标志性成果与项目台账',
      '工时审计与消歧溯源日志',
    ]);
    const ws1 = wb.getWorksheet('年度工作分类汇总')!;
    const totalFormulaCell = ws1.getCell('E11').value as { formula?: string; result?: number };
    expect(totalFormulaCell.formula).toBe('SUM(E3:E10)');
    expect(Number(totalFormulaCell.result)).toBeCloseTo(ledger.totalAnnualDays, 4);

    // 5. 校验清稿 DOCX 与修订版 DOCX 的文本、总天数及无 13.5pt 污染
    const cleanZip = await JSZip.loadAsync(fs.readFileSync(paths.cleanDocx));
    const cleanXml = await cleanZip.file('word/document.xml')!.async('string');
    expect(cleanXml).toContain('仪综所2026年度');
    expect(cleanXml).toContain('陈实');
    expect(cleanXml).toContain(`${ledger.totalAnnualDays}`);
    expect(cleanXml).not.toContain('1F2329');
    expect(cleanXml).not.toContain('w:sz w:val="27"');

    const trackZip = await JSZip.loadAsync(fs.readFileSync(paths.trackDocx));
    const trackXml = await trackZip.file('word/document.xml')!.async('string');
    const commentsXml = await trackZip.file('word/comments.xml')!.async('string');
    expect(trackXml).toContain('<w:ins ');
    expect(trackXml).toContain('<w:del ');
    expect(trackXml).toContain('<w:delText');
    expect(commentsXml).toContain('<w:comment ');

    // 6. 校验 PPTX 与 Ledger 总天数及项目名称一致
    const pptZip = await JSZip.loadAsync(fs.readFileSync(paths.pptx));
    const slideFiles = Object.keys(pptZip.files).filter((k) => /^ppt\/slides\/slide\d+\.xml$/.test(k));
    expect(slideFiles.length).toBeGreaterThanOrEqual(7);
    const allSlidesXml = (
      await Promise.all(slideFiles.map((k) => pptZip.file(k)!.async('string')))
    ).join('\n');
    expect(allSlidesXml).toContain('陈实');
    expect(allSlidesXml).toContain(`${ledger.totalAnnualDays}`);
    expect(allSlidesXml).toContain('MDES');
  });
});
