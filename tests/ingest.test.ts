import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import type { MonthlyFileInput, MonthlyReportParsed } from '../src/core/contract';
import { loadBuiltinDemoMonthlyFiles } from '../src/core/demoDataset';
import {
  assembleIngestionBundleFromReports,
  computeFileBufferHash,
  deduplicateReportsByFileHash,
  formatNormalizedReportDisplayName,
  hasExplicitReportYear,
  ingestMonthlyFiles,
  isDistinctRealDisplayName,
  isPlaceholderEmployeeName,
  parseMonthlyWorkbook,
  parseStrictBatchFilename,
  partitionReportsByEmployeeYear,
  rebindParsedReportMonth,
} from '../src/core/ingest';
import { buildMonthlyWorkbookFromOnlineDraft } from '../src/core/manualEntry';
import { runAnnualSynthesisPipeline } from '../src/core/pipeline';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const FIXTURES_DIR = path.join(__dirname, 'fixtures');

function loadFixture(month: number, asArrayBuffer = false): MonthlyFileInput {
  const mm = String(month).padStart(2, '0');
  const filename = `monthly_${mm}.xlsx`;
  const nodeBuf = fs.readFileSync(path.join(FIXTURES_DIR, filename));
  if (asArrayBuffer) {
    const ab = nodeBuf.buffer.slice(
      nodeBuf.byteOffset,
      nodeBuf.byteOffset + nodeBuf.byteLength
    ) as ArrayBuffer;
    return { filename, buffer: ab };
  }
  return { filename, buffer: new Uint8Array(nodeBuf) };
}

describe('src/core/ingest.ts — Real Fixtures & Dirty-Spreadsheet Hygiene (AC-001, AC-002)', () => {
  it('AC-001: ingests out-of-order Chen Shi 2026 months 1..10, recovers missing A2 names, reports missing [11, 12], and extracts Sheet2 23球管可靠性 despite broken banner', async () => {
    const shuffledMonths = [7, 2, 10, 1, 9, 4, 6, 3, 8, 5];
    const inputs: MonthlyFileInput[] = shuffledMonths.map((m, idx) =>
      loadFixture(m, idx % 2 === 0)
    );

    const bundle = await ingestMonthlyFiles(inputs);

    expect(bundle.year).toBe(2026);
    expect(bundle.employeeName).toBe('陈实');
    expect(bundle.coveredMonths).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10]);
    expect(bundle.missingMonths).toEqual([11, 12]);
    expect(bundle.reports.map((r) => r.month)).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10]);

    // Missing months anomaly emitted
    expect(bundle.allAnomalies.some((a) => a.type === 'MISSING_MONTHS')).toBe(true);

    // Months 1..4 had blank A2 ("姓名：") -> auto-filled as "陈实" + info anomaly MISSING_EMPLOYEE_NAME
    for (const m of [1, 2, 3, 4]) {
      const rep = bundle.reports.find((r) => r.month === m)!;
      expect(rep.employeeName).toBe('陈实');
      const missingNameAnomaly = rep.anomalies.find((a) => a.type === 'MISSING_EMPLOYEE_NAME');
      expect(missingNameAnomaly).toBeDefined();
      expect(missingNameAnomaly?.severity).toBe('info');
    }

    // Months 5..10 had "姓名：陈实" in A2 -> no MISSING_EMPLOYEE_NAME
    for (const m of [5, 6, 7, 8, 9, 10]) {
      const rep = bundle.reports.find((r) => r.month === m)!;
      expect(rep.employeeName).toBe('陈实');
      expect(rep.anomalies.some((a) => a.type === 'MISSING_EMPLOYEE_NAME')).toBe(false);
    }

    // Month 1 cross-year period "2025年12月26日-2026年1月25日" -> month 1, yearHint 2026
    const m01 = bundle.reports[0];
    expect(m01.month).toBe(1);
    expect(m01.yearHint).toBe(2026);
    expect(m01.periodText).toContain('2025年12月26日-2026年1月25日');
    // RichText cells in M01 B8 and B10 parsed accurately
    const m01Cat6 = m01.actualItems.filter((i) => i.categoryId === 6);
    expect(m01Cat6).toHaveLength(2);
    expect(m01Cat6[0].itemizedDays).toBe(5.5);
    expect(m01Cat6[1].itemizedDays).toBe(4);
    expect(m01.reportedTotalDays).toBe(28.5);
    expect(m01.computedCategorySumDays).toBe(28.5);

    // Stale 2025 date on Sheet 2 row 1 in months 1 and 2
    expect(m01.anomalies.some((a) => a.type === 'STALE_SHEET2_DATE')).toBe(true);
    const m02 = bundle.reports[1];
    expect(m02.anomalies.some((a) => a.type === 'STALE_SHEET2_DATE')).toBe(true);

    // Multi-line single item in M02 B5 ("(1) 完成7个可靠性设计报告：...") preserved as 1 item
    const m02Cat3 = m02.actualItems.filter((i) => i.categoryId === 3);
    expect(m02Cat3).toHaveLength(1);
    expect(m02Cat3[0].cleanedText).toContain('完成7个可靠性设计报告');
    expect(m02Cat3[0].cleanedText).toContain('医用呼吸机可靠性设计研究报告');

    // Plan items strictly labeled section === 'plan' (e.g. M03 B18 "ITEIResearch平台")
    const m03 = bundle.reports[2];
    expect(m03.hasFormulaOnTotal).toBe(true);
    expect(m03.reportedTotalDays).toBe(27.5);
    expect(m03.planItems.every((p) => p.section === 'plan')).toBe(true);
    expect(m03.planItems.some((p) => p.cleanedText.includes('ITEIResearch平台'))).toBe(true);
    expect(m03.actualItems.some((a) => a.cleanedText.includes('ITEIResearch平台'))).toBe(false);

    // Months 8..10 Sheet 2 have shifted row-13 "测业转化" banner (BROKEN_SHEET2_BANNER) yet still extract "23球管可靠性"
    for (const m of [8, 9, 10]) {
      const rep = bundle.reports.find((r) => r.month === m)!;
      expect(rep.anomalies.some((a) => a.type === 'BROKEN_SHEET2_BANNER')).toBe(true);
      expect(
        rep.projectRows.some(
          (row) => row.tableType === 'longitudinal' && row.name === '23球管可靠性'
        )
      ).toBe(true);
    }
  });

  it('AC-002: detects HOURS_MISMATCH (M06 B8 5!=7, M07 B8 12!=5, M10 B9 2!=1), PHANTOM_HOURS (M09 B10 2d), and TRUNCATED_FRAGMENT (M07 B7 "(1) 原子级")', async () => {
    const m06 = await parseMonthlyWorkbook(loadFixture(6));
    const m06Mismatch = m06.anomalies.find(
      (a) => a.type === 'HOURS_MISMATCH' && a.cellRef === 'B8'
    );
    expect(m06Mismatch).toBeDefined();
    expect(m06Mismatch?.categoryId).toBe(6);
    expect(m06Mismatch?.itemizedSumDays).toBe(5);
    expect(m06Mismatch?.cellDays).toBe(7);
    expect(m06Mismatch?.recommendedDays).toBe(7);

    const m07 = await parseMonthlyWorkbook(loadFixture(7));
    const m07Mismatch = m07.anomalies.find(
      (a) => a.type === 'HOURS_MISMATCH' && a.cellRef === 'B8'
    );
    expect(m07Mismatch).toBeDefined();
    expect(m07Mismatch?.categoryId).toBe(6);
    expect(m07Mismatch?.itemizedSumDays).toBe(12);
    expect(m07Mismatch?.cellDays).toBe(5);
    expect(m07Mismatch?.recommendedDays).toBe(12);

    // M07 B7 truncated fragment "(1) 原子级"
    const m07Cat5Items = m07.actualItems.filter((i) => i.categoryId === 5);
    expect(m07Cat5Items).toHaveLength(1);
    expect(m07Cat5Items[0].rawText).toBe('(1) 原子级');
    expect(m07Cat5Items[0].cleanedText).toBe('原子级');
    expect(m07Cat5Items[0].isTruncatedFragment).toBe(true);
    const m07Frag = m07.anomalies.find((a) => a.type === 'TRUNCATED_FRAGMENT');
    expect(m07Frag).toBeDefined();
    expect(m07Frag?.cellRef).toBe('B7');
    expect(m07Frag?.spanId).toBe(m07Cat5Items[0].spanId);

    // M09 B10 phantom hours (empty text after "8. 其他" header, C10 = 2)
    const m09 = await parseMonthlyWorkbook(loadFixture(9));
    expect(m09.actualItems.filter((i) => i.categoryId === 8)).toHaveLength(0);
    expect(m09.categoryActualDays[8]).toBe(2);
    const m09Phantom = m09.anomalies.find((a) => a.type === 'PHANTOM_HOURS');
    expect(m09Phantom).toBeDefined();
    expect(m09Phantom?.cellRef).toBe('B10');
    expect(m09Phantom?.categoryId).toBe(8);
    expect(m09Phantom?.cellDays).toBe(2);

    // M10 B9 hours mismatch (2 != 1)
    const m10 = await parseMonthlyWorkbook(loadFixture(10));
    const m10Mismatch = m10.anomalies.find(
      (a) => a.type === 'HOURS_MISMATCH' && a.cellRef === 'B9'
    );
    expect(m10Mismatch).toBeDefined();
    expect(m10Mismatch?.categoryId).toBe(7);
    expect(m10Mismatch?.itemizedSumDays).toBe(2);
    expect(m10Mismatch?.cellDays).toBe(1);
    expect(m10Mismatch?.recommendedDays).toBe(2);
  });

  it('handles duplicate month uploads with DUPLICATE_MONTH_OVERRIDDEN where later input wins', async () => {
    const firstM06 = loadFixture(6);

    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(firstM06.buffer as any);
    wb.worksheets[0].getCell('C8').value = 5;
    wb.worksheets[0].getCell('C11').value = { formula: 'SUM(C3:C10)', result: 23 };
    const updatedBuf = new Uint8Array(await wb.xlsx.writeBuffer());

    const bundle = await ingestMonthlyFiles([
      loadFixture(5),
      firstM06,
      { filename: '传感与仪器中心-陈实-6月-修订版.xlsx', buffer: updatedBuf },
    ]);

    expect(bundle.coveredMonths).toEqual([5, 6]);
    expect(bundle.reports).toHaveLength(2);
    const finalM06 = bundle.reports.find((r) => r.month === 6)!;
    expect(finalM06.filename).toBe('传感与仪器中心-陈实-6月-修订版.xlsx');
    expect(finalM06.categoryActualDays[6]).toBe(5);
    expect(finalM06.anomalies.some((a) => a.type === 'HOURS_MISMATCH')).toBe(false);

    const dupAnomaly = bundle.allAnomalies.find((a) => a.type === 'DUPLICATE_MONTH_OVERRIDDEN');
    expect(dupAnomaly).toBeDefined();
    expect(dupAnomaly?.month).toBe(6);
  });

  it('handles synthetic edge cases: filename month/name fallback, FORMULA_HARDCODE_DIFF, diverse workdays/titles, and Sheet2/Sheet3 rows', async () => {
    const wb = new ExcelJS.Workbook();
    const ws1 = wb.addWorksheet('Sheet1');
    ws1.getCell('A1').value = '传感与仪器中心员工月工作考评表';
    ws1.getCell('A2').value = '姓名：';

    ws1.getCell('B3').value =
      '1. 纵向项目执行\n（1）【22超声】完成测试大纲编制 —2\n（2）【23球管】完成可靠性建模 -3.5';
    ws1.getCell('C3').value = 5.5;

    ws1.getCell('B5').value =
      '3. 横向项目执行\n1. [光子CT专题报告] 完成核心调研 - 2天\n2. 传感器封测咨询：交付初稿（3天）';
    ws1.getCell('C5').value = 5;

    ws1.getCell('B9').value =
      '7. 标准化工作\n修订《医用传感器通用规范》征求意见稿 - 1.5\n参加标委会年度审定会议 - 1';
    ws1.getCell('C9').value = 2.5;

    ws1.getCell('B10').value = '';
    ws1.getCell('C10').value = 1;

    ws1.getCell('C11').value = 20;

    const ws2 = wb.addWorksheet('项目情况表');
    ws2.getCell('B1').value = '项目情况表\n2025年6月26日-2025年7月25日';
    ws2.getCell('A2').value = '纵向项目';
    ws2.getCell('A3').value = '序号';
    ws2.getCell('B3').value = '项目名称';
    ws2.getCell('A4').value = 1;
    ws2.getCell('B4').value = '22超声';
    ws2.getCell('C4').value = '国家重点研发计划';
    ws2.getCell('D4').value = 120;
    ws2.getCell('E4').value = 60;

    ws2.getCell('A6').value = '横向项目';
    ws2.getCell('A7').value = '序号';
    ws2.getCell('B7').value = '项目（合同）名称';
    ws2.getCell('A8').value = 1;
    ws2.getCell('B8').value = '光子CT专题咨询';
    ws2.getCell('C8').value = '委托开发';
    ws2.getCell('D8').value = 35.5;
    ws2.getCell('E8').value = 20;

    ws2.getCell('A10').value = '产业转化';
    ws2.getCell('A11').value = '序号';
    ws2.getCell('B11').value = '项目（合同）名称';
    ws2.getCell('A12').value = 1;
    ws2.getCell('B12').value = 'MEMS压力模组转化';
    ws2.getCell('C12').value = '成果转化';
    ws2.getCell('D12').value = 50;
    ws2.getCell('E12').value = 50;

    const ws3 = wb.addWorksheet('知识产权');
    ws3.getCell('A2').value = '序号';
    ws3.getCell('B2').value = '论文/专著名称';
    ws3.getCell('A4').value = 1;
    ws3.getCell('B4').value = '一种医用球管寿命预测方法';
    ws3.getCell('C4').value = '仪器仪表学报';
    ws3.getCell('D4').value = '2026年第7期';
    ws3.getCell('E4').value = '李四, 张三';
    ws3.getCell('F4').value = '1';
    ws3.getCell('G4').value = 'ZL202610001234.5';

    const rawBuffer = await wb.xlsx.writeBuffer();
    const u8 = new Uint8Array(rawBuffer as ArrayBuffer);
    const arrayBuffer = u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength) as ArrayBuffer;

    const parsed = await parseMonthlyWorkbook({
      filename: '传感与仪器中心-李四-7月.xlsx',
      buffer: arrayBuffer,
    });

    expect(parsed.month).toBe(7);
    expect(parsed.yearHint).toBe(2026);
    expect(parsed.employeeName).toBe('李四');
    expect(parsed.anomalies.some((a) => a.type === 'MISSING_EMPLOYEE_NAME')).toBe(true);
    expect(parsed.anomalies.some((a) => a.type === 'FORMULA_HARDCODE_DIFF')).toBe(true);
    expect(parsed.anomalies.some((a) => a.type === 'PHANTOM_HOURS')).toBe(true);
    expect(parsed.anomalies.some((a) => a.type === 'STALE_SHEET2_DATE')).toBe(true);

    expect(parsed.computedCategorySumDays).toBe(14);
    expect(parsed.reportedTotalDays).toBe(20);

    const cat1 = parsed.actualItems.filter((i) => i.categoryId === 1);
    expect(cat1).toHaveLength(2);
    expect(cat1[0].extractedTitleHint).toBe('22超声');
    expect(cat1[0].itemizedDays).toBe(2);
    expect(cat1[0].cleanedText).toBe('【22超声】完成测试大纲编制');
    expect(cat1[1].extractedTitleHint).toBe('23球管');
    expect(cat1[1].itemizedDays).toBe(3.5);

    const cat3 = parsed.actualItems.filter((i) => i.categoryId === 3);
    expect(cat3).toHaveLength(2);
    expect(cat3[0].extractedTitleHint).toBe('光子CT专题报告');
    expect(cat3[0].itemizedDays).toBe(2);
    expect(cat3[1].extractedTitleHint).toBe('传感器封测咨询');
    expect(cat3[1].itemizedDays).toBe(3);

    const cat7 = parsed.actualItems.filter((i) => i.categoryId === 7);
    expect(cat7).toHaveLength(2);
    expect(cat7[0].extractedTitleHint).toBe('医用传感器通用规范');
    expect(cat7[0].itemizedDays).toBe(1.5);
    expect(cat7[1].itemizedDays).toBe(1);

    expect(parsed.projectRows).toHaveLength(3);
    expect(parsed.projectRows.map((p) => p.tableType)).toEqual([
      'longitudinal',
      'horizontal',
      'industrialization',
    ]);
    expect(parsed.projectRows[1]).toMatchObject({
      month: 7,
      tableType: 'horizontal',
      name: '光子CT专题咨询',
      projectTypeOrSource: '委托开发',
      contractAmountWan: 35.5,
      receivedAmountWan: 20,
    });

    expect(parsed.ipRows).toHaveLength(1);
    expect(parsed.ipRows[0]).toMatchObject({
      month: 7,
      title: '一种医用球管寿命预测方法',
      venue: '仪器仪表学报',
      issue: '2026年第7期',
      authors: '李四, 张三',
      rank: '1',
      grantNo: 'ZL202610001234.5',
    });
  });

  it('Link-P0-02 (employee isolation): rejects mixing陈实 and 李春霞 in ingestMonthlyFiles while partitionReportsByEmployeeYear separates them cleanly', async () => {
    expect(isPlaceholderEmployeeName('')).toBe(true);
    expect(isPlaceholderEmployeeName('  ')).toBe(true);
    expect(isPlaceholderEmployeeName(null)).toBe(true);
    expect(isPlaceholderEmployeeName(undefined)).toBe(true);
    for (const placeholder of ['未知姓名', '考核人', '待填姓名', '未填姓名', '员工']) {
      expect(isPlaceholderEmployeeName(placeholder)).toBe(true);
    }
    expect(isPlaceholderEmployeeName('陈实')).toBe(false);
    expect(isPlaceholderEmployeeName('李春霞')).toBe(false);
    expect(isPlaceholderEmployeeName('林远航')).toBe(false);

    const chenShiM07 = loadFixture(7);
    const liChunxiaM11 = await buildMonthlyWorkbookFromOnlineDraft({
      year: 2026,
      month: 11,
      employeeName: '李春霞',
      entries: {
        1: { content: '【25柔性传感器】完成低温漂移标定试验 - 10', days: 10 },
      },
    });
    const liChunxiaSameMonth07 = await buildMonthlyWorkbookFromOnlineDraft({
      year: 2026,
      month: 7,
      employeeName: '李春霞',
      entries: {
        1: { content: '【25柔性传感器】完成样片封装测试 - 9', days: 9 },
      },
    });

    await expect(ingestMonthlyFiles([chenShiM07, liChunxiaM11])).rejects.toThrow(
      /检测到不同人员的月报混入.*陈实.*李春霞/
    );
    // Same-month cross-person collision must ALSO be rejected rather than silently overwritten
    await expect(ingestMonthlyFiles([chenShiM07, liChunxiaSameMonth07])).rejects.toThrow(
      /检测到不同人员的月报混入.*陈实.*李春霞/
    );

    const parsedReports = await Promise.all([
      parseMonthlyWorkbook(chenShiM07),
      parseMonthlyWorkbook(liChunxiaM11),
    ]);
    const partitions = partitionReportsByEmployeeYear(parsedReports);
    expect(partitions).toHaveLength(2);
    expect(partitions.map((p) => p.key)).toEqual(['陈实::2026', '李春霞::2026']);
    expect(partitions[0].reports.map((r) => r.month)).toEqual([7]);
    expect(partitions[1].reports.map((r) => r.month)).toEqual([11]);

    const bundleChen = assembleIngestionBundleFromReports(partitions[0].reports, {
      targetYear: partitions[0].year,
    });
    const bundleLi = assembleIngestionBundleFromReports(partitions[1].reports, {
      targetYear: partitions[1].year,
    });
    expect(bundleChen.employeeName).toBe('陈实');
    expect(bundleLi.employeeName).toBe('李春霞');
  });

  it('Link-P0-02 (year isolation): rejects mixing 2025 and 2026 explicit years while allowing yearless workbooks to adopt targetYear and partitioning mixed years cleanly', async () => {
    const chen2025M06 = await buildMonthlyWorkbookFromOnlineDraft({
      year: 2025,
      month: 6,
      employeeName: '陈实',
      entries: {
        6: { content: '完成实验室设备年度校准台账归档 - 12', days: 12 },
      },
    });
    const chen2026M07 = loadFixture(7);

    await expect(ingestMonthlyFiles([chen2025M06, chen2026M07])).rejects.toThrow(
      /检测到不同年度的月报混入.*2025年.*2026年/
    );
    await expect(ingestMonthlyFiles([chen2025M06], 2026)).rejects.toThrow(
      /2025年.*2026年/
    );

    // Yearless workbook (no 20xx in A1 or filename) adopts explicit batch year / targetYear without false conflict
    const yearlessWb = new ExcelJS.Workbook();
    const ws = yearlessWb.addWorksheet('Sheet1');
    ws.getCell('A1').value = '传感与仪器中心员工月工作考评表';
    ws.getCell('A2').value = '姓名：李四';
    ws.getCell('B3').value = '1. 纵向项目执行\n完成样机联调测试 - 8';
    ws.getCell('C3').value = 8;
    ws.getCell('C11').value = 8;
    const yearlessBuf = new Uint8Array((await yearlessWb.xlsx.writeBuffer()) as ArrayBuffer);
    const yearlessBundle = await ingestMonthlyFiles(
      [{ filename: '传感与仪器中心-李四-7月.xlsx', buffer: yearlessBuf }],
      2025
    );
    expect(yearlessBundle.year).toBe(2025);
    expect(yearlessBundle.reports[0].yearHint).toBe(2025);

    const parsedMixedYears = await Promise.all([
      parseMonthlyWorkbook(chen2025M06),
      parseMonthlyWorkbook(chen2026M07),
    ]);
    const partitions = partitionReportsByEmployeeYear(parsedMixedYears);
    expect(partitions).toHaveLength(2);
    expect(partitions.map((p) => p.key)).toEqual(['陈实::2025', '陈实::2026']);
    expect(partitions[0].year).toBe(2025);
    expect(partitions[0].reports.map((r) => r.month)).toEqual([6]);
    expect(partitions[1].year).toBe(2026);
    expect(partitions[1].reports.map((r) => r.month)).toEqual([7]);
  });

  it('PR-P1-2: deduplicates strictly by parsed sheet header month rather than filename month ("7月考评表.xlsx" + "7月考评表_副本.xlsx" with A1=7月 and A1=8月 both survive)', async () => {
    async function makeHeaderWorkbook(filename: string, headerText: string, content: string): Promise<MonthlyFileInput> {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('林远航');
      ws.getCell('A1').value = headerText;
      ws.getCell('A2').value = '姓名：林远航';
      ws.getCell('B3').value = `1. 纵向项目执行\n${content} - 10`;
      ws.getCell('C3').value = 10;
      ws.getCell('C11').value = 10;
      const raw = await wb.xlsx.writeBuffer();
      return { filename, buffer: new Uint8Array(raw as ArrayBuffer) };
    }

    const julyFile = await makeHeaderWorkbook(
      '7月考评表.xlsx',
      '2026年7月工作考评表',
      '【24工业MEMS】完成 7 月高温老化采样'
    );
    const augustMisnamedAsJulyCopy = await makeHeaderWorkbook(
      '7月考评表_副本.xlsx',
      '2026年8月工作考评表',
      '【24工业MEMS】完成 8 月寿命退化曲线拟合'
    );

    const bundle = await ingestMonthlyFiles([julyFile, augustMisnamedAsJulyCopy]);
    expect(bundle.coveredMonths).toEqual([7, 8]);
    expect(bundle.reports).toHaveLength(2);
    expect(bundle.reports[0].month).toBe(7);
    expect(bundle.reports[0].filename).toBe('7月考评表.xlsx');
    expect(bundle.reports[1].month).toBe(8);
    expect(bundle.reports[1].filename).toBe('7月考评表_副本.xlsx');
    expect(bundle.allAnomalies.some((a) => a.type === 'DUPLICATE_MONTH_OVERRIDDEN')).toBe(false);
  });

  it('PR-P1-1: preserves snapshot-restored seedReports (months 1..10) when appending month 11 in ingestMonthlyFiles and runAnnualSynthesisPipeline', async () => {
    const demoFilesM01ToM10 = await loadBuiltinDemoMonthlyFiles();
    const initialBundle = await ingestMonthlyFiles(demoFilesM01ToM10);
    expect(initialBundle.coveredMonths).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10]);

    // Simulate JSON serialization/deserialization from a v2 workspace snapshot
    const restoredSeedReports = JSON.parse(
      JSON.stringify(initialBundle.reports)
    ) as MonthlyReportParsed[];

    const month11Input = await buildMonthlyWorkbookFromOnlineDraft({
      year: 2026,
      month: 11,
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】完成课题结题验收材料装订与归档 - 10', days: 10 },
        6: { content: '传感器可靠性数据平台（SRDP）v1.3 年度运维巡检 - 8', days: 8 },
      },
    });

    const mergedBundle = await ingestMonthlyFiles([month11Input], undefined, {
      seedReports: restoredSeedReports,
    });
    expect(mergedBundle.employeeName).toBe('林远航');
    expect(mergedBundle.year).toBe(2026);
    expect(mergedBundle.coveredMonths).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11]);
    expect(mergedBundle.missingMonths).toEqual([12]);

    const pipelineState = await runAnnualSynthesisPipeline({
      monthlyFiles: [month11Input],
      seedReports: restoredSeedReports,
      metaOverrides: {
        year: undefined,
      },
    });
    expect(pipelineState.bundle.coveredMonths).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11]);
    expect(pipelineState.ledger.coveredMonths).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11]);
    expect(pipelineState.resolvedMeta.employeeName).toBe('林远航');
    expect(pipelineState.resolvedMeta.year).toBe(2026);
  });

  it('P0-01: loadBuiltinDemoMonthlyFiles generates 10 purely synthetic workbooks for 林远航 with zero real employee data', async () => {
    const demoSource = fs.readFileSync(
      path.join(__dirname, '..', 'src', 'core', 'demoDataset.ts'),
      'utf8'
    );
    expect(demoSource).not.toMatch(/陈实|李春霞|23球管|光子CT|ITEIResearch/);

    const demoFiles = await loadBuiltinDemoMonthlyFiles();
    expect(demoFiles).toHaveLength(10);

    const bundle = await ingestMonthlyFiles(demoFiles);
    expect(bundle.employeeName).toBe('林远航');
    expect(bundle.year).toBe(2026);
    expect(bundle.coveredMonths).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10]);

    const serialized = JSON.stringify(bundle);
    expect(serialized).toContain('林远航');
    expect(serialized).not.toMatch(/陈实|李春霞|23球管|光子CT/);
  });

  it('P1 #1 (hash-only dedup): computes exact SHA-256 fileHash and rejects duplicate identical-byte workbooks across different filenames or targetMonth slots without doubling workdays', async () => {
    // 1. Cross-check pure-TS SHA-256 against node:crypto on edge lengths & ArrayBuffer/Uint8Array slices
    const vectors: Uint8Array[] = [
      new Uint8Array(0),
      new TextEncoder().encode('abc'),
      new Uint8Array(55).fill(0x61),
      new Uint8Array(56).fill(0x62),
      new Uint8Array(63).fill(0x63),
      new Uint8Array(64).fill(0x64),
      new Uint8Array(65).fill(0x65),
      new Uint8Array(128).map((_, idx) => idx & 0xff),
    ];
    for (const vec of vectors) {
      const expected = crypto.createHash('sha256').update(vec).digest('hex');
      expect(computeFileBufferHash(vec)).toBe(expected);
      const ab = vec.buffer.slice(vec.byteOffset, vec.byteOffset + vec.byteLength) as ArrayBuffer;
      expect(computeFileBufferHash(ab)).toBe(expected);
    }
    // Non-zero byteOffset Uint8Array view
    const padded = new Uint8Array([0x99, 0x88, 0x61, 0x62, 0x63, 0x77]);
    const subView = padded.subarray(2, 5);
    expect(computeFileBufferHash(subView)).toBe(
      crypto.createHash('sha256').update(Buffer.from('abc')).digest('hex')
    );

    // 2. Identical workbook uploaded twice under different filenames or different targetMonth slots
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('林远航');
    ws.getCell('A1').value = '传感与仪器中心员工月工作考评表';
    ws.getCell('A2').value = '姓名：林远航';
    ws.getCell('B3').value = '1. 纵向项目执行\n【24工业MEMS】完成高温振动试验 - 12';
    ws.getCell('C3').value = 12;
    ws.getCell('C11').value = 12;
    const rawBuf = new Uint8Array((await wb.xlsx.writeBuffer()) as ArrayBuffer);
    const expectedHash = crypto.createHash('sha256').update(rawBuf).digest('hex');

    const copyA: MonthlyFileInput = {
      filename: '林远航-7月.xlsx',
      buffer: rawBuf,
    };
    const copyB: MonthlyFileInput = {
      filename: '林远航-8月.xlsx',
      buffer: rawBuf.slice(),
    };
    const copySlot9: MonthlyFileInput = {
      filename: '月度考评表.xlsx',
      buffer: rawBuf.slice(),
      targetMonth: 9,
    };

    const parsedA = await parseMonthlyWorkbook(copyA);
    const parsedB = await parseMonthlyWorkbook(copyB);
    const parsedSlot9 = await parseMonthlyWorkbook(copySlot9);
    expect(parsedA.fileHash).toBe(expectedHash);
    expect(parsedB.fileHash).toBe(expectedHash);
    expect(parsedSlot9.fileHash).toBe(expectedHash);

    const legacyWithoutHash: MonthlyReportParsed = { ...parsedA, fileHash: undefined };
    const dedupResult = deduplicateReportsByFileHash([
      parsedA,
      parsedB,
      parsedSlot9,
      legacyWithoutHash,
    ]);
    expect(dedupResult.uniqueReports).toEqual([parsedA, legacyWithoutHash]);
    expect(dedupResult.duplicateReports).toEqual([parsedB, parsedSlot9]);

    // ingestMonthlyFiles deduplicates BEFORE month bucketing so workdays are NEVER doubled
    const bundle = await ingestMonthlyFiles([copyA, copyB, copySlot9]);
    expect(bundle.coveredMonths).toEqual([7]);
    expect(bundle.reports).toHaveLength(1);
    const totalDays = bundle.reports.reduce((acc, r) => acc + r.computedCategorySumDays, 0);
    expect(totalDays).toBe(12);

    // partitionReportsByEmployeeYear also deduplicates by fileHash BEFORE month bucketing
    const partitions = partitionReportsByEmployeeYear([parsedA, parsedB, parsedSlot9]);
    expect(partitions).toHaveLength(1);
    expect(partitions[0].reports).toHaveLength(1);
    expect(partitions[0].reports[0].month).toBe(7);

    // Duplicate against seedReports is also suppressed
    const bundleWithSeed = await ingestMonthlyFiles([copyB], undefined, {
      seedReports: [parsedA],
    });
    expect(bundleWithSeed.coveredMonths).toEqual([7]);
    expect(bundleWithSeed.reports).toHaveLength(1);
  });

  it('P1 #2 (independent yearSource): preserves explicit year from 2025年考评表.xlsx and 2026年考评表.xlsx even without explicit month or with slot binding', async () => {
    async function makeYearOnlyFile(
      filename: string,
      content: string,
      opts?: { a1?: string; targetMonth?: number }
    ): Promise<MonthlyFileInput> {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('林远航');
      ws.getCell('A1').value = opts?.a1 ?? '传感与仪器中心员工月工作考评表';
      ws.getCell('A2').value = '姓名：林远航';
      ws.getCell('B3').value = `1. 纵向项目执行\n${content} - 10`;
      ws.getCell('C3').value = 10;
      ws.getCell('C11').value = 10;
      const raw = await wb.xlsx.writeBuffer();
      return {
        filename,
        buffer: new Uint8Array(raw as ArrayBuffer),
        ...(opts?.targetMonth !== undefined ? { targetMonth: opts.targetMonth } : {}),
      };
    }

    const file2025 = await makeYearOnlyFile('2025年考评表.xlsx', '完成2025年度器件标定');
    const file2026 = await makeYearOnlyFile('2026年考评表.xlsx', '完成2026年度器件标定');

    const parsed2025 = await parseMonthlyWorkbook(file2025);
    const parsed2026 = await parseMonthlyWorkbook(file2026);

    expect(parsed2025.month).toBe(1);
    expect(parsed2025.monthSource).toBe('fallback');
    expect(parsed2025.yearHint).toBe(2025);
    expect(parsed2025.yearSource).toBe('filename');
    expect(hasExplicitReportYear(parsed2025)).toBe(true);

    expect(parsed2026.month).toBe(1);
    expect(parsed2026.monthSource).toBe('fallback');
    expect(parsed2026.yearHint).toBe(2026);
    expect(parsed2026.yearSource).toBe('filename');
    expect(hasExplicitReportYear(parsed2026)).toBe(true);

    // Partition separates 2025 and 2026 cleanly
    const partitions = partitionReportsByEmployeeYear([parsed2025, parsed2026]);
    expect(partitions.map((p) => p.key)).toEqual(['林远航::2025', '林远航::2026']);
    expect(partitions[0].year).toBe(2025);
    expect(partitions[1].year).toBe(2026);

    // Strict isolation in ingestMonthlyFiles rejects cross-year mix
    await expect(
      ingestMonthlyFiles([file2025, file2026], undefined, { strictIsolation: true })
    ).rejects.toThrow(/检测到不同年度的月报混入.*2025年.*2026年/);

    // Same guarantee when bound explicitly to slot 7
    const slot2025 = await makeYearOnlyFile('2025年考评表.xlsx', '2025年7月器件试验', {
      targetMonth: 7,
    });
    const slot2026 = await makeYearOnlyFile('2026年考评表.xlsx', '2026年7月器件试验', {
      targetMonth: 7,
    });
    const parsedSlot2025 = await parseMonthlyWorkbook(slot2025);
    const parsedSlot2026 = await parseMonthlyWorkbook(slot2026);
    expect(parsedSlot2025.month).toBe(7);
    expect(parsedSlot2025.monthSource).toBe('slot');
    expect(parsedSlot2025.yearSource).toBe('filename');
    expect(hasExplicitReportYear(parsedSlot2025)).toBe(true);
    expect(parsedSlot2026.month).toBe(7);
    expect(parsedSlot2026.monthSource).toBe('slot');
    expect(parsedSlot2026.yearSource).toBe('filename');
    expect(hasExplicitReportYear(parsedSlot2026)).toBe(true);

    const slotPartitions = partitionReportsByEmployeeYear([parsedSlot2025, parsedSlot2026]);
    expect(slotPartitions.map((p) => p.key)).toEqual(['林远航::2025', '林远航::2026']);
    await expect(
      ingestMonthlyFiles([slot2025, slot2026], undefined, { strictIsolation: true })
    ).rejects.toThrow(/检测到不同年度的月报混入.*2025年.*2026年/);

    // Sheet-period explicit year without month
    const a1YearOnly = await makeYearOnlyFile('月度考评表.xlsx', '2025年台账整理', {
      a1: '2025年传感与仪器中心员工月工作考评表',
    });
    const parsedA1Year = await parseMonthlyWorkbook(a1YearOnly);
    expect(parsedA1Year.yearHint).toBe(2025);
    expect(parsedA1Year.yearSource).toBe('sheet_period');
    expect(hasExplicitReportYear(parsedA1Year)).toBe(true);

    // Legacy serialized report without yearSource falls back to regex check
    const legacyExplicit: MonthlyReportParsed = {
      ...parsed2025,
      yearSource: undefined,
    };
    const legacyNoYear: MonthlyReportParsed = {
      ...parsed2025,
      yearSource: undefined,
      periodText: '7月',
      filename: '月度考评表.xlsx',
    };
    expect(hasExplicitReportYear(legacyExplicit)).toBe(true);
    expect(hasExplicitReportYear(legacyNoYear)).toBe(false);
  });

  it('single-slot targetMonth binds monthSource="slot" over stale A1/filename while preserving yearSource, and never infers month from timestamps', async () => {
    const wb = new ExcelJS.Workbook();
    wb.created = new Date('2026-08-14T09:30:00+08:00');
    wb.modified = new Date('2026-08-15T09:30:00+08:00');
    const ws = wb.addWorksheet('林远航');
    ws.getCell('A1').value = '传感与仪器中心员工月工作考评表';
    ws.getCell('A2').value = '姓名：林远航';
    ws.getCell('B3').value = '1. 纵向项目执行\n【24工业MEMS】完成高温振动试验 - 12';
    ws.getCell('C3').value = 12;
    ws.getCell('C11').value = 12;
    const raw = new Uint8Array((await wb.xlsx.writeBuffer()) as ArrayBuffer);

    // Without targetMonth, filename month, or A1 month -> strictly fallback (no timestamp inference)
    const parsedNoMonth = await parseMonthlyWorkbook({
      filename: '月度考评表.xlsx',
      buffer: raw,
      lastModified: Date.parse('2026-08-14T09:30:00+08:00'),
    });
    expect(parsedNoMonth.month).toBe(1);
    expect(parsedNoMonth.monthSource).toBe('fallback');
    expect(parsedNoMonth.yearSource).toBe('fallback');
    expect(hasExplicitReportYear(parsedNoMonth)).toBe(false);
    expect('timestampInference' in parsedNoMonth).toBe(false);

    // With targetMonth=11 over a workbook whose A1 says 2025年2月 and filename says 3月
    const wbStale = new ExcelJS.Workbook();
    const wsStale = wbStale.addWorksheet('林远航');
    wsStale.getCell('A1').value = '2025年2月工作考评表';
    wsStale.getCell('A2').value = '姓名：林远航';
    wsStale.getCell('B3').value = '1. 纵向项目执行\n【24工业MEMS】完成年度试验汇总 - 15';
    wsStale.getCell('C3').value = 15;
    wsStale.getCell('C11').value = 15;
    const staleBuf = new Uint8Array((await wbStale.xlsx.writeBuffer()) as ArrayBuffer);

    const parsedSlot = await parseMonthlyWorkbook({
      filename: '林远航-3月.xlsx',
      buffer: staleBuf,
      targetMonth: 11,
    });
    expect(parsedSlot.month).toBe(11);
    expect(parsedSlot.monthSource).toBe('slot');
    expect(parsedSlot.yearHint).toBe(2025);
    expect(parsedSlot.yearSource).toBe('sheet_period');
    expect(parsedSlot.actualItems[0].month).toBe(11);
    expect(parsedSlot.actualItems[0].spanId).toBe('M11#actual.cat1.i0');
    expect(parsedSlot.displayName).toBe('林远航-11月');
  });

  it('parseStrictBatchFilename strictly accepts 姓名-月份 variants and rejects non-conforming filenames', () => {
    expect(parseStrictBatchFilename('陈实-1月.xlsx')).toEqual({
      employeeName: '陈实',
      month: 1,
      year: null,
    });
    expect(parseStrictBatchFilename('陈实-04.xlsx')).toEqual({
      employeeName: '陈实',
      month: 4,
      year: null,
    });
    expect(parseStrictBatchFilename('陈实－12月.xlsx')).toEqual({
      employeeName: '陈实',
      month: 12,
      year: null,
    });
    expect(parseStrictBatchFilename('林远航—9月.xls')).toEqual({
      employeeName: '林远航',
      month: 9,
      year: null,
    });
    expect(parseStrictBatchFilename('2026年陈实-7月.xlsx')).toEqual({
      employeeName: '陈实',
      month: 7,
      year: 2026,
    });
    expect(parseStrictBatchFilename('2026-陈实-7月.xlsx')).toEqual({
      employeeName: '陈实',
      month: 7,
      year: 2026,
    });
    expect(parseStrictBatchFilename('C:\\reports\\2026年林远航-08.xlsx')).toEqual({
      employeeName: '林远航',
      month: 8,
      year: 2026,
    });

    // Rejects non-conforming filenames
    expect(parseStrictBatchFilename('月度考评表.xlsx')).toBeNull();
    expect(parseStrictBatchFilename('2026年考评表.xlsx')).toBeNull();
    expect(parseStrictBatchFilename('1月.xlsx')).toBeNull();
    expect(parseStrictBatchFilename('陈实-13月.xlsx')).toBeNull();
    expect(parseStrictBatchFilename('陈实-0月.xlsx')).toBeNull();
    expect(parseStrictBatchFilename('考评表_副本.xlsx')).toBeNull();
    expect(parseStrictBatchFilename('2026-7月.xlsx')).toBeNull();
    expect(parseStrictBatchFilename('1234-7月.xlsx')).toBeNull();
    expect(parseStrictBatchFilename('-7月.xlsx')).toBeNull();
    expect(parseStrictBatchFilename('考评表-7月.xlsx')).toBeNull();
  });

  it('formatNormalizedReportDisplayName formats 姓名-X月 without .xlsx and stays synchronized across parse, rebind, partition, and backfill', async () => {
    expect(formatNormalizedReportDisplayName('陈实', 4)).toBe('陈实-4月');
    expect(formatNormalizedReportDisplayName(' 林 远 航 ', 12)).toBe('林远航-12月');
    expect(formatNormalizedReportDisplayName('', 1)).toBe('未填姓名-1月');
    expect(formatNormalizedReportDisplayName(null, 2)).toBe('未填姓名-2月');
    expect(formatNormalizedReportDisplayName('未知姓名', 3)).toBe('未填姓名-3月');

    // Placeholder employeeName report + real employeeName report -> displayName backfills cleanly
    const wbUnnamed = new ExcelJS.Workbook();
    const ws1 = wbUnnamed.addWorksheet('Sheet1');
    ws1.getCell('A1').value = '2026年1月工作考评表';
    ws1.getCell('A2').value = '姓名：';
    ws1.getCell('B3').value = '1. 纵向项目执行\n完成1月试验任务 - 8';
    ws1.getCell('C3').value = 8;
    ws1.getCell('C11').value = 8;
    const unnamedBuf = new Uint8Array((await wbUnnamed.xlsx.writeBuffer()) as ArrayBuffer);

    const parsedUnnamed = await parseMonthlyWorkbook({
      filename: '月度考评表.xlsx',
      buffer: unnamedBuf,
    });
    expect(parsedUnnamed.displayName).toBe('未填姓名-1月');
    expect(parsedUnnamed.displayName).not.toContain('.xlsx');

    const rebound = rebindParsedReportMonth(parsedUnnamed, 5, 2026, 'slot');
    expect(rebound.displayName).toBe('未填姓名-5月');

    const namedInput = await buildMonthlyWorkbookFromOnlineDraft({
      year: 2026,
      month: 2,
      employeeName: '陈实',
      entries: {
        1: { content: '完成2月试验任务 - 10', days: 10 },
      },
    });
    const parsedNamed = await parseMonthlyWorkbook(namedInput);
    expect(parsedNamed.displayName).toBe('陈实-2月');

    const partitions = partitionReportsByEmployeeYear([parsedUnnamed, parsedNamed]);
    expect(partitions).toHaveLength(1);
    expect(partitions[0].reports.map((r) => r.displayName)).toEqual(['陈实-1月', '陈实-2月']);

    const bundle = assembleIngestionBundleFromReports([parsedUnnamed, parsedNamed]);
    expect(bundle.reports.map((r) => r.displayName)).toEqual(['陈实-1月', '陈实-2月']);
  });

  it('PR #3 Finding #2: extracts employeeName from 2026年陈实-7月.xlsx, 2026-陈实-7月.xlsx, 陈实-07.xlsx, and 2026年陈实7月考评表.xlsx when Sheet1 is generic and A2 is blank, and prevents cross-employee merge', async () => {
    async function makeGenericSheetWorkbook(
      filename: string,
      opts?: { a1?: string; a2?: string; content?: string }
    ): Promise<MonthlyFileInput> {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('Sheet1');
      ws.getCell('A1').value = opts?.a1 ?? '传感与仪器中心员工月工作考评表';
      ws.getCell('A2').value = opts?.a2 ?? '姓名：';
      ws.getCell('B3').value = `1. 纵向项目执行\n${opts?.content ?? '完成器件可靠性验证试验'} - 10`;
      ws.getCell('C3').value = 10;
      ws.getCell('C11').value = 10;
      const raw = await wb.xlsx.writeBuffer();
      return { filename, buffer: new Uint8Array(raw as ArrayBuffer) };
    }

    // 1. "2026年陈实-7月.xlsx" with generic Sheet1 & blank A2
    const chenShi2026M07 = await makeGenericSheetWorkbook('2026年陈实-7月.xlsx', {
      content: '完成7月温循试验',
    });
    const parsedChen = await parseMonthlyWorkbook(chenShi2026M07);
    expect(parsedChen.employeeName).toBe('陈实');
    expect(parsedChen.displayName).toBe('陈实-7月');
    expect(parsedChen.yearHint).toBe(2026);
    expect(parsedChen.yearSource).toBe('filename');
    expect(parsedChen.month).toBe(7);

    // 2. Uploading "2026年陈实-7月.xlsx" (blank A2, Sheet1) with "2026年王明-8月.xlsx" (explicit A2: 姓名：王明)
    // must NOT silently backfill/merge 陈实 into 王明; strictIsolation rejects mentioning both names
    const wangMing2026M08 = await makeGenericSheetWorkbook('2026年王明-8月.xlsx', {
      a1: '2026年8月工作考评表',
      a2: '姓名：王明',
      content: '完成8月标定试验',
    });
    await expect(
      ingestMonthlyFiles([chenShi2026M07, wangMing2026M08], undefined, { strictIsolation: true })
    ).rejects.toThrow(/检测到不同人员的月报混入(?=.*陈实)(?=.*王明)/);

    // 3. Other strict batch filename variants & year-prefixed general filename fallback with blank A2 + generic Sheet1
    for (const filename of [
      '2026-陈实-7月.xlsx',
      '陈实-07.xlsx',
      '2026年陈实7月考评表.xlsx',
    ]) {
      const file = await makeGenericSheetWorkbook(filename);
      const parsed = await parseMonthlyWorkbook(file);
      expect(parsed.employeeName).toBe('陈实');
      expect(parsed.displayName).toBe('陈实-7月');
      expect(parsed.month).toBe(7);
    }

    // 4. Non-name year-prefixed filename still falls back to placeholder "未知姓名"
    const genericNamedFile = await makeGenericSheetWorkbook('2026年考评表.xlsx');
    const parsedGeneric = await parseMonthlyWorkbook(genericNamedFile);
    expect(parsedGeneric.employeeName).toBe('未知姓名');
  });

  it('isDistinctRealDisplayName distinguishes real Chinese/distinct display names from ASCII login IDs and placeholders', () => {
    expect(isDistinctRealDisplayName('陈实', 'chenshi')).toBe(true);
    expect(isDistinctRealDisplayName('陈实')).toBe(true);
    expect(isDistinctRealDisplayName('陈实', '陈实')).toBe(true);
    expect(isDistinctRealDisplayName('Alice Wang', 'awang')).toBe(true);

    expect(isDistinctRealDisplayName('chenshi', 'chenshi')).toBe(false);
    expect(isDistinctRealDisplayName('ChenShi', 'chenshi')).toBe(false);
    expect(isDistinctRealDisplayName('chenshi')).toBe(false);
    expect(isDistinctRealDisplayName('未填姓名', 'chenshi')).toBe(false);
    expect(isDistinctRealDisplayName('未知姓名', 'chenshi')).toBe(false);
    expect(isDistinctRealDisplayName('', 'chenshi')).toBe(false);
    expect(isDistinctRealDisplayName('   ', 'chenshi')).toBe(false);
    expect(isDistinctRealDisplayName(null, 'chenshi')).toBe(false);
    expect(isDistinctRealDisplayName(undefined, 'chenshi')).toBe(false);
  });
});
