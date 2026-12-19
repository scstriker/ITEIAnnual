import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import type { MonthlyFileInput, MonthlyReportParsed } from '../src/core/contract';
import { loadBuiltinDemoMonthlyFiles } from '../src/core/demoDataset';
import {
  assembleIngestionBundleFromReports,
  ingestMonthlyFiles,
  isPlaceholderEmployeeName,
  parseMonthlyWorkbook,
  partitionReportsByEmployeeYear,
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

  it('infers report month from file creation/save timestamp (1-month lag rule: Aug save -> July report, Jan next year -> Dec report) when filename and A1 carry no month', async () => {
    async function makeHeaderlessWorkbook(
      filename: string,
      content: string,
      lastModifiedIso: string
    ): Promise<MonthlyFileInput> {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('林远航');
      ws.getCell('A1').value = '传感与仪器中心员工月工作考评表';
      ws.getCell('A2').value = '姓名：林远航';
      ws.getCell('B3').value = `1. 纵向项目执行\n${content} - 12`;
      ws.getCell('C3').value = 12;
      ws.getCell('C11').value = 12;
      const raw = await wb.xlsx.writeBuffer();
      return {
        filename,
        buffer: new Uint8Array(raw as ArrayBuffer),
        lastModified: Date.parse(lastModifiedIso),
      };
    }

    // Created/saved in August (2026-08-14) -> July (7月) summary
    const augSavedFile = await makeHeaderlessWorkbook(
      '月度工作总结.xlsx',
      '【24工业MEMS】完成高温振动试验',
      '2026-08-14T09:30:00+08:00'
    );
    // Created/saved in early January 2027 (2027-01-08) -> December 2026 (12月) summary
    const janNextYearSavedFile = await makeHeaderlessWorkbook(
      '月度工作总结_年末终版.xlsx',
      '【24工业MEMS】完成年度课题结题归档',
      '2027-01-08T14:20:00+08:00'
    );

    const parsedJuly = await parseMonthlyWorkbook(augSavedFile);
    expect(parsedJuly.month).toBe(7);
    expect(parsedJuly.yearHint).toBe(2026);
    expect(parsedJuly.monthSource).toBe('file_timestamp');

    const bundle = await ingestMonthlyFiles([janNextYearSavedFile, augSavedFile]);
    expect(bundle.year).toBe(2026);
    expect(bundle.employeeName).toBe('林远航');
    expect(bundle.coveredMonths).toEqual([7, 12]);
    expect(bundle.missingMonths).toEqual([1, 2, 3, 4, 5, 6, 8, 9, 10, 11]);
  });

  it('recovers all 10 exact months [1..10] of Chen Shi real fixtures from docProps timestamps alone when filenames and A1 dates are stripped, and resolves stale copied A1 headers', async () => {
    const shuffledMonths = [7, 2, 10, 1, 9, 4, 6, 3, 8, 5];
    const strippedInputs: MonthlyFileInput[] = [];
    const staleCopiedHeaderInputs: MonthlyFileInput[] = [];

    for (let i = 0; i < shuffledMonths.length; i++) {
      const m = shuffledMonths[i];
      const orig = loadFixture(m);
      const wb1 = new ExcelJS.Workbook();
      await wb1.xlsx.load(orig.buffer as any);
      const origCreated = wb1.created;
      const origModified = wb1.modified;

      // Strip reporting period date from A1 while preserving real Office docProps timestamps
      wb1.worksheets[0].getCell('A1').value = '传感与仪器中心员工月工作考评表';
      wb1.created = origCreated as Date;
      wb1.modified = origModified as Date;
      const strippedBuf = new Uint8Array((await wb1.xlsx.writeBuffer()) as ArrayBuffer);
      strippedInputs.push({
        filename: `员工月度考评表_未命名副本_${String.fromCharCode(65 + i)}.xlsx`,
        buffer: strippedBuf,
      });

      // Simulate forgetting to update A1 after copying Month 1's workbook across all 10 months
      const wb2 = new ExcelJS.Workbook();
      await wb2.xlsx.load(orig.buffer as any);
      wb2.worksheets[0].getCell('A1').value =
        '传感与仪器中心员工月工作考评表\n部门：传感与仪器中心        2025年12月26日-2026年1月25日';
      wb2.created = origCreated as Date;
      wb2.modified = origModified as Date;
      const staleBuf = new Uint8Array((await wb2.xlsx.writeBuffer()) as ArrayBuffer);
      staleCopiedHeaderInputs.push({
        filename: `员工月度考评表_复用模板_${String.fromCharCode(65 + i)}.xlsx`,
        buffer: staleBuf,
      });
    }

    const strippedBundle = await ingestMonthlyFiles(strippedInputs);
    expect(strippedBundle.employeeName).toBe('陈实');
    expect(strippedBundle.year).toBe(2026);
    expect(strippedBundle.coveredMonths).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10]);
    expect(strippedBundle.missingMonths).toEqual([11, 12]);
    expect(strippedBundle.reports.every((r) => r.monthSource === 'file_timestamp')).toBe(true);

    const staleHeaderBundle = await ingestMonthlyFiles(staleCopiedHeaderInputs);
    expect(staleHeaderBundle.employeeName).toBe('陈实');
    expect(staleHeaderBundle.year).toBe(2026);
    expect(staleHeaderBundle.coveredMonths).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10]);
    expect(staleHeaderBundle.missingMonths).toEqual([11, 12]);
  });
});
