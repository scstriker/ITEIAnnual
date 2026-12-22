import fs from 'node:fs';
import path from 'node:path';
import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import { ITEI_CATEGORIES, type ITEICategoryId } from '../src/core/contract';
import { ingestMonthlyFiles, parseMonthlyWorkbook } from '../src/core/ingest';
import { disambiguateProjects } from '../src/core/disambiguate';
import { reconcileAnnualLedger } from '../src/core/reconcile';
import { centiDaysToDays, parseDecimalWorkdaysToCentiDays } from '../src/core/workdays';

const FIXTURES_DIR = path.resolve(__dirname, 'fixtures');

function loadRealFixture(month: number): { filename: string; buffer: Uint8Array } {
  const name = `monthly_${String(month).padStart(2, '0')}.xlsx`;
  const raw = fs.readFileSync(path.join(FIXTURES_DIR, name));
  return { filename: name, buffer: new Uint8Array(raw) };
}

async function buildWorkbookBytes(params: {
  periodText?: string;
  rows: Partial<Record<ITEICategoryId, { text: string; days?: number | null }>>;
  planText?: Partial<Record<ITEICategoryId, string>>;
}): Promise<Uint8Array> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Sheet1');
  ws.getCell('A1').value = `员工月工作考评表\n${params.periodText ?? '2026年1月工作考评表'}`;
  ws.getCell('A2').value = '姓名：';
  ws.getCell('B2').value = '工作内容';
  ws.getCell('C2').value = '工作量';

  let sum = 0;
  for (const cat of ITEI_CATEGORIES) {
    const r = 2 + cat.id;
    const entry = params.rows[cat.id];
    ws.getCell(`A${r}`).value = `栏目A${cat.id}`;
    ws.getCell(`B${r}`).value = entry ? `${cat.monthlyLabel}\n${entry.text}` : `${cat.monthlyLabel}\n`;
    ws.getCell(`C${r}`).value = entry?.days ?? null;
    sum += entry?.days ?? 0;

    const pr = 12 + cat.id;
    ws.getCell(`A${pr}`).value = '下月计划';
    ws.getCell(`B${pr}`).value = params.planText?.[cat.id]
      ? `${cat.monthlyLabel}\n${params.planText[cat.id]}`
      : cat.monthlyLabel;
  }
  ws.getCell('A11').value = '合计';
  ws.getCell('B11').value = '合计';
  ws.getCell('C11').value = sum;
  return new Uint8Array((await wb.xlsx.writeBuffer()) as ArrayBuffer);
}

describe('B2 TDD: 原文解析与原始栏目工时 (T06–T08)', () => {
  it('T06: 10个月真实样本仅按 C3:C10 合计为 225 天（八栏 [54,0,18,0,7.5,109,22,14.5]），无 233 天 B 列覆写、无假条虚构、保留 M07 B7 共 76 条', async () => {
    const files = Array.from({ length: 10 }, (_, idx) => loadRealFixture(idx + 1));
    const bundle = await ingestMonthlyFiles(files, 2026);

    const expectedMonthlyDays = [28.5, 18, 27.5, 24, 25, 25, 7, 18, 22, 30];
    const expectedMonthlyCounts = [8, 5, 14, 8, 7, 9, 6, 6, 6, 7];

    expect(bundle.reports.map((r) => r.computedCategorySumDays)).toEqual(expectedMonthlyDays);
    expect(bundle.reports.map((r) => r.actualItems.length)).toEqual(expectedMonthlyCounts);
    expect(bundle.reports.reduce((acc, r) => acc + r.actualItems.length, 0)).toBe(76);

    // 逐格验证
    expect(bundle.reports[5].categoryActualDays[6]).toBe(7); // 6月 C8 = 7
    expect(bundle.reports[6].categoryActualDays[6]).toBe(5); // 7月 C8 = 5
    expect(bundle.reports[9].categoryActualDays[7]).toBe(1); // 10月 C9 = 1
    expect(bundle.reports[8].actualItems.filter((i) => i.categoryId === 1)).toHaveLength(2); // 9月 B3 2条
    expect(bundle.reports[8].actualItems.filter((i) => i.categoryId === 6)).toHaveLength(4); // 9月 B8 4条
    expect(bundle.reports[8].actualItems.filter((i) => i.categoryId === 8)).toHaveLength(0); // 9月 B10 空，不虚构第7条
    expect(bundle.reports[8].categoryActualDays[8]).toBe(2); // 9月 C10 = 2 照计

    // 7月 B7 原子级保留且不标记为截断残片丢弃
    const m07Cat5 = bundle.reports[6].actualItems.filter((i) => i.categoryId === 5);
    expect(m07Cat5).toHaveLength(1);
    expect(m07Cat5[0].cleanedText).toBe('原子级');
    expect(m07Cat5[0].isTruncatedFragment).toBe(false);

    // 汇总台账：全年必须精确 225 天（22500 CentiDays），八栏精确匹配，不产生 HOURS_CONFLICT 或 PHANTOM_HOURS_CONFIRM
    const disambig = disambiguateProjects(bundle);
    const ledger = reconcileAnnualLedger({
      bundle,
      disambiguation: disambig,
      meta: { year: 2026, employeeName: '测试员', department: '', jobTitle: '' },
    });

    expect(ledger.totalAnnualCentiDays).toBe(22500);
    expect(ledger.totalAnnualDays).toBe(225);
    expect(
      ITEI_CATEGORIES.map((c) => centiDaysToDays(ledger.categories[c.id].reconciledCentiDays ?? 0)),
    ).toEqual([54, 0, 18, 0, 7.5, 109, 22, 14.5]);
    expect(ledger.arbitrations.filter((a) => a.kind === 'HOURS_CONFLICT')).toHaveLength(0);
    expect(ledger.arbitrations.filter((a) => a.kind === 'PHANTOM_HOURS_CONFIRM')).toHaveLength(0);

    // 来源字段完整
    for (const r of bundle.reports) {
      for (const item of r.actualItems) {
        expect(item.rowNumber).toBe(2 + item.categoryId);
        expect(item.cColCellRef).toBe(`C${2 + item.categoryId}`);
        expect(item.rawAValue).toBeDefined();
        expect(item.rawStart).toBeGreaterThanOrEqual(0);
        expect(item.rawEnd).toBeGreaterThan(item.rawStart!);
      }
    }
  });

  it('T06: 1.25 天以百分之一天整数（125 CentiDays）精确计算，不被浮点误差破坏', () => {
    const parsed = parseDecimalWorkdaysToCentiDays(1.25);
    expect(parsed.kind).toBe('valid');
    if (parsed.kind === 'valid') {
      expect(parsed.centiDays).toBe(125);
      expect(centiDaysToDays(parsed.centiDays)).toBe(1.25);
    }
  });

  it('T07: 无编号单元格（含分号、冒号、多行）整格保留为 1 条且保留内部换行；2月 B5 去掉首编号后仍为 1 条', async () => {
    const m2Parsed = await parseMonthlyWorkbook(loadRealFixture(2));
    const m2Cat3 = m2Parsed.actualItems.filter((i) => i.categoryId === 3);
    expect(m2Cat3).toHaveLength(1);
    expect(m2Cat3[0].cleanedText.split('\n')).toHaveLength(7);

    const buf = await buildWorkbookBytes({
      rows: {
        1: { text: '【甲】整理清单 - 2；【乙】完成评审 - 1', days: 3 },
        2: { text: '第一行内容\n第二行内容\n第三行内容', days: 2 },
        3: { text: '(1) 项一\n（2）项二\n3、项三\n4. 项四版本v1.2小数3.5\n① 项五', days: 5 },
      },
      planText: {
        1: '(1) 下月计划不应进入实际工作',
      },
    });
    const parsed = await parseMonthlyWorkbook({ filename: 't07.xlsx', buffer: buf });
    expect(parsed.actualItems.filter((i) => i.categoryId === 1)).toHaveLength(1);
    expect(parsed.actualItems.filter((i) => i.categoryId === 2)).toHaveLength(1);
    expect(parsed.actualItems.filter((i) => i.categoryId === 2)[0].cleanedText).toContain('\n');
    const cat3 = parsed.actualItems.filter((i) => i.categoryId === 3);
    expect(cat3.map((i) => i.cleanedText)).toEqual([
      '项一',
      '项二',
      '项三',
      '项四版本v1.2小数3.5',
      '项五',
    ]);
    expect(parsed.actualItems.some((i) => i.cleanedText.includes('下月计划'))).toBe(false);
  });

  it('T08: 仅去除无歧义末尾工时标记，完整保留 培训（2天）、档案 A-1/A-2、材料-2、否定词、句末逗号、原文月份与四条重复文本', async () => {
    const buf = await buildWorkbookBytes({
      rows: {
        1: {
          text: [
            '(1) 报告编制 - 3',
            '(2) 会议组织。-2',
            '(3) 验收报告等- 2；',
            '(4) 合并汇报ppt - 3',
            '(5) 培训（2天）',
            '(6) 档案 A-1',
            '(7) 档案 A-2',
            '(8) 材料-2',
            '(9) 尚未验收，',
            '(10) 完成3月调研',
          ].join('\n'),
          days: 10,
        },
      },
    });
    const parsed = await parseMonthlyWorkbook({ filename: 't08.xlsx', buffer: buf });
    const texts = parsed.actualItems.map((i) => i.cleanedText);
    expect(texts).toEqual([
      '报告编制',
      '会议组织。',
      '验收报告等',
      '合并汇报ppt',
      '培训（2天）',
      '档案 A-1',
      '档案 A-2',
      '材料-2',
      '尚未验收，',
      '完成3月调研',
    ]);

    // 4 个月相同正文必须保留 4 条独立条目且 spanId 互不相同
    const files4 = await Promise.all(
      [1, 2, 3, 4].map(async (m) => ({
        filename: `m${m}.xlsx`,
        buffer: await buildWorkbookBytes({
          periodText: `2026年${m}月工作考评表`,
          rows: { 1: { text: '(1) 推进例行运维工作', days: 1 } },
        }),
      })),
    );
    const bundle4 = await ingestMonthlyFiles(files4, 2026);
    const allItems = bundle4.reports.flatMap((r) => r.actualItems);
    expect(allItems).toHaveLength(4);
    expect(new Set(allItems.map((i) => i.spanId)).size).toBe(4);

    // 经 reconcileAnnualLedger 后 4 条相同正文仍全部保留且 spanId 互不相同
    const ledger4 = reconcileAnnualLedger({
      bundle: bundle4,
      disambiguation: disambiguateProjects(bundle4),
      meta: { year: 2026, employeeName: '测试员', department: '', jobTitle: '' },
    });
    const ledgerSpanIds = ledger4.projects.flatMap((p) => p.allSourceSpanIds);
    expect(ledgerSpanIds).toHaveLength(4);
    expect(new Set(ledgerSpanIds).size).toBe(4);
  });

  it('T06/T07: 有文零天完整保留，纯占位格不生成条目，无编号冒号多行整格为 1 条，支持圆圈数字 ⑪', async () => {
    const buf = await buildWorkbookBytes({
      rows: {
        1: { text: '推进专项：\n子项一\n子项二', days: 0 },
        2: { text: '暂无', days: 2 },
        3: { text: '⑪ 第十一项任务', days: 1 },
      },
    });
    const parsed = await parseMonthlyWorkbook({ filename: 'b2_extra.xlsx', buffer: buf });
    expect(parsed.actualItems.filter((i) => i.categoryId === 1)).toHaveLength(1);
    expect(parsed.actualItems.filter((i) => i.categoryId === 1)[0].cleanedText).toContain('\n');
    expect(parsed.actualItems.filter((i) => i.categoryId === 2)).toHaveLength(0);
    expect(parsed.categoryActualDays[2]).toBe(2);
    expect(parsed.actualItems.filter((i) => i.categoryId === 3).map((i) => i.cleanedText)).toEqual([
      '第十一项任务',
    ]);
  });
});
