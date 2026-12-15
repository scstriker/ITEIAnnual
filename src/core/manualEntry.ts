import ExcelJS from 'exceljs';
import { ITEI_CATEGORIES, type ITEICategoryId, type MonthlyFileInput } from './contract';

export interface OnlineMonthDraft {
  year: number;
  month: number;
  employeeName: string;
  entries: Partial<Record<ITEICategoryId, { content: string; days: number }>>;
  nextMonthPlan?: Partial<Record<ITEICategoryId, string>>;
}

/**
 * 在浏览器内存中将用户在线填写/粘贴的单月总结直接编译为标准仪综所月度考评表 .xlsx 字节流，
 * 使在线补录（如补录11-12月或无Excel原件手工粘贴）与上传物理 .xlsx 走完全相同的解析消歧流水线。
 */
export async function buildMonthlyWorkbookFromOnlineDraft(
  draft: OnlineMonthDraft
): Promise<MonthlyFileInput> {
  const WorkbookCtor =
    (ExcelJS as unknown as { Workbook: typeof ExcelJS.Workbook }).Workbook ??
    ((ExcelJS as unknown as { default: { Workbook: typeof ExcelJS.Workbook } }).default?.Workbook);
  const wb = new WorkbookCtor();
  const sheetTitle = draft.employeeName.trim() || '员工';
  const ws = wb.addWorksheet(sheetTitle);

  const prevMonth = draft.month === 1 ? 12 : draft.month - 1;
  const prevYear = draft.month === 1 ? draft.year - 1 : draft.year;
  ws.getCell('A1').value = `${prevYear}年${prevMonth}月26日-${draft.year}年${draft.month}月25日工作考评表`;
  ws.getCell('A2').value = `姓名：${sheetTitle}`;
  ws.getCell('B2').value = '工作内容';
  ws.getCell('C2').value = '工作量';

  let totalDays = 0;
  for (const cat of ITEI_CATEGORIES) {
    const rowIdx = 2 + cat.id; // R3..R10
    const entry = draft.entries[cat.id];
    const text = entry?.content?.trim() ?? '';
    const days = Number(entry?.days ?? 0) || 0;
    totalDays += days;
    ws.getCell(`A${rowIdx}`).value = cat.id;
    ws.getCell(`B${rowIdx}`).value = text ? `${cat.id}. ${cat.name}\n${text}` : `${cat.id}. ${cat.name}`;
    ws.getCell(`C${rowIdx}`).value = days;
  }

  ws.getCell('A11').value = '合计';
  ws.getCell('C11').value = { formula: 'SUM(C3:C10)', result: totalDays };

  ws.getCell('A12').value = '下月工作计划';
  for (const cat of ITEI_CATEGORIES) {
    const planRow = 12 + cat.id; // R13..R20
    const planText = draft.nextMonthPlan?.[cat.id]?.trim() ?? '';
    ws.getCell(`A${planRow}`).value = cat.id;
    ws.getCell(`B${planRow}`).value = planText
      ? `${cat.id}. ${cat.name}\n${planText}`
      : `${cat.id}. ${cat.name}`;
    ws.getCell(`C${planRow}`).value = 0;
  }

  const rawBuf = await wb.xlsx.writeBuffer();
  return {
    filename: `在线录入-${sheetTitle}-${draft.month}月.xlsx`,
    buffer: new Uint8Array(rawBuf as ArrayBuffer),
  };
}
