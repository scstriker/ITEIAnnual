import ExcelJS from 'exceljs';
import {
  ITEI_CATEGORIES,
  type ITEICategoryId,
  type MonthlyFileInput,
  type MonthlyReportParsed,
  type SheetProjectRow,
} from './contract';

export interface OnlineMonthDraft {
  year: number;
  month: number;
  employeeName: string;
  entries: Partial<Record<ITEICategoryId, { content: string; days: number }>>;
  nextMonthPlan?: Partial<Record<ITEICategoryId, string>>;
  baseReport?: MonthlyReportParsed | null;
  mergeMode?: 'merge' | 'replace';
}

const LINE_NUMBER_PREFIX_RE =
  /^\s*(?:[（(]\s*\d{1,2}\s*[)）]|[①②③④⑤⑥⑦⑧⑨⑩]|\d{1,2}\s*[.、)）](?!\d))\s*/;

const TRAILING_WORKDAY_RE =
  /(?:[-—–~－]\s*\d+(?:\.\d+)?\s*(?:天|工作日|日)?|[（(]\s*\d+(?:\.\d+)?\s*(?:天|工作日|日)\s*[)）])\s*$/;

function roundDays(val: number): number {
  return Math.round(val * 100) / 100;
}

function formatMergedCategoryAddition(params: {
  existingRawLines: string[];
  existingHasItemizedDays: boolean;
  incomingText: string;
  incomingDays: number;
}): string {
  const { existingRawLines, existingHasItemizedDays, incomingText, incomingDays } = params;
  const incomingLines = incomingText
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);
  if (incomingLines.length === 0) {
    return existingRawLines.join('\n');
  }

  const existingUsesNumbering = existingRawLines.some((l) => LINE_NUMBER_PREFIX_RE.test(l));
  const incomingUsesNumbering = incomingLines.some((l) => LINE_NUMBER_PREFIX_RE.test(l));
  const shouldNumberAll =
    existingUsesNumbering || (incomingUsesNumbering && existingRawLines.length > 0);

  const normalizedExisting = shouldNumberAll
    ? existingRawLines.map((line, idx) =>
        LINE_NUMBER_PREFIX_RE.test(line) ? line : `(${idx + 1}) ${line}`,
      )
    : existingRawLines;

  let nextNumber = normalizedExisting.length + 1;

  const formattedIncoming = incomingLines.map((line, idx) => {
    let out = line;
    if (shouldNumberAll) {
      const stripped = out.replace(LINE_NUMBER_PREFIX_RE, '').trim();
      out = `(${nextNumber++}) ${stripped}`;
    }
    if (
      existingHasItemizedDays &&
      incomingLines.length === 1 &&
      idx === 0 &&
      incomingDays > 0 &&
      !TRAILING_WORKDAY_RE.test(out)
    ) {
      out = `${out} - ${roundDays(incomingDays)}`;
    }
    return out;
  });

  return [...normalizedExisting, ...formattedIncoming].join('\n');
}

function appendPreservedAttachSheets(
  wb: ExcelJS.Workbook,
  baseReport: MonthlyReportParsed,
  year: number,
  month: number,
): void {
  if (baseReport.projectRows.length > 0) {
    const ws2 = wb.addWorksheet('项目情况表');
    const prevMonth = month === 1 ? 12 : month - 1;
    const prevYear = month === 1 ? year - 1 : year;
    ws2.getCell('B1').value = `项目情况表\n${prevYear}年${prevMonth}月26日-${year}年${month}月25日`;

    const sections: Array<{
      type: SheetProjectRow['tableType'];
      banner: string;
      nameHeader: string;
    }> = [
      { type: 'longitudinal', banner: '纵向项目', nameHeader: '项目名称' },
      { type: 'horizontal', banner: '横向项目', nameHeader: '项目（合同）名称' },
      { type: 'industrialization', banner: '产业转化', nameHeader: '项目（合同）名称' },
    ];

    let rowCursor = 2;
    for (const sec of sections) {
      const rows = baseReport.projectRows.filter((r) => r.tableType === sec.type);
      if (rows.length === 0) continue;
      ws2.getCell(`A${rowCursor}`).value = sec.banner;
      rowCursor += 1;
      ws2.getCell(`A${rowCursor}`).value = '序号';
      ws2.getCell(`B${rowCursor}`).value = sec.nameHeader;
      ws2.getCell(`C${rowCursor}`).value = '项目类型';
      ws2.getCell(`D${rowCursor}`).value = '合同额（万元）';
      ws2.getCell(`E${rowCursor}`).value = '到款额（万元）';
      rowCursor += 1;
      rows.forEach((proj, idx) => {
        ws2.getCell(`A${rowCursor}`).value = idx + 1;
        ws2.getCell(`B${rowCursor}`).value = proj.name;
        if (proj.projectTypeOrSource) {
          ws2.getCell(`C${rowCursor}`).value = proj.projectTypeOrSource;
        }
        if (proj.contractAmountWan !== undefined && proj.contractAmountWan !== null) {
          ws2.getCell(`D${rowCursor}`).value = proj.contractAmountWan;
        }
        if (proj.receivedAmountWan !== undefined && proj.receivedAmountWan !== null) {
          ws2.getCell(`E${rowCursor}`).value = proj.receivedAmountWan;
        }
        rowCursor += 1;
      });
      rowCursor += 1;
    }
  }

  if (baseReport.ipRows.length > 0) {
    const ws3 = wb.addWorksheet('知识产权');
    ws3.getCell('A2').value = '序号';
    ws3.getCell('B2').value = '论文/专著名称';
    ws3.getCell('C2').value = '发表刊物/授权类别';
    ws3.getCell('D2').value = '卷期/状态';
    ws3.getCell('E2').value = '作者/发明人';
    ws3.getCell('F2').value = '排名';
    ws3.getCell('G2').value = '专利号/登记号';

    baseReport.ipRows.forEach((ip, idx) => {
      const r = 4 + idx;
      ws3.getCell(`A${r}`).value = idx + 1;
      ws3.getCell(`B${r}`).value = ip.title;
      if (ip.venue) ws3.getCell(`C${r}`).value = ip.venue;
      if (ip.issue) ws3.getCell(`D${r}`).value = ip.issue;
      if (ip.authors) ws3.getCell(`E${r}`).value = ip.authors;
      if (ip.rank) ws3.getCell(`F${r}`).value = ip.rank;
      if (ip.grantNo) ws3.getCell(`G${r}`).value = ip.grantNo;
    });
  }
}

/**
 * 在浏览器内存中将用户在线填写/粘贴的单月总结直接编译为标准仪综所月度考评表 .xlsx 字节流，
 * 使在线补录（如补录11-12月或对已导入月份增量补录某一类别）与上传物理 .xlsx 走完全相同的解析消歧流水线。
 */
export async function buildMonthlyWorkbookFromOnlineDraft(
  draft: OnlineMonthDraft,
): Promise<MonthlyFileInput> {
  const WorkbookCtor =
    (ExcelJS as unknown as { Workbook: typeof ExcelJS.Workbook }).Workbook ??
    (ExcelJS as unknown as { default: { Workbook: typeof ExcelJS.Workbook } }).default?.Workbook;
  const wb = new WorkbookCtor();
  const baseReport = draft.mergeMode === 'replace' ? null : (draft.baseReport ?? null);
  const resolvedName =
    draft.employeeName.trim() && draft.employeeName.trim() !== '未知姓名'
      ? draft.employeeName.trim()
      : (baseReport?.employeeName?.trim() || draft.employeeName.trim() || '员工');
  const sheetTitle = resolvedName || '员工';
  const ws = wb.addWorksheet(sheetTitle);

  const prevMonth = draft.month === 1 ? 12 : draft.month - 1;
  const prevYear = draft.month === 1 ? draft.year - 1 : draft.year;
  ws.getCell('A1').value =
    baseReport?.periodText && /(20\d{2})/.test(baseReport.periodText)
      ? `${baseReport.periodText}工作考评表`
      : `${prevYear}年${prevMonth}月26日-${draft.year}年${draft.month}月25日工作考评表`;
  ws.getCell('A2').value = `姓名：${sheetTitle}`;
  ws.getCell('B2').value = '工作内容';
  ws.getCell('C2').value = '工作量';

  let totalDays = 0;
  for (const cat of ITEI_CATEGORIES) {
    const rowIdx = 2 + cat.id; // R3..R10
    const incoming = draft.entries[cat.id];
    const incomingText = incoming?.content?.trim() ?? '';
    const incomingDays = roundDays(Number(incoming?.days ?? 0) || 0);

    let text = '';
    let days = 0;

    if (baseReport) {
      const existingCatItems = baseReport.actualItems.filter((item) => item.categoryId === cat.id);
      const existingRawLines = existingCatItems.map((item) => item.rawText.trim()).filter(Boolean);
      const existingCellDays = roundDays(baseReport.categoryActualDays[cat.id] ?? 0);
      const existingHasItemizedDays = existingCatItems.some((item) => item.itemizedDays !== null);

      if (!incoming) {
        text = existingRawLines.join('\n');
        days = existingCellDays;
      } else if (existingRawLines.length === 0 && existingCellDays === 0) {
        text = incomingText;
        days = incomingDays;
      } else {
        text = formatMergedCategoryAddition({
          existingRawLines,
          existingHasItemizedDays,
          incomingText,
          incomingDays,
        });
        days = roundDays(existingCellDays + incomingDays);
      }
    } else {
      text = incomingText;
      days = incomingDays;
    }

    totalDays = roundDays(totalDays + days);
    ws.getCell(`A${rowIdx}`).value = cat.id;
    ws.getCell(`B${rowIdx}`).value = text ? `${cat.id}. ${cat.name}\n${text}` : `${cat.id}. ${cat.name}`;
    ws.getCell(`C${rowIdx}`).value = days;
  }

  ws.getCell('A11').value = '合计';
  ws.getCell('C11').value = { formula: 'SUM(C3:C10)', result: totalDays };

  ws.getCell('A12').value = '下月工作计划';
  for (const cat of ITEI_CATEGORIES) {
    const planRow = 12 + cat.id; // R13..R20
    const explicitPlan = draft.nextMonthPlan?.[cat.id]?.trim();
    const preservedPlan = baseReport
      ? baseReport.planItems
          .filter((item) => item.categoryId === cat.id)
          .map((item) => item.rawText.trim())
          .filter(Boolean)
          .join('\n')
      : '';
    const planText = explicitPlan !== undefined ? explicitPlan : preservedPlan;
    ws.getCell(`A${planRow}`).value = cat.id;
    ws.getCell(`B${planRow}`).value = planText
      ? `${cat.id}. ${cat.name}\n${planText}`
      : `${cat.id}. ${cat.name}`;
    ws.getCell(`C${planRow}`).value = 0;
  }

  if (baseReport) {
    appendPreservedAttachSheets(wb, baseReport, draft.year, draft.month);
  }

  const rawBuf = await wb.xlsx.writeBuffer();
  return {
    filename: baseReport
      ? `在线补录合并-${sheetTitle}-${draft.month}月.xlsx`
      : `在线录入-${sheetTitle}-${draft.month}月.xlsx`,
    buffer: new Uint8Array(rawBuf as ArrayBuffer),
  };
}
