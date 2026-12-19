import ExcelJS from 'exceljs';
import {
  ITEI_CATEGORIES,
  ITEI_CATEGORY_MAP,
  resolveActiveSegmentText,
  type CanonicalAnnualLedger,
  type RevisionSegment,
} from '../core/contract';

const WorkbookCtor: typeof ExcelJS.Workbook =
  ExcelJS.Workbook ?? (ExcelJS as unknown as { default: typeof ExcelJS }).default.Workbook;

// ITEI Institutional Color Tokens (ARGB)
const ARGB_ITEI_NAVY = 'FF044470';
const ARGB_WHITE = 'FFFFFFFF';
const ARGB_SUBHEADER_BG = 'FFEBF1F6';
const ARGB_BANNER_BG = 'FFF4F7FA';
const ARGB_ZEBRA_BG = 'FFFAFBFD';
const ARGB_BORDER_LIGHT = 'FFD5DDE5';
const ARGB_BORDER_STRONG = 'FF8FA3B8';
const ARGB_TEXT_PRIMARY = 'FF102A43';
const ARGB_TEXT_MUTED = 'FF486581';

const FONT_FAMILY = '微软雅黑';

const THIN_GRID_BORDER: Partial<ExcelJS.Borders> = {
  top: { style: 'thin', color: { argb: ARGB_BORDER_LIGHT } },
  left: { style: 'thin', color: { argb: ARGB_BORDER_LIGHT } },
  bottom: { style: 'thin', color: { argb: ARGB_BORDER_LIGHT } },
  right: { style: 'thin', color: { argb: ARGB_BORDER_LIGHT } },
};

const HEADER_BORDER: Partial<ExcelJS.Borders> = {
  top: { style: 'thin', color: { argb: ARGB_BORDER_STRONG } },
  left: { style: 'thin', color: { argb: ARGB_BORDER_STRONG } },
  bottom: { style: 'thin', color: { argb: ARGB_BORDER_STRONG } },
  right: { style: 'thin', color: { argb: ARGB_BORDER_STRONG } },
};

const SUBHEADER_BORDER: Partial<ExcelJS.Borders> = {
  top: { style: 'thin', color: { argb: ARGB_BORDER_STRONG } },
  left: { style: 'thin', color: { argb: ARGB_BORDER_STRONG } },
  bottom: { style: 'thin', color: { argb: ARGB_BORDER_STRONG } },
  right: { style: 'thin', color: { argb: ARGB_BORDER_STRONG } },
};

function roundDays(val: number): number {
  if (!Number.isFinite(val)) return 0;
  return Math.round(val * 100) / 100;
}

function formatDaysNumber(val: number): string {
  const r = roundDays(val);
  return String(r);
}

function formatMonthList(months: number[]): string {
  if (!months || months.length === 0) return '无';
  const sorted = Array.from(new Set(months)).sort((a, b) => a - b);
  if (sorted.length === 1) return `${sorted[0]}月`;
  const isContiguous = sorted.every((m, idx) => idx === 0 || m === sorted[idx - 1] + 1);
  if (isContiguous && sorted.length >= 3) {
    return `${sorted[0]}–${sorted[sorted.length - 1]}月`;
  }
  return `${sorted.join('、')}月`;
}

function formatCoveragePrompt(coveredMonths: number[], missingMonths: number[]): string {
  const coveredStr =
    coveredMonths.length > 0 ? `已汇总月份：${formatMonthList(coveredMonths)}` : '暂未导入月报';
  const missingStr =
    missingMonths.length > 0 ? `；未上传月份：${formatMonthList(missingMonths)}` : '；全年12个月已收齐';
  return `${coveredStr}${missingStr}`;
}

function colIndexToLetter(colIndex: number): string {
  let n = colIndex;
  let letters = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return letters;
}

function estimateRowHeight(
  texts: Array<{ text: string; colWidth: number }>,
  minHeight = 24,
): number {
  let maxLines = 1;
  for (const { text, colWidth } of texts) {
    if (!text) continue;
    const effectiveCharsPerLine = Math.max(8, Math.floor((colWidth - 2) * 0.55));
    const paragraphs = text.split(/\r?\n/);
    let lines = 0;
    for (const p of paragraphs) {
      lines += Math.max(1, Math.ceil(p.length / effectiveCharsPerLine));
    }
    if (lines > maxLines) maxLines = lines;
  }
  return Math.min(260, Math.max(minHeight, maxLines * 16 + 10));
}

function styleBannerRow(
  ws: ExcelJS.Worksheet,
  rowNumber: number,
  colCount: number,
  text: string,
): void {
  const endCol = colIndexToLetter(colCount);
  ws.mergeCells(`A${rowNumber}:${endCol}${rowNumber}`);
  const row = ws.getRow(rowNumber);
  row.height = 42;
  for (let c = 1; c <= colCount; c++) {
    const cell = row.getCell(c);
    if (c === 1) cell.value = text;
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ARGB_BANNER_BG } };
    cell.font = { name: FONT_FAMILY, size: 12, bold: true, color: { argb: ARGB_ITEI_NAVY } };
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    cell.border = SUBHEADER_BORDER;
  }
}

function styleTableHeaderRow(ws: ExcelJS.Worksheet, rowNumber: number, headers: string[]): void {
  const row = ws.getRow(rowNumber);
  row.height = 28;
  headers.forEach((h, idx) => {
    const cell = row.getCell(idx + 1);
    cell.value = h;
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ARGB_ITEI_NAVY } };
    cell.font = { name: FONT_FAMILY, size: 11, bold: true, color: { argb: ARGB_WHITE } };
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    cell.border = HEADER_BORDER;
  });
}

function styleSectionSubheaderRow(
  ws: ExcelJS.Worksheet,
  rowNumber: number,
  colCount: number,
  title: string,
): void {
  const endCol = colIndexToLetter(colCount);
  ws.mergeCells(`A${rowNumber}:${endCol}${rowNumber}`);
  const row = ws.getRow(rowNumber);
  row.height = 26;
  for (let c = 1; c <= colCount; c++) {
    const cell = row.getCell(c);
    if (c === 1) cell.value = title;
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ARGB_SUBHEADER_BG } };
    cell.font = { name: FONT_FAMILY, size: 11, bold: true, color: { argb: ARGB_ITEI_NAVY } };
    cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
    cell.border = SUBHEADER_BORDER;
  }
}

function applyDataRowBaseStyle(
  row: ExcelJS.Row,
  colCount: number,
  zebra = false,
  alignments: Partial<Record<number, ExcelJS.Alignment['horizontal']>> = {},
): void {
  for (let c = 1; c <= colCount; c++) {
    const cell = row.getCell(c);
    if (zebra) {
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ARGB_ZEBRA_BG } };
    }
    cell.font = { name: FONT_FAMILY, size: 10, bold: false, color: { argb: ARGB_TEXT_PRIMARY } };
    cell.alignment = {
      horizontal: alignments[c] ?? 'left',
      vertical: 'middle',
      wrapText: true,
    };
    cell.border = THIN_GRID_BORDER;
  }
}

function formatSegmentLine(seg: RevisionSegment): string {
  const body = resolveActiveSegmentText(seg);
  if (!body) return '';
  const cleanPrefix = (seg.titlePrefix ?? '').replace(/\*\*/g, '').trim();
  if (cleanPrefix && !body.startsWith(cleanPrefix)) {
    return `${cleanPrefix}${body}`;
  }
  return body;
}

function stripLeadingFlagshipPrefix(text: string): string {
  return (text ?? '')
    .trim()
    .replace(/^[（(][12][）)]\s*(?:支撑类|技术类)[：:]\s*/u, '');
}

// ============================================================================
// Sheet 1: 年度工作汇总（合并原表 1 分类汇总 + 原表 3 标志性成果帽段）
// ============================================================================

function buildSheet1AnnualSummary(workbook: ExcelJS.Workbook, ledger: CanonicalAnnualLedger): void {
  const ws = workbook.addWorksheet('年度工作汇总');
  ws.columns = [
    { key: 'category', width: 24 },
    { key: 'content', width: 82 },
    { key: 'projectCount', width: 14 },
    { key: 'totalDays', width: 16 },
  ];

  const year = ledger.meta.year || ledger.document?.coverYear || 2026;
  const emp = ledger.meta.employeeName || ledger.document?.employeeName || '未填姓名';
  const dept = ledger.meta.department || ledger.document?.department || '未填部门';
  const coverage = formatCoveragePrompt(ledger.coveredMonths, ledger.missingMonths);

  // Row 1: 标题横幅
  styleBannerRow(ws, 1, 4, `${year}年度工作汇总表（${emp} · ${dept}）\n${coverage}`);

  // Row 2..4: 本年度标志性成果帽段
  styleSectionSubheaderRow(ws, 2, 4, '本年度标志性成果');

  const supportText = stripLeadingFlagshipPrefix(
    ledger.document?.flagshipSupportAchievements ?? '',
  );
  const techText = stripLeadingFlagshipPrefix(ledger.document?.flagshipTechAchievements ?? '');

  ws.mergeCells('B3:D3');
  const row3 = ws.getRow(3);
  row3.getCell(1).value = '（1）支撑类';
  row3.getCell(2).value = supportText || '—';
  applyDataRowBaseStyle(row3, 4, false, { 1: 'left', 2: 'left' });
  row3.getCell(1).font = { name: FONT_FAMILY, size: 10, bold: true, color: { argb: ARGB_ITEI_NAVY } };
  row3.height = estimateRowHeight([{ text: supportText, colWidth: 108 }], 28);

  ws.mergeCells('B4:D4');
  const row4 = ws.getRow(4);
  row4.getCell(1).value = '（2）技术类';
  row4.getCell(2).value = techText || '—';
  applyDataRowBaseStyle(row4, 4, true, { 1: 'left', 2: 'left' });
  row4.getCell(1).font = { name: FONT_FAMILY, size: 10, bold: true, color: { argb: ARGB_ITEI_NAVY } };
  row4.height = estimateRowHeight([{ text: techText, colWidth: 108 }], 28);

  // Row 5: 八大业务分类汇总子标题
  styleSectionSubheaderRow(ws, 5, 4, '八大业务分类汇总');

  // Row 6: 表头
  styleTableHeaderRow(ws, 6, ['业务分类', '年度主要工作内容', '项目数', '累计天数']);

  let totalProjects = 0;

  // Rows 7..14: 八大业务分类
  for (const catDef of ITEI_CATEGORIES) {
    const rowIdx = 6 + catDef.id;
    const catLedger = ledger.categories[catDef.id];
    const reconciledDays = roundDays(catLedger?.reconciledDays ?? 0);
    const projCount = catLedger?.projects.length ?? 0;
    totalProjects += projCount;

    let contentText = '';
    if (reconciledDays > 0) {
      const segments = ledger.document?.categorySegments?.[catDef.id] ?? [];
      const segLines = segments
        .map((seg) => formatSegmentLine(seg))
        .filter((line) => line.length > 0);

      if (segLines.length > 0) {
        const numbered =
          segLines.length > 1
            ? segLines.map((line, i) => `(${i + 1}) ${line}`).join('\n')
            : segLines[0];
        const intro = (ledger.document?.categoryExecutionIntro?.[catDef.id] ?? '').trim();
        contentText = intro ? `${intro}\n${numbered}` : numbered;
      } else if (catLedger && catLedger.projects.length > 0) {
        const fallbackLines = catLedger.projects.map((p, i) => {
          const prefix = p.shortCode ? `【${p.shortCode}】` : `${p.canonicalName}：`;
          const body = p.finalMilestoneSummary || '按计划推进年度任务。';
          return catLedger.projects.length > 1 ? `(${i + 1}) ${prefix}${body}` : `${prefix}${body}`;
        });
        contentText = fallbackLines.join('\n');
      }
    }

    const row = ws.getRow(rowIdx);
    row.getCell(1).value = catLedger?.fullLabel || catDef.fullLabel;
    row.getCell(2).value = contentText;
    row.getCell(3).value = projCount;
    row.getCell(4).value = reconciledDays;

    applyDataRowBaseStyle(row, 4, catDef.id % 2 === 0, {
      1: 'left',
      2: 'left',
      3: 'right',
      4: 'right',
    });

    row.getCell(1).font = {
      name: FONT_FAMILY,
      size: 10,
      bold: true,
      color: { argb: ARGB_ITEI_NAVY },
    };
    row.getCell(3).numFmt = '0';
    row.getCell(4).numFmt = '0.##';
    row.getCell(4).font = {
      name: FONT_FAMILY,
      size: 10,
      bold: reconciledDays > 0,
      color: { argb: reconciledDays > 0 ? ARGB_TEXT_PRIMARY : ARGB_TEXT_MUTED },
    };

    row.height = estimateRowHeight([{ text: contentText, colWidth: 82 }], 26);
  }

  // Row 15: 全年合计（带实时 SUM 公式）
  const totalRow = ws.getRow(15);
  totalRow.height = 28;
  totalRow.getCell(1).value = '全年合计';
  totalRow.getCell(2).value = coverage;
  totalRow.getCell(3).value = {
    formula: 'SUM(C7:C14)',
    result: totalProjects,
  };
  totalRow.getCell(4).value = {
    formula: 'SUM(D7:D14)',
    result: roundDays(ledger.totalAnnualDays),
  };

  for (let c = 1; c <= 4; c++) {
    const cell = totalRow.getCell(c);
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ARGB_SUBHEADER_BG } };
    cell.font = { name: FONT_FAMILY, size: 11, bold: true, color: { argb: ARGB_ITEI_NAVY } };
    cell.alignment = {
      horizontal: c >= 3 ? 'right' : 'left',
      vertical: 'middle',
      wrapText: true,
    };
    cell.border = SUBHEADER_BORDER;
  }
  totalRow.getCell(3).numFmt = '0';
  totalRow.getCell(4).numFmt = '0.##';

  ws.views = [{ state: 'frozen', xSplit: 1, ySplit: 6 }];
}

// ============================================================================
// Sheet 2: 各月进度明细（首列项目名称冻结，1-12 月直观对照，去除工程黑话列）
// ============================================================================

function buildSheet2MonthlyDetail(workbook: ExcelJS.Workbook, ledger: CanonicalAnnualLedger): void {
  const ws = workbook.addWorksheet('各月进度明细');
  const colSpecs: Array<{ key: string; width: number }> = [
    { key: 'projectName', width: 30 },
    { key: 'category', width: 18 },
    { key: 'progress', width: 20 },
  ];
  for (let m = 1; m <= 12; m++) {
    colSpecs.push({ key: `m${m}`, width: 20 });
  }
  colSpecs.push({ key: 'totalDays', width: 14 });
  ws.columns = colSpecs;

  const year = ledger.meta.year || ledger.document?.coverYear || 2026;
  const emp = ledger.meta.employeeName || ledger.document?.employeeName || '未填姓名';
  const dept = ledger.meta.department || ledger.document?.department || '未填部门';
  const coverage = formatCoveragePrompt(ledger.coveredMonths, ledger.missingMonths);

  styleBannerRow(ws, 1, 16, `${year}年度各月工作进度明细（${emp} · ${dept}｜${coverage}）`);

  styleTableHeaderRow(ws, 2, [
    '项目名称',
    '所属分类',
    '年度进展',
    '1月',
    '2月',
    '3月',
    '4月',
    '5月',
    '6月',
    '7月',
    '8月',
    '9月',
    '10月',
    '11月',
    '12月',
    '合计天数',
  ]);

  let currentRow = 3;
  let sumProjectDays = 0;

  if (ledger.projects.length === 0 && roundDays(ledger.totalAnnualDays) === 0) {
    const emptyRow = ws.getRow(currentRow);
    emptyRow.getCell(1).value = '暂无项目记录';
    emptyRow.getCell(2).value = '—';
    emptyRow.getCell(3).value = '—';
    for (let m = 1; m <= 12; m++) {
      emptyRow.getCell(3 + m).value = '—';
    }
    emptyRow.getCell(16).value = 0;
    applyDataRowBaseStyle(emptyRow, 16, false, { 16: 'right' });
    emptyRow.getCell(16).numFmt = '0.##';
    emptyRow.height = 24;
    currentRow++;
  } else {
    ledger.projects.forEach((project, idx) => {
      const row = ws.getRow(currentRow);
      const catName = ITEI_CATEGORY_MAP[project.categoryId]?.name ?? String(project.categoryId);
      const progressText = `${project.startPhase} → ${project.currentPhase}`;

      row.getCell(1).value = project.canonicalName;
      row.getCell(2).value = catName;
      row.getCell(3).value = progressText;

      const heightSamples: Array<{ text: string; colWidth: number }> = [
        { text: project.canonicalName, colWidth: 30 },
      ];

      for (let m = 1; m <= 12; m++) {
        const mCell = project.monthlyMatrix?.[m];
        const targetCell = row.getCell(3 + m);
        if (mCell && mCell.active) {
          const summary = (mCell.summaryText || '推进项目任务').trim();
          const cellStr = `${summary}（${formatDaysNumber(mCell.allocatedDays)}天）`;
          targetCell.value = cellStr;
          heightSamples.push({ text: cellStr, colWidth: 20 });
        } else {
          targetCell.value = '—';
        }
      }

      const projDays = roundDays(project.totalDays);
      sumProjectDays += projDays;
      row.getCell(16).value = projDays;

      const alignments: Partial<Record<number, ExcelJS.Alignment['horizontal']>> = {
        1: 'left',
        2: 'center',
        3: 'center',
        16: 'right',
      };
      for (let m = 1; m <= 12; m++) {
        const mCell = project.monthlyMatrix?.[m];
        alignments[3 + m] = mCell && mCell.active ? 'left' : 'center';
      }

      applyDataRowBaseStyle(row, 16, idx % 2 === 1, alignments);
      row.getCell(1).font = {
        name: FONT_FAMILY,
        size: 10,
        bold: true,
        color: { argb: ARGB_ITEI_NAVY },
      };
      for (let m = 1; m <= 12; m++) {
        const mCell = project.monthlyMatrix?.[m];
        if (!mCell || !mCell.active) {
          row.getCell(3 + m).font = {
            name: FONT_FAMILY,
            size: 10,
            color: { argb: ARGB_TEXT_MUTED },
          };
        }
      }
      row.getCell(16).numFmt = '0.##';
      row.getCell(16).font = {
        name: FONT_FAMILY,
        size: 10,
        bold: true,
        color: { argb: ARGB_TEXT_PRIMARY },
      };
      row.height = estimateRowHeight(heightSamples, 26);
      currentRow++;
    });
  }

  // 若存在未归到具体项目的零散天数差额，补充大白话行以确保两张表全年合计一致
  const nonProjectDiff = roundDays(ledger.totalAnnualDays - sumProjectDays);
  if (Math.abs(nonProjectDiff) >= 0.01) {
    const adjRow = ws.getRow(currentRow);
    adjRow.getCell(1).value = '其他零散工作';
    adjRow.getCell(2).value = '零散事项';
    adjRow.getCell(3).value = '—';
    for (let m = 1; m <= 12; m++) {
      adjRow.getCell(3 + m).value = '—';
    }
    adjRow.getCell(16).value = nonProjectDiff;
    const adjAlign: Partial<Record<number, ExcelJS.Alignment['horizontal']>> = {
      1: 'left',
      2: 'center',
      3: 'center',
      16: 'right',
    };
    for (let m = 1; m <= 12; m++) adjAlign[3 + m] = 'center';
    applyDataRowBaseStyle(adjRow, 16, false, adjAlign);
    adjRow.getCell(16).numFmt = '0.##';
    adjRow.height = 24;
    currentRow++;
  }

  const lastDataRow = currentRow - 1;

  // 合计行（带实时 SUM 公式）
  ws.mergeCells(`A${currentRow}:O${currentRow}`);
  const sumRow = ws.getRow(currentRow);
  sumRow.height = 28;
  sumRow.getCell(1).value = `全年合计（共 ${ledger.projects.length} 项工作）`;
  sumRow.getCell(16).value = {
    formula: `SUM(P3:P${lastDataRow})`,
    result: roundDays(ledger.totalAnnualDays),
  };

  for (let c = 1; c <= 16; c++) {
    const cell = sumRow.getCell(c);
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ARGB_SUBHEADER_BG } };
    cell.font = { name: FONT_FAMILY, size: 11, bold: true, color: { argb: ARGB_ITEI_NAVY } };
    cell.alignment = {
      horizontal: c === 16 ? 'right' : 'left',
      vertical: 'middle',
      wrapText: true,
    };
    cell.border = SUBHEADER_BORDER;
  }
  sumRow.getCell(16).numFmt = '0.##';

  ws.views = [{ state: 'frozen', xSplit: 1, ySplit: 2 }];
}

// ============================================================================
// Public Entrypoint: exportAnnualXlsx (2 张大白话工作表，所见即所得)
// ============================================================================

export async function exportAnnualXlsx(ledger: CanonicalAnnualLedger): Promise<Uint8Array> {
  const workbook = new WorkbookCtor();
  workbook.creator = 'ITEI 年度总结工作台';
  workbook.created = new Date();
  workbook.modified = new Date();
  workbook.calcProperties.fullCalcOnLoad = true;

  buildSheet1AnnualSummary(workbook, ledger);
  buildSheet2MonthlyDetail(workbook, ledger);

  const buf = await workbook.xlsx.writeBuffer();
  return new Uint8Array(buf as ArrayBuffer);
}
