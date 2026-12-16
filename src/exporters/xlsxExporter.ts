import ExcelJS from 'exceljs';
import {
  ITEI_CATEGORIES,
  ITEI_CATEGORY_MAP,
  resolveActiveSegmentText,
  type ArbitrationItem,
  type ArbitrationKind,
  type CanonicalAnnualLedger,
  type CanonicalProject,
  type IngestionAnomaly,
  type IngestionAnomalyType,
  type ITEICategoryId,
  type RevisionSegment,
  type SheetProjectRow,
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
const ARGB_WARN_TEXT = 'FFB81C27';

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
  return Number.isInteger(r) ? String(r) : String(r);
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
  const coveredStr = coveredMonths.length > 0 ? `覆盖月份：${formatMonthList(coveredMonths)}` : '未导入月度记录';
  const missingStr =
    missingMonths.length > 0 ? `；未覆盖/缺失月份：${formatMonthList(missingMonths)}` : '；全年12个月完整覆盖';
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

function estimateRowHeight(texts: Array<{ text: string; colWidth: number }>, minHeight = 24): number {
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
  return Math.min(260, Math.max(minHeight, maxLines * 16 + 8));
}

function styleBannerRow(ws: ExcelJS.Worksheet, rowNumber: number, colCount: number, text: string): void {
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
  title: string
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
  alignments: Partial<Record<number, ExcelJS.Alignment['horizontal']>> = {}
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

function resolveProjectActiveSummary(
  project: CanonicalProject,
  segmentByProjectId: Map<string, RevisionSegment>
): string {
  const seg = segmentByProjectId.get(project.projectId);
  if (seg) {
    const text = resolveActiveSegmentText(seg).replace(/^[，,：:；;\s]+/u, '').trim();
    if (text) return text;
  }
  return (project.finalMilestoneSummary || project.canonicalName)
    .replace(/^[，,：:；;\s]+/u, '')
    .trim();
}

function normalizeMatchToken(s: string): string {
  return s
    .toLowerCase()
    .replace(/[\s【】[\]()（）《》“”"'：:、，,。·\-_/]/g, '')
    .trim();
}

// ============================================================================
// Sheet 1: 年度工作分类汇总
// ============================================================================

function buildSheet1CategorySummary(workbook: ExcelJS.Workbook, ledger: CanonicalAnnualLedger): void {
  const ws = workbook.addWorksheet('年度工作分类汇总');
  ws.columns = [
    { key: 'category', width: 24 },
    { key: 'content', width: 78 },
    { key: 'reportedDays', width: 16 },
    { key: 'itemizedDays', width: 16 },
    { key: 'reconciledDays', width: 18 },
  ];

  const year = ledger.meta.year || ledger.document?.coverYear || 2026;
  const emp = ledger.meta.employeeName || ledger.document?.employeeName || '未署名';
  const dept = ledger.meta.department || ledger.document?.department || '未填部门';
  const coverage = formatCoveragePrompt(ledger.coveredMonths, ledger.missingMonths);

  styleBannerRow(
    ws,
    1,
    5,
    `${year}年度工作总结分类汇总表（${emp} · ${dept}）\n${coverage}`
  );

  styleTableHeaderRow(ws, 2, [
    '序号/分类',
    '年度工作总结内容（消歧归并后）',
    '月报账面累计(天)',
    '分项提取累计(天)',
    '年度核定工作量(天)',
  ]);

  let sumReported = 0;
  let sumItemized = 0;

  for (const catDef of ITEI_CATEGORIES) {
    const rowIdx = 2 + catDef.id; // Rows 3..10
    const catLedger = ledger.categories[catDef.id];
    const reportedDays = roundDays(catLedger?.reportedDaysSum ?? 0);
    const itemizedDays = roundDays(catLedger?.itemizedDaysSum ?? 0);
    const reconciledDays = roundDays(catLedger?.reconciledDays ?? 0);

    sumReported += reportedDays;
    sumItemized += itemizedDays;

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
      // Note: If reconciledDays > 0 solely from nonProjectDaysAdjustment (E-02 phantom hours)
      // and both segments and projects are empty, contentText remains '' without fabricating fake items.
    }

    const row = ws.getRow(rowIdx);
    row.getCell(1).value = catLedger?.fullLabel || catDef.fullLabel;
    row.getCell(2).value = contentText;
    row.getCell(3).value = reportedDays;
    row.getCell(4).value = itemizedDays;
    row.getCell(5).value = reconciledDays;

    applyDataRowBaseStyle(row, 5, catDef.id % 2 === 0, {
      1: 'left',
      2: 'left',
      3: 'right',
      4: 'right',
      5: 'right',
    });

    row.getCell(1).font = {
      name: FONT_FAMILY,
      size: 10,
      bold: true,
      color: { argb: ARGB_ITEI_NAVY },
    };
    row.getCell(3).numFmt = '0.##';
    row.getCell(4).numFmt = '0.##';
    row.getCell(5).numFmt = '0.##';
    row.getCell(5).font = {
      name: FONT_FAMILY,
      size: 10,
      bold: reconciledDays > 0,
      color: { argb: reconciledDays > 0 ? ARGB_TEXT_PRIMARY : ARGB_TEXT_MUTED },
    };

    row.height = estimateRowHeight([{ text: contentText, colWidth: 78 }], 26);
  }

  // Row 11: 合计 (live Excel SUM formulas + exact workday conservation)
  ws.mergeCells('A11:B11');
  const totalRow = ws.getRow(11);
  totalRow.height = 28;
  totalRow.getCell(1).value = '合计';
  totalRow.getCell(3).value = {
    formula: 'SUM(C3:C10)',
    result: roundDays(sumReported),
  };
  totalRow.getCell(4).value = {
    formula: 'SUM(D3:D10)',
    result: roundDays(sumItemized),
  };
  totalRow.getCell(5).value = {
    formula: 'SUM(E3:E10)',
    result: roundDays(ledger.totalAnnualDays),
  };

  for (let c = 1; c <= 5; c++) {
    const cell = totalRow.getCell(c);
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ARGB_SUBHEADER_BG } };
    cell.font = { name: FONT_FAMILY, size: 11, bold: true, color: { argb: ARGB_ITEI_NAVY } };
    cell.alignment = {
      horizontal: c <= 2 ? 'center' : 'right',
      vertical: 'middle',
      wrapText: true,
    };
    cell.border = SUBHEADER_BORDER;
    if (c >= 3) {
      cell.numFmt = '0.##';
    }
  }

  ws.views = [{ state: 'frozen', xSplit: 1, ySplit: 2 }];
}

// ============================================================================
// Sheet 2: 项目全周期演进矩阵
// ============================================================================

function formatAliasesAndFission(
  project: CanonicalProject,
  projectById: Map<string, CanonicalProject>
): string {
  const parts: string[] = [];
  if (project.shortCode) {
    parts.push(`简称：${project.shortCode}`);
  }
  const distinctAliases = Array.from(
    new Set(
      project.aliases
        .map((a) => a.trim())
        .filter((a) => a && a !== project.canonicalName)
    )
  );
  if (distinctAliases.length > 0) {
    parts.push(`曾用名：${distinctAliases.join(' / ')}`);
  }
  if (project.parentProjectId) {
    const parent = projectById.get(project.parentProjectId);
    parts.push(
      `拆分自：${project.parentProjectId}${parent ? `(${parent.canonicalName})` : ''}`
    );
  }
  if (project.childProjectIds && project.childProjectIds.length > 0) {
    const childrenDesc = project.childProjectIds
      .map((cid) => {
        const child = projectById.get(cid);
        return child ? `${cid}(${child.canonicalName})` : cid;
      })
      .join('、');
    parts.push(`拆分派生子项：${childrenDesc}`);
  }
  return parts.length > 0 ? parts.join('\n') : '—';
}

function formatProjectMilestoneAndStatus(
  project: CanonicalProject,
  segmentByProjectId: Map<string, RevisionSegment>
): string {
  const lines: string[] = [];
  const summary = resolveProjectActiveSummary(project, segmentByProjectId);
  if (summary) lines.push(summary);

  if (project.latestStateMetrics.length > 0) {
    const metricsStr = project.latestStateMetrics
      .map((m) => `${m.key}: ${m.valueText}`)
      .join('；');
    lines.push(`终态指标：${metricsStr}`);
  }
  if (project.accumulatedDeliverables.length > 0) {
    const delivStr = project.accumulatedDeliverables.map((d) => d.valueText).join('；');
    lines.push(`累计产出：${delivStr}`);
  }
  if (project.hasPhaseRegression) {
    lines.push('提示：存在跨月阶段回退记录，请结合多期任务核验');
  }
  return lines.join('\n') || '—';
}

function buildSheet2EvolutionMatrix(
  workbook: ExcelJS.Workbook,
  ledger: CanonicalAnnualLedger,
  segmentByProjectId: Map<string, RevisionSegment>
): void {
  const ws = workbook.addWorksheet('项目全周期演进矩阵');
  const colSpecs: Array<{ key: string; width: number }> = [
    { key: 'projectId', width: 14 },
    { key: 'category', width: 20 },
    { key: 'canonicalName', width: 30 },
    { key: 'aliasesFission', width: 28 },
    { key: 'startPhase', width: 12 },
    { key: 'currentPhase', width: 12 },
  ];
  for (let m = 1; m <= 12; m++) {
    colSpecs.push({ key: `m${m}`, width: 22 });
  }
  colSpecs.push({ key: 'totalDays', width: 16 });
  colSpecs.push({ key: 'milestoneStatus', width: 42 });
  ws.columns = colSpecs;

  const year = ledger.meta.year || ledger.document?.coverYear || 2026;
  const emp = ledger.meta.employeeName || ledger.document?.employeeName || '未署名';
  const dept = ledger.meta.department || ledger.document?.department || '未填部门';

  styleBannerRow(
    ws,
    1,
    20,
    `${year}年度项目全周期演进矩阵（${emp} · ${dept}｜${formatCoveragePrompt(
      ledger.coveredMonths,
      ledger.missingMonths
    )}）`
  );

  const headers = [
    '项目编号',
    '所属业务大类',
    '规范项目名称',
    '曾用名/裂变关联',
    '起始阶段',
    '当前阶段',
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
    '全年累计天数',
    '核心成果与最新状态',
  ];
  styleTableHeaderRow(ws, 2, headers);

  const projectById = new Map<string, CanonicalProject>(
    ledger.projects.map((p) => [p.projectId, p])
  );

  let currentRow = 3;
  let sumProjectDays = 0;
  const activeCountByMonth: Record<number, number> = {};
  for (let m = 1; m <= 12; m++) activeCountByMonth[m] = 0;

  if (ledger.projects.length === 0 && roundDays(ledger.totalAnnualDays) === 0) {
    // Ensure valid Excel formula range S3:S3 when 0 projects exist
    const emptyRow = ws.getRow(currentRow);
    emptyRow.getCell(1).value = '—';
    emptyRow.getCell(2).value = '—';
    emptyRow.getCell(3).value = '暂无归并项目记录';
    emptyRow.getCell(4).value = '—';
    emptyRow.getCell(5).value = '—';
    emptyRow.getCell(6).value = '—';
    for (let m = 1; m <= 12; m++) {
      emptyRow.getCell(6 + m).value = '—';
    }
    emptyRow.getCell(19).value = 0;
    emptyRow.getCell(20).value = '—';
    applyDataRowBaseStyle(emptyRow, 20, false, { 1: 'center', 19: 'right' });
    emptyRow.getCell(19).numFmt = '0.##';
    emptyRow.height = 24;
    currentRow++;
  } else {
    ledger.projects.forEach((project, idx) => {
      const row = ws.getRow(currentRow);
      const catLabel = ITEI_CATEGORY_MAP[project.categoryId]?.fullLabel ?? String(project.categoryId);
      const aliasesText = formatAliasesAndFission(project, projectById);
      const milestoneText = formatProjectMilestoneAndStatus(project, segmentByProjectId);

      row.getCell(1).value = project.projectId;
      row.getCell(2).value = catLabel;
      row.getCell(3).value = project.canonicalName;
      row.getCell(4).value = aliasesText;
      row.getCell(5).value = project.startPhase;
      row.getCell(6).value = project.currentPhase;

      const heightSamples: Array<{ text: string; colWidth: number }> = [
        { text: project.canonicalName, colWidth: 30 },
        { text: aliasesText, colWidth: 28 },
        { text: milestoneText, colWidth: 42 },
      ];

      for (let m = 1; m <= 12; m++) {
        const mCell = project.monthlyMatrix?.[m];
        const targetCell = row.getCell(6 + m);
        if (mCell && mCell.active) {
          activeCountByMonth[m] += 1;
          const phase = mCell.phase ?? project.currentPhase;
          const summary = (mCell.summaryText || '推进项目任务').trim();
          const cellStr = `[${phase}] ${summary} (${formatDaysNumber(mCell.allocatedDays)}天)`;
          targetCell.value = cellStr;
          heightSamples.push({ text: cellStr, colWidth: 22 });
        } else {
          targetCell.value = '—';
        }
      }

      const projDays = roundDays(project.totalDays);
      sumProjectDays += projDays;
      row.getCell(19).value = projDays;
      row.getCell(20).value = milestoneText;

      const alignments: Partial<Record<number, ExcelJS.Alignment['horizontal']>> = {
        1: 'center',
        5: 'center',
        6: 'center',
        19: 'right',
      };
      for (let m = 1; m <= 12; m++) {
        const mCell = project.monthlyMatrix?.[m];
        alignments[6 + m] = mCell && mCell.active ? 'left' : 'center';
      }

      applyDataRowBaseStyle(row, 20, idx % 2 === 1, alignments);
      row.getCell(3).font = {
        name: FONT_FAMILY,
        size: 10,
        bold: true,
        color: { argb: ARGB_ITEI_NAVY },
      };
      for (let m = 1; m <= 12; m++) {
        const mCell = project.monthlyMatrix?.[m];
        if (!mCell || !mCell.active) {
          row.getCell(6 + m).font = {
            name: FONT_FAMILY,
            size: 10,
            color: { argb: ARGB_TEXT_MUTED },
          };
        }
      }
      row.getCell(19).numFmt = '0.##';
      row.getCell(19).font = {
        name: FONT_FAMILY,
        size: 10,
        bold: true,
        color: { argb: ARGB_TEXT_PRIMARY },
      };
      row.height = estimateRowHeight(heightSamples, 28);
      currentRow++;
    });
  }

  const lastProjectOnlyRow = currentRow - 1;
  const nonProjectDiff = roundDays(ledger.totalAnnualDays - sumProjectDays);
  if (Math.abs(nonProjectDiff) >= 0.01) {
    // Preserve exact workday conservation between Sheet 1 and Sheet 2 when phantom/non-project adjustment exists
    const adjRow = ws.getRow(currentRow);
    adjRow.getCell(1).value = 'ADJ-00';
    adjRow.getCell(2).value = '非项目零散调差';
    adjRow.getCell(3).value = '其他零散核定工时补差';
    adjRow.getCell(4).value = '见审计日志中的无正文工时与零散补差记录';
    adjRow.getCell(5).value = '—';
    adjRow.getCell(6).value = '—';
    for (let m = 1; m <= 12; m++) {
      adjRow.getCell(6 + m).value = '—';
    }
    adjRow.getCell(19).value = nonProjectDiff;
    adjRow.getCell(20).value = '用于保障分类汇总与项目台账全年核定总工时一致';

    const adjAlign: Partial<Record<number, ExcelJS.Alignment['horizontal']>> = {
      1: 'center',
      5: 'center',
      6: 'center',
      19: 'right',
    };
    for (let m = 1; m <= 12; m++) adjAlign[6 + m] = 'center';
    applyDataRowBaseStyle(adjRow, 20, false, adjAlign);
    adjRow.getCell(19).numFmt = '0.##';
    adjRow.height = 26;
    currentRow++;
  }

  const lastDataRow = currentRow - 1;

  // Footer Row A: 全年核定总工时（天） with live SUM formula
  ws.mergeCells(`A${currentRow}:R${currentRow}`);
  const sumRow = ws.getRow(currentRow);
  sumRow.height = 28;
  sumRow.getCell(1).value = '合计（全年核定工作量守恒校验）';
  sumRow.getCell(19).value = {
    formula: `SUM(S3:S${lastDataRow})`,
    result: roundDays(ledger.totalAnnualDays),
  };
  sumRow.getCell(20).value = `覆盖项目 ${ledger.projects.length} 项`;
  for (let c = 1; c <= 20; c++) {
    const cell = sumRow.getCell(c);
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ARGB_SUBHEADER_BG } };
    cell.font = { name: FONT_FAMILY, size: 11, bold: true, color: { argb: ARGB_ITEI_NAVY } };
    cell.alignment = {
      horizontal: c === 19 ? 'right' : c <= 18 ? 'center' : 'left',
      vertical: 'middle',
      wrapText: true,
    };
    cell.border = SUBHEADER_BORDER;
  }
  sumRow.getCell(19).numFmt = '0.##';
  currentRow++;

  // Footer Row B: 当月活跃项目数（项） with live COUNTIF formulas across 1月..12月
  ws.mergeCells(`A${currentRow}:F${currentRow}`);
  const countRow = ws.getRow(currentRow);
  countRow.height = 24;
  countRow.getCell(1).value = '当月并行活跃项目数（项）';
  for (let m = 1; m <= 12; m++) {
    const colLetter = colIndexToLetter(6 + m);
    if (lastProjectOnlyRow >= 3) {
      countRow.getCell(6 + m).value = {
        formula: `COUNTIF(${colLetter}3:${colLetter}${lastProjectOnlyRow},"<>—")`,
        result: ledger.projects.length === 0 ? 0 : activeCountByMonth[m],
      };
    } else {
      countRow.getCell(6 + m).value = 0;
    }
  }
  countRow.getCell(19).value = ledger.projects.length;
  countRow.getCell(20).value = '按月统计活跃执行项目密度';
  for (let c = 1; c <= 20; c++) {
    const cell = countRow.getCell(c);
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ARGB_BANNER_BG } };
    cell.font = { name: FONT_FAMILY, size: 10, bold: true, color: { argb: ARGB_TEXT_MUTED } };
    cell.alignment = {
      horizontal: c >= 7 && c <= 19 ? 'center' : c <= 6 ? 'center' : 'left',
      vertical: 'middle',
      wrapText: true,
    };
    cell.border = THIN_GRID_BORDER;
  }

  ws.views = [{ state: 'frozen', xSplit: 3, ySplit: 2 }];
}

// ============================================================================
// Sheet 3: 标志性成果与项目台账
// ============================================================================

interface FlagshipRowData {
  kind: '支撑类' | '技术类';
  name: string;
  breakthrough: string;
  monthsText: string;
  days: number | null;
  ownerDept: string;
}

interface MergedProjectLedgerRow {
  nature: '纵向项目' | '横向项目' | '成果转化';
  name: string;
  sourceOrType: string;
  contractAmountWan: number | null;
  receivedAmountWan: number | null;
  executionSummary: string;
}

interface ExtractedIpStandardRow {
  outputType: string;
  title: string;
  venueOrOrg: string;
  issueOrStage: string;
  authorsAndRank: string;
  grantOrSpanRef: string;
}

function collectFlagshipRows(
  ledger: CanonicalAnnualLedger,
  segmentByProjectId: Map<string, RevisionSegment>
): FlagshipRowData[] {
  const emp = ledger.meta.employeeName || ledger.document?.employeeName || '未署名';
  const dept = ledger.meta.department || ledger.document?.department || '未填部门';
  const ownerDept = `${emp}（${dept}）`;

  const supportCatIds = new Set<ITEICategoryId>([5, 7]);
  const supportProjects = ledger.projects.filter((p) => supportCatIds.has(p.categoryId));
  const techProjects = ledger.projects.filter((p) => !supportCatIds.has(p.categoryId));

  const rows: FlagshipRowData[] = [];

  if (supportProjects.length > 0) {
    for (const p of supportProjects) {
      rows.push({
        kind: '支撑类',
        name: p.canonicalName,
        breakthrough: resolveProjectActiveSummary(p, segmentByProjectId),
        monthsText: formatMonthList(p.activeMonths),
        days: roundDays(p.totalDays),
        ownerDept,
      });
    }
  } else if (ledger.document?.flagshipSupportAchievements?.trim()) {
    rows.push({
      kind: '支撑类',
      name: '行业监管与标准化综合支撑成果',
      breakthrough: ledger.document.flagshipSupportAchievements.trim(),
      monthsText: formatMonthList(ledger.coveredMonths),
      days: null,
      ownerDept,
    });
  }

  if (techProjects.length > 0) {
    for (const p of techProjects) {
      rows.push({
        kind: '技术类',
        name: p.canonicalName,
        breakthrough: resolveProjectActiveSummary(p, segmentByProjectId),
        monthsText: formatMonthList(p.activeMonths),
        days: roundDays(p.totalDays),
        ownerDept,
      });
    }
  } else if (ledger.document?.flagshipTechAchievements?.trim()) {
    rows.push({
      kind: '技术类',
      name: '关键核心技术攻关与平台研发成果',
      breakthrough: ledger.document.flagshipTechAchievements.trim(),
      monthsText: formatMonthList(ledger.coveredMonths),
      days: null,
      ownerDept,
    });
  }

  return rows;
}

function collectProjectExecutionRows(
  ledger: CanonicalAnnualLedger,
  segmentByProjectId: Map<string, RevisionSegment>
): MergedProjectLedgerRow[] {
  // 1. Aggregate Sheet2 records across months by normalized (tableType, name)
  interface AggSheetProj {
    tableType: SheetProjectRow['tableType'];
    name: string;
    normName: string;
    projectTypeOrSource?: string;
    contractAmountWan: number | null;
    receivedAmountWan: number | null;
    months: number[];
    matched: boolean;
  }

  const aggMap = new Map<string, AggSheetProj>();
  for (const r of ledger.projectSheetRecords ?? []) {
    const norm = normalizeMatchToken(r.name);
    if (!norm) continue;
    const key = `${r.tableType}::${norm}`;
    const existing = aggMap.get(key);
    if (!existing) {
      aggMap.set(key, {
        tableType: r.tableType,
        name: r.name.trim(),
        normName: norm,
        projectTypeOrSource: r.projectTypeOrSource?.trim(),
        contractAmountWan: r.contractAmountWan ?? null,
        receivedAmountWan: r.receivedAmountWan ?? null,
        months: [r.month],
        matched: false,
      });
    } else {
      if (!existing.months.includes(r.month)) existing.months.push(r.month);
      if (r.projectTypeOrSource?.trim()) existing.projectTypeOrSource = r.projectTypeOrSource.trim();
      if (r.contractAmountWan !== null && r.contractAmountWan !== undefined) {
        existing.contractAmountWan = Math.max(existing.contractAmountWan ?? 0, r.contractAmountWan);
      }
      if (r.receivedAmountWan !== null && r.receivedAmountWan !== undefined) {
        existing.receivedAmountWan = Math.max(existing.receivedAmountWan ?? 0, r.receivedAmountWan);
      }
    }
  }

  const aggList = Array.from(aggMap.values());
  const results: MergedProjectLedgerRow[] = [];

  // 2. Combine Cat 1 & Cat 3 projects with matching Sheet2 records
  const targetProjects = ledger.projects.filter(
    (p) => p.categoryId === 1 || p.categoryId === 3
  );

  for (const proj of targetProjects) {
    const nature: MergedProjectLedgerRow['nature'] =
      proj.categoryId === 1 ? '纵向项目' : '横向项目';
    const expectedTableType = proj.categoryId === 1 ? 'longitudinal' : 'horizontal';
    const candidateTokens = [
      proj.canonicalName,
      proj.shortCode ?? '',
      ...proj.aliases,
    ]
      .map(normalizeMatchToken)
      .filter((t) => t.length >= 2);

    const matchedSheetRec = aggList.find((agg) => {
      if (agg.matched || agg.tableType !== expectedTableType) return false;
      return candidateTokens.some(
        (tok) => agg.normName.includes(tok) || tok.includes(agg.normName)
      );
    });

    if (matchedSheetRec) {
      matchedSheetRec.matched = true;
    }

    const summary = resolveProjectActiveSummary(proj, segmentByProjectId);
    results.push({
      nature,
      name: proj.canonicalName,
      sourceOrType:
        matchedSheetRec?.projectTypeOrSource ||
        (proj.categoryId === 1 ? '纵向科研课题' : '横向技术服务合同'),
      contractAmountWan: matchedSheetRec?.contractAmountWan ?? null,
      receivedAmountWan: matchedSheetRec?.receivedAmountWan ?? null,
      executionSummary: `[${proj.currentPhase}] ${summary}（全年投入 ${formatDaysNumber(
        proj.totalDays
      )} 天，活跃月份：${formatMonthList(proj.activeMonths)}）`,
    });
  }

  // 3. Append any unmatched Sheet2 project records (including industrialization / 成果转化)
  const natureMap: Record<SheetProjectRow['tableType'], MergedProjectLedgerRow['nature']> = {
    longitudinal: '纵向项目',
    horizontal: '横向项目',
    industrialization: '成果转化',
  };

  for (const agg of aggList) {
    if (agg.matched) continue;
    results.push({
      nature: natureMap[agg.tableType],
      name: agg.name,
      sourceOrType: agg.projectTypeOrSource || '月报项目情况附表提取',
      contractAmountWan: agg.contractAmountWan,
      receivedAmountWan: agg.receivedAmountWan,
      executionSummary: `月报项目情况表登记（涉及月份：${formatMonthList(agg.months)}）`,
    });
  }

  return results;
}

function classifyIpOutputType(text: string): string {
  if (/专利|ZL\d/i.test(text)) return '发明/实用新型专利';
  if (/软著|软件著作权|著作权/.test(text)) return '软件著作权';
  if (/标准|规范|导则|SWG\d+|IEC|ISO|GB\/T|T\//i.test(text)) return '技术标准规范';
  if (/论文|期刊|学报|SCI|EI/i.test(text)) return '学术论文/专著';
  return '知识产权与技术成果';
}

function collectIpAndStandardRows(ledger: CanonicalAnnualLedger): ExtractedIpStandardRow[] {
  const emp = ledger.meta.employeeName || ledger.document?.employeeName || '本人';
  const seenKeys = new Set<string>();
  const rows: ExtractedIpStandardRow[] = [];

  // 1. Direct Sheet3 ipRecords
  for (const ip of ledger.ipRecords ?? []) {
    const title = (ip.title ?? '').trim();
    if (!title) continue;
    const dedupKey = normalizeMatchToken(`${title}::${ip.grantNo ?? ''}`);
    if (seenKeys.has(dedupKey)) continue;
    seenKeys.add(dedupKey);

    const authorRankParts: string[] = [];
    if (ip.authors?.trim()) authorRankParts.push(ip.authors.trim());
    if (ip.rank?.trim()) authorRankParts.push(`排名:${ip.rank.trim()}`);

    rows.push({
      outputType: classifyIpOutputType(`${title} ${ip.venue ?? ''} ${ip.grantNo ?? ''}`),
      title,
      venueOrOrg: ip.venue?.trim() || '月报知识产权附表',
      issueOrStage: ip.issue?.trim() || `${ip.month}月填报`,
      authorsAndRank: authorRankParts.join('｜') || emp,
      grantOrSpanRef: ip.grantNo?.trim() || `${ip.month}月附表`,
    });
  }

  // 2. Accumulated patent / 软著 / standard / paper deliverables extracted from projects
  const ipKeywordRegex = /专利|软著|著作权|标准|草案|送审稿|报批稿|论文|期刊|专著/;

  for (const proj of ledger.projects) {
    for (const deliv of proj.accumulatedDeliverables ?? []) {
      const combined = `${deliv.key} ${deliv.valueText}`;
      if (!ipKeywordRegex.test(combined) && proj.categoryId !== 7) continue;

      const dedupKey = normalizeMatchToken(deliv.valueText);
      if (!dedupKey || seenKeys.has(dedupKey)) continue;
      seenKeys.add(dedupKey);

      rows.push({
        outputType: classifyIpOutputType(combined),
        title: deliv.valueText.trim(),
        venueOrOrg: proj.canonicalName,
        issueOrStage: `${deliv.month}月阶段产出（${proj.currentPhase}）`,
        authorsAndRank: emp,
        grantOrSpanRef: deliv.sourceSpanId,
      });
    }

    // Also include Category 7 (标准化工作) projects if none of their deliverables already captured them
    if (proj.categoryId === 7) {
      const summary = (proj.finalMilestoneSummary || proj.canonicalName).trim();
      const dedupKey = normalizeMatchToken(summary);
      const alreadyCovered = Array.from(seenKeys).some(
        (k) => k.includes(normalizeMatchToken(proj.canonicalName)) || dedupKey.includes(k)
      );
      if (!alreadyCovered && dedupKey) {
        seenKeys.add(dedupKey);
        rows.push({
          outputType: '技术标准规范',
          title: proj.canonicalName,
          venueOrOrg: '标准化工作组 / 归口标委会',
          issueOrStage: `${proj.currentPhase}（${formatMonthList(proj.activeMonths)}）`,
          authorsAndRank: emp,
          grantOrSpanRef: proj.allSourceSpanIds.join(', ') || proj.projectId,
        });
      }
    }
  }

  return rows;
}

function buildSheet3FlagshipAndLedgers(
  workbook: ExcelJS.Workbook,
  ledger: CanonicalAnnualLedger,
  segmentByProjectId: Map<string, RevisionSegment>
): void {
  const ws = workbook.addWorksheet('标志性成果与项目台账');
  ws.columns = [
    { key: 'c1', width: 10 },
    { key: 'c2', width: 22 },
    { key: 'c3', width: 32 },
    { key: 'c4', width: 42 },
    { key: 'c5', width: 18 },
    { key: 'c6', width: 18 },
    { key: 'c7', width: 38 },
  ];

  const year = ledger.meta.year || ledger.document?.coverYear || 2026;
  const emp = ledger.meta.employeeName || ledger.document?.employeeName || '未署名';
  const dept = ledger.meta.department || ledger.document?.department || '未填部门';

  styleBannerRow(
    ws,
    1,
    7,
    `${year}年度标志性工作成果与项目/知识产权台账（${emp} · ${dept}｜适配部门汇总直拷格式）`
  );

  let r = 2;

  // --------------------------------------------------------------------------
  // Section A: 年度标志性工作成果
  // --------------------------------------------------------------------------
  styleSectionSubheaderRow(ws, r++, 7, '一、年度标志性工作成果（支撑类 / 技术类）');
  styleTableHeaderRow(ws, r++, [
    '序号',
    '成果类别[支撑类/技术类]',
    '成果/项目名称',
    '核心突破与量化成效',
    '涉及月份',
    '核定工时(天)',
    '完成人/所属部门',
  ]);

  const flagshipRows = collectFlagshipRows(ledger, segmentByProjectId);
  if (flagshipRows.length === 0) {
    const empty = ws.getRow(r++);
    empty.values = ['—', '—', '暂无标志性成果记录', '—', '—', 0, `${emp}（${dept}）`];
    applyDataRowBaseStyle(empty, 7, false, { 1: 'center', 2: 'center', 6: 'right' });
    empty.height = 24;
  } else {
    flagshipRows.forEach((item, idx) => {
      const row = ws.getRow(r++);
      row.getCell(1).value = idx + 1;
      row.getCell(2).value = item.kind;
      row.getCell(3).value = item.name;
      row.getCell(4).value = item.breakthrough;
      row.getCell(5).value = item.monthsText;
      row.getCell(6).value = item.days ?? '—';
      row.getCell(7).value = item.ownerDept;

      applyDataRowBaseStyle(row, 7, idx % 2 === 1, {
        1: 'center',
        2: 'center',
        5: 'center',
        6: item.days !== null ? 'right' : 'center',
      });
      row.getCell(2).font = {
        name: FONT_FAMILY,
        size: 10,
        bold: true,
        color: { argb: ARGB_ITEI_NAVY },
      };
      if (item.days !== null) row.getCell(6).numFmt = '0.##';
      row.height = estimateRowHeight(
        [
          { text: item.name, colWidth: 32 },
          { text: item.breakthrough, colWidth: 42 },
        ],
        26
      );
    });
  }

  r++; // Spacer row

  // --------------------------------------------------------------------------
  // Section B: 科研与技术服务项目执行清单
  // --------------------------------------------------------------------------
  styleSectionSubheaderRow(
    ws,
    r++,
    7,
    '二、科研与技术服务项目执行清单（纵向课题 / 横向合同 / 成果转化）'
  );
  styleTableHeaderRow(ws, r++, [
    '序号',
    '项目性质',
    '项目（合同）名称',
    '项目类型/委托来源',
    '合同/课题经费(万元)',
    '年度到款金额(万元)',
    '年度执行进展与投入工时',
  ]);

  const projExecRows = collectProjectExecutionRows(ledger, segmentByProjectId);
  const secBStartRow = r;
  let sumContractWan = 0;
  let sumReceivedWan = 0;

  if (projExecRows.length === 0) {
    const empty = ws.getRow(r++);
    empty.values = ['—', '—', '暂无科研或技术服务合同记录', '—', 0, 0, '—'];
    applyDataRowBaseStyle(empty, 7, false, { 1: 'center', 2: 'center', 5: 'right', 6: 'right' });
    empty.getCell(5).numFmt = '0.##';
    empty.getCell(6).numFmt = '0.##';
    empty.height = 24;
  } else {
    projExecRows.forEach((item, idx) => {
      const row = ws.getRow(r++);
      const contractVal = item.contractAmountWan !== null ? roundDays(item.contractAmountWan) : 0;
      const receivedVal = item.receivedAmountWan !== null ? roundDays(item.receivedAmountWan) : 0;
      sumContractWan += contractVal;
      sumReceivedWan += receivedVal;

      row.getCell(1).value = idx + 1;
      row.getCell(2).value = item.nature;
      row.getCell(3).value = item.name;
      row.getCell(4).value = item.sourceOrType;
      row.getCell(5).value = item.contractAmountWan !== null ? contractVal : 0;
      row.getCell(6).value = item.receivedAmountWan !== null ? receivedVal : 0;
      row.getCell(7).value = item.executionSummary;

      applyDataRowBaseStyle(row, 7, idx % 2 === 1, {
        1: 'center',
        2: 'center',
        5: 'right',
        6: 'right',
      });
      row.getCell(3).font = {
        name: FONT_FAMILY,
        size: 10,
        bold: true,
        color: { argb: ARGB_TEXT_PRIMARY },
      };
      row.getCell(5).numFmt = '0.##';
      row.getCell(6).numFmt = '0.##';
      row.height = estimateRowHeight(
        [
          { text: item.name, colWidth: 32 },
          { text: item.sourceOrType, colWidth: 42 },
          { text: item.executionSummary, colWidth: 38 },
        ],
        26
      );
    });
  }

  const secBEndRow = r - 1;
  const secBTotalRow = ws.getRow(r++);
  secBTotalRow.height = 26;
  secBTotalRow.getCell(1).value = '小计';
  secBTotalRow.getCell(2).value = `共 ${projExecRows.length} 项`;
  secBTotalRow.getCell(3).value = '—';
  secBTotalRow.getCell(4).value = '经费合计（万元）';
  secBTotalRow.getCell(5).value = {
    formula: `SUM(E${secBStartRow}:E${secBEndRow})`,
    result: roundDays(sumContractWan),
  };
  secBTotalRow.getCell(6).value = {
    formula: `SUM(F${secBStartRow}:F${secBEndRow})`,
    result: roundDays(sumReceivedWan),
  };
  secBTotalRow.getCell(7).value = '支持直接复制汇总至部门年度项目台账';
  for (let c = 1; c <= 7; c++) {
    const cell = secBTotalRow.getCell(c);
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ARGB_SUBHEADER_BG } };
    cell.font = { name: FONT_FAMILY, size: 10, bold: true, color: { argb: ARGB_ITEI_NAVY } };
    cell.alignment = {
      horizontal: c === 5 || c === 6 ? 'right' : c <= 4 ? 'center' : 'left',
      vertical: 'middle',
      wrapText: true,
    };
    cell.border = SUBHEADER_BORDER;
  }
  secBTotalRow.getCell(5).numFmt = '0.##';
  secBTotalRow.getCell(6).numFmt = '0.##';

  r++; // Spacer row

  // --------------------------------------------------------------------------
  // Section C: 知识产权与标准产出提取清单
  // --------------------------------------------------------------------------
  styleSectionSubheaderRow(
    ws,
    r++,
    7,
    '三、知识产权与标准产出提取清单（专利 / 软著 / 标准规范 / 论文专著）'
  );
  styleTableHeaderRow(ws, r++, [
    '序号',
    '产出类型',
    '成果/标准/知识产权名称',
    '发表刊物/归口组织/依托项目',
    '刊期/研制状态',
    '作者/完成人及排名',
    '授权号/标准号/溯源出处',
  ]);

  const ipStdRows = collectIpAndStandardRows(ledger);
  if (ipStdRows.length === 0) {
    const empty = ws.getRow(r++);
    empty.values = ['—', '—', '暂无知识产权或标准产出记录', '—', '—', '—', '—'];
    applyDataRowBaseStyle(empty, 7, false, { 1: 'center', 2: 'center' });
    empty.height = 24;
  } else {
    ipStdRows.forEach((item, idx) => {
      const row = ws.getRow(r++);
      row.getCell(1).value = idx + 1;
      row.getCell(2).value = item.outputType;
      row.getCell(3).value = item.title;
      row.getCell(4).value = item.venueOrOrg;
      row.getCell(5).value = item.issueOrStage;
      row.getCell(6).value = item.authorsAndRank;
      row.getCell(7).value = item.grantOrSpanRef;

      applyDataRowBaseStyle(row, 7, idx % 2 === 1, {
        1: 'center',
        2: 'center',
      });
      row.height = estimateRowHeight(
        [
          { text: item.title, colWidth: 32 },
          { text: item.venueOrOrg, colWidth: 42 },
          { text: item.grantOrSpanRef, colWidth: 38 },
        ],
        26
      );
    });
  }

  ws.views = [{ state: 'frozen', xSplit: 0, ySplit: 1 }];
}

// ============================================================================
// Sheet 4: 工时审计与消歧溯源日志
// ============================================================================

const SEVERITY_LABEL: Record<IngestionAnomaly['severity'], string> = {
  info: '提示',
  warning: '待确认',
  error: '错误',
};

const ANOMALY_TYPE_LABEL: Record<IngestionAnomalyType, string> = {
  HOURS_MISMATCH: '分项与小计不一致',
  FORMULA_HARDCODE_DIFF: '合计值与分项和不一致',
  PHANTOM_HOURS: '无正文工时',
  TRUNCATED_FRAGMENT: '残缺片段',
  MISSING_EMPLOYEE_NAME: '姓名缺失补全',
  STALE_SHEET2_DATE: '附表日期陈旧',
  BROKEN_SHEET2_BANNER: '附表表头错位',
  MISSING_MONTHS: '缺失月份提示',
  DUPLICATE_MONTH_OVERRIDDEN: '同月重复覆盖',
};

const ARBITRATION_KIND_LABEL: Record<ArbitrationKind, string> = {
  HOURS_CONFLICT: '工时差异',
  PHANTOM_HOURS_CONFIRM: '无正文工时',
  ENTITY_MERGE: '跨月更名',
  CATEGORY_DRIFT: '跨类归口',
  FRAGMENT_DISCARD: '残缺片段',
  PHASE_REGRESSION: '阶段回退',
};

function formatAnomalyDecision(a: IngestionAnomaly): string {
  const details: string[] = [`级别：${SEVERITY_LABEL[a.severity] ?? a.severity}`];
  if (a.cellDays !== undefined) details.push(`账面=${formatDaysNumber(a.cellDays)}天`);
  if (a.itemizedSumDays !== undefined) details.push(`分项和=${formatDaysNumber(a.itemizedSumDays)}天`);
  if (a.recommendedDays !== undefined) details.push(`推荐核定=${formatDaysNumber(a.recommendedDays)}天`);
  return details.join('｜');
}

function formatArbitrationDecision(arb: ArbitrationItem): string {
  const selected = arb.options.find((o) => o.optionId === arb.selectedOptionId);
  const isRecommended = arb.selectedOptionId === arb.recommendedOptionId;
  if (!selected) {
    return `已选方案ID: ${arb.selectedOptionId}`;
  }
  const tag = isRecommended ? '采纳推荐裁决' : '人工自定义裁决';
  return `[${tag}] ${selected.label}（${selected.description}）`;
}

function extractArbitrationCellRef(arb: ArbitrationItem): string {
  for (const quote of arb.evidenceQuotes ?? []) {
    const m = quote.match(/\b([A-Z]\d{1,2})\b/);
    if (m) return m[1];
  }
  if (arb.categoryId) {
    return `B${2 + arb.categoryId}`;
  }
  return '跨单元格';
}

function buildSheet4AuditAndProvenance(
  workbook: ExcelJS.Workbook,
  ledger: CanonicalAnnualLedger
): void {
  const ws = workbook.addWorksheet('工时审计与消歧溯源日志');
  ws.columns = [
    { key: 'c1', width: 18 },
    { key: 'c2', width: 24 },
    { key: 'c3', width: 16 },
    { key: 'c4', width: 22 },
    { key: 'c5', width: 34 },
    { key: 'c6', width: 36 },
    { key: 'c7', width: 28 },
    { key: 'c8', width: 42 },
  ];

  const year = ledger.meta.year || ledger.document?.coverYear || 2026;
  const emp = ledger.meta.employeeName || ledger.document?.employeeName || '未署名';
  const dept = ledger.meta.department || ledger.document?.department || '未填部门';

  styleBannerRow(
    ws,
    1,
    8,
    `${year}年度工时审计、冲突仲裁与跨月实体消歧溯源日志（${emp} · ${dept}）`
  );

  let r = 2;

  // --------------------------------------------------------------------------
  // Section A: 月报原始异常与工时仲裁记录
  // --------------------------------------------------------------------------
  styleSectionSubheaderRow(ws, r++, 8, '一、月报原始异常与工时仲裁记录');
  styleTableHeaderRow(ws, r++, [
    '记录编号',
    '审计/仲裁类别',
    '涉及月份',
    '单元格定位',
    '关联业务大类',
    '异常或冲突问题摘要',
    '选定裁决与处理结果',
    '原始证据Span与摘录',
  ]);

  const totalAuditCount = (ledger.anomalies?.length ?? 0) + (ledger.arbitrations?.length ?? 0);
  if (totalAuditCount === 0) {
    const empty = ws.getRow(r++);
    empty.values = ['—', '零异常通过', '全年', '—', '全部8大类', '未检出账实工时冲突或脏数据异常', '自动校验通过', '—'];
    applyDataRowBaseStyle(empty, 8, false, { 1: 'center', 3: 'center', 4: 'center' });
    empty.height = 24;
  } else {
    let idxCounter = 0;

    for (const anom of ledger.anomalies ?? []) {
      const row = ws.getRow(r++);
      const catText = anom.categoryId
        ? ITEI_CATEGORY_MAP[anom.categoryId]?.fullLabel ?? String(anom.categoryId)
        : '全局/附表';
      const decisionText = formatAnomalyDecision(anom);
      const evidenceText = anom.spanId ?? '—';

      row.getCell(1).value = anom.id;
      row.getCell(2).value = `月报核查 / ${ANOMALY_TYPE_LABEL[anom.type] ?? anom.type}`;
      row.getCell(3).value = anom.month ? `${anom.month}月` : '跨月/全年';
      row.getCell(4).value = anom.cellRef || '—';
      row.getCell(5).value = catText;
      row.getCell(6).value = anom.message;
      row.getCell(7).value = decisionText;
      row.getCell(8).value = evidenceText;

      applyDataRowBaseStyle(row, 8, idxCounter % 2 === 1, {
        1: 'center',
        3: 'center',
        4: 'center',
      });
      if (anom.severity === 'error' || anom.severity === 'warning') {
        row.getCell(2).font = {
          name: FONT_FAMILY,
          size: 10,
          bold: true,
          color: { argb: ARGB_WARN_TEXT },
        };
      }
      row.height = estimateRowHeight(
        [
          { text: anom.message, colWidth: 36 },
          { text: decisionText, colWidth: 28 },
        ],
        26
      );
      idxCounter++;
    }

    for (const arb of ledger.arbitrations ?? []) {
      const row = ws.getRow(r++);
      const catText = arb.categoryId
        ? ITEI_CATEGORY_MAP[arb.categoryId]?.fullLabel ?? String(arb.categoryId)
        : '跨业务大类';
      const issueSummary = `${arb.title}：${arb.summary}`;
      const decisionText = formatArbitrationDecision(arb);
      const evidenceParts = [
        ...(arb.evidenceSpans ?? []),
        ...(arb.evidenceQuotes ?? []),
      ].filter(Boolean);
      const evidenceText = evidenceParts.join('\n') || '—';

      row.getCell(1).value = arb.id;
      row.getCell(2).value = `核定处理 / ${ARBITRATION_KIND_LABEL[arb.kind] ?? arb.kind}`;
      row.getCell(3).value = arb.month ? `${arb.month}月` : '跨月';
      row.getCell(4).value = extractArbitrationCellRef(arb);
      row.getCell(5).value = catText;
      row.getCell(6).value = issueSummary;
      row.getCell(7).value = decisionText;
      row.getCell(8).value = evidenceText;

      applyDataRowBaseStyle(row, 8, idxCounter % 2 === 1, {
        1: 'center',
        3: 'center',
        4: 'center',
      });
      row.getCell(7).font = {
        name: FONT_FAMILY,
        size: 10,
        bold: true,
        color: { argb: ARGB_ITEI_NAVY },
      };
      row.height = estimateRowHeight(
        [
          { text: issueSummary, colWidth: 36 },
          { text: decisionText, colWidth: 28 },
          { text: evidenceText, colWidth: 42 },
        ],
        28
      );
      idxCounter++;
    }
  }

  r++; // Spacer row

  // --------------------------------------------------------------------------
  // Section B: 跨月实体消歧与归并映射表
  // --------------------------------------------------------------------------
  styleSectionSubheaderRow(ws, r++, 8, '二、跨月实体消歧与归并映射表');
  styleTableHeaderRow(ws, r++, [
    '项目编号',
    '规范项目名称',
    '主归属业务大类',
    '观测出现类别(游移记录)',
    '曾用名与别名集合',
    '父子裂变关联(DAG)',
    '核定总工时(天)',
    '全量溯源SpanID列表',
  ]);

  if (ledger.projects.length === 0) {
    const empty = ws.getRow(r++);
    empty.values = ['—', '暂无项目实体', '—', '—', '—', '—', 0, '—'];
    applyDataRowBaseStyle(empty, 8, false, { 1: 'center', 7: 'right' });
    empty.getCell(7).numFmt = '0.##';
    empty.height = 24;
  } else {
    ledger.projects.forEach((proj, idx) => {
      const row = ws.getRow(r++);
      const primaryCat = ITEI_CATEGORY_MAP[proj.categoryId]?.fullLabel ?? String(proj.categoryId);
      const observedCats =
        proj.observedCategories && proj.observedCategories.length > 0
          ? proj.observedCategories
              .map((cid) => ITEI_CATEGORY_MAP[cid]?.fullLabel ?? String(cid))
              .join(' → ')
          : primaryCat;
      const driftBadge =
        proj.observedCategories && proj.observedCategories.length > 1
          ? `[跨类游移] ${observedCats}`
          : observedCats;

      const distinctAliases = Array.from(
        new Set(
          proj.aliases
            .map((a) => a.trim())
            .filter((a) => a && a !== proj.canonicalName)
        )
      );
      const aliasesStr = distinctAliases.length > 0 ? distinctAliases.join('；') : '—';
      const fissionParts: string[] = [];
      if (proj.parentProjectId) fissionParts.push(`父项目: ${proj.parentProjectId}`);
      if (proj.childProjectIds && proj.childProjectIds.length > 0) {
        fissionParts.push(`拆分派生子项目: ${proj.childProjectIds.join(', ')}`);
      }
      const fissionStr = fissionParts.length > 0 ? fissionParts.join('｜') : '独立推进';
      const spanIdsStr =
        proj.allSourceSpanIds && proj.allSourceSpanIds.length > 0
          ? proj.allSourceSpanIds.join(', ')
          : '—';

      row.getCell(1).value = proj.projectId;
      row.getCell(2).value = proj.shortCode
        ? `${proj.canonicalName}（${proj.shortCode}）`
        : proj.canonicalName;
      row.getCell(3).value = primaryCat;
      row.getCell(4).value = driftBadge;
      row.getCell(5).value = aliasesStr;
      row.getCell(6).value = fissionStr;
      row.getCell(7).value = roundDays(proj.totalDays);
      row.getCell(8).value = spanIdsStr;

      applyDataRowBaseStyle(row, 8, idx % 2 === 1, {
        1: 'center',
        7: 'right',
      });
      row.getCell(2).font = {
        name: FONT_FAMILY,
        size: 10,
        bold: true,
        color: { argb: ARGB_ITEI_NAVY },
      };
      row.getCell(7).numFmt = '0.##';
      row.height = estimateRowHeight(
        [
          { text: aliasesStr, colWidth: 34 },
          { text: fissionStr, colWidth: 36 },
          { text: spanIdsStr, colWidth: 42 },
        ],
        26
      );
    });
  }

  ws.views = [{ state: 'frozen', xSplit: 0, ySplit: 1 }];
}

// ============================================================================
// Public Exporter API
// ============================================================================

export async function exportAnnualXlsx(ledger: CanonicalAnnualLedger): Promise<Uint8Array> {
  const workbook = new WorkbookCtor();
  workbook.creator = 'ITEIAnnual';
  workbook.lastModifiedBy = ledger.meta.employeeName || 'ITEIAnnual';
  workbook.created = new Date();
  workbook.modified = new Date();
  workbook.calcProperties.fullCalcOnLoad = true;

  // Build quick lookup from projectId -> active RevisionSegment
  const segmentByProjectId = new Map<string, RevisionSegment>();
  if (ledger.document?.categorySegments) {
    for (const catDef of ITEI_CATEGORIES) {
      const segs = ledger.document.categorySegments[catDef.id] ?? [];
      for (const seg of segs) {
        if (seg.projectId && !segmentByProjectId.has(seg.projectId)) {
          segmentByProjectId.set(seg.projectId, seg);
        }
      }
    }
  }

  buildSheet1CategorySummary(workbook, ledger);
  buildSheet2EvolutionMatrix(workbook, ledger, segmentByProjectId);
  buildSheet3FlagshipAndLedgers(workbook, ledger, segmentByProjectId);
  buildSheet4AuditAndProvenance(workbook, ledger);

  const buf = await workbook.xlsx.writeBuffer();
  return new Uint8Array(buf as ArrayBuffer);
}
