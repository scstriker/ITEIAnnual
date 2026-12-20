import { ITEI_CATEGORY_MAP, type CanonicalAnnualLedger, type CentiDays } from './contract';
import { centiDaysToDays, resolveCentiDaysFromNumberOrCenti } from './workdays';

export const DETAIL_MONTHS = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12] as const;

export interface MonthlyDetailCell {
  active: boolean;
  allocatedDays: number;
  allocatedCentiDays: CentiDays;
  summaryText: string;
}

export interface MonthlyDetailProjectRow {
  projectId: string;
  canonicalName: string;
  categoryName: string;
  progressText: string;
  monthlyCells: Record<number, MonthlyDetailCell>;
  totalDays: number;
  totalCentiDays: CentiDays;
}

export interface NonProjectAdjustmentRow {
  rowId: '__non_project_adjustment__';
  label: '其他零散工作';
  categoryName: '零散事项';
  progressText: '—';
  totalDays: number;
  totalCentiDays: CentiDays;
}

export interface MonthlyDetailSheetData {
  projectRows: MonthlyDetailProjectRow[];
  nonProjectAdjustmentRow: NonProjectAdjustmentRow | null;
  sumProjectDays: number;
  sumProjectCentiDays: CentiDays;
  nonProjectDiff: number;
  nonProjectDiffCentiDays: CentiDays;
  totalAnnualDays: number;
  totalAnnualCentiDays: CentiDays;
  projectCount: number;
  isEmpty: boolean;
}

export function buildMonthlyDetailSheetData(
  ledger: CanonicalAnnualLedger,
): MonthlyDetailSheetData {
  const projectRows: MonthlyDetailProjectRow[] = ledger.projects.map((project) => {
    const monthlyCells: Record<number, MonthlyDetailCell> = {};
    for (const m of DETAIL_MONTHS) {
      const mCell = project.monthlyMatrix?.[m];
      if (mCell && mCell.active) {
        const cellCenti =
          resolveCentiDaysFromNumberOrCenti(mCell.allocatedCentiDays, mCell.allocatedDays) ?? 0;
        monthlyCells[m] = {
          active: true,
          allocatedDays: centiDaysToDays(cellCenti),
          allocatedCentiDays: cellCenti,
          summaryText: (mCell.summaryText ?? '').trim(),
        };
      } else {
        monthlyCells[m] = {
          active: false,
          allocatedDays: 0,
          allocatedCentiDays: 0,
          summaryText: '',
        };
      }
    }

    const rowTotalCenti =
      resolveCentiDaysFromNumberOrCenti(project.totalCentiDays, project.totalDays) ?? 0;

    return {
      projectId: project.projectId,
      canonicalName: project.canonicalName,
      categoryName: ITEI_CATEGORY_MAP[project.categoryId]?.name ?? String(project.categoryId),
      progressText: `${project.startPhase} → ${project.currentPhase}`,
      monthlyCells,
      totalDays: centiDaysToDays(rowTotalCenti),
      totalCentiDays: rowTotalCenti,
    };
  });

  const sumProjectCentiDays = projectRows.reduce((sum, row) => sum + row.totalCentiDays, 0);
  const totalAnnualCentiDays =
    resolveCentiDaysFromNumberOrCenti(ledger.totalAnnualCentiDays, ledger.totalAnnualDays) ?? 0;
  const nonProjectDiffCentiDays = Math.max(0, totalAnnualCentiDays - sumProjectCentiDays);

  const sumProjectDays = centiDaysToDays(sumProjectCentiDays);
  const totalAnnualDays = centiDaysToDays(totalAnnualCentiDays);
  const nonProjectDiff = centiDaysToDays(nonProjectDiffCentiDays);

  const nonProjectAdjustmentRow: NonProjectAdjustmentRow | null =
    nonProjectDiffCentiDays > 0
      ? {
          rowId: '__non_project_adjustment__',
          label: '其他零散工作',
          categoryName: '零散事项',
          progressText: '—',
          totalDays: nonProjectDiff,
          totalCentiDays: nonProjectDiffCentiDays,
        }
      : null;

  return {
    projectRows,
    nonProjectAdjustmentRow,
    sumProjectDays,
    sumProjectCentiDays,
    nonProjectDiff,
    nonProjectDiffCentiDays,
    totalAnnualDays,
    totalAnnualCentiDays,
    projectCount: projectRows.length,
    isEmpty: projectRows.length === 0 && nonProjectAdjustmentRow === null,
  };
}
