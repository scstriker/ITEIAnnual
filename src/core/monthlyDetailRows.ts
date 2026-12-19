import { ITEI_CATEGORY_MAP, type CanonicalAnnualLedger } from './contract';

export const DETAIL_MONTHS = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12] as const;

export interface MonthlyDetailCell {
  active: boolean;
  allocatedDays: number;
  summaryText: string;
}

export interface MonthlyDetailProjectRow {
  projectId: string;
  canonicalName: string;
  categoryName: string;
  progressText: string;
  monthlyCells: Record<number, MonthlyDetailCell>;
  totalDays: number;
}

export interface NonProjectAdjustmentRow {
  rowId: '__non_project_adjustment__';
  label: '其他零散工作';
  categoryName: '零散事项';
  progressText: '—';
  totalDays: number;
}

export interface MonthlyDetailSheetData {
  projectRows: MonthlyDetailProjectRow[];
  nonProjectAdjustmentRow: NonProjectAdjustmentRow | null;
  sumProjectDays: number;
  nonProjectDiff: number;
  totalAnnualDays: number;
  projectCount: number;
  isEmpty: boolean;
}

function roundDays(val: number): number {
  if (!Number.isFinite(val)) return 0;
  return Math.round(val * 100) / 100;
}

export function buildMonthlyDetailSheetData(
  ledger: CanonicalAnnualLedger,
): MonthlyDetailSheetData {
  const projectRows: MonthlyDetailProjectRow[] = ledger.projects.map((project) => {
    const monthlyCells: Record<number, MonthlyDetailCell> = {};
    for (const m of DETAIL_MONTHS) {
      const mCell = project.monthlyMatrix?.[m];
      if (mCell && mCell.active) {
        monthlyCells[m] = {
          active: true,
          allocatedDays: roundDays(mCell.allocatedDays),
          summaryText: (mCell.summaryText ?? '').trim(),
        };
      } else {
        monthlyCells[m] = {
          active: false,
          allocatedDays: 0,
          summaryText: '',
        };
      }
    }

    return {
      projectId: project.projectId,
      canonicalName: project.canonicalName,
      categoryName: ITEI_CATEGORY_MAP[project.categoryId]?.name ?? String(project.categoryId),
      progressText: `${project.startPhase} → ${project.currentPhase}`,
      monthlyCells,
      totalDays: roundDays(project.totalDays),
    };
  });

  const sumProjectDays = roundDays(projectRows.reduce((sum, row) => sum + row.totalDays, 0));
  const totalAnnualDays = roundDays(ledger.totalAnnualDays);
  const nonProjectDiff = roundDays(totalAnnualDays - sumProjectDays);

  const nonProjectAdjustmentRow: NonProjectAdjustmentRow | null =
    Math.abs(nonProjectDiff) >= 0.01
      ? {
          rowId: '__non_project_adjustment__',
          label: '其他零散工作',
          categoryName: '零散事项',
          progressText: '—',
          totalDays: nonProjectDiff,
        }
      : null;

  return {
    projectRows,
    nonProjectAdjustmentRow,
    sumProjectDays,
    nonProjectDiff,
    totalAnnualDays,
    projectCount: projectRows.length,
    isEmpty: projectRows.length === 0 && nonProjectAdjustmentRow === null,
  };
}
