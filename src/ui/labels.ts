import type {
  ArbitrationKind,
  IngestionAnomalyType,
  RevisionDecisionMode,
} from '../core/contract';
import { formatCentiDays, formatSignedCentiDays, toCentiDays } from '../core/workdays';

export function formatDaysValue(val: number): string {
  if (!Number.isFinite(val) || val <= 0) {
    if (Number.isFinite(val) && val < 0) {
      return `-${formatCentiDays(toCentiDays(-val))}`;
    }
    return '0';
  }
  return formatCentiDays(toCentiDays(val));
}

export function formatSignedDaysValue(val: number): string {
  if (!Number.isFinite(val)) {
    return '0';
  }
  const signedCenti = val >= 0 ? toCentiDays(val) : -toCentiDays(-val);
  return formatSignedCentiDays(signedCenti);
}

export function getArbitrationKindLabel(kind: ArbitrationKind): string {
  switch (kind) {
    case 'HOURS_CONFLICT':
      return '天数对不上';
    case 'PHANTOM_HOURS_CONFIRM':
      return '有天数缺内容';
    case 'ENTITY_MERGE':
      return '疑似同一项工作';
    case 'CATEGORY_DRIFT':
      return '分类归属确认';
    case 'FRAGMENT_DISCARD':
      return '不完整文字';
    case 'PHASE_REGRESSION':
      return '进度顺序确认';
  }
}

export function isWarningArbitrationKind(kind: ArbitrationKind): boolean {
  return (
    kind === 'HOURS_CONFLICT' ||
    kind === 'PHANTOM_HOURS_CONFIRM' ||
    kind === 'FRAGMENT_DISCARD' ||
    kind === 'PHASE_REGRESSION'
  );
}

export function getAnomalyTypeLabel(type: IngestionAnomalyType): string {
  switch (type) {
    case 'HOURS_MISMATCH':
      return '明细合计与小计不一致';
    case 'FORMULA_HARDCODE_DIFF':
      return '总计数字对不上';
    case 'PHANTOM_HOURS':
      return '有天数缺工作内容';
    case 'TRUNCATED_FRAGMENT':
      return '文字不完整';
    case 'MISSING_EMPLOYEE_NAME':
      return '已自动识别姓名';
    case 'STALE_SHEET2_DATE':
      return '附表日期有残留';
    case 'BROKEN_SHEET2_BANNER':
      return '附表表头已自动兼容';
    case 'MISSING_MONTHS':
      return '缺少部分月份';
    case 'DUPLICATE_MONTH_OVERRIDDEN':
      return '同月份已按新文件更新';
    case 'UNASSIGNED_MONTH':
      return '待人工指定月份';
    case 'CONFLICTING_SHEET_PERIOD':
      return '表内周期月份存在冲突';
    case 'MONTH_SLOT_DISCREPANCY':
      return '已按人工指定月份绑定';
    case 'INVALID_WORKDAY_VALUE':
      return '工时数值异常';
  }
}

export function getSegmentModeLabel(mode: RevisionDecisionMode): string {
  switch (mode) {
    case 'accepted':
      return '完整版';
    case 'pending':
      return '完整版';
    case 'concise':
      return '精简版';
    case 'reverted':
      return '月报原句';
    case 'custom':
      return '已手动修改';
  }
}

export function inferMonthFromFilename(filename: string): number | null {
  const cnMatch = filename.match(/(1[0-2]|0?[1-9])\s*月/);
  if (cnMatch) {
    return Number(cnMatch[1]);
  }
  const isoMatch = filename.match(/20\d{2}[-_.]?(1[0-2]|0[1-9])(?!\d)/);
  if (isoMatch) {
    return Number(isoMatch[1]);
  }
  return null;
}

export async function readFileBytes(file: File): Promise<Uint8Array> {
  if (typeof file.arrayBuffer === 'function') {
    const ab = await file.arrayBuffer();
    return new Uint8Array(ab);
  }
  const ab = await new Response(file).arrayBuffer();
  return new Uint8Array(ab);
}
