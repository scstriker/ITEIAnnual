import type {
  ArbitrationKind,
  IngestionAnomalyType,
  RevisionDecisionMode,
} from '../core/contract';

export function formatDaysValue(val: number): string {
  const rounded = Math.round(val * 100) / 100;
  return Number.isInteger(rounded) ? String(rounded) : rounded.toFixed(1);
}

export function formatSignedDaysValue(val: number): string {
  const rounded = Math.round(val * 100) / 100;
  if (Math.abs(rounded) < 1e-6) {
    return '0';
  }
  const prefix = rounded > 0 ? '+' : '';
  return `${prefix}${formatDaysValue(rounded)}`;
}

export function getArbitrationKindLabel(kind: ArbitrationKind): string {
  switch (kind) {
    case 'HOURS_CONFLICT':
      return '工时差异';
    case 'PHANTOM_HOURS_CONFIRM':
      return '无正文工时';
    case 'ENTITY_MERGE':
      return '跨月更名';
    case 'CATEGORY_DRIFT':
      return '跨类归口';
    case 'FRAGMENT_DISCARD':
      return '残缺片段';
    case 'PHASE_REGRESSION':
      return '阶段回退';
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
      return '分项与小计不一致';
    case 'FORMULA_HARDCODE_DIFF':
      return '合计公式差异';
    case 'PHANTOM_HOURS':
      return '无正文工时';
    case 'TRUNCATED_FRAGMENT':
      return '残缺文本片段';
    case 'MISSING_EMPLOYEE_NAME':
      return '姓名缺失已自动识别';
    case 'STALE_SHEET2_DATE':
      return '附表日期残留';
    case 'BROKEN_SHEET2_BANNER':
      return '附表横幅错位已兼容';
    case 'MISSING_MONTHS':
      return '缺少部分月份';
    case 'DUPLICATE_MONTH_OVERRIDDEN':
      return '同月份已按新文件覆盖';
  }
}

export function getSegmentModeLabel(mode: RevisionDecisionMode): string {
  switch (mode) {
    case 'accepted':
      return '已审阅';
    case 'pending':
      return '待审阅';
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
