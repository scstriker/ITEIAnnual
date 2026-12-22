/**
 * 整数工时单位（CentiDays：1 天 === 100 单位）边界解析、Hamilton 分摊与五层独立守恒断言模块
 */

import {
  ITEI_CATEGORIES,
  type ArbitrationItem,
  type ArbitrationOption,
  type CanonicalProject,
  type CategoryLedger,
  type CentiDays,
  type ITEICategoryId,
  type MonthlyReportParsed,
  type RawWorkItem,
  type SourceSpanId,
} from './contract';

export type InvalidWorkdayReason = 'negative' | 'invalid_number' | 'out_of_range';

export type ParsedWorkdayResult =
  | { kind: 'blank' }
  | {
      kind: 'valid';
      centiDays: CentiDays;
      isExplicitZero: boolean;
      rawText: string;
      wasRounded: boolean;
    }
  | {
      kind: 'invalid';
      reason: InvalidWorkdayReason;
      rawText: string;
      message: string;
    };

export interface ParseDecimalWorkdaysOptions {
  maxDays?: number;
}

const MAX_SAFE_CENTI_BIG = BigInt(Number.MAX_SAFE_INTEGER);
const MAX_SAFE_DAYS_BOUND = Number.MAX_SAFE_INTEGER / 100;

export function isNonNegativeCentiDays(value: unknown): value is CentiDays {
  return typeof value === 'number' && Number.isSafeInteger(value) && value >= 0;
}

function splitUnsignedDecimalDigits(unsignedText: string): { intPart: string; fracPart: string } {
  const dotIdx = unsignedText.indexOf('.');
  if (dotIdx < 0) {
    return { intPart: unsignedText || '0', fracPart: '' };
  }
  const intPart = unsignedText.slice(0, dotIdx) || '0';
  const fracPart = unsignedText.slice(dotIdx + 1);
  return { intPart, fracPart };
}

function expandScientificToPlainDecimal(text: string): string {
  const lower = text.toLowerCase();
  const expIdx = lower.indexOf('e');
  let mantissa = lower;
  let exponent = 0;

  if (expIdx >= 0) {
    mantissa = lower.slice(0, expIdx);
    exponent = Number(lower.slice(expIdx + 1));
  }

  const dotIdx = mantissa.indexOf('.');
  const digits = dotIdx >= 0 ? mantissa.slice(0, dotIdx) + mantissa.slice(dotIdx + 1) : mantissa;
  const intLen = dotIdx >= 0 ? dotIdx : mantissa.length;
  const newDotPos = intLen + exponent;

  let plain: string;
  if (newDotPos <= 0) {
    plain = `0.${'0'.repeat(-newDotPos)}${digits}`;
  } else if (newDotPos >= digits.length) {
    plain = `${digits}${'0'.repeat(newDotPos - digits.length)}`;
  } else {
    plain = `${digits.slice(0, newDotPos)}.${digits.slice(newDotPos)}`;
  }

  const cleanedDotIdx = plain.indexOf('.');
  if (cleanedDotIdx < 0) {
    const stripped = plain.replace(/^0+/, '');
    return stripped.length > 0 ? stripped : '0';
  }
  const intPart = plain.slice(0, cleanedDotIdx).replace(/^0+/, '') || '0';
  const fracPart = plain.slice(cleanedDotIdx + 1).replace(/0+$/, '');
  return fracPart.length > 0 ? `${intPart}.${fracPart}` : intPart;
}

function floatToPlainDecimalString(num: number): string {
  if (num === 0) {
    return '0';
  }
  return expandScientificToPlainDecimal(num >= 1e11 ? String(num) : num.toPrecision(15));
}

function exceedsMaxDaysExact(intPart: string, fracPart: string, maxDays: number): boolean {
  if (!Number.isFinite(maxDays) || maxDays < 0 || maxDays > MAX_SAFE_DAYS_BOUND) {
    return maxDays < 0;
  }
  const maxDecimalText = floatToPlainDecimalString(maxDays);
  const { intPart: maxInt, fracPart: maxFrac } = splitUnsignedDecimalDigits(maxDecimalText);
  const padLen = Math.max(fracPart.length, maxFrac.length, 2);
  const lhs = BigInt(intPart + fracPart.padEnd(padLen, '0'));
  const rhs = BigInt(maxInt + maxFrac.padEnd(padLen, '0'));
  return lhs > rhs;
}

export function parseDecimalWorkdaysToCentiDays(
  raw: unknown,
  options?: ParseDecimalWorkdaysOptions,
): ParsedWorkdayResult {
  if (raw === null || raw === undefined) {
    return { kind: 'blank' };
  }

  if (typeof raw === 'string') {
    const trimmedRaw = raw.replace(/\u3000/g, ' ').trim();
    if (trimmedRaw.length === 0) {
      return { kind: 'blank' };
    }

    const normalized = trimmedRaw
      .normalize('NFKC')
      .replace(/\u2212/g, '-')
      .trim()
      .replace(/\s*(?:天|工作日)$/u, '')
      .trim();

    const match = normalized.match(/^([+-])?(\d+(?:\.\d+)?|\.\d+)$/);
    if (!match) {
      return {
        kind: 'invalid',
        reason: 'invalid_number',
        rawText: trimmedRaw,
        message: '错误：工时格式无效，请输入非负有效数字。',
      };
    }

    const sign = match[1];
    const { intPart, fracPart } = splitUnsignedDecimalDigits(match[2]);
    const allZeroDigits = /^0+$/.test(intPart) && /^0*$/.test(fracPart);

    if (sign === '-' && !allZeroDigits) {
      return {
        kind: 'invalid',
        reason: 'negative',
        rawText: trimmedRaw,
        message: '错误：工时不能为负数。',
      };
    }

    if (options?.maxDays !== undefined && exceedsMaxDaysExact(intPart, fracPart, options.maxDays)) {
      return {
        kind: 'invalid',
        reason: 'out_of_range',
        rawText: trimmedRaw,
        message: '错误：工时超出允许上限范围。',
      };
    }

    const f1 = fracPart[0] ?? '0';
    const f2 = fracPart[1] ?? '0';
    const rest = fracPart.slice(2);
    const hasNonZeroRemainder = /[1-9]/.test(rest);
    const thirdDigit = rest.length > 0 ? rest.charCodeAt(0) - 48 : 0;

    let centiBig = BigInt(intPart) * 100n + BigInt(f1) * 10n + BigInt(f2);
    if (thirdDigit >= 5) {
      centiBig += 1n;
    }

    if (centiBig > MAX_SAFE_CENTI_BIG) {
      return {
        kind: 'invalid',
        reason: 'out_of_range',
        rawText: trimmedRaw,
        message: '错误：工时超出安全整数上限。',
      };
    }

    if (
      options?.maxDays !== undefined &&
      Number.isFinite(options.maxDays) &&
      options.maxDays >= 0 &&
      options.maxDays <= MAX_SAFE_DAYS_BOUND
    ) {
      const { intPart: maxInt, fracPart: maxFrac } = splitUnsignedDecimalDigits(
        floatToPlainDecimalString(options.maxDays),
      );
      const maxF1 = maxFrac[0] ?? '0';
      const maxF2 = maxFrac[1] ?? '0';
      const maxThird = maxFrac.length > 2 ? maxFrac.charCodeAt(2) - 48 : 0;
      const maxCentiBig =
        BigInt(maxInt) * 100n + BigInt(maxF1) * 10n + BigInt(maxF2) + (maxThird >= 5 ? 1n : 0n);
      if (centiBig > maxCentiBig) {
        return {
          kind: 'invalid',
          reason: 'out_of_range',
          rawText: trimmedRaw,
          message: '错误：工时超出允许上限范围。',
        };
      }
    }

    const centiDays = centiBig === 0n ? 0 : Number(centiBig);
    return {
      kind: 'valid',
      centiDays,
      isExplicitZero: allZeroDigits,
      rawText: trimmedRaw,
      wasRounded: hasNonZeroRemainder,
    };
  }

  if (typeof raw === 'number') {
    const rawText = Object.is(raw, -0) ? '0' : String(raw);
    if (!Number.isFinite(raw)) {
      return {
        kind: 'invalid',
        reason: 'invalid_number',
        rawText,
        message: '错误：工时不是有效有限数字。',
      };
    }
    if (raw < 0) {
      return {
        kind: 'invalid',
        reason: 'negative',
        rawText,
        message: '错误：工时不能为负数。',
      };
    }
    if (raw > MAX_SAFE_DAYS_BOUND) {
      return {
        kind: 'invalid',
        reason: 'out_of_range',
        rawText,
        message: '错误：工时超出安全整数上限。',
      };
    }
    if (raw === 0) {
      if (options?.maxDays !== undefined && options.maxDays < 0) {
        return {
          kind: 'invalid',
          reason: 'out_of_range',
          rawText: '0',
          message: '错误：工时超出允许上限范围。',
        };
      }
      return {
        kind: 'valid',
        centiDays: 0,
        isExplicitZero: true,
        rawText: '0',
        wasRounded: false,
      };
    }

    const plainDecimal = floatToPlainDecimalString(raw);
    const parsed = parseDecimalWorkdaysToCentiDays(plainDecimal, options);
    if (parsed.kind !== 'valid') {
      return parsed.kind === 'invalid' ? { ...parsed, rawText } : parsed;
    }
    return {
      kind: 'valid',
      centiDays: parsed.centiDays,
      isExplicitZero: false,
      rawText,
      wasRounded: parsed.wasRounded || parsed.centiDays === 0,
    };
  }

  return {
    kind: 'invalid',
    reason: 'invalid_number',
    rawText: String(raw),
    message: '错误：工时格式无效，请输入非负有效数字。',
  };
}

export function toCentiDays(days: number): CentiDays {
  if (typeof days !== 'number' || !Number.isFinite(days) || days < 0 || days > MAX_SAFE_DAYS_BOUND) {
    throw new Error('错误：工时必须为非负有效数字。');
  }
  const parsed = parseDecimalWorkdaysToCentiDays(floatToPlainDecimalString(days));
  if (parsed.kind !== 'valid' || !isNonNegativeCentiDays(parsed.centiDays)) {
    throw new Error('错误：工时必须为非负有效数字。');
  }
  return parsed.centiDays;
}

export function centiDaysToDays(centiDays: CentiDays): number {
  if (!isNonNegativeCentiDays(centiDays)) {
    throw new Error('错误：整数工时单位必须为非负安全整数。');
  }
  return centiDays === 0 ? 0 : centiDays / 100;
}

export function formatCentiDays(centiDays: CentiDays): string {
  if (!isNonNegativeCentiDays(centiDays)) {
    throw new Error('错误：整数工时单位必须为非负安全整数。');
  }
  const big = BigInt(centiDays);
  const whole = (big / 100n).toString();
  const rem = Number(big % 100n);
  if (rem === 0) {
    return whole;
  }
  if (rem % 10 === 0) {
    return `${whole}.${rem / 10}`;
  }
  return `${whole}.${String(rem).padStart(2, '0')}`;
}

export function formatSignedCentiDays(deltaCentiDays: number): string {
  if (typeof deltaCentiDays !== 'number' || !Number.isSafeInteger(deltaCentiDays)) {
    throw new Error('错误：工时差额必须为安全整数。');
  }
  if (deltaCentiDays === 0) {
    return '0';
  }
  if (deltaCentiDays > 0) {
    return `+${formatCentiDays(deltaCentiDays)}`;
  }
  return `-${formatCentiDays(-deltaCentiDays)}`;
}

export function resolveCentiDaysFromNumberOrCenti(
  centiValue: CentiDays | null | undefined,
  floatDaysFallback: number | null | undefined,
): CentiDays | null {
  if (centiValue !== null && centiValue !== undefined) {
    if (!isNonNegativeCentiDays(centiValue)) {
      throw new Error('错误：整数工时单位必须为非负安全整数。');
    }
    return centiValue;
  }
  if (floatDaysFallback !== null && floatDaysFallback !== undefined) {
    return toCentiDays(floatDaysFallback);
  }
  return null;
}

export function allocateCentiDays(
  totalCentiDays: CentiDays,
  weights?: readonly number[],
): CentiDays[] {
  if (!isNonNegativeCentiDays(totalCentiDays)) {
    throw new Error('错误：待分摊总工时必须为非负安全整数。');
  }
  if (!weights || weights.length === 0) {
    return [];
  }
  const n = weights.length;
  for (let i = 0; i < n; i++) {
    if (!isNonNegativeCentiDays(weights[i])) {
      throw new Error('错误：分摊权重必须为非负安全整数。');
    }
  }
  if (totalCentiDays === 0) {
    return new Array<CentiDays>(n).fill(0);
  }

  let totalWeightBig = 0n;
  for (let i = 0; i < n; i++) {
    totalWeightBig += BigInt(weights[i]);
  }

  const effectiveWeights: readonly number[] =
    totalWeightBig === 0n ? new Array<number>(n).fill(1) : weights;
  const W = totalWeightBig === 0n ? BigInt(n) : totalWeightBig;
  const M = BigInt(totalCentiDays);

  const allocations = new Array<CentiDays>(n);
  const remainders = new Array<bigint>(n);
  let floorSum = 0;

  for (let i = 0; i < n; i++) {
    const prod = M * BigInt(effectiveWeights[i]);
    const fl = Number(prod / W);
    allocations[i] = fl;
    remainders[i] = prod % W;
    floorSum += fl;
  }

  const remaining = totalCentiDays - floorSum;
  if (remaining > 0) {
    const indices = Array.from({ length: n }, (_, i) => i);
    indices.sort((a, b) => {
      if (remainders[b] !== remainders[a]) {
        return remainders[b] > remainders[a] ? 1 : -1;
      }
      if (effectiveWeights[b] !== effectiveWeights[a]) {
        return effectiveWeights[b] - effectiveWeights[a];
      }
      return a - b;
    });

    for (let k = 0; k < remaining; k++) {
      allocations[indices[k]] += 1;
    }
  }

  return allocations;
}

export function allocateCentiDaysEvenly(totalCentiDays: CentiDays, count: number): CentiDays[] {
  if (!isNonNegativeCentiDays(totalCentiDays)) {
    throw new Error('错误：待分摊总工时必须为非负安全整数。');
  }
  if (typeof count !== 'number' || !Number.isSafeInteger(count) || count < 0) {
    throw new Error('错误：分摊项数必须为非负安全整数。');
  }
  if (count === 0) {
    return [];
  }
  return allocateCentiDays(totalCentiDays, new Array<number>(count).fill(1));
}

export function allocatePermilleShares(categoryCentiDays: readonly CentiDays[]): number[] | null {
  if (categoryCentiDays.length === 0) {
    return null;
  }
  let sumBig = 0n;
  for (let i = 0; i < categoryCentiDays.length; i++) {
    if (!isNonNegativeCentiDays(categoryCentiDays[i])) {
      throw new Error('错误：分类工时必须为非负安全整数。');
    }
    sumBig += BigInt(categoryCentiDays[i]);
  }
  if (sumBig === 0n) {
    return null;
  }
  return allocateCentiDays(1000, categoryCentiDays);
}

export interface WorkdayConservationLocator {
  spanId?: string;
  entityId?: string;
  cellKey?: string;
  categoryId?: ITEICategoryId;
}

export class WorkdayConservationError extends Error {
  readonly layer: 1 | 2 | 3 | 4 | 5;
  readonly locator: WorkdayConservationLocator;

  constructor(
    layer: 1 | 2 | 3 | 4 | 5,
    message: string,
    locator: WorkdayConservationLocator = {},
  ) {
    const normalizedMessage = message.startsWith('错误：') ? message : `错误：${message}`;
    super(normalizedMessage);
    this.name = 'WorkdayConservationError';
    this.layer = layer;
    this.locator = locator;
    Object.setPrototypeOf(this, new.target.prototype);
  }
}

export interface WorkdayConservationInput {
  reports: readonly MonthlyReportParsed[];
  discardedSpanIds?: ReadonlySet<SourceSpanId> | readonly SourceSpanId[];
  arbitrations?: readonly ArbitrationItem[];
  selectedOptions?: Readonly<Record<string, string>>;
  projects: readonly CanonicalProject[];
  categories: Readonly<Record<ITEICategoryId, CategoryLedger>>;
  totalAnnualCentiDays: CentiDays | undefined;
  allocatedCentiDaysBySpanId: Readonly<Record<SourceSpanId, CentiDays>> | undefined;
  cellAdjustmentsByCellKey?: Readonly<Record<string, CentiDays>>;
  entitySpans?: ReadonlyArray<{
    entityId: string;
    spans: ReadonlyArray<Pick<RawWorkItem, 'spanId' | 'section'>>;
  }>;
}

function pad2Month(month: number): string {
  return String(month).padStart(2, '0');
}

function isValidCatId(val: unknown): val is ITEICategoryId {
  return typeof val === 'number' && Number.isInteger(val) && val >= 1 && val <= 8;
}

export function extractArbitrationPayloadCentiDays(
  payload?: Record<string, string | number | boolean>,
): CentiDays | undefined {
  if (!payload) return undefined;
  for (const key of ['centiDays', 'resolvedCentiDays', 'effectiveCentiDays']) {
    if (key in payload && payload[key] !== undefined) {
      const val = payload[key];
      if (typeof val === 'number') {
        if (!isNonNegativeCentiDays(val)) {
          throw new Error('错误：仲裁工时载荷必须为非负安全整数。');
        }
        return val;
      }
    }
  }
  for (const key of ['days', 'resolvedDays', 'effectiveDays', 'value']) {
    const val = payload[key];
    if (typeof val === 'number' && Number.isFinite(val)) {
      return toCentiDays(val);
    }
  }
  return undefined;
}

interface InternalResolvedArb {
  item: ArbitrationItem;
  effectiveOptionId: string;
  chosenOption?: ArbitrationOption;
}

function resolveArbOption(
  arb: ArbitrationItem,
  selectedOptions?: Readonly<Record<string, string>>,
): InternalResolvedArb {
  const effectiveOptionId =
    (selectedOptions && arb.id in selectedOptions ? selectedOptions[arb.id] : undefined) ??
    arb.selectedOptionId ??
    arb.recommendedOptionId;
  const chosenOption = arb.options.find((o) => o.optionId === effectiveOptionId);
  return { item: arb, effectiveOptionId, chosenOption };
}

function isKeepFragmentOption(resolved: InternalResolvedArb): boolean {
  const id = resolved.effectiveOptionId.toLowerCase();
  const payload = resolved.chosenOption?.payload;
  if (payload) {
    if (payload.discard === false || payload.keep === true || payload.action === 'keep') {
      return true;
    }
    if (payload.discard === true || payload.keep === false || payload.action === 'discard') {
      return false;
    }
  }
  return id === 'keep' || id.includes('keep') || id.includes('retain');
}

function isZeroOutPhantomOption(optIdLower: string, payload?: Record<string, string | number | boolean>): boolean {
  if (payload) {
    if (payload.keep === false || payload.action === 'zero_out') return true;
    if (payload.keep === true || payload.action === 'keep_in_category') return false;
  }
  return (
    optIdLower === 'zero' ||
    optIdLower.includes('zero') ||
    optIdLower.includes('discard') ||
    optIdLower.includes('drop') ||
    optIdLower.includes('clear')
  );
}

function isKeepPhantomOption(optIdLower: string, payload?: Record<string, string | number | boolean>): boolean {
  if (payload) {
    if (payload.keep === true || payload.action === 'keep_in_category') return true;
    if (payload.keep === false || payload.action === 'zero_out') return false;
  }
  return optIdLower === 'keep' || optIdLower.includes('keep') || optIdLower.includes('retain');
}

function computeIndependentSourceCellState(params: {
  report: MonthlyReportParsed;
  catId: ITEICategoryId;
  effectiveDiscardedSet: ReadonlySet<string>;
  hoursConflictByCell: ReadonlyMap<string, InternalResolvedArb>;
  phantomHoursByCell: ReadonlyMap<string, InternalResolvedArb>;
  selectedOptions?: Readonly<Record<string, string>>;
}): {
  cellKey: string;
  retainedSpans: RawWorkItem[];
  effectiveCellCentiDays: CentiDays;
  expectedAdjustmentCentiDays: CentiDays;
} {
  const {
    report,
    catId,
    effectiveDiscardedSet,
    hoursConflictByCell,
    phantomHoursByCell,
    selectedOptions,
  } = params;
  const cellKey = `${report.month}:${catId}`;
  const rawReportedCellCentiDays =
    resolveCentiDaysFromNumberOrCenti(
      report.categoryActualCentiDays?.[catId],
      report.categoryActualDays[catId] ?? 0,
    ) ?? 0;

  const retainedSpans = report.actualItems.filter(
    (item) =>
      item.section === 'actual' &&
      item.categoryId === catId &&
      !effectiveDiscardedSet.has(item.spanId),
  );

  let markedCount = 0;
  let markedSumCentiDays = 0;
  for (const span of retainedSpans) {
    const itemCenti = resolveCentiDaysFromNumberOrCenti(span.itemizedCentiDays, span.itemizedDays);
    if (itemCenti !== null) {
      markedCount += 1;
      markedSumCentiDays += itemCenti;
    }
  }
  const activeMarkedSumCentiDays: CentiDays | null = markedCount > 0 ? markedSumCentiDays : null;
  const unmarkedCount = retainedSpans.length - markedCount;

  let effectiveCellCentiDays: CentiDays = rawReportedCellCentiDays;

  const hasActiveHoursConflict =
    activeMarkedSumCentiDays !== null && activeMarkedSumCentiDays !== rawReportedCellCentiDays;
  const hoursArb = hasActiveHoursConflict ? hoursConflictByCell.get(cellKey) : undefined;
  if (hoursArb) {
    const optId = hoursArb.effectiveOptionId.toLowerCase();
    const payload = hoursArb.chosenOption?.payload;
    if (
      optId === 'itemized' ||
      optId.includes('itemized') ||
      optId.includes('b_col') ||
      payload?.mode === 'itemized' ||
      payload?.source === 'itemized'
    ) {
      effectiveCellCentiDays = activeMarkedSumCentiDays!;
    } else if (
      optId === 'cell' ||
      optId.includes('cell') ||
      optId.includes('c_col') ||
      payload?.mode === 'cell' ||
      payload?.source === 'cell'
    ) {
      effectiveCellCentiDays = rawReportedCellCentiDays;
    } else {
      const explicitCenti = extractArbitrationPayloadCentiDays(payload);
      if (explicitCenti !== undefined) {
        effectiveCellCentiDays = explicitCenti;
      }
    }
  } else if (hasActiveHoursConflict) {
    const synthHoursId = `arb-hours-m${pad2Month(report.month)}-cat${catId}`;
    const defaultOpt =
      activeMarkedSumCentiDays >= rawReportedCellCentiDays ? 'itemized' : 'cell';
    const chosenOpt = (
      (selectedOptions && synthHoursId in selectedOptions
        ? selectedOptions[synthHoursId]
        : undefined) ?? defaultOpt
    ).toLowerCase();
    effectiveCellCentiDays =
      chosenOpt === 'cell' || chosenOpt.includes('cell') || chosenOpt.includes('c_col')
        ? rawReportedCellCentiDays
        : activeMarkedSumCentiDays;
  }

  const phantomArb = phantomHoursByCell.get(cellKey);
  if (phantomArb && retainedSpans.length === 0) {
    const optId = phantomArb.effectiveOptionId.toLowerCase();
    const payload = phantomArb.chosenOption?.payload;
    if (isZeroOutPhantomOption(optId, payload)) {
      effectiveCellCentiDays = 0;
    } else if (isKeepPhantomOption(optId, payload)) {
      effectiveCellCentiDays = rawReportedCellCentiDays;
    } else {
      const explicitCenti = extractArbitrationPayloadCentiDays(payload);
      if (explicitCenti !== undefined) {
        effectiveCellCentiDays = explicitCenti;
      }
    }
  } else if (!phantomArb && retainedSpans.length === 0 && rawReportedCellCentiDays > 0) {
    const synthPhantomId = `arb-phantom-m${pad2Month(report.month)}-cat${catId}`;
    const chosenOpt = (
      (selectedOptions && synthPhantomId in selectedOptions
        ? selectedOptions[synthPhantomId]
        : undefined) ?? 'keep_in_category'
    ).toLowerCase();
    effectiveCellCentiDays = isZeroOutPhantomOption(chosenOpt) ? 0 : rawReportedCellCentiDays;
  }

  let expectedAdjustmentCentiDays: CentiDays = 0;
  if (retainedSpans.length === 0) {
    expectedAdjustmentCentiDays = effectiveCellCentiDays;
  } else if (
    activeMarkedSumCentiDays !== null &&
    unmarkedCount === 0 &&
    effectiveCellCentiDays > activeMarkedSumCentiDays
  ) {
    expectedAdjustmentCentiDays = effectiveCellCentiDays - activeMarkedSumCentiDays;
  }

  return {
    cellKey,
    retainedSpans,
    effectiveCellCentiDays,
    expectedAdjustmentCentiDays,
  };
}

export function assertWorkdayConservation(input: WorkdayConservationInput): void {
  const effectiveDiscardedSet = new Set<string>(input.discardedSpanIds ?? []);
  const hoursConflictByCell = new Map<string, InternalResolvedArb>();
  const phantomHoursByCell = new Map<string, InternalResolvedArb>();

  if (input.arbitrations) {
    for (const arb of input.arbitrations) {
      const resolved = resolveArbOption(arb, input.selectedOptions);
      if (arb.kind === 'FRAGMENT_DISCARD') {
        const keep = isKeepFragmentOption(resolved);
        for (const sid of arb.evidenceSpans) {
          if (keep) {
            effectiveDiscardedSet.delete(sid);
          } else {
            effectiveDiscardedSet.add(sid);
          }
        }
        continue;
      }
      const m =
        arb.month ??
        (typeof resolved.chosenOption?.payload?.month === 'number'
          ? resolved.chosenOption.payload.month
          : undefined);
      const cRaw = arb.categoryId ?? Number(resolved.chosenOption?.payload?.categoryId);
      const c = isValidCatId(cRaw) ? cRaw : undefined;
      if (m !== undefined && c !== undefined) {
        const cellKey = `${m}:${c}`;
        if (arb.kind === 'HOURS_CONFLICT') {
          hoursConflictByCell.set(cellKey, resolved);
        } else if (arb.kind === 'PHANTOM_HOURS_CONFIRM') {
          phantomHoursByCell.set(cellKey, resolved);
        }
      }
    }
  }

  // =========================================================================
  // Layer 1: Span Partition Completeness & Plan/Discard Exclusion
  // =========================================================================
  const actualSpanById = new Map<string, RawWorkItem>();
  const planSpanIds = new Set<string>();

  for (const report of input.reports) {
    for (const planItem of report.planItems) {
      planSpanIds.add(planItem.spanId);
    }
    for (const item of report.actualItems) {
      if (item.section === 'plan') {
        planSpanIds.add(item.spanId);
        continue;
      }
      if (actualSpanById.has(item.spanId)) {
        throw new WorkdayConservationError(
          1,
          `错误：锁定月报中存在重复的实际来源条目 ${item.spanId}。`,
          {
            spanId: item.spanId,
            cellKey: `${item.month}:${item.categoryId}`,
            categoryId: item.categoryId,
          },
        );
      }
      actualSpanById.set(item.spanId, item);
    }
  }

  if (input.entitySpans) {
    const rawEntityOwner = new Map<string, string>();
    for (const entry of input.entitySpans) {
      for (const s of entry.spans) {
        if (s.section === 'plan' || planSpanIds.has(s.spanId)) {
          throw new WorkdayConservationError(
            1,
            `错误：计划区条目 ${s.spanId} 不得混入实际项目实体 ${entry.entityId}。`,
            { spanId: s.spanId, entityId: entry.entityId },
          );
        }
        if (effectiveDiscardedSet.has(s.spanId)) {
          throw new WorkdayConservationError(
            1,
            `错误：已丢弃条目 ${s.spanId} 不得归属项目实体 ${entry.entityId}。`,
            { spanId: s.spanId, entityId: entry.entityId },
          );
        }
        if (rawEntityOwner.has(s.spanId)) {
          throw new WorkdayConservationError(
            1,
            `错误：来源条目 ${s.spanId} 在项目实体分区中被重复引用。`,
            { spanId: s.spanId, entityId: entry.entityId },
          );
        }
        rawEntityOwner.set(s.spanId, entry.entityId);
      }
    }
  }

  const ownerBySpanId = new Map<string, string>();
  for (const proj of input.projects) {
    for (const spanId of proj.allSourceSpanIds) {
      if (planSpanIds.has(spanId)) {
        throw new WorkdayConservationError(
          1,
          `错误：计划区条目 ${spanId} 不得混入实际项目 ${proj.projectId}。`,
          { spanId, entityId: proj.projectId },
        );
      }
      if (effectiveDiscardedSet.has(spanId)) {
        throw new WorkdayConservationError(
          1,
          `错误：已丢弃条目 ${spanId} 不得归属项目 ${proj.projectId}。`,
          { spanId, entityId: proj.projectId },
        );
      }
      if (!actualSpanById.has(spanId)) {
        throw new WorkdayConservationError(
          1,
          `错误：项目 ${proj.projectId} 引用了未知来源条目 ${spanId}。`,
          { spanId, entityId: proj.projectId },
        );
      }
      if (ownerBySpanId.has(spanId)) {
        throw new WorkdayConservationError(
          1,
          `错误：来源条目 ${spanId} 被重复归属至项目 ${ownerBySpanId.get(spanId)} 与 ${proj.projectId}。`,
          { spanId, entityId: proj.projectId },
        );
      }
      ownerBySpanId.set(spanId, proj.projectId);
    }
  }

  for (const [spanId, item] of actualSpanById.entries()) {
    if (effectiveDiscardedSet.has(spanId)) {
      continue;
    }
    if (!ownerBySpanId.has(spanId)) {
      throw new WorkdayConservationError(
        1,
        `错误：保留的实际来源条目 ${spanId} 未归属任何项目实体。`,
        {
          spanId,
          cellKey: `${item.month}:${item.categoryId}`,
          categoryId: item.categoryId,
        },
      );
    }
  }

  // =========================================================================
  // Layer 2: Per-Source-Cell Conservation
  // =========================================================================
  const allocMap = input.allocatedCentiDaysBySpanId;
  if (!allocMap || typeof allocMap !== 'object') {
    throw new WorkdayConservationError(2, '错误：缺少来源条目工时分摊记录表。');
  }
  for (const [spanId, val] of Object.entries(allocMap)) {
    if (!isNonNegativeCentiDays(val)) {
      throw new WorkdayConservationError(
        2,
        `错误：来源条目 ${spanId} 的分摊工时必须为非负安全整数。`,
        { spanId },
      );
    }
  }

  let independentEffectiveSourceCellsSumCentiDays = 0;
  const independentAdjustmentByCat: Record<ITEICategoryId, CentiDays> = {
    1: 0,
    2: 0,
    3: 0,
    4: 0,
    5: 0,
    6: 0,
    7: 0,
    8: 0,
  };

  for (const report of input.reports) {
    for (const catDef of ITEI_CATEGORIES) {
      const catId = catDef.id;
      const cellState = computeIndependentSourceCellState({
        report,
        catId,
        effectiveDiscardedSet,
        hoursConflictByCell,
        phantomHoursByCell,
        selectedOptions: input.selectedOptions,
      });
      const { cellKey, retainedSpans, effectiveCellCentiDays, expectedAdjustmentCentiDays } =
        cellState;

      if (!isNonNegativeCentiDays(effectiveCellCentiDays)) {
        throw new WorkdayConservationError(
          2,
          `错误：原格 ${cellKey} 的核定工时必须为非负安全整数。`,
          { cellKey, categoryId: catId },
        );
      }

      let cellSpanAllocSum = 0;
      for (const span of retainedSpans) {
        if (!(span.spanId in allocMap)) {
          throw new WorkdayConservationError(
            2,
            `错误：原格 ${cellKey} 的保留条目 ${span.spanId} 缺少工时分摊记录。`,
            { spanId: span.spanId, cellKey, categoryId: catId },
          );
        }
        const alloc = allocMap[span.spanId];
        if (!isNonNegativeCentiDays(alloc)) {
          throw new WorkdayConservationError(
            2,
            `错误：原格 ${cellKey} 条目 ${span.spanId} 的分摊值必须为非负安全整数。`,
            { spanId: span.spanId, cellKey, categoryId: catId },
          );
        }
        cellSpanAllocSum += alloc;
      }

      const cellAdjustmentCentiDays =
        input.cellAdjustmentsByCellKey !== undefined
          ? (input.cellAdjustmentsByCellKey[cellKey] ?? 0)
          : expectedAdjustmentCentiDays;

      if (!isNonNegativeCentiDays(cellAdjustmentCentiDays)) {
        throw new WorkdayConservationError(
          2,
          `错误：原格 ${cellKey} 的非项目调整工时必须为非负安全整数。`,
          { cellKey, categoryId: catId },
        );
      }

      if (
        cellAdjustmentCentiDays !== expectedAdjustmentCentiDays ||
        effectiveCellCentiDays !== cellSpanAllocSum + cellAdjustmentCentiDays
      ) {
        throw new WorkdayConservationError(
          2,
          `错误：原格 ${cellKey} 工时不守恒（核定 ${effectiveCellCentiDays}、条目分摊和 ${cellSpanAllocSum}、实际调整 ${cellAdjustmentCentiDays}、应计调整 ${expectedAdjustmentCentiDays} 不一致）。`,
          { cellKey, categoryId: catId },
        );
      }

      independentAdjustmentByCat[catId] += expectedAdjustmentCentiDays;
      independentEffectiveSourceCellsSumCentiDays += effectiveCellCentiDays;
    }
  }

  // =========================================================================
  // Layer 3: Per-Project Matrix & Span Conservation
  // =========================================================================
  for (const proj of input.projects) {
    if (!isNonNegativeCentiDays(proj.totalCentiDays)) {
      throw new WorkdayConservationError(
        3,
        `错误：项目 ${proj.projectId} 的核定总工时必须为非负安全整数。`,
        { entityId: proj.projectId, categoryId: proj.categoryId },
      );
    }

    let matrixSum = 0;
    let matrixSpanCount = 0;
    for (let m = 1; m <= 12; m++) {
      const mCell = proj.monthlyMatrix[m];
      if (!mCell) {
        throw new WorkdayConservationError(
          3,
          `错误：项目 ${proj.projectId} 缺少 ${m} 月工时矩阵单元。`,
          { entityId: proj.projectId, categoryId: proj.categoryId },
        );
      }
      if (!isNonNegativeCentiDays(mCell.allocatedCentiDays)) {
        throw new WorkdayConservationError(
          3,
          `错误：项目 ${proj.projectId} 在 ${m} 月的矩阵工时必须为非负安全整数。`,
          { entityId: proj.projectId, categoryId: proj.categoryId },
        );
      }
      if (!mCell.active && (mCell.allocatedCentiDays !== 0 || mCell.sourceSpanIds.length > 0)) {
        throw new WorkdayConservationError(
          3,
          `错误：项目 ${proj.projectId} 在非活跃月份 ${m} 月存在异常工时或条目。`,
          { entityId: proj.projectId, categoryId: proj.categoryId },
        );
      }
      let mSpanSum = 0;
      for (const sid of mCell.sourceSpanIds) {
        mSpanSum += allocMap[sid] ?? 0;
        matrixSpanCount += 1;
      }
      if (mCell.allocatedCentiDays !== mSpanSum) {
        throw new WorkdayConservationError(
          3,
          `错误：项目 ${proj.projectId} 在 ${m} 月矩阵工时与该月所属条目分摊和不一致。`,
          { entityId: proj.projectId, categoryId: proj.categoryId },
        );
      }
      matrixSum += mCell.allocatedCentiDays;
    }

    let spanAllocSum = 0;
    for (const sid of proj.allSourceSpanIds) {
      spanAllocSum += allocMap[sid] ?? 0;
    }

    if (
      proj.totalCentiDays !== matrixSum ||
      proj.totalCentiDays !== spanAllocSum ||
      matrixSpanCount !== proj.allSourceSpanIds.length
    ) {
      throw new WorkdayConservationError(
        3,
        `错误：项目 ${proj.projectId} 工时不守恒（核定 ${proj.totalCentiDays}、12月矩阵和 ${matrixSum}、所属条目分摊和 ${spanAllocSum} 必须全等）。`,
        { entityId: proj.projectId, categoryId: proj.categoryId },
      );
    }
  }

  // =========================================================================
  // Layer 4: Per-Category Conservation
  // =========================================================================
  const seenCategoryProjectIds = new Set<string>();
  for (const catDef of ITEI_CATEGORIES) {
    const catId = catDef.id;
    const cat = input.categories[catId];
    if (!cat) {
      throw new WorkdayConservationError(
        4,
        `错误：缺少分类 ${catId} 的工时台账。`,
        { categoryId: catId },
      );
    }
    if (
      !isNonNegativeCentiDays(cat.reconciledCentiDays) ||
      !isNonNegativeCentiDays(cat.nonProjectAdjustmentCentiDays)
    ) {
      throw new WorkdayConservationError(
        4,
        `错误：分类 ${catId} 的核定工时与非项目调整值必须为非负安全整数。`,
        { categoryId: catId },
      );
    }

    let catProjectsSum = 0;
    for (const proj of cat.projects) {
      if (proj.categoryId !== catId) {
        throw new WorkdayConservationError(
          4,
          `错误：项目 ${proj.projectId} 的归口分类与所在分类台账不一致。`,
          { entityId: proj.projectId, categoryId: catId },
        );
      }
      if (seenCategoryProjectIds.has(proj.projectId)) {
        throw new WorkdayConservationError(
          4,
          `错误：项目 ${proj.projectId} 在分类台账中重复计列。`,
          { entityId: proj.projectId, categoryId: catId },
        );
      }
      seenCategoryProjectIds.add(proj.projectId);
      catProjectsSum += proj.totalCentiDays ?? 0;
    }

    if (cat.reconciledCentiDays !== catProjectsSum + cat.nonProjectAdjustmentCentiDays) {
      throw new WorkdayConservationError(
        4,
        `错误：分类 ${catId} 工时不守恒（核定 ${cat.reconciledCentiDays} 与项目之和 ${catProjectsSum} 加调整值 ${cat.nonProjectAdjustmentCentiDays} 不一致）。`,
        { categoryId: catId },
      );
    }

    if (
      input.reports.length > 0 &&
      cat.nonProjectAdjustmentCentiDays !== independentAdjustmentByCat[catId]
    ) {
      throw new WorkdayConservationError(
        4,
        `错误：分类 ${catId} 非项目调整工时不守恒（分类调整 ${cat.nonProjectAdjustmentCentiDays} 与原类别各格调整和 ${independentAdjustmentByCat[catId]} 不一致）。`,
        { categoryId: catId },
      );
    }
  }

  if (seenCategoryProjectIds.size !== input.projects.length) {
    const missingProj = input.projects.find((p) => !seenCategoryProjectIds.has(p.projectId));
    throw new WorkdayConservationError(
      4,
      `错误：项目 ${missingProj?.projectId ?? ''} 未纳入分类台账汇总。`,
      { entityId: missingProj?.projectId, categoryId: missingProj?.categoryId },
    );
  }

  // =========================================================================
  // Layer 5: Global Annual Independent Conservation
  // =========================================================================
  if (!isNonNegativeCentiDays(input.totalAnnualCentiDays)) {
    throw new WorkdayConservationError(5, '错误：全年核定总工时必须为非负安全整数。');
  }

  let categoriesReconciledSum = 0;
  for (const catDef of ITEI_CATEGORIES) {
    categoriesReconciledSum += input.categories[catDef.id].reconciledCentiDays ?? 0;
  }

  if (
    input.totalAnnualCentiDays !== categoriesReconciledSum ||
    input.totalAnnualCentiDays !== independentEffectiveSourceCellsSumCentiDays
  ) {
    throw new WorkdayConservationError(
      5,
      `错误：全年工时不守恒（全年总计 ${input.totalAnnualCentiDays}、八类之和 ${categoriesReconciledSum}、独立原格核定之和 ${independentEffectiveSourceCellsSumCentiDays} 必须全等）。`,
    );
  }
}
