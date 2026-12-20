import ExcelJS from 'exceljs';
import { computeSourceManifestHash } from './accountStore';
import { centiDaysToDays, parseDecimalWorkdaysToCentiDays } from './workdays';
import {
  ITEI_CATEGORIES,
  ITEI_CATEGORY_MAP,
  SUMMARY_YEARS,
  type CentiDays,
  type IngestionAnomaly,
  type IngestionBundle,
  type IsolatedUploadRecord,
  type ITEICategoryId,
  type MonthlyFileInput,
  type MonthlyReportParsed,
  type MonthInferenceSource,
  type RawWorkItem,
  type SheetIpRow,
  type SheetProjectRow,
  type SourceManifest,
  type SourceMonthManifestEntry,
  type SourceSpanId,
  type SourceSpanIndex,
  type SourceSpanRecord,
  type SummaryYear,
  type YearInferenceSource,
  type YearKey,
} from './contract';

const DEFAULT_TARGET_YEAR = 2026;

const PLACEHOLDER_EMPLOYEE_NAMES = new Set([
  '未知姓名',
  '考核人',
  '待填姓名',
  '未填姓名',
  '员工',
]);

export interface IngestMonthlyOptions {
  seedReports?: MonthlyReportParsed[];
  strictIsolation?: boolean;
}

export interface ReportTenantPartition {
  key: string; // `${employeeName}::${year}`
  employeeName: string;
  year: number;
  reports: MonthlyReportParsed[];
}

export function isPlaceholderEmployeeName(name?: string | null): boolean {
  if (name === null || name === undefined) return true;
  const trimmed = name.replace(/[\u3000\s]+/g, '').trim();
  return trimmed.length === 0 || PLACEHOLDER_EMPLOYEE_NAMES.has(trimmed);
}

/**
 * Check whether `name` is a real display name suitable for locking employee identity
 * (non-empty, non-placeholder, and either contains a CJK character or differs
 * case-insensitively from an ASCII login `username`).
 */
export function isDistinctRealDisplayName(
  name: string | null | undefined,
  username?: string | null
): boolean {
  if (isPlaceholderEmployeeName(name)) {
    return false;
  }
  const trimmedName = (name ?? '').replace(/\u3000/g, ' ').trim();
  if (/[\u4e00-\u9fa5]/.test(trimmedName)) {
    return true;
  }
  const trimmedUsername = (username ?? '').replace(/\u3000/g, ' ').trim();
  if (!trimmedUsername) {
    return false;
  }
  return trimmedName.toLowerCase() !== trimmedUsername.toLowerCase();
}

const GENERIC_SHEET_NAMES = new Set([
  'sheet1',
  'sheet2',
  'sheet3',
  '模板',
  '工作表',
  '工作表1',
  '月报',
  '月度总结',
  '月工作考评表',
  '考评表',
  '本月工作总结',
  '项目情况表',
  '知识产权',
]);

const NON_NAME_TOKENS = new Set([
  '传感与仪器中心',
  '传感中心',
  '仪器中心',
  '员工月工作考评表',
  '月工作考评表',
  '工作考评表',
  '月度工作总结',
  '月度总结',
  '工作总结',
  '年终总结',
  '年度总结',
  '项目情况表',
  '知识产权',
  '修订版',
  '更新版',
  '最终版',
  '终版',
  '初版',
  '新版',
  '旧版',
  '正式版',
  '测试版',
  '修改版',
  '定稿',
  '初稿',
  '终稿',
  '草稿',
  '副本',
  '备份',
  '汇总',
  '示例',
  '考评表',
  '月报',
  '模板',
]);

const LINE_NUMBER_PREFIX_RE =
  /^\s*(?:[（(]\s*\d{1,2}\s*[)）]|[①②③④⑤⑥⑦⑧⑨⑩]|\d{1,2}\s*[.、)）](?!\d))\s*/;

const BUSINESS_VERB_RE =
  /(完成|开展|推进|编写|撰写|整理|参与|参加|协助|修改|开发|完善|梳理|跟进|准备|合并|讨论|调研|设计|测试|部署|修订|核实|补充|汇总|维护|优化|更新|实现|验收|交付|申报|评审|归档|巡检|培训|答辩|汇报|启动|组织|形成|协调|分析|处理|处置|申请|构建|搭建|支撑|搜集|收集|查阅|检索|盘点|检查|核查|排查|自查|清查|采购|报销|接待|值班|保障|运维|管理|统计|填报|录入|校对|审核|审批|备案|登记|联络|对接|沟通|升级|定级|分级|评级|立项|结题|鉴定|标定|校准|调试|联调)/;

const BUSINESS_HEAD_NOUN_RE =
  /(资料|材料|文献|台账|报告|方案|草案|大纲|手册|指南|规范|标准|纪要|总结|计划|清单|目录|档案|合同|协议|专利|软著|论文|专著|白皮书|蓝皮书|会议|例会|年会|研讨会|论证会|评审会|工作|事务|事项|任务|业务|经费|预算|决算|资产|设备|仪器|平台|系统)$/;

const COMPLETE_JI_SUFFIX_RE =
  /(?:升级|定级|分级|评级|晋级|越级|降级|调级|能级|量级|密级|职级|品级|等级|层级)$/;

const MAX_CATEGORY_CELL_CENTI_DAYS = 31 * 100;
const MAX_MONTHLY_TOTAL_CENTI_DAYS = 31 * 100 * 8;
const DEFAULT_MAX_UPLOAD_FILE_BYTES = 20 * 1024 * 1024;

function pad2(n: number): string {
  return String(n).padStart(2, '0');
}

function isConfirmedMonth(month: number): boolean {
  return Number.isInteger(month) && month >= 1 && month <= 12;
}

function monthTagPrefix(month: number): string {
  return isConfirmedMonth(month) ? `M${pad2(month)}` : 'UNASSIGNED';
}

function monthHumanLabel(month: number): string {
  return isConfirmedMonth(month) ? `${month}月` : '待指派月报';
}

/**
 * Build deterministic immutable `SourceSpanId` within an annual session from
 * `(fileHash, sheetName, confirmedMonth, section, cellRef, categoryId, itemIndex)`.
 */
export function buildSourceSpanId(params: {
  fileHash: string;
  sheetName: string;
  confirmedMonth: number;
  section: 'actual' | 'plan';
  cellRef: string;
  categoryId: ITEICategoryId;
  itemIndex: number;
}): SourceSpanId {
  const hash12 = (params.fileHash || 'nohash').slice(0, 12);
  const prefix = monthTagPrefix(params.confirmedMonth);
  const encodedSheet = encodeURIComponent(params.sheetName);
  return `${prefix}#h_${hash12}#s_${encodedSheet}#${params.section}.${params.cellRef}.cat${params.categoryId}.i${params.itemIndex}`;
}

function centiToDays(centi: CentiDays): number {
  return centiDaysToDays(centi);
}

/**
 * Unified decimal -> non-negative integer `CentiDays` boundary converter delegating directly to
 * `workdays.ts` (`parseDecimalWorkdaysToCentiDays`) so string and IEEE-754 numeric cells share
 * identical half-up rounding and range validation.
 */
function parseNonNegativeDecimalToCentiDays(
  rawInput: string | number,
  maxCentiDays?: CentiDays
): {
  centiDays: CentiDays | null;
  isInvalid: boolean;
  rawDisplay: string;
} {
  const options =
    maxCentiDays !== undefined ? { maxDays: centiDaysToDays(maxCentiDays) } : undefined;

  if (typeof rawInput === 'number') {
    const parsed = parseDecimalWorkdaysToCentiDays(rawInput, options);
    if (parsed.kind === 'blank') {
      return { centiDays: null, isInvalid: false, rawDisplay: '' };
    }
    if (parsed.kind === 'invalid') {
      return { centiDays: null, isInvalid: true, rawDisplay: parsed.rawText || String(rawInput) };
    }
    return { centiDays: parsed.centiDays, isInvalid: false, rawDisplay: parsed.rawText };
  }

  const rawDisplay = rawInput.replace(/\u3000/g, ' ').trim();
  const stripped = rawDisplay
    .replace(/[\s,，]/g, '')
    .replace(/(?:天|工作日|日|d|days?)$/i, '')
    .replace(/^[—–－\u2212]/, '-')
    .trim();
  if (!stripped) {
    return { centiDays: null, isInvalid: false, rawDisplay: '' };
  }
  const parsed = parseDecimalWorkdaysToCentiDays(stripped, options);
  if (parsed.kind === 'blank') {
    return { centiDays: null, isInvalid: false, rawDisplay: '' };
  }
  if (parsed.kind === 'invalid') {
    return { centiDays: null, isInvalid: true, rawDisplay };
  }
  return { centiDays: parsed.centiDays, isInvalid: false, rawDisplay };
}

function parseWorkdayCellToCentiDays(
  cell: ExcelJS.Cell | undefined,
  maxCentiDays: CentiDays
): {
  centiDays: CentiDays | null;
  isInvalid: boolean;
  rawDisplay: string;
} {
  if (!cell || cell.value === null || cell.value === undefined) {
    return { centiDays: null, isInvalid: false, rawDisplay: '' };
  }
  const val = cell.value;
  if (typeof val === 'number') {
    return parseNonNegativeDecimalToCentiDays(val, maxCentiDays);
  }
  if (typeof val === 'object') {
    const obj = val as unknown as Record<string, unknown>;
    if ('formula' in obj || 'sharedFormula' in obj) {
      if (obj.result === undefined || obj.result === null) {
        return { centiDays: null, isInvalid: false, rawDisplay: '' };
      }
      if (typeof obj.result === 'number') {
        return parseNonNegativeDecimalToCentiDays(obj.result, maxCentiDays);
      }
      if (typeof obj.result === 'object' && 'error' in (obj.result as Record<string, unknown>)) {
        return {
          centiDays: null,
          isInvalid: true,
          rawDisplay: String((obj.result as { error?: unknown }).error ?? '#ERROR'),
        };
      }
      return parseNonNegativeDecimalToCentiDays(String(obj.result), maxCentiDays);
    }
    if ('error' in obj) {
      return { centiDays: null, isInvalid: true, rawDisplay: String(obj.error ?? '#ERROR') };
    }
  }

  const text = extractCellValText(val);
  return parseNonNegativeDecimalToCentiDays(text, maxCentiDays);
}

function escapeRegExp(str: string): string {
  return str.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/**
 * Safely extract plain string from any ExcelJS cell value (string, number, richText, formula, hyperlink).
 */
function extractCellValText(val: unknown): string {
  if (val === null || val === undefined) return '';
  if (typeof val === 'string') return val.replace(/\r\n/g, '\n').replace(/\r/g, '\n');
  if (typeof val === 'number' || typeof val === 'boolean') return String(val);
  if (val instanceof Date) return val.toISOString().slice(0, 10);
  if (typeof val === 'object') {
    const obj = val as Record<string, unknown>;
    if (Array.isArray(obj.richText)) {
      return obj.richText
        .map((seg) =>
          seg && typeof seg === 'object' && typeof (seg as { text?: unknown }).text === 'string'
            ? (seg as { text: string }).text
            : ''
        )
        .join('')
        .replace(/\r\n/g, '\n')
        .replace(/\r/g, '\n');
    }
    if ('formula' in obj || 'sharedFormula' in obj) {
      return extractCellValText(obj.result);
    }
    if ('error' in obj) {
      return '';
    }
    if (typeof obj.text === 'string') {
      return obj.text.replace(/\r\n/g, '\n').replace(/\r/g, '\n');
    }
  }
  return '';
}

function getCellText(cell: ExcelJS.Cell | undefined): string {
  if (!cell) return '';
  return extractCellValText(cell.value);
}

function isFormulaCell(cell: ExcelJS.Cell | undefined): boolean {
  if (!cell || !cell.value || typeof cell.value !== 'object') return false;
  const obj = cell.value as unknown as Record<string, unknown>;
  return 'formula' in obj || 'sharedFormula' in obj;
}

/**
 * Extract numeric value from an ExcelJS cell. Returns null if empty/unparseable or uncached formula.
 */
function getCellOptionalNumber(cell: ExcelJS.Cell | undefined): number | null {
  if (!cell || cell.value === null || cell.value === undefined) return null;
  const val = cell.value;
  if (typeof val === 'number') {
    return Number.isFinite(val) ? val : null;
  }
  if (typeof val === 'object') {
    const obj = val as unknown as Record<string, unknown>;
    if ('formula' in obj || 'sharedFormula' in obj) {
      if (obj.result === undefined || obj.result === null) return null;
      if (typeof obj.result === 'number') {
        return Number.isFinite(obj.result) ? obj.result : null;
      }
      if (typeof obj.result === 'object' && 'error' in (obj.result as Record<string, unknown>)) {
        return 0;
      }
      const parsed = Number.parseFloat(String(obj.result).replace(/[天日\s,，]/g, ''));
      return Number.isFinite(parsed) ? parsed : null;
    }
    if ('error' in obj) return 0;
  }
  const text = extractCellValText(val)
    .replace(/[\u3000\s,，]/g, '')
    .replace(/(?:天|工作日|日)$/i, '')
    .trim();
  if (!text) return null;
  const num = Number.parseFloat(text);
  return Number.isFinite(num) ? num : null;
}

interface ParsedPeriod {
  year: number | null;
  month: number | null;
  matchedPeriodText: string;
}

interface PeriodEvidenceMatch {
  kind: 'range' | 'single' | 'year_only';
  year: number | null;
  month: number | null;
  matchedPeriodText: string;
  cellRef: string;
}

function extractPeriodMatchesFromCell(raw: string, cellRef: string): PeriodEvidenceMatch[] {
  const normalized = raw.replace(/\u3000/g, ' ').trim();
  if (!normalized) return [];

  const matches: PeriodEvidenceMatch[] = [];
  let remaining = normalized;

  const maskMatched = (start: number, length: number): void => {
    remaining = `${remaining.slice(0, start)}${' '.repeat(length)}${remaining.slice(start + length)}`;
  };

  // 1a. Full 2-year Chinese date/month range: "2025年12月26日-2026年1月25日", "2025 年 12 月至 2026 年 1 月"
  const cnFullRangeRe =
    /(20\d{2})\s*年\s*(1[0-2]|0?[1-9])\s*月(?:\s*\d{1,2}\s*日?)?\s*(?:[-~—–至到]+|\.{2,})\s*(20\d{2})\s*年\s*(1[0-2]|0?[1-9])\s*月(?:\s*\d{1,2}\s*日?)?/g;
  for (const m of Array.from(remaining.matchAll(cnFullRangeRe))) {
    if (m.index !== undefined) {
      matches.push({
        kind: 'range',
        year: Number(m[3]),
        month: Number(m[4]),
        matchedPeriodText: m[0].trim(),
        cellRef,
      });
      maskMatched(m.index, m[0].length);
    }
  }

  // 1b. Full 2-year numeric date/month range: "2025-12-26..2026-01-25", "2025.12.26-2026.01.25"
  const numFullRangeRe =
    /(?<!\d)(20\d{2})\s*([./-])\s*(1[0-2]|0?[1-9])(?:\s*\2\s*(?:3[01]|[12]\d|0?[1-9])(?!\d))?\s*(?:[-~—–至到]+|\.{2,})\s*(20\d{2})\s*([./-])\s*(1[0-2]|0?[1-9])(?:\s*\5\s*(?:3[01]|[12]\d|0?[1-9])(?!\d))?(?!\d)/g;
  for (const m of Array.from(remaining.matchAll(numFullRangeRe))) {
    if (m.index !== undefined) {
      matches.push({
        kind: 'range',
        year: Number(m[4]),
        month: Number(m[6]),
        matchedPeriodText: m[0].trim(),
        cellRef,
      });
      maskMatched(m.index, m[0].length);
    }
  }

  // 2a. Same-year Chinese date/month range: "2026年6月26日-7月25日", "2026年6月至7月"
  const cnShortRangeRe =
    /(20\d{2})\s*年\s*(1[0-2]|0?[1-9])\s*月(?:\s*\d{1,2}\s*日?)?\s*(?:[-~—–至到]+|\.{2,})\s*(1[0-2]|0?[1-9])\s*月(?:\s*\d{1,2}\s*日?)?/g;
  for (const m of Array.from(remaining.matchAll(cnShortRangeRe))) {
    if (m.index !== undefined) {
      matches.push({
        kind: 'range',
        year: Number(m[1]),
        month: Number(m[3]),
        matchedPeriodText: m[0].trim(),
        cellRef,
      });
      maskMatched(m.index, m[0].length);
    }
  }

  // 2b. Yearless Chinese date/month range: "6月26日-7月25日"
  const cnYearlessRangeRe =
    /(?<!\d)(1[0-2]|0?[1-9])\s*月(?:\s*\d{1,2}\s*日?)?\s*(?:[-~—–至到]+|\.{2,})\s*(1[0-2]|0?[1-9])\s*月(?:\s*\d{1,2}\s*日?)?/g;
  for (const m of Array.from(remaining.matchAll(cnYearlessRangeRe))) {
    if (m.index !== undefined) {
      matches.push({
        kind: 'range',
        year: null,
        month: Number(m[2]),
        matchedPeriodText: m[0].trim(),
        cellRef,
      });
      maskMatched(m.index, m[0].length);
    }
  }

  // 3a. Single Chinese year & month: "2026年7月"
  const singleYmRe = /(?<!\d)(20\d{2})\s*年\s*(1[0-2]|0?[1-9])\s*月(?:\s*\d{1,2}\s*日)?/g;
  for (const m of Array.from(remaining.matchAll(singleYmRe))) {
    if (m.index !== undefined) {
      matches.push({
        kind: 'single',
        year: Number(m[1]),
        month: Number(m[2]),
        matchedPeriodText: m[0].trim(),
        cellRef,
      });
      maskMatched(m.index, m[0].length);
    }
  }

  // 3b. Single numeric year & month: "2026-07" / "2026.7" / "2026/07/25"
  const numericYmRe =
    /(?<!\d)(20\d{2})\s*([./-])\s*(1[0-2]|0?[1-9])(?:\s*\2\s*(?:3[01]|[12]\d|0?[1-9]))?(?!\d)/g;
  for (const m of Array.from(remaining.matchAll(numericYmRe))) {
    if (m.index !== undefined) {
      matches.push({
        kind: 'single',
        year: Number(m[1]),
        month: Number(m[3]),
        matchedPeriodText: m[0].trim(),
        cellRef,
      });
      maskMatched(m.index, m[0].length);
    }
  }

  // 3c. Explicit month-only in header/label: "7月考评", "考评月份：7月"
  const monthOnlyRe = /(?<!\d)(1[0-2]|0?[1-9])\s*月/g;
  for (const m of Array.from(remaining.matchAll(monthOnlyRe))) {
    if (m.index !== undefined) {
      matches.push({
        kind: 'single',
        year: null,
        month: Number(m[1]),
        matchedPeriodText: m[0].trim(),
        cellRef,
      });
      maskMatched(m.index, m[0].length);
    }
  }

  // 4. Standalone year only: "2025年" / "2025年度"
  const yearOnlyRe = /(?<!\d)(20\d{2})\s*年(?:度)?/g;
  for (const m of Array.from(remaining.matchAll(yearOnlyRe))) {
    if (m.index !== undefined) {
      matches.push({
        kind: 'year_only',
        year: Number(m[1]),
        month: null,
        matchedPeriodText: m[0].trim(),
        cellRef,
      });
      maskMatched(m.index, m[0].length);
    }
  }

  return matches;
}

/**
 * Parse reporting period string such as:
 * - "2025年12月26日-2026年1月25日" -> { year: 2026, month: 1 }
 * - "2026年6月26日-2026年7月25日" -> { year: 2026, month: 7 }
 * - "2026年6月26日-7月25日" -> { year: 2026, month: 7 }
 * - "2026年7月" -> { year: 2026, month: 7 }
 */
function parsePeriodFromText(raw: string): ParsedPeriod {
  const matches = extractPeriodMatchesFromCell(raw, 'A1');
  if (matches.length === 0) {
    return { year: null, month: null, matchedPeriodText: '' };
  }
  const best =
    matches.find((m) => m.kind === 'range') ??
    matches.find((m) => m.kind === 'single') ??
    matches[0];
  return {
    year: best.year,
    month: best.month,
    matchedPeriodText: best.matchedPeriodText,
  };
}

function parseMonthYearFromFilename(filename: string): { year: number | null; month: number | null } {
  const base = filename.split(/[\\/]/).pop() ?? filename;
  const stem = base.replace(/\.xlsx?$/i, '');

  const yearMatch = stem.match(/(?<!\d)(20\d{2})(?!\d)/);
  const year = yearMatch ? Number(yearMatch[1]) : null;

  // Pattern 1: explicit "7月" / "-07月" / "10月"
  const cnMonth = stem.match(/(?:^|[^\d])(1[0-2]|0?[1-9])\s*月/);
  if (cnMonth) {
    return { year, month: Number(cnMonth[1]) };
  }

  // Pattern 2: "monthly_07" / "month-7" / "M07"
  const enMonth = stem.match(/(?:monthly|month|m)[-_]?(1[0-2]|0[1-9]|[1-9])(?=\D|$)/i);
  if (enMonth) {
    return { year, month: Number(enMonth[1]) };
  }

  // Pattern 3: "2026-07" / "2026_07"
  const ymDash = stem.match(/(?<!\d)20\d{2}[-_.](1[0-2]|0[1-9])(?=\D|$)/);
  if (ymDash) {
    return { year, month: Number(ymDash[1]) };
  }

  // Pattern 4: trailing "-07" / "－07" / "—07" / "_07" or exact "07"
  const trailingNum = stem.match(/(?:^|[-－—_.\s])(1[0-2]|0[1-9]|[1-9])$/);
  if (trailingNum) {
    return { year, month: Number(trailingNum[1]) };
  }

  return { year, month: null };
}

const SHA256_K = new Uint32Array([
  0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
  0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
  0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
  0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
  0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
  0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
  0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
  0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2,
]);

/**
 * Compute deterministic 64-char lowercase hex SHA-256 over raw file bytes
 * (pure TypeScript, synchronous across Node, Happy-DOM, and Browser).
 */
export function computeFileBufferHash(buffer: ArrayBuffer | Uint8Array): string {
  const bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
  const byteLen = bytes.byteLength;
  const paddedLen = Math.ceil((byteLen + 9) / 64) * 64;
  const padded = new Uint8Array(paddedLen);
  padded.set(bytes, 0);
  padded[byteLen] = 0x80;

  const bitLenHigh = Math.floor(byteLen / 0x20000000);
  const bitLenLow = (byteLen << 3) >>> 0;
  const view = new DataView(padded.buffer);
  view.setUint32(paddedLen - 8, bitLenHigh, false);
  view.setUint32(paddedLen - 4, bitLenLow, false);

  let h0 = 0x6a09e667;
  let h1 = 0xbb67ae85;
  let h2 = 0x3c6ef372;
  let h3 = 0xa54ff53a;
  let h4 = 0x510e527f;
  let h5 = 0x9b05688c;
  let h6 = 0x1f83d9ab;
  let h7 = 0x5be0cd19;

  const w = new Uint32Array(64);
  for (let offset = 0; offset < paddedLen; offset += 64) {
    for (let i = 0; i < 16; i += 1) {
      w[i] = view.getUint32(offset + i * 4, false);
    }
    for (let i = 16; i < 64; i += 1) {
      const w15 = w[i - 15];
      const w2 = w[i - 2];
      const s0 = ((w15 >>> 7) | (w15 << 25)) ^ ((w15 >>> 18) | (w15 << 14)) ^ (w15 >>> 3);
      const s1 = ((w2 >>> 17) | (w2 << 15)) ^ ((w2 >>> 19) | (w2 << 13)) ^ (w2 >>> 10);
      w[i] = (w[i - 16] + s0 + w[i - 7] + s1) >>> 0;
    }

    let a = h0;
    let b = h1;
    let c = h2;
    let d = h3;
    let e = h4;
    let f = h5;
    let g = h6;
    let h = h7;

    for (let i = 0; i < 64; i += 1) {
      const S1 = ((e >>> 6) | (e << 26)) ^ ((e >>> 11) | (e << 21)) ^ ((e >>> 25) | (e << 7));
      const ch = (e & f) ^ (~e & g);
      const temp1 = (h + S1 + ch + SHA256_K[i] + w[i]) >>> 0;
      const S0 = ((a >>> 2) | (a << 30)) ^ ((a >>> 13) | (a << 19)) ^ ((a >>> 22) | (a << 10));
      const maj = (a & b) ^ (a & c) ^ (b & c);
      const temp2 = (S0 + maj) >>> 0;

      h = g;
      g = f;
      f = e;
      e = (d + temp1) >>> 0;
      d = c;
      c = b;
      b = a;
      a = (temp1 + temp2) >>> 0;
    }

    h0 = (h0 + a) >>> 0;
    h1 = (h1 + b) >>> 0;
    h2 = (h2 + c) >>> 0;
    h3 = (h3 + d) >>> 0;
    h4 = (h4 + e) >>> 0;
    h5 = (h5 + f) >>> 0;
    h6 = (h6 + g) >>> 0;
    h7 = (h7 + h) >>> 0;
  }

  return [h0, h1, h2, h3, h4, h5, h6, h7]
    .map((word) => (word >>> 0).toString(16).padStart(8, '0'))
    .join('');
}

export interface StrictBatchFilenameMatch {
  employeeName: string;
  month: number;
  year: number | null;
}

/**
 * Strictly parse a batch monthly filename matching `姓名-月份` (with `-`, `－`, or `—` separator,
 * optional leading year like `2026年` / `2026-`, and month `1..12` with optional leading zero and trailing `月`).
 */
export function parseStrictBatchFilename(filename: string): StrictBatchFilenameMatch | null {
  const base = (filename.split(/[\\/]/).pop() ?? filename).trim();
  const stem = base.replace(/\.xlsx?$/i, '').trim();
  if (!stem) return null;

  let year: number | null = null;
  let working = stem;
  const leadingYear = working.match(/^(20\d{2})(?:\s*年\s*(?:[-－—]\s*)?|\s*[-－—]\s*|\s+)(.+)$/);
  if (leadingYear) {
    year = Number(leadingYear[1]);
    working = leadingYear[2].trim();
  }

  const match = working.match(/^([^-－—]+?)\s*[-－—]\s*(1[0-2]|0?[1-9])\s*月?$/);
  if (!match) return null;

  const employeeName = normalizeEmployeeName(match[1]);
  const month = Number(match[2]);
  if (!Number.isInteger(month) || month < 1 || month > 12) return null;

  if (employeeName.length < 2) return null;
  if (isPlaceholderEmployeeName(employeeName)) return null;
  if (NON_NAME_TOKENS.has(employeeName)) return null;
  if (GENERIC_SHEET_NAMES.has(employeeName.toLowerCase())) return null;
  if (
    /(?:部门|中心|考评|考核|工作|总结|情况|知识|产权|月报|周报|年报|模板|修订|项目|副本|终版|初版|新版|旧版|正式版|测试版|修改版|最终版|定稿|初稿|终稿|草稿|汇总|报表|表格|附件|备份|示例|待指派|未命名|在线|录入|导出|导入|记录|存档|归档|改名|重传)/.test(
      employeeName
    )
  ) {
    return null;
  }
  if (!/^[\u4e00-\u9fa5A-Za-z][\u4e00-\u9fa5A-Za-z·]{1,19}$/.test(employeeName)) {
    return null;
  }

  return { employeeName, month, year };
}

/**
 * Format a normalized display name (`姓名-X月` for 1..12, `姓名-待指派` for 0, without `.xlsx` suffix).
 */
export function formatNormalizedReportDisplayName(
  employeeName: string | null | undefined,
  month: number
): string {
  const cleaned = normalizeEmployeeName(employeeName);
  const resolvedName = isPlaceholderEmployeeName(cleaned) ? '未填姓名' : cleaned;
  if (!isConfirmedMonth(month)) {
    return `${resolvedName}-待指派`;
  }
  return `${resolvedName}-${month}月`;
}

function isPlausibleChineseName(candidate: string): boolean {
  const cleaned = candidate.replace(/[\u3000\s]+/g, '').trim();
  if (!cleaned) return false;
  if (NON_NAME_TOKENS.has(cleaned)) return false;
  if (GENERIC_SHEET_NAMES.has(cleaned.toLowerCase())) return false;
  if (
    /(?:部门|中心|考评|考核|工作|总结|情况|知识|产权|月报|周报|年报|模板|修订|项目|副本|终版|初版|新版|旧版|正式版|测试版|修改版|最终版|定稿|初稿|终稿|草稿|汇总|报表|表格|附件|备份|示例|待指派|未命名|在线|录入|导出|导入|记录|存档|归档|改名|重传|样本|一月|二月|三月|四月|五月|六月|七月|八月|九月|十月)/.test(
      cleaned
    )
  ) {
    return false;
  }
  return /^[\u4e00-\u9fa5]{2,4}$/.test(cleaned);
}

function extractNameFromCellText(raw: string): string | null {
  const normalized = raw.replace(/\u3000/g, ' ').trim();
  if (!normalized) return null;
  const m = normalized.match(/姓\s*名\s*[：:]\s*([^\n\r]+)/);
  if (m) {
    const afterColon = m[1]
      .replace(/\s+(?:部\s*门|考\s*评|考\s*核|周\s*期|时\s*间|日\s*期|岗\s*位|职\s*务|20\d{2}).*$/, '')
      .trim();
    const firstToken = /^[\u4e00-\u9fa5]/.test(afterColon)
      ? afterColon.split(/[\s，,；;|/]+/)[0] ?? ''
      : afterColon.split(/(?:\s{2,}|[，,；;|/])+/)[0] ?? '';
    const candidate = firstToken.replace(/[\u3000\s]+/g, '').trim();
    return candidate.length > 0 && !isPlaceholderEmployeeName(candidate) ? candidate : null;
  }
  return null;
}

function extractExplicitDepartmentFromCellText(raw: string): string | undefined {
  const normalized = raw.replace(/\u3000/g, ' ').trim();
  if (!normalized) return undefined;
  const explicitMatch = normalized.match(/部\s*门\s*[：:]\s*([^\s\n\r，,；;|/]+)/);
  if (explicitMatch) {
    const dept = explicitMatch[1].trim();
    if (dept && !/^20\d{2}/.test(dept) && !/^(?:姓\s*名|考\s*评|考\s*核)/.test(dept)) {
      return dept;
    }
  }
  return undefined;
}

function extractTitlePrefixDepartment(raw: string): string | undefined {
  const normalized = raw.replace(/\u3000/g, ' ').trim();
  if (!normalized) return undefined;
  for (const line of normalized.split('\n')) {
    const titlePrefix = line
      .trim()
      .replace(/^20\d{2}\s*年(?:度)?\s*/, '')
      .match(/^([\u4e00-\u9fa5A-Za-z0-9]{2,24}?)(?:员工)?月(?:度)?工作考评表/);
    if (titlePrefix && titlePrefix[1]) {
      const candidate = titlePrefix[1].trim();
      if (candidate && candidate !== '员工') {
        return candidate;
      }
    }
  }
  return undefined;
}

function collectCredibleFileEmployeeNames(
  headerDirectNames: string[],
  workbook: ExcelJS.Workbook,
  filename: string
): string[] {
  const distinct: string[] = [];
  const addCandidate = (raw: string | null | undefined, requirePlausibleCn: boolean): void => {
    const cleaned = normalizeEmployeeName(raw);
    if (!cleaned || isPlaceholderEmployeeName(cleaned)) return;
    if (requirePlausibleCn && !isPlausibleChineseName(cleaned)) return;
    if (!distinct.includes(cleaned)) {
      distinct.push(cleaned);
    }
  };

  for (const hn of headerDirectNames) {
    addCandidate(hn, false);
  }

  const sheet1Name = (workbook.worksheets[0]?.name ?? '').trim();
  if (sheet1Name && !GENERIC_SHEET_NAMES.has(sheet1Name.toLowerCase())) {
    const cleanedTab = sheet1Name.split(/[-_]/)[0].trim();
    addCandidate(cleanedTab, true);
  }

  for (const ws of workbook.worksheets.slice(1)) {
    const fromA1 = extractNameFromCellText(getCellText(ws.getCell('A1')));
    if (fromA1) {
      addCandidate(fromA1, false);
    }
    const prefix = ws.name.split(/[-_]/)[0]?.trim() ?? '';
    addCandidate(prefix, true);
  }

  const strictFilenameMatch = parseStrictBatchFilename(filename);
  if (strictFilenameMatch?.employeeName) {
    addCandidate(strictFilenameMatch.employeeName, true);
  }

  return distinct;
}

function extractNameFallback(workbook: ExcelJS.Workbook, filename: string): string {
  // 1. Sheet 1 tab name (only if plausible employee name, never month labels like "7月考评")
  const sheet1Name = (workbook.worksheets[0]?.name ?? '').trim();
  if (sheet1Name && !GENERIC_SHEET_NAMES.has(sheet1Name.toLowerCase())) {
    const cleanedTab = sheet1Name.split(/[-_]/)[0].trim();
    if (isPlausibleChineseName(cleanedTab)) {
      return cleanedTab;
    }
  }

  // 2. Secondary sheets A1 or tab name prefix (e.g. "张某-项目情况表")
  for (const ws of workbook.worksheets.slice(1)) {
    const fromA1 = extractNameFromCellText(getCellText(ws.getCell('A1')));
    if (fromA1) return fromA1;
    const prefix = ws.name.split(/[-_]/)[0]?.trim() ?? '';
    if (isPlausibleChineseName(prefix)) return prefix;
  }

  // 3a. Strict batch filename pattern (e.g. "2026年张某-7月.xlsx", "2026-张某-7月.xlsx", "张某-07.xlsx")
  const strictBatch = parseStrictBatchFilename(filename);
  if (strictBatch?.employeeName) {
    return strictBatch.employeeName;
  }

  // 3b. Filename pattern e.g. "传感与仪器中心-张某-1月.xlsx", "2026_张某_07.xlsx", or "2026年张某7月考评表.xlsx"
  const base = (filename.split(/[\\/]/).pop() ?? filename).replace(/\.xlsx?$/i, '');
  const hyphenMatches = base.matchAll(
    /(?:^|[-－—_\s]|20\d{2}年)([\u4e00-\u9fa5]{2,4})(?=[-－—_.\s\d]|月|$)/g
  );
  for (const match of hyphenMatches) {
    if (isPlausibleChineseName(match[1])) {
      return match[1];
    }
  }
  const leadingCn = base.match(/^([\u4e00-\u9fa5]{2,4})(?:20\d{2}|\d{1,2}月)/);
  if (leadingCn && isPlausibleChineseName(leadingCn[1])) {
    return leadingCn[1];
  }

  return '未知姓名';
}

function parseTrustedTabPeriod(tabName: string): { year: number | null; month: number | null } {
  const trimmed = tabName.replace(/\u3000/g, ' ').trim();
  if (!trimmed) return { year: null, month: null };
  if (GENERIC_SHEET_NAMES.has(trimmed.toLowerCase())) return { year: null, month: null };
  if (/^(?:sheet|工作表)\s*\d*$/i.test(trimmed)) return { year: null, month: null };

  const periodMatches = extractPeriodMatchesFromCell(trimmed, 'TAB');
  if (periodMatches.length > 0) {
    const best =
      periodMatches.find((m) => m.kind === 'range') ??
      periodMatches.find((m) => m.kind === 'single') ??
      periodMatches[0];
    return { year: best.year, month: best.month };
  }

  const enMonth = trimmed.match(/(?:monthly|month)[-_]?(1[0-2]|0[1-9]|[1-9])(?=\D|$)/i);
  const yearMatch = trimmed.match(/(?<!\d)(20\d{2})(?!\d)/);
  return {
    year: yearMatch ? Number(yearMatch[1]) : null,
    month: enMonth ? Number(enMonth[1]) : null,
  };
}

/**
 * Compute the UTF-16 end offset of the built-in template category title header
 * at the top of B3:B10 / B13:B20 (e.g. "1.\t纵向项目执行\n", "6.实验室和平台运维\n").
 */
function findCategoryHeaderEndOffset(rawCellText: string, categoryId: ITEICategoryId): number {
  if (!rawCellText) return 0;
  const catDef = ITEI_CATEGORY_MAP[categoryId];
  const specificHeaderRe = new RegExp(
    `^\\s*(?:[（(]?\\s*${categoryId}\\s*[)）]?\\s*[.、:：\\t ]*)?${escapeRegExp(catDef.name)}[：:\\t ]*(?:\\n|$)`
  );
  const specificMatch = rawCellText.match(specificHeaderRe);
  if (specificMatch) {
    return specificMatch[0].length;
  }
  for (const cat of ITEI_CATEGORIES) {
    const anyHeaderRe = new RegExp(
      `^\\s*(?:[（(]?\\s*[1-8]\\s*[)）]?\\s*[.、:：\\t ]*)${escapeRegExp(cat.name)}[：:\\t ]*(?:\\n|$)`
    );
    const anyMatch = rawCellText.match(anyHeaderRe);
    if (anyMatch) {
      return anyMatch[0].length;
    }
  }
  return 0;
}

function hasTrailingWorkdayMarker(line: string): boolean {
  if (/\s*[（(]\s*\d+(?:\.\d+)?\s*(?:天|工作日|日|d|days?)\s*[)）]\s*[;；。，,\s]*$/i.test(line)) {
    return true;
  }
  const m = line.match(/([-—–－\u2212])\s*(\d+(?:\.\d+)?)\s*(天|工作日|日|d|days?)?\s*[;；。，,\s]*$/i);
  if (!m || m.index === undefined) return false;
  const charBefore = m.index > 0 ? line[m.index - 1] : '';
  const hasUnit = Boolean(m[3]);
  if (/\d/.test(charBefore) && !hasUnit) return false;
  const val = Number(m[2]);
  return Number.isFinite(val) && val >= 0 && val <= 31;
}

interface LocatedRawSegment {
  rawStart: number;
  rawEnd: number;
  rawText: string;
}

function isSpaceChar(ch: string): boolean {
  return ch === ' ' || ch === '\t' || ch === '\n' || ch === '\r' || ch === '\u3000';
}

function trimSliceBounds(
  text: string,
  start: number,
  end: number
): { start: number; end: number } | null {
  let s = start;
  let e = end;
  while (s < e && isSpaceChar(text[s])) s += 1;
  while (e > s && isSpaceChar(text[e - 1])) e -= 1;
  return s < e ? { start: s, end: e } : null;
}

/**
 * Split uncleaned LF-normalized cell B string into located raw item segments with exact
 * half-open UTF-16 ranges `[rawStart, rawEnd)` into `rawCellText`:
 * - Skips template category header without mutating `rawCellText`
 * - Splits cleanly on numbered items (1)/(2), （1）/（2）, 1./2. at line starts (or inline after ；/。/-X)
 * - Preserves multi-line single numbered items (e.g. M02 B5 7-line single "(1)" block)
 * - Preserves distinct monotonically advancing `[rawStart, rawEnd)` for duplicate identical items
 */
function splitCellIntoLocatedSegments(
  rawCellText: string,
  categoryId: ITEICategoryId
): LocatedRawSegment[] {
  const bodyOffset = findCategoryHeaderEndOffset(rawCellText, categoryId);
  const bodyBounds = trimSliceBounds(rawCellText, bodyOffset, rawCellText.length);
  if (!bodyBounds) return [];

  // 1. Collect physical non-empty lines with exact [start, end) in rawCellText
  const physicalLines: Array<{ start: number; end: number }> = [];
  let cursor = bodyBounds.start;
  while (cursor < bodyBounds.end) {
    const nlIdx = rawCellText.indexOf('\n', cursor);
    const rawLineEnd = nlIdx === -1 || nlIdx > bodyBounds.end ? bodyBounds.end : nlIdx;
    const trimmed = trimSliceBounds(rawCellText, cursor, rawLineEnd);
    if (trimmed) {
      physicalLines.push(trimmed);
    }
    if (nlIdx === -1 || nlIdx >= bodyBounds.end) break;
    cursor = nlIdx + 1;
  }

  if (physicalLines.length === 0) return [];

  // 2. Sub-split inline numbered items within each physical line while preserving exact offsets
  const inlineAfterPunctRe =
    /([;；。])[\s\u3000]*(?=(?:[（(][\s\u3000]*\d{1,2}[\s\u3000]*[)）]|[①②③④⑤⑥⑦⑧⑨⑩]))/g;
  const inlineAfterDaysRe =
    /([-\u2212—–－][\s\u3000]*\d+(?:\.\d+)?[\s\u3000]*(?:天|工作日)?)[\s\u3000]+(?=(?:[（(][\s\u3000]*\d{1,2}[\s\u3000]*[)）]|[①②③④⑤⑥⑦⑧⑨⑩]))/g;

  const pieces: Array<{ start: number; end: number; normalizedText: string }> = [];
  for (const pl of physicalLines) {
    const slice = rawCellText.slice(pl.start, pl.end);
    const cuts = new Set<number>([0, slice.length]);
    for (const m of Array.from(slice.matchAll(inlineAfterPunctRe))) {
      if (m.index !== undefined) {
        cuts.add(m.index + m[1].length);
      }
    }
    for (const m of Array.from(slice.matchAll(inlineAfterDaysRe))) {
      if (m.index !== undefined) {
        cuts.add(m.index + m[1].length);
      }
    }
    const sortedCuts = Array.from(cuts).sort((a, b) => a - b);
    for (let i = 0; i < sortedCuts.length - 1; i += 1) {
      const pieceBounds = trimSliceBounds(
        rawCellText,
        pl.start + sortedCuts[i],
        pl.start + sortedCuts[i + 1]
      );
      if (pieceBounds) {
        pieces.push({
          start: pieceBounds.start,
          end: pieceBounds.end,
          normalizedText: rawCellText
            .slice(pieceBounds.start, pieceBounds.end)
            .replace(/\u3000/g, ' '),
        });
      }
    }
  }

  if (pieces.length === 0) return [];

  const hasNumberedLine = pieces.some((p) => LINE_NUMBER_PREFIX_RE.test(p.normalizedText));

  if (hasNumberedLine) {
    const groups: Array<{ start: number; end: number }> = [];
    for (const p of pieces) {
      if (LINE_NUMBER_PREFIX_RE.test(p.normalizedText) || groups.length === 0) {
        groups.push({ start: p.start, end: p.end });
      } else {
        groups[groups.length - 1].end = p.end;
      }
    }
    return groups.map((g) => ({
      rawStart: g.start,
      rawEnd: g.end,
      rawText: rawCellText.slice(g.start, g.end),
    }));
  }

  if (pieces.length === 1) {
    const p0 = pieces[0];
    const semiCandidates: Array<{ start: number; end: number; normalizedText: string }> = [];
    let segStart = p0.start;
    for (let idx = p0.start; idx < p0.end; idx += 1) {
      const ch = rawCellText[idx];
      if (ch === '；' || ch === ';') {
        const b = trimSliceBounds(rawCellText, segStart, idx);
        if (b) {
          semiCandidates.push({
            start: b.start,
            end: b.end,
            normalizedText: rawCellText.slice(b.start, b.end).replace(/\u3000/g, ' '),
          });
        }
        segStart = idx + 1;
      }
    }
    const tailBounds = trimSliceBounds(rawCellText, segStart, p0.end);
    if (tailBounds) {
      semiCandidates.push({
        start: tailBounds.start,
        end: tailBounds.end,
        normalizedText: rawCellText
          .slice(tailBounds.start, tailBounds.end)
          .replace(/\u3000/g, ' '),
      });
    }

    if (
      semiCandidates.length > 1 &&
      semiCandidates.every(
        (cand) => /^[【\[]/.test(cand.normalizedText) || hasTrailingWorkdayMarker(cand.normalizedText)
      )
    ) {
      return semiCandidates.map((cand) => ({
        rawStart: cand.start,
        rawEnd: cand.end,
        rawText: rawCellText.slice(cand.start, cand.end),
      }));
    }

    return [
      {
        rawStart: p0.start,
        rawEnd: p0.end,
        rawText: rawCellText.slice(p0.start, p0.end),
      },
    ];
  }

  const groups: Array<{ start: number; end: number }> = [];
  let inOpenColonBlock = false;
  for (const p of pieces) {
    const startsExplicitItem = /^(?:[【\[]|[-•·*]\s+)/.test(p.normalizedText);
    if (groups.length === 0 || startsExplicitItem || !inOpenColonBlock) {
      groups.push({ start: p.start, end: p.end });
      inOpenColonBlock = /[：:]$/.test(p.normalizedText) && !hasTrailingWorkdayMarker(p.normalizedText);
    } else {
      groups[groups.length - 1].end = p.end;
      if (hasTrailingWorkdayMarker(p.normalizedText) || /[。；;]$/.test(p.normalizedText)) {
        inOpenColonBlock = false;
      }
    }
  }

  return groups.map((g) => ({
    rawStart: g.start,
    rawEnd: g.end,
    rawText: rawCellText.slice(g.start, g.end),
  }));
}

/**
 * Strip leading item numbering and extract trailing workdays (- 3, -3.5, —2, - 2天, （3天）)
 * using exact decimal-to-CentiDays integer conversion.
 */
function parseWorkdaysAndCleanText(rawSegment: string): {
  cleanedText: string;
  itemizedCentiDays: CentiDays | null;
  itemizedDays: number | null;
  rawItemizedText: string | null;
  invalidItemizedText?: string;
} {
  let work = rawSegment.replace(LINE_NUMBER_PREFIX_RE, '').trim();
  let itemizedCentiDays: CentiDays | null = null;
  let rawItemizedText: string | null = null;
  let invalidItemizedText: string | undefined;

  // 1. Check trailing parenthesized days: "（3天）", "(2.5天)", "（-2天）"
  const parenMatch = work.match(
    /\s*[（(]\s*([-－\u2212]?\s*\d+(?:\.\d+)?)\s*(?:天|工作日|日|d|days?)\s*[)）]\s*[;；,\s]*$/i
  );
  if (parenMatch && parenMatch.index !== undefined) {
    const parsed = parseNonNegativeDecimalToCentiDays(parenMatch[1]);
    if (!parsed.isInvalid && parsed.centiDays !== null && parsed.centiDays <= MAX_CATEGORY_CELL_CENTI_DAYS) {
      itemizedCentiDays = parsed.centiDays;
      rawItemizedText = parenMatch[0].trim();
      work = work.slice(0, parenMatch.index);
    } else {
      invalidItemizedText = parenMatch[0].trim();
      work = work.slice(0, parenMatch.index);
    }
  } else {
    // 2. Check trailing dash days: "- 3", "-3.5", "—2", "- 2天", "。-2", "；-1"
    const dashMatch = work.match(
      /\s*([-—–－\u2212])\s*(\d+(?:\.\d+)?)\s*(天|工作日|日|d|days?)?\s*[;；,\s]*$/i
    );
    if (dashMatch && dashMatch.index !== undefined) {
      const fullMatch = dashMatch[0];
      const dashOffsetInMatch = fullMatch.indexOf(dashMatch[1]);
      const absDashIndex = dashMatch.index + dashOffsetInMatch;
      const beforeDashSlice = work.slice(0, absDashIndex);
      const charBeforeDash = absDashIndex > 0 ? work[absDashIndex - 1] : '';
      const hasDoubleNegativeSign = /[-—–－\u2212]\s*$/.test(beforeDashSlice);
      const hasUnit = Boolean(dashMatch[3]);
      if (hasDoubleNegativeSign) {
        invalidItemizedText = `-${fullMatch.trim()}`;
        work = beforeDashSlice.replace(/[-—–－\u2212]\s*$/, '');
      } else if (!/\d/.test(charBeforeDash) || hasUnit) {
        const parsed = parseNonNegativeDecimalToCentiDays(dashMatch[2]);
        if (
          !parsed.isInvalid &&
          parsed.centiDays !== null &&
          parsed.centiDays <= MAX_CATEGORY_CELL_CENTI_DAYS
        ) {
          itemizedCentiDays = parsed.centiDays;
          rawItemizedText = fullMatch.trim();
          work = work.slice(0, dashMatch.index);
        } else if (hasUnit) {
          invalidItemizedText = fullMatch.trim();
          work = work.slice(0, dashMatch.index);
        }
      }
    }
  }

  const cleanedText = work.replace(/[;；\s]+$/g, '').trim();
  const itemizedDays = itemizedCentiDays !== null ? centiToDays(itemizedCentiDays) : null;
  return {
    cleanedText,
    itemizedCentiDays,
    itemizedDays,
    rawItemizedText,
    ...(invalidItemizedText ? { invalidItemizedText } : {}),
  };
}

/**
 * Extract project/task title hint from 【...】, [...], 《...》, or short prefix before ：/:.
 */
function extractTitleHint(cleanedText: string): string | undefined {
  if (!cleanedText) return undefined;
  const firstLine = cleanedText.split('\n')[0].trim();

  // 1. Leading 【简称】 or [项目名]
  const leadingLenticular = firstLine.match(/^【([^】]{1,40})】/);
  if (leadingLenticular) {
    return leadingLenticular[1].trim();
  }
  const leadingSquare = firstLine.match(/^\[([^\]]{1,40})\]/);
  if (leadingSquare) {
    return leadingSquare[1].trim();
  }

  // 2. Short prefix before ： or :
  const colonMatch = firstLine.match(/^([^：:\n，,。；;]{2,28}?)\s*[：:](.*)$/);
  if (colonMatch) {
    let prefix = colonMatch[1].replace(/^[《【\[]|[》】\]]$/g, '').trim();
    const afterColon = colonMatch[2].trim();
    const isEnumerationIntro = /^(?:分别是|包括|如下|具体如下|主要有)/.test(afterColon);
    if (prefix === '标准草案') {
      const stdInAfter = cleanedText.match(/《([^》]{2,45})》/);
      if (stdInAfter) {
        return stdInAfter[1].trim();
      }
    }
    prefix = prefix.replace(/^(?:继续完善|持续推进|继续推进|持续完善|完善|推进)(?=.{4,})/, '');
    if (prefix.length >= 2 && !isEnumerationIntro) {
      return prefix;
    }
  }

  // 3. Book/standard title marks 《...》
  const guillemet = cleanedText.match(/《([^》]{2,45})》/);
  if (guillemet) {
    return guillemet[1].trim();
  }

  // 4. Non-leading 【...】
  const anyLenticular = firstLine.match(/【([^】]{2,40})】/);
  if (anyLenticular) {
    return anyLenticular[1].trim();
  }

  return undefined;
}

function countCharMatches(str: string, re: RegExp): number {
  const m = str.match(re);
  return m ? m.length : 0;
}

function hasExplicitTruncationSign(compact: string): boolean {
  if (compact.length === 1) return true;
  if (countCharMatches(compact, /[（(]/g) > countCharMatches(compact, /[）)]/g)) return true;
  if (countCharMatches(compact, /【/g) > countCharMatches(compact, /】/g)) return true;
  if (countCharMatches(compact, /\[/g) > countCharMatches(compact, /\]/g)) return true;
  if (countCharMatches(compact, /《/g) > countCharMatches(compact, /》/g)) return true;
  if (countCharMatches(compact, /“/g) > countCharMatches(compact, /”/g)) return true;
  if (/(?:[：:、，,/—–\-~…]|\.{2,})$/.test(compact)) return true;
  if (
    compact.length <= 10 &&
    /(?:的|地|得|及|与|和|或|对|于|向|按|由|为|在|从|关于|针对|面向|围绕|以及|及其|基于|依托)$/.test(
      compact
    )
  ) {
    return true;
  }
  if (compact.length <= 6 && /级$/.test(compact) && !COMPLETE_JI_SUFFIX_RE.test(compact)) {
    return true;
  }
  return false;
}

function isCompleteBusinessPhrase(compact: string): boolean {
  if (compact.length > 6) return true;
  if (/[。；;\uff01!?？]/.test(compact)) return true;
  if (BUSINESS_VERB_RE.test(compact)) return true;
  if (compact.length >= 4 && BUSINESS_HEAD_NOUN_RE.test(compact)) return true;
  return false;
}

/**
 * Detect genuine truncated fragment items such as M07 B7 "(1) 原子级" while preserving
 * standalone complete business phrases ("资料搜集", "文献查阅", "会议材料", "日常巡检", etc.).
 */
function detectTruncatedFragment(
  cleanedText: string,
  itemizedCentiDays: CentiDays | null,
  categoryCellCentiDays: CentiDays
): boolean {
  const compact = cleanedText.replace(/\s+/g, '');
  if (compact.length === 0) return false;
  if (itemizedCentiDays !== null && itemizedCentiDays > 0) return false;

  if (hasExplicitTruncationSign(compact)) {
    return categoryCellCentiDays === 0 || itemizedCentiDays === null;
  }

  if (categoryCellCentiDays > 0) {
    return false;
  }

  if (isCompleteBusinessPhrase(compact)) {
    return false;
  }

  return itemizedCentiDays === null;
}

/**
 * Resiliently parse Sheet 2 (项目情况表) by dynamically scanning section headers.
 */
function parseSheet2Projects(
  sheet2: ExcelJS.Worksheet | undefined,
  month: number,
  reportYear: number,
  anomalies: IngestionAnomaly[]
): SheetProjectRow[] {
  if (!sheet2) return [];

  const r1Texts: string[] = [];
  for (let col = 1; col <= 5; col++) {
    const txt = getCellText(sheet2.getRow(1).getCell(col)).trim();
    if (txt && !r1Texts.includes(txt)) {
      r1Texts.push(txt);
    }
  }
  const r1Combined = r1Texts.join(' ');
  const s2Period = parsePeriodFromText(r1Combined);
  if (s2Period.year !== null && s2Period.year < reportYear) {
    anomalies.push({
      id: `${monthTagPrefix(month)}-STALE_SHEET2_DATE-Sheet2!B1`,
      type: 'STALE_SHEET2_DATE',
      severity: 'info',
      month,
      cellRef: 'Sheet2!B1',
      message: `${monthHumanLabel(month)}附表“${sheet2.name}”首行残留上年度日期（${s2Period.matchedPeriodText}）`,
    });
  }

  const rows: SheetProjectRow[] = [];
  let currentSection: SheetProjectRow['tableType'] | null = null;
  let brokenBannerReported = false;
  const maxRow = Math.max(sheet2.rowCount, 20);

  for (let r = 2; r <= maxRow; r++) {
    const row = sheet2.getRow(r);
    const colA = getCellText(row.getCell(1)).replace(/\s+/g, '').trim();
    const colBRaw = getCellText(row.getCell(2)).trim();
    const colBCompact = colBRaw.replace(/\s+/g, '');
    const colC = getCellText(row.getCell(3)).trim();

    if (colA === '纵向项目' || colBCompact === '纵向项目') {
      currentSection = 'longitudinal';
      continue;
    }
    if (colA === '横向项目' || colBCompact === '横向项目') {
      currentSection = 'horizontal';
      continue;
    }
    if (
      /^(?:产业转化|测业转化|成果转化)$/.test(colA) ||
      /^(?:产业转化|测业转化|成果转化)$/.test(colBCompact)
    ) {
      currentSection = 'industrialization';
      const nextRow = sheet2.getRow(r + 1);
      const nextColA = getCellText(nextRow.getCell(1)).replace(/\s+/g, '').trim();
      const nextColB = getCellText(nextRow.getCell(2)).replace(/\s+/g, '').trim();
      if (
        !brokenBannerReported &&
        ((colA && !colBCompact && nextColA === '序号' && nextColB === '序号') ||
          (nextColA === '序号' && nextColB === '序号'))
      ) {
        brokenBannerReported = true;
        anomalies.push({
          id: `${monthTagPrefix(month)}-BROKEN_SHEET2_BANNER-Sheet2!A${r}`,
          type: 'BROKEN_SHEET2_BANNER',
          severity: 'warning',
          month,
          cellRef: `Sheet2!A${r}`,
          message: `${monthHumanLabel(month)}附表“${sheet2.name}”第${r}行“${colA || colBCompact}”横幅错位覆盖表头，已按动态锚点容错解析`,
        });
      }
      continue;
    }

    if (!currentSection) continue;

    if (
      colA === '序号' ||
      colBCompact === '序号' ||
      colBCompact === '项目名称' ||
      colBCompact === '项目（合同）名称' ||
      colBCompact === '项目(合同)名称' ||
      !colBCompact ||
      colBCompact === '无' ||
      colBCompact === '/' ||
      colBCompact === '-'
    ) {
      continue;
    }

    const contractAmountWan = getCellOptionalNumber(row.getCell(4));
    const receivedAmountWan = getCellOptionalNumber(row.getCell(5));

    const projectRow: SheetProjectRow = {
      month,
      tableType: currentSection,
      name: colBRaw,
      contractAmountWan,
      receivedAmountWan,
    };
    if (colC) {
      projectRow.projectTypeOrSource = colC;
    }
    rows.push(projectRow);
  }

  return rows;
}

/**
 * Resiliently parse Sheet 3 (知识产权).
 */
function parseSheet3Ip(sheet3: ExcelJS.Worksheet | undefined, month: number): SheetIpRow[] {
  if (!sheet3) return [];

  const rows: SheetIpRow[] = [];
  const maxRow = sheet3.rowCount;

  for (let r = 1; r <= maxRow; r++) {
    const row = sheet3.getRow(r);
    const colA = getCellText(row.getCell(1)).replace(/\s+/g, '').trim();
    const colB = getCellText(row.getCell(2)).trim();
    const colBCompact = colB.replace(/\s+/g, '');

    if (
      !colBCompact ||
      colA === '序号' ||
      colA.startsWith('姓名') ||
      colBCompact === '知识产权成果' ||
      (colBCompact.includes('论文') && colBCompact.includes('名称')) ||
      colBCompact === '无' ||
      colBCompact === '/' ||
      colBCompact === '-'
    ) {
      continue;
    }

    const venue = getCellText(row.getCell(3)).trim();
    const issue = getCellText(row.getCell(4)).trim();
    const authors = getCellText(row.getCell(5)).trim();
    const rank = getCellText(row.getCell(6)).trim();
    const grantNo = getCellText(row.getCell(7)).trim();

    if (issue === '（第几期）' || issue === '(第几期)') continue;

    const ipRow: SheetIpRow = {
      month,
      title: colB,
    };
    if (venue) ipRow.venue = venue;
    if (issue) ipRow.issue = issue;
    if (authors) ipRow.authors = authors;
    if (rank) ipRow.rank = rank;
    if (grantNo) ipRow.grantNo = grantNo;

    rows.push(ipRow);
  }

  return rows;
}

function buildSlotDiscrepancyNote(params: {
  boundMonth: number;
  inferredSheetMonth: number | null;
  inferredFilenameMonth: number | null;
  rawPeriodText?: string;
}): string | undefined {
  const { boundMonth, inferredSheetMonth, inferredFilenameMonth, rawPeriodText } = params;
  const sheetDiffers = inferredSheetMonth !== null && inferredSheetMonth !== boundMonth;
  const filenameDiffers = inferredFilenameMonth !== null && inferredFilenameMonth !== boundMonth;
  if (!sheetDiffers && !filenameDiffers) {
    return undefined;
  }

  const originParts: string[] = [];
  if (sheetDiffers) {
    const cleanPeriod = (rawPeriodText ?? '').replace(/\s+/g, ' ').trim();
    if (cleanPeriod && cleanPeriod !== `${inferredSheetMonth}月`) {
      originParts.push(`原表周期为“${cleanPeriod}”（${inferredSheetMonth}月）`);
    } else {
      originParts.push(`原表周期为${inferredSheetMonth}月`);
    }
  }
  if (filenameDiffers) {
    originParts.push(`文件名为${inferredFilenameMonth}月`);
  }
  return `${originParts.join('、')}，实际绑定为${boundMonth}月（原因：人工指定 ${boundMonth} 月）`;
}
function toArrayBuffer(buffer: ArrayBuffer | Uint8Array): ArrayBuffer {
  if (buffer instanceof Uint8Array) {
    return buffer.buffer.slice(
      buffer.byteOffset,
      buffer.byteOffset + buffer.byteLength
    ) as ArrayBuffer;
  }
  return buffer;
}

/**
 * Parse a single monthly `.xlsx` report into deterministic items, attach-table rows, and dirty-data anomalies.
 */
export async function parseMonthlyWorkbook(
  input: MonthlyFileInput
): Promise<MonthlyReportParsed> {
  const fileHash = computeFileBufferHash(input.buffer);
  const workbook = new ExcelJS.Workbook();
  const ab = toArrayBuffer(input.buffer);
  await workbook.xlsx.load(ab as any);

  const sheet1 = workbook.worksheets[0];
  if (!sheet1) {
    throw new Error(`错误：工作簿“${input.filename}”不包含任何工作表`);
  }

  const anomalies: IngestionAnomaly[] = [];
  const rawCellsByRef: Record<string, string> = {};
  const HEADER_COLS = ['A', 'B', 'C', 'D', 'E'] as const;
  const BODY_COLS = ['A', 'B', 'C'] as const;

  for (let r = 1; r <= 2; r += 1) {
    for (const col of HEADER_COLS) {
      const ref = `${col}${r}`;
      rawCellsByRef[ref] = getCellText(sheet1.getCell(ref));
    }
  }
  for (let r = 3; r <= 11; r += 1) {
    for (const col of BODY_COLS) {
      const ref = `${col}${r}`;
      rawCellsByRef[ref] = getCellText(sheet1.getCell(ref));
    }
  }
  for (let r = 13; r <= 20; r += 1) {
    for (const col of BODY_COLS) {
      const ref = `${col}${r}`;
      rawCellsByRef[ref] = getCellText(sheet1.getCell(ref));
    }
  }

  // 1. Scan full A1:E2 without short-circuiting on first non-empty cell
  const headerMatches: PeriodEvidenceMatch[] = [];
  const headerDirectNames: string[] = [];
  let explicitDepartment: string | undefined;
  let titlePrefixDepartment: string | undefined;
  let primaryHeaderText = '';
  const seenMasterAddresses = new Set<string>();

  for (let r = 1; r <= 2; r += 1) {
    for (let cIdx = 0; cIdx < HEADER_COLS.length; cIdx += 1) {
      const ref = `${HEADER_COLS[cIdx]}${r}`;
      const cell = sheet1.getCell(ref);
      const masterAddr = (cell as unknown as { master?: { address?: string } }).master?.address ?? ref;
      if (seenMasterAddresses.has(masterAddr)) continue;
      seenMasterAddresses.add(masterAddr);

      const cellText = getCellText(cell);
      if (!cellText.trim()) continue;
      if (!primaryHeaderText && r === 1) {
        primaryHeaderText = cellText.replace(/\u3000/g, ' ').trim();
      }
      headerMatches.push(...extractPeriodMatchesFromCell(cellText, ref));
      const directNameInCell = extractNameFromCellText(cellText);
      if (directNameInCell && !headerDirectNames.includes(directNameInCell)) {
        headerDirectNames.push(directNameInCell);
      }
      if (!explicitDepartment) {
        explicitDepartment = extractExplicitDepartmentFromCellText(cellText);
      }
      if (!titlePrefixDepartment) {
        titlePrefixDepartment = extractTitlePrefixDepartment(cellText);
      }
    }
  }
  const detectedDepartment = explicitDepartment ?? titlePrefixDepartment;

  const headerMonthMatches = headerMatches.filter((m) => m.month !== null);
  const headerYearMatches = headerMatches.filter((m) => m.year !== null);
  const distinctHeaderMonths = new Set(headerMonthMatches.map((m) => m.month!));
  const distinctHeaderYears = Array.from(new Set(headerYearMatches.map((m) => m.year!))).sort(
    (a, b) => a - b
  );
  const hasConflictingHeaderYears = distinctHeaderYears.length >= 2;
  const hasConflictingSheetPeriod =
    distinctHeaderMonths.size >= 2 || hasConflictingHeaderYears;

  const bestHeaderPeriod = hasConflictingSheetPeriod
    ? null
    : (headerMonthMatches.find((m) => m.kind === 'range') ??
      headerMonthMatches.find((m) => m.kind === 'single') ??
      headerMatches.find((m) => m.kind === 'year_only') ??
      null);

  // Auxiliary trusted worksheet tab labels (months can assist month inference; auxiliary years remain non-blocking hints per §4.1)
  let auxMonth: number | null = null;
  let auxYear: number | null = null;
  for (const ws of workbook.worksheets) {
    const tabPeriod = parseTrustedTabPeriod(ws.name);
    if (auxMonth === null && tabPeriod.month !== null) {
      auxMonth = tabPeriod.month;
    }
    if (auxYear === null && tabPeriod.year !== null) {
      auxYear = tabPeriod.year;
    }
  }

  const fnParsed = parseMonthYearFromFilename(input.filename);

  const hasValidTargetMonth =
    typeof input.targetMonth === 'number' &&
    Number.isInteger(input.targetMonth) &&
    input.targetMonth >= 1 &&
    input.targetMonth <= 12;

  let yearHint: number;
  let yearSource: YearInferenceSource;
  const headerYearMatch = hasConflictingHeaderYears
    ? null
    : (headerMonthMatches.find((m) => m.kind === 'range' && m.year !== null) ??
      headerMonthMatches.find((m) => m.kind === 'single' && m.year !== null) ??
      headerMatches.find((m) => m.year !== null) ??
      null);
  if (hasConflictingHeaderYears) {
    yearHint = distinctHeaderYears[0];
    yearSource = 'sheet_period';
  } else if (headerYearMatch && headerYearMatch.year !== null) {
    yearHint = headerYearMatch.year;
    yearSource = 'sheet_period';
  } else if (fnParsed.year !== null) {
    yearHint = fnParsed.year;
    yearSource = 'filename';
  } else {
    yearHint = DEFAULT_TARGET_YEAR;
    yearSource = 'fallback';
  }

  // Secondary sheet header period fallback (only when non-stale and unambiguous)
  if (auxMonth === null && workbook.worksheets.length > 1) {
    const secWs =
      workbook.worksheets.find((ws, idx) => idx > 0 && ws.name.includes('项目')) ??
      workbook.worksheets[1];
    if (secWs) {
      const secMatches: PeriodEvidenceMatch[] = [];
      const secSeen = new Set<string>();
      for (let cIdx = 0; cIdx < HEADER_COLS.length; cIdx += 1) {
        const ref = `${HEADER_COLS[cIdx]}1`;
        const cell = secWs.getCell(ref);
        const masterAddr =
          (cell as unknown as { master?: { address?: string } }).master?.address ?? ref;
        if (secSeen.has(masterAddr)) continue;
        secSeen.add(masterAddr);
        secMatches.push(...extractPeriodMatchesFromCell(getCellText(cell), ref));
      }
      const secMonthMatches = secMatches.filter(
        (m) => m.month !== null && (m.year === null || m.year >= yearHint)
      );
      const secDistinctMonths = new Set(secMonthMatches.map((m) => m.month!));
      if (secDistinctMonths.size === 1) {
        auxMonth = Array.from(secDistinctMonths)[0];
      }
    }
  }

  const inferredSheetMonth: number | null = hasConflictingSheetPeriod
    ? null
    : ((bestHeaderPeriod?.month ?? null) ?? auxMonth);
  const inferredFilenameMonth: number | null = fnParsed.month;

  let month: number;
  let monthSource: MonthInferenceSource;
  let isMonthUnassigned = false;
  if (hasValidTargetMonth) {
    month = input.targetMonth!;
    monthSource = 'slot';
    isMonthUnassigned = false;
  } else if (hasConflictingSheetPeriod) {
    month = 0;
    monthSource = 'unassigned';
    isMonthUnassigned = true;
  } else if (bestHeaderPeriod && bestHeaderPeriod.month !== null) {
    month = bestHeaderPeriod.month;
    monthSource = 'sheet_period';
    isMonthUnassigned = false;
  } else if (auxMonth !== null) {
    month = auxMonth;
    monthSource = 'sheet_aux';
    isMonthUnassigned = false;
  } else if (fnParsed.month !== null) {
    month = fnParsed.month;
    monthSource = 'filename';
    isMonthUnassigned = false;
  } else {
    month = 0;
    monthSource = 'unassigned';
    isMonthUnassigned = true;
  }

  const hasExplicitYear = yearSource !== 'fallback';
  const periodText =
    (bestHeaderPeriod?.matchedPeriodText ?? '') ||
    primaryHeaderText ||
    (isConfirmedMonth(month)
      ? hasExplicitYear
        ? `${yearHint}年${month}月`
        : `${month}月`
      : hasExplicitYear
        ? `${yearHint}年（月份待指派）`
        : '月份待指派');

  let slotDiscrepancyNote: string | undefined;
  if (hasValidTargetMonth) {
    if (hasConflictingSheetPeriod) {
      const conflictDesc = headerMonthMatches.map((m) => m.matchedPeriodText).join(' / ');
      const fnSuffix =
        inferredFilenameMonth !== null && inferredFilenameMonth !== month
          ? `、文件名为${inferredFilenameMonth}月`
          : '';
      slotDiscrepancyNote = `原表周期存在冲突（${conflictDesc}）${fnSuffix}，实际绑定为${month}月（原因：人工指定 ${month} 月）`;
    } else {
      slotDiscrepancyNote = buildSlotDiscrepancyNote({
        boundMonth: month,
        inferredSheetMonth,
        inferredFilenameMonth,
        rawPeriodText: bestHeaderPeriod?.matchedPeriodText || primaryHeaderText,
      });
    }
    if (slotDiscrepancyNote) {
      anomalies.push({
        id: `${monthTagPrefix(month)}-MONTH_SLOT_DISCREPANCY-A1`,
        type: 'MONTH_SLOT_DISCREPANCY',
        severity: 'info',
        month,
        cellRef: 'A1',
        message: slotDiscrepancyNote,
      });
    }
  } else if (hasConflictingSheetPeriod) {
    const conflictDesc = headerMonthMatches.map((m) => `${m.cellRef}:${m.matchedPeriodText}`).join('、');
    anomalies.push({
      id: 'UNASSIGNED-CONFLICTING_SHEET_PERIOD-A1',
      type: 'CONFLICTING_SHEET_PERIOD',
      severity: 'warning',
      month: 0,
      cellRef: 'A1',
      message: `待指派月报“${input.filename}”表头存在互相冲突的考评周期（${conflictDesc}），请人工指派所属月份`,
    });
  } else if (isMonthUnassigned) {
    anomalies.push({
      id: 'UNASSIGNED-UNASSIGNED_MONTH-A1',
      type: 'UNASSIGNED_MONTH',
      severity: 'warning',
      month: 0,
      cellRef: 'A1',
      message: `待指派月报“${input.filename}”无法从表头或文件名判定唯一月份，请人工指派所属月份`,
    });
  }

  if (hasConflictingHeaderYears) {
    const yearsDesc = distinctHeaderYears.map((y) => `${y}年`).join('、');
    anomalies.push({
      id: `${monthTagPrefix(month)}-CONFLICTING_HEADER_YEARS-A1`,
      type: 'CONFLICTING_SHEET_PERIOD',
      severity: 'error',
      month,
      cellRef: 'A1',
      message: `错误：文件“${input.filename}”主表表头存在互相冲突的显式年度（${yearsDesc}），请核实年度后重新导入`,
    });
  } else if (auxYear !== null && auxYear !== yearHint) {
    anomalies.push({
      id: `${monthTagPrefix(month)}-AUX_SHEET_RESIDUAL_YEAR-TAB`,
      type: 'MONTH_SLOT_DISCREPANCY',
      severity: 'info',
      month,
      cellRef: 'A1',
      message: `辅助工作表标签含残留年度 ${auxYear} 年提示，仅作参考，不覆盖当前年度口径`,
    });
  }

  // 2. Detect employeeName across A1:E2 with Sheet1 tab & filename fallback, checking internal contradictions
  const credibleNamesInFile = collectCredibleFileEmployeeNames(
    headerDirectNames,
    workbook,
    input.filename
  );
  const directName = headerDirectNames[0] ?? null;
  let employeeName: string;
  if (directName) {
    employeeName = directName;
  } else {
    employeeName = extractNameFallback(workbook, input.filename);
    if (credibleNamesInFile.length <= 1) {
      anomalies.push({
        id: `${monthTagPrefix(month)}-MISSING_EMPLOYEE_NAME-A2`,
        type: 'MISSING_EMPLOYEE_NAME',
        severity: 'info',
        month,
        cellRef: 'A2',
        message: `${monthHumanLabel(month)} Sheet1!A2 未填写姓名，已自动回退识别为“${employeeName}”`,
      });
    }
  }
  if (credibleNamesInFile.length >= 2) {
    anomalies.push({
      id: `${monthTagPrefix(month)}-CONFLICTING_EMPLOYEE_NAME-A2`,
      type: 'MISSING_EMPLOYEE_NAME',
      severity: 'error',
      month,
      cellRef: 'A2',
      message: `错误：文件“${input.filename}”内检测到互相矛盾的人员姓名（${credibleNamesInFile.join('、')}），请核实归属后分开处理`,
    });
  }

  // 3. Parse R3:R10 (actual) across the 8 fixed ITEI_CATEGORIES
  const categoryActualDays = {} as Record<ITEICategoryId, number>;
  const categoryItemizedSumDays = {} as Record<ITEICategoryId, number | null>;
  const categoryActualCentiDays = {} as Record<ITEICategoryId, CentiDays>;
  const categoryItemizedSumCentiDays = {} as Record<ITEICategoryId, CentiDays | null>;
  const actualItems: RawWorkItem[] = [];

  for (const cat of ITEI_CATEGORIES) {
    const rowIdx = 2 + cat.id; // R3..R10
    const bRef = `B${rowIdx}`;
    const cRef = `C${rowIdx}`;
    const relatedPlanCellRef = `B${12 + cat.id}`;
    const rawB = rawCellsByRef[bRef] ?? getCellText(sheet1.getCell(bRef));
    const cParsed = parseWorkdayCellToCentiDays(
      sheet1.getCell(cRef),
      MAX_CATEGORY_CELL_CENTI_DAYS
    );
    if (cParsed.isInvalid) {
      anomalies.push({
        id: `${monthTagPrefix(month)}-INVALID_WORKDAY_VALUE-${cRef}`,
        type: 'INVALID_WORKDAY_VALUE',
        severity: 'error',
        month,
        categoryId: cat.id,
        cellRef: cRef,
        message: `错误：${monthHumanLabel(month)} ${cRef}（${cat.name}）工时数值“${cParsed.rawDisplay}”无效（须为 0 至 31 之间的非负数字）`,
      });
    }
    const cellCentiDays: CentiDays = cParsed.centiDays ?? 0;
    const cellDays = centiToDays(cellCentiDays);
    categoryActualCentiDays[cat.id] = cellCentiDays;
    categoryActualDays[cat.id] = cellDays;

    const segments = splitCellIntoLocatedSegments(rawB, cat.id);

    if (segments.length === 0) {
      categoryItemizedSumCentiDays[cat.id] = null;
      categoryItemizedSumDays[cat.id] = null;
      if (cellCentiDays > 0) {
        anomalies.push({
          id: `${monthTagPrefix(month)}-PHANTOM_HOURS-${bRef}`,
          type: 'PHANTOM_HOURS',
          severity: 'warning',
          month,
          categoryId: cat.id,
          cellRef: bRef,
          message: `${monthHumanLabel(month)} ${bRef}（${cat.name}）无工作内容文本，但 ${cRef} 填报了 ${cellDays} 天工时`,
          cellDays,
          itemizedSumDays: 0,
          recommendedDays: cellDays,
          cellCentiDays,
          itemizedSumCentiDays: 0,
          recommendedCentiDays: cellCentiDays,
        });
      }
      continue;
    }

    const catParsedItems: RawWorkItem[] = [];
    segments.forEach((seg, idx) => {
      const spanId = buildSourceSpanId({
        fileHash,
        sheetName: sheet1.name,
        confirmedMonth: month,
        section: 'actual',
        cellRef: bRef,
        categoryId: cat.id,
        itemIndex: idx,
      });
      const {
        cleanedText,
        itemizedCentiDays,
        itemizedDays,
        rawItemizedText,
        invalidItemizedText,
      } = parseWorkdaysAndCleanText(seg.rawText.replace(/\u3000/g, ' '));
      if (invalidItemizedText) {
        anomalies.push({
          id: `${monthTagPrefix(month)}-INVALID_WORKDAY_VALUE-${bRef}-i${idx}`,
          type: 'INVALID_WORKDAY_VALUE',
          severity: 'error',
          month,
          categoryId: cat.id,
          cellRef: bRef,
          spanId,
          message: `错误：${monthHumanLabel(month)} ${bRef}（${cat.name}）分项工时标记“${invalidItemizedText}”无效`,
        });
      }
      const extractedTitleHint = extractTitleHint(cleanedText);
      const isTruncatedFragment = detectTruncatedFragment(
        cleanedText,
        itemizedCentiDays,
        cellCentiDays
      );

      const item: RawWorkItem = {
        spanId,
        month,
        sheetName: sheet1.name,
        cellRef: bRef,
        section: 'actual',
        categoryId: cat.id,
        itemIndex: idx,
        rawText: seg.rawText,
        cleanedText,
        ...(extractedTitleHint ? { extractedTitleHint } : {}),
        itemizedDays,
        categoryCellDays: cellDays,
        isTruncatedFragment,
        fileHash,
        rawCellText: rawB,
        rawStart: seg.rawStart,
        rawEnd: seg.rawEnd,
        rawItemizedText,
        itemizedCentiDays,
        categoryCellCentiDays: cellCentiDays,
        relatedPlanCellRef,
      };
      catParsedItems.push(item);
      actualItems.push(item);

      if (isTruncatedFragment) {
        anomalies.push({
          id: `${monthTagPrefix(month)}-TRUNCATED_FRAGMENT-${bRef}-i${idx}`,
          type: 'TRUNCATED_FRAGMENT',
          severity: 'warning',
          month,
          categoryId: cat.id,
          cellRef: bRef,
          spanId,
          message: `${monthHumanLabel(month)} ${bRef}（${cat.name}）检测到未写完的残缺片段：“${seg.rawText}”`,
          cellDays,
          cellCentiDays,
        });
      }
    });

    const itemsWithCentiDays = catParsedItems.filter(
      (it) => it.itemizedCentiDays !== null && it.itemizedCentiDays !== undefined
    );
    if (itemsWithCentiDays.length > 0) {
      const itemizedSumCenti = itemsWithCentiDays.reduce(
        (sum, it) => sum + (it.itemizedCentiDays ?? 0),
        0
      );
      const itemizedSum = centiToDays(itemizedSumCenti);
      categoryItemizedSumCentiDays[cat.id] = itemizedSumCenti;
      categoryItemizedSumDays[cat.id] = itemizedSum;

      if (!cParsed.isInvalid && itemizedSumCenti !== cellCentiDays) {
        const recommendedCenti = Math.max(itemizedSumCenti, cellCentiDays);
        anomalies.push({
          id: `${monthTagPrefix(month)}-HOURS_MISMATCH-${bRef}`,
          type: 'HOURS_MISMATCH',
          severity: 'warning',
          month,
          categoryId: cat.id,
          cellRef: bRef,
          message: `${monthHumanLabel(month)} ${bRef}（${cat.name}）分项工时之和（${itemizedSum}天）与 ${cRef} 小计（${cellDays}天）不一致`,
          cellDays,
          itemizedSumDays: itemizedSum,
          recommendedDays: centiToDays(recommendedCenti),
          cellCentiDays,
          itemizedSumCentiDays: itemizedSumCenti,
          recommendedCentiDays: recommendedCenti,
        });
      }
    } else {
      categoryItemizedSumCentiDays[cat.id] = null;
      categoryItemizedSumDays[cat.id] = null;
    }
  }

  // 4. Verify C11 total vs sum(C3:C10) using exact CentiDays !==
  const computedCategorySumCentiDays = ITEI_CATEGORIES.reduce(
    (acc, cat) => acc + categoryActualCentiDays[cat.id],
    0
  );
  const computedCategorySumDays = centiToDays(computedCategorySumCentiDays);
  const c11Cell = sheet1.getCell('C11');
  const hasFormulaOnTotal = isFormulaCell(c11Cell);
  const c11Parsed = parseWorkdayCellToCentiDays(c11Cell, MAX_MONTHLY_TOTAL_CENTI_DAYS);
  if (c11Parsed.isInvalid) {
    anomalies.push({
      id: `${monthTagPrefix(month)}-INVALID_WORKDAY_VALUE-C11`,
      type: 'INVALID_WORKDAY_VALUE',
      severity: 'error',
      month,
      cellRef: 'C11',
      message: `错误：${monthHumanLabel(month)} C11 合计工时数值“${c11Parsed.rawDisplay}”无效`,
    });
  }
  const reportedTotalCentiDays: CentiDays =
    c11Parsed.centiDays === null && !c11Parsed.isInvalid && hasFormulaOnTotal
      ? computedCategorySumCentiDays
      : (c11Parsed.centiDays ?? 0);
  const reportedTotalDays = centiToDays(reportedTotalCentiDays);

  if (!c11Parsed.isInvalid && reportedTotalCentiDays !== computedCategorySumCentiDays) {
    anomalies.push({
      id: `${monthTagPrefix(month)}-FORMULA_HARDCODE_DIFF-C11`,
      type: 'FORMULA_HARDCODE_DIFF',
      severity: 'warning',
      month,
      cellRef: 'C11',
      message: `${monthHumanLabel(month)} C11 合计值（${reportedTotalDays}天）与 C3:C10 分类累加和（${computedCategorySumDays}天）不一致`,
      cellDays: reportedTotalDays,
      itemizedSumDays: computedCategorySumDays,
      recommendedDays: computedCategorySumDays,
      cellCentiDays: reportedTotalCentiDays,
      itemizedSumCentiDays: computedCategorySumCentiDays,
      recommendedCentiDays: computedCategorySumCentiDays,
    });
  }

  // 5. Parse R13:R20 (plan) across the 8 fixed ITEI_CATEGORIES
  const planItems: RawWorkItem[] = [];
  for (const cat of ITEI_CATEGORIES) {
    const rowIdx = 12 + cat.id; // R13..R20
    const bRef = `B${rowIdx}`;
    const cRef = `C${rowIdx}`;
    const rawB = rawCellsByRef[bRef] ?? getCellText(sheet1.getCell(bRef));
    const planCParsed = parseWorkdayCellToCentiDays(
      sheet1.getCell(cRef),
      MAX_CATEGORY_CELL_CENTI_DAYS
    );
    const planCellCentiDays = planCParsed.centiDays ?? 0;
    const planCellDays = centiToDays(planCellCentiDays);

    const segments = splitCellIntoLocatedSegments(rawB, cat.id);

    segments.forEach((seg, idx) => {
      const spanId = buildSourceSpanId({
        fileHash,
        sheetName: sheet1.name,
        confirmedMonth: month,
        section: 'plan',
        cellRef: bRef,
        categoryId: cat.id,
        itemIndex: idx,
      });
      const { cleanedText, itemizedCentiDays, itemizedDays, rawItemizedText } =
        parseWorkdaysAndCleanText(seg.rawText.replace(/\u3000/g, ' '));
      const extractedTitleHint = extractTitleHint(cleanedText);

      const item: RawWorkItem = {
        spanId,
        month,
        sheetName: sheet1.name,
        cellRef: bRef,
        section: 'plan',
        categoryId: cat.id,
        itemIndex: idx,
        rawText: seg.rawText,
        cleanedText,
        ...(extractedTitleHint ? { extractedTitleHint } : {}),
        itemizedDays,
        categoryCellDays: planCellDays,
        isTruncatedFragment: false,
        fileHash,
        rawCellText: rawB,
        rawStart: seg.rawStart,
        rawEnd: seg.rawEnd,
        rawItemizedText,
        itemizedCentiDays,
        categoryCellCentiDays: planCellCentiDays,
      };
      planItems.push(item);
    });
  }

  // 6. Locate and resiliently parse Sheet 2 (项目情况表) and Sheet 3 (知识产权)
  const sheet2 =
    workbook.worksheets.find((ws, idx) => idx > 0 && ws.name.includes('项目')) ??
    (workbook.worksheets[1] && !workbook.worksheets[1].name.includes('知识产权')
      ? workbook.worksheets[1]
      : undefined);

  const sheet3 =
    workbook.worksheets.find((ws, idx) => idx > 0 && ws.name.includes('知识产权')) ??
    (workbook.worksheets.length >= 3 ? workbook.worksheets[2] : undefined);

  const projectRows = parseSheet2Projects(sheet2, month, yearHint, anomalies);
  const ipRows = parseSheet3Ip(sheet3, month);

  return {
    month,
    yearHint,
    filename: input.filename,
    employeeName,
    ...(detectedDepartment ? { department: detectedDepartment } : {}),
    periodText,
    monthSource,
    yearSource,
    isMonthUnassigned,
    inferredSheetMonth,
    inferredFilenameMonth,
    ...(slotDiscrepancyNote ? { slotDiscrepancyNote } : {}),
    fileHash,
    sheetName: sheet1.name,
    displayName: formatNormalizedReportDisplayName(employeeName, month),
    rawCellsByRef,
    categoryActualDays,
    categoryItemizedSumDays,
    categoryActualCentiDays,
    categoryItemizedSumCentiDays,
    reportedTotalDays,
    computedCategorySumDays,
    reportedTotalCentiDays,
    computedCategorySumCentiDays,
    hasFormulaOnTotal,
    actualItems,
    planItems,
    projectRows,
    ipRows,
    anomalies,
  };
}

function normalizeEmployeeName(name?: string | null): string {
  return (name ?? '').replace(/[\u3000\s]+/g, '').trim();
}

export function hasExplicitReportYear(report: MonthlyReportParsed): boolean {
  if (report.yearSource !== undefined) {
    return report.yearSource === 'sheet_period' || report.yearSource === 'filename';
  }
  return /(20\d{2})/.test(report.periodText ?? '') || /(20\d{2})/.test(report.filename ?? '');
}

/**
 * Deduplicate parsed reports strictly by deterministic raw-file SHA-256 `fileHash`,
 * preserving first occurrence and keeping legacy reports without `fileHash` intact.
 */
export function deduplicateReportsByFileHash(reports: MonthlyReportParsed[]): {
  uniqueReports: MonthlyReportParsed[];
  duplicateReports: MonthlyReportParsed[];
} {
  const seenHashes = new Set<string>();
  const uniqueReports: MonthlyReportParsed[] = [];
  const duplicateReports: MonthlyReportParsed[] = [];

  for (const report of reports) {
    const hash = typeof report.fileHash === 'string' ? report.fileHash.trim() : '';
    if (!hash) {
      uniqueReports.push(report);
      continue;
    }
    if (seenHashes.has(hash)) {
      duplicateReports.push(report);
      continue;
    }
    seenHashes.add(hash);
    uniqueReports.push(report);
  }

  return { uniqueReports, duplicateReports };
}

export function rebindParsedReportMonth(
  report: MonthlyReportParsed,
  nextMonth: number,
  nextYearHint: number,
  nextSource: MonthInferenceSource = 'slot'
): MonthlyReportParsed {
  const nextIsUnassigned = !isConfirmedMonth(nextMonth);
  const nextDisplayName = formatNormalizedReportDisplayName(report.employeeName, nextMonth);
  const hasStaleUnassignedState =
    Boolean(report.isMonthUnassigned) !== nextIsUnassigned ||
    (!nextIsUnassigned &&
      report.anomalies.some(
        (a) => a.type === 'UNASSIGNED_MONTH' || a.type === 'CONFLICTING_SHEET_PERIOD'
      ));

  if (
    !hasStaleUnassignedState &&
    report.month === nextMonth &&
    report.yearHint === nextYearHint &&
    report.monthSource === nextSource &&
    report.displayName === nextDisplayName
  ) {
    return report;
  }

  const oldPrefix = monthTagPrefix(report.month);
  const newPrefix = monthTagPrefix(nextMonth);
  const oldLeadRe = new RegExp(`^(?:待指派月报|${report.month}月)`);

  const replacePrefix = (val: string): string => {
    if (val.startsWith(oldPrefix)) {
      return `${newPrefix}${val.slice(oldPrefix.length)}`;
    }
    return val.replace(/^(?:UNASSIGNED|M\d{2})(?=[#-])/, newPrefix);
  };

  const spanIdMap = new Map<string, string>();
  const nextActualItems = report.actualItems.map((it) => {
    const nextSpanId = buildSourceSpanId({
      fileHash: it.fileHash ?? report.fileHash ?? '',
      sheetName: it.sheetName || report.sheetName || 'Sheet1',
      confirmedMonth: nextMonth,
      section: 'actual',
      cellRef: it.cellRef,
      categoryId: it.categoryId,
      itemIndex: it.itemIndex,
    });
    spanIdMap.set(it.spanId, nextSpanId);
    return {
      ...it,
      month: nextMonth,
      spanId: nextSpanId,
    };
  });

  const nextPlanItems = report.planItems.map((it) => {
    const nextSpanId = buildSourceSpanId({
      fileHash: it.fileHash ?? report.fileHash ?? '',
      sheetName: it.sheetName || report.sheetName || 'Sheet1',
      confirmedMonth: nextMonth,
      section: 'plan',
      cellRef: it.cellRef,
      categoryId: it.categoryId,
      itemIndex: it.itemIndex,
    });
    spanIdMap.set(it.spanId, nextSpanId);
    return {
      ...it,
      month: nextMonth,
      spanId: nextSpanId,
    };
  });

  const hadConflictingSheetPeriod = report.anomalies.some(
    (a) => a.type === 'CONFLICTING_SHEET_PERIOD'
  );
  const filteredAnomalies = report.anomalies
    .filter(
      (a) =>
        a.type !== 'UNASSIGNED_MONTH' &&
        a.type !== 'CONFLICTING_SHEET_PERIOD' &&
        a.type !== 'MONTH_SLOT_DISCREPANCY'
    )
    .map((anom) => ({
      ...anom,
      ...(anom.month === report.month ? { month: nextMonth } : {}),
      id: replacePrefix(anom.id),
      ...(anom.spanId
        ? { spanId: spanIdMap.get(anom.spanId) ?? replacePrefix(anom.spanId) }
        : {}),
      message: anom.message.replace(oldLeadRe, monthHumanLabel(nextMonth)),
    }));

  const nextSlotDiscrepancyNote =
    !nextIsUnassigned && nextSource === 'slot'
      ? hadConflictingSheetPeriod
        ? `原表周期存在冲突${
            report.inferredFilenameMonth !== undefined &&
            report.inferredFilenameMonth !== null &&
            report.inferredFilenameMonth !== nextMonth
              ? `、文件名为${report.inferredFilenameMonth}月`
              : ''
          }，实际绑定为${nextMonth}月（原因：人工指定 ${nextMonth} 月）`
        : buildSlotDiscrepancyNote({
            boundMonth: nextMonth,
            inferredSheetMonth: report.inferredSheetMonth ?? null,
            inferredFilenameMonth: report.inferredFilenameMonth ?? null,
            rawPeriodText: report.periodText,
          })
      : undefined;

  if (nextSlotDiscrepancyNote) {
    filteredAnomalies.push({
      id: `${newPrefix}-MONTH_SLOT_DISCREPANCY-A1`,
      type: 'MONTH_SLOT_DISCREPANCY',
      severity: 'info',
      month: nextMonth,
      cellRef: 'A1',
      message: nextSlotDiscrepancyNote,
    });
  }

  return {
    ...report,
    month: nextMonth,
    yearHint: nextYearHint,
    monthSource: nextSource,
    isMonthUnassigned: nextIsUnassigned,
    slotDiscrepancyNote: nextSlotDiscrepancyNote,
    displayName: nextDisplayName,
    actualItems: nextActualItems,
    planItems: nextPlanItems,
    projectRows: report.projectRows.map((row) => ({
      ...row,
      month: nextMonth,
    })),
    ipRows: report.ipRows.map((row) => ({
      ...row,
      month: nextMonth,
    })),
    anomalies: filteredAnomalies,
  };
}

/**
 * Partition an arbitrary list of parsed monthly reports into isolated `(employeeName × year)` buckets
 * without throwing, deduplicating identical file hashes first and then by parsed `month` (later wins), sorting ascending.
 */
export function partitionReportsByEmployeeYear(
  rawReports: MonthlyReportParsed[],
  hints?: {
    fallbackEmployeeName?: string;
    fallbackYear?: number;
    pinnedYears?: ReadonlyMap<MonthlyReportParsed, number>;
    pinnedEmployees?: ReadonlyMap<MonthlyReportParsed, string>;
  }
): ReportTenantPartition[] {
  if (rawReports.length === 0) return [];
  const { uniqueReports: reports } = deduplicateReportsByFileHash(rawReports);

  const realNamesInBatch = new Set<string>();
  for (const r of reports) {
    const cleaned = normalizeEmployeeName(r.employeeName);
    if (!isPlaceholderEmployeeName(cleaned)) {
      realNamesInBatch.add(cleaned);
    }
  }

  const hintNameCleaned = normalizeEmployeeName(hints?.fallbackEmployeeName);
  const validHintName = !isPlaceholderEmployeeName(hintNameCleaned) ? hintNameCleaned : undefined;

  const placeholderTargetName =
    realNamesInBatch.size === 1
      ? Array.from(realNamesInBatch)[0]
      : (validHintName ?? '未填姓名');

  const resolvedNames = reports.map((r) => {
    const pinnedEmp = normalizeEmployeeName(hints?.pinnedEmployees?.get(r));
    if (!isPlaceholderEmployeeName(pinnedEmp)) return pinnedEmp;
    const cleaned = normalizeEmployeeName(r.employeeName);
    return !isPlaceholderEmployeeName(cleaned) ? cleaned : placeholderTargetName;
  });

  const explicitYearsByEmployee = new Map<string, Set<number>>();
  const allExplicitYears = new Set<number>();
  reports.forEach((r, idx) => {
    const pinnedYr = hints?.pinnedYears?.get(r);
    if (typeof pinnedYr === 'number' && Number.isFinite(pinnedYr) && pinnedYr > 0) {
      const emp = resolvedNames[idx];
      let set = explicitYearsByEmployee.get(emp);
      if (!set) {
        set = new Set<number>();
        explicitYearsByEmployee.set(emp, set);
      }
      set.add(pinnedYr);
      allExplicitYears.add(pinnedYr);
    } else if (hasExplicitReportYear(r) && Number.isFinite(r.yearHint) && r.yearHint > 0) {
      const emp = resolvedNames[idx];
      let set = explicitYearsByEmployee.get(emp);
      if (!set) {
        set = new Set<number>();
        explicitYearsByEmployee.set(emp, set);
      }
      set.add(r.yearHint);
      allExplicitYears.add(r.yearHint);
    }
  });

  const validFallbackYear =
    typeof hints?.fallbackYear === 'number' &&
    Number.isFinite(hints.fallbackYear) &&
    hints.fallbackYear > 0
      ? hints.fallbackYear
      : undefined;

  const buckets = new Map<
    string,
    {
      key: string;
      employeeName: string;
      year: number;
      byMonth: Map<number, MonthlyReportParsed>;
      unassigned: MonthlyReportParsed[];
    }
  >();

  reports.forEach((r, idx) => {
    const employeeName = resolvedNames[idx];
    const pinnedYr = hints?.pinnedYears?.get(r);
    let year: number;
    if (typeof pinnedYr === 'number' && Number.isFinite(pinnedYr) && pinnedYr > 0) {
      year = pinnedYr;
    } else if (hasExplicitReportYear(r) && Number.isFinite(r.yearHint) && r.yearHint > 0) {
      year = r.yearHint;
    } else {
      const empYears = explicitYearsByEmployee.get(employeeName);
      if (empYears && empYears.size === 1) {
        year = Array.from(empYears)[0];
      } else if (validFallbackYear !== undefined) {
        year = validFallbackYear;
      } else if (allExplicitYears.size === 1) {
        year = Array.from(allExplicitYears)[0];
      } else {
        year = DEFAULT_TARGET_YEAR;
      }
    }

    const key = `${employeeName}::${year}`;
    let bucket = buckets.get(key);
    if (!bucket) {
      bucket = {
        key,
        employeeName,
        year,
        byMonth: new Map<number, MonthlyReportParsed>(),
        unassigned: [],
      };
      buckets.set(key, bucket);
    }

    const resolvedEmployeeName =
      !isPlaceholderEmployeeName(employeeName) && isPlaceholderEmployeeName(r.employeeName)
        ? employeeName
        : r.employeeName;
    const cloned: MonthlyReportParsed = {
      ...r,
      employeeName: resolvedEmployeeName,
      displayName: formatNormalizedReportDisplayName(resolvedEmployeeName, r.month),
      yearHint: year,
      anomalies: [...r.anomalies],
    };
    if (cloned.isMonthUnassigned || !isConfirmedMonth(cloned.month)) {
      bucket.unassigned.push(cloned);
    } else {
      bucket.byMonth.set(cloned.month, cloned);
    }
  });

  return Array.from(buckets.values()).map((bucket) => ({
    key: bucket.key,
    employeeName: bucket.employeeName,
    year: bucket.year,
    reports: [
      ...Array.from(bucket.byMonth.values()).sort((a, b) => a.month - b.month),
      ...bucket.unassigned,
    ],
  }));
}

function toSummaryYear(year: number): SummaryYear {
  if ((SUMMARY_YEARS as readonly number[]).includes(year)) {
    return year as SummaryYear;
  }
  return DEFAULT_TARGET_YEAR as SummaryYear;
}

/**
 * Build immutable `SourceSpanIndex` over parsed monthly reports.
 */
export function buildSourceSpanIndex(reports: MonthlyReportParsed[]): SourceSpanIndex {
  const spansById: Record<SourceSpanId, SourceSpanRecord> = {};
  const orderedActualSpanIds: SourceSpanId[] = [];
  const orderedPlanSpanIds: SourceSpanId[] = [];

  const sortedReports = [...reports].sort((a, b) => {
    const aAssigned = !a.isMonthUnassigned && isConfirmedMonth(a.month);
    const bAssigned = !b.isMonthUnassigned && isConfirmedMonth(b.month);
    if (aAssigned && bAssigned) return a.month - b.month;
    if (aAssigned) return -1;
    if (bAssigned) return 1;
    return 0;
  });

  const registerItem = (report: MonthlyReportParsed, item: RawWorkItem): void => {
    const cColCellRef =
      item.section === 'actual' ? `C${2 + item.categoryId}` : `C${12 + item.categoryId}`;
    const rawCellText = item.rawCellText ?? report.rawCellsByRef?.[item.cellRef] ?? item.rawText;
    const rawStart = item.rawStart ?? 0;
    const rawEnd = item.rawEnd ?? rawCellText.length;
    const bookCellCentiDays =
      item.categoryCellCentiDays ??
      report.categoryActualCentiDays?.[item.categoryId] ??
      Math.round((item.categoryCellDays ?? 0) * 100);
    const itemizedCentiDays =
      item.itemizedCentiDays !== undefined
        ? item.itemizedCentiDays
        : item.itemizedDays !== null
          ? Math.round(item.itemizedDays * 100)
          : null;
    const rawBookCellText =
      report.rawCellsByRef?.[cColCellRef] ?? String(item.categoryCellDays ?? 0);

    const rec: SourceSpanRecord = {
      spanId: item.spanId,
      fileHash: item.fileHash ?? report.fileHash ?? '',
      filename: report.filename,
      sheetName: item.sheetName || report.sheetName || 'Sheet1',
      confirmedMonth: report.isMonthUnassigned ? 0 : report.month,
      monthSource: report.monthSource ?? (isConfirmedMonth(report.month) ? 'sheet_period' : 'unassigned'),
      section: item.section,
      originalCategoryId: item.categoryId,
      cellRef: item.cellRef,
      cColCellRef,
      ...(item.section === 'actual'
        ? { relatedPlanCellRef: item.relatedPlanCellRef ?? `B${12 + item.categoryId}` }
        : {}),
      itemIndex: item.itemIndex,
      rawCellText,
      rawStart,
      rawEnd,
      rawText: item.rawText,
      cleanedText: item.cleanedText,
      ...(item.extractedTitleHint ? { extractedTitleHint: item.extractedTitleHint } : {}),
      rawBookCellText,
      bookCellCentiDays,
      itemizedCentiDays,
      isTruncatedFragment: item.isTruncatedFragment,
    };

    spansById[item.spanId] = rec;
    if (item.section === 'actual') {
      orderedActualSpanIds.push(item.spanId);
    } else {
      orderedPlanSpanIds.push(item.spanId);
    }
  };

  for (const report of sortedReports) {
    for (const item of report.actualItems) {
      registerItem(report, item);
    }
    for (const item of report.planItems) {
      registerItem(report, item);
    }
  }

  return {
    spansById,
    orderedActualSpanIds,
    orderedPlanSpanIds,
  };
}

/**
 * Build deterministic `SourceManifest` for confirmed `1..12` monthly reports.
 */
export function buildSourceManifest(
  reports: MonthlyReportParsed[],
  year: number
): SourceManifest {
  const summaryYear = toSummaryYear(year);
  const yearKey: YearKey = `year:${summaryYear}`;
  const entriesByMonth: Partial<Record<number, SourceMonthManifestEntry>> = {};
  let sourceEmployeeName = '';

  const confirmedReports = reports
    .filter((r) => !r.isMonthUnassigned && isConfirmedMonth(r.month))
    .sort((a, b) => a.month - b.month);

  for (const r of confirmedReports) {
    const cleanedName = normalizeEmployeeName(r.employeeName);
    if (!sourceEmployeeName && !isPlaceholderEmployeeName(cleanedName)) {
      sourceEmployeeName = cleanedName;
    }
    entriesByMonth[r.month] = {
      month: r.month,
      filename: r.filename,
      fileHash: r.fileHash ?? '',
      ...(r.sheetName ? { sheetName: r.sheetName } : {}),
      confirmedMonth: r.month,
      monthSource: r.monthSource ?? 'sheet_period',
      sourceEmployeeName: !isPlaceholderEmployeeName(cleanedName)
        ? cleanedName
        : (sourceEmployeeName || '未知姓名'),
      ...(r.department ? { sourceDepartment: r.department } : {}),
      sourceYear: r.yearHint || summaryYear,
      ...(r.yearSource ? { yearSource: r.yearSource } : {}),
      rawPeriodText: r.periodText,
      ...(r.rawCellsByRef?.['A2'] !== undefined
        ? { rawEmployeeCellText: r.rawCellsByRef['A2'] }
        : {}),
      ...(r.inferredSheetMonth !== undefined ? { inferredSheetMonth: r.inferredSheetMonth } : {}),
      ...(r.inferredFilenameMonth !== undefined
        ? { inferredFilenameMonth: r.inferredFilenameMonth }
        : {}),
      ...(r.slotDiscrepancyNote ? { slotDiscrepancyNote: r.slotDiscrepancyNote } : {}),
      ...(r.rawCellsByRef ? { rawCellsByRef: { ...r.rawCellsByRef } } : {}),
    };
  }

  return {
    year: summaryYear,
    yearKey,
    sourceEmployeeName: sourceEmployeeName || '未知姓名',
    entriesByMonth,
    manifestHash: computeSourceManifestHash(entriesByMonth),
  };
}

/**
 * Assemble an annual `IngestionBundle` from parsed monthly reports, enforcing `(employee × year)`
 * strict content isolation by default and deduplicating by parsed report `month` (later wins).
 */
export function assembleIngestionBundleFromReports(
  inputReports: MonthlyReportParsed[],
  options?: {
    targetYear?: number;
    strictIsolation?: boolean;
    initialAnomalies?: IngestionAnomaly[];
  }
): IngestionBundle {
  const strictIsolation = options?.strictIsolation !== false;
  const normalizedTargetYear =
    typeof options?.targetYear === 'number' &&
    Number.isFinite(options.targetYear) &&
    options.targetYear > 0
      ? options.targetYear
      : undefined;

  if (strictIsolation) {
    const preDedupRealNames = new Set<string>();
    const preDedupExplicitYears = new Set<number>();
    for (const r of inputReports) {
      const invalidWorkday = r.anomalies.find((a) => a.type === 'INVALID_WORKDAY_VALUE');
      if (invalidWorkday) {
        throw new Error(
          invalidWorkday.message.startsWith('错误：')
            ? invalidWorkday.message
            : `错误：${invalidWorkday.message}`
        );
      }
      const conflictingHeaderYears = r.anomalies.find(
        (a) => a.severity === 'error' && a.id.includes('CONFLICTING_HEADER_YEARS')
      );
      if (conflictingHeaderYears) {
        throw new Error(conflictingHeaderYears.message);
      }
      const internalEmpConflict = r.anomalies.find(
        (a) => a.severity === 'error' && a.id.includes('CONFLICTING_EMPLOYEE_NAME')
      );
      if (internalEmpConflict) {
        throw new Error(internalEmpConflict.message);
      }
      const cleanedName = normalizeEmployeeName(r.employeeName);
      if (!isPlaceholderEmployeeName(cleanedName)) {
        preDedupRealNames.add(cleanedName);
      }
      if (hasExplicitReportYear(r) && Number.isFinite(r.yearHint) && r.yearHint > 0) {
        preDedupExplicitYears.add(r.yearHint);
      }
    }
    if (preDedupRealNames.size >= 2) {
      throw new Error(
        `错误：检测到不同人员的月报混入（${Array.from(preDedupRealNames).join('、')}），请按人员分开处理以保证内容隔离`
      );
    }
    if (preDedupExplicitYears.size >= 2) {
      const yearsText = Array.from(preDedupExplicitYears)
        .sort((a, b) => a - b)
        .map((y) => `${y}年`)
        .join('、');
      throw new Error(`错误：检测到不同年度的月报混入（${yearsText}），请按年度分开处理`);
    }
    if (
      normalizedTargetYear !== undefined &&
      preDedupExplicitYears.size === 1 &&
      !preDedupExplicitYears.has(normalizedTargetYear)
    ) {
      const actualYear = Array.from(preDedupExplicitYears)[0];
      throw new Error(
        `错误：检测到月报所属年度（${actualYear}年）与目标年度（${normalizedTargetYear}年）不一致，请按年度分开处理`
      );
    }
  }

  const byMonth = new Map<number, MonthlyReportParsed>();
  const unassignedReports: MonthlyReportParsed[] = [];
  const duplicateAnomalies: IngestionAnomaly[] = [...(options?.initialAnomalies ?? [])];

  for (const rep of inputReports) {
    const cloned: MonthlyReportParsed = {
      ...rep,
      anomalies: [...rep.anomalies],
    };
    if (cloned.isMonthUnassigned || !isConfirmedMonth(cloned.month)) {
      unassignedReports.push(cloned);
      continue;
    }
    const existing = byMonth.get(cloned.month);
    if (existing) {
      duplicateAnomalies.push({
        id: `BUNDLE-DUPLICATE_MONTH_OVERRIDDEN-M${pad2(cloned.month)}-${duplicateAnomalies.length + 1}`,
        type: 'DUPLICATE_MONTH_OVERRIDDEN',
        severity: 'warning',
        month: cloned.month,
        message: `${cloned.month}月存在重复上传，已用后上传的“${cloned.filename}”覆盖“${existing.filename}”`,
      });
    }
    byMonth.set(cloned.month, cloned);
  }

  const reports = Array.from(byMonth.values()).sort((a, b) => a.month - b.month);
  const allCandidateReports = [...reports, ...unassignedReports];

  const distinctRealNames = new Set<string>();
  const nameCounts = new Map<string, number>();
  const distinctExplicitYears = new Set<number>();
  const explicitYearCounts = new Map<number, number>();
  let resolvedDepartment: string | undefined;

  for (const r of allCandidateReports) {
    const cleanedName = normalizeEmployeeName(r.employeeName);
    if (!isPlaceholderEmployeeName(cleanedName)) {
      distinctRealNames.add(cleanedName);
      nameCounts.set(cleanedName, (nameCounts.get(cleanedName) ?? 0) + 1);
    }
    if (hasExplicitReportYear(r) && Number.isFinite(r.yearHint) && r.yearHint > 0) {
      distinctExplicitYears.add(r.yearHint);
      explicitYearCounts.set(r.yearHint, (explicitYearCounts.get(r.yearHint) ?? 0) + 1);
    }
    if (!resolvedDepartment && r.department) {
      resolvedDepartment = r.department;
    }
  }

  if (strictIsolation) {
    if (distinctRealNames.size >= 2) {
      throw new Error(
        `错误：检测到不同人员的月报混入（${Array.from(distinctRealNames).join('、')}），请按人员分开处理以保证内容隔离`
      );
    }
    if (distinctExplicitYears.size >= 2) {
      const yearsText = Array.from(distinctExplicitYears)
        .sort((a, b) => a - b)
        .map((y) => `${y}年`)
        .join('、');
      throw new Error(`错误：检测到不同年度的月报混入（${yearsText}），请按年度分开处理`);
    }
    if (
      normalizedTargetYear !== undefined &&
      distinctExplicitYears.size === 1 &&
      !distinctExplicitYears.has(normalizedTargetYear)
    ) {
      const actualYear = Array.from(distinctExplicitYears)[0];
      throw new Error(
        `错误：检测到月报所属年度（${actualYear}年）与目标年度（${normalizedTargetYear}年）不一致，请按年度分开处理`
      );
    }
  }

  let year = normalizedTargetYear ?? DEFAULT_TARGET_YEAR;
  if (normalizedTargetYear === undefined && allCandidateReports.length > 0) {
    if (explicitYearCounts.size > 0) {
      year = Array.from(explicitYearCounts.entries()).sort((a, b) => b[1] - a[1])[0][0];
    } else {
      const yearCounts = new Map<number, number>();
      for (const r of allCandidateReports) {
        yearCounts.set(r.yearHint, (yearCounts.get(r.yearHint) ?? 0) + 1);
      }
      year = Array.from(yearCounts.entries()).sort((a, b) => b[1] - a[1])[0][0];
    }
  }

  const employeeName =
    nameCounts.size > 0
      ? Array.from(nameCounts.entries()).sort((a, b) => b[1] - a[1])[0][0]
      : '未知姓名';

  for (const r of allCandidateReports) {
    if (!isPlaceholderEmployeeName(employeeName) && isPlaceholderEmployeeName(r.employeeName)) {
      r.employeeName = employeeName;
    }
    r.displayName = formatNormalizedReportDisplayName(r.employeeName, r.month);
    if (!hasExplicitReportYear(r)) {
      r.yearHint = year;
    }
  }

  const coveredMonths = reports.map((r) => r.month);
  const coveredSet = new Set(coveredMonths);
  const missingMonths: number[] = [];
  for (let m = 1; m <= 12; m++) {
    if (!coveredSet.has(m)) {
      missingMonths.push(m);
    }
  }

  const allAnomalies: IngestionAnomaly[] = [...duplicateAnomalies];
  for (const r of reports) {
    allAnomalies.push(...r.anomalies);
  }
  unassignedReports.forEach((r, idx) => {
    const hasUnassignedAnom = r.anomalies.some(
      (a) => a.type === 'UNASSIGNED_MONTH' || a.type === 'CONFLICTING_SHEET_PERIOD'
    );
    if (!hasUnassignedAnom) {
      allAnomalies.push({
        id: `BUNDLE-UNASSIGNED_MONTH-${idx + 1}`,
        type: 'UNASSIGNED_MONTH',
        severity: 'warning',
        month: 0,
        message: `待指派月报“${r.filename}”尚未指定所属月份`,
      });
    }
    allAnomalies.push(...r.anomalies);
  });

  if (missingMonths.length > 0) {
    allAnomalies.push({
      id: `BUNDLE-MISSING_MONTHS-${year}`,
      type: 'MISSING_MONTHS',
      severity: 'info',
      message: `${year}年度已导入 ${coveredMonths.length} 个月份，缺失月份：${missingMonths.join('、')}月`,
    });
  }

  const sourceManifest = buildSourceManifest(reports, year);
  const sourceSpanIndex = buildSourceSpanIndex(reports);

  return {
    year,
    employeeName,
    ...(resolvedDepartment ? { department: resolvedDepartment } : {}),
    coveredMonths,
    missingMonths,
    reports,
    unassignedReports,
    sourceManifest,
    sourceSpanIndex,
    allAnomalies,
  };
}

/**
 * Ingest 1..N out-of-order monthly `.xlsx` workbooks (plus optional snapshot-restored `seedReports`)
 * into a sorted, post-parse deduplicated annual IngestionBundle.
 */
export async function ingestMonthlyFiles(
  inputs: MonthlyFileInput[],
  targetYear?: number,
  options?: IngestMonthlyOptions
): Promise<IngestionBundle> {
  const byMonth = new Map<number, MonthlyReportParsed>();
  const unassignedList: MonthlyReportParsed[] = [];
  const duplicateAnomalies: IngestionAnomaly[] = [];
  const rawObservedReports: MonthlyReportParsed[] = [...(options?.seedReports ?? [])];

  for (const input of inputs) {
    const parsed = await parseMonthlyWorkbook(input);
    rawObservedReports.push(parsed);
  }

  const { uniqueReports: allObservedReports } = deduplicateReportsByFileHash(rawObservedReports);

  for (const parsed of allObservedReports) {
    if (parsed.isMonthUnassigned || !isConfirmedMonth(parsed.month)) {
      unassignedList.push(parsed);
      continue;
    }
    const existing = byMonth.get(parsed.month);
    if (existing) {
      duplicateAnomalies.push({
        id: `BUNDLE-DUPLICATE_MONTH_OVERRIDDEN-M${pad2(parsed.month)}-${duplicateAnomalies.length + 1}`,
        type: 'DUPLICATE_MONTH_OVERRIDDEN',
        severity: 'warning',
        month: parsed.month,
        message: `${parsed.month}月存在重复上传，已用后上传的“${parsed.filename}”覆盖“${existing.filename}”`,
      });
    }
    byMonth.set(parsed.month, parsed);
  }

  if (options?.strictIsolation !== false) {
    // Run isolation pre-check across all observed reports so same-month cross-person or cross-year collisions are never masked by month overwrite
    assembleIngestionBundleFromReports(allObservedReports, {
      targetYear,
      strictIsolation: true,
    });
  }

  return assembleIngestionBundleFromReports([...Array.from(byMonth.values()), ...unassignedList], {
    targetYear,
    strictIsolation: options?.strictIsolation,
    initialAnomalies: duplicateAnomalies,
  });
}

export interface MonthlyUploadMonthConflict {
  month: number;
  existingReport: MonthlyReportParsed;
  incomingReport: MonthlyReportParsed;
}

export interface DuplicateUploadRecord {
  filename: string;
  fileHash: string;
  matchedFilename: string;
  matchedMonth?: number;
}

export interface MonthlyUploadBatchInspection {
  selectedYear: number;
  lockedEmployeeName: string | null;
  acceptedReports: MonthlyReportParsed[];
  unassignedReports: MonthlyReportParsed[];
  monthConflicts: MonthlyUploadMonthConflict[];
  isolatedFiles: IsolatedUploadRecord[];
  duplicateFiles: DuplicateUploadRecord[];
}

/**
 * Sequentially inspect an upload batch in exact selection order:
 * - Enforces 20 MB per-file size limit (`oversized`)
 * - Isolates `corrupted`, `invalid_workday`, `cross_employee` (including internal name contradictions), and `cross_year` files
 * - Never emits duplicate-success notices for errored/isolated files
 * - Deduplicates valid files by raw SHA-256 `fileHash`
 * - Separates `unassignedReports` (`month === 0`) from confirmed `1..12` `acceptedReports` and same-month `monthConflicts`
 */
export async function inspectMonthlyUploadBatch(
  inputs: Array<MonthlyFileInput & { byteSize?: number }>,
  options: {
    selectedYear: number;
    existingReports?: MonthlyReportParsed[];
    lockedEmployeeName?: string | null;
    maxFileBytes?: number;
  }
): Promise<MonthlyUploadBatchInspection> {
  const maxFileBytes = options.maxFileBytes ?? DEFAULT_MAX_UPLOAD_FILE_BYTES;
  const selectedYear = options.selectedYear;
  const existingReports = options.existingReports ?? [];

  const lockedFromOption = normalizeEmployeeName(options.lockedEmployeeName);
  let activeLockedEmployee: string | null = !isPlaceholderEmployeeName(lockedFromOption)
    ? lockedFromOption
    : null;

  const seenValidHashes = new Map<string, { filename: string; month?: number }>();
  const activeReportsByMonth = new Map<number, MonthlyReportParsed>();

  for (const existing of existingReports) {
    const cleanedEmp = normalizeEmployeeName(existing.employeeName);
    if (activeLockedEmployee === null && !isPlaceholderEmployeeName(cleanedEmp)) {
      activeLockedEmployee = cleanedEmp;
    }
    const existingHash = typeof existing.fileHash === 'string' ? existing.fileHash.trim() : '';
    if (existingHash && !seenValidHashes.has(existingHash)) {
      seenValidHashes.set(existingHash, {
        filename: existing.filename,
        month: existing.month,
      });
    }
    if (!existing.isMonthUnassigned && isConfirmedMonth(existing.month)) {
      activeReportsByMonth.set(existing.month, existing);
    }
  }

  const acceptedReports: MonthlyReportParsed[] = [];
  const unassignedReports: MonthlyReportParsed[] = [];
  const monthConflicts: MonthlyUploadMonthConflict[] = [];
  const isolatedFiles: IsolatedUploadRecord[] = [];
  const duplicateFiles: DuplicateUploadRecord[] = [];

  for (const input of inputs) {
    const byteSize =
      typeof input.byteSize === 'number' ? input.byteSize : input.buffer.byteLength;
    if (byteSize > maxFileBytes) {
      isolatedFiles.push({
        filename: input.filename,
        reason: 'oversized',
        message: `错误：文件“${input.filename}”体积超出 20 MB 上限`,
      });
      continue;
    }

    if (input.buffer.byteLength === 0) {
      isolatedFiles.push({
        filename: input.filename,
        reason: 'corrupted',
        message: `错误：文件“${input.filename}”为空或已损坏，无法读取`,
      });
      continue;
    }

    let parsed: MonthlyReportParsed;
    try {
      parsed = await parseMonthlyWorkbook(input);
    } catch {
      isolatedFiles.push({
        filename: input.filename,
        fileHash: computeFileBufferHash(input.buffer),
        reason: 'corrupted',
        message: `错误：文件“${input.filename}”已损坏或不是有效的 Excel 工作簿`,
      });
      continue;
    }

    const invalidWorkdayAnom = parsed.anomalies.find((a) => a.type === 'INVALID_WORKDAY_VALUE');
    if (invalidWorkdayAnom) {
      isolatedFiles.push({
        filename: input.filename,
        fileHash: parsed.fileHash,
        reason: 'invalid_workday',
        message: invalidWorkdayAnom.message.startsWith('错误：')
          ? invalidWorkdayAnom.message
          : `错误：${invalidWorkdayAnom.message}`,
      });
      continue;
    }

    const internalNameConflict = parsed.anomalies.find(
      (a) => a.severity === 'error' && a.id.includes('CONFLICTING_EMPLOYEE_NAME')
    );
    if (internalNameConflict) {
      isolatedFiles.push({
        filename: input.filename,
        fileHash: parsed.fileHash,
        reason: 'cross_employee',
        detectedEmployeeName: parsed.employeeName,
        message: internalNameConflict.message,
      });
      continue;
    }

    const cleanedEmp = normalizeEmployeeName(parsed.employeeName);
    const hasCredibleEmp = !isPlaceholderEmployeeName(cleanedEmp);

    if (hasCredibleEmp && activeLockedEmployee !== null && cleanedEmp !== activeLockedEmployee) {
      isolatedFiles.push({
        filename: input.filename,
        fileHash: parsed.fileHash,
        reason: 'cross_employee',
        detectedEmployeeName: cleanedEmp,
        message: `错误：文件“${input.filename}”人员为“${cleanedEmp}”，与当前本年源人员“${activeLockedEmployee}”不一致`,
      });
      continue;
    }

    const conflictingHeaderYears = parsed.anomalies.find(
      (a) => a.severity === 'error' && a.id.includes('CONFLICTING_HEADER_YEARS')
    );
    if (conflictingHeaderYears) {
      isolatedFiles.push({
        filename: input.filename,
        fileHash: parsed.fileHash,
        reason: 'cross_year',
        detectedYear: parsed.yearHint,
        ...(hasCredibleEmp ? { detectedEmployeeName: cleanedEmp } : {}),
        message: conflictingHeaderYears.message,
      });
      continue;
    }

    if (hasExplicitReportYear(parsed) && parsed.yearHint !== selectedYear) {
      isolatedFiles.push({
        filename: input.filename,
        fileHash: parsed.fileHash,
        reason: 'cross_year',
        detectedYear: parsed.yearHint,
        ...(hasCredibleEmp ? { detectedEmployeeName: cleanedEmp } : {}),
        message: `错误：文件“${input.filename}”所属年度为 ${parsed.yearHint} 年，与当前选定年度 ${selectedYear} 年不一致`,
      });
      continue;
    }

    if (activeLockedEmployee === null && hasCredibleEmp) {
      activeLockedEmployee = cleanedEmp;
    }

    const hash = parsed.fileHash ?? computeFileBufferHash(input.buffer);
    const seen = seenValidHashes.get(hash);
    if (seen) {
      duplicateFiles.push({
        filename: input.filename,
        fileHash: hash,
        matchedFilename: seen.filename,
        ...(seen.month !== undefined ? { matchedMonth: seen.month } : {}),
      });
      continue;
    }

    const effectiveEmp =
      !hasCredibleEmp && activeLockedEmployee !== null ? activeLockedEmployee : parsed.employeeName;
    const effectiveYear = hasExplicitReportYear(parsed) ? parsed.yearHint : selectedYear;
    const normalizedReport: MonthlyReportParsed = {
      ...parsed,
      fileHash: hash,
      employeeName: effectiveEmp,
      yearHint: effectiveYear,
      displayName: formatNormalizedReportDisplayName(effectiveEmp, parsed.month),
    };

    seenValidHashes.set(hash, {
      filename: normalizedReport.filename,
      month: normalizedReport.month,
    });

    if (normalizedReport.isMonthUnassigned || !isConfirmedMonth(normalizedReport.month)) {
      unassignedReports.push(normalizedReport);
    } else {
      const existingMonthReport = activeReportsByMonth.get(normalizedReport.month);
      if (existingMonthReport) {
        monthConflicts.push({
          month: normalizedReport.month,
          existingReport: existingMonthReport,
          incomingReport: normalizedReport,
        });
      } else {
        activeReportsByMonth.set(normalizedReport.month, normalizedReport);
        acceptedReports.push(normalizedReport);
      }
    }
  }

  // Retroactively backfill placeholder employee names on earlier accepted/unassigned files in the same batch
  if (activeLockedEmployee !== null) {
    const backfill = (r: MonthlyReportParsed): void => {
      if (isPlaceholderEmployeeName(r.employeeName)) {
        r.employeeName = activeLockedEmployee!;
        r.displayName = formatNormalizedReportDisplayName(activeLockedEmployee!, r.month);
      }
    };
    acceptedReports.forEach(backfill);
    unassignedReports.forEach(backfill);
    monthConflicts.forEach((c) => backfill(c.incomingReport));
  }

  return {
    selectedYear,
    lockedEmployeeName: activeLockedEmployee,
    acceptedReports,
    unassignedReports,
    monthConflicts,
    isolatedFiles,
    duplicateFiles,
  };
}
